"""Excel 抽凭清单直读与「下载情况」回填。

固定入口的任务清单适配层，独立文件，移除即回退，不依赖 scripts/星瀚查账.py。
读取抽凭清单(路径) 把 Excel 抽凭清单转成标准的影像、发票、回单三类任务并登记原行；
回填抽凭清单(路径, 回填映射, 输出目录, *, 入口=None) 从输出目录的本轮任务清单
星瀚任务清单.jsonl 核实每张凭证的当前有效状态，按原行逐行回填唯一「下载情况」列。
"""
import json
import msvcrt
import os
import re
from contextlib import contextmanager
from datetime import date, datetime
from hashlib import sha256
from pathlib import Path
from urllib.parse import urlsplit
from uuid import uuid4

from openpyxl import load_workbook

必需列 = ("核算组织", "账簿类型", "期间", "记账日期", "凭证类型", "凭证号")
附件三类 = ("影像", "发票", "回单")
凭证状态集 = ("暂存", "已提交", "已审核", "已作废")
下载情况列名 = "下载情况"
下载情况四值 = ("已下载", "该凭证无附件", "未下载完整", "未下载")
清单工作表名 = "抽凭清单"
任务清单文件名 = "星瀚任务清单.jsonl"
# 旧格式记录没有并列「状态」字段，「网页明确无附件」只认这些页面业务文字。
明确无附件结果 = frozenset({
    "当前凭证的影像入口提示无影像", "当前凭证无影像",
    "金蝶提示当前凭证没有可调阅的归档", "该凭证的归档清单没有银行回单", "该凭证无关联发票",
})
备份根 = Path.home() / "BackUp"


def _入口文本(入口):
    u = urlsplit(入口)
    if u.scheme not in ("http", "https") or not u.hostname:
        raise ValueError("业务入口须是已确认的星瀚业务根地址")
    默认端口 = {"https": 443, "http": 80}.get(u.scheme)
    端口 = f":{u.port}" if u.port is not None and u.port != 默认端口 else ""
    主机 = f"[{u.hostname}]" if ":" in u.hostname else u.hostname
    return f"{u.scheme}://{主机}{端口}"


def _身份键(组织, 账簿, 期间, 类型, 凭证号, 起日, 止日):
    return json.dumps([组织, 账簿, 期间, 类型, 凭证号, 起日, 止日],
                      ensure_ascii=False, separators=(",", ":"))


def _期间标准化(文本, 行号):
    匹配 = re.fullmatch(r"([1-9][0-9]{3})年(?:第)?(0*[1-9][0-9]?)期", 文本)
    if not 匹配:
        raise ValueError(f"抽凭清单第 {行号} 行的期间应写成对应的会计年份和期数，如 2026年5期")
    return f"{匹配[1]}年{int(匹配[2])}期"


def _日期标准化(单元格, 行号):
    值 = 单元格.value
    if isinstance(值, datetime) or isinstance(值, date):
        return 值.strftime("%Y-%m-%d")
    if isinstance(值, str) and re.fullmatch(r"\d{4}-\d{2}-\d{2}", 值.strip()):
        try:
            datetime.strptime(值.strip(), "%Y-%m-%d")
        except ValueError:
            pass
        else:
            return 值.strip()
    raise ValueError(f"抽凭清单第 {行号} 行的记账日期须为 Excel 日期或年-月-日文本")


def _文本值(单元格, 列名, 行号):
    值 = 单元格.value
    if 值 is None or (isinstance(值, str) and not 值.strip()):
        raise ValueError(f"抽凭清单第 {行号} 行缺少{列名}")
    if not isinstance(值, str):
        raise ValueError(f"抽凭清单第 {行号} 行的{列名}须为文本")
    return 值.strip()


def _凭证号标准化(单元格, 行号):
    """文本原样保留前导零；纯数字且显示格式为全零格式时按格式补足，不凭空补位。"""
    值 = 单元格.value
    if 值 is None or (isinstance(值, str) and not 值.strip()):
        raise ValueError(f"抽凭清单第 {行号} 行缺少凭证号")
    if isinstance(值, str):
        return 值.strip()
    if isinstance(值, (int, float)) and not isinstance(值, bool) and float(值).is_integer():
        格式 = 单元格.number_format
        if isinstance(格式, str):
            零 = re.fullmatch(r"0+", 格式)
            if 零:
                return f"{int(值):0{len(零[0])}d}"
        return str(int(值))
    raise ValueError(f"抽凭清单第 {行号} 行的凭证号须为文本或整数")


def _选工作表(簿):
    表 = 簿[清单工作表名] if 清单工作表名 in 簿.sheetnames else 簿[簿.sheetnames[0]]
    return 表


def _表头(表):
    表头 = {}
    for 列, 单元格 in enumerate(next(表.iter_rows(min_row=1, max_row=1)), 1):
        if isinstance(单元格.value, str) and 单元格.value.strip():
            表头[单元格.value.strip()] = 列
    return 表头


def 读取抽凭清单(路径):
    """读 Excel 抽凭清单，返回 (影像/发票/回单三类任务列表, 回填映射)。

    回填映射按完整身份（组织+账簿+期间+类型+凭证号+起止日）去重，
    每个身份登记全部原行号和标准化后的身份字段，供回填逐原行核对与写入。
    """
    路径 = Path(路径)
    if 路径.suffix.lower() in (".json", ".jsonl"):
        raise ValueError(f"{路径.name} 是 JSON 任务清单，不属于 Excel 抽凭清单；"
                         f"旧 JSON 清单请直接交给固定入口处理，不受本模块影响")
    if 路径.suffix.lower() not in (".xlsx", ".xlsm"):
        raise ValueError(f"抽凭清单须是 .xlsx 工作簿，收到的是 {路径.name}")
    if not 路径.is_file():
        raise ValueError(f"找不到抽凭清单：{路径}")
    簿 = load_workbook(路径, keep_vba=路径.suffix.lower() == ".xlsm")
    try:
        表 = _选工作表(簿)
        表头 = _表头(表)
        缺列 = [名 for 名 in 必需列 if 名 not in 表头]
        if 缺列:
            raise ValueError("抽凭清单缺少必需列：" + "、".join(缺列)
                             + "；表头须含核算组织、账簿类型、期间、记账日期、凭证类型、凭证号")
        任务列表 = []
        回填映射 = {}
        账簿集 = set()
        for 行号, 行 in enumerate(表.iter_rows(min_row=2), 2):
            组织 = _文本值(行[表头["核算组织"] - 1], "核算组织", 行号)
            账簿 = _文本值(行[表头["账簿类型"] - 1], "账簿类型", 行号)
            期间 = _期间标准化(_文本值(行[表头["期间"] - 1], "期间", 行号), 行号)
            记账日 = _日期标准化(行[表头["记账日期"] - 1], 行号)
            类型 = _文本值(行[表头["凭证类型"] - 1], "凭证类型", 行号)
            凭证号 = _凭证号标准化(行[表头["凭证号"] - 1], 行号)
            状态值 = None
            if "状态" in 表头:
                原始状态 = 行[表头["状态"] - 1].value
                if isinstance(原始状态, str) and 原始状态.strip() in 凭证状态集:
                    状态值 = 原始状态.strip()
            键 = _身份键(组织, 账簿, 期间, 类型, 凭证号, 记账日, 记账日)
            if 键 not in 回填映射:
                回填映射[键] = {"行号": [], "组织": 组织, "账簿": 账簿, "期间": 期间,
                              "凭证类型": 类型, "凭证号": 凭证号, "起日": 记账日, "止日": 记账日}
                账簿集.add(账簿)
                for 附件名, 选项 in (("影像", {"下载原件": True, "合并阅读件": True}),
                                ("发票", {"保存票面": True}),
                                ("回单", {"下载原件": True})):
                    任务 = {"功能": "凭证", "组织": 组织, "账簿": 账簿, "期间": 期间,
                          "起日": 记账日, "止日": 记账日, "凭证类型": 类型, "凭证号": 凭证号,
                          "附件": 附件名, **选项}
                    if 状态值:
                        任务["状态"] = 状态值
                    任务列表.append(任务)
            回填映射[键]["行号"].append(行号)
        if len(账簿集) > 1:
            for 任务 in 任务列表:
                任务["文件名含账簿"] = True
        return 任务列表, 回填映射
    finally:
        簿.close()


@contextmanager
def _原簿锁(路径):
    """同一原簿的读改存全程持锁；进程崩溃时系统自动释放，不产生死锁。"""
    锁文件 = 路径.with_name(路径.name + ".抽凭锁")
    f = open(锁文件, "a+b")
    try:
        f.seek(0, os.SEEK_END)
        if f.tell() == 0:
            f.write(b"\0")
            f.flush()
        f.seek(0)
        try:
            msvcrt.locking(f.fileno(), msvcrt.LK_NBLCK, 1)
        except OSError:
            raise ValueError("抽凭清单原簿正被其他回填进程占用（如上次回填未正常退出），"
                             "已停止本次回填；确认无其他程序使用后可重试") from None
        try:
            yield
        finally:
            try:
                f.seek(0)
                msvcrt.locking(f.fileno(), msvcrt.LK_UNLCK, 1)
            except OSError:
                pass
    finally:
        f.close()


def _备份原簿(路径, 原字节):
    时间戳 = datetime.now().strftime("%Y%m%d_%H%M%S")
    备份目录 = 备份根 / f"星瀚抽凭_{时间戳}"
    if 备份目录.exists():
        # 同秒重跑不覆盖上一次的备份，另开带随机后缀的目录。
        备份目录 = 备份根 / f"星瀚抽凭_{时间戳}_{uuid4().hex[:6]}"
    备份目录.mkdir(parents=True, exist_ok=True)
    备份文件 = 备份目录 / 路径.name
    备份文件.write_bytes(原字节)
    if sha256(备份文件.read_bytes()).hexdigest() != sha256(原字节).hexdigest():
        # 备份不可信时不删除任何文件，保留现场供人工核对。
        raise ValueError("备份校验不一致，已停止回填以保护原簿：" + str(备份文件))
    return 备份文件


def _读任务记录(清单文件, 入口):
    """读本轮任务清单，按（完整身份+附件类别）取每类最新一条记录作为当前有效状态。"""
    当前入口 = _入口文本(入口) if 入口 else None
    记录组 = {}
    for 行号, 原始行 in enumerate(清单文件.read_bytes().splitlines(), 1):
        try:
            行 = 原始行.decode("utf-8-sig" if 行号 == 1 else "utf-8")
        except UnicodeDecodeError:
            raise ValueError(f"任务清单 {清单文件} 第 {行号} 行无法解码，请先人工核对；本次未回填任何内容") from None
        if not 行.strip():
            continue
        try:
            记录 = json.loads(行)
        except ValueError as 解析错误:
            raise ValueError(f"任务清单 {清单文件} 第 {行号} 行无法完整解析（{解析错误}）；"
                             f"请先人工核对；本次未回填任何内容") from None
        if not isinstance(记录, dict):
            raise ValueError(f"任务清单 {清单文件} 第 {行号} 行不是有效的任务记录对象；请先人工核对；本次未回填任何内容")
        来源 = 记录.get("业务入口")
        if 当前入口 and (not 来源 or 来源 != 当前入口):
            continue
        范围 = 记录.get("范围")
        if not isinstance(范围, dict) or 范围.get("附件") not in 附件三类:
            continue
        try:
            键 = _身份键(_范围文本(范围["组织"]), _范围文本(范围["账簿"]),
                     _范围期间(范围["期间"]), _范围文本(范围["凭证类型"]),
                     _范围文本(范围["凭证号"]), _范围文本(范围.get("起日")), _范围文本(范围.get("止日")))
        except (KeyError, TypeError, ValueError):
            continue
        # 文件按行序追加，后写的记录覆盖先写的，即当前有效状态。
        记录组.setdefault(键, {})[范围["附件"]] = 记录
    return 记录组


def _范围文本(值):
    if not isinstance(值, str):
        raise ValueError("任务记录范围字段须为文本")
    return 值.strip()


def _范围期间(值):
    try:
        return _期间标准化(_范围文本(值), 0)
    except ValueError:
        return _范围文本(值)


def _文件可信(项, 输出目录):
    """归档部件须位于指定输出目录内，实际文件存在且字节摘要与登记一致。"""
    if not isinstance(项, dict):
        return False
    文件, 摘要 = 项.get("文件"), 项.get("摘要")
    if not isinstance(文件, str) or not isinstance(摘要, str) or not 文件:
        return False
    try:
        路径 = Path(文件)
        if not 路径.is_absolute() or not 路径.resolve().is_relative_to(Path(输出目录).resolve()):
            return False
        return 路径.is_file() and sha256(路径.read_bytes()).hexdigest() == 摘要
    except OSError:
        return False


def _类别状态(记录, 输出目录):
    """单类任务记录 -> (并列状态, 是否已有可信取得)。

    完成只认指定输出目录内、摘要一致的实际文件，任何文字声明不作为完成依据；
    明确无附件只来自页面业务文字；其余按失败或未执行留证，绝不当作已下载。
    """
    项们 = [项 for 键 in ("原件清单", "票面清单")
          if isinstance(记录.get(键), list) for 项 in 记录[键] if isinstance(项, dict)]
    合并 = [记录.get("合并阅读件")] if isinstance(记录.get("合并阅读件"), dict) else []
    取得 = any(_文件可信(项, 输出目录) for 项 in 项们 + 合并)
    项失败 = any(项.get("失败") for 项 in 项们 + 合并)
    状态 = 记录.get("状态")
    if 状态 == "已归档且完整":
        return ("已归档且完整", True) if 取得 else ("失败", False)
    if 状态 == "网页明确无附件":
        return ("网页明确无附件", False)
    if 状态 == "失败":
        return ("失败", 取得)
    if 状态 == "未执行":
        return ("未执行", False)
    if 状态 is not None:
        return ("失败", 取得)
    # 旧格式记录：先看失败迹象，再认可信文件证据。
    if 记录.get("失败") or 记录.get("停批") or 项失败:
        return ("失败", 取得)
    if 取得:
        return ("已归档且完整", True)
    结果 = 记录.get("结果")
    if isinstance(结果, str) and 结果.strip() in 明确无附件结果:
        return ("网页明确无附件", False)
    return ("失败", 取得)


def _凭证下载情况(类别记录, 输出目录):
    """同一身份三类附件的记录 -> 「下载情况」列四值之一。"""
    if not 类别记录:
        return "未下载"
    状态们 = [_类别状态(记录, 输出目录) for 记录 in 类别记录.values()]
    态集 = {态 for 态, _ in 状态们}
    有取得 = any(取 for _, 取 in 状态们)
    不完整 = len(类别记录) < 3 or "未执行" in 态集
    if "失败" in 态集:
        return "未下载完整" if 有取得 else "未下载"
    if "已归档且完整" in 态集:
        return "未下载完整" if 不完整 else "已下载"
    if "网页明确无附件" in 态集:
        return "未下载" if 不完整 else "该凭证无附件"
    return "未下载"


def _定位下载情况列(表):
    已有 = [列 for 列, 单元格 in enumerate(next(表.iter_rows(min_row=1, max_row=1)), 1)
          if isinstance(单元格.value, str) and 单元格.value.strip() == 下载情况列名]
    if len(已有) > 1:
        raise ValueError("抽凭清单出现多个「下载情况」列，无法确定回填位置，请人工整理后重试")
    if 已有:
        return 已有[0]
    表头列 = [列 for 列, 单元格 in enumerate(next(表.iter_rows(min_row=1, max_row=1)), 1)
            if 单元格.value not in (None, "")]
    新列 = (max(表头列) if 表头列 else 0) + 1
    表.cell(row=1, column=新列).value = 下载情况列名
    return 新列


def _核对原行(表, 表头, 回填映射):
    上限 = 表.max_row
    for 键, 项 in 回填映射.items():
        for 行号 in 项["行号"]:
            if 行号 > 上限:
                raise ValueError(f"回填映射的第 {行号} 行超出当前工作表行数，清单与读取时相比已被改动；本次未回填任何内容")
            现号 = _凭证号标准化(表.cell(row=行号, column=表头["凭证号"]), 行号)
            现组织 = 表.cell(row=行号, column=表头["核算组织"]).value
            if 现号 != 项["凭证号"] or not isinstance(现组织, str) or 现组织.strip() != 项["组织"]:
                raise ValueError(f"抽凭清单第 {行号} 行内容与读取时不一致（现凭证号 {现号}，"
                                 f"映射凭证号 {项['凭证号']}），清单可能已被改动；本次未回填任何内容")


def 回填抽凭清单(路径, 回填映射, 输出目录, *, 入口=None):
    """核实当前有效状态后按原行回填唯一「下载情况」列，备份并原子保存回原簿。

    从输出目录的本轮任务清单 JSONL 核实状态；入口给定时不采用其他来源的记录。
    任一环节异常都不得把凭证标成「该凭证无附件」，并在写盘前中止。
    """
    路径 = Path(路径)
    输出目录 = Path(输出目录)
    if not 路径.is_file():
        raise ValueError(f"找不到抽凭清单原簿：{路径}")
    if not isinstance(回填映射, dict) or not 回填映射:
        raise ValueError("回填映射须来自读取抽凭清单的返回值")
    清单文件 = 输出目录 / 任务清单文件名
    if not 清单文件.is_file():
        raise ValueError(f"输出目录下没有本轮任务清单 {清单文件}，无法核实下载情况；本次未回填任何内容")
    记录组 = _读任务记录(清单文件, 入口)
    with _原簿锁(路径):
        原字节 = 路径.read_bytes()
        原摘要 = sha256(原字节).hexdigest()
        簿 = load_workbook(路径, keep_vba=路径.suffix.lower() == ".xlsm")
        # 临时文件名带随机后缀：绝不覆盖或删除用户目录里已有的同名文件。
        临时 = 路径.with_name(f"{路径.name}.回填临时_{uuid4().hex[:12]}.xlsx")
        try:
            表 = _选工作表(簿)
            表头 = _表头(表)
            缺列 = [名 for 名 in 必需列 if 名 not in 表头]
            if 缺列:
                raise ValueError("抽凭清单缺少必需列：" + "、".join(缺列))
            _核对原行(表, 表头, 回填映射)
            列号 = _定位下载情况列(表)
            统计 = {}
            for 键, 项 in 回填映射.items():
                情况 = _凭证下载情况(记录组.get(键, {}), 输出目录)
                统计[情况] = 统计.get(情况, 0) + len(项["行号"])
                for 行号 in 项["行号"]:
                    表.cell(row=行号, column=列号).value = 情况
            备份文件 = _备份原簿(路径, 原字节)
            try:
                簿.save(临时)
                if sha256(路径.read_bytes()).hexdigest() != 原摘要:
                    raise ValueError("保存前发现抽凭清单原簿已被其他程序修改，"
                                     "为避免覆盖他人改动本次不保存；请核对后重试")
                os.replace(临时, 路径)
            finally:
                if 临时.exists():
                    try:
                        临时.unlink()
                    except OSError:
                        pass
        finally:
            簿.close()
    return {"备份": str(备份文件), "回填行数": sum(统计.values()), "状态统计": 统计}
