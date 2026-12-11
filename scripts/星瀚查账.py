"""在当前登录的星瀚网页中串行取数，校验工作簿后保存。"""

import argparse
from base64 import b64decode
from collections import Counter
from datetime import datetime
from decimal import Decimal
from hashlib import sha256
from io import BytesIO
import json
import os
from pathlib import Path
import re
from shutil import which
from subprocess import list2cmdline, run, TimeoutExpired
import ctypes
from ctypes import wintypes
import sys
from tempfile import TemporaryDirectory
from threading import Event, Lock, Thread
from time import monotonic, sleep
from urllib.parse import parse_qs, urlsplit
from uuid import uuid4
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile, ZipFile

from openpyxl import Workbook, load_workbook

from 归档凭证附件 import 两位正数, 文件名字段, 归档


功能 = {
    "凭证": ("gl_voucher", "列表"),
    "模式凭证": ("gl_templatevoucher", "树形列表"),
    "凭证汇总表": ("gl_vouchersummary", "报表"),
    "余额结转清单": ("gl_balance_carry_over", "报表"),
    "科目余额表": ("gl_rpt_accountbalance", "报表"),
    "总分类账": ("gl_rpt_generalledger", "报表"),
    "明细分类账": ("gl_rpt_subledger", "报表"),
    "日报表": ("gl_rpt_daily", "日期报表"),
    "核算维度余额表": ("gl_rpt_assistbalance", "维度报表"),
    "辅助核算维度余额表": ("gl_rpt_assistactbalance", "维度报表"),
    "辅助总账": ("gl_assisttotal", "维度报表"),
    "辅助明细账": ("gl_rpt_subsidiaryledger", "维度报表"),
    "多组织辅助明细账": ("t_rpt_aux_subledger", "维度报表"),
    "多栏账": ("gl_rpt_multcolumnaccount", "方案报表"),
    "调汇历史信息表": ("gl_rpt_adjustrate", "报表"),
    "多维数据分析表": ("gl_rpt_accbalance_qing", "分析"),
    "新旧科目余额对照表": ("gl_rpt_balance_accountref", "报表"),
    "现金流量查询": ("gl_cashflowlist", "列表"),
    "现金流量表": ("gl_rpt_cashflow", "报表"),
    "账龄分析表": ("gl_rpt_agingschedule", "账龄"),
    # 跨期序时账的校验与导出在星瀚原生序时账模块，此处登记仅为 --列功能 枚举与预检兜底。
    "跨期序时账": ("gl_voucher", "列表"),
}

别名 = {"序时账": "凭证", "现流明细": "现金流量查询", "现金流量明细": "现金流量查询", "多维分析": "多维数据分析表",
      "账龄": "账龄分析表", "总账": "总分类账", "余额表": "科目余额表", "明细账": "明细分类账"}
凭证状态集 = ("暂存", "已提交", "已审核", "已作废")
任务字段 = {"功能", "组织", "账簿", "期间", "开始期间", "结束期间", "起日", "止日", "记账截止", "账龄截止",
          "科目", "维度", "方案", "日期预设", "状态", "凭证类型", "凭证号", "附件", "下载原件", "保存票面", "发票号",
          "合并阅读件", "文件名含账簿"}


def 校验任务(输入):
    if not isinstance(输入, dict):
        raise ValueError("每项任务须为一个对象")
    未知字段 = 输入.keys() - 任务字段
    if 未知字段:
        raise ValueError("任务含固定入口未支持的条件：" + "、".join(sorted(未知字段)))
    任务 = {k: v.strip() if isinstance(v, str) else v for k, v in 输入.items()}
    名称 = 任务.get("功能", "")
    if not isinstance(名称, str):
        raise ValueError("功能须以文本填写单项功能名称")
    名称 = 别名.get(名称, 名称)
    if 名称 == "跨期序时账":
        # 接线并行专属模块：任务校验与导出都在星瀚原生序时账，主入口只接收原生字节另存。
        from 星瀚原生序时账 import 校验序时账任务
        return 校验序时账任务(输入)
    if 名称 not in 功能:
        raise ValueError("功能不在总账目录中")
    if "状态" in 任务:
        if 名称 != "凭证":
            raise ValueError("状态筛选仅支持凭证列表")
        状态 = 任务["状态"]
        if 状态 != "全部":
            状态 = [状态] if isinstance(状态, str) else 状态
            if not isinstance(状态, list) or not 状态 or any(
                    not isinstance(项, str) or 项 not in 凭证状态集 for 项 in 状态):
                raise ValueError("凭证状态须填写全部，或从暂存、已提交、已审核、已作废中选择一项或多项")
            任务["状态"] = list(dict.fromkeys(状态))
    if not 任务.get("组织"):
        raise ValueError("请填写核算组织全称")
    _, 类别 = 功能[名称]
    for 字段 in ("组织", "账簿", "期间", "开始期间", "结束期间", "起日", "止日", "记账截止", "账龄截止",
              "科目", "维度", "方案", "凭证类型", "凭证号"):
        if 字段 in 任务 and not isinstance(任务[字段], str):
            raise ValueError(f"任务条件「{字段}」须以文本填写")
    for 字段 in ("期间", "开始期间", "结束期间"):
        if 任务.get(字段):
            匹配 = re.fullmatch(r"([1-9][0-9]{3})年(?:第)?0*([1-9][0-9]?)期", 任务[字段])
            if not 匹配:
                raise ValueError("期间应写成对应的会计年份和期数")
            任务[字段] = f"{匹配[1]}年{匹配[2]}期"
    # 先核对当前固定入口真正支持的条件组合，避免任务记录里留下实际没有执行的范围。
    期间组 = ("期间", "开始期间", "结束期间")
    if 类别 == "树形列表":
        未支持 = [f for f in 期间组 + ("起日", "止日", "记账截止", "账龄截止") if 任务.get(f)]
        if 未支持:
            raise ValueError("模式凭证清单页未支持会计期间或日期条件：" + "、".join(未支持))
    elif 类别 == "账龄":
        未支持 = [f for f in 期间组 + ("起日", "止日") if 任务.get(f)]
        if 未支持:
            raise ValueError("账龄分析表只支持记账截止和账龄截止，未支持的条件：" + "、".join(未支持))
    elif 类别 == "日期报表":
        未支持 = [f for f in 期间组 + ("记账截止", "账龄截止") if 任务.get(f)]
        if 未支持:
            raise ValueError("日报表只支持记账起止日期，未支持的条件：" + "、".join(未支持))
    elif 类别 == "列表":
        未支持 = [f for f in ("开始期间", "结束期间", "记账截止", "账龄截止") if 任务.get(f)]
        if 未支持:
            raise ValueError("固定列表只接收单会计期间，未支持的条件：" + "、".join(未支持))
    else:
        未支持 = [f for f in ("起日", "止日", "记账截止", "账龄截止") if 任务.get(f)]
        if 未支持:
            raise ValueError("该账表按会计期间取数，未支持的条件：" + "、".join(未支持))
    if "日期预设" in 任务 and 类别 != "列表":
        raise ValueError("日期预设仅用于凭证和现流明细列表")
    if 类别 not in ("日期报表", "账龄", "树形列表", "专用"):
        if 任务.get("期间") and (任务.get("开始期间") or 任务.get("结束期间")):
            raise ValueError("会计期间与起止期间只能选择一种写法")
        if bool(任务.get("开始期间")) != bool(任务.get("结束期间")):
            raise ValueError("起止期间须成对填写开始期间和结束期间")
        期序 = lambda 字段: tuple(int(数) for 数 in re.findall(r"[0-9]+", 任务[字段]))
        if 任务.get("开始期间") and 期序("开始期间") > 期序("结束期间"):
            raise ValueError("开始期间不能晚于结束期间")
        if not 任务.get("期间") and not (任务.get("开始期间") and 任务.get("结束期间")):
            raise ValueError("请填写会计期间或者起止期间")
    if 类别 == "列表" and not 任务.get("期间"):
        raise ValueError("分页列表须为每项任务明确一个会计期间")
    if 任务.get("科目") and 类别 in ("列表", "树形列表"):
        raise ValueError("固定列表入口未支持按科目筛选，请改用对应的明细账或页面筛选")
    if not 任务.get("附件") and (任务.get("凭证类型") or 任务.get("凭证号")):
        raise ValueError("固定入口的凭证号筛选用于指定凭证的附件查看")
    日期字段 = ("记账截止", "账龄截止") if 类别 == "账龄" else (
        ("起日", "止日") if 类别 == "日期报表" or (类别 == "列表" and (任务.get("起日") or 任务.get("止日"))) else ())
    日期值 = []
    for 字段 in 日期字段:
        try:
            日期 = datetime.strptime(任务.get(字段, ""), "%Y-%m-%d")
            if 日期.strftime("%Y-%m-%d") != 任务[字段]:
                raise ValueError("日期格式不统一")
            日期值.append(日期)
        except (TypeError, ValueError):
            raise ValueError(f"请填写有效的{字段}，格式为年-月-日") from None
    if len(日期值) == 2 and 日期值[0] > 日期值[1]:
        raise ValueError("日期起点晚于终点")
    if 类别 == "列表" and 日期值 and "日期预设" in 任务:
        raise ValueError("记账起止日期与日期预设只能二选一")
    if "日期预设" in 任务 and 任务["日期预设"] not in ("本期", "上一期"):
        raise ValueError("日期预设须填写本期或上一期")
    if 名称 == "凭证" and not 日期值 and "日期预设" not in 任务:
        raise ValueError("凭证任务请填写日期预设或成对的起日和止日")
    if 类别 == "维度报表" and not 任务.get("维度"):
        raise ValueError("请填写核算维度")
    if 类别 == "方案报表" and not 任务.get("方案"):
        raise ValueError("请填写多栏账方案")
    if 任务.get("附件"):
        if 名称 != "凭证" or 任务["附件"] not in ("影像", "发票", "回单"):
            raise ValueError("附件类型须为凭证影像、发票或回单")
        if not all(任务.get(key) for key in ("账簿", "凭证类型", "凭证号", "期间")):
            raise ValueError("查看附件需要账簿、期间、凭证类型和完整号码")
    if "下载原件" in 任务:
        if type(任务["下载原件"]) is not bool:
            raise ValueError("下载原件须填布尔值")
        if 任务["下载原件"] and 任务.get("附件") not in ("回单", "影像"):
            raise ValueError("下载原件仅支持归档银行回单和凭证影像")
    if "合并阅读件" in 任务:
        if type(任务["合并阅读件"]) is not bool or (
            任务["合并阅读件"] and (任务.get("附件") != "影像" or not 任务.get("下载原件"))
        ):
            raise ValueError("合并阅读件须使用布尔值，开启时须下载凭证影像原件")
    if "文件名含账簿" in 任务:
        if type(任务["文件名含账簿"]) is not bool or (任务["文件名含账簿"] and not 任务.get("附件")):
            raise ValueError("文件名含账簿须使用布尔值，开启时须指定附件类型")
    if "保存票面" in 任务:
        if type(任务["保存票面"]) is not bool or (任务["保存票面"] and 任务.get("附件") != "发票"):
            raise ValueError("保存票面须使用布尔值，开启时附件须为发票")
    if "发票号" in 任务 and (not 任务.get("保存票面") or not isinstance(任务["发票号"], str) or not 任务["发票号"]):
        raise ValueError("发票号用于指定要保存的完整票号，须以文本填写")
    任务["功能"] = 名称
    return 任务


金额字段 = {"debitlocal", "creditlocal", "debitlocamount", "creditlocamount", "maincfamount", "suppcfamount",
          "amount", "yearamount", "beginlocal", "endlocal", "yeardebitlocal", "yearcreditlocal"}
金额格式 = re.compile(r"^([-−]?)\s*[￥¥]\s*([-−]?[0-9,]+(?:\.[0-9]+)?)$")


def 单元格值(字段, 值):
    if 值 is None or 值 == "":
        return None
    if 字段 in {"bookeddate", "bizdate", "issuetime"}:
        if isinstance(值, list):
            值 = 值[0] if 值 else None
        if 值 is None or (isinstance(值, str) and not 值.strip()):
            return None
        try:
            return datetime.fromisoformat(值)
        except ValueError:
            return 值
    if isinstance(值, list) and 字段 in {"assgrp", "maincfassgrp"}:
        项目 = [f"{项['alias']}：{项['v'][1]}" for 项 in 值 if isinstance(项, dict) and 项.get("alias")
              and isinstance(项.get("v"), list) and len(项["v"]) > 1 and 项["v"][1]]
        return "、".join(项目) or None
    if isinstance(值, list) and 字段 in 金额字段 and len(值) == 2 and isinstance(值[1], (int, float)):
        return None if 值[0] is None else Decimal(str(值[1]))
    if isinstance(值, list):
        值 = 值[0] if 值 else None
    if isinstance(值, str) and 字段 in 金额字段 and (匹配 := 金额格式.fullmatch(值.strip())):
        return Decimal("".join(匹配.groups()).replace(",", "").replace("−", "-"))
    if 值 is None or isinstance(值, (str, int, float, bool)):
        return 值
    raise ValueError(f"遇到无法无损写入的列 {字段}")


def 生成工作簿(名称, 数据):
    列, 行 = 数据["columns"], 数据["rows"]
    if len(行) != 数据["total"] or any(len(条) != len(列) for 条 in 行):
        raise ValueError("实际数据行数或列数与来源不一致")
    if not 列:
        raise ValueError("查询缺少已核实的表头")
    表头 = [标题 for _, 标题 in 列]
    原表 = Workbook()
    页 = 原表.active
    页.title = 名称
    页.append(表头)
    处理后 = []
    for 行号, 条 in enumerate(行, 2):
        新行 = [单元格值(字段, 值) for (字段, _), 值 in zip(列, 条, strict=True)]
        处理后.append(新行)
        for 列号, 值 in enumerate(新行, 1):
            格 = 页.cell(行号, 列号, 值)
            if isinstance(值, str):
                格.data_type = "s"
    页.freeze_panes = "A2"
    with BytesIO() as 文件:
        原表.save(文件)
        文件.seek(0)
        回读 = load_workbook(文件, read_only=True, data_only=True)
        try:
            实际行 = 回读.active.values
            if next(实际行) != tuple(表头):
                raise ValueError("工作簿回读表头不一致")
            for 已写, 实际 in zip(处理后, 实际行, strict=True):
                for a, b in zip(已写, 实际, strict=True):
                    if isinstance(a, (Decimal, float)):
                        相同 = b is not None and abs(Decimal(str(a)) - Decimal(str(b))) < Decimal("0.000001")
                    else:
                        相同 = a == b
                    if not 相同:
                        raise ValueError("工作簿回读数据不一致")
        finally:
            回读.close()
        return 文件.getvalue()


def 写入暂存(暂存, 内容):
    with 暂存.open("xb") as f:
        f.write(内容)
        f.flush()
        os.fsync(f.fileno())


def 落盘工作簿(目录, 名称, 内容):
    """沿用附件归档的同卷暂存办法：写完整后再发布，中断时不留半成品，不覆盖同名成果。"""
    目标 = 目录 / 名称
    if 目标.exists():
        raise FileExistsError("输出位置已有同名文件，请先核对现有成果")
    with TemporaryDirectory(dir=目录) as 暂存目录:
        暂存 = Path(暂存目录) / 名称
        写入暂存(暂存, 内容)
        # Windows 同目录重命名；发布前已确认目标不存在，不会顶掉已登记成果。
        暂存.rename(目标)
    return 目标


def 启动命令():
    npm = which("opencli")
    安装目录 = [Path(npm).parent] if npm else []
    if os.environ.get("APPDATA"):
        安装目录.append(Path(os.environ["APPDATA"]) / "npm")
    node = which("node")
    for 目录 in 安装目录:
        包 = 目录 / "node_modules" / "@jackwener" / "opencli"
        if node and (包 / "package.json").is_file():
            配置 = json.loads((包 / "package.json").read_text(encoding="utf-8-sig"))
            入口 = 包 / 配置["bin"]["opencli"]
            if 入口.is_file():
                return [node, str(入口)]
    if npm and Path(npm).suffix.lower() == ".exe":
        return [npm]
    raise ValueError("未找到可以直接运行的 OpenCLI。先按技能说明连接并检查本机安装")


class 批次中断(ValueError):
    pass


class 浏览器通信异常(ValueError):
    pass


# 全局类错误：无法证明账簿全局环境正确时停批并保留未执行，防止错账；其余按个别失败留证继续。
全局错误前缀 = (
    "后台页面身份不符", "筛选条件未全部生效", "当前页面无法核实字段",
    "查询接口返回异常状态", "分批取数的查询身份发生改变", "分页表头映射发生变化",
    "分页总行数发生改变", "重叠页的数据不一致", "列表分批结果包含重复行",
    "没有取齐本次查询的实际行", "缺少当前查询的表头映射", "缺少已经取齐的凭证列表",
    "列表回读组织、账簿或期间与任务不一致", "列表实际凭证状态与任务筛选不一致",
    "列表实际记账日期超出本次约定区间", "当前工作配置未能确认连接", "自有标签或会话未确认关闭",
)


def 全局错误(文案):
    return isinstance(文案, str) and 文案.startswith(全局错误前缀)


def 脱敏文本(文本):
    """错误原文保留报错实质，掩去网址查询串、签名值与账号凭据。"""
    文本 = re.sub(r"\s+", " ", str(文本 or "")).strip()

    def 掩码地址(匹配):
        u = urlsplit(匹配.group(0))
        主机 = u.hostname or ""
        if ":" in 主机:
            主机 = f"[{主机}]"
        if u.port:
            主机 += f":{u.port}"
        if u.username or u.password:
            主机 = "***@" + 主机
        查询 = ""
        if u.query:
            查询 = "?" + "&".join(f"{项.split('=')[0]}=***" for 项 in u.query.split("&") if 项)
        return f"{u.scheme}://{主机}{u.path}{查询}"

    return re.sub(r"https?://[^\s\"'<>）)】]+", 掩码地址, 文本)


# 「网页明确无附件」只认页面业务文字的精确口径；失败永不记为无附件。
无附件结果 = ("当前凭证无影像", "当前凭证的影像入口提示无影像", "该凭证无关联发票",
          "金蝶提示当前凭证没有可调阅的归档", "该凭证的归档清单没有银行回单",
          "当前凭证的上游单据没有关联电子回单")


def 记录状态(记录):
    """任务记录并列状态 ∈ {已归档且完整, 网页明确无附件, 失败, 未执行}。"""
    附件 = [*记录.get("原件清单", []), *记录.get("票面清单", [])]
    if 记录.get("合并阅读件"):
        附件.append(记录["合并阅读件"])
    if 记录.get("失败") or any(项.get("失败") for 项 in 附件):
        return "失败"
    if 记录.get("结果") in 无附件结果:
        return "网页明确无附件"
    return "已归档且完整"


def 注册浏览器路径():
    """Windows 登记的 Edge 可执行路径（App Paths 注册表，只读）；未登记返回 None。"""
    import winreg
    for 视图 in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        try:
            with winreg.OpenKey(视图, r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\msedge.exe") as 键:
                值 = winreg.QueryValueEx(键, None)[0]
                if isinstance(值, str) and 值.strip() and Path(值).is_file():
                    return Path(值)
        except OSError:
            continue
    return None


def 浏览器进程在线():
    """本机是否有 Edge 进程在运行：True/False；检测不可用时返回 None（不冒进）。"""
    try:
        查询 = run(["tasklist", "/FI", "IMAGENAME eq msedge.exe", "/FO", "CSV", "/NH"],
                 capture_output=True, encoding="utf-8", timeout=10)
    except (OSError, TimeoutExpired):
        return None
    return "msedge.exe" in (查询.stdout or "").lower()


def 边缘用户数据目录():
    return Path(os.environ.get("LOCALAPPDATA") or "") / "Microsoft" / "Edge" / "User Data"


def 唯一真实配置目录(用户数据目录):
    """Edge 自身 Local State 的 info_cache 里唯一真实配置目录；多个或读不到返回 None，不凭别名猜。"""
    try:
        with (用户数据目录 / "Local State").open(encoding="utf-8") as f:
            状态 = json.load(f)
    except (OSError, ValueError):
        return None
    目录组 = [k for k, v in ((状态.get("profile") or {}).get("info_cache") or {}).items()
            if isinstance(k, str) and k and k not in ("System Profile", "Guest Profile")]
    return 目录组[0] if len(目录组) == 1 else None


def 当前窗口站点名():
    """本进程所在窗口站点的名称；正常交互会话应为 WinSta0。"""
    用户32 = ctypes.windll.user32
    用户32.GetProcessWindowStation.restype = wintypes.HANDLE
    用户32.GetUserObjectInformationW.argtypes = [wintypes.HANDLE, ctypes.c_int, wintypes.LPVOID,
                                             wintypes.DWORD, ctypes.POINTER(wintypes.DWORD)]
    用户32.GetUserObjectInformationW.restype = wintypes.BOOL
    句柄 = 用户32.GetProcessWindowStation()
    缓冲 = ctypes.create_unicode_buffer(256)
    长度 = wintypes.DWORD()
    if not 句柄 or not 用户32.GetUserObjectInformationW(句柄, 2, 缓冲, ctypes.sizeof(缓冲), ctypes.byref(长度)):
        return ""
    return 缓冲.value


def 创建后台桌面():
    """在 WinSta0 下新建自用后台桌面（不切换当前输入桌面），承载后台 Edge；返回 (名称, 句柄)。"""
    if 当前窗口站点名().lower() != "winsta0":
        return "", None
    用户32 = ctypes.windll.user32
    用户32.CreateDesktopW.argtypes = [wintypes.LPCWSTR, wintypes.LPCWSTR, wintypes.LPVOID,
                                   wintypes.DWORD, wintypes.DWORD, wintypes.LPVOID]
    用户32.CreateDesktopW.restype = wintypes.HANDLE
    名称 = "XinghanAudit_" + uuid4().hex[:12]
    句柄 = 用户32.CreateDesktopW(名称, None, None, 0, 0x01FF, None)
    if not 句柄:
        return "", None
    return 名称, 句柄


def 释放后台桌面(句柄):
    """只释放本程序自建的后台桌面句柄；不触碰用户桌面与任何窗口。"""
    if not 句柄:
        return
    用户32 = ctypes.windll.user32
    用户32.CloseDesktop.argtypes = [wintypes.HANDLE]
    try:
        用户32.CloseDesktop(句柄)
    except OSError:
        pass


class 启动信息W(ctypes.Structure):
    _fields_ = [("cb", wintypes.DWORD), ("lpReserved", wintypes.LPWSTR), ("lpDesktop", wintypes.LPWSTR),
              ("lpTitle", wintypes.LPWSTR), ("dwX", wintypes.DWORD), ("dwY", wintypes.DWORD),
              ("dwXSize", wintypes.DWORD), ("dwYSize", wintypes.DWORD), ("dwXCountChars", wintypes.DWORD),
              ("dwYCountChars", wintypes.DWORD), ("dwFillAttribute", wintypes.DWORD), ("dwFlags", wintypes.DWORD),
              ("wShowWindow", wintypes.WORD), ("cbReserved2", wintypes.WORD),
              ("lpReserved2", ctypes.POINTER(ctypes.c_byte)), ("hStdInput", wintypes.HANDLE),
              ("hStdOutput", wintypes.HANDLE), ("hStdError", wintypes.HANDLE)]


class 进程信息W(ctypes.Structure):
    _fields_ = [("hProcess", wintypes.HANDLE), ("hThread", wintypes.HANDLE),
              ("dwProcessId", wintypes.DWORD), ("dwThreadId", wintypes.DWORD)]


class 进程标识:
    """CreateProcessW 返回的进程句柄与 PID；poll() 返回 None 表示仍在运行。"""

    def __init__(self, 句柄, pid):
        self.句柄 = 句柄
        self.pid = pid

    def poll(self):
        if not self.句柄:
            return None
        内核 = ctypes.windll.kernel32
        内核.GetExitCodeProcess.argtypes = [wintypes.HANDLE, ctypes.POINTER(wintypes.DWORD)]
        代码 = wintypes.DWORD()
        if not 内核.GetExitCodeProcess(self.句柄, ctypes.byref(代码)):
            return None
        return None if 代码.value == 0x00000103 else 代码.value  # 0x103 = STILL_ACTIVE

    def 结束(self):
        """关闭保留的进程句柄；只作用于本程序创建的进程。"""
        if self.句柄:
            内核 = ctypes.windll.kernel32
            内核.CloseHandle.argtypes = [wintypes.HANDLE]
            内核.CloseHandle(self.句柄)
            self.句柄 = None


def 隔离桌面创建进程(可执行, 参数组, 桌面名):
    """在自建后台桌面上创建进程：CreateProcessW 的 STARTUPINFOW.lpDesktop 指向该桌面
    （Python 的 subprocess.STARTUPINFO 动态属性不传给 Win32，必须走真实结构体）。
    返回 (进程标识, None)；失败返回 (None, Win32 错误码)。"""
    内核 = ctypes.windll.kernel32
    内核.CreateProcessW.argtypes = [wintypes.LPCWSTR, wintypes.LPWSTR, wintypes.LPVOID, wintypes.LPVOID,
                                 wintypes.BOOL, wintypes.DWORD, wintypes.LPVOID, wintypes.LPCWSTR,
                                 ctypes.POINTER(启动信息W), ctypes.POINTER(进程信息W)]
    内核.CreateProcessW.restype = wintypes.BOOL
    信息 = 启动信息W()
    信息.cb = ctypes.sizeof(信息)
    信息.lpDesktop = 当前窗口站点名() + "\\" + 桌面名
    进程信息 = 进程信息W()
    命令行 = ctypes.create_unicode_buffer(list2cmdline([str(可执行), *参数组]))
    ctypes.set_last_error(0)
    if not 内核.CreateProcessW(str(可执行), 命令行, None, None, False, 0, None,
                             str(Path(可执行).parent), ctypes.byref(信息), ctypes.byref(进程信息)):
        return None, ctypes.get_last_error()
    内核.CloseHandle.argtypes = [wintypes.HANDLE]
    内核.CloseHandle(进程信息.hThread)  # 主线程句柄用完即关；hProcess 保留用于生命周期与回收
    return 进程标识(进程信息.hProcess, 进程信息.dwProcessId), None


def 桌面内窗口归属(桌面句柄, pid):
    """只枚举自建桌面上的窗口，返回属于指定 pid 的窗口句柄；用户桌面不在枚举范围。"""
    用户32 = ctypes.windll.user32
    回调类型 = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
    用户32.EnumDesktopWindows.argtypes = [wintypes.HANDLE, 回调类型, wintypes.LPARAM]
    用户32.GetWindowThreadProcessId.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.DWORD)]
    结果 = []

    def 访问(窗口, 附加):
        归属 = wintypes.DWORD()
        用户32.GetWindowThreadProcessId(窗口, ctypes.byref(归属))
        if 归属.value == pid:
            结果.append(窗口)
        return True

    用户32.EnumDesktopWindows(桌面句柄, 回调类型(访问), 0)
    return 结果


def 请求关闭桌面进程(桌面句柄, 标识, 等待秒数=12):
    """有依据地释放本次唤起的 Edge：只向自建桌面上属于本进程的窗口发 WM_CLOSE 令其自然退出；
    超时仍未退出才终止本程序创建的进程，避免隐藏实例占用用户的后续浏览。"""
    if not 标识 or not 标识.句柄:
        return
    用户32 = ctypes.windll.user32
    用户32.PostMessageW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
    for 窗口 in 桌面内窗口归属(桌面句柄, 标识.pid):
        用户32.PostMessageW(窗口, 0x0010, 0, 0)  # WM_CLOSE
    结束 = monotonic() + 等待秒数
    while monotonic() < 结束 and 标识.poll() is None:
        sleep(0.5)
    if 标识.poll() is None:
        内核 = ctypes.windll.kernel32
        内核.TerminateProcess.argtypes = [wintypes.HANDLE, wintypes.UINT]
        内核.TerminateProcess(标识.句柄, 1)
        结束 = monotonic() + 5
        while monotonic() < 结束 and 标识.poll() is None:
            sleep(0.5)


class 批量进度:
    间隔秒数 = 300

    @staticmethod
    def 计数键(任务):
        if 任务.get("凭证号"):
            return tuple(任务.get(字段) for 字段 in ("组织", "账簿", "期间", "凭证类型", "凭证号"))
        return id(任务)

    def __init__(self, 队列):
        self.剩余 = Counter(self.计数键(任务) for 任务 in 队列)
        self.总数 = len(self.剩余)
        self.已处理 = 0
        self.失败项 = set()
        self.附件 = set()
        self.阶段 = "准备"
        self.当前范围 = {}
        self.上次时间 = monotonic()
        self.上次张数 = 0
        self.锁 = Lock()
        self.停止 = Event()
        self.线程 = Thread(target=self.等待汇报, daemon=True)

    def 开始项(self, 任务, 阶段):
        with self.锁:
            self.阶段 = 阶段
            字段 = ("功能", "组织", "账簿", "期间", "凭证类型", "凭证号", "附件")
            self.当前范围 = {k: 任务[k] for k in 字段 if k in 任务}

    def _发布(self, 事件, 原因=None):
        状态 = {"事件": 事件, "已处理": self.已处理, "总数": self.总数, "取得附件数": len(self.附件),
                "失败数": len(self.失败项), "阶段": self.阶段, "当前范围": self.当前范围}
        if 原因:
            状态["原因"] = 原因
        print(json.dumps(状态, ensure_ascii=False), file=sys.stderr, flush=True)
        self.上次时间 = monotonic()
        self.上次张数 = self.已处理

    def 完成项(self, 任务, 记录, *, 已处理=True):
        with self.锁:
            键 = self.计数键(任务)
            附件 = [*记录.get("原件清单", []), *记录.get("票面清单", [])]
            self.附件.update(项["文件"] for 项 in 附件 if 项.get("文件"))
            if 记录.get("失败") or any(项.get("失败") for 项 in 附件) or 记录.get("合并阅读件", {}).get("失败"):
                self.失败项.add(键)
            if 已处理:
                self.剩余[键] -= 1
                if self.剩余[键] == 0:
                    self.已处理 += 1
            if self.已处理 - self.上次张数 >= 10:
                self._发布("数量进度")

    def 按时汇报(self):
        with self.锁:
            if monotonic() - self.上次时间 >= self.间隔秒数:
                self._发布("定时进度")

    def 等待汇报(self):
        while not self.停止.is_set():
            with self.锁:
                剩余秒数 = max(0, self.上次时间 + self.间隔秒数 - monotonic())
            if self.停止.wait(剩余秒数):
                break
            self.按时汇报()

    def 通知停批(self, 原因):
        with self.锁:
            if not self.停止.is_set():
                self.停止.set()
                self._发布("停批", 原因)

    def 结束(self, 原因):
        if 原因:
            self.通知停批(原因)
        else:
            with self.锁:
                self.停止.set()
                self._发布("批次结束")
        self.线程.join()


class 会话:
    # 查看页子会话的稳定 ASCII 别名：会话名固定可读，类别到名字的映射不随意变化。
    查看会话别名 = {"凭证影像": "img", "归档原件": "arch", "发票票面": "ticket"}

    def __init__(self, 入口, 配置):
        self.入口 = 入口
        self.命令 = 启动命令()
        self.配置 = ["--profile", 配置] if 配置 else []
        # 批次单独持有列表会话；查看页各用独立有归属的子会话，全部 --window background 复用同一后台容器。
        self.前缀 = ["browser", "--session", "xinghan-" + uuid4().hex[:12], "--window", "background"]
        self.子会话前缀组 = {}
        self.页 = None
        self.当前页面 = None
        self.自有标签 = []
        self.查看标签 = {}
        self.列表页 = None
        self.已定位 = None
        self.已安装动作 = False
        self.已装辅助 = {}
        self.接口页 = None
        self.已唤起 = False
        self.桌面句柄 = None
        self.唤起进程 = None
        self.批量 = False
        self.网页程序 = Path(__file__).with_name("星瀚后台取数.js").read_text(encoding="utf-8-sig").strip()

    def 子会话前缀(self, 类别):
        if 类别 not in self.子会话前缀组:
            别名 = self.查看会话别名.get(类别, "view")
            self.子会话前缀组[类别] = ["browser", "--session",
                f"xinghan-{uuid4().hex[:12]}-{别名}", "--window", "background"]
        return self.子会话前缀组[类别]

    def 页面会话前缀(self, 页=None):
        """命令按标签归属路由：查看标签走其子会话，其余（含列表标签）走批次列表会话。"""
        页 = self.页 if 页 is None else 页
        for 类别, 查看页 in self.查看标签.items():
            if 查看页 == 页:
                return self.子会话前缀(类别)
        return self.前缀

    def 浏览器(self, *参数, 超时=35, 前缀=None):
        try:
            return self._执行浏览器命令([*(前缀 or self.页面会话前缀()), *参数],
                                    超时=超时, 关闭自有标签=参数 == ("close",))
        except 浏览器通信异常 as 错误:
            if self.批量:
                try:
                    self.验连接()
                except (OSError, ValueError):
                    raise 批次中断(f"{错误}。当前工作配置未能确认连接") from None
            raise

    def _执行浏览器命令(self, 参数, *, 超时, 关闭自有标签=False):
        环境 = os.environ | {"OPENCLI_WINDOW": "background"}
        if 关闭自有标签:
            环境["OPENCLI_CLOSE_OWNED_TAB"] = "1"
        try:
            r = run([*self.命令, *self.配置, *参数], capture_output=True, encoding="utf-8", timeout=超时, env=环境)
        except OSError:
            raise 浏览器通信异常("OpenCLI 无法启动，请核对程序入口") from None
        except TimeoutExpired:
            raise 浏览器通信异常("后台浏览器操作超时，当前项没有确认完成") from None
        try:
            结果 = json.loads(r.stdout)
        except ValueError:
            raise 浏览器通信异常("OpenCLI 未返回结构化结果，请检查连接") from None
        if not isinstance(结果, dict) or 结果.get("ok") not in (True, False):
            raise 浏览器通信异常("OpenCLI 未返回结构化结果，请检查连接")
        if not 结果["ok"]:
            # OpenCLI 错误信封官方含 message/hint；保留报错实质并脱敏（网址查询串、签名、凭据）。
            细节 = 结果.get("error") or {}
            代码 = 细节.get("code", "未知")
            说明 = 脱敏文本(细节.get("message"))
            提示 = 脱敏文本(细节.get("hint"))
            文案 = f"后台浏览器未完成操作，代码 {代码}"
            if 说明:
                文案 += f"：{说明[:300]}"
            if 提示:
                文案 += f"（提示：{提示[:200]}）"
            异常 = 批次中断 if 代码 in ("extension_not_connected", "profile_disconnected", "BROWSER_CONNECT") else ValueError
            raise 异常(文案)
        return 结果.get("data")

    def 验连接(self):
        结果 = self._执行浏览器命令(
            ["browser", "--window", "background", "chrome", "call", "windows.getAll", "[{}]"], 超时=12)
        if not isinstance(结果, list):
            raise 浏览器通信异常("当前工作配置未返回有效的浏览器连接结果")

    def 固定批量配置(self):
        if not self.配置:
            结果 = self._执行浏览器命令(["profile", "list"], 超时=8)
            if not isinstance(结果, dict):
                raise 浏览器通信异常("OpenCLI 未返回工作配置")
            在线 = [项["contextId"] for 项 in 结果.get("profiles", []) if 项.get("connected") and 项.get("contextId")]
            if not 在线 and self.唤起一次():
                结果 = self._执行浏览器命令(["profile", "list"], 超时=8)
                if not isinstance(结果, dict):
                    raise 浏览器通信异常("OpenCLI 未返回工作配置")
                在线 = [项["contextId"] for 项 in 结果.get("profiles", []) if 项.get("connected") and 项.get("contextId")]
            if len(在线) != 1:
                raise 批次中断("请用 --配置 指定已连接的星瀚工作配置")
            self.配置 = ["--profile", 在线[0]]
        try:
            self.验连接()
        except (OSError, ValueError) as 错误:
            # Edge 彻底关闭时按原工作配置后台唤起一次并核验连接；再失败按明确故障停批。
            if not self.唤起一次():
                raise 错误
            self.验连接()

    def 唤起一次(self):
        """Edge 彻底关闭后按获授权原配置无窗口唤起一次：不传网址、不创建配置、绝不前台；失败明确报障。"""
        if self.已唤起:
            return False
        self.已唤起 = True
        进程 = 浏览器进程在线()
        if 进程:
            raise 批次中断("Edge 正在运行但目标工作配置未连接；为不动现有窗口，本程序不重启浏览器、"
                         "也不在运行中的浏览器里新开窗口，请手动打开原工作配置后重试")
        if 进程 is None:
            raise 批次中断("无法确认 Edge 是否在运行（进程检测不可用），不能保证纯后台唤起；"
                         "请手动打开原工作配置后重试")
        路径 = 注册浏览器路径()
        if not 路径:
            raise 批次中断("本机登记表未找到 Edge 可执行文件，无法无窗口唤起；请手动打开原工作配置后重试")
        目录 = 唯一真实配置目录(边缘用户数据目录())
        if not 目录 or not (边缘用户数据目录() / 目录).is_dir():
            raise 批次中断("无法把工作配置关联到真实的 Edge 配置目录（本机存在多个配置目录或读不到 Edge 的 "
                         "Local State），不能凭别名猜目录启动；请手动打开原工作配置一次后重试")
        # 真机实证的组合：在自建隔离桌面正常启动 Edge（扩展自动重连、登录态有效、用户桌面新增窗口
        # 为 0）；--no-startup-window 在本机（未启用后台运行）约 2 秒退出，已知不可用，弃用。
        桌面名, 桌面句柄 = 创建后台桌面()
        if not 桌面名:
            raise 批次中断("创建后台隔离桌面失败（Win32 CreateDesktopW 或当前非交互会话），"
                         "无法纯后台唤起；请手动打开原工作配置后重试")
        self.桌面句柄 = 桌面句柄
        进程句柄, 失败码 = 隔离桌面创建进程(路径, [f"--profile-directory={目录}", "--no-first-run",
                                            "--new-window", self.入口], 桌面名)
        if not 进程句柄:
            raise 批次中断(f"隔离桌面启动 Edge 未完成（Win32 错误码 {失败码}）；"
                         "请手动打开原工作配置后重试")
        # 创建成功即登记所有权：后续任何成功/失败路径都由关闭()按这份原生进程标识回收，
        # 不再依赖局部变量；只作用于本次创建的 PID 与自建桌面，不触碰用户原有 Edge。
        self.唤起进程 = 进程句柄
        # 只被动等扩展重新连上 daemon，不激活任何窗口；进程提前退出即如实报障。
        结束 = monotonic() + 45
        while monotonic() < 结束:
            if 进程句柄.poll() is not None:
                raise 批次中断("隔离桌面上的 Edge 进程已退出，无法纯后台唤起；"
                             "请手动打开原工作配置一次后重试，排队项已保留")
            try:
                self.验连接()
                if not self.配置:
                    return True
                在线 = self._执行浏览器命令(["profile", "list"], 超时=8) or {}
                配置名 = self.配置[1]
                项组 = 在线.get("profiles") or []
                if any((项.get("contextId") == 配置名 or 项.get("alias") == 配置名) and 项.get("connected")
                       for 项 in 项组):
                    return True
            except (OSError, ValueError):
                pass
            sleep(1)
        raise 批次中断("Edge 已在隔离桌面启动，但工作配置未在预期时间内连接；"
                     "请手动打开原工作配置一次后重试，排队项已保留")

    def 验业务页(self, 标识):
        入口 = urlsplit(self.入口)
        截止 = monotonic() + 15
        while monotonic() < 截止:
            地址 = self.浏览器("eval", "--tab", self.页, "location.href", 超时=8)
            if (not 地址 or 地址 == "about:blank"
                    or re.fullmatch(r"(?:(?:edge|chrome)://newtab/?|chrome-extension://[^/]+/idle\.html(?:[?#].*)?)", 地址)):
                sleep(0.25)
                continue
            实际 = urlsplit(地址)
            参数 = parse_qs(实际.query)
            表单 = (参数.get("billFormId") or 参数.get("formId") or [""])[0]
            同源 = (实际.scheme, 实际.hostname, 实际.port or (443 if 实际.scheme == "https" else 80)) == (
                入口.scheme, 入口.hostname, 入口.port or (443 if 入口.scheme == "https" else 80))
            if 同源 and 实际.path == "/ierp/index.html" and 表单 == 标识:
                return
            raise 批次中断("后台页面身份不符，检查登录、网络和业务入口")
        raise 批次中断("星瀚业务页一直处于空白或过渡状态")

    def 打开(self, 标识, 类别):
        表单 = f"bos_list&billFormId={标识}&type=list" if 类别 == "列表" else (
            f"bos_treelist&billFormId={标识}&type=list" if 类别 == "树形列表" else 标识)
        if self.页 and self.当前页面 == 表单:
            return
        地址 = self.入口 + "index.html?formId=" + 表单
        if self.页:
            # 批内复用同一列表标签：换表单地址复位状态，不重建窗口和会话。
            self.导航(self.页, 地址, 中断=self.批量)
        else:
            self.页 = self.浏览器("tab", "new", 地址)["page"]
            self.登记(self.页)
        self.列表页 = self.页
        self.当前页面 = 表单
        self.已安装动作 = False
        self.已装辅助.clear()
        self.接口页 = None
        self.已定位 = None
        if self.批量:
            self.验业务页(标识)

    def 导航(self, 页, 地址, 超时=15, 中断=False):
        """在既有自有标签上换地址并等到地址生效；页面动作与辅助脚本按既有机制自动重装。

        中断为真时（批内列表标签），页面停在别处或一直空白按页面身份问题停批，
        与既有“后台页面身份不符”同口径；查看页沿用个别失败通道。
        """
        self.浏览器("eval", "--tab", 页, "location.href = " + json.dumps(地址), 前缀=self.页面会话前缀(页))
        结束 = monotonic() + 超时
        当前 = ""
        while monotonic() < 结束:
            try:
                当前 = self.浏览器("eval", "--tab", 页, "location.href", 超时=8,
                               前缀=self.页面会话前缀(页)) or ""
            except 批次中断:
                raise
            except (OSError, ValueError):
                当前 = ""  # 导航进行中页面暂时不可执行脚本，等下一轮再读地址。
            if 当前 == 地址:
                return
            sleep(0.25)
        异常 = 批次中断 if 中断 else ValueError
        if 当前 and not re.fullmatch(
                r"(?:(?:edge|chrome)://newtab/?|chrome-extension://[^/]+/idle\.html(?:[?#].*)?)", 当前):
            raise 异常("后台页面身份不符，检查登录、网络和业务入口；本次导航目标 " + 地址)
        raise 异常("标签未能在预期时间内完成地址导航")

    def 登记(self, 页):
        """登记会话自有标签；超过 4 个先关最早的非列表标签，列表标签保留。"""
        self.自有标签.append(页)
        while len(self.自有标签) > 4:
            for 旧 in self.自有标签:
                if 旧 != self.列表页:
                    break
            else:
                return
            self.自有标签.remove(旧)
            self.查看标签 = {k: v for k, v in self.查看标签.items() if v != 旧}
            self.浏览器("tab", "close", 旧)

    def 查看页(self, 类别, 地址):
        """批内自有查看页：每类一个标签、一个独立子会话，换地址导航复用；不关列表页，复用同一后台容器。"""
        页 = self.查看标签.get(类别)
        if 页:
            self.导航(页, 地址)
        else:
            页 = self.浏览器("tab", "new", 地址, 前缀=self.子会话前缀(类别))["page"]
            self.查看标签[类别] = 页
            self.登记(页)
        self.页 = 页
        self.已装辅助.pop(类别, None)
        self.接口页 = None
        return 页

    def 回列表页(self):
        """附件链结束或中断后，把页面动作与辅助脚本的目标切回列表标签。"""
        if self.列表页:
            self.页 = self.列表页

    def 页面接口(self):
        if self.接口页 == self.页:
            return
        程序 = Path(__file__).with_name("星瀚页面接口.js").read_text(encoding="utf-8-sig").strip()
        已就绪 = (
            r"!( !location.href || location.href === 'about:blank' || "
            r"/^chrome-extension:\/\/[^/]+\/idle\.html(?:[?#]|$)/i.test(location.href) || "
            r"/^(?:edge|chrome):\/\/newtab\/?$/i.test(location.href) )"
        )
        if self.浏览器("eval", "--tab", self.页, f"(window.__星瀚页面接口 = ({程序})(), {已就绪})"):
            self.接口页 = self.页

    def 安装函数(self, 名称, 源码, *, 超时=35):
        if len(源码) <= 12000:
            return f"({名称} = ({源码}))"
        for 索引, 起点 in enumerate(range(0, len(源码), 8000)):
            运算 = "=" if 索引 == 0 else "+="
            片段 = json.dumps(源码[起点:起点 + 8000], ensure_ascii=False)
            # 自执行函数可以避免 OpenCLI 2.0.3 把分片中的箭头误当成外层函数。
            self.浏览器("eval", "--tab", self.页,
                       f"(function () {{ window.__星瀚代码 {运算} {片段}; return true; }})()", 超时=超时)
        self.浏览器("eval", "--tab", self.页,
                   f"({名称} = (0, eval)('(' + window.__星瀚代码 + ')'), delete window.__星瀚代码, typeof {名称} === 'function')",
                   超时=超时)
        return None

    def 页面(self, 动作, **参数):
        self.页面接口()
        内容 = json.dumps({"动作": 动作, **参数}, ensure_ascii=False)
        调用 = f"window.__星瀚固定动作({内容})"
        if self.已安装动作:
            返回 = self.浏览器("eval", "--tab", self.页,
                             f'typeof window.__星瀚固定动作 === "function" ? {调用} : {{未安装动作:true}}')
            if 返回 and 返回.get("未安装动作"):
                self.已安装动作 = False
        if not self.已安装动作:
            安装 = self.安装函数("window.__星瀚固定动作", self.网页程序)
            表达式 = f"({安装}, {调用})" if 安装 else 调用
            返回 = self.浏览器("eval", "--tab", self.页, 表达式)
            self.已安装动作 = not (返回 and 返回.get("未就绪"))
        if 返回 and 返回.get("错误") and 动作 == "准备" and 返回.get("未就绪"):
            return None
        if 返回 and 返回.get("错误"):
            if 全局错误(返回["错误"]):
                # 全局类失败：无法证明账簿环境正确时停批并保留未执行，避免错账。
                raise 批次中断(返回["错误"])
            错误 = ValueError(返回["错误"])
            if 返回.get("诊断"):
                错误.诊断 = 返回["诊断"]
            raise 错误
        return 返回

    def _隐藏态超时提示(self):
        if self.页:
            try:
                if self.浏览器("eval", "--tab", self.页, "document.visibilityState", 超时=5) == "hidden":
                    return "（当前后台浏览器窗口处于最小化或被完全遮挡状态，请勿最小化 OpenCLI 后台窗口，并避免被全屏窗口完全遮挡后重试）"
            except Exception:
                pass
        return ""

    def 等待(self, 动作, **参数):
        加载表单 = 动作 == "选择" and 参数.get("字段") not in (
            "历史记账日期", "凭证日期预设", "凭证状态", "日报日期范围", "记账截止", "账龄截止")
        分析加载 = 动作 == "进度" and 参数.get("类别") == "分析"
        结束 = monotonic() + (65 if 加载表单 or 分析加载 else 30)
        while monotonic() < 结束:
            返回 = self.页面(动作, **参数)
            if 返回 and 返回.get("完成"):
                return 返回
            sleep(0.35)
        字段 = 参数.get("字段")
        错误 = ValueError(f"网页没有确认完成「{字段 or 动作}」" + self._隐藏态超时提示())
        if 动作 in ("附件定位", "附件选中"):
            # 超时不能只留一句超时文案：把页面最后一次记录的结构化诊断一并带回。
            try:
                最后诊断 = self.页面("附件诊断", **参数)
            except (OSError, ValueError):
                最后诊断 = None
            if 最后诊断 and 最后诊断.get("诊断"):
                错误.诊断 = 最后诊断["诊断"]
        raise 错误

    def 辅助动作(self, 类别, 动作, *, 超时=35, **参数):
        self.页面接口()
        内容 = json.dumps(参数, ensure_ascii=False)
        函数 = f"window.__星瀚{类别}动作"
        调用 = f"{函数}({json.dumps(动作, ensure_ascii=False)},{内容})"
        if self.已装辅助.get(类别) == self.页:
            结果 = self.浏览器("eval", "--tab", self.页,
                             f'typeof {函数} === "function" ? {调用} : {{未安装动作:true}}', 超时=超时)
            if 结果 and 结果.get("未安装动作"):
                self.已装辅助.pop(类别)
        if self.已装辅助.get(类别) != self.页:
            程序 = Path(__file__).with_name(f"星瀚{类别}.js").read_text(encoding="utf-8-sig").strip()
            安装 = self.安装函数(函数, 程序, 超时=超时)
            表达式 = f"({安装}, {调用})" if 安装 else 调用
            结果 = self.浏览器("eval", "--tab", self.页, 表达式, 超时=超时)
            self.已装辅助[类别] = self.页
        if 结果 and 结果.get("错误"):
            raise ValueError(结果["错误"])
        return 结果

    def 归档动作(self, 动作, **参数):
        return self.辅助动作("归档原件", 动作, **参数)

    def 等待辅助(self, 类别, 动作, *, 超时=35, **参数):
        if 动作 == "下载回单":
            超时 = max(超时, 90)  # 每次请求最多 25 秒，另留退避与命令传输时间。
        等待秒数 = 100 if 动作 in ("下载影像", "下载回单") else (65 if 类别 == "发票票面" else 25)
        结束 = monotonic() + 等待秒数
        while (剩余 := 结束 - monotonic()) > 0:
            # 单次命令不得超出本次等待的剩余预算，否则临近截止时仍会再跑满一次超时。
            本次超时 = min(超时, 剩余) if 动作 in ("下载影像", "下载回单") else 超时
            结果 = self.辅助动作(类别, 动作, 超时=本次超时, **参数)
            if 结果 and 结果.get("完成"):
                return 结果
            sleep(0.25)
        raise ValueError(f"金蝶{类别}页面未确认完成「{动作}」" + self._隐藏态超时提示())

    def 等待归档(self, 动作, **参数):
        return self.等待辅助("归档原件", 动作, **参数)

    def 关闭(self):
        """批末与异常清理：按归属关闭本次会话自有标签，并逐一释放列表与子会话租约，不触碰用户原有标签。"""
        try:
            失败组 = []
            for 页 in self.自有标签:
                try:
                    self.浏览器("tab", "close", 页, 前缀=self.页面会话前缀(页))
                except (OSError, ValueError) as 错误:
                    失败组.append(f"{页}：{错误}")
            # 会话即归属凭据：列表会话与已用子会话逐一释放标签租约，完成实质回收。
            for 前缀 in [self.前缀, *self.子会话前缀组.values()]:
                try:
                    self.浏览器("close", 前缀=前缀)
                except (OSError, ValueError) as 错误:
                    失败组.append(f"{前缀[2]}：{错误}")
            if 失败组:
                raise ValueError("自有标签或会话未确认关闭：" + "；".join(失败组))
        finally:
            # 只清理本次自建的后台桌面与其上由本程序启动的 Edge（按 pid 有据释放）；
            # 不触碰用户桌面、窗口与任何其他进程。
            try:
                if self.唤起进程:
                    请求关闭桌面进程(self.桌面句柄, self.唤起进程)
            finally:
                if self.唤起进程:
                    self.唤起进程.结束()
                self.唤起进程 = None
                if self.桌面句柄:
                    释放后台桌面(self.桌面句柄)
                self.桌面句柄 = None
                self.自有标签 = []
                self.查看标签 = {}
                self.子会话前缀组 = {}
                self.已定位 = None
                self.页 = self.当前页面 = None
                self.已安装动作 = False
                self.已装辅助.clear()
                self.接口页 = None


def 归档地址(入口, 地址):
    根, u = urlsplit(入口), urlsplit(地址)
    字段 = parse_qs(u.query)
    if ((根.scheme, 根.netloc) != (u.scheme, u.netloc) or u.path != "/ierp/" or
            u.username or u.password or u.fragment):
        raise ValueError("归档地址与当前星瀚入口不一致")
    if 字段.get("formId") != ["eafc_voucher_details"] or not 字段.get("eafcdetailviewId"):
        raise ValueError("金蝶未返回与本次凭证绑定的归档页面")
    return 地址


def 影像地址(地址):
    错误 = "金蝶未返回有效的凭证影像查看地址"
    if not isinstance(地址, str) or "#" in 地址 or re.search(r"[\x00-\x20\x7f\\]", 地址):
        raise ValueError(错误)
    try:
        u = urlsplit(地址)
        端口 = u.port
    except ValueError:
        raise ValueError(错误) from None
    if (u.scheme not in {"http", "https"} or not u.hostname or 端口 == 0 or u.username is not None or
            u.password is not None or not re.fullmatch(r"/imgsys-web/third/imgapprove/?", u.path) or
            not any(k.strip() for k in parse_qs(u.query).get("userKey", []))):
        raise ValueError(错误)
    return 地址


def 校验归档PDF(内容):
    from pypdf import PdfReader
    from pypdf.errors import PyPdfError

    if not 内容.startswith(b"%PDF-"):
        raise ValueError("取得的文件不是 PDF")
    try:
        文档 = PdfReader(BytesIO(内容), strict=True)
        if not 文档.pages:
            raise ValueError("取得的 PDF 没有可读取的页面")
        for 页 in 文档.pages:
            内容流 = 页.get_contents()
            if 内容流 is not None:
                内容流.get_data()
        return len(文档.pages)
    except (PyPdfError, ValueError, TypeError, IndexError, KeyError, OSError):
        raise ValueError("取得的 PDF 无法完整打开") from None


def 验证影像原件(内容, *, 允许办公文档=False):
    from PIL import Image, ImageSequence

    if 内容.startswith(b"%PDF-"):
        return ".pdf", 校验归档PDF(内容)
    扩展名 = {"JPEG": ".jpg", "PNG": ".png", "TIFF": ".tif", "WEBP": ".webp", "BMP": ".bmp", "GIF": ".gif"}
    try:
        with Image.open(BytesIO(内容), formats=list(扩展名)) as 图片:
            帧数 = 0
            for 帧 in ImageSequence.Iterator(图片):
                帧.load()
                帧数 += 1
            return 扩展名[图片.format], 帧数
    except (OSError, ValueError, SyntaxError, Image.DecompressionBombError):
        pass
    if 允许办公文档:
        if 内容.startswith(b"PK\x03\x04"):
            try:
                with ZipFile(BytesIO(内容)) as 压缩包:
                    if 压缩包.testzip() is None:
                        成员 = set(压缩包.namelist())
                        if "[Content_Types].xml" in 成员:
                            for 标识, 后缀 in (("word/document.xml", ".docx"),
                                             ("xl/workbook.xml", ".xlsx"),
                                             ("ppt/presentation.xml", ".pptx")):
                                if 标识 in 成员:
                                    return 后缀, None
            except (BadZipFile, OSError, ValueError):
                pass
        elif len(内容) >= 512 and 内容.startswith(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"):
            for 流名, 后缀 in (("Workbook", ".xls"), ("Book", ".xls"),
                             ("WordDocument", ".doc"), ("PowerPoint Document", ".ppt")):
                if 流名.encode("utf-16-le") in 内容:
                    return 后缀, None
    提示 = "取得的文件不是可读的 PDF、图片或办公文档原件" if 允许办公文档 else "取得的文件不是可读的 PDF 或图片原件"
    raise ValueError(提示) from None


def 凭证字号(范围):
    return 文件名字段(范围["凭证类型"] + 范围["凭证号"].removesuffix("号") + "号")


def 凭证归档目录(目录, 范围):
    年份, 期数 = 范围["期间"].removesuffix("期").split("年")
    期间 = f"{年份}年{两位正数(期数, '会计期间')}期"
    凭证 = 凭证字号(范围)
    if 范围.get("文件名含账簿") is True:
        名称 = f"{期间}_{文件名字段(范围['账簿'])}_{凭证}"
    else:
        名称 = f"{期间}{凭证}"
    目标 = 目录 / 文件名字段(范围["组织"]) / 名称
    if not 目标.resolve().is_relative_to(目录.resolve()):
        raise ValueError("凭证归档目录须位于本次输出位置内")
    return 目标


def 入口文本(入口):
    """业务入口的规范形式：协议、主机、端口。IPv6 保留方括号，默认端口省略。"""
    u = urlsplit(入口)
    默认端口 = {"https": 443, "http": 80}.get(u.scheme)
    端口 = f":{u.port}" if u.port is not None and u.port != 默认端口 else ""
    主机 = u.hostname or ""
    if ":" in 主机:
        主机 = f"[{主机}]"
    return f"{u.scheme}://{主机}{端口}"


def 任务序号(入口, 任务):
    """成果登记键：任务条件加业务入口，同一任务跨入口互不复用。"""
    return sha256(json.dumps([入口文本(入口), 任务], sort_keys=True, ensure_ascii=False).encode()).hexdigest()


def 凭证身份(入口, 任务):
    """附件归属依据：业务入口加组织、账簿、期间、凭证类型和完整号码。"""
    return [入口文本(入口), 任务["组织"], 任务["账簿"], 任务["期间"], 任务["凭证类型"], 任务["凭证号"]]


def 记入附件历史(历史, 清单):
    for 项 in 清单:
        键 = 项.get("编号")
        if 键 and (项.get("文件") or not 历史.get(键, {}).get("文件")):
            历史[键] = 项


def 核对附件历史文件(输出目录, 范围, 目录, 记录):
    文件 = Path(记录["文件"])
    父目录 = 文件.resolve().parent
    旧目录 = (目录.parent / 范围["期间"] / 文件名字段(范围["账簿"]) / 凭证字号(范围)).resolve()
    if (not 父目录.is_relative_to(输出目录.resolve()) or 父目录 not in (目录.resolve(), 旧目录)
            or not 文件.is_file() or sha256(文件.read_bytes()).hexdigest() != 记录["摘要"]):
        raise ValueError("已登记的附件文件不再与清单一致，保留现有文件")


def 下载凭证影像(浏览, 任务, 输出目录, 历史):
    链接 = 浏览.等待辅助("凭证影像", "查影像链接")
    if 链接.get("无影像"):
        return {"专用结果": "当前凭证的影像入口提示无影像", "原件清单": []}
    地址 = 影像地址(链接.get("地址"))
    try:
        # 影像查看页用批内自有标签换地址复用；列表标签保留，取数状态与分段缓存继续有效。
        浏览.查看页("凭证影像", 地址)
        列影像 = 浏览.等待辅助("凭证影像", "列影像文件", 地址=地址)
        文件组 = 列影像["文件"]
        目录 = 凭证归档目录(输出目录, 任务)
        年份, 期间 = 任务["期间"].removesuffix("期").split("年")
        归档字段 = (目录, 任务["组织"], 年份, 期间, 凭证字号(任务))
        账簿 = 任务["账簿"] if 任务.get("文件名含账簿") is True else None
        下一个 = max((项.get("序号", 0) for 项 in 历史.values()), default=0) + 1
        if not 文件组:
            if 列影像.get("明确无影像"):
                return {"专用结果": "当前凭证无影像", "原件清单": []}
            失败 = "影像查看页未确认无影像且没有可下载文件"
            return {"专用结果": 失败, "原件清单": [
                {"来源": "凭证影像", "序号": 下一个, "编号": sha256(失败.encode()).hexdigest(),
                 "来源主机": urlsplit(地址).hostname, "失败": 失败}]}
        清单 = []
        停批 = ""
        身份 = 凭证身份(浏览.入口, 任务)
        for 项 in 文件组:
            键 = sha256(json.dumps(["凭证影像", *身份, 项["标识"], 项["文件ID"], 项["原名"]],
                                 ensure_ascii=False).encode()).hexdigest()
            已登记 = 历史.get(键, {})
            序号 = 已登记.get("序号", 下一个)
            下一个 = max(下一个, 序号 + 1)
            记录 = {"来源": "凭证影像", "原名": 项["原名"], "序号": 序号, "编号": 键,
                  "来源主机": urlsplit(地址).hostname}
            try:
                if 已登记.get("文件"):
                    核对附件历史文件(输出目录, 任务, 目录, 已登记)
                    记录.update(已登记, 复用=True)
                else:
                    大小 = 浏览.等待辅助("凭证影像", "下载影像", 文件ID=项["文件ID"], 超时=90)["大小"]
                    内容 = bytearray()
                    块大小 = 512 * 1024
                    for 起点 in range(0, 大小, 块大小):
                        片 = 浏览.辅助动作("凭证影像", "读取影像分片", 起点=起点, 块大小=块大小)
                        分片 = b64decode(片["内容"], validate=True)
                        if len(分片) != min(块大小, 大小 - 起点):
                            raise ValueError("影像分片与下载文件大小不一致")
                        内容.extend(分片)
                    扩展名, 页数 = 验证影像原件(内容, 允许办公文档=True)
                    with TemporaryDirectory() as 暂存目录:
                        暂存 = Path(暂存目录) / ("影像" + 扩展名)
                        暂存.write_bytes(内容)
                        文件 = 归档(*归档字段, str(序号), [暂存], 账簿=账簿)
                    记录.update(文件=str(文件.resolve()), 摘要=sha256(内容).hexdigest())
                    if 页数 is not None:
                        记录["页数"] = 页数
            except FileExistsError:
                记录["失败"] = "已有同名影像文件，需核对清单"
            except (OSError, ValueError) as e:
                记录["失败"] = str(e)
                if isinstance(e, 批次中断):
                    停批 = str(e)
            清单.append(记录)
            if 停批:
                break

        成功 = sum(bool(项.get("文件")) for 项 in 清单)
        结果 = {"专用结果": f"取得 {成功} 份凭证影像原件，{len(清单) - 成功} 项未取得", "原件清单": 清单}
        if 停批:
            结果["停批"] = 停批
        elif 任务.get("合并阅读件") and 清单:
            键 = sha256(json.dumps(["合并阅读件", *凭证身份(浏览.入口, 任务)],
                                 ensure_ascii=False).encode()).hexdigest()
            合并 = 结果["合并阅读件"] = {"编号": 键}
            try:
                if 成功 != len(清单):
                    raise ValueError("影像原件未取齐，未生成合并阅读件")
                可合并 = [项 for 项 in 清单 if 项.get("文件") and 项.get("页数")]
                if not 可合并:
                    raise ValueError("当前影像原件不含可合并的 PDF 或图片")
                来源摘要 = [项["摘要"] for 项 in 可合并]
                已登记 = 历史.get(键, {})
                if 已登记.get("文件"):
                    核对附件历史文件(输出目录, 任务, 目录, 已登记)
                    if 已登记.get("来源摘要") != 来源摘要:
                        raise ValueError("本次原件与已登记的合并阅读件来源不一致")
                    合并.update(已登记, 复用=True)
                else:
                    目录.mkdir(parents=True, exist_ok=True)
                    with TemporaryDirectory(dir=目录) as 暂存目录:
                        暂存 = 归档(暂存目录, *归档字段[1:], "合并", [项["文件"] for 项 in 可合并], 账簿=账簿)
                        内容 = 暂存.read_bytes()
                        页数 = 校验归档PDF(内容)
                        if 页数 != sum(项["页数"] for 项 in 可合并):
                            raise ValueError("合并阅读件页数与原件合计不一致")
                        文件 = 暂存.rename(目录 / 暂存.name)
                    合并.update(文件=str(文件.resolve()), 页数=页数, 摘要=sha256(内容).hexdigest(), 来源摘要=来源摘要)
            except FileExistsError:
                合并["失败"] = "已有同名合并阅读件，需核对清单"
            except (OSError, ValueError) as e:
                合并["失败"] = str(e)
        return 结果
    finally:
        浏览.回列表页()


def 下载归档回单(浏览, 任务, 输出目录, 历史):
    链接 = 浏览.等待归档("查归档链接")
    if 链接.get("无归档"):
        return {"专用结果": "金蝶提示当前凭证没有可调阅的归档", "原件清单": []}
    地址 = 归档地址(浏览.入口, 链接["归档地址"])
    try:
        # 归档查看页用批内自有标签换地址复用；列表标签保留，取数状态与分段缓存继续有效。
        浏览.查看页("归档原件", 地址)
        条目组 = 浏览.等待归档("列回单")["条目"]
        if not 条目组:
            return {"专用结果": "该凭证的归档清单没有银行回单", "原件清单": []}
        目录 = 凭证归档目录(输出目录, 任务)
        年份, 期间 = 任务["期间"].removesuffix("期").split("年")
        凭证 = 凭证字号(任务)
        账簿 = 任务["账簿"] if 任务.get("文件名含账簿") is True else None
        下一个 = max((项.get("序号", 0) for 项 in 历史.values()), default=0) + 1
        文件序号 = {项["序号"] for 项 in 历史.values() if "原名" in 项 and "序号" in 项}
        清单 = []
        停批 = ""
        身份 = 凭证身份(浏览.入口, 任务)
        for 条目 in 条目组:
            条目键 = sha256(json.dumps(["归档银行回单条目", *身份, 条目["编号"], 条目["名称"]],
                                     ensure_ascii=False).encode()).hexdigest()
            预留序号 = 历史.get(条目键, {}).get("序号")
            try:
                文件组 = 浏览.等待归档("查回单文件", 编号=条目["编号"])["文件"]
                if not 文件组:
                    raise ValueError("归档回单未返回可下载的文件")
            except (OSError, ValueError) as 失效:
                条目序号 = [项["序号"] for 项 in 历史.values() if 项.get("条目编号") == 条目键]
                序号 = 预留序号 or min(条目序号, default=下一个)
                下一个 = max(下一个, 序号 + 1)
                清单.append({"来源": "归档银行回单", "条目": 条目["名称"], "失败": str(失效), "序号": 序号, "编号": 条目键})
                if isinstance(失效, 批次中断):
                    停批 = str(失效)
                    break
                continue
            for 下标, 附件 in enumerate(文件组):
                键 = sha256(json.dumps(["归档银行回单", *身份, 条目["编号"], 附件["序号"], 附件["原名"]],
                                     ensure_ascii=False).encode()).hexdigest()
                已登记 = 历史.get(键, {})
                备用序号 = 预留序号 if 下标 == 0 and 预留序号 not in 文件序号 else None
                序号 = 已登记.get("序号", 备用序号 or 下一个)
                文件序号.add(序号)
                下一个 = max(下一个, 序号 + 1)
                记录 = {"来源": "归档银行回单", "条目": 条目["名称"], "原名": 附件["原名"],
                      "序号": 序号, "编号": 键, "条目编号": 条目键}
                try:
                    if 已登记.get("文件"):
                        核对附件历史文件(输出目录, 任务, 目录, 已登记)
                        清单.append({**记录, **已登记, "复用": True})
                        continue
                    大小 = 浏览.等待归档("下载回单", 序号=附件["序号"])["大小"]
                    内容 = bytearray()
                    for 起点 in range(0, 大小, 256 * 1024):
                        片 = 浏览.归档动作("读取原件", 起点=起点)
                        内容.extend(b64decode(片["内容"], validate=True))
                    if len(内容) != 大小:
                        raise ValueError("回单内容与下载文件大小不一致")
                    页数 = 校验归档PDF(内容)
                    with TemporaryDirectory() as 暂存目录:
                        暂存 = Path(暂存目录) / "银行回单.pdf"
                        暂存.write_bytes(内容)
                        文件 = 归档(目录, 任务["组织"], 年份, 期间, 凭证, str(序号), [暂存], 账簿=账簿)
                    记录.update(文件=str(文件.resolve()), 页数=页数, 摘要=sha256(内容).hexdigest())
                except FileExistsError:
                    记录["失败"] = "已有同名回单文件，需核对清单"
                except (OSError, ValueError) as e:
                    记录["失败"] = str(e)
                    if isinstance(e, 批次中断):
                        停批 = str(e)
                清单.append(记录)
                if 停批:
                    break
            if 停批:
                break
        成功 = sum(bool(项.get("文件")) for 项 in 清单)
        return {"专用结果": f"通过归档取得 {成功} 份银行回单原件，{len(清单) - 成功} 项未取得",
                "原件清单": 清单, "停批": 停批}
    finally:
        浏览.回列表页()


def 读取票面分片(浏览, 大小):
    for 起点 in range(0, 大小, 256 * 1024):
        片 = 浏览.辅助动作("发票票面", "读取票面文件", 起点=起点)
        yield b64decode(片["内容"], validate=True)


def 读取票面文件(浏览, 地址, 目录):
    u = urlsplit(地址)
    if u.scheme not in {"http", "https"} or not u.hostname or u.username or u.password or not re.match(
            r"/rpa/free/preview/.+", u.path, re.IGNORECASE):
        raise ValueError("金蝶未返回受支持的发票票面加载地址")
    # 票面读取复用批内同一会话的自有查看页标签，不再另起会话或新建配置。
    try:
        浏览.查看页("发票票面", 地址)
        信息 = 浏览.等待辅助("发票票面", "下载票面", 地址=地址)
        源 = 目录 / ("网页票面." + 信息["格式"])
        with 源.open("xb") as f:
            f.writelines(读取票面分片(浏览, 信息["大小"]))
        if 源.stat().st_size != 信息["大小"] or not 信息["大小"]:
            raise ValueError("票面文件为空或大小与网页返回值不一致")
        return 源
    finally:
        浏览.回列表页()


def 暂存报账票面(浏览, 号码, 目录):
    源文件 = []
    while True:
        序号 = len(源文件)
        信息 = 浏览.等待辅助("发票票面", "下载报账票面", 票号=号码, 文件序号=序号, 超时=65)
        内容 = b"".join(读取票面分片(浏览, 信息["大小"]))
        if not 内容 or len(内容) != 信息["大小"]:
            raise ValueError("报账发票文件为空或大小与网页返回值不一致")
        扩展名, _ = 验证影像原件(内容)
        源 = 目录 / f"报账票面{序号 + 1}{扩展名}"
        源.write_bytes(内容)
        源文件.append(源)
        if len(源文件) == 信息["数量"]:
            return 源文件


def 保存发票票面(浏览, 任务, 输出目录, 历史):
    清单结果 = 浏览.等待辅助("发票票面", "读取发票清单")
    票号 = 清单结果["票号"]
    是报账 = 清单结果.get("模式") == "rim"
    if 任务.get("发票号"):
        if 任务["发票号"] not in 票号:
            raise ValueError("本次凭证的发票清单中没有该票号")
        票号 = [任务["发票号"]]
    if not 票号:
        return {"专用结果": "该凭证无关联发票", "票面清单": []}
    目录 = 凭证归档目录(输出目录, 任务)
    年份, 期间 = 任务["期间"].removesuffix("期").split("年")
    凭证 = 凭证字号(任务)
    账簿 = 任务["账簿"] if 任务.get("文件名含账簿") is True else None
    清单 = []
    停批 = ""
    身份 = 凭证身份(浏览.入口, 任务)
    for 号码 in 票号:
        识别 = sha256(json.dumps(["发票票面", *身份, 号码], ensure_ascii=False).encode()).hexdigest()
        条目 = {"发票号": 号码, "编号": 识别}
        try:
            已存 = 历史.get(识别)
            if 已存 and 已存.get("文件"):
                核对附件历史文件(输出目录, 任务, 目录, 已存)
                清单.append({**已存, "复用": True})
                continue
            try:
                with TemporaryDirectory() as 暂存:
                    if 是报账:
                        源文件 = 暂存报账票面(浏览, 号码, Path(暂存))
                        单份PDF = len(源文件) == 1 and 源文件[0].suffix == ".pdf"
                        来源 = "报账发票 PDF" if 单份PDF else "报账发票合成 PDF"
                        # 报账票面由前端强制同源下载，来源主机即当前星瀚业务入口。
                        来源主机 = urlsplit(浏览.入口).hostname
                    else:
                        地址 = 浏览.等待辅助("发票票面", "打开票面", 票号=号码)["地址"]
                        源 = 读取票面文件(浏览, 地址, Path(暂存))
                        if 源.suffix == ".pdf":
                            校验归档PDF(源.read_bytes())
                        源文件 = [源]
                        来源 = "网页票面 PDF" if 源.suffix == ".pdf" else "票面图片合成"
                        来源主机 = urlsplit(地址).hostname
                    文件 = 归档(目录, 任务["组织"], 年份, 期间, 凭证, "发票票面", 源文件, 账簿=账簿, 发票号=号码)
                内容 = 文件.read_bytes()
                条目.update(文件=str(文件.resolve()), 页数=校验归档PDF(内容),
                          摘要=sha256(内容).hexdigest(), 来源=来源, 来源主机=来源主机)
            finally:
                try:
                    浏览.等待辅助("发票票面", "关闭票面")
                except (OSError, ValueError):
                    pass
        except (OSError, ValueError) as e:
            条目["失败"] = str(e)
            if isinstance(e, 批次中断):
                停批 = str(e)
        清单.append(条目)
        if 停批:
            break
    已取 = sum(bool(o.get("文件")) for o in 清单)
    return {"专用结果": f"已保存 {已取} 份发票票面，{len(清单) - 已取} 份未取得", "票面清单": 清单, "停批": 停批}


def 校验轻分析工作簿(内容):
    """逐行核对轻分析工作簿，只剔除多列表格开头的单值报表题名。"""
    非空 = lambda 行: [值 for 值 in 行 if 值 is not None and 值 != ""]
    try:
        book = load_workbook(BytesIO(内容), read_only=True, data_only=True)
        try:
            页 = book.active
            # 轻分析导出的范围元数据可能只写 A1，只读模式会据此截断，须按实际使用的单元格读取。
            页.reset_dimensions()
            单值首行 = None  # 尚未判定的第一个单值行，可能是题名，也可能是单列表格的表头。
            待定行数 = 0      # 其后的单值行数；出现多值行时与单值首行一并按题名丢弃。
            表头 = None
            正文行数 = 列数 = 0
            首个正文行 = None
            表头后单值行 = False
            正文含数字 = False
            含数字 = lambda 行: any(isinstance(值, (int, float)) and not isinstance(值, bool) for 值 in 行)
            for 行 in 页.values:
                有效 = 非空(行)
                if not 有效:
                    continue
                列数 = max(列数, len(行))
                if 表头 is not None:
                    正文行数 += 1
                    # 多列表格里的单值行多为合计或筛选摘要；首个正文行缺格不算，避免误报。
                    if len(有效) == 1 and len(非空(表头)) > 1 and 正文行数 > 1:
                        表头后单值行 = True
                    if 首个正文行 is None:
                        首个正文行 = 行
                    if 含数字(行):
                        正文含数字 = True
                elif len(有效) == 1:
                    if 单值首行 is None:
                        单值首行 = 行
                    else:
                        待定行数 += 1
                else:
                    # 出现多值行即确认表格多列，此前只含一个值的行都是题名；多层表头按原表保留。
                    表头, 单值首行, 待定行数 = 行, None, 0
            if 表头 is None:
                # 整张表只有单值行，按单列表格处理，前导空列仍计入工作表宽度；
                # 单列表格无法区分报表题名与表头，这里只取首个单值行作表头，不猜多层表头。
                表头, 正文行数 = 单值首行, 待定行数
            if 表头 is None:
                raise ValueError("轻分析工作簿没有可读取的表头或数据")
            if not 正文行数:
                raise ValueError("轻分析工作簿只有表头，没有数据行")
            if not any(isinstance(值, str) and 值.strip() for 值 in 表头):
                raise ValueError("轻分析工作簿的表头行没有可核对的文字列名")
            # 行数由文件自算，页面侧不提供可核对的总数；以下三种版式算出的行数不可靠，只标注不阻断。
            表头含数字 = 含数字(表头)
            疑似多层表头 = (not 表头含数字 and 首个正文行 is not None
                          and not 含数字(首个正文行) and 正文含数字
                          and len(非空(首个正文行)) == len(非空(表头)))
            return {"文件内容": 内容, "total": 正文行数, "列数": 列数,
                    "行数依据": "文件自算，未与页面总数交叉核对",
                    "行数待核": 表头含数字 or 疑似多层表头 or 表头后单值行}
        finally:
            book.close()
    except (BadZipFile, ParseError, KeyError, OSError) as 错误:
        raise ValueError("轻分析工作簿无法完整读取") from 错误


def 导出轻分析(浏览, 参数):
    浏览.页面("轻分析菜单", **参数)
    浏览.等待("轻分析格式", **参数)
    浏览.等待("轻分析确认", **参数)
    证据 = {}
    截止 = monotonic() + 10
    while not 证据.get("地址") and monotonic() < 截止:
        证据 = 浏览.页面("轻分析证据", **参数) or {}
        if not 证据.get("地址"):
            sleep(0.3)
    地址 = 证据.get("地址")
    # 只有本次确认后在轻分析 iframe 内生成、并由本次下载锚点触发的唯一 Blob 地址才算本次导出。
    if not isinstance(地址, str) or not re.fullmatch(r"blob:\S+", 地址):
        raise ValueError("本次轻分析导出没有暴露可核对的下载地址，固定入口不会从下载目录替你挑文件；"
                         "请在当前浏览器的下载记录中核对本次导出的文件后再处理")
    下载 = 浏览.浏览器("wait", "download", 地址, "--tab", 浏览.页, "--timeout", "30000", 超时=40)
    # Chrome 下载记录的 filename 是该文件的实际绝对路径，按原样读取，不拼回默认下载目录。
    路径 = 下载.get("filename") if isinstance(下载, dict) else None
    if (not isinstance(路径, str) or not 路径 or not Path(路径).is_absolute()
            or Path(路径).suffix.lower() != ".xlsx" or 下载.get("url") != 地址
            or 下载.get("downloaded") is not True or 下载.get("state") != "complete"):
        raise ValueError("浏览器下载记录与本次导出的地址不符，无法确认文件归属；请在当前浏览器的下载记录中核对本次导出的文件")
    文件 = Path(路径)
    结束 = monotonic() + 30
    最后错误 = None
    while monotonic() < 结束:
        try:
            # 只读这一个已核对的路径；半成品或仍在重命名时读取会失败，按原路径重试。
            return 校验轻分析工作簿(文件.read_bytes())
        except (OSError, ValueError) as 错误:
            最后错误 = 错误
            sleep(0.3)
    if 最后错误 is not None:
        raise ValueError(str(最后错误)) from 最后错误
    raise ValueError("轻分析导出已发起，浏览器尚未保存可确认的工作簿")


def 执行附件(浏览, 任务, 参数, 输出目录, 历史):
    """已定位后的附件链：三类附件逐类执行、分别记账；同批同凭证复用定位直接进入这里。"""
    浏览.等待("附件选中", **参数)
    if 任务.get("下载原件"):
        if 输出目录 is None:
            raise ValueError("下载原件请填写本地输出目录")
        下载 = 下载凭证影像 if 任务["附件"] == "影像" else 下载归档回单
        return 下载(浏览, 任务, 输出目录, 历史 or {})
    if 任务.get("保存票面"):
        if 输出目录 is None:
            raise ValueError("保存发票票面请填写本地输出目录")
        return 保存发票票面(浏览, 任务, 输出目录, 历史 or {})
    浏览.页面("附件入口", **参数)
    return 浏览.等待("附件结果", **参数)


def 执行一项(浏览, 任务, 输出目录=None, 历史=None):
    if 任务["功能"] == "跨期序时账":
        # 接线并行专属模块：整段查询、原生导出与文件校验由星瀚原生序时账完成，原生字节交主入口落盘。
        from 星瀚原生序时账 import 跨期序时账导出
        return 跨期序时账导出(浏览, 任务)
    名称 = 任务["功能"]
    标识, 类别 = 功能[名称]
    参数 = dict(任务=任务, 标识=标识, 类别=类别)
    身份 = (入口文本(浏览.入口), 任务["组织"], 任务.get("账簿"), 任务.get("期间"), 任务.get("凭证类型"),
          任务.get("凭证号"), 任务.get("起日"), 任务.get("止日"))
    if 任务.get("附件") and 浏览.已定位 and 浏览.已定位[0] == 身份 and 浏览.已定位[1] == 浏览.页:
        # 同批同凭证且列表标签未动：筛选、查询与定位都还有效，跳过重复查询定位，直接进入附件链。
        return 执行附件(浏览, 任务, 参数, 输出目录, 历史)
    浏览.打开(标识, 类别)
    浏览.当前页面 = None
    调整次数 = {}
    while 待设置 := 浏览.等待("准备", **参数).get("待设置"):
        条件 = 待设置[0]
        字段 = 条件["字段"]
        调整次数[字段] = 调整次数.get(字段, 0) + 1
        if 调整次数[字段] > 2:
            # 筛选反复重置属筛选未生效的全局类：停批保留未执行，防止在错误范围上取数。
            raise 批次中断(f"当前页面的「{字段}」条件反复重置")
        浏览.页面("打开选择", **参数, 字段=条件["字段"], 值=条件["值"])
        浏览.等待("选择", **参数, 字段=条件["字段"], 值=条件["值"])
    浏览.页面("开始", **参数)
    while True:
        回报 = 浏览.等待("进度", **参数)
        if 回报.get("轻分析"):
            return 导出轻分析(浏览, 参数)
        if 回报.get("下一页") is None:
            if 回报.get("专用结果"):
                return 回报
            if 任务.get("附件"):
                浏览.页面("附件定位", **参数)
                浏览.已定位 = (身份, 浏览.页)
                return 执行附件(浏览, 任务, 参数, 输出目录, 历史)
            return 浏览.页面("结果", **参数)
        浏览.页面("翻页", **参数, 页=回报["下一页"])


def 登记归档归属(归档归属, 目录, 身份):
    """登记凭证归档目录的来源身份；同一目录出现两种身份即标记为混写。"""
    已登记 = 归档归属.get(目录)
    if 已登记 is None:
        归档归属[目录] = 身份
    elif 已登记 != 身份:
        归档归属[目录] = "混写"


def 加载任务进度(进度文件, 输出目录, 入口):
    当前入口 = 入口文本(入口)
    已完 = {}
    附件历史 = {}
    归档归属 = {}
    旧来源 = {}
    if 进度文件.exists():
        for 行号, 原始行 in enumerate(进度文件.read_bytes().splitlines(), 1):
            try:
                行 = 原始行.decode("utf-8-sig" if 行号 == 1 else "utf-8")
            except UnicodeDecodeError:
                # 截断在多字节字符内的行同样要指出文件和行号，原文件保留供人工核对。
                raise ValueError(f"任务清单 {进度文件} 第 {行号} 行存在截断的多字节字符，无法解码；"
                                 f"已保留原文件和此前登记的成果，请先人工核对该行") from None
            if not 行.strip():
                continue
            try:
                r = json.loads(行)
            except ValueError as 解析错误:
                # 损坏清单不得作为自动复用依据：指出文件和行号，保全原文件和已登记成果。
                raise ValueError(f"任务清单 {进度文件} 第 {行号} 行无法完整解析（{解析错误}）；"
                                 f"已保留原文件和此前登记的成果，请先人工核对该行") from None
            if not isinstance(r, dict):
                raise ValueError(f"任务清单 {进度文件} 第 {行号} 行不是有效的任务记录对象；"
                                 f"已保留原文件和此前登记的成果，请先人工核对该行")
            if r.get("文件") and r.get("摘要"):
                # 只有业务入口一致的成果才允许自动复用；缺来源或来源不符的旧记录保留供核对。
                if r.get("业务入口") == 当前入口:
                    已完[r["任务"]] = r
                else:
                    旧来源[r.get("任务", "")] = r
            附件项 = r.get("原件清单") or r.get("票面清单") or []
            if 合并 := r.get("合并阅读件"):
                附件项 = [*附件项, 合并]
            if 附件项:
                目录 = 凭证归档目录(输出目录, r["范围"])
                记入附件历史(附件历史.setdefault(目录, {}), 附件项)
                # 来源未知的旧附件只作核对线索，不登记目录归属。
                if r.get("业务入口"):
                    登记归档归属(归档归属, 目录, (r["业务入口"], r["范围"].get("账簿")))
    return 已完, 附件历史, 归档归属, 旧来源


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    if hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8")
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("--列功能", action="store_true")
    p.add_argument("--入口", help="已在财务共享中确认的星瀚业务根地址")
    p.add_argument("--配置", help="本次选中的 OpenCLI 浏览器配置")
    p.add_argument("--任务", type=Path, help="输入任务清单（JSON）")
    p.add_argument("--抽凭清单", type=Path, help="输入 Excel 抽凭清单，与 --任务 二选一")
    p.add_argument("--输出目录", type=Path)
    a = p.parse_args()
    if a.列功能:
        print(json.dumps(list(功能), ensure_ascii=False))
        return 0
    if not a.入口 or not (a.任务 or a.抽凭清单) or not a.输出目录:
        p.error("请提供业务入口、任务清单（--任务 或 --抽凭清单）和输出目录")
    if a.任务 and a.抽凭清单:
        p.error("--任务 与 --抽凭清单 只能二选一")
    u = urlsplit(a.入口)
    if u.scheme not in {"http", "https"} or not u.hostname or u.username or u.query or u.fragment or u.path != "/ierp/":
        p.error("业务入口须是已确认的星瀚业务根地址")
    回填映射 = None
    if a.抽凭清单:
        try:
            from 星瀚抽凭清单 import 读取抽凭清单
        except ImportError as 错误:
            p.error(f"并行专属模块尚未就位，无法读取 Excel 抽凭清单（{错误}）")
        # 接线并行专属模块：读取三个分类展开的标准任务列表与回填映射，批末按任务清单核验回填。
        清单任务, 回填映射 = 读取抽凭清单(a.抽凭清单)
        raw = 清单任务
    else:
        raw = json.loads(a.任务.read_text(encoding="utf-8-sig"))
    队列 = [校验任务(t) for t in (raw if isinstance(raw, list) else [raw])]
    if not 队列:
        p.error("任务清单为空，请至少提供一项任务")
    a.输出目录.mkdir(parents=True, exist_ok=True)
    进度 = a.输出目录 / "星瀚任务清单.jsonl"
    已完, 附件历史, 归档归属, 旧来源 = 加载任务进度(进度, a.输出目录, a.入口)
    浏览 = 会话(a.入口, a.配置)
    监控 = 批量进度(队列) if len(队列) > 1 else None
    # 首项预检（配置核验、页面身份、必要时后台恢复）全批次都执行：单项 --任务 冷启动同样触发。
    样本通过 = False
    失败 = False
    停批原因 = ""
    最后任务 = None
    已处理组 = set()
    if 监控:
        浏览.批量 = True
        监控.线程.start()
    try:
        for 任务 in 队列:
            序号 = 任务序号(a.入口, 任务)
            成果 = 已完.get(序号)
            if 成果:
                文件 = Path(成果["文件"])
                # 已取成果逐个按 SHA-256 校验，字节不符的旧成果不复用、重新取数另存。
                if 文件.is_file() and 文件.parent.resolve() == a.输出目录.resolve() and sha256(文件.read_bytes()).hexdigest() == 成果["摘要"]:
                    已处理组.add(序号)
                    print(json.dumps({**成果, "复用": True}, ensure_ascii=False), flush=True)
                    if 监控:
                        监控.完成项(任务, 成果)
                    continue
                成果 = None
            else:
                # 缺业务入口来源的旧成果只作核对线索：保留原文件，重新取数另存。
                旧记录 = 旧来源.get(sha256(json.dumps(任务, sort_keys=True, ensure_ascii=False).encode()).hexdigest())
                if 旧记录:
                    print(f"发现缺少业务入口来源的历史记录（任务 {旧记录.get('任务', '')[:8]}），"
                          f"原成果保留在 {旧记录.get('文件') or '旧清单'}，本次将重新取数并另存新成果，请事后核对两者是否同源",
                          file=sys.stderr, flush=True)
            记录 = {"任务": 序号, "功能": 任务["功能"], "业务入口": 入口文本(a.入口)}
            阶段 = "执行任务"
            项失败 = False
            目录 = None
            try:
                if not 样本通过:
                    阶段 = "验证浏览器连接"
                    if 监控:
                        监控.开始项(任务, 阶段)
                    浏览.固定批量配置()
                    阶段 = "验证星瀚业务页"
                    if 监控:
                        监控.开始项(任务, 阶段)
                    标识, 类别 = 功能.get(任务["功能"], ("gl_voucher", "列表"))
                    浏览.打开(标识, 类别)
                    # 批内复用同一列表标签时打开可能直接短路，逐项仍要核实页面身份。
                    浏览.验业务页(标识)
                    # 预检到此已完成：首项及后续的个别失败只留证继续，不再扩大为整批停。
                    样本通过 = True
                    阶段 = "执行任务"
                if 监控:
                    监控.开始项(任务, 阶段)
                目录 = 凭证归档目录(a.输出目录, 任务) if 任务.get("下载原件") or 任务.get("保存票面") else None
                if 目录 is not None:
                    # 同一目录已登记给其他业务入口或账簿时保全原成果，停止混写。
                    任务身份 = (入口文本(a.入口), 任务.get("账簿"))
                    已登记身份 = 归档归属.get(目录)
                    if 已登记身份 == "混写":
                        raise ValueError(f"凭证归档目录 {目录} 已混入其他业务入口或账簿的成果，为避免继续混写本次停止；"
                                         f"请开启文件名含账簿区分目录，或另用输出目录核对")
                    if 已登记身份 and 已登记身份 != 任务身份:
                        raise ValueError(f"凭证归档目录 {目录} 已登记给其他业务入口或账簿的成果，为避免混写本次停止；"
                                         f"请开启文件名含账簿区分目录，或另用输出目录核对")
                数据 = 执行一项(浏览, 任务, a.输出目录, 附件历史.get(目录))
                停批原因 = 数据.get("停批", "")
                if 数据.get("专用结果"):
                    记录["结果"] = 数据["专用结果"]
                    for 键 in ("原件清单", "票面清单"):
                        if 键 in 数据:
                            清单 = 记录[键] = 数据[键]
                            记入附件历史(附件历史.setdefault(目录, {}), 清单)
                            项失败 |= any(项.get("失败") for 项 in 清单)
                    if 合并 := 数据.get("合并阅读件"):
                        记录["合并阅读件"] = 合并
                        记入附件历史(附件历史.setdefault(目录, {}), [合并])
                        项失败 |= bool(合并.get("失败"))
                else:
                    内容 = 数据.get("文件内容") or 生成工作簿(任务["功能"], 数据)
                    范围 = 任务.get("期间") or "_".join(任务.get(k, "") for k in ("开始期间", "结束期间", "起日", "止日", "记账截止", "账龄截止")).strip("_")
                    前缀 = 文件名字段(f"{任务['组织']}_{任务['功能']}_{范围}_{序号[:8]}")
                    文件 = 落盘工作簿(a.输出目录, 前缀 + ".xlsx", 内容)
                    列数 = 数据["列数"] if "列数" in 数据 else len(数据["columns"])
                    记录.update({"行数": 数据["total"], "列数": 列数, "文件": str(文件.resolve()),
                                 "摘要": sha256(内容).hexdigest()})
                    if 数据.get("行数依据"):
                        记录["行数依据"] = 数据["行数依据"]
                        if "行数待核" in 数据:
                            记录["行数待核"] = 数据["行数待核"]
                    if 数据.get("证据"):
                        记录["证据"] = 数据["证据"]
                    已完[序号] = 记录
            except (OSError, ValueError, FileExistsError) as 错误:
                项失败 = True
                记录["失败"] = ("输出位置已有同名文件，请先核对现有成果" if isinstance(错误, FileExistsError) else str(错误))
                if isinstance(错误, 批次中断):
                    停批原因 = 记录["失败"]
                if getattr(错误, "诊断", None):
                    记录["诊断"] = {**错误.诊断, "阶段": 阶段}
            if 目录 is not None and (记录.get("原件清单") or 记录.get("票面清单")):
                登记归档归属(归档归属, 目录, (入口文本(a.入口), 任务.get("账簿")))
            if 停批原因:
                # 全局类停批：本条如实记录，剩余项由批末统一写「未执行」。
                记录["停批"] = 停批原因
            失败 |= 项失败 or bool(停批原因)
            记录["范围"] = {k: v for k, v in 任务.items() if k != "功能" and v}
            记录["状态"] = 记录状态(记录)
            最后任务 = (序号, 任务)
            已处理组.add(序号)
            with 进度.open("a", encoding="utf-8") as f:
                f.write(json.dumps(记录, ensure_ascii=False) + "\n")
            print(json.dumps(记录, ensure_ascii=False), flush=True)
            if 监控:
                监控.完成项(任务, 记录, 已处理=not 停批原因)
                if 停批原因:
                    监控.通知停批(停批原因)
            if 停批原因:
                break
    except KeyboardInterrupt:
        停批原因 = "用户停止本次批量，已登记成果保留"
        失败 = True
    except Exception:
        停批原因 = "批次执行意外中断，已登记成果保留"
        raise
    finally:
        # 停批或中断时，队列剩余项逐条写「未执行」记录：四态并列，重跑自动覆盖，旧结果保留可读。
        for 任务 in 队列:
            序号 = 任务序号(a.入口, 任务)
            if 序号 in 已处理组:
                continue
            剩余 = {"任务": 序号, "功能": 任务["功能"], "状态": "未执行",
                  "范围": {k: v for k, v in 任务.items() if k != "功能" and v}}
            if 停批原因:
                剩余["停批"] = 停批原因
            try:
                with 进度.open("a", encoding="utf-8") as f:
                    f.write(json.dumps(剩余, ensure_ascii=False) + "\n")
            except OSError:
                pass
            print(json.dumps(剩余, ensure_ascii=False), flush=True)
        try:
            # 关标签移到批末：任务间不关自有标签，批末与异常只关闭本次会话自有标签。
            浏览.关闭()
        except (OSError, ValueError) as 错误:
            子会话名 = "、".join(前缀[2] for 前缀 in 浏览.子会话前缀组.values())
            print(f"本次会话 {浏览.前缀[2]}{f' 及子会话 {子会话名}' if 子会话名 else ''} 未确认关闭全部自有标签。{错误}",
                  file=sys.stderr, flush=True)
            停批原因 = 停批原因 or "当前任务标签未确认关闭。请恢复原连接后仅核对本次自建标签。"
            失败 = True
            # 停批原因只写标准错误时，换助手接续读不到上次为什么停。追加原因到清单供接续核对。
            try:
                if 最后任务:
                    序号, 任务 = 最后任务
                    with 进度.open("a", encoding="utf-8") as f:
                        f.write(json.dumps({"任务": 序号, "功能": 任务["功能"],
                                            "范围": {k: v for k, v in 任务.items() if k != "功能" and v},
                                            "停批": 停批原因, "补充": "本次任务标签未确认关闭"},
                                           ensure_ascii=False) + "\n")
            except OSError:
                pass
        finally:
            if 回填映射 is not None:
                # 批末按当前入口+身份和重试状态核验回填「下载情况」；回填失败置非零退出码但不掩盖批次记录。
                try:
                    from 星瀚抽凭清单 import 回填抽凭清单
                    回填抽凭清单(a.抽凭清单, 回填映射, a.输出目录, 入口=a.入口)
                except (ImportError, OSError, ValueError) as 错误:
                    print(f"抽凭清单回填未完成：{错误}", file=sys.stderr, flush=True)
                    失败 = True
            if 监控:
                监控.结束(停批原因)
    return int(失败)


if __name__ == "__main__":
    raise SystemExit(main())
