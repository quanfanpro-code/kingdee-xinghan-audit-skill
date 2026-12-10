"""跨期序时账原生导出：一次整段记账日期与全部状态查询，经金蝶“按列表导出”取原生工作簿。

供主命令行接线的入口：
    任务 = 校验序时账任务(原始任务)
    数据 = 跨期序时账导出(浏览, 任务)   # 浏览为 星瀚查账.会话 实例
返回 dict 含 文件内容（原生 XLSX 原始字节，全部列不裁剪）、total、列数、行数依据与 证据；
落盘沿用主入口的 落盘工作簿。单独运行本文件（--入口 --任务 --输出目录）可独立执行一次导出。

流程只查询一次：筛选经固定入口回读生效后刷新列表，等分页组件实计 total 与导出前筛选回读
稳定即直接原生导出，不整表翻页、不按月拆分；组织、账簿、日期、状态与行数的逐行核对全部在
下载的原生文件内进行。

下载归属不以“先启动监听”为凭（OpenCLI 扩展的 wait download 会在监听开始时回捞近 300 秒内
的同名已完成下载）：确认发起前先做基线臂，登记近期同名旧下载并全部拒收；接受的候选必须
通过正向匹配——本轮导出响应给出的取件地址与下载记录同源、且全部查询键值指纹一致；
响应完全未捕获时拒绝交付并报待现场核验。所有输出只含脱敏地址（不含查询参数），查询值以
指纹比对、不外传。

确认步骤：现场证据（确认框业务回调精查 2026-12-10）核实唯一末级「确定」绑定零参回调
function(){return n.buttonClick(h.MESSAGE_BTN_KEY.Yes)}，所属确认组件 isConfirm=true、
confirmType=0、buttonType=1 且实例有 buttonClick。页面动作仅在弹窗为「确定是否导出？」
且回调/组件与该形态一致时，直接调用零参薄封装（不传事件、不触发 DOM 点击，枚举由闭包
原厂传入，不猜值不硬编码）；未知/取消/其他事件处理函数一律零调用并给诊断。调用成功不代表
已下载，归属仍由监听、响应标识与文件校验闭环。查询、筛选回读与实计总数复用 星瀚查账.py
与 星瀚后台取数.js 的既有机制。
"""

from argparse import ArgumentParser
from datetime import date, datetime
from hashlib import sha256
from io import BytesIO
import json
import os
from pathlib import Path
import re
from subprocess import PIPE, Popen
from subprocess import TimeoutExpired as 进程超时
import sys
from time import monotonic, sleep
from urllib.parse import parse_qsl, urlsplit
from zipfile import BadZipFile

from openpyxl import load_workbook

from 星瀚查账 import 会话, 凭证状态集, 批次中断, 文件名字段, 落盘工作簿

导出下载前缀 = "导出列表_凭证_"
下载等待秒 = 300
读总数等待秒 = 90
响应捕获秒 = 12
归属复核秒 = 3
文件稳定窗口秒 = 10
状态代码 = {"A": "暂存", "B": "已提交", "C": "已审核", "D": "已作废"}
序时账任务字段 = {"功能", "组织", "账簿", "起日", "止日", "状态"}


def 阶段错误(阶段, 文本):
    错误 = ValueError(文本)
    错误.阶段 = 阶段
    return 错误


def 校验序时账任务(输入):
    """跨期序时账只接受组织、账簿、成对起止日与全部状态；其他条件一律拒绝。"""
    if not isinstance(输入, dict):
        raise ValueError("跨期序时账任务须为一个对象")
    未知 = 输入.keys() - 序时账任务字段
    if 未知:
        raise ValueError("跨期序时账任务含未支持的条件：" + "、".join(sorted(未知)))
    任务 = {k: v.strip() if isinstance(v, str) else v for k, v in 输入.items()}
    if 任务.get("功能", "跨期序时账") != "跨期序时账":
        raise ValueError("本入口仅支持功能「跨期序时账」，单期任务请用既有凭证入口")
    任务["功能"] = "跨期序时账"
    if not 任务.get("组织"):
        raise ValueError("请填写核算组织全称")
    if not 任务.get("账簿"):
        raise ValueError("跨期序时账请填写账簿全称")
    for 字段 in ("组织", "账簿", "起日", "止日"):
        if 字段 in 任务 and not isinstance(任务[字段], str):
            raise ValueError(f"任务条件「{字段}」须以文本填写")
    日期值 = []
    for 字段 in ("起日", "止日"):
        try:
            日期 = datetime.strptime(任务.get(字段, ""), "%Y-%m-%d")
            if 日期.strftime("%Y-%m-%d") != 任务[字段]:
                raise ValueError("日期格式不统一")
        except (TypeError, ValueError):
            raise ValueError(f"请填写有效的{字段}，格式为年-月-日；跨期序时账必须成对给出整段起止日期") from None
        日期值.append(日期)
    if 日期值[0] > 日期值[1]:
        raise ValueError("日期起点晚于终点")
    if 任务.get("状态", "全部") != "全部":
        raise ValueError("跨期序时账只支持全部状态，请删除状态条件或填「全部」")
    任务["状态"] = "全部"
    return 任务


def 序时账动作(浏览, 动作, *, 等待秒数=30, **参数):
    """轮询星瀚序时账接口页面动作直到完成；页面报错即时抛出，超时返回 None。"""
    结束 = monotonic() + 等待秒数
    while True:
        剩余 = 结束 - monotonic()
        if 剩余 <= 0:
            return None
        结果 = 浏览.辅助动作("序时账接口", 动作, 超时=min(35, max(8, 剩余)), **参数)
        if 结果 and 结果.get("完成"):
            return 结果
        sleep(0.3)


def 启动下载监听(浏览, 超时秒, 模式=None):
    """对本次会话启动 wait download 监听；模式默认同名前缀，可在响应给出精确文件名后收紧。"""
    命令 = [*浏览.命令, *浏览.配置, *浏览.前缀, "wait", "download", 模式 or 导出下载前缀,
           "--timeout", str(int(超时秒 * 1000))]
    环境 = os.environ | {"OPENCLI_WINDOW": "background"}
    try:
        return Popen(命令, stdout=PIPE, stderr=PIPE, encoding="utf-8", env=环境)
    except OSError as 错误:
        raise 阶段错误("等待下载", f"无法启动下载监听：{错误}") from None


def 令牌哈希(值):
    """查询值指纹：FNV-1a 32 位（UTF-8 字节），与页面动作一致；只比对指纹，不外传原始参数。"""
    h = 0x811C9DC5
    for b in str(值).encode("utf-8"):
        h ^= b
        h = (h * 0x01000193) & 0xFFFFFFFF
    return f"{h:08x}"


def 收取下载监听(监听, 超时秒):
    """等待监听进程返回本次下载记录；超时或没有有效输出返回 None。"""
    try:
        输出, _ = 监听.communicate(timeout=超时秒)
    except 进程超时:
        监听.kill()
        try:
            监听.communicate(timeout=5)
        except (进程超时, OSError, ValueError):
            pass
        return None
    文本 = (输出 or "").strip()
    if not 文本:
        return None
    try:
        记录 = json.loads(文本)
    except ValueError:
        return None
    if isinstance(记录, dict) and isinstance(记录.get("data"), dict):
        记录 = 记录["data"]
    if isinstance(记录, dict) and 记录.get("ok") is False:
        return None
    return 记录 if isinstance(记录, dict) else None


def 拆解下载地址(记录, 入口):
    """校验并脱敏拆解一条下载记录；返回结果不含带查询参数的原始地址。"""
    if not isinstance(记录, dict) or 记录.get("state") != "complete":
        return None
    大小 = 记录.get("totalBytes")
    if not isinstance(大小, int) or isinstance(大小, bool) or 大小 <= 0 or not 记录.get("id"):
        return None

    def 归属不明(原因):
        raise 阶段错误("等待下载", "候选文件归属不明：" + 原因)

    def 同源(u):
        if u.scheme not in ("http", "https") or not u.hostname:
            return None
        return (u.scheme, u.hostname, u.port or {"https": 443, "http": 80}.get(u.scheme))

    路径文本 = 记录.get("filename")
    if not isinstance(路径文本, str) or not 路径文本:
        归属不明("下载记录没有文件名")
    路径 = Path(路径文本)
    if not 路径.is_absolute() or 路径.suffix.lower() != ".xlsx":
        归属不明(f"文件「{路径.name}」不是绝对路径的 xlsx 工作簿")
    if not 路径.name.startswith(导出下载前缀):
        归属不明(f"文件「{路径.name}」不以「{导出下载前缀}」开头")
    地址文本 = 记录.get("finalUrl") or 记录.get("url")
    if not isinstance(地址文本, str) or not 地址文本:
        归属不明("下载记录没有可核对的来源地址")
    u = urlsplit(地址文本)
    期望 = 同源(urlsplit(入口))
    实际 = 同源(u)
    if 实际 is None or 期望 is None or 实际 != 期望:
        归属不明(f"下载来源主机与业务入口不一致（下载 {u.netloc or '未知'}，入口 {urlsplit(入口).netloc}）")
    键值指纹 = [令牌哈希(f"{键}={值}") for 键, 值 in parse_qsl(u.query, keep_blank_values=True)]
    return {"ID": str(记录.get("id")), "路径": 路径, "大小": 大小, "文件名": 路径.name,
          "下载路径": f"{u.scheme}://{u.netloc}{u.path}", "键值指纹": 键值指纹}


def 下载归属匹配(拆, 地址组):
    """正向匹配：同源取件路径一致，且全部查询键值指纹按多重集相等（保持键值对应与重复项）。"""
    for 地址 in 地址组 or []:
        if 地址.get("路径") == 拆["下载路径"] and \
                sorted(地址.get("键值指纹") or []) == sorted(拆["键值指纹"]):
            return "同源取件路径与全部查询键值一致"
    return None


def 读取下载文件(路径, 期望大小):
    """下载记录 complete 后文件可能仍在写盘：记录大小与实际字节两次采样一致才接受。"""
    截止 = monotonic() + 文件稳定窗口秒
    while True:
        try:
            内容 = 路径.read_bytes()
        except OSError:
            内容 = None
        if 内容 is not None and len(内容) == 期望大小:
            return 内容
        if monotonic() >= 截止:
            break
        sleep(0.4)
    try:
        实际 = 路径.stat().st_size
    except OSError:
        实际 = "无法读取"
    raise 阶段错误("文件校验", f"导出文件未稳定：「{路径.name}」大小与下载记录不一致（记录 {期望大小}，实际 {实际}）")


def 下载并确认(浏览, 参数, 超时秒):
    """基线登记、监听、菜单、确认、响应捕获与归属判定；返回 (导出返回, 确认返回, 下载信息)。

    先启动监听不等同于归属证明（扩展的 wait download 会在监听开始时回捞近超时窗内的同名
    已完成下载）：确认前先用基线臂登记近期同名旧件并全部拒收；确认后在总超时内一并等待
    取件 iframe 与下载记录（先后不限），不以固定时间窗提前放行，只接受同源取件路径且全部
    查询键值指纹一致的候选；交付前再从同一页面监视器复读取件地址组并复听下载，出现第二个
    可归属地址即拒绝交付。响应未捕获则拒绝交付并报待现场核验。所有出口只含脱敏地址。
    """
    截止 = monotonic() + 超时秒
    拒绝ID, 基线组 = set(), []
    拒收次数 = 0

    def 登记基线(记录):
        """确认发起前出现的记录一律登记为基线旧件；返回是否为新登记。"""
        if not isinstance(记录, dict) or not 记录.get("id"):
            return False
        编号 = str(记录.get("id"))
        拒绝ID.add(编号)
        if any(项["ID"] == 编号 for 项 in 基线组):
            return False
        try:
            拆 = 拆解下载地址(记录, 浏览.入口)
        except ValueError:
            拆 = None
        if 拆 is not None and len(基线组) < 4:
            基线组.append({"ID": 拆["ID"], "文件名": 拆["文件名"], "来源": 拆["下载路径"]})
        return True

    # 基线臂：确认发起前的短窗快查，登记已有同名旧件（最多三查，重复即止）。
    for _ in range(3):
        基线监听 = 启动下载监听(浏览, 超时秒)
        记录 = 收取下载监听(基线监听, 2)
        if 记录 is None or not 登记基线(记录):
            break

    监听 = 启动下载监听(浏览, 超时秒)
    导出返回 = 确认返回 = None
    try:
        导出返回 = 序时账动作(浏览, "列表导出", 等待秒数=20, **参数)
        if not 导出返回:
            raise 阶段错误("发起导出", "金蝶页面未确认完成「列表导出」")
        确认返回 = 序时账动作(浏览, "导出确认", 等待秒数=20, **参数)
        if not 确认返回:
            raise 阶段错误("发起导出", "金蝶页面未确认完成「导出确认」")
        # 取件 IFRAME 与下载记录谁先到都可能（真机 20:48 为下载先完成、随后才读到 iframe）。
        # 不再用固定的 iframe 12 秒窗口提前拒绝：在本次有界总超时内同时轮询页面监视与
        # 下载监听；iframe 先到就等匹配下载，下载先到则暂存候选并在 iframe 到达后再核。
        地址组 = []
        待定组 = []
        已见ID = set()
        轮询间隔 = min(0.4, max(0.05, 响应捕获秒))

        def 刷新地址(剩余):
            nonlocal 地址组
            监视 = 浏览.辅助动作("序时账接口", "导出响应",
                             超时=min(15, max(1, int(剩余))), **参数) or {}
            新地址组 = 监视.get("地址组") or []
            if 新地址组:
                地址组 = 新地址组
            # 同一地址已去重；出现两个不同可归属项即歧义停止。
            可归属项 = {(a.get("路径"), tuple(sorted(a.get("键值指纹") or []))) for a in 地址组}
            if len(可归属项) > 1:
                raise 阶段错误("等待下载", "候选文件归属不明：页面出现两个不同的可归属取件地址"
                             "（重复观察已去重），无法唯一对应，停止交付并需现场核验")
            return bool(地址组)

        def 重开监听():
            nonlocal 监听
            if 监听.poll() is None:
                监听.kill()
            监听 = 启动下载监听(浏览, max(1, int(截止 - monotonic())))

        接受 = 判定 = None
        while 接受 is None:
            剩余秒 = 截止 - monotonic()
            if 剩余秒 <= 0:
                break
            刷新地址(剩余秒)
            # 下载先到时先暂存；一旦本轮 iframe 出现，立刻补做正向匹配。
            for 拆 in list(待定组):
                判定 = 下载归属匹配(拆, 地址组)
                if 判定:
                    接受 = 拆
                    待定组.remove(拆)
                    break
                if 地址组:
                    拒绝ID.add(拆["ID"])
                    待定组.remove(拆)
                    拒收次数 += 1
            if 接受 is not None:
                break
            if 监听.poll() is None:
                sleep(min(轮询间隔, 剩余秒))
                continue
            记录 = 收取下载监听(监听, 0)
            if 记录 is None:
                break
            拆 = 拆解下载地址(记录, 浏览.入口)
            if 拆 is None:
                break
            if 拆["ID"] in 拒绝ID or 拆["ID"] in 已见ID:
                重开监听()
                # 旧件会被 listen 起点回捞；逐步加长再查间隔，避免紧循环重复拉起监听。
                拒收次数 += 1
                sleep(min(5.0, 0.5 * 拒收次数))
                continue
            已见ID.add(拆["ID"])
            if not 地址组:
                # 下载先到：保留归属候选并继续监听，等本轮取件 iframe 在总超时内到达。
                待定组.append(拆)
                重开监听()
                sleep(min(0.3, 轮询间隔))
                continue
            判定 = 下载归属匹配(拆, 地址组)
            if 判定 is None:
                # 与本轮取件地址不一致的候选（旧件或并发件）登记拒收，不得妨碍真正的新下载。
                拒绝ID.add(拆["ID"])
                重开监听()
                拒收次数 += 1
                sleep(min(5.0, 0.5 * 拒收次数))
                continue
            接受 = 拆
        if 接受 is None:
            诊断 = 序时账动作(浏览, "导出诊断", 等待秒数=10, **参数) or {}
            提示 = str(诊断.get("提示") or "")
            if "权限" in 提示 or "403" in 提示:
                raise 阶段错误("等待下载", f"当前账号未取得导出权限：{提示}")
            if "导出失败" in 提示:
                raise 阶段错误("等待下载", f"金蝶导出失败：{提示}")
            旧件 = f"（基线登记 {len(基线组)} 条近期同名旧件，已全部拒收）" if 基线组 else ""
            if 待定组 and not 地址组:
                raise 阶段错误("等待下载", "候选文件归属不明：未捕获到本轮确认后的取件 IFRAME"
                             "（同源已核验下载路径不可见，无法核对本轮独有标识），需现场核验" + 旧件
                             + (f"（页面提示：{提示}）" if 提示 else ""))
            raise 阶段错误("等待下载", "导出文件未稳定：监听期内没有取得可归属的「"
                         + 导出下载前缀 + "」下载记录" + 旧件
                         + (f"（页面提示：{提示}）" if 提示 else ""))
        # 交付前复核：从同一页面监视器重读取件地址组，出现第二个可归属地址即拒绝交付。
        刷新地址(max(1, 截止 - monotonic()))
        复核监听 = 启动下载监听(浏览, 归属复核秒 + 2)
        try:
            复核截止 = monotonic() + 归属复核秒
            已复核ID = set()
            while True:
                剩 = 复核截止 - monotonic()
                if 剩 <= 0:
                    break
                记录2 = 收取下载监听(复核监听, 剩)
                if 记录2 is None:
                    break
                try:
                    拆2 = 拆解下载地址(记录2, 浏览.入口)
                except ValueError:
                    break
                if 拆2 is None or 拆2["ID"] in 拒绝ID or 拆2["ID"] == 接受["ID"] \
                        or 拆2["ID"] in 已复核ID:
                    # 已结束监听会被回捞：同一记录重复出现即停，不对其反复 communicate 空转。
                    break
                已复核ID.add(拆2["ID"])
                if 下载归属匹配(拆2, 地址组):
                    raise 阶段错误("等待下载", f"候选文件归属不明：出现第二个可归属候选"
                                 f"（已接受 {接受['文件名']}，另见 {拆2['文件名']}）")
        finally:
            if 复核监听.poll() is None:
                复核监听.kill()
        # 返回前最后再取一次最新地址组，仍以同一唯一性判定收口。
        刷新地址(max(1, 截止 - monotonic()))
        return 导出返回, 确认返回, {**接受, "归属判定": 判定, "基线": 基线组,
                           "响应路径组": [a.get("路径") for a in 地址组]}
    finally:
        if 监听.poll() is None:
            监听.kill()
        # 监听成功失败都收尾，页面监视不住留。
        try:
            浏览.辅助动作("序时账接口", "监视收尾", 超时=10, **参数)
        except (OSError, ValueError):
            pass


必需列组 = (("核算组织", ("核算组织", "组织")), ("账簿", ("账簿", "账簿类型", "会计账簿")),
         ("记账日期", ("记账日期",)), ("状态", ("状态", "凭证状态")))


def 校验原生工作簿(内容, 任务, 总数):
    """只读逐行核对原生工作簿的表头、组织账簿归属、行数、日期与状态；不改任何列。"""
    try:
        原簿 = load_workbook(BytesIO(内容), read_only=True, data_only=True)
    except (BadZipFile, OSError, ValueError, KeyError):
        raise 阶段错误("文件校验", "金蝶原生导出文件无法完整打开") from None
    try:
        页 = 原簿.active
        页.reset_dimensions()
        行组 = list(页.values)
    finally:
        原簿.close()
    表头序 = 表头值 = 表头行号 = None
    for 行号, 行 in enumerate(行组):
        值组 = [str(v).strip() if v is not None else "" for v in 行]
        序组 = {}
        for 名称, 别名组 in 必需列组:
            序号 = next((i for 别名 in 别名组 for i, 值 in enumerate(值组) if 值 == 别名), None)
            if 序号 is None:
                序组 = None
                break
            序组[名称] = 序号
        if 序组 is not None:
            表头序, 表头值, 表头行号 = 序组, 值组, 行号
            break
    if 表头序 is None:
        raise 阶段错误("文件校验", "原生文件没有同时含有核算组织、账簿、记账日期和状态列的表头行")

    def 单元(行, 序号):
        原值 = 行[序号] if 序号 < len(行) else None
        return "" if 原值 is None else str(原值).strip()

    数据行 = [行 for 行 in 行组[表头行号 + 1:] if any(v is not None and str(v).strip() for v in 行)]
    if len(数据行) != 总数:
        raise 阶段错误("文件校验", f"原生文件数据行数 {len(数据行)} 与页面总数 {总数} 不一致")
    起 = datetime.strptime(任务["起日"], "%Y-%m-%d").date()
    止 = datetime.strptime(任务["止日"], "%Y-%m-%d").date()
    组织其余, 账簿其余, 状态异常, 日期异常 = [], [], [], []
    状态合法 = set(凭证状态集) | set(状态代码)
    for 行 in 数据行:
        组织值, 账簿值, 状态值 = (单元(行, 表头序["核算组织"]), 单元(行, 表头序["账簿"]), 单元(行, 表头序["状态"]))
        if 组织值 != 任务["组织"] and 组织值 not in 组织其余:
            组织其余.append(组织值)
        if 账簿值 != 任务["账簿"] and 账簿值 not in 账簿其余:
            账簿其余.append(账簿值)
        if 状态值 not in 状态合法 and 状态值 not in 状态异常:
            状态异常.append(状态值)
        原日期 = 行[表头序["记账日期"]] if 表头序["记账日期"] < len(行) else None
        if isinstance(原日期, datetime):
            日期 = 原日期.date()
        elif isinstance(原日期, date):
            日期 = 原日期
        elif isinstance(原日期, str) and re.fullmatch(r"[0-9]{4}-[0-9]{2}-[0-9]{2}", 原日期.strip()[:10]):
            日期 = date.fromisoformat(原日期.strip()[:10])
        else:
            日期 = None
        if 日期 is None:
            if "无法解析" not in 日期异常:
                日期异常.append(f"无法解析的值「{原日期}」")
        elif not (起 <= 日期 <= 止) and len(日期异常) < 3:
            日期异常.append(str(日期))
    if 组织其余:
        raise 阶段错误("文件校验", f"原生文件核算组织列与任务不一致，出现其他值：{'、'.join(map(repr, 组织其余[:3]))}")
    if 账簿其余:
        raise 阶段错误("文件校验", f"原生文件账簿列与任务不一致，出现其他值：{'、'.join(map(repr, 账簿其余[:3]))}")
    if 状态异常:
        raise 阶段错误("文件校验", f"原生文件状态列出现无法核对的值：{'、'.join(map(repr, 状态异常[:3]))}")
    if 日期异常:
        raise 阶段错误("文件校验", f"原生文件记账日期超出或无法核对 {任务['起日']} 至 {任务['止日']}："
                     + "；".join(日期异常[:3]))
    return len(表头值), len(数据行)


def 跨期序时账导出(浏览, 任务):
    """跨期序时账导出主入口：一次整段查询、页面核对、原生导出、下载归属与文件校验。

    返回 {"文件内容": 原始字节, "total": 行数, "列数": 列数, "行数依据": 文本, "证据": 摘要}；
    失败按阶段抛 ValueError，错误.阶段 标明 筛选设置/查询取数/发起导出/等待下载/文件校验。
    """
    任务 = 校验序时账任务(任务)
    查询任务 = {"功能": "凭证", "组织": 任务["组织"], "账簿": 任务["账簿"],
              "起日": 任务["起日"], "止日": 任务["止日"], "状态": "全部"}
    参数 = dict(任务=查询任务, 标识="gl_voucher", 类别="列表")
    # 辅助动作的形参“类别”指脚本类别，列表类别改名为“取数类别”传入页面动作，避免撞名。
    辅助参数 = dict(任务=查询任务, 标识="gl_voucher", 取数类别="列表")
    阶段 = "筛选设置"
    try:
        # 复用固定入口的筛选回读：组织、账簿逐项生效，历史记账日期一次写入整段起止，状态回读全部4种。
        浏览.打开("gl_voucher", "列表")
        浏览.当前页面 = None
        while 待设置 := 浏览.等待("准备", **参数).get("待设置"):
            条件 = 待设置[0]
            浏览.页面("打开选择", **参数, 字段=条件["字段"], 值=条件["值"])
            浏览.等待("选择", **参数, 字段=条件["字段"], 值=条件["值"])
        阶段 = "查询取数"
        # 只查询一次：刷新后等分页组件实计 total 与导出前筛选回读稳定，不整表翻页、绝不按月拆分；
        # 逐行核对改在下载的原生文件内进行。
        浏览.页面("开始", **参数)
        摘要 = 序时账动作(浏览, "读总数", 等待秒数=读总数等待秒, **辅助参数)
        if not 摘要:
            raise 阶段错误(阶段, "页面未在限时内确认业务实计总数与导出前筛选回读")
        阶段 = "发起导出"
        导出返回, 确认返回, 下载 = 下载并确认(浏览, 辅助参数, 下载等待秒)
        阶段 = "文件校验"
        内容 = 读取下载文件(下载["路径"], 下载["大小"])
        列数, 行数 = 校验原生工作簿(内容, 任务, 摘要["total"])
    except 批次中断:
        raise
    except ValueError as 错误:
        if not getattr(错误, "阶段", None):
            错误.阶段 = 阶段
        raise
    证据 = {"筛选回读": "组织、账簿、记账日期起止与全部4种状态经页面回读核对，导出前重读一致",
          "列表总数": 摘要["total"], "总数依据": 摘要.get("总数依据"), "每页行数": 摘要.get("每页"),
          "确认": {"方式": 确认返回.get("确认方式"), "诊断": 确认返回.get("诊断"),
                 "导出项": 导出返回.get("导出项"), "opk": 导出返回.get("opk"),
                 "业务确认接口": "已核实（零参业务回调转调 buttonClick(MESSAGE_BTN_KEY.Yes)，"
                             "确认组件 isConfirm/confirmType/buttonType 与现场证据一致；"
                             "形态不符或未知接口保持零调用并给诊断）",
                 "现场待验": False,
                 "说明": "调用成功不代表已下载；导出结果以本轮独有响应标识核对，"
                       "不以监听先后为凭"},
          "下载": {"ID": 下载["ID"], "文件名": 下载["文件名"], "大小": 下载["大小"],
                 "来源": 下载["下载路径"], "归属判定": 下载["归属判定"],
                 "基线": 下载.get("基线", []), "取件路径组": 下载.get("响应路径组", [])}}
    return {"文件内容": 内容, "total": 摘要["total"], "列数": 列数,
          "行数依据": "页面分页total与原生文件数据行数核对一致", "证据": 证据}


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    解析 = ArgumentParser(description=__doc__)
    解析.add_argument("--入口", help="已在财务共享中确认的星瀚业务根地址")
    解析.add_argument("--配置", help="本次选中的 OpenCLI 浏览器配置")
    解析.add_argument("--任务", type=Path, help="跨期序时账任务（对象，或只含一项的数组）")
    解析.add_argument("--输出目录", type=Path)
    参数 = 解析.parse_args()
    if not 参数.入口 or not 参数.任务 or not 参数.输出目录:
        解析.error("请提供业务入口、任务和输出目录")
    u = urlsplit(参数.入口)
    if u.scheme not in ("http", "https") or not u.hostname or u.username or u.query or u.fragment or u.path != "/ierp/":
        解析.error("业务入口须是已确认的星瀚业务根地址")
    try:
        原始 = json.loads(参数.任务.read_text(encoding="utf-8-sig"))
        if isinstance(原始, list):
            if len(原始) != 1:
                解析.error("本入口一次只接受一项跨期序时账任务")
            原始 = 原始[0]
        任务 = 校验序时账任务(原始)
        参数.输出目录.mkdir(parents=True, exist_ok=True)
        浏览 = 会话(参数.入口, 参数.配置)
        try:
            数据 = 跨期序时账导出(浏览, 任务)
            内容 = 数据["文件内容"]
            文件 = 落盘工作簿(参数.输出目录,
                          文件名字段(f"{任务['组织']}_跨期序时账_{任务['起日']}_{任务['止日']}") + ".xlsx", 内容)
        finally:
            try:
                浏览.关闭()
            except (OSError, ValueError) as 关闭错误:
                print(f"本次会话未确认关闭全部自有标签：{关闭错误}", file=sys.stderr, flush=True)
    except (OSError, ValueError) as 错误:
        记录 = {"功能": "跨期序时账", "失败": str(错误)}
        if getattr(错误, "阶段", None):
            记录["阶段"] = 错误.阶段
        print(json.dumps(记录, ensure_ascii=False))
        return 1
    记录 = {"功能": "跨期序时账", "行数": 数据["total"], "列数": 数据["列数"],
          "文件": str(文件.resolve()), "摘要": sha256(内容).hexdigest(), "证据": 数据["证据"]}
    print(json.dumps(记录, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
