"""验证跨期序时账原生导出：任务校验、总数核对、导出定位、下载归属与原生文件校验。"""
import json
import os
from datetime import date, datetime, timedelta
from pathlib import Path
from subprocess import run
import sys
import unittest
from unittest.mock import patch

from openpyxl import Workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from 星瀚原生序时账 import 令牌哈希, 拆解下载地址, 收取下载监听, 校验序时账任务, 校验原生工作簿, 跨期序时账导出

下载地址 = ("https://example.invalid/ierp/attachment/download.do"
          "?downloadId=DL123&fileId=FILE1&token=TOK&ts=170")
下载路径脱敏 = "https://example.invalid/ierp/attachment/download.do"
响应地址组 = [{"路径": 下载路径脱敏, "键值指纹": [令牌哈希(对) for 对 in
           ("downloadId=DL123", "fileId=FILE1", "token=TOK", "ts=170")]}]
默认响应 = {"完成": True, "监视已建立": True, "响应已到达": True, "地址组": 响应地址组}


脚本目录 = Path(__file__).resolve().parents[1] / "scripts"
Node = Path(os.environ.get("ProgramFiles", r"C:\Program Files")) / "nodejs" / "node.exe"
合法任务 = {"功能": "跨期序时账", "组织": "样本组织", "账簿": "样本账簿",
          "起日": "2026-01-01", "止日": "2026-10-31"}


def 原生样本(目录, *, 行数=5, 文件名="导出列表_凭证_样本.xlsx", 组织="样本组织", 账簿="样本账簿",
           日期=None, 状态="已审核", 账簿列名="账簿类型"):
    """构造 28 列的金蝶原生导出样本工作簿（含制单、来源系统、过账等额外列）。"""
    表头 = ["核算组织", 账簿列名, "期间", "记账日期", "凭证类型", "凭证号", "状态", "借方金额", "贷方金额",
          "制单人", "来源系统", "是否过账"] + [f"扩展列{i}" for i in range(16)]
    表 = Workbook()
    页 = 表.active
    页.append(表头)
    for i in range(行数):
        天 = date.fromisoformat(日期[i]) if 日期 else date(2026, 3, 1) + timedelta(days=i)
        页.append([组织, 账簿, "2026年3期", datetime(天.year, 天.month, 天.day), "记", f"{i + 1:05d}",
                 状态, 100.5, 0, "张三", "总账", "是"] + [i] * 16)
    路径 = Path(目录) / 文件名
    表.save(路径)
    return 路径, 路径.read_bytes()


class 假会话:
    入口 = "https://example.invalid/ierp/"

    def __init__(self, 读总数="default", 诊断提示="", 导出响应="default"):
        self.调用 = []
        self.页 = "列表页"
        self.列表页 = "列表页"
        self.读总数 = {"完成": True, "total": 5, "每页": 5, "总数依据": "分页组件total"} \
            if 读总数 == "default" else 读总数
        self.导出响应 = 默认响应 if 导出响应 == "default" else 导出响应
        self.诊断提示 = 诊断提示
        self.准备次数 = 0
        self.条件 = []

    def 打开(self, 标识, 类别):
        self.调用.append(("打开", 标识, 类别))
        self.当前页面 = None

    def 等待(self, 动作, **参数):
        self.调用.append((动作, 参数.get("字段")))
        if 动作 == "准备":
            self.准备次数 += 1
            待设置 = [] if self.准备次数 > 1 else [{"字段": "历史记账日期", "值": "2026-01-01,2026-10-31"}]
            return {"完成": True, "待设置": 待设置}
        if 动作 == "选择":
            self.条件.append((参数.get("字段"), 参数.get("值")))
            return {"完成": True}
        raise AssertionError("假会话未预期等待 " + 动作)

    def 页面(self, 动作, **参数):
        self.调用.append((动作, 参数.get("字段"), 参数.get("页")))
        return {}

    def 辅助动作(self, 类别, 动作, **参数):
        assert 类别 == "序时账接口", 类别
        self.调用.append(("序时账接口", 动作))
        if 动作 == "读总数":
            结果 = self.读总数
        elif 动作 == "列表导出":
            结果 = {"完成": True, "导出项": "exportbylist", "opk": "exportlistbyselectfields"}
        elif 动作 == "导出确认":
            结果 = {"完成": True, "确认方式": "业务确认接口", "业务确认接口": "已核实",
                  "诊断": {"弹窗": 1, "确定": 1, "业务确认接口": "已核实",
                         "调用次数": 1, "DOM点击次数": 0}}
        elif 动作 == "导出响应":
            结果 = self.导出响应
        elif 动作 == "监视收尾":
            结果 = {"完成": True, "已收尾": True}
        elif 动作 == "导出诊断":
            结果 = {"完成": True, "提示": self.诊断提示}
        else:
            raise AssertionError("假会话未预期动作 " + 动作)
        if 结果 is None:
            return None
        if 结果.get("错误"):
            raise ValueError(结果["错误"])
        return 结果


def 配置下载(臂组):
    """伪造下载监听：按启动顺序依次弹出各臂的返回记录；超出臂组的臂一律返回空输出。"""
    序列 = list(臂组)

    def 启动(浏览, 超时秒, 模式=None):
        浏览.调用.append(("下载监听", "启动", 模式))
        弹出 = 序列.pop(0) if 序列 else None

        class 进程:
            def poll(self):
                return True

            def kill(self):
                pass

            def communicate(self, timeout=None):
                return ("" if 弹出 is None else json.dumps(弹出)), ""
        return 进程()
    return 启动


class 序时账导出测试(unittest.TestCase):
    def 运行前端测试(self, 场景):
        前置 = """
const assert = require('node:assert/strict');
const fs = require('node:fs');
const 加载 = 名称 => eval('(' + fs.readFileSync(名称 + '.js', 'utf8') + ')');
global.window = global;
global.getComputedStyle = () => ({visibility: 'visible'});
const 节点 = (innerText = '', 属性 = {}) => ({innerText, children: [], getClientRects: () => [1], ...属性});
const 控件 = (名称, 输入组 = [], 附加文字 = '') => 节点(名称 + 附加文字, {
    querySelector: s => ['.kd-cq-field-title-wrap', '.kd-cq-querypanel-compact-item-text'].includes(s) ? 节点(名称) : null,
    querySelectorAll: s => s === 'input' ? 输入组 : [],
});
"""
        r = run([Node, "-"], cwd=脚本目录, input=前置 + "\n(async () => {\n" + 场景 +
                "\n})().catch(error => { console.error(error); process.exitCode = 1; });",
                capture_output=True, encoding="utf-8", timeout=10)
        self.assertEqual(r.returncode, 0, r.stderr or r.stdout)

    def 完整导出(self, 暂存目录, *, 下载记录=None, 臂组=None, 读总数="default", 诊断提示="",
              导出响应="default", 行数=5, **样本参数):
        路径, 字节 = 原生样本(暂存目录, 行数=行数, **样本参数)
        if 下载记录 is None:
            下载记录 = {"state": "complete", "id": "新1", "filename": str(路径),
                      "url": 下载地址, "totalBytes": len(字节)}
        浏览 = 假会话(读总数=读总数, 诊断提示=诊断提示, 导出响应=导出响应)
        with patch("星瀚原生序时账.启动下载监听",
                   配置下载([None, 下载记录, None] if 臂组 is None else 臂组)):
            数据 = 跨期序时账导出(浏览, dict(合法任务))
        return 浏览, 数据, 字节

    def test_跨期序时账须成对起止日(self):
        任务 = 校验序时账任务(dict(合法任务, 组织=" 样本组织 "))
        self.assertEqual((任务["功能"], 任务["组织"]), ("跨期序时账", "样本组织"))
        校验序时账任务(dict(合法任务, 状态="全部"))
        with self.assertRaisesRegex(ValueError, "止日"):
            校验序时账任务({k: v for k, v in 合法任务.items() if k != "止日"})
        with self.assertRaisesRegex(ValueError, "晚于终点"):
            校验序时账任务(dict(合法任务, 起日="2026-11-01"))
        with self.assertRaisesRegex(ValueError, "起日"):
            校验序时账任务(dict(合法任务, 起日="2026/01/01"))
        with self.assertRaisesRegex(ValueError, "全部"):
            校验序时账任务(dict(合法任务, 状态="已审核"))
        with self.assertRaisesRegex(ValueError, "未支持的条件"):
            校验序时账任务(dict(合法任务, 期间="2026年3期"))
        with self.assertRaisesRegex(ValueError, "未支持的条件"):
            校验序时账任务(dict(合法任务, 附件="影像"))
        with self.assertRaisesRegex(ValueError, "账簿"):
            校验序时账任务({"功能": "跨期序时账", "组织": "样本组织", "起日": "2026-01-01", "止日": "2026-10-31"})

    def test_跨期总数以稳定分页total实计核对(self):
        from tempfile import TemporaryDirectory
        with TemporaryDirectory() as 暂存:
            浏览, 数据, 字节 = self.完整导出(暂存)
            self.assertEqual(数据["total"], 5)
            self.assertEqual(数据["证据"]["总数依据"], "分页组件total")
            self.assertEqual(数据["证据"]["下载"]["归属判定"], "同源取件路径与全部查询键值一致")
            self.assertFalse(数据["证据"]["确认"]["现场待验"])
            self.assertIn("已核实", 数据["证据"]["确认"]["业务确认接口"])
            # 一次整段查询：打开与刷新各一次；不再整表翻页，也不逐期轮询。
            self.assertEqual([项 for 项 in 浏览.调用 if 项[0] == "打开"], [("打开", "gl_voucher", "列表")])
            self.assertEqual(sum(1 for 项 in 浏览.调用 if 项[0] == "开始"), 1)
            动作序列 = [项[0] for 项 in 浏览.调用]
            self.assertNotIn("进度", 动作序列)
            self.assertNotIn("翻页", 动作序列)
            self.assertIn(("历史记账日期", "2026-01-01,2026-10-31"), 浏览.条件)
            self.assertIn(("序时账接口", "读总数"), 浏览.调用)
            with TemporaryDirectory() as 另存:
                路径, _ = 原生样本(另存, 行数=3)
                错样本 = {"state": "complete", "id": "dl-2", "filename": str(路径),
                        "url": 下载地址, "totalBytes": 路径.stat().st_size}
                浏览 = 假会话()
                with patch("星瀚原生序时账.启动下载监听", 配置下载([None, 错样本, None])):
                    with self.assertRaisesRegex(ValueError, "不一致"):
                        跨期序时账导出(浏览, dict(合法任务))
                # 页面侧未取得业务实计总数（占位 100000 泄漏）时不得当作总数继续。
                浏览 = 假会话(读总数={"错误": "分页总数 100000 达到计数上限 100000，未取得业务实计总数"})
                with self.assertRaisesRegex(ValueError, "实计总数"):
                    跨期序时账导出(浏览, dict(合法任务))
                # 实计总数迟迟无法确认（分页组件不回填）必须限时报错，而不是拿占位数继续。
                浏览 = 假会话(读总数=None)
                with patch("星瀚原生序时账.读总数等待秒", 0.4):
                    with self.assertRaisesRegex(ValueError, "未在限时内确认"):
                        跨期序时账导出(浏览, dict(合法任务))

    def test_列表导出唯一定位子项与确认框(self):
        源码 = (脚本目录 / "星瀚序时账接口.js").read_text(encoding="utf-8")
        # 确认不得构造合成事件对象，只能经浏览器原生点击事件（官方 DOM 接口）触发页面自身处理。
        self.assertNotIn("nativeEvent", 源码)
        self.assertNotIn('type: "click"', 源码)
        self.assertNotIn("按动作", 源码)
        self.assertNotIn("dispatchEvent", 源码)
        self.assertNotIn(".click(", 源码)
        场景 = r"""
const 动作 = 加载('星瀚序时账接口');
window.__星瀚页面接口 = 加载('星瀚页面接口')();
window.__星瀚固定动作 = 加载('星瀚后台取数');
location = new URL('https://example.invalid/ierp/index.html?billFormId=gl_voucher');
// 取件监视用的假 MutationObserver：记录回调供场景模拟新增 iframe 与 src 变化。
global.MutationObserver = class {
    constructor(回调) { window.__最新观察回调 = 回调; }
    observe() {}
    disconnect() {}
};
const 点击组 = [];
const 工具 = {model: {key: 'baritemap'}, dropDownItems: [
    {key: 'printvoucher', title: '打印凭证'},
    {key: 'exportbylist', title: '按列表导出', opk: 'exportlistbyselectfields'}],
    onDropDownClick(键, opk) { 点击组.push([键, opk]); }};
const 按钮 = () => 节点('更多', {getAttribute: () => 'baritemap', __reactFiberSample: {memoizedProps: 工具}});
document = {querySelectorAll: s => s === '[data-btn-key="baritemap"]' ? [按钮()] : [],
    body: {innerText: ''}};
assert.deepEqual(动作('列表导出', {}),
    {完成: true, 导出项: 'exportbylist', opk: 'exportlistbyselectfields'});
assert.deepEqual(点击组, [['exportbylist', 'exportlistbyselectfields']]);
点击组.length = 0;
工具.dropDownItems = [{key: 'exportbylist', title: '按列表导出'}, {key: 'exportbylist', title: '按列表导出'}];
assert.match(动作('列表导出', {}).错误, /导出入口未唯一定位/);
assert.deepEqual(点击组, []);
工具.dropDownItems = [{key: 'exportbylist', title: '导出清单'}];
assert.match(动作('列表导出', {}).错误, /导出入口未唯一定位/);
工具.dropDownItems = [{key: 'printvoucher', title: '打印凭证'}];
assert.match(动作('列表导出', {}).错误, /导出入口未唯一定位/);
工具.dropDownItems = [{key: 'exportbylist', title: '按列表导出', opk: 'exportlistbyselectfields'}];
document = {querySelectorAll: s => s === '[data-btn-key="baritemap"]' ? [按钮(), 按钮()] : []};
assert.match(动作('列表导出', {}).错误, /导出入口未唯一定位/);

// 正例：真机形态（20:28 独立定位）——buttonClick 在 fiber.stateNode，元数据在 memoizedProps
//（props 没有该方法），按钮实际回调是自身 fiber.memoizedProps.onClick 的零参薄封装；
// 向上有界遍历核验后直接调用，枚举由闭包原厂传入，不传事件、不触发 DOM 点击。
let DOM点击 = 0;
const 业务调用组 = [];
const 枚举 = {MESSAGE_BTN_KEY: {Yes: 'Yes原厂枚举', No: 'No原厂枚举'}};
const 确认实例 = {buttonClick(键) { 业务调用组.push(键); return '已确认'; }};
const 是封装 = function () { return 确认实例.buttonClick(枚举.MESSAGE_BTN_KEY.Yes); };
const 是取消 = function () { return 确认实例.buttonClick(枚举.MESSAGE_BTN_KEY.No); };
const 是未知 = function (事件) { DOM点击++; return 事件; };
const 元数据 = 字符串 => ({isConfirm: 字符串 ? 'true' : true,
    confirmType: 字符串 ? '0' : 0, buttonType: 字符串 ? '1' : 1});
const 确定 = (绑定, 组件属性 = 元数据(false), stateNode = 确认实例) =>
    节点('确定', {click() { DOM点击++; },
        __reactFiberSample: {memoizedProps: {className: 'a', onClick: 绑定, children: []},
            return: {memoizedProps: 组件属性, stateNode}}});
const 纯确定 = () => 节点('确定', {click() { DOM点击++; }});
const 确认弹窗 = (组, 内容 = '确定是否导出？') =>
    节点(内容, {querySelectorAll: s => s === 'div,span,button,a' ? 组 : []});
const 挂确认 = (组, 页内iframe = []) => {
    document = {querySelectorAll: s => ({
        '.kd-cq-bill-modal,.kd-cq-modal,[role=dialog]': [确认弹窗(组)],
        iframe: 页内iframe}[s] || []), body: {innerText: ''}};
};
// 旧取件 iframe 先于监视存在：进入基线，不算本轮证据，也不阻塞真正的新文件。
const 旧取件 = 节点('', {src: 'https://example.invalid/ierp/attachment/download.do?downloadId=OLD&fileId=OLD&token=OLD&ts=0',
    tagName: 'IFRAME'});
挂确认([确定(是封装)], [旧取件]);
const 正例 = 动作('导出确认', {});
assert.deepEqual(正例, {完成: true, 确认方式: '业务确认接口', 业务确认接口: '已核实',
    诊断: {弹窗: 1, 确定: 1, 确认弹窗内容: '确定是否导出？', 业务确认接口: '已核实',
        调用次数: 1, DOM点击次数: 0}});
assert.deepEqual(业务调用组, ['Yes原厂枚举']);
assert.equal(DOM点击, 0);
// 正例二：现场元数据为字符串表示（"true"/"0"/"1"）时同样严格接受。
挂确认([确定(是封装, 元数据(true))]);
assert.equal(动作('导出确认', {}).诊断.业务确认接口, '已核实');
assert.deepEqual(业务调用组, ['Yes原厂枚举', 'Yes原厂枚举']);
// 负例：取消形态 / 未知事件处理 / 元数据不符 / stateNode 无 buttonClick / 纯 DOM 节点——零调用。
挂确认([确定(是取消)]);
const 取消回执 = 动作('导出确认', {});
assert.equal(取消回执.待核实业务确认接口, true);
assert.match(取消回执.错误, /形态不符/);
assert.deepEqual(取消回执.诊断, {弹窗: 1, 确定: 1, 确认弹窗内容: '确定是否导出？',
    业务确认接口: '待核实', 调用次数: 0, DOM点击次数: 0});
挂确认([确定(是未知)]);
assert.equal(动作('导出确认', {}).待核实业务确认接口, true);
挂确认([确定(是封装, {...元数据(false), buttonType: '2'})]);
assert.equal(动作('导出确认', {}).待核实业务确认接口, true);
挂确认([确定(是封装, 元数据(false), {})]);
assert.equal(动作('导出确认', {}).待核实业务确认接口, true);
挂确认([纯确定()]);
assert.equal(动作('导出确认', {}).待核实业务确认接口, true);
assert.equal(DOM点击, 0);
assert.deepEqual(业务调用组, ['Yes原厂枚举', 'Yes原厂枚举']);
// 弹窗内容不符 / 无弹窗 / 双「确定」——零调用。
挂确认([确定(是封装)]);
document = {querySelectorAll: s => s === '.kd-cq-bill-modal,.kd-cq-modal,[role=dialog]' ?
    [确认弹窗([确定(是封装)], '其他确认内容')] : [], body: {innerText: ''}};
assert.equal(动作('导出确认', {}).待核实业务确认接口, true);
// 无弹窗等待；诊断经“导出诊断”可复核。
document = {querySelectorAll: () => [], body: {innerText: ''}};
assert.equal(动作('导出确认', {}), null);
assert.match(动作('导出诊断', {}).提示, /确认步骤/);
// 双「确定」不唯一：不调用。
document = {querySelectorAll: s => s === '.kd-cq-bill-modal,.kd-cq-modal,[role=dialog]' ?
    [确认弹窗([确定(是封装), 确定(是封装)])] : [], body: {innerText: ''}};
assert.match(动作('导出确认', {}).错误, /未找到唯一的导出确认入口/);
assert.deepEqual(业务调用组, ['Yes原厂枚举', 'Yes原厂枚举']);
assert.equal(DOM点击, 0);

document = {querySelectorAll: () => [], body: {innerText: '按列表导出失败：字段缺失'}};
assert.match(动作('导出诊断', {}).提示, /导出失败/);

// 读总数：复用固定“准备”重读筛选，取分页组件实计 total；占位 100000 与首屏口径分别处理。
const 过滤 = [控件('核算组织', [], '样本组织'), 控件('账簿类型', [], '样本账簿'),
    控件('记账日期', [], '2026-01-01至2026-10-31'), 控件('状态', [], '暂存 已提交 已审核 已作废')];
const 分页组件 = 总数 => 节点('', {__reactFiberSample: {memoizedProps: {pageSize: 1000, total: 总数, onChange() {}}}});
const 核对任务 = {组织: '样本组织', 账簿: '样本账簿', 起日: '2026-01-01', 止日: '2026-10-31', 状态: '全部'};
const 调用读总数 = () => 动作('读总数', {任务: 核对任务, 标识: 'gl_voucher', 取数类别: '列表'});
const 取数 = 覆盖 => ({列: {org_name: 0}, 分段: new Map([[1, [1, 2, 3]]]), 应有: 3, 计数上限: 100000, ...覆盖});
const 挂载 = (总数, 覆盖 = {}) => {
    分页 = 分页组件(总数);
    document = {querySelectorAll: s => ({
        '.kd-cq-querypanel-compact-item': 过滤, '.kd-cq-pagination': [分页]}[s] || [])};
    window.__星瀚取数 = 取数(覆盖);
};
let 分页;
挂载(3);
assert.deepEqual(调用读总数(), {完成: true, total: 3, 每页: 1000, 总数依据: '分页组件total'});
挂载(100000, {需实计: true, 实计已返回: false, 分段: new Map([[1, new Array(1000).fill(1)]])});
assert.equal(调用读总数(), null);
挂载(100000, {需实计: true, 实计已返回: true, 分段: new Map([[1, new Array(1000).fill(1)]])});
const 顶格 = 调用读总数();
assert.equal(顶格.total, 100000);
assert.match(顶格.总数依据, /达到计数上限/);
挂载(100000, {需实计: false, 实计已返回: false, 分段: new Map([[1, new Array(1000).fill(1)]])});
assert.match(调用读总数().错误, /未取得业务实计总数/);
挂载(3, {分段: new Map([[1, [1, 2]]])});
assert.equal(调用读总数(), null);
挂载(3, {列: null});
assert.equal(调用读总数(), null);
挂载(0, {分段: new Map([[1, []]]), 应有: 0});
assert.match(调用读总数().错误, /零行/);
document = {querySelectorAll: s => s === '.kd-cq-querypanel-compact-item' ? 过滤 : []};
window.__星瀚取数 = 取数({});
assert.deepEqual(调用读总数(), {完成: true, total: 3, 每页: null, 总数依据: '无分页组件，按单页实计'});
window.__星瀚取数 = 取数({应有: 5});
assert.equal(调用读总数(), null);
window.__星瀚取数 = {列: {org_name: 0}, 分段: new Map([[1, []]]), 应有: 0};
assert.match(调用读总数().错误, /零行/);
window.__星瀚取数 = 取数({错误: '查询接口返回异常状态 403'});
assert.match(调用读总数().错误, /403/);
window.__星瀚固定动作 = () => ({完成: true, 待设置: [{字段: '历史记账日期'}]});
assert.match(调用读总数().错误, /导出前筛选回读不一致.*历史记账日期/s);
window.__星瀚固定动作 = () => ({错误: '后台页面身份不符，检查登录和业务入口'});
assert.match(调用读总数().错误, /后台页面身份不符/);
delete window.__星瀚固定动作;
assert.match(调用读总数().错误, /固定取数动作未安装/);

// 取件监视（20:38 现场）：基线快照排除旧 iframe；只白名单同源已核验下载路径的新增/src 变化；
// 同址去重；快捷键字符串与同源其他路径不采集；导出响应只回脱敏路径与全键值指纹（与 Python 侧一致）。
挂确认([确定(是封装)], [旧取件]);
assert.equal(动作('导出确认', {}).诊断.业务确认接口, '已核实');   // 确认成功即装监视（旧取件已入基线）
const 新取件 = 节点('', {src: '', tagName: 'IFRAME'});
// 真机会把 iframe 包在新增容器里，插入时 src 可能仍为空、随后才回填。
const 包裹 = 节点('', {tagName: 'DIV', querySelectorAll: s => s === 'iframe' ? [新取件] : []});
const 干扰iframe = 节点('', {src: 'https://example.invalid/ierp/other.do?x=1', tagName: 'IFRAME'});
const 快捷键iframe = 节点('', {src: '/ierp/alt+shift+m', tagName: 'IFRAME'});
const 旧地址复现 = 节点('', {src: 'https://example.invalid/ierp/attachment/download.do?downloadId=OLD&fileId=OLD&token=OLD&ts=0',
    tagName: 'IFRAME'});
window.__最新观察回调([
    {type: 'childList', addedNodes: [干扰iframe]},
    {type: 'childList', addedNodes: [快捷键iframe]},
    {type: 'childList', addedNodes: [旧地址复现]},
    {type: 'childList', addedNodes: [包裹]},
]);
新取件.src = 'https://example.invalid/ierp/attachment/download.do?downloadId=DL123&fileId=FILE1&token=TOK&ts=170';
window.__最新观察回调([
    {type: 'attributes', target: 新取件},
    {type: 'childList', addedNodes: [包裹]},
]);
const 取件 = 动作('导出响应', {});
assert.deepEqual(取件, {完成: true, 监视已建立: true, 响应已到达: true,
    地址组: [{路径: 'https://example.invalid/ierp/attachment/download.do',
        键值指纹: ['__指纹1__', '__指纹2__', '__指纹3__', '__指纹4__']}]});
assert.equal(JSON.stringify(取件.地址组).includes('?'), false);
// 监听成功失败都收尾退出，不住留。
assert.deepEqual(动作('监视收尾', {}), {完成: true, 已收尾: true});
assert.deepEqual(动作('导出响应', {}), {完成: true, 监视已建立: false, 响应已到达: false,
    地址组: []});
"""
        self.运行前端测试(场景
            .replace("__令牌指纹__", 令牌哈希("FILE1"))
            .replace("__指纹1__", 令牌哈希("downloadId=DL123"))
            .replace("__指纹2__", 令牌哈希("fileId=FILE1"))
            .replace("__指纹3__", 令牌哈希("token=TOK"))
            .replace("__指纹4__", 令牌哈希("ts=170")))
        # 流程级正反例（20:38 现场）：取件 IFRAME 全键值指纹一致才接受；
        # 仅共享一个键值不得接受；两个不同可归属项歧义停止；基线旧件不误收。
        from tempfile import TemporaryDirectory
        with TemporaryDirectory() as 暂存:
            路径, 字节 = 原生样本(暂存)
            新记录 = {"state": "complete", "id": "新1", "filename": str(路径), "url": 下载地址,
                    "totalBytes": len(字节)}
            浏览 = 假会话()
            with patch("星瀚原生序时账.启动下载监听", 配置下载([None, 新记录, None])):
                数据 = 跨期序时账导出(浏览, dict(合法任务))
            self.assertEqual(数据["证据"]["下载"]["归属判定"], "同源取件路径与全部查询键值一致")
            self.assertEqual(数据["证据"]["下载"]["取件路径组"], [下载路径脱敏])
            # 只共享 fileId 一个键值：不得接受。
            部分匹配 = {"state": "complete", "id": "部分", "filename": str(路径),
                      "url": "https://example.invalid/ierp/attachment/download.do"
                           "?downloadId=别的&fileId=FILE1&token=别的&ts=9",
                      "totalBytes": len(字节)}
            浏览 = 假会话()
            with patch("星瀚原生序时账.启动下载监听", 配置下载([None, 部分匹配, None])), \
                    patch("星瀚原生序时账.响应捕获秒", 0.4):
                with self.assertRaisesRegex(ValueError, "未稳定"):
                    跨期序时账导出(浏览, dict(合法任务))
            # 两个不同可归属项：歧义停止。
            双地址 = {"完成": True, "监视已建立": True, "响应已到达": True, "地址组": 响应地址组 + [
                    {"路径": 下载路径脱敏, "键值指纹": [令牌哈希(对) for 对 in
                                    ("downloadId=其他", "fileId=别的", "token=别的", "ts=9")]}]}
            浏览 = 假会话(导出响应=双地址)
            with patch("星瀚原生序时账.启动下载监听", 配置下载([None, 新记录])), \
                    patch("星瀚原生序时账.响应捕获秒", 0.4):
                with self.assertRaisesRegex(ValueError, "归属不明.*两个不同的可归属取件地址"):
                    跨期序时账导出(浏览, dict(合法任务))

    def test_导出文件只认发起后新增且可打开(self):
        from tempfile import TemporaryDirectory
        with TemporaryDirectory() as 暂存:
            目录 = Path(暂存)
            旧路径, 旧字节 = 原生样本(目录, 文件名="导出列表_凭证_上一笔.xlsx", 组织="另一组织")
            新路径, 字节 = 原生样本(目录)
            旧件 = {"state": "complete", "id": "旧1", "filename": str(旧路径),
                  "url": "https://example.invalid/ierp/download.jsp?fileId=OLD1&sig=SECRET9",
                  "totalBytes": 123}
            并发件 = {"state": "complete", "id": "并发1", "filename": str(旧路径),
                    "url": "https://example.invalid/ierp/download.jsp?fileId=OTHER",
                    "totalBytes": 456}
            新件 = {"state": "complete", "id": "新1", "filename": str(新路径),
                  "url": 下载地址, "totalBytes": len(字节)}
            # 反例一：监听开始即回捞近窗旧件——登记基线并拒收，真正的新下载不被遮蔽、不被误取。
            # 臂次序：基线臂回捞旧件、基线臂空、主臂回捞旧件（拒收重开）、重开臂得新件、复核臂空。
            浏览 = 假会话()
            with patch("星瀚原生序时账.启动下载监听", 配置下载([旧件, None, 旧件, 新件, None])):
                数据 = 跨期序时账导出(浏览, dict(合法任务))
            self.assertEqual(数据["文件内容"], 字节)
            self.assertNotEqual(数据["文件内容"], 旧字节)
            self.assertEqual(数据["证据"]["下载"]["ID"], "新1")
            self.assertEqual(数据["证据"]["下载"]["归属判定"], "同源取件路径与全部查询键值一致")
            self.assertEqual([项["ID"] for 项 in 数据["证据"]["下载"]["基线"]], ["旧1"])
            # 脱敏：证据与回执不得出现带查询参数的地址或签名值。
            证据文本 = json.dumps(数据["证据"], ensure_ascii=False)
            self.assertNotIn("SECRET9", 证据文本)
            self.assertNotIn("?", 证据文本)
            self.assertEqual(数据["证据"]["下载"]["来源"], 下载路径脱敏)
            全顺序 = 浏览.调用
            首次监听 = next(i for i, 项 in enumerate(全顺序) if 项[0] == "下载监听")
            self.assertLess(全顺序.index(("序时账接口", "读总数")), 首次监听)
            self.assertLess(首次监听, 全顺序.index(("序时账接口", "列表导出")))
            self.assertLess(全顺序.index(("序时账接口", "列表导出")),
                            全顺序.index(("序时账接口", "导出确认")))
            动作序列 = [项[0] for 项 in 全顺序]
            self.assertNotIn("进度", 动作序列)
            self.assertNotIn("翻页", 动作序列)
            # 反例二：并发同名不同令牌——路径同、查询值不同，不得顶替本轮文件。
            浏览 = 假会话()
            with patch("星瀚原生序时账.启动下载监听", 配置下载([None, 并发件, 新件, None])):
                数据 = 跨期序时账导出(浏览, dict(合法任务))
            self.assertEqual(数据["证据"]["下载"]["ID"], "新1")
            # 反例三：与本轮响应同令牌的旧件也不能顶替——基线先行登记拒收。
            同令牌旧件 = dict(旧件, id="旧配", url=下载地址, filename=str(目录 / "导出列表_凭证_旧配.xlsx"))
            浏览 = 假会话()
            with patch("星瀚原生序时账.启动下载监听", 配置下载([同令牌旧件, None, 同令牌旧件, 新件, None])):
                数据 = 跨期序时账导出(浏览, dict(合法任务))
            self.assertEqual(数据["证据"]["下载"]["ID"], "新1")
            # 反例四：两个候选都命中本轮响应——归属不明，拒绝交付。
            匹配2 = dict(新件, id="新2", filename=str(目录 / "导出列表_凭证_另一.xlsx"))
            浏览 = 假会话()
            with patch("星瀚原生序时账.启动下载监听", 配置下载([None, 新件, 匹配2])):
                with self.assertRaisesRegex(ValueError, "归属不明"):
                    跨期序时账导出(浏览, dict(合法任务))
            # 遗留磁盘文件即使同名前缀也不读：只读被接受记录指向的文件。
            浏览 = 假会话()
            with patch("星瀚原生序时账.启动下载监听", 配置下载([None, 新件, None])):
                数据 = 跨期序时账导出(浏览, dict(合法任务))
            self.assertEqual(数据["文件内容"], 字节)
            self.assertNotEqual(数据["文件内容"], 旧字节)
            # 大小与下载记录不一致属于未稳定。
            坏记录 = dict(新件, totalBytes=len(字节) + 3)
            浏览 = 假会话()
            with patch("星瀚原生序时账.启动下载监听", 配置下载([None, 坏记录])), \
                    patch("星瀚原生序时账.文件稳定窗口秒", 0.2):
                with self.assertRaisesRegex(ValueError, "未稳定"):
                    跨期序时账导出(浏览, dict(合法任务))
            # 不使用 downloads.search 挑文件。
            for 文件 in ("星瀚原生序时账.py", "星瀚序时账接口.js"):
                self.assertNotIn("downloads.search", (脚本目录 / 文件).read_text(encoding="utf-8"))
        # 监听输出解析：包装结构可解、非 complete 忽略、空输出与坏输出视为无结果。
        class 假监听进程:
            def __init__(self, 文本):
                self.文本 = 文本

            def communicate(self, timeout=None):
                return self.文本, ""

            def poll(self):
                return True

            def kill(self):
                pass
        self.assertIsNone(收取下载监听(假监听进程(""), 5))
        self.assertIsNone(收取下载监听(假监听进程("不是 JSON"), 5))
        self.assertIsNone(收取下载监听(假监听进程(json.dumps({"ok": False, "error": {}})), 5))
        with TemporaryDirectory() as 暂存:
            路径, 字节 = 原生样本(暂存)
            基础 = {"state": "complete", "id": "dl-4", "filename": str(路径), "url": 下载地址,
                  "totalBytes": len(字节)}
            信息 = 拆解下载地址(收取下载监听(
                假监听进程(json.dumps({"ok": True, "data": 基础})), 5), 假会话.入口)
            self.assertEqual((信息["大小"], 信息["ID"], 信息["文件名"]), (len(字节), "dl-4", 路径.name))
            self.assertEqual(信息["下载路径"], 下载路径脱敏)
            self.assertEqual(信息["键值指纹"], [令牌哈希(对) for 对 in
                                             ("downloadId=DL123", "fileId=FILE1", "token=TOK", "ts=170")])
            self.assertIsNone(拆解下载地址(dict(基础, state="interrupted"), 假会话.入口))
            self.assertIsNone(拆解下载地址(dict(基础, totalBytes=0), 假会话.入口))
            with self.assertRaisesRegex(ValueError, "归属不明"):
                拆解下载地址(dict(基础, filename="样本.xlsx"), 假会话.入口)
            with self.assertRaisesRegex(ValueError, "归属不明"):
                拆解下载地址(dict(基础, url="https://cdn.example.invalid/x.do"), 假会话.入口)
            with self.assertRaisesRegex(ValueError, "归属不明"):
                拆解下载地址({k: v for k, v in 基础.items() if k != "url"}, 假会话.入口)

    def test_取件迟到与严格键值匹配(self):
        # 真机 20:48：下载先完成、取件 iframe 随后才可见；不得按固定 12 秒窗口提前拒绝。
        from tempfile import TemporaryDirectory
        with TemporaryDirectory() as 暂存:
            路径, 字节 = 原生样本(暂存)
            新件 = {"state": "complete", "id": "新1", "filename": str(路径),
                  "url": 下载地址, "totalBytes": len(字节)}

            class 迟到会话(假会话):
                def __init__(self):
                    super().__init__()
                    self.响应组 = [
                        {"完成": True, "监视已建立": True, "响应已到达": False, "地址组": []},
                        默认响应,
                    ]

                def 辅助动作(self, 类别, 动作, **参数):
                    if 动作 == "导出响应":
                        self.调用.append(("序时账接口", 动作))
                        return self.响应组.pop(0) if len(self.响应组) > 1 else self.响应组[0]
                    return super().辅助动作(类别, 动作, **参数)

            浏览 = 迟到会话()
            with patch("星瀚原生序时账.启动下载监听", 配置下载([None, 新件, None, None])), \
                    patch("星瀚原生序时账.响应捕获秒", 0.05):
                数据 = 跨期序时账导出(浏览, dict(合法任务))
            self.assertEqual(数据["文件内容"], 字节)
            self.assertEqual(数据["证据"]["下载"]["归属判定"], "同源取件路径与全部查询键值一致")

            # 单一相同参数（只共享 fileId）不放行：仍需全部键值指纹一致。
            部分匹配 = {"state": "complete", "id": "部分", "filename": str(路径),
                      "url": "https://example.invalid/ierp/attachment/download.do"
                           "?downloadId=别的&fileId=FILE1&token=别的&ts=9",
                      "totalBytes": len(字节)}
            浏览 = 假会话()
            with patch("星瀚原生序时账.启动下载监听", 配置下载([None, 部分匹配, None])):
                with self.assertRaisesRegex(ValueError, "未稳定"):
                    跨期序时账导出(浏览, dict(合法任务))

            # 页面出现两份不同的可取件请求：归属不唯一，拒绝交付。
            双地址 = {"完成": True, "监视已建立": True, "响应已到达": True, "地址组": 响应地址组 + [
                    {"路径": 下载路径脱敏, "键值指纹": [令牌哈希(对) for 对 in
                                    ("downloadId=其他", "fileId=别的", "token=别的", "ts=9")]}]}
            浏览 = 假会话(导出响应=双地址)
            with patch("星瀚原生序时账.启动下载监听", 配置下载([None, 新件])):
                with self.assertRaisesRegex(ValueError, "两个不同的可归属取件地址"):
                    跨期序时账导出(浏览, dict(合法任务))

            # 同一轮第一次只读到 A，交付前复核再从同一监视器读到 A 与 B：不得放行。
            仅A = {"完成": True, "监视已建立": True, "响应已到达": True, "地址组": 响应地址组}

            class 复核变宽会话(假会话):
                def __init__(self):
                    super().__init__()
                    self.读取次数 = 0

                def 辅助动作(self, 类别, 动作, **参数):
                    if 动作 == "导出响应":
                        self.调用.append(("序时账接口", 动作))
                        self.读取次数 += 1
                        return 仅A if self.读取次数 == 1 else 双地址
                    return super().辅助动作(类别, 动作, **参数)

            浏览 = 复核变宽会话()
            with patch("星瀚原生序时账.启动下载监听", 配置下载([None, 新件, None])):
                with self.assertRaisesRegex(ValueError, "归属不明.*两个不同的可归属取件地址"):
                    跨期序时账导出(浏览, dict(合法任务))
            self.assertGreaterEqual(浏览.读取次数, 2)

    def test_零行无权限未稳定归属不明分别报出(self):
        from tempfile import TemporaryDirectory
        with TemporaryDirectory() as 暂存:
            路径, 字节 = 原生样本(暂存)
            记录A = {"state": "complete", "id": "A", "filename": str(路径), "url": 下载地址,
                   "totalBytes": len(字节)}

            def 抛出(浏览, *, 臂组=None, 主记录=()):
                with patch("星瀚原生序时账.启动下载监听",
                           配置下载([None, *主记录] if 臂组 is None else 臂组)), \
                        patch("星瀚原生序时账.响应捕获秒", 0.4):
                    跨期序时账导出(浏览, dict(合法任务))
            # 五类错误各自独立报出，互不混用。
            with self.assertRaisesRegex(ValueError, "零行"):
                抛出(假会话(读总数={"错误": "本次查询确认为零行，没有可导出的序时账数据"}))
            # 实计总数迟迟无法确认属于查询阶段失败，与「导出文件未稳定」区分报出。
            with self.assertRaisesRegex(ValueError, "未在限时内确认"):
                with patch("星瀚原生序时账.读总数等待秒", 0.4):
                    抛出(假会话(读总数=None))
            with self.assertRaisesRegex(ValueError, "权限"):
                抛出(假会话(诊断提示="当前账号无访问权限"))
            with self.assertRaisesRegex(ValueError, "导出失败"):
                抛出(假会话(诊断提示="按列表导出失败"))
            with self.assertRaisesRegex(ValueError, "导出文件未稳定"):
                抛出(假会话(诊断提示=""))
            with self.assertRaisesRegex(ValueError, "归属不明"):
                抛出(假会话(), 主记录=[dict(记录A, url="https://files.example.invalid/x.do")])
            # 响应只确认存在导出动作但不给取件标识：不得按文件名或时间窗退化放行。
            无标识响应 = {"完成": True, "监视已建立": True, "响应已到达": True,
                      "地址组": [], "opk命中": True}
            with self.assertRaisesRegex(ValueError, "未捕获"):
                抛出(假会话(导出响应=无标识响应), 主记录=[记录A])
            # 响应完全未捕获：无法核对本轮独有标识，拒绝交付并报待现场核验。
            未捕获 = {"完成": True, "监视已建立": False, "响应已到达": False, "地址组": []}
            with self.assertRaisesRegex(ValueError, "未捕获"):
                抛出(假会话(导出响应=未捕获), 主记录=[记录A])

    def test_原生文件另存保留全部列核对行数(self):
        from tempfile import TemporaryDirectory
        with TemporaryDirectory() as 暂存:
            浏览, 数据, 字节 = self.完整导出(暂存)
            # 原始字节与全部列原样保留：28 列（含制单、来源系统、过账）逐字节一致。
            self.assertEqual(数据["文件内容"], 字节)
            self.assertEqual(数据["列数"], 28)
            self.assertEqual(数据["total"], 5)
            self.assertTrue(数据["证据"]["下载"]["文件名"].startswith("导出列表_凭证_"))
            self.assertEqual(数据["证据"]["总数依据"], "分页组件total")
            确认 = 数据["证据"]["确认"]
            self.assertEqual((确认["方式"], 确认["opk"]), ("业务确认接口", "exportlistbyselectfields"))
            self.assertFalse(确认["现场待验"])
            self.assertIn("已核实", 确认["业务确认接口"])
            self.assertEqual(确认["诊断"]["调用次数"], 1)
            self.assertEqual(确认["诊断"]["DOM点击次数"], 0)
            self.assertIn("不以监听先后为凭", 确认["说明"])
            下载证据 = 数据["证据"]["下载"]
            self.assertEqual(下载证据["来源"], 下载路径脱敏)
            self.assertNotIn("?", json.dumps(数据["证据"], ensure_ascii=False))
        with TemporaryDirectory() as 暂存:
            任务 = dict(合法任务)
            # 起止日边界按含当日核对：首尾行恰为起日与止日时通过。
            边界, 边界字节 = 原生样本(暂存, 文件名="边界.xlsx",
                               日期=["2026-01-01", "2026-03-02", "2026-03-03", "2026-03-04", "2026-10-31"])
            self.assertEqual(校验原生工作簿(边界字节, 任务, 5), (28, 5))
            # 表头别名与各校验失败分别报出。
            路径, 字节 = 原生样本(暂存, 账簿列名="会计账簿")
            self.assertEqual(校验原生工作簿(字节, 任务, 5), (28, 5))
            _, 字节 = 原生样本(暂存, 文件名="组织.xlsx", 组织="另一组织")
            with self.assertRaisesRegex(ValueError, "核算组织列"):
                校验原生工作簿(字节, 任务, 5)
            _, 字节 = 原生样本(暂存, 文件名="账簿.xlsx", 账簿="副账簿")
            with self.assertRaisesRegex(ValueError, "账簿列"):
                校验原生工作簿(字节, 任务, 5)
            _, 字节 = 原生样本(暂存, 文件名="日期.xlsx", 日期=["2025-12-31", "2026-03-02", "2026-03-03",
                                                "2026-03-04", "2026-03-05"])
            with self.assertRaisesRegex(ValueError, "记账日期"):
                校验原生工作簿(字节, 任务, 5)
            _, 字节 = 原生样本(暂存, 文件名="状态.xlsx", 状态="草稿")
            with self.assertRaisesRegex(ValueError, "状态列"):
                校验原生工作簿(字节, 任务, 5)
            路径, 字节 = 原生样本(暂存, 文件名="行数.xlsx", 行数=3)
            with self.assertRaisesRegex(ValueError, "行数"):
                校验原生工作簿(字节, 任务, 5)
            表 = Workbook()
            表.active.append(["没有需要列的表"])
            from io import BytesIO
            缓冲 = BytesIO()
            表.save(缓冲)
            with self.assertRaisesRegex(ValueError, "表头"):
                校验原生工作簿(缓冲.getvalue(), 任务, 0)
            with self.assertRaisesRegex(ValueError, "无法完整打开"):
                校验原生工作簿("不是 xlsx".encode(), 任务, 0)


if __name__ == "__main__":
    unittest.main()
