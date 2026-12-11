"""验证读取范围、行数和本地工作簿。"""
import json
import os
import re
import sys
import unittest
from base64 import b64encode
from datetime import datetime
from hashlib import sha256
from io import BytesIO
from pathlib import Path
from subprocess import run
from tempfile import TemporaryDirectory
from unittest.mock import patch
from urllib.parse import urlsplit
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from PIL import Image
from pypdf import PdfWriter

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from 星瀚查账 import 校验任务, 生成工作簿


脚本目录 = Path(__file__).resolve().parents[1] / "scripts"
Node = Path(os.environ.get("ProgramFiles", r"C:\Program Files")) / "nodejs" / "node.exe"


def 样本PDF():
    with BytesIO() as 文件:
        文档 = PdfWriter()
        文档.add_blank_page(width=100, height=100)
        文档.write(文件)
        return 文件.getvalue()


def 样本图片(格式):
    with BytesIO() as 文件, Image.new("RGB", (40, 40), "red") as 首帧, Image.new("RGB", (40, 40), "blue") as 次帧:
        参数 = {"save_all": True, "append_images": [次帧]} if 格式 == "TIFF" else {}
        首帧.save(文件, format=格式, **参数)
        return 文件.getvalue()


def 样本工作簿(*行):
    表 = Workbook()
    for 内容 in 行:
        表.active.append(内容)
    with BytesIO() as 文件:
        表.save(文件)
        return 文件.getvalue()


def 范围元数据为A1(内容):
    """模拟范围元数据只写 A1、实际仍有正文的原生导出文件。"""
    with BytesIO(内容) as 源, BytesIO() as 目标:
        with ZipFile(源) as 读, ZipFile(目标, "w") as 写:
            for 项 in 读.infolist():
                数据 = 读.read(项.filename)
                if 项.filename == "xl/worksheets/sheet1.xml":
                    数据 = re.sub(rb'<dimension ref="[^"]*"/>', b'<dimension ref="A1"/>', 数据, count=1)
                写.writestr(项, 数据)
        return 目标.getvalue()


class 附件测试页面:
    入口 = "https://example.invalid/ierp/"
    影像链接 = "https://viewer.example.invalid/imgsys-web/third/imgapprove/?userKey=sample"

    def __init__(self):
        self.页 = "列表"
        self.列表页 = "列表"
        self.查看页组 = {}
        self.下载 = []
        self.无影像 = False
        self.失败ID = "乙"
        self.文件 = {"甲": 样本图片("JPEG"), "乙": 样本PDF(), "丙": 样本PDF()}

    def 关闭(self):
        self.页 = None

    def 查看页(self, 类别, 地址):
        assert 地址 in (self.影像链接, self.入口 + "?formId=eafc_voucher_details&eafcdetailviewId=sample")
        页 = self.查看页组.setdefault(类别, "查看页" + 类别)
        self.页 = 页
        return 页

    def 回列表页(self):
        self.页 = self.列表页

    def 等待辅助(self, 类别, 动作, **参数):
        assert 类别 == "凭证影像"
        if 动作 == "查影像链接":
            return {"无影像": True} if self.无影像 else {"地址": self.影像链接}
        assert self.页 == "查看页凭证影像"
        if 动作 == "列影像文件":
            assert 参数["地址"] == self.影像链接
            return {"文件": [{"标识": i, "文件ID": i, "原名": i + ".data", "类型": "html"} for i in self.文件]}
        assert 动作 == "下载影像"
        self.当前 = 参数["文件ID"]
        self.下载.append(self.当前)
        if self.当前 == self.失败ID:
            raise ValueError("样本暂未下载")
        return {"大小": len(self.文件[self.当前])}

    def 辅助动作(self, 类别, 动作, 起点, 块大小):
        assert (类别, 动作) == ("凭证影像", "读取影像分片")
        return {"内容": b64encode(self.文件[self.当前][起点:起点 + 块大小]).decode()}

    def 等待归档(self, 动作, **参数):
        if 动作 == "查归档链接":
            return {"归档地址": self.入口 + "?formId=eafc_voucher_details&eafcdetailviewId=sample"}
        if 动作 == "列回单":
            return {"条目": [{"编号": i, "名称": f"样本回单{i}"} for i in (1, 2)]}
        if 动作 == "查回单文件":
            n = 参数["编号"]
            if n == self.失败ID:
                raise ValueError("暂未取得回单清单")
            return {"文件": [{"序号": i, "原名": f"回单{i}.pdf"} for i in ([1, 3] if n == 1 else [2])]}
        assert 动作 == "下载回单"
        self.下载.append(参数["序号"])
        return {"大小": len(self.文件["乙"])}

    def 归档动作(self, 动作, 起点):
        assert 动作 == "读取原件"
        return {"内容": b64encode(self.文件["乙"][起点:]).decode()}


class 总账取数测试(unittest.TestCase):
    附件任务 = {"功能": "凭证", "组织": "样本组织", "账簿": "样本账簿", "期间": "2026年7期",
            "凭证类型": "记字", "凭证号": "00123", "日期预设": "上一期", "文件名含账簿": True}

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
const 刷新节点 = (触发, 键 = 'tblrefresh', 操作 = 'refreshOp') => {
    const a = {handleClick(键值, 操作值) { 触发(键值, 操作值); }};
    const d = 键, f = 操作;
    const 业务 = function (e) { a.handleClick(d, f); };
    return 节点('刷新', {getAttribute: k => k === 'data-btn-key' ? 键 : null,
        click() { throw new Error('刷新按钮不应走 DOM 点击'); },
        __reactFiberSample: {memoizedProps: {model: {key: 键}, onClick: 业务}}});
};
"""
        r = run([Node, "-"], cwd=脚本目录, input=前置 + "\n(async () => {\n" + 场景 +
                "\n})().catch(error => { console.error(error); process.exitCode = 1; });",
                capture_output=True, encoding="utf-8", timeout=10)
        self.assertEqual(r.returncode, 0, r.stderr or r.stdout)

    def test_查询须明确核算组织和期间(self):
        with self.assertRaisesRegex(ValueError, "组织"):
            校验任务({"功能": "科目余额表", "期间": "2026年第11期"})
        with self.assertRaisesRegex(ValueError, "期间"):
            校验任务({"功能": "科目余额表", "组织": "样本公司"})

    def test_清单包含二十项且识别现流明细(self):
        from 星瀚查账 import 功能
        self.assertEqual(len(功能), 21)
        self.assertIn("跨期序时账", 功能)
        task = 校验任务({"功能": "现流明细", "组织": "样本公司", "期间": "2026年第11期"})
        self.assertEqual(task["功能"], "现金流量查询")
        self.assertEqual(task["期间"], "2026年11期")

    def test_未取齐的数据不能生成工作簿(self):
        with self.assertRaisesRegex(ValueError, "行数"):
            生成工作簿("科目余额表", {"total": 2, "columns": [["name", "科目"]], "rows": [["银行存款"]]})

    def test_历史凭证日期倒置不能查询(self):
        with self.assertRaisesRegex(ValueError, "起点"):
            校验任务({"功能": "序时账", "组织": "样本公司", "期间": "2026年7期",
                      "起日": "2026-07-28", "止日": "2026-07-27"})

    def test_凭证任务缺少日期预设或起止日在入口拦截(self):
        任务 = {"功能": "序时账", "组织": "样本组织", "期间": "2026年7期"}
        起止日 = {"起日": "2026-07-01", "止日": "2026-07-31"}
        for 日期 in ({}, {"日期预设": "本年"}, {"日期预设": "上一期", "起日": "2026-07-01"},
                   {**起止日, "日期预设": "本年"}):
            with self.subTest(日期=日期), self.assertRaises(ValueError):
                校验任务({**任务, **日期})
        self.assertEqual(校验任务({**任务, "日期预设": "上一期"})["日期预设"], "上一期")
        self.assertEqual(校验任务({**任务, **起止日})["止日"], "2026-07-31")

    def test_拒绝静默忽略用户的筛选条件(self):
        with self.assertRaisesRegex(ValueError, "未支持"):
            校验任务({"功能": "科目余额表", "组织": "样本公司", "期间": "2026年7期", "只有期末有余额": True})

    def test_筛选契约_账表拒绝不生效的日期和期间条件(self):
        # 科目余额表带两天日期时入口实际只设期间，起止日不会生效，须在入口指出。
        基础 = {"功能": "科目余额表", "组织": "样本公司", "期间": "2026年7期"}
        for 更改, 字段 in (({"起日": "2026-07-01", "止日": "2026-07-31"}, "起日"),
                       ({"记账截止": "2026-07-31"}, "记账截止"),
                       ({"账龄截止": "2026-07-31"}, "账龄截止"),
                       ({"日期预设": "本期"}, "日期预设")):
            with self.subTest(更改=更改), self.assertRaisesRegex(ValueError, 字段):
                校验任务({**基础, **更改})
        日报 = {"功能": "日报表", "组织": "样本公司", "起日": "2026-07-01", "止日": "2026-07-31"}
        with self.assertRaisesRegex(ValueError, "期间"):
            校验任务({**日报, "期间": "2026年7期"})
        账龄 = {"功能": "账龄分析表", "组织": "样本公司", "记账截止": "2026-07-31", "账龄截止": "2026-07-31"}
        with self.assertRaisesRegex(ValueError, "起日"):
            校验任务({**账龄, "起日": "2026-07-01", "止日": "2026-07-31"})
        self.assertEqual(校验任务(日报)["止日"], "2026-07-31")
        self.assertEqual(校验任务(账龄)["账龄截止"], "2026-07-31")

    def test_筛选契约_起止期间须成对且顺序正确(self):
        基础 = {"功能": "科目余额表", "组织": "样本公司"}
        # 9 期到 1 期：同年起止倒置在入口拒绝。
        with self.assertRaisesRegex(ValueError, "开始期间"):
            校验任务({**基础, "开始期间": "2026年9期", "结束期间": "2026年1期"})
        # 跨年倒置同样拒绝。
        with self.assertRaisesRegex(ValueError, "开始期间"):
            校验任务({**基础, "开始期间": "2026年12期", "结束期间": "2025年11期"})
        # 单期与起止期间混填。
        for 混填 in ({"期间": "2026年7期", "开始期间": "2026年7期", "结束期间": "2026年9期"},
                   {"期间": "2026年7期", "结束期间": "2026年9期"},
                   {"期间": "2026年7期", "开始期间": "2026年6期"}):
            with self.subTest(混填=混填), self.assertRaisesRegex(ValueError, "一种写法|混填|只能"):
                校验任务({**基础, **混填})
        # 只给一个区间端点。
        for 单端 in ({"开始期间": "2026年7期"}, {"结束期间": "2026年9期"}):
            with self.subTest(单端=单端), self.assertRaisesRegex(ValueError, "成对"):
                校验任务({**基础, **单端})
        # 正确区间保留：跨年顺序、同年端点相等、会计调整期。
        self.assertEqual(校验任务({**基础, "开始期间": "2025年11期", "结束期间": "2026年2期"}),
                       {**基础, "开始期间": "2025年11期", "结束期间": "2026年2期"})
        self.assertEqual(校验任务({**基础, "开始期间": "2026年3期", "结束期间": "2026年第03期"})["结束期间"], "2026年3期")
        self.assertEqual(校验任务({**基础, "期间": "2026年第13期"})["期间"], "2026年13期")

    def test_筛选契约_列表只接收单会计期间和单一日期写法(self):
        凭证 = {"功能": "凭证", "组织": "样本公司", "期间": "2026年7期", "日期预设": "上一期"}
        with self.assertRaisesRegex(ValueError, "开始期间"):
            校验任务({**凭证, "开始期间": "2026年6期", "结束期间": "2026年7期"})
        with self.assertRaisesRegex(ValueError, "日期预设"):
            校验任务({**凭证, "起日": "2026-07-01", "止日": "2026-07-31"})
        现流 = {"功能": "现金流量查询", "组织": "样本公司", "期间": "2026年7期"}
        self.assertEqual(校验任务(现流)["期间"], "2026年7期")
        self.assertEqual(校验任务({**现流, "起日": "2026-07-01", "止日": "2026-07-31"})["止日"], "2026-07-31")
        self.assertEqual(校验任务({**现流, "日期预设": "本期"})["日期预设"], "本期")
        with self.assertRaisesRegex(ValueError, "日期预设"):
            校验任务({**现流, "起日": "2026-07-01", "止日": "2026-07-31", "日期预设": "本期"})

    def test_筛选契约_文本条件拒绝非字符串并保留完整号码(self):
        任务 = {"功能": "凭证", "组织": "样本公司", "账簿": "主账簿", "期间": "2026年7期",
              "凭证类型": "记字", "凭证号": "00123", "附件": "影像", "日期预设": "上一期"}
        self.assertEqual(校验任务(任务)["凭证号"], "00123")
        for 字段, 值, 基础 in (
                ("凭证号", 123, 任务),
                ("组织", 456, {"功能": "科目余额表", "期间": "2026年7期"}),
                ("期间", 2026, {"功能": "科目余额表", "组织": "样本公司"}),
                ("账簿", ["主账簿"], 任务),
                ("凭证类型", ("记字",), 任务),
                ("科目", 1001, {"功能": "明细分类账", "组织": "样本公司", "期间": "2026年7期", "维度": "客户"}),
                ("维度", 1, {"功能": "明细分类账", "组织": "样本公司", "期间": "2026年7期"}),
                ("方案", 2, {"功能": "多栏账", "组织": "样本公司", "期间": "2026年7期"}),
        ):
            with self.subTest(字段=字段), self.assertRaisesRegex(ValueError, 字段):
                校验任务({**基础, 字段: 值})
        with self.subTest(组织="空白"), self.assertRaisesRegex(ValueError, "组织"):
            校验任务({"功能": "科目余额表", "组织": "   ", "期间": "2026年7期"})

    def test_筛选契约_空任务数组在建立会话前非零退出(self):
        from 星瀚查账 import main
        with TemporaryDirectory() as 目录:
            清单 = Path(目录) / "空任务.json"
            清单.write_text("[]", encoding="utf-8")
            参数 = ["星瀚查账.py", "--入口", "https://example.invalid/ierp/", "--配置", "样本配置",
                  "--任务", str(清单), "--输出目录", 目录]
            with (patch.object(sys, "argv", 参数), patch.object(sys, "stdout"),
                  patch("星瀚查账.启动命令", side_effect=AssertionError("空任务不应建立浏览器会话")) as 启动):
                with self.assertRaises(SystemExit) as 退出:
                    main()
            self.assertNotEqual(退出.exception.code, 0)
            启动.assert_not_called()
            self.assertFalse((Path(目录) / "星瀚任务清单.jsonl").exists())

    def test_筛选契约_模式凭证结果说明未完成组织范围导出(self):
        self.运行前端测试(r"""
const 动作 = 加载('星瀚后台取数');
location = new URL('https://example.invalid/ierp/index.html?formId=gl_templatevoucher');
document = {querySelectorAll: s => s === 'th' ? [节点('模板名称')] : [], body: {innerText: ''}};
const 参数 = {标识: 'gl_templatevoucher', 类别: '树形列表', 任务: {组织: '样本组织'}};
const 开始 = 动作({...参数, 动作: '开始'});
assert.equal(开始.完成, true);
assert.match(开始.专用结果 || '', /未完成指定组织范围的导出/);
const 进度 = 动作({...参数, 动作: '进度'});
assert.match(进度.专用结果 || '', /未完成指定组织范围的导出/);
assert.equal(进度.下一页 ?? null, null);
document.body.innerText = '暂无数据';
assert.match(动作({...参数, 动作: '进度'}).专用结果 || '', /暂无数据.*未完成指定组织范围的导出/);
""")

    def test_凭证状态支持单选多选及全部(self):
        任务 = {"功能": "序时账", "组织": "样本组织", "期间": "2026年7期", "日期预设": "本期"}
        self.assertNotIn("状态", 校验任务(任务))
        for 输入, 预期 in (("全部", "全部"), ("已审核", ["已审核"]),
                         (["已审核", "已提交", "已审核"], ["已审核", "已提交"])):
            with self.subTest(状态=输入):
                self.assertEqual(校验任务({**任务, "状态": 输入})["状态"], 预期)

    def test_凭证状态拒绝空值未知值与非凭证任务(self):
        任务 = {"功能": "凭证", "组织": "样本组织", "期间": "2026年7期", "日期预设": "本期"}
        for 输入 in ([], "", None, "草稿", ["已审核", 1], ["已审核", {}], ["全部"]):
            with self.subTest(状态=输入), self.assertRaisesRegex(ValueError, "状态"):
                校验任务({**任务, "状态": 输入})
        for 输入 in ("全部", [], None, "已审核"):
            with self.subTest(状态=输入), self.assertRaisesRegex(ValueError, "状态筛选仅支持凭证列表"):
                校验任务({**任务, "功能": "科目余额表", "状态": 输入})

    def test_回单下载与单纯查看分开授权(self):
        任务 = {"功能": "凭证", "组织": "样本公司", "账簿": "主账簿", "期间": "2026年7期",
              "凭证类型": "记字", "凭证号": "00123", "附件": "回单", "日期预设": "上一期"}
        self.assertNotIn("下载原件", 校验任务(任务))
        self.assertIs(校验任务({**任务, "下载原件": True})["下载原件"], True)
        with self.assertRaisesRegex(ValueError, "下载原件"):
            校验任务({**任务, "下载原件": "是"})
        with self.assertRaisesRegex(ValueError, "下载原件"):
            校验任务({**任务, "附件": "发票", "下载原件": True})

    def test_影像下载与合并阅读件和文件名含账簿参数校验(self):
        任务 = {"功能": "凭证", "组织": "样本组织", "账簿": "主账簿", "期间": "2026年7期",
              "凭证类型": "记字", "凭证号": "00123", "日期预设": "上一期"}
        影像 = {"附件": "影像", "下载原件": True, "合并阅读件": True, "文件名含账簿": True}
        self.assertEqual(校验任务({**任务, **影像}), {**任务, **影像})
        for 更改, 字段 in (({"下载原件": False}, "合并阅读件"), ({"附件": "回单"}, "合并阅读件"),
                       ({"合并阅读件": 1}, "合并阅读件"), ({"文件名含账簿": "是"}, "文件名含账簿")):
            with self.subTest(更改=更改), self.assertRaisesRegex(ValueError, 字段):
                校验任务({**任务, **影像, **更改})
        with self.assertRaisesRegex(ValueError, "文件名含账簿"):
            校验任务({"功能": "凭证", "组织": "样本组织", "期间": "2026年7期",
                    "日期预设": "本期", "文件名含账簿": True})

    def test_保存票面保留发票号前导零(self):
        任务 = {"功能": "凭证", "组织": "样本公司", "账簿": "主账簿", "期间": "2026年7期",
              "凭证类型": "记字", "凭证号": "00123", "附件": "发票", "保存票面": True, "发票号": "00012345",
              "日期预设": "上一期"}
        self.assertEqual(校验任务(任务)["发票号"], "00012345")
        for 更改 in ({"保存票面": False}, {"附件": "回单"}, {"发票号": 12345}):
            with self.subTest(更改=更改), self.assertRaises(ValueError):
                校验任务({**任务, **更改})

    def test_附件交付核对_过时选中重选到目标凭证联动行(self):
        self.运行前端测试(r"""
const 动作 = 加载('星瀚后台取数');
window.__星瀚页面接口 = 加载('星瀚页面接口')();
location = new URL('https://example.invalid/ierp/index.html?billFormId=gl_voucher');
// 目标为记字 0001（行键 74/75 联动）；表格勾选状态里还挂着同公司同号的转字 0001（行键 30）。
const 选中值 = [30];
const 选框 = 节点('', {type: 'checkbox', checked: true,
    __reactFiberSample: {memoizedProps: {}, return: null}});
const 表格属性 = {
    primaryKey: r => r.rk,
    dataSource: [{rk: 30, billno: '0001'}, {rk: 74, billno: '0001'}, {rk: 75, billno: '0001'}],
    rowSelection: {
        value: 选中值,
        onChange(keys) {
            选中值.length = 0;
            if (keys.includes(74)) 选中值.push(74, 75);
            else 选中值.push(...keys);
            // 真实表格重渲染后才会更新行内勾选框，这里同步模拟。
            选框.checked = true;
        }
    }
};
选框.__reactFiberSample.return = {memoizedProps: 表格属性};
const 行 = 节点('', {dataset: {rowindex: '0', rowKey: '74'}, querySelector: s => ({
    'td[data-code="billno"]': 节点('0001'), 'td[data-code="org_name"]': 节点('样本组织'),
    'input[type="checkbox"]': 选框}[s])});
const 页码 = 节点('', {__reactFiberSample: {memoizedProps: {current: 1, pageSize: 100, total: 100, onChange() {}}}});
document = {querySelectorAll: s => ({'.kd-cq-pagination': [页码], 'tr[data-rowindex]': [行]}[s] || [])};
const 任务 = {组织: '样本组织', 账簿: '主账簿', 期间: '2026年11期', 凭证类型: '记字', 凭证号: '0001', 附件: '影像'};
window.__星瀚取数 = {
    列: {org_name: 0, booktype_name: 1, period_name: 2, vouchertype_name: 3, billno: 4, gl_voucher_id: 5, rk: 6},
    分段: new Map([[1, [['样本组织', '主账簿', '2026年11期', '记字', '0001', 'v74', 74],
                        ['样本组织', '主账簿', '2026年11期', '记字', '0001', 'v74', 75]]]])
};
assert.deepEqual(动作({动作: '附件定位', 标识: 'gl_voucher', 类别: '列表', 任务}), {完成: true});
// 过时选中不得直接当完成：先精确重选到目标凭证的联动行。
assert.equal(动作({动作: '附件选中', 标识: 'gl_voucher', 类别: '列表', 任务}), null);
assert.deepEqual(选中值, [74, 75]);
assert.deepEqual(动作({动作: '附件选中', 标识: 'gl_voucher', 类别: '列表', 任务}), {完成: true});
assert.deepEqual(选中值, [74, 75]);
// 目标行不可选时必须拒绝，不能带着其他凭证的选中继续。
表格属性.rowSelection.isDisabled = () => true;
选中值.length = 0;
选中值.push(30);
const 拒绝 = 动作({动作: '附件选中', 标识: 'gl_voucher', 类别: '列表', 任务});
assert.match(拒绝.错误 || '', /其他凭证|无法安全重选/);
""")

    def test_附件交付核对_权限失败走错误通道且业务空结果保留(self):
        self.运行前端测试(r"""
const 动作 = 加载('星瀚后台取数');
window.__星瀚页面接口 = 加载('星瀚页面接口')();
location = new URL('https://example.invalid/ierp/index.html?billFormId=gl_voucher');
const 任务 = {组织: '样本组织', 账簿: '样本账簿', 日期预设: '上一期', 期间: '1999年3期',
    凭证号: '0001', 凭证类型: '记字', 附件: '影像'};
const 首批 = {datacount: 1, dataindex: {org_name: 0, booktype_name: 1, period_name: 2, vouchertype_name: 3,
    billno: 4, gl_voucher_id: 5, rk: 6},
    rows: [[任务.组织, 任务.账簿, '1999年第03期', 任务.凭证类型, 任务.凭证号, 'v1', 'rk1']]};
const 过滤 = [控件('核算组织', [], 任务.组织), 控件('记账日期', [], '上一期'),
    控件('状态', [], '暂存 已提交 已审核 已作废')];
let 请求;
const 刷新 = 刷新节点(() => {
    请求 = fetch('/ierp/form/batchInvokeAction.do?f=gl_voucher&ac=refresh');
});
const 工具 = {model: {key: 'viewinvoice'}, dropDownItems: [{key: 'imagereview', title: '查看影像'}],
    onClick() {}, onDropDownClick() { fetch('/ierp/form/batchInvokeAction.do?f=gl_voucher&ac=imagereview'); }};
const 影像按钮 = 节点('查看发票', {getAttribute: () => 'viewinvoice', __reactFiberSample: {memoizedProps: 工具}});
const 行模型 = {primaryKey: r => r, dataSource: ['rk1'], rowSelection: {value: ['rk1'], onChange() {}}};
const 行 = 节点('', {dataset: {rowindex: '0', rowKey: 'rk1'}, querySelector: s => ({
    'td[data-code="billno"]': 节点(任务.凭证号), 'td[data-code="org_name"]': 节点(任务.组织),
    'input[type="checkbox"]': 节点('', {type: 'checkbox', checked: true,
        __reactFiberSample: {memoizedProps: {}, return: {memoizedProps: 行模型}}}),
}[s])});
document = {querySelectorAll: s => ({'.kd-cq-querypanel-compact-item': 过滤,
    '.kd-cq-toolbar-item[data-btn-key]': [刷新], '[data-btn-key="viewinvoice"]': [影像按钮],
    'tr[data-rowindex]': [行]}[s] || [])};
const 影像请求 = '/ierp/form/batchInvokeAction.do?f=gl_voucher&ac=imagereview';
const 运行 = 名 => 动作({动作: 名, 标识: 'gl_voucher', 类别: '列表', 任务});
const 读取附件结果 = async 响应 => {
    global.fetch = async 地址 => new Response(JSON.stringify(
        String(地址).endsWith('ac=refresh') ? 首批 : 响应));
    assert.deepEqual(运行('开始'), {完成: true});
    await 请求;
    assert.deepEqual(运行('进度'), {完成: true, 下一页: null});
    assert.deepEqual(运行('附件定位'), {完成: true});
    assert.deepEqual(运行('附件选中'), {完成: true});
    assert.deepEqual(运行('附件入口'), {完成: true});
    await fetch(影像请求);
    return 运行('附件结果');
};
// 权限失败必须走错误通道，不得当作完成的专用结果交付。
const 拒绝 = await 读取附件结果([{a: 'showMessage', p: '没有权限查看影像'}]);
assert.equal(拒绝?.完成, undefined);
assert.match(拒绝?.错误 || '', /权限/);
const 断连 = await 读取附件结果([{a: 'showMessage', p: '无访问权限'}]);
assert.match(断连?.错误 || '', /权限/);
// 业务空结果（明确无影像）保持专用结果交付。
const 空影像 = await 读取附件结果([{a: 'showMessage', p: '当前凭证无影像'}]);
assert.match(空影像?.专用结果 || '', /无影像/);
assert.equal(空影像?.错误, undefined);
""")

    def test_附件交付核对_回单分组条目数不符按未取全处理(self):
        self.运行前端测试(r"""
const 动作 = 加载('星瀚归档原件');
location = new URL('https://example.invalid/ierp/?formId=eafc_voucher_details&eafcdetailviewId=sample');
window.__星瀚页面接口 = 加载('星瀚页面接口')();
const 条目 = 编号 => ({id: 编号, text: '样本回单' + 编号, data: {pkId: 'pk' + 编号}});
const 运行 = async 树 => {
    window.__星瀚归档原件 = {树};
    return 动作('列回单', {});
};
// 分组声明 2 条却只有 1 条子项：不得当作取齐。
let 结果 = await 运行([{text: '凭证-回单 (2)', children: [条目('n1')]}]);
assert.match(结果?.错误 || '', /未取全/);
// 声明 2 条却没有子项：不得按“没有银行回单”交付。
结果 = await 运行([{text: '凭证-回单 (2)', children: []}]);
assert.match(结果?.错误 || '', /未取全/);
// 实际多于声明同样不符。
结果 = await 运行([{text: '凭证-回单 (1)', children: [条目('n1'), 条目('n2')]}]);
assert.match(结果?.错误 || '', /未取全/);
// 已加载恰好 2 条：正常完成。
结果 = await 运行([{text: '凭证-回单 (2)', children: [条目('n1'), 条目('n2')]}]);
assert.deepEqual(结果, {完成: true, 条目: [
    {编号: 'pkn1', 名称: '样本回单n1', 分组: '凭证-回单 (2)'},
    {编号: 'pkn2', 名称: '样本回单n2', 分组: '凭证-回单 (2)'},
]});
// 明确空清单（无回单分组或声明 0 条）：保持业务空结果。
结果 = await 运行([{text: '凭证-影像 (1)', children: [条目('x')]}]);
assert.deepEqual(结果, {完成: true, 条目: []});
结果 = await 运行([{text: '凭证-回单 (0)', children: []}]);
assert.deepEqual(结果, {完成: true, 条目: []});
""")

    def test_附件交付核对_首项附件权限失败留证继续(self):
        from contextlib import redirect_stderr
        from io import StringIO
        from subprocess import CompletedProcess
        from 星瀚查账 import main, 功能

        地址表 = {}

        def 子进程(命令, **参数):
            if "windows.getAll" in 命令:
                out = {"ok": True, "data": [{"id": 1, "tabs": []}]}
            elif 命令[-3:-1] == ["tab", "new"]:
                地址表["样本自建页"] = 命令[-1]
                out = {"ok": True, "data": {"page": "样本自建页"}}
            elif "location.href =" in 命令[-1]:
                地址表[命令[命令.index("--tab") + 1]] = json.loads(命令[-1].split("=", 1)[1].strip())
                out = {"ok": True, "data": None}
            elif 命令[-1] == "location.href":
                out = {"ok": True, "data": 地址表.get(命令[命令.index("--tab") + 1])}
            else:
                out = {"ok": True, "data": None}
            return CompletedProcess(命令, 0, json.dumps(out), "")

        def 执行(浏览, 任务, *参数):
            浏览.打开(*功能[任务["功能"]])
            浏览.当前页面 = None
            if 任务["组织"] == "样本甲":
                raise ValueError("当前账号未取得该附件的访问权限")
            return {"专用结果": "样本业务完成"}

        日志 = StringIO()
        with TemporaryDirectory() as 目录:
            清单 = Path(目录) / "附件任务.json"
            输入 = [{"功能": "凭证", "组织": "样本甲", "账簿": "主账簿", "期间": "2026年1期",
                   "凭证类型": "记字", "凭证号": "0001", "附件": "影像", "日期预设": "上一期"},
                  {"功能": "科目余额表", "组织": "样本乙", "期间": "2026年1期"}]
            清单.write_text(json.dumps(输入, ensure_ascii=False), encoding="utf-8")
            参数 = ["星瀚查账.py", "--入口", "https://example.invalid/ierp/", "--配置", "样本配置",
                  "--任务", str(清单), "--输出目录", 目录]
            with (patch.object(sys, "argv", 参数), patch.object(sys, "stdout"), redirect_stderr(日志),
                  patch("星瀚查账.启动命令", return_value=["样本OpenCLI"]),
                  patch("星瀚查账.run", side_effect=子进程), patch("星瀚查账.执行一项", side_effect=执行)):
                状态 = main()
            记录 = [json.loads(行) for 行 in
                  (Path(目录) / "星瀚任务清单.jsonl").read_text(encoding="utf-8").splitlines()]
        self.assertEqual(状态, 1)
        self.assertIn("当前账号未取得该附件的访问权限", 记录[0]["失败"])
        # 附件权限失败属个别类：首项留证后继续，不写停批，后续项照常执行。
        self.assertNotIn("停批", 记录[0])
        self.assertEqual(记录[0]["状态"], "失败")
        self.assertEqual([项["范围"]["组织"] for 项 in 记录], ["样本甲", "样本乙"])
        self.assertEqual(记录[1]["状态"], "已归档且完整")
        self.assertNotIn("停批", 日志.getvalue())

    def test_全局环境不符停批且剩余写未执行(self):
        from contextlib import redirect_stderr
        from io import StringIO
        from subprocess import CompletedProcess
        from 星瀚查账 import main, 批次中断, 功能

        地址表 = {}

        def 子进程(命令, **参数):
            if "windows.getAll" in 命令:
                out = {"ok": True, "data": [{"id": 1, "tabs": []}]}
            elif 命令[-3:-1] == ["tab", "new"]:
                地址表["样本自建页"] = 命令[-1]
                out = {"ok": True, "data": {"page": "样本自建页"}}
            elif "location.href =" in 命令[-1]:
                地址表[命令[命令.index("--tab") + 1]] = json.loads(命令[-1].split("=", 1)[1].strip())
                out = {"ok": True, "data": None}
            elif 命令[-1] == "location.href":
                out = {"ok": True, "data": 地址表.get(命令[命令.index("--tab") + 1])}
            else:
                out = {"ok": True, "data": None}
            return CompletedProcess(命令, 0, json.dumps(out), "")

        def 执行(浏览, 任务, *参数):
            浏览.打开(*功能[任务["功能"]])
            浏览.当前页面 = None
            if 任务["组织"] == "样本甲":
                raise 批次中断("列表回读组织、账簿或期间与任务不一致")
            return {"专用结果": "样本业务完成"}

        日志 = StringIO()
        with TemporaryDirectory() as 目录:
            清单 = Path(目录) / "全局任务.json"
            输入 = [{"功能": "科目余额表", "组织": 组织, "期间": "1999年3期"}
                  for 组织 in ("样本甲", "样本乙", "样本丙")]
            清单.write_text(json.dumps(输入, ensure_ascii=False), encoding="utf-8")
            参数 = ["星瀚查账.py", "--入口", "https://example.invalid/ierp/", "--配置", "样本配置",
                  "--任务", str(清单), "--输出目录", 目录]
            with (patch.object(sys, "argv", 参数), patch.object(sys, "stdout"), redirect_stderr(日志),
                  patch("星瀚查账.启动命令", return_value=["样本OpenCLI"]),
                  patch("星瀚查账.run", side_effect=子进程), patch("星瀚查账.执行一项", side_effect=执行)):
                状态 = main()
            记录 = [json.loads(行) for 行 in
                  (Path(目录) / "星瀚任务清单.jsonl").read_text(encoding="utf-8").splitlines()]
        self.assertEqual(状态, 1)
        self.assertIn("列表回读组织", 记录[0]["失败"])
        self.assertIn("停批", 记录[0])
        self.assertEqual(记录[0]["状态"], "失败")
        # 全局故障核实后整批停：队列剩余项逐条写「未执行」，重跑自动覆盖。
        self.assertEqual([项["范围"]["组织"] for 项 in 记录], ["样本甲", "样本乙", "样本丙"])
        self.assertEqual([项["状态"] for 项 in 记录[1:]], ["未执行", "未执行"])
        self.assertTrue(all(项.get("停批") for 项 in 记录[1:]))
        self.assertIn("停批", 日志.getvalue())

    def test_任务记录四态并列且失败不记无附件(self):
        from contextlib import redirect_stderr
        from io import StringIO
        from subprocess import CompletedProcess
        from 星瀚查账 import main, 功能

        地址表 = {}

        def 子进程(命令, **参数):
            if "windows.getAll" in 命令:
                out = {"ok": True, "data": [{"id": 1, "tabs": []}]}
            elif 命令[-3:-1] == ["tab", "new"]:
                地址表["样本自建页"] = 命令[-1]
                out = {"ok": True, "data": {"page": "样本自建页"}}
            elif "location.href =" in 命令[-1]:
                地址表[命令[命令.index("--tab") + 1]] = json.loads(命令[-1].split("=", 1)[1].strip())
                out = {"ok": True, "data": None}
            elif 命令[-1] == "location.href":
                out = {"ok": True, "data": 地址表.get(命令[命令.index("--tab") + 1])}
            else:
                out = {"ok": True, "data": None}
            return CompletedProcess(命令, 0, json.dumps(out), "")

        结果映射 = {
            "样本甲": {"文件内容": 样本工作簿(("列头",), ("值",)), "total": 1, "列数": 1},
            "样本乙": {"专用结果": "当前凭证无影像", "原件清单": []},
            "样本丙": None,
            "样本丁": {"专用结果": "取得 2 份凭证影像原件，0 项未取得",
                     "原件清单": [{"来源": "凭证影像", "序号": 1, "编号": "k1", "文件": "样本.jpg"},
                                {"来源": "凭证影像", "序号": 2, "编号": "k2", "文件": "样本2.jpg"}]},
        }

        def 执行(浏览, 任务, *参数):
            浏览.打开(*功能[任务["功能"]])
            浏览.当前页面 = None
            数据 = 结果映射[任务["组织"]]
            if 数据 is None:
                raise ValueError("个别凭证身份不符")
            return 数据

        日志 = StringIO()
        with TemporaryDirectory() as 目录:
            清单 = Path(目录) / "四态任务.json"
            输入 = [{"功能": "科目余额表", "组织": 组织, "期间": "1999年3期"}
                  for 组织 in ("样本甲", "样本乙", "样本丙", "样本丁")]
            清单.write_text(json.dumps(输入, ensure_ascii=False), encoding="utf-8")
            参数 = ["星瀚查账.py", "--入口", "https://example.invalid/ierp/", "--配置", "样本配置",
                  "--任务", str(清单), "--输出目录", 目录]
            with (patch.object(sys, "argv", 参数), patch.object(sys, "stdout"), redirect_stderr(日志),
                  patch("星瀚查账.启动命令", return_value=["样本OpenCLI"]),
                  patch("星瀚查账.run", side_effect=子进程), patch("星瀚查账.执行一项", side_effect=执行)):
                状态 = main()
            记录 = [json.loads(行) for 行 in
                  (Path(目录) / "星瀚任务清单.jsonl").read_text(encoding="utf-8").splitlines()]
        self.assertEqual(状态, 1)
        # 四态并列：失败优先判定，失败记录不得带「网页明确无附件」语义。
        self.assertEqual([项["状态"] for 项 in 记录],
                       ["已归档且完整", "网页明确无附件", "失败", "已归档且完整"])
        self.assertNotIn("结果", 记录[2])
        self.assertNotIn("停批", 日志.getvalue())

    def test_中断后重跑覆盖失败与未执行项(self):
        from contextlib import redirect_stderr
        from io import StringIO
        from subprocess import CompletedProcess
        from 星瀚查账 import main, 批次中断, 功能

        地址表 = {}

        def 子进程(命令, **参数):
            if "windows.getAll" in 命令:
                out = {"ok": True, "data": [{"id": 1, "tabs": []}]}
            elif 命令[-3:-1] == ["tab", "new"]:
                地址表["样本自建页"] = 命令[-1]
                out = {"ok": True, "data": {"page": "样本自建页"}}
            elif "location.href =" in 命令[-1]:
                地址表[命令[命令.index("--tab") + 1]] = json.loads(命令[-1].split("=", 1)[1].strip())
                out = {"ok": True, "data": None}
            elif 命令[-1] == "location.href":
                out = {"ok": True, "data": 地址表.get(命令[命令.index("--tab") + 1])}
            else:
                out = {"ok": True, "data": None}
            return CompletedProcess(命令, 0, json.dumps(out), "")

        首轮停批 = {"值": True}

        def 执行(浏览, 任务, *参数):
            浏览.打开(*功能[任务["功能"]])
            浏览.当前页面 = None
            if 首轮停批["值"] and 任务["组织"] == "样本甲":
                raise 批次中断("列表回读组织、账簿或期间与任务不一致")
            return {"专用结果": "样本业务完成"}

        组织序 = []
        原执行 = 执行

        def 记录执行(浏览, 任务, *参数):
            组织序.append(任务["组织"])
            return 原执行(浏览, 任务, *参数)

        日志 = StringIO()
        with TemporaryDirectory() as 目录:
            清单 = Path(目录) / "重跑任务.json"
            输入 = [{"功能": "科目余额表", "组织": 组织, "期间": "1999年3期"}
                  for 组织 in ("样本甲", "样本乙")]
            清单.write_text(json.dumps(输入, ensure_ascii=False), encoding="utf-8")
            参数 = ["星瀚查账.py", "--入口", "https://example.invalid/ierp/", "--配置", "样本配置",
                  "--任务", str(清单), "--输出目录", 目录]
            with (patch.object(sys, "argv", 参数), patch.object(sys, "stdout"), redirect_stderr(日志),
                  patch("星瀚查账.启动命令", return_value=["样本OpenCLI"]),
                  patch("星瀚查账.run", side_effect=子进程),
                  patch("星瀚查账.执行一项", side_effect=记录执行)):
                首轮状态 = main()
            进度 = Path(目录) / "星瀚任务清单.jsonl"
            首轮 = [json.loads(行) for 行 in 进度.read_text(encoding="utf-8").splitlines()]
            self.assertEqual(首轮状态, 1)
            self.assertEqual([项["状态"] for 项 in 首轮], ["失败", "未执行"])
            # 同一清单重跑：失败与未执行项全部重新执行，旧结果保留可读。
            首轮停批["值"] = False
            组织序.clear()
            with (patch.object(sys, "argv", 参数), patch.object(sys, "stdout"), redirect_stderr(日志),
                  patch("星瀚查账.启动命令", return_value=["样本OpenCLI"]),
                  patch("星瀚查账.run", side_effect=子进程),
                  patch("星瀚查账.执行一项", side_effect=记录执行)):
                次轮状态 = main()
            行组 = [json.loads(行) for 行 in 进度.read_text(encoding="utf-8").splitlines()]
        self.assertEqual(次轮状态, 0)
        self.assertEqual(组织序, ["样本甲", "样本乙"])
        self.assertEqual(len(行组), 4)
        self.assertEqual(行组[0]["状态"], "失败")
        self.assertEqual(行组[1]["状态"], "未执行")
        self.assertEqual([项["状态"] for 项 in 行组[2:]], ["已归档且完整", "已归档且完整"])
        self.assertEqual([项["范围"]["组织"] for 项 in 行组[2:]], ["样本甲", "样本乙"])

    def test_归档入口须与本次网站和凭证对应(self):
        from 星瀚查账 import 归档地址
        入口 = "https://example.invalid/ierp/"
        归档页 = 入口 + "?formId=eafc_voucher_details&eafcdetailviewId=test"
        self.assertEqual(归档地址(入口, 归档页), 归档页)
        for 地址 in (归档页.replace("example.invalid", "other.invalid"), 入口 + "?formId=eafc_voucher_details",
                   入口 + "attachment/preview.do?path=%2Ftest.pdf"):
            with self.subTest(地址=地址), self.assertRaises(ValueError):
                归档地址(入口, 地址)

    def test_回单须是可完整读取的原件格式(self):
        from 星瀚查账 import 校验归档PDF
        from pypdf import PdfWriter
        原件 = BytesIO()
        文档 = PdfWriter()
        文档.add_blank_page(width=100, height=100)
        文档.write(原件)
        self.assertEqual(校验归档PDF(原件.getvalue()), 1)
        for 数据 in (b"<html>login</html>", 原件.getvalue()[:30]):
            with self.assertRaisesRegex(ValueError, "PDF"):
                校验归档PDF(数据)

    def test_导出保留前导零和文本并回读数值(self):
        data = {"total": 1, "columns": [["billno", "凭证号"], ["edescription", "摘要"], ["debitlocal", "借方"]],
                "rows": [["00037", "=原样文本", ["￥1,240.60", 1240.6]]]}
        f = load_workbook(BytesIO(生成工作簿("凭证", data)), read_only=True)
        try:
            self.assertEqual(list(f.active.values), [("凭证号", "摘要", "借方"), ("00037", "=原样文本", 1240.6)])
        finally:
            f.close()

    def test_交付保全_金额列才转换币符文本(self):
        数据 = {"total": 2,
              "columns": [["edescription", "摘要"], ["debitlocal", "借方金额"], ["account_number", "科目编码"]],
              "rows": [["¥1,234.50", "￥1,234.50", "00037"], ["=等号开头的摘要", "¥-5,000.00", "=公式文本"]]}
        表 = load_workbook(BytesIO(生成工作簿("凭证", 数据)), read_only=True)
        try:
            行组 = list(表.active.values)
        finally:
            表.close()
        self.assertEqual(行组[0], ("摘要", "借方金额", "科目编码"))
        # 摘要等文字列保持原文，金额列才转换币符文本。
        self.assertEqual(行组[1][0], "¥1,234.50")
        self.assertEqual(行组[1][2], "00037")
        self.assertAlmostEqual(float(行组[1][1]), 1234.5)
        self.assertEqual(行组[2][0], "=等号开头的摘要")
        self.assertEqual(行组[2][2], "=公式文本")
        self.assertAlmostEqual(float(行组[2][1]), -5000.0)

    def test_交付保全_清单截断报出文件和行号并保全原文件(self):
        import 星瀚查账
        with TemporaryDirectory() as 临时目录:
            目录 = Path(临时目录)
            进度 = 目录 / "星瀚任务清单.jsonl"
            有效 = json.dumps({"任务": "键甲", "业务入口": "https://example.invalid",
                           "文件": str(目录 / "甲.xlsx"), "摘要": "摘要甲"}, ensure_ascii=False)
            原文 = 有效 + "\n" + 有效 + "\n" + '{"任务": "截断'
            进度.write_text(原文, encoding="utf-8")
            with self.assertRaisesRegex(ValueError, r"星瀚任务清单\.jsonl 第 3 行"):
                星瀚查账.加载任务进度(进度, 目录, "https://example.invalid/ierp/")
            # 原文件与前面已登记的成果都不被改动。
            self.assertEqual(进度.read_text(encoding="utf-8"), 原文)

    def test_交付保全_写入中断不留半成品且可重跑(self):
        from 星瀚查账 import main

        def 执行(浏览, 任务, *参数):
            return {"total": 1, "columns": [["name", "科目"]], "rows": [["样本成果"]]}

        任务 = {"功能": "科目余额表", "组织": "样本公司", "期间": "2026年7期"}
        入口 = "https://example.invalid/ierp/"
        with TemporaryDirectory() as 临时目录:
            目录 = Path(临时目录)

            def 中断写入(暂存, 内容):
                with 暂存.open("xb") as f:
                    f.write(内容[:100])
                    raise OSError("模拟写入 100 字节后中断")

            with patch("星瀚查账.写入暂存", side_effect=中断写入):
                状态, 记录, _, _ = self.运行单任务批次(目录, 任务, 入口, 执行)
            self.assertEqual(状态, 1)
            self.assertIn("模拟写入", 记录[-1]["失败"])
            # 正式位置没有半成品，也没有残留的暂存文件。
            self.assertEqual(list(目录.glob("*.xlsx")), [])
            self.assertFalse([项 for 项 in 目录.iterdir() if 项.suffix == ".tmp"])
            # 重跑按原任务成功交付。
            状态2, 记录2, _, _ = self.运行单任务批次(目录, 任务, 入口, 执行)
            self.assertEqual(状态2, 0)
            self.assertEqual(len(list(目录.glob("*.xlsx"))), 1)
            self.assertTrue(Path(记录2[-1]["文件"]).is_file())

    def test_交付保全_已有同名成果保持原字节(self):
        from 星瀚查账 import 文件名字段, 任务序号, main

        def 执行(浏览, 任务, *参数):
            return {"total": 1, "columns": [["name", "科目"]], "rows": [["不应覆盖"]]}

        任务 = 校验任务({"功能": "科目余额表", "组织": "样本公司", "期间": "2026年7期"})
        入口 = "https://example.invalid/ierp/"
        序号 = 任务序号(入口, 任务)
        名称 = 文件名字段(f"{任务['组织']}_{任务['功能']}_{任务['期间']}_{序号[:8]}") + ".xlsx"
        with TemporaryDirectory() as 临时目录:
            目录 = Path(临时目录)
            占位 = 目录 / 名称
            占位.write_bytes("原有成果字节".encode())
            状态, 记录, _, _ = self.运行单任务批次(目录, 任务, 入口, 执行)
            self.assertEqual(状态, 1)
            self.assertIn("同名文件", 记录[-1]["失败"])
            self.assertEqual(占位.read_bytes(), "原有成果字节".encode())
            self.assertEqual(list(目录.glob("*.tmp")), [])

    def test_验收补修_附件选中须证明目标行键已选(self):
        self.运行前端测试(r"""
const 动作 = 加载('星瀚后台取数');
window.__星瀚页面接口 = 加载('星瀚页面接口')();
location = new URL('https://example.invalid/ierp/index.html?billFormId=gl_voucher');
const 选中值 = [];
const 选框 = 节点('', {type: 'checkbox', checked: false, __reactFiberSample: {memoizedProps: {}, return: null}});
const 表格属性 = {
    primaryKey: r => r.rk,
    dataSource: [{rk: 'rk1'}],
    rowSelection: {value: 选中值, onChange(keys) {
        选中值.length = 0;
        选中值.push(...keys);
        选框.checked = true;
    }}
};
选框.__reactFiberSample.return = {memoizedProps: 表格属性};
const 行 = 节点('', {dataset: {rowindex: '0', rowKey: 'rk1'}, querySelector: s => ({
    'td[data-code="billno"]': 节点('0001'), 'td[data-code="org_name"]': 节点('样本组织'),
    'input[type="checkbox"]': 选框}[s])});
const 页码 = 节点('', {__reactFiberSample: {memoizedProps: {current: 1, pageSize: 100, total: 100, onChange() {}}}});
document = {querySelectorAll: s => ({'.kd-cq-pagination': [页码], 'tr[data-rowindex]': [行]}[s] || [])};
const 任务 = {组织: '样本组织', 账簿: '主账簿', 期间: '2026年11期', 凭证类型: '记字', 凭证号: '0001', 附件: '影像'};
const 调用 = (名, extra = {}) => 动作({动作: 名, 标识: 'gl_voucher', 类别: '列表', 任务, ...extra});
window.__星瀚取数 = {
    列: {org_name: 0, booktype_name: 1, period_name: 2, vouchertype_name: 3, billno: 4, gl_voucher_id: 5, rk: 6},
    分段: new Map([[1, [['样本组织', '主账簿', '2026年11期', '记字', '0001', 'v1', 'rk1']]]])
};
assert.deepEqual(调用('附件定位'), {完成: true});
// 选中集为空：先重选目标行键再确认，不得凭勾选框推断已选。
assert.equal(调用('附件选中'), null);
assert.deepEqual(选中值, ['rk1']);
assert.deepEqual(调用('附件选中'), {完成: true});
// 表格模型不可读时不能当作已选，即使勾选框显示已勾选。
delete 选框.__reactFiberSample;
const 结果 = 调用('附件选中');
assert.equal(结果?.完成, undefined);
assert.match(结果?.错误 || '', /无法读取|选中状态/);
""")

    def test_验收补修_附件定位核对显式日期区间(self):
        self.运行前端测试(r"""
const 动作 = 加载('星瀚后台取数');
location = new URL('https://example.invalid/ierp/index.html?billFormId=gl_voucher');
document = {querySelectorAll: () => []};
const 列 = {org_name: 0, booktype_name: 1, period_name: 2, bookeddate: 3, vouchertype_name: 4, billno: 5, gl_voucher_id: 6, rk: 7};
const 行 = 日期 => ['样本组织', '主账簿', '2026年9期', 日期, '记字', '0001', 'v1', 'rk1'];
const 无日期行 = () => ['样本组织', '主账簿', '2026年9期', '记字', '0001', 'v1', 'rk1'];
const 无日期列 = {org_name: 0, booktype_name: 1, period_name: 2, vouchertype_name: 3, billno: 4, gl_voucher_id: 5, rk: 6};
const 任务 = {组织: '样本组织', 账簿: '主账簿', 期间: '2026年9期', 凭证类型: '记字', 凭证号: '0001',
    附件: '影像', 起日: '2026-09-01', 止日: '2026-09-05'};
const 定位 = (行组, 列映射 = 列) => {
    window.__星瀚取数 = {列: 列映射, 分段: new Map([[1, 行组]])};
    return 动作({动作: '附件定位', 标识: 'gl_voucher', 类别: '列表', 任务});
};
// 用户明确 9 月 1 至 5 日，返回行记账日 9 月 20 日：必须拦截。
assert.match(定位([行('2026-09-20')]).错误 || '', /超出|区间/);
// 缺日期列无法核对目标凭证实际日期：同样拦截。
assert.match(定位([无日期行()], 无日期列).错误 || '', /无法核对|记账日期/);
// 区间内的日期正常定位。
assert.deepEqual(定位([行('2026-09-03')]), {完成: true});
""")

    def test_验收补修_同号异账簿主入口不混写且带账簿名可取得(self):
        import 星瀚查账 as 查账
        基础 = {"功能": "凭证", "组织": "样本组织", "账簿": "甲账簿", "期间": "2026年7期",
              "凭证类型": "记字", "凭证号": "00123", "附件": "影像", "下载原件": True, "日期预设": "上一期"}
        入口 = "https://example.invalid/ierp/"
        页面 = 附件测试页面()
        页面.失败ID = None

        def 执行(浏览, 任务, 输出目录=None, 历史=None):
            return 查账.下载凭证影像(页面, 任务, 输出目录, 历史 or {})

        with TemporaryDirectory() as 临时目录:
            目录 = Path(临时目录)
            状态甲, 记录甲, _, _ = self.运行单任务批次(目录, 基础, 入口, 执行)
            self.assertEqual(状态甲, 0)
            共用目录 = Path(记录甲[-1]["原件清单"][0]["文件"]).parent
            self.assertEqual(共用目录, 目录 / "样本组织" / "2026年07期记字00123号")
            首批字节 = {Path(项["文件"]).name: Path(项["文件"]).read_bytes() for 项 in 记录甲[-1]["原件清单"]}
            下载次数 = len(页面.下载)
            # 同号乙账簿不开账簿名目录：主入口必须停止混写、不下载、保全已有成果。
            任务乙 = {**基础, "账簿": "乙账簿"}
            状态乙, 记录乙, _, _ = self.运行单任务批次(目录, 任务乙, 入口, 执行)
            self.assertEqual(状态乙, 1)
            self.assertIn("混写", 记录乙[-1]["失败"])
            self.assertIn("账簿", 记录乙[-1]["失败"])
            self.assertEqual(len(页面.下载), 下载次数)
            for 名称, 字节 in 首批字节.items():
                self.assertEqual((共用目录 / 名称).read_bytes(), 字节)
            # 开启文件名含账簿后，乙账簿在自己的目录正常取得。
            任务乙名 = {**任务乙, "文件名含账簿": True}
            状态名, 记录名, _, _ = self.运行单任务批次(目录, 任务乙名, 入口, 执行)
            self.assertEqual(状态名, 0)
            自有目录 = Path(记录名[-1]["原件清单"][0]["文件"]).parent
            self.assertEqual(自有目录, 目录 / "样本组织" / "2026年07期_乙账簿_记字00123号")
            self.assertTrue(all(项.get("文件") for 项 in 记录名[-1]["原件清单"]))

    def test_验收补修_影像与回单共用序号且续跑安全(self):
        import 星瀚查账 as 查账
        任务 = {**self.附件任务, "附件": "影像", "下载原件": True}
        浏览 = 附件测试页面()
        浏览.失败ID = None
        with TemporaryDirectory() as 临时目录:
            根 = Path(临时目录)
            目录 = 查账.凭证归档目录(根, 任务)
            历史 = {}
            影像 = 查账.下载凭证影像(浏览, 任务, 根, 历史.setdefault(目录, {}))["原件清单"]
            查账.记入附件历史(历史[目录], 影像)
            self.assertEqual([项["序号"] for 项 in 影像], [1, 2, 3])
            回单任务 = {**任务, "附件": "回单", "下载原件": True}
            回单 = 查账.下载归档回单(浏览, 回单任务, 根, 历史[目录])["原件清单"]
            查账.记入附件历史(历史[目录], 回单)
            # 同一凭证的回单接续影像序号，互不覆盖。
            self.assertEqual([项["序号"] for 项 in 回单], [4, 5, 6])
            影像文件 = {Path(项["文件"]): Path(项["文件"]).read_bytes() for 项 in 影像}
            for 影像路径, 字节 in 影像文件.items():
                self.assertEqual(影像路径.read_bytes(), 字节)
            重跑 = 查账.下载归档回单(浏览, 回单任务, 根, 历史[目录])["原件清单"]
            self.assertTrue(all(项.get("复用") for 项 in 重跑))
            self.assertEqual(len(浏览.下载), 6)

    def test_验收补修_入口文本同源且区分IPv6(self):
        import 星瀚查账
        文本 = 星瀚查账.入口文本
        # 显式 443 与省略 443 同源。
        self.assertEqual(文本("https://example.invalid:443/ierp/"), 文本("https://example.invalid/ierp/"))
        self.assertEqual(文本("http://example.invalid:80/ierp/"), 文本("http://example.invalid/ierp/"))
        # IPv6 必须保留方括号，主机含 8443 与端口 8443 不得规范成同一串。
        self.assertNotEqual(文本("https://[2001:db8::1]:8443/ierp/"), 文本("https://[2001:db8::1:8443]/ierp/"))
        self.assertEqual(文本("https://[2001:db8::1]:8443/ierp/"), "https://[2001:db8::1]:8443")
        self.assertEqual(文本("https://[2001:db8::1]:443/ierp/"), 文本("https://[2001:db8::1]/ierp/"))

    def test_验收补修_清单坏行报文件行号且保全(self):
        import 星瀚查账
        with TemporaryDirectory() as 临时目录:
            目录 = Path(临时目录)
            进度 = 目录 / "星瀚任务清单.jsonl"
            # 合法 JSON 但不是对象：报告文件和行号。
            进度.write_text('{"任务": "键", "业务入口": "https://example.invalid"}\n[1, 2]\n', encoding="utf-8")
            with self.assertRaisesRegex(ValueError, r"星瀚任务清单\.jsonl 第 2 行"):
                星瀚查账.加载任务进度(进度, 目录, "https://example.invalid/ierp/")
            原文 = 进度.read_text(encoding="utf-8")
            # 截断在中文多字节：同样报告文件和行号。
            截断字节 = '{"任务": "中文'.encode("utf-8")[:-1] + b"\n"
            进度.write_bytes(截断字节)
            with self.assertRaisesRegex(ValueError, r"第 1 行"):
                星瀚查账.加载任务进度(进度, 目录, "https://example.invalid/ierp/")
            self.assertEqual(进度.read_bytes(), 截断字节)
            self.assertEqual(进度.read_text(encoding="utf-8", errors="ignore"), 原文.replace(原文, 进度.read_text(encoding="utf-8", errors="ignore")))

    def test_验收补修_功能须为文本单项(self):
        with self.assertRaisesRegex(ValueError, "功能须以文本"):
            校验任务({"功能": ["凭证", "科目余额表"], "组织": "样本公司", "期间": "2026年7期"})
        with self.assertRaisesRegex(ValueError, "功能须以文本"):
            校验任务({"功能": 1, "组织": "样本公司", "期间": "2026年7期"})

    def test_日期列遇到合计文本或空值不崩溃(self):
        数据 = {"total": 4, "columns": [["bookeddate", "记账日期"], ["name", "项目"]],
              "rows": [[["", ""], "空串"], [[], "空列表"], ["本月合计", "标签"], ["2026-10-31T00:00:00", "日期"]]}
        f = load_workbook(BytesIO(生成工作簿("凭证", 数据)), read_only=True)
        try:
            self.assertEqual(list(f.active.values)[1:], [
                (None, "空串"), (None, "空列表"), ("本月合计", "标签"), (datetime(2026, 10, 31), "日期"),
            ])
        finally:
            f.close()

    def test_会话关闭失败仍清理安装和页面状态(self):
        from 星瀚查账 import 会话
        with patch("星瀚查账.启动命令", return_value=[]):
            浏览 = 会话("https://example.invalid/ierp/", None)
        浏览.页, 浏览.当前页面, 浏览.接口页 = "测试标签", "测试表单", "测试标签"
        浏览.已安装动作 = True
        浏览.已装辅助["归档原件"] = 浏览.页
        with patch.object(浏览, "浏览器", side_effect=ValueError("关闭未确认")):
            with self.assertRaisesRegex(ValueError, "关闭未确认"):
                浏览.关闭()
        self.assertEqual((浏览.页, 浏览.当前页面, 浏览.接口页, 浏览.已安装动作, 浏览.已装辅助),
                         (None, None, None, False, {}))

    def test_后台环境变量防呆与批内换表单复用同一标签(self):
        from subprocess import CompletedProcess
        from 星瀚查账 import 会话

        with patch("星瀚查账.启动命令", return_value=["样本OpenCLI"]):
            浏览 = 会话("https://example.invalid/ierp/", "样本配置")
        标签 = []
        环境组 = []
        当前地址 = {"值": None}

        def 子进程(命令, *, capture_output, encoding, timeout, env):
            self.assertIn("--window", 命令)
            self.assertEqual(命令[命令.index("--window") + 1], "background")
            末段 = 命令[命令.index("--window") + 2:]
            环境组.append((末段[0], (env or {}).get("OPENCLI_WINDOW"), (env or {}).get("OPENCLI_CLOSE_OWNED_TAB")))
            if 末段[:2] == ["tab", "new"]:
                标签.append("样本页")
                当前地址["值"] = 末段[-1]
                数据 = {"page": "样本页"}
            elif 末段[:2] == ["eval", "--tab"] and 末段[-1] == "location.href":
                数据 = 当前地址["值"]
            elif 末段[:2] == ["eval", "--tab"] and "location.href =" in 末段[-1]:
                当前地址["值"] = json.loads(末段[-1].split("=", 1)[1].strip())
                数据 = None
            elif 末段[0] == "eval":
                数据 = "visible"
            elif 末段[:2] == ["tab", "close"]:
                数据 = None
            elif 末段[0] == "close":
                数据 = None
            else:
                数据 = None
            return CompletedProcess(命令, 0, json.dumps({"ok": True, "data": 数据}), "")

        with (patch.dict(os.environ, {"OPENCLI_WINDOW": "foreground"}),
              patch("星瀚查账.run", side_effect=子进程)):
            os.environ.pop("OPENCLI_CLOSE_OWNED_TAB", None)
            浏览.打开("gl_voucher", "列表")
            旧页 = 浏览.页
            浏览.打开("gl_voucher", "列表")
            self.assertEqual(浏览.页, 旧页)
            self.assertEqual(浏览.浏览器("eval", "--tab", 旧页, "document.visibilityState"), "visible")
            # 换表单在同一标签换地址复位，不再关标签重建窗口。
            浏览.打开("gl_rpt_subledger", "报表")
            self.assertEqual(浏览.页, 旧页)
            self.assertEqual(标签, ["样本页"])
            浏览.关闭()
        # 只有会话收尾的租约释放才带 OPENCLI_CLOSE_OWNED_TAB，其余命令一律后台模式且不带该变量。
        self.assertEqual([项[0] for 项 in 环境组], ["tab", "eval", "eval", "eval", "tab", "close"])
        self.assertTrue(all(窗口 == "background" and 租约 is None for _, 窗口, 租约 in 环境组[:-1]))
        self.assertEqual(环境组[-1], ("close", "background", "1"))

    def 运行批次样本(self, *, 扩展在线=True, 业务页正确=True, 样本失败=False, 掉线=False, 单项失败=False,
                    样本后错页=False, 暂时超时=False, 已有首项=False):
        from contextlib import redirect_stderr
        from io import StringIO
        from subprocess import CompletedProcess, TimeoutExpired
        from 星瀚查账 import main, 功能, 校验任务, 入口文本

        入口样本 = "https://example.invalid/ierp/"

        操作 = []
        原有页 = set(range(21))
        已关 = []
        def 子进程(命令, **参数):
            if "windows.getAll" in 命令:
                操作.append("连接")
                if not 扩展在线 or (掉线 and "样本乙" in 操作):
                    数据 = {"ok": False, "error": {"code": "profile_disconnected"}}
                else:
                    数据 = {"ok": True, "data": [{"id": 1, "tabs": [
                        {"id": i, "url": "https://example.invalid/ierp/"} for i in sorted(原有页)]}]}
            elif "tabGroups.query" in 命令:
                数据 = {"ok": True, "data": []}
            elif "windows.remove" in 命令 or "tabs.remove" in 命令:
                原有页.clear()
                数据 = {"ok": True, "data": None}
            elif 命令[-3:-1] == ["tab", "close"]:
                已关.append(命令[-1])
                数据 = {"ok": not (掉线 and "样本乙" in 操作),
                        "data": None, "error": {"code": "profile_disconnected"}}
            elif 命令[-3:-1] == ["tab", "new"]:
                操作.append("创建任务页")
                数据 = {"ok": True, "data": {"page": "样本自建页"}}
            elif 命令[-4:-2] == ["eval", "--tab"] and "location.href =" in 命令[-1]:
                数据 = {"ok": True, "data": None}
            elif 命令[-1] == "location.href":
                操作.append("读取业务页")
                数据 = {"ok": True, "data": ("https://example.invalid/ierp/index.html?formId=gl_rpt_accountbalance"
                        if 业务页正确 and not (样本后错页 and "样本甲" in 操作)
                        else "https://login.example.invalid/ierp/index.html?formId=gl_rpt_accountbalance")}
            elif 命令[-1] == "document.title" and 暂时超时:
                raise TimeoutExpired(命令, 参数["timeout"])
            elif 命令[-1] == "document.title" and 掉线:
                数据 = {"ok": False, "error": {"code": "profile_disconnected"}}
            elif 命令[-1] == "close":
                数据 = {"ok": True, "data": None}
            else:
                self.fail(f"未预期的命令 {命令}")
            return CompletedProcess(命令, 0, json.dumps(数据), "")

        def 执行(浏览, 任务, *参数):
            组织 = 任务["组织"]
            浏览.打开(*功能[任务["功能"]])
            # 与真实执行一项一致：任务间复位页面状态，下一项在同一标签重新导航并核实身份。
            浏览.当前页面 = None
            操作.append(组织)
            if 样本失败 and 组织 == "样本甲":
                raise ValueError("样本未取得有效结果")
            if (掉线 or 暂时超时) and 组织 == "样本乙":
                浏览.浏览器("eval", "--tab", 浏览.页, "document.title")
            if 单项失败 and 组织 == "样本乙":
                raise ValueError("个别凭证无权限")
            return {"专用结果": "样本业务完成"}

        日志 = StringIO()
        with TemporaryDirectory() as 目录:
            路径 = Path(目录)
            清单 = 路径 / "样本任务.json"
            输入 = [{"功能": "科目余额表", "组织": 组织, "期间": "1999年3期"}
                  for 组织 in ("样本甲", "样本乙", "样本丙")]
            清单.write_text(json.dumps(输入, ensure_ascii=False), encoding="utf-8")
            if 已有首项:
                原成果 = 路径 / "已取得的余额表.xlsx"
                内容 = 样本工作簿(("科目", "余额"), ("银行存款", 12))
                原成果.write_bytes(内容)
                首项 = 校验任务(输入[0])
                号码 = sha256(json.dumps([入口文本(入口样本), 首项], sort_keys=True,
                                       ensure_ascii=False).encode()).hexdigest()
                旧记录 = {"任务": 号码, "功能": "科目余额表", "业务入口": 入口文本(入口样本),
                         "范围": {"组织": "样本甲"},
                         "文件": str(原成果), "摘要": sha256(内容).hexdigest()}
                (路径 / "星瀚任务清单.jsonl").write_text(json.dumps(旧记录, ensure_ascii=False) + "\n", encoding="utf-8")
            参数 = ["星瀚查账.py", "--入口", "https://example.invalid/ierp/", "--配置", "样本配置",
                  "--任务", str(清单), "--输出目录", 目录]
            with (patch.object(sys, "argv", 参数), patch.object(sys, "stdout"), redirect_stderr(日志),
                  patch("星瀚查账.启动命令", return_value=["样本OpenCLI"]),
                  patch("星瀚查账.浏览器进程在线", return_value=True),
                  patch("星瀚查账.run", side_effect=子进程), patch("星瀚查账.执行一项", side_effect=执行)):
                状态 = main()
            进度 = 路径 / "星瀚任务清单.jsonl"
            结果 = [json.loads(行) for 行 in 进度.read_text(encoding="utf-8").splitlines()] if 进度.exists() else []
        return 状态, 操作, 结果, 原有页, 已关, 日志.getvalue()

    def test_批量先验证页面和首项且不清理原有标签(self):
        状态, 操作, 结果, 原有页, 已关, _ = self.运行批次样本(单项失败=True)
        self.assertEqual(状态, 1)
        # 整批只创建一个列表标签，任务间不再关标签重建；每项仍逐项核实页面身份，批末才关自有标签。
        self.assertEqual(操作, ["连接", "创建任务页", "读取业务页", "读取业务页", "样本甲",
                               "读取业务页", "读取业务页", "样本乙", "读取业务页", "读取业务页", "样本丙"])
        self.assertEqual([项["范围"]["组织"] for 项 in 结果], ["样本甲", "样本乙", "样本丙"])
        self.assertEqual(原有页, set(range(21)))
        self.assertEqual(已关, ["样本自建页"])

    def test_批量三验任一失败不派发后续任务(self):
        # 连接或页面身份等全局类失败仍整批停；个别类失败留证继续已由「留证继续」用例覆盖。
        for 参数, 已查组织数 in [({"扩展在线": False}, 0), ({"业务页正确": False}, 0)]:
            with self.subTest(参数=参数):
                状态, 操作, 结果, _, _, 日志 = self.运行批次样本(**参数)
                self.assertEqual(状态, 1)
                self.assertEqual(len([步骤 for 步骤 in 操作 if 步骤.startswith("样本")]), 已查组织数)
                self.assertNotIn("样本乙", 操作)
                self.assertIn("停批", 日志)

    def test_批量掉线保留已完成记录并停止后续项(self):
        状态, 操作, 结果, 原有页, _, 日志 = self.运行批次样本(掉线=True)
        self.assertEqual(状态, 1)
        self.assertNotIn("样本丙", 操作)
        self.assertEqual([项["范围"]["组织"] for 项 in 结果 if "补充" not in 项 and 项.get("状态") != "未执行"],
                       ["样本甲", "样本乙"])
        # 停批后剩余项写「未执行」记录，重跑自动覆盖。
        self.assertEqual([项["范围"]["组织"] for 项 in 结果 if 项.get("状态") == "未执行"], ["样本丙"])
        self.assertTrue(all(项.get("停批") for 项 in 结果 if 项.get("状态") == "未执行"))
        self.assertEqual(结果[0]["结果"], "样本业务完成")
        self.assertIn("profile_disconnected", 结果[1]["失败"])
        self.assertEqual(原有页, set(range(21)))
        self.assertIn("停批", 日志)

    def test_批量续跑复用已核验的结果并用下一笔重新验收(self):
        状态, 操作, 结果, _, _, _ = self.运行批次样本(已有首项=True)
        self.assertEqual(状态, 0)
        self.assertNotIn("样本甲", 操作)
        self.assertEqual(操作[:5], ["连接", "创建任务页", "读取业务页", "读取业务页", "样本乙"])
        self.assertEqual([项["范围"]["组织"] for 项 in 结果], ["样本甲", "样本乙", "样本丙"])

    def test_批量通过首项后遇业务页重定向也停批(self):
        状态, 操作, 结果, _, _, 日志 = self.运行批次样本(样本后错页=True)
        self.assertEqual(状态, 1)
        self.assertNotIn("样本乙", 操作)
        self.assertEqual(len(结果), 3)
        self.assertIn("身份不符", 结果[1]["失败"])
        # 页面身份属全局类：停批且剩余项写「未执行」。
        self.assertEqual(结果[-1]["状态"], "未执行")
        self.assertIn("停批", 日志)

    def test_批量偶发超时且所选配置仍在线时继续(self):
        状态, 操作, 结果, _, _, 日志 = self.运行批次样本(暂时超时=True)
        self.assertEqual(状态, 1)
        self.assertIn("样本丙", 操作)
        self.assertIn("超时", 结果[1]["失败"])
        self.assertNotIn("停批", 日志)

    def test_批量进度按凭证计数并独立检查时间(self):
        import 星瀚查账
        self.assertTrue(hasattr(星瀚查账, "批量进度"), "入口尚无独立计时和凭证计数")
        from contextlib import redirect_stderr
        from io import StringIO

        任务 = [{"功能": "凭证", "组织": "样本", "账簿": "主账簿", "期间": "2026年1期",
                "凭证类型": "记", "凭证号": str(i), "附件": 附件}
              for i in range(1, 11) for 附件 in ("影像", "回单")]
        时钟 = [0]
        日志 = StringIO()
        with redirect_stderr(日志), patch("星瀚查账.monotonic", side_effect=lambda: 时钟[0]):
            监控 = 星瀚查账.批量进度(任务)
            监控.开始项(任务[0], "单笔试跑")
            时钟[0] = 299
            监控.按时汇报()
            self.assertEqual(日志.getvalue(), "")
            时钟[0] = 300
            监控.按时汇报()
            for 项 in 任务[:-1]:
                监控.完成项(项, {})
            self.assertEqual(len(日志.getvalue().splitlines()), 1)
            监控.完成项(任务[-1], {})
        事件 = [json.loads(行) for 行 in 日志.getvalue().splitlines()]
        self.assertEqual([(项["事件"], 项["已处理"], 项["总数"]) for 项 in 事件],
                         [("定时进度", 0, 10), ("数量进度", 10, 10)])
        self.assertEqual(事件[0]["当前范围"]["凭证号"], "1")

    def test_加载任务进度忽略空行并按入口分流记录(self):
        import 星瀚查账
        with TemporaryDirectory() as 临时目录:
            目录 = Path(临时目录)
            进度 = 目录 / "星瀚任务清单.jsonl"
            本入口记录 = {"任务": "测试键", "业务入口": 星瀚查账.入口文本("https://example.invalid/ierp/"),
                       "文件": str(目录 / "导出.xlsx"), "摘要": "测试摘要"}
            旧记录 = {"任务": "旧键", "文件": str(目录 / "旧导出.xlsx"), "摘要": "旧摘要"}
            进度.write_text("\n  \n" + json.dumps(本入口记录, ensure_ascii=False) + "\n\t\n" +
                          json.dumps(旧记录, ensure_ascii=False) + "\n", encoding="utf-8")
            self.assertTrue(callable(getattr(星瀚查账, "加载任务进度", None)), "缺少可读取含空行进度的入口")
            self.assertEqual(星瀚查账.加载任务进度(进度, 目录, "https://example.invalid/ierp/"),
                             ({"测试键": 本入口记录}, {}, {}, {"旧键": 旧记录}))

    def 运行单任务批次(self, 目录, 任务, 入口, 执行):
        """模拟浏览器子进程并按给定入口跑一次 main，返回 (退出码, 清单记录, 标准错误, 打印记录)。"""
        from contextlib import redirect_stderr, redirect_stdout
        from io import StringIO
        from subprocess import CompletedProcess
        from 星瀚查账 import main

        class 输出缓冲(StringIO):
            def reconfigure(self, *参数, **选项):
                pass

        地址表 = {}

        def 子进程(命令, **参数):
            if "windows.getAll" in 命令:
                数据 = {"ok": True, "data": [{"id": 1, "tabs": []}]}
            elif 命令[-3:-1] == ["tab", "new"]:
                地址表["样本自建页"] = 命令[-1]
                数据 = {"ok": True, "data": {"page": "样本自建页"}}
            elif "location.href =" in 命令[-1]:
                地址表[命令[命令.index("--tab") + 1]] = json.loads(命令[-1].split("=", 1)[1].strip())
                数据 = {"ok": True, "data": None}
            elif 命令[-1] == "location.href":
                数据 = {"ok": True, "data": 地址表.get(命令[命令.index("--tab") + 1])}
            else:
                数据 = {"ok": True, "data": None}
            return CompletedProcess(命令, 0, json.dumps(数据), "")

        标准错误, 打印 = StringIO(), 输出缓冲()
        清单 = Path(目录) / "任务.json"
        清单.write_text(json.dumps([任务], ensure_ascii=False), encoding="utf-8")
        参数 = ["星瀚查账.py", "--入口", 入口, "--配置", "样本配置", "--任务", str(清单), "--输出目录", str(目录)]
        with (patch.object(sys, "argv", 参数), redirect_stdout(打印), redirect_stderr(标准错误),
              patch("星瀚查账.启动命令", return_value=["样本OpenCLI"]),
              patch("星瀚查账.run", side_effect=子进程),
              patch("星瀚查账.执行一项", side_effect=执行)):
            状态 = main()
        清单文件 = Path(目录) / "星瀚任务清单.jsonl"
        记录 = [json.loads(行) for 行 in 清单文件.read_text(encoding="utf-8").splitlines()] \
            if 清单文件.exists() else []
        打印记录 = [json.loads(行) for 行 in 打印.getvalue().splitlines() if 行.strip()]
        return 状态, 记录, 标准错误.getvalue(), 打印记录

    def test_历史归属_跨业务入口不复用成果并分别交付(self):
        from 星瀚查账 import 入口文本
        任务 = {"功能": "科目余额表", "组织": "样本公司", "期间": "2026年7期"}
        入口甲, 入口乙 = "https://甲.example.invalid/ierp/", "https://乙.example.invalid/ierp/"
        with TemporaryDirectory() as 临时目录:
            根 = Path(临时目录)

            def 执行(浏览, 任务参数, *参数):
                return {"total": 1, "columns": [["name", "科目"]],
                        "rows": [["成果-" + urlsplit(浏览.入口).hostname]]}

            状态甲, 记录甲, _, 打印甲 = self.运行单任务批次(根, 任务, 入口甲, 执行)
            self.assertEqual(状态甲, 0)
            self.assertEqual(记录甲[-1]["业务入口"], 入口文本(入口甲))
            文件甲 = Path(记录甲[-1]["文件"])
            字节甲 = 文件甲.read_bytes()
            # 第二个业务入口的同任务不得复用第一份成果。
            状态乙, 记录乙, _, 打印乙 = self.运行单任务批次(根, 任务, 入口乙, 执行)
            self.assertEqual(状态乙, 0)
            self.assertTrue(all("复用" not in 项 for 项 in 打印乙))
            文件乙 = Path(记录乙[-1]["文件"])
            self.assertNotEqual(文件乙, 文件甲)
            self.assertEqual(文件甲.read_bytes(), 字节甲)
            表 = load_workbook(BytesIO(文件乙.read_bytes()), read_only=True)
            try:
                self.assertEqual(list(表.active.values)[1], ("成果-乙.example.invalid",))
            finally:
                表.close()
            # 同一入口断点续跑仍然复用。
            状态复用, 记录复用, _, 打印复用 = self.运行单任务批次(根, 任务, 入口乙, 执行)
            self.assertEqual(状态复用, 0)
            self.assertTrue(打印复用 and 打印复用[-1].get("复用"))
            self.assertEqual(记录复用, 记录乙)
            self.assertEqual(len(list(根.glob("*.xlsx"))), 2)

    def test_历史归属_同号不同账簿附件不复用并接续编号(self):
        import 星瀚查账 as 查账
        账簿任务 = {"功能": "凭证", "组织": "样本组织", "账簿": "甲账簿", "期间": "2026年7期",
                 "凭证类型": "记字", "凭证号": "00123", "附件": "影像", "下载原件": True,
                 "日期预设": "上一期"}
        浏览 = 附件测试页面()
        浏览.失败ID = None
        with TemporaryDirectory() as 临时目录:
            根 = Path(临时目录)
            # 两本账簿共用同一归档目录（未开启文件名含账簿）。
            任务甲, 任务乙 = dict(账簿任务), {**账簿任务, "账簿": "乙账簿"}
            目录 = 查账.凭证归档目录(根, 任务甲)
            历史 = {}
            首批 = 查账.下载凭证影像(浏览, 任务甲, 根, 历史.setdefault(目录, {}))["原件清单"]
            查账.记入附件历史(历史[目录], 首批)
            首批文件 = {项["序号"]: Path(项["文件"]).read_bytes() for 项 in 首批}
            下载次数 = len(浏览.下载)
            self.assertEqual(下载次数, 3)
            次批 = 查账.下载凭证影像(浏览, 任务乙, 根, 历史.setdefault(目录, {}))["原件清单"]
            查账.记入附件历史(历史[目录], 次批)
            # 同号异账簿：不允许复用第一本的附件字节，须重新下载并接续编号。
            self.assertEqual(len(浏览.下载), 下载次数 * 2)
            self.assertEqual([项["序号"] for 项 in 次批], [4, 5, 6])
            self.assertTrue(all(not 项.get("复用") for 项 in 次批))
            for 项 in 首批:
                self.assertEqual(Path(项["文件"]).read_bytes(), 首批文件[项["序号"]])
            self.assertEqual(查账.凭证归档目录(根, 任务甲), 查账.凭证归档目录(根, 任务乙))
            # 同一账簿再跑一遍仍然精确复用，不产生新序号。
            复用批 = 查账.下载凭证影像(浏览, 任务甲, 根, 历史[目录])["原件清单"]
            self.assertEqual(len(浏览.下载), 下载次数 * 2)
            self.assertTrue(all(项.get("复用") for 项 in 复用批))

    def test_历史归属_缺来源旧清单保留并提示核对(self):
        from 星瀚查账 import main
        任务 = {"功能": "科目余额表", "组织": "样本公司", "期间": "2026年7期"}
        with TemporaryDirectory() as 临时目录:
            根 = Path(临时目录)
            旧成果 = 根 / "旧成果.xlsx"
            旧内容 = 样本工作簿(("科目", "余额"), ("银行存款", 7))
            旧成果.write_bytes(旧内容)
            旧键 = sha256(json.dumps(任务, sort_keys=True, ensure_ascii=False).encode()).hexdigest()
            旧记录 = {"任务": 旧键, "功能": "科目余额表", "范围": {"组织": "样本公司"},
                     "文件": str(旧成果), "摘要": sha256(旧内容).hexdigest()}
            进度 = 根 / "星瀚任务清单.jsonl"
            进度.write_text(json.dumps(旧记录, ensure_ascii=False) + "\n", encoding="utf-8")

            def 执行(浏览, 任务参数, *参数):
                return {"total": 1, "columns": [["name", "科目"]], "rows": [["本次重取"]]}

            状态, 记录, 错误, _ = self.运行单任务批次(根, 任务, "https://example.invalid/ierp/", 执行)
            self.assertEqual(状态, 0)
            # 缺来源的旧记录不再静默复用：重新取数并另存，旧文件原样保留，同时提示核对。
            self.assertNotIn("复用", 记录[-1])
            新文件 = Path(记录[-1]["文件"])
            self.assertNotEqual(新文件, 旧成果)
            self.assertEqual(旧成果.read_bytes(), 旧内容)
            self.assertIn("业务入口", 错误)
            self.assertIn("核对", 错误)
            self.assertEqual(len(list(根.glob("*.xlsx"))), 2)

    def test_影像地址校验仅接受合法影像查看入口(self):
        import 星瀚查账
        校验 = getattr(星瀚查账, "影像地址", None)
        self.assertIsNotNone(校验, "缺少影像地址校验")
        地址 = 附件测试页面.影像链接
        self.assertEqual(校验(地址), 地址)
        self.assertEqual(校验(地址.replace("approve/", "approve")), 地址.replace("approve/", "approve"))
        for 无效 in (地址.split("?")[0], 地址.replace("sample", ""), 地址 + "#片段", 地址 + "#",
                   地址.replace("://", "://sample:sample@"), 地址.replace("approve/", "approve/other"),
                   地址.replace("https:", "file:"), "https://[invalid", None):
            with self.subTest(无效=无效), self.assertRaises(ValueError):
                校验(无效)

    def test_验证影像原件按真实字节识别PDF和图片并拒绝错误网页(self):
        import 星瀚查账
        校验 = getattr(星瀚查账, "验证影像原件", None)
        self.assertIsNotNone(校验, "缺少影像原件字节校验")
        PDF, JPEG, TIFF = 样本PDF(), 样本图片("JPEG"), 样本图片("TIFF")
        self.assertEqual(校验(PDF), (".pdf", 1))
        self.assertEqual(校验(JPEG), (".jpg", 1))
        self.assertEqual(校验(TIFF), (".tif", 2))
        for 无效 in (b"", b"<html>sample</html>", PDF[:60], JPEG[:-20], TIFF[:-64]):
            with self.subTest(大小=len(无效)), self.assertRaises(ValueError):
                校验(无效)

    def test_已归档部分影像在确认掉线时保留且不再取后续文件(self):
        from 星瀚查账 import 批次中断, 下载凭证影像

        class 掉线页面(附件测试页面):
            def 等待辅助(self, 类别, 动作, **参数):
                if 动作 == "下载影像" and 参数["文件ID"] == "乙":
                    self.下载.append("乙")
                    raise 批次中断("当前工作配置断开")
                return super().等待辅助(类别, 动作, **参数)

        浏览 = 掉线页面()
        with TemporaryDirectory() as 目录:
            结果 = 下载凭证影像(浏览, self.附件任务, Path(目录), {})
            self.assertEqual(浏览.下载, ["甲", "乙"])
            self.assertEqual(结果["停批"], "当前工作配置断开")
            self.assertEqual(len(结果["原件清单"]), 2)
            self.assertTrue(Path(结果["原件清单"][0]["文件"]).is_file())

    def test_下载凭证影像归档合并和续跑复用(self):
        import 星瀚查账 as 查账
        下载 = getattr(查账, "下载凭证影像", None)
        self.assertIsNotNone(下载, "缺少凭证影像下载入口")
        任务 = {**self.附件任务, "附件": "影像", "下载原件": True, "合并阅读件": True}
        浏览 = 附件测试页面()
        # 合法 PDF 的注释段用于模拟超过一片的传输，PDF 内部偏移不变。
        PDF = 浏览.文件["丙"]
        浏览.文件["丙"] = PDF.replace(b"startxref", b"%" + b"x" * (512 * 1024) + b"\nstartxref")
        with TemporaryDirectory() as 临时目录:
            根 = Path(临时目录)
            浏览.无影像 = True
            self.assertEqual(下载(浏览, 任务, 根, {})["原件清单"], [])
            self.assertEqual(list(根.iterdir()), [])
            浏览.无影像 = False
            首次 = 下载(浏览, 任务, 根, {})
            首批 = 首次["原件清单"]
            self.assertEqual([项["序号"] for 项 in 首批], [1, 2, 3])
            self.assertTrue(首批[1]["编号"])
            self.assertIn("样本暂未下载", 首批[1]["失败"])
            self.assertIn("失败", 首次["合并阅读件"])
            self.assertEqual(Path(首批[0]["文件"]).name, "样本组织_2026年_第07期_记字00123号_样本账簿_附件01.jpg")
            self.assertEqual(首批[0]["来源主机"], "viewer.example.invalid")
            self.assertEqual(Path(首批[2]["文件"]).read_bytes(), 浏览.文件["丙"])
            self.assertEqual(首批[2]["摘要"], sha256(浏览.文件["丙"]).hexdigest())
            self.assertEqual([首批[0]["页数"], 首批[2]["页数"]], [1, 1])
            进度 = 根 / "星瀚任务清单.jsonl"
            进度.write_text(json.dumps({**首次, "范围": 任务}) + "\n", encoding="utf-8")
            目录 = Path(首批[0]["文件"]).parent
            self.assertEqual(目录, 根 / "样本组织" / "2026年07期_样本账簿_记字00123号")
            _, 历史, _, _ = 查账.加载任务进度(进度, 根, "https://example.invalid/ierp/")
            浏览.失败ID = None
            浏览.页 = "列表"
            浏览.下载.clear()
            重试 = 下载(浏览, 任务, 根, 历史[目录])
            self.assertEqual(浏览.下载, ["乙"])
            self.assertEqual([项["序号"] for 项 in 重试["原件清单"]], [1, 2, 3])
            self.assertEqual(重试["原件清单"][1]["编号"], 首批[1]["编号"])
            self.assertTrue(重试["原件清单"][0]["复用"])
            # 续跑复用的条目同样要带来源主机，交付清单里每份原件都能查到来源。
            self.assertEqual(重试["原件清单"][0]["来源主机"], "viewer.example.invalid")
            合并 = 重试["合并阅读件"]
            合并文件 = Path(合并["文件"])
            self.assertEqual(合并文件.name, "样本组织_2026年_第07期_记字00123号_样本账簿_合并阅读件.pdf")
            self.assertEqual(查账.校验归档PDF(合并文件.read_bytes()), 3)
            self.assertEqual(合并["摘要"], sha256(合并文件.read_bytes()).hexdigest())
            with 进度.open("a", encoding="utf-8") as 文件:
                文件.write(json.dumps({**重试, "范围": 任务}) + "\n")
            _, 历史, _, _ = 查账.加载任务进度(进度, 根, "https://example.invalid/ierp/")
            浏览.下载.clear()
            复用 = 下载(浏览, 任务, 根, 历史[目录])
            self.assertEqual(浏览.下载, [])
            self.assertTrue(复用["合并阅读件"]["复用"])
            for 项 in 复用["原件清单"]:
                self.assertTrue(项["复用"])
            冲突文件 = Path(首批[0]["文件"])
            冲突文件.write_bytes(b"local conflict")
            冲突 = 下载(浏览, 任务, 根, 历史[目录])
            self.assertIn("失败", 冲突["原件清单"][0])
            self.assertIn("失败", 冲突["合并阅读件"])
            self.assertEqual(冲突文件.read_bytes(), b"local conflict")

    def test_复用原归档目录并在新目录生成合并件(self):
        import 星瀚查账 as 查账

        任务 = {**self.附件任务, "附件": "影像", "下载原件": True}
        浏览 = 附件测试页面()
        浏览.失败ID = None
        with TemporaryDirectory() as 临时目录:
            根 = Path(临时目录)
            首次 = 查账.下载凭证影像(浏览, 任务, 根, {})
            旧目录 = 根 / "样本组织" / "2026年7期" / "样本账簿" / "记字00123号"
            新目录 = 根 / "样本组织" / "2026年07期_样本账簿_记字00123号"
            self.assertEqual(Path(首次["原件清单"][0]["文件"]).parent, 新目录)
            旧目录.parent.mkdir(parents=True)
            新目录.rename(旧目录)
            for 项 in 首次["原件清单"]:
                项["文件"] = str(旧目录 / Path(项["文件"]).name)
            进度 = 根 / "星瀚任务清单.jsonl"
            进度.write_text(json.dumps({**首次, "范围": 任务}) + "\n", encoding="utf-8")
            _, 历史, _, _ = 查账.加载任务进度(进度, 根, "https://example.invalid/ierp/")

            浏览.下载.clear()
            任务["合并阅读件"] = True
            结果 = 查账.下载凭证影像(浏览, 任务, 根, 历史[新目录])
            self.assertEqual(浏览.下载, [])
            self.assertTrue(all(项["复用"] for 项 in 结果["原件清单"]))
            合并 = Path(结果["合并阅读件"]["文件"])
            self.assertEqual(合并.parent, 新目录)
            self.assertEqual(查账.校验归档PDF(合并.read_bytes()), 3)

            记录 = 历史[新目录][首次["原件清单"][0]["编号"]]
            越界 = 根 / Path(记录["文件"]).name
            越界.write_bytes(Path(记录["文件"]).read_bytes())
            记录["文件"] = str(越界)
            失败 = 查账.下载凭证影像(浏览, 任务, 根, 历史[新目录])
            self.assertIn("失败", 失败["原件清单"][0])
            self.assertEqual(浏览.下载, [])

    def test_归档回单条目查文件失败时保留序号供续跑(self):
        from 星瀚查账 import 下载归档回单, 记入附件历史
        浏览 = 附件测试页面()
        浏览.失败ID = 1
        with TemporaryDirectory() as 临时目录:
            根, 历史 = Path(临时目录), {}
            首批 = 下载归档回单(浏览, self.附件任务, 根, 历史)["原件清单"]
            self.assertEqual([项.get("序号") for 项 in 首批], [1, 2])
            self.assertTrue(首批[0]["编号"])
            记入附件历史(历史, 首批)
            self.assertIn(首批[0]["编号"], 历史)
            浏览.失败ID = None
            浏览.下载.clear()
            补取 = 下载归档回单(浏览, self.附件任务, 根, 历史)["原件清单"]
            self.assertEqual([项["序号"] for 项 in 补取], [1, 3, 2])
            self.assertEqual(浏览.下载, [1, 3])
            self.assertTrue(补取[2]["复用"])
            self.assertTrue(Path(补取[0]["文件"]).name.endswith("_样本账簿_附件01.pdf"))

    def test_合并阅读件校验不合格时不发布文件(self):
        import 星瀚查账 as 查账
        原归档 = 查账.归档

        def 带损坏结果的归档(*参数, **选项):
            文件 = 原归档(*参数, **选项)
            if 参数[5] == "合并":
                文件.write_bytes(b"%PDF-damaged")
            return 文件

        浏览 = 附件测试页面()
        浏览.失败ID = None
        任务 = {**self.附件任务, "合并阅读件": True}
        with TemporaryDirectory() as 临时目录, patch.object(查账, "归档", side_effect=带损坏结果的归档):
            根 = Path(临时目录)
            结果 = 查账.下载凭证影像(浏览, 任务, 根, {})
            self.assertIn("失败", 结果["合并阅读件"])
            self.assertEqual(list(根.rglob("*合并阅读件.pdf")), [])
            self.assertEqual(len(list(根.rglob("*_附件*"))), 3)

    def test_保存发票票面关闭异常不覆盖原始错误(self):
        from 星瀚查账 import 保存发票票面

        class 发票页面:
            入口 = "https://example.invalid/ierp/"

            def 等待辅助(self, 类别, 动作, **参数):
                if 动作 == "读取发票清单":
                    return {"票号": ["00001", "00002"]}
                if 动作 == "打开票面":
                    if 参数["票号"] == "00002":
                        raise ValueError("打开失败")
                    return {"地址": "https://example.invalid/rpa/free/preview/sample"}
                self.关闭次数 += 1
                raise ValueError("关闭未确认")

        浏览 = 发票页面()
        浏览.关闭次数 = 0
        with TemporaryDirectory() as 临时目录, patch("星瀚查账.读取票面文件", side_effect=ValueError("票面内容不完整")):
            清单 = 保存发票票面(浏览, self.附件任务, Path(临时目录), {})["票面清单"]
        self.assertEqual([项["失败"] for 项 in 清单], ["票面内容不完整", "打开失败"])
        self.assertEqual(浏览.关闭次数, 2)

    def test_报账票面按字节归档多份原件并核对历史摘要(self):
        from 星瀚查账 import 保存发票票面, 校验归档PDF, 记入附件历史

        PDF = 样本PDF().replace(b"startxref", b"%" + b"x" * (256 * 1024) + b"\nstartxref")
        PNG = 样本图片("PNG")

        class 报账发票页面:
            入口 = "https://example.invalid/ierp/"
            文件 = {"00001": [PDF], "00002": [PNG, PDF], "00003": [PNG],
                  "00004": [PDF, b"<html>sample</html>"]}

            def __init__(self):
                self.下载 = []
                self.读取 = []
                self.关闭次数 = 0

            def 等待辅助(self, 类别, 动作, **参数):
                assert 类别 == "发票票面"
                if 动作 == "读取发票清单":
                    return {"完成": True, "模式": "rim", "票号": list(self.文件)}
                if 动作 == "关闭票面":
                    self.关闭次数 += 1
                    return {"完成": True}
                assert 动作 == "下载报账票面", 动作
                号码, 序号 = 参数["票号"], 参数.get("文件序号", 0)
                self.下载.append((号码, 序号))
                self.当前 = self.文件[号码][序号]
                return {"完成": True, "大小": len(self.当前), "数量": len(self.文件[号码]),
                        "类型": "application/octet-stream"}

            def 辅助动作(self, 类别, 动作, *, 起点, 块大小=256 * 1024):
                assert (类别, 动作) == ("发票票面", "读取票面文件")
                self.读取.append((self.下载[-1], 起点))
                return {"内容": b64encode(self.当前[起点:起点 + 块大小]).decode()}

        浏览 = 报账发票页面()
        任务 = {**self.附件任务, "附件": "发票", "保存票面": True}
        历史 = {}
        with TemporaryDirectory() as 临时目录:
            根 = Path(临时目录)
            with self.assertRaisesRegex(ValueError, "本次凭证的发票清单中没有该票号"):
                保存发票票面(浏览, {**任务, "发票号": "1"}, 根, 历史)
            self.assertEqual(浏览.下载, [])
            只取一张 = {**任务, "发票号": "00001"}
            首次, = 保存发票票面(浏览, 只取一张, 根, 历史)["票面清单"]
            self.assertEqual(浏览.下载, [("00001", 0)])
            self.assertEqual(浏览.读取, [(('00001', 0), 0), (('00001', 0), 256 * 1024)])
            文件 = Path(首次["文件"])
            self.assertEqual(文件.read_bytes(), PDF)
            self.assertEqual((首次["来源"], 首次["页数"], 首次["摘要"]), ("报账发票 PDF", 1, sha256(PDF).hexdigest()))
            self.assertEqual(首次["来源主机"], "example.invalid")
            记入附件历史(历史, [首次])
            复用, 多份, 单图, 无效 = 保存发票票面(浏览, 任务, 根, 历史)["票面清单"]
            self.assertTrue(复用["复用"])
            self.assertEqual(浏览.下载, [("00001", 0), ("00002", 0), ("00002", 1), ("00003", 0),
                                      ("00004", 0), ("00004", 1)])
            self.assertEqual(浏览.关闭次数, 4)
            for 项, 页数 in ((多份, 2), (单图, 1)):
                合成 = Path(项["文件"])
                self.assertTrue(合成.name.endswith(f"_样本账簿_发票票面_{项['发票号']}.pdf"))
                内容 = 合成.read_bytes()
                self.assertEqual((项["来源"], 项["页数"], 项["摘要"]), ("报账发票合成 PDF", 页数, sha256(内容).hexdigest()))
                self.assertEqual(校验归档PDF(内容), 页数)
            self.assertIn("不是可读的 PDF 或图片", 无效["失败"])
            self.assertEqual(list(根.rglob("*_00004.pdf")), [])
            文件.write_bytes(b"modified sample")
            损坏, = 保存发票票面(浏览, 只取一张, 根, 历史)["票面清单"]
            self.assertIn("不再与清单一致", 损坏["失败"])
            self.assertEqual(文件.read_bytes(), b"modified sample")

    def test_网页票面清单记录来源主机(self):
        from 星瀚查账 import 保存发票票面

        class 网页票面页面:
            入口 = "https://example.invalid/ierp/"

            def 等待辅助(self, 类别, 动作, **参数):
                assert 类别 == "发票票面"
                if 动作 == "读取发票清单":
                    return {"完成": True, "票号": ["00001"]}
                if 动作 == "打开票面":
                    return {"完成": True, "地址": "https://viewer.example.invalid/rpa/free/preview/sample"}
                assert 动作 == "关闭票面"
                return {"完成": True}

        任务 = {**self.附件任务, "附件": "发票", "保存票面": True}
        with TemporaryDirectory() as 临时目录, TemporaryDirectory() as 源目录:
            源 = Path(源目录) / "网页票面.pdf"
            源.write_bytes(样本PDF())
            with patch("星瀚查账.读取票面文件", return_value=源):
                项, = 保存发票票面(网页票面页面(), 任务, Path(临时目录), {})["票面清单"]
        self.assertEqual((项["来源"], 项["来源主机"], 项["页数"]), ("网页票面 PDF", "viewer.example.invalid", 1))

    def test_影像查看页空文件组按来源区分业务回报与失败(self):
        import 星瀚查账 as 查账

        class 空影像页面(附件测试页面):
            明确 = False

            def 等待辅助(self, 类别, 动作, **参数):
                if 动作 == "列影像文件":
                    return {"文件": [], "明确无影像": self.明确}
                return super().等待辅助(类别, 动作, **参数)

        任务 = {**self.附件任务, "附件": "影像", "下载原件": True, "合并阅读件": True}
        with TemporaryDirectory() as 目录:
            页面 = 空影像页面()
            页面.明确 = True
            结果 = 查账.下载凭证影像(页面, 任务, Path(目录), {})
            self.assertEqual(结果, {"专用结果": "当前凭证无影像", "原件清单": []})
            页面.明确 = False
            页面.页 = "列表"
            结果 = 查账.下载凭证影像(页面, 任务, Path(目录), {})
            self.assertEqual(结果["专用结果"], "影像查看页未确认无影像且没有可下载文件")
            self.assertEqual(len(结果["原件清单"]), 1)
            self.assertIn("失败", 结果["原件清单"][0])
            self.assertEqual(list(Path(目录).iterdir()), [])

    def test_轻分析工作簿校验支持非科目维度并拒绝空表(self):
        import 星瀚查账
        校验 = getattr(星瀚查账, "校验轻分析工作簿", None)
        self.assertIsNotNone(校验, "缺少轻分析工作簿校验")

        def 核对(内容):
            结果 = 校验(内容)
            return 结果["total"], 结果["列数"], 结果["行数待核"]

        数据 = 样本工作簿(("核算组织", "客户", "金额"), ("组织甲", "客户甲", 1), ("组织甲", "客户乙", 2))
        self.assertEqual(核对(数据), (2, 3, False))
        self.assertEqual(校验(数据)["行数依据"], "文件自算，未与页面总数交叉核对")
        带题名 = 样本工作簿(("样本报表",), ("客户", "金额"), ("客户甲", 1))
        self.assertEqual(核对(带题名), (1, 2, False))
        # 范围元数据只写 A1 的原生文件仍含完整正文，须按实际使用的单元格读取。
        self.assertEqual(核对(范围元数据为A1(带题名)), (1, 2, False))
        self.assertEqual(核对(范围元数据为A1(数据)), (2, 3, False))
        # 前导空列照原表计入工作表宽度，多列表格仍按首个多值行取表头。
        前导空列 = 样本工作簿((None, "客户", "金额"), (None, "客户甲", 1), (None, "客户乙", 2))
        self.assertEqual(核对(前导空列), (2, 3, False))
        # 单有效列（含前导空列）按单列表格处理，不再因反复剔除题名而越界。
        单列 = 样本工作簿((None, "一列标题"), (None, "一列值"))
        self.assertEqual(核对(单列), (1, 2, False))
        self.assertEqual(核对(范围元数据为A1(单列)), (1, 2, False))
        # 三种会算错的版式必须标注待核，行数与改动前一致，证明没有改算法。
        self.assertEqual(核对(样本工作簿(("客户", "金额"), ("客户甲", 1), ("客户乙", 2), ("筛选：组织甲",))), (3, 2, True))
        self.assertEqual(核对(样本工作簿(("客户", "金额"), ("本期", "累计"), ("客户甲", 1), ("客户乙", 2))), (3, 2, True))
        self.assertEqual(核对(样本工作簿(("客户",), ("客户甲", 1), ("客户乙", 2))), (1, 2, True))
        # 首个数据行只是缺数字单元格时不是多层表头，不得误报。
        self.assertEqual(核对(样本工作簿(("客户", "金额"), ("客户甲", None), ("客户乙", 2))), (2, 2, False))
        for 无效 in (数据[:100], 样本工作簿(("客户",)), 样本工作簿(("客户",), (None,)),
                   样本工作簿((None,), (None,)), 样本工作簿((1, 2), (3, 4))):
            with self.subTest(大小=len(无效)), self.assertRaises(ValueError):
                校验(无效)
        # 标题后缺正文要给出明确的错误，而不是越界。
        with self.assertRaisesRegex(ValueError, "只有表头，没有数据行"):
            校验(样本工作簿((None, "一列标题"), (None, None)))

    def test_导出轻分析只归档本次确认地址对应的文件(self):
        from 星瀚查账 import 导出轻分析

        class 导出页面:
            页 = "样本标签"

            def __init__(self, 地址, 记录, **覆盖):
                self.地址, self.记录, self.覆盖, self.等待下载 = 地址, 记录, 覆盖, []

            def 页面(self, 动作, **参数):
                if 动作 == "轻分析证据":
                    return {"完成": True, "地址": self.地址, "文件名": "报告.xlsx"}
                return {"完成": True}

            def 等待(self, 动作, **参数):
                return {"完成": True}

            def 浏览器(self, *参数, 超时=35):
                self.等待下载.append((参数, 超时))
                return {"filename": self.记录, "url": self.地址, "state": "complete",
                        "downloaded": True, **self.覆盖}

        地址 = "blob:https://example.invalid/本次唯一blob"
        成果 = 样本工作簿(("客户", "金额"), ("客户甲", 1), ("客户乙", 2))
        旧内容 = 样本工作簿(("旧任务", "金额"), ("旧任务", 1))
        with TemporaryDirectory() as 临时目录:
            根 = Path(临时目录)
            甲, 乙 = 根 / "甲目录", 根 / "乙目录"
            甲.mkdir()
            乙.mkdir()
            本次, 旧文件 = 甲 / "报告.xlsx", 乙 / "报告.xlsx"
            本次.write_bytes(成果)
            旧文件.write_bytes(旧内容)

            # 下载记录指向甲目录的绝对路径；默认目录乙有同名旧表，仍只读甲目录那一个。
            浏览 = 导出页面(地址, str(本次))
            结果 = 导出轻分析(浏览, {})
            self.assertEqual(结果["文件内容"], 成果)
            self.assertEqual((结果["total"], 结果["列数"], 结果["行数待核"]), (2, 2, False))
            self.assertEqual(旧文件.read_bytes(), 旧内容)
            self.assertEqual(浏览.等待下载,
                             [(("wait", "download", 地址, "--tab", "样本标签", "--timeout", "30000"), 40)])

            for 说明, 记录, 覆盖 in (
                ("相对路径", "报告.xlsx", {}),
                ("空值", "", {}),
                ("非 xlsx", str(甲 / "报告.csv"), {}),
                ("地址不符", str(本次), {"url": "blob:https://example.invalid/别的任务"}),
                ("未完成", str(本次), {"downloaded": False}),
                ("状态未完成", str(本次), {"state": "in_progress"}),
            ):
                with self.subTest(说明=说明), self.assertRaisesRegex(ValueError, "下载记录与本次导出的地址不符"):
                    导出轻分析(导出页面(地址, 记录, **覆盖), {})

            class 无证据(导出页面):
                def 页面(self, 动作, **参数):
                    return {"完成": True}

            with patch("星瀚查账.monotonic", side_effect=[0, 100]), \
                 self.assertRaisesRegex(ValueError, "没有暴露可核对的下载地址"):
                导出轻分析(无证据(地址, str(本次)), {})

            class 固定地址(导出页面):
                def 页面(self, 动作, **参数):
                    if 动作 == "轻分析证据":
                        return {"完成": True, "地址": "https://example.invalid/qing/export.do?token=固定地址"}
                    return {"完成": True}

            with patch("星瀚查账.monotonic", side_effect=[0, 100]), \
                 self.assertRaisesRegex(ValueError, "没有暴露可核对的下载地址"):
                导出轻分析(固定地址(地址, str(本次)), {})

    def test_导出轻分析等待本次下载写完再校验(self):
        from 星瀚查账 import 导出轻分析

        地址 = "blob:https://example.invalid/本次唯一blob"
        成果 = 样本工作簿(("客户", "金额"), ("客户甲", 1), ("客户乙", 2))
        with TemporaryDirectory() as 临时目录:
            文件 = Path(临时目录) / "报告.xlsx"
            文件.write_bytes(b"PK\x03\x04partial-not-finished")
            次数 = 0

            def 下载落盘(_):
                nonlocal 次数
                次数 += 1
                文件.write_bytes(成果)

            class 导出页面:
                页 = "样本标签"

                def 页面(self, 动作, **参数):
                    if 动作 == "轻分析证据":
                        return {"完成": True, "地址": 地址, "文件名": "报告.xlsx"}
                    return {"完成": True}

                def 等待(self, 动作, **参数):
                    return {"完成": True}

                def 浏览器(self, *参数, 超时=35):
                    return {"filename": str(文件), "url": 地址, "state": "complete", "downloaded": True}

            with patch("星瀚查账.sleep", side_effect=下载落盘):
                结果 = 导出轻分析(导出页面(), {})
            self.assertEqual((结果["total"], 结果["列数"], 结果["行数待核"]), (2, 2, False))
            self.assertEqual(次数, 1)

    def test_轻分析确认后回读本次导出的精确地址(self):
        self.运行前端测试(r"""
const 动作 = 加载('星瀚后台取数');
location = new URL('https://example.invalid/ierp/index.html?formId=gl_rpt_accbalance_qing');
const 参数 = {标识: 'gl_rpt_accbalance_qing', 类别: '分析', 任务: {组织: '样本组织', 期间: '2026年11期'}};
const 监听 = {};
const 确定 = 节点('确定');
const doc = {
    body: {innerText: '导出为Excel'},
    querySelector: s => s === '.sa-exhibition-table [ktableuimark]' ? {} : null,
    querySelectorAll: s => s === '.sa-ctrl-button' ? [确定] : [],
    addEventListener: (类型, 回调) => { 监听[类型] = 回调; },
    removeEventListener: () => {},
};
let 序号 = 0;
const 原创建 = () => 'blob:https://example.invalid/本次唯一blob' + (++序号);
const 点击 = [];
const 原点击 = function () { 点击.push(this); };
const win = {
    getComputedStyle: () => ({visibility: 'visible'}),
    URL: {createObjectURL: 原创建},
    HTMLAnchorElement: {prototype: {click: 原点击}},
    setTimeout: () => 1,
    clearTimeout: () => {},
};
const 造锚 = (href, 名) => ({href, getAttribute: k => k === 'download' ? 名 : href});
let 本次 = () => {};
win.jQuery = Object.assign(function () {}, {_data: (节点, 名) => 名 === 'events' ?
    {click: [{handler() { 本次(); }}]} : undefined});
const frame = {src: 'https://example.invalid/qing/qingControlEntrance.do', contentDocument: doc, contentWindow: win};
document = {querySelectorAll: s => s === 'iframe' ? [frame] : []};

// 典型路径：本次确认后生成 Blob，动态创建未挂入 DOM 的锚点并 click。
assert.equal(动作({...参数, 动作: '轻分析证据'}), null);
本次 = () => {
    const 地址 = win.URL.createObjectURL({name: '报告.xlsx'});
    win.HTMLAnchorElement.prototype.click.call(造锚(地址, '报告.xlsx'));
};
assert.deepEqual(动作({...参数, 动作: '轻分析确认'}), {完成: true});
assert.deepEqual(动作({...参数, 动作: '轻分析证据'}),
    {完成: true, 地址: 'blob:https://example.invalid/本次唯一blob1', 文件名: '报告.xlsx'});
assert.equal(点击.length, 1);
// 取到本次证据即释放钩子，原方法复原，且不留旧证据。
assert.equal(win.URL.createObjectURL, 原创建);
assert.equal(win.HTMLAnchorElement.prototype.click, 原点击);
assert.equal(动作({...参数, 动作: '轻分析证据'}), null);

// 无本次证据：只有固定地址的表单或窗口地址不能证明是本次导出。
本次 = () => { 监听.click({target: 造锚('https://example.invalid/qing/export.do?token=固定地址', '报告.xlsx')}); };
assert.deepEqual(动作({...参数, 动作: '轻分析确认'}), {完成: true});
assert.equal(动作({...参数, 动作: '轻分析证据'}), null);

// 旧证据：确认之前生成的 Blob 地址不能算本次。
const 旧地址 = 原创建();
本次 = () => { win.HTMLAnchorElement.prototype.click.call(造锚(旧地址, '报告.xlsx')); };
assert.deepEqual(动作({...参数, 动作: '轻分析确认'}), {完成: true});
assert.equal(动作({...参数, 动作: '轻分析证据'}), null);

// 锚点读取失败时原点击照常执行，不改变浏览器原方法的行为。
const 之前 = 点击.length;
本次 = () => { win.HTMLAnchorElement.prototype.click.call({get href() { throw new Error('样本读取失败'); }}); };
assert.deepEqual(动作({...参数, 动作: '轻分析确认'}), {完成: true});
assert.equal(点击.length, 之前 + 1);

// 本次出现两个被锚点触发的 Blob 时无法唯一归属。
本次 = () => {
    const 甲 = win.URL.createObjectURL({}), 乙 = win.URL.createObjectURL({});
    win.HTMLAnchorElement.prototype.click.call(造锚(甲, '甲.xlsx'));
    win.HTMLAnchorElement.prototype.click.call(造锚(乙, '乙.xlsx'));
};
assert.deepEqual(动作({...参数, 动作: '轻分析确认'}), {完成: true});
assert.equal(动作({...参数, 动作: '轻分析证据'}), null);
""")

    def test_现流明细结果含其他期间时给出单期限制错误(self):
        self.运行前端测试(r"""
const 动作 = 加载('星瀚后台取数');
location = new URL('https://example.invalid/ierp/index.html?formId=gl_cashflowlist');
const 任务 = {组织: '样本组织', 账簿: '样本账簿', 期间: '2026年11期'};
const 取数 = (行组) => ({列: {org_name: 0, period_name: 1, booktype_name: 2, rk: 3},
    分段: new Map([[1, 行组]]), 应有: 行组.length});
document = {querySelectorAll: () => []};
window.__星瀚取数 = 取数([['样本组织', '2026年11期', '样本账簿', 'k1']]);
const 正常 = 动作({动作: '结果', 标识: 'gl_cashflowlist', 类别: '列表', 任务});
assert.equal(正常.错误, undefined);
assert.equal(正常.total, 1);
window.__星瀚取数 = 取数([['样本组织', '2026年11期', '样本账簿', 'k1'], ['样本组织', '2026年12期', '样本账簿', 'k2']]);
const 跨期 = 动作({动作: '结果', 标识: 'gl_cashflowlist', 类别: '列表', 任务});
assert.match(跨期.错误 || '', /只能核对一个会计期间.*拆分任务/);
""")

    def test_前端辅助脚本均存在且语法有效(self):
        必备 = {"星瀚页面接口.js", "星瀚后台取数.js", "星瀚归档原件.js", "星瀚发票票面.js", "星瀚凭证影像.js"}
        脚本 = {文件.name: 文件 for 文件 in 脚本目录.glob("*.js")}
        self.assertFalse(必备 - 脚本.keys(), f"缺少脚本：{必备 - 脚本.keys()}")
        for 名称, 文件 in 脚本.items():
            with self.subTest(名称=名称):
                r = run([Node, "--check"], input="(" + 文件.read_text(encoding="utf-8") + ")",
                        capture_output=True, encoding="utf-8", timeout=10)
                self.assertEqual(r.returncode, 0, r.stderr)

    def test_技能文档写明后台验证及对话汇报(self):
        文档 = (脚本目录.parent / "SKILL.md").read_text(encoding="utf-8-sig")
        后台段 = 文档.split("## 助手先准备 OpenCLI 和浏览器", 1)[1].split("## 从首页进入总账", 1)[0]
        for 约束 in ("OPENCLI_WINDOW=background", "--window background", "强制三验",
                     "10 张凭证", "5 分钟", "任务对话", "本次自建标签", "验证码", "hidden"):
            with self.subTest(约束=约束):
                self.assertIn(约束, 后台段)
        self.assertNotIn("--headless", 后台段)
        self.assertNotIn("--start-minimized", 后台段)
        self.assertNotIn("windows.remove", 后台段)

    def test_各前端等待过渡页且立即拒绝登录页或错表单(self):
        self.运行前端测试(r"""
const 准备 = 加载('星瀚后台取数');
const 调用组 = [
    () => 加载('星瀚归档原件')('列回单', {}),
    () => 加载('星瀚发票票面')('下载票面', {地址: 'https://example.invalid/rpa/free/preview/sample'}),
    () => 加载('星瀚凭证影像')('列影像文件', {地址: 'https://example.invalid/imgsys-web/third/imgapprove/?userKey=sample'}),
];
const 读取 = async (href, 未就绪) => {
    location = href ? new URL(href) : {href};
    const 结果 = 准备({动作: '准备', 标识: 'gl_voucher'});
    assert.equal(结果.未就绪, 未就绪, href);
    if (!未就绪) assert.match(结果.错误, /后台页面身份不符/);
    for (const 调用 of 调用组) {
        const 结果 = await 调用();
        if (未就绪) assert.equal(结果, null, href);
        else assert.match(结果?.错误 || '', /后台页面身份不符/, href);
    }
};
for (const href of ['about:blank', 'chrome-extension://sample/idle.html?mode=background#sample',
    'edge://newtab/', 'chrome://newtab/', '']) await 读取(href, true);
for (const href of ['https://example.invalid/uc/login', 'https://example.invalid/ierp/index.html?formId=wrong',
    'https://example.invalid/idle.html', 'chrome-extension://sample/idle.html-other']) await 读取(href, false);
""")

    def test_页面接口不缓存过渡页且跳转后重新安装(self):
        from 星瀚查账 import 会话

        with patch("星瀚查账.启动命令", return_value=[]):
            浏览 = 会话("https://example.invalid/ierp/", None)
        浏览.页 = "tab-sample"
        表达式 = []

        def 执行注入(动作, 选项, 标签, 代码):
            self.assertEqual((动作, 选项, 标签), ("eval", "--tab", "tab-sample"))
            表达式.append(代码)
            前置 = f"const window = {{}}, location = {{href: {json.dumps(地址)}}};\n"
            脚本 = 前置 + f"console.log(JSON.stringify([{代码}, typeof window.__星瀚页面接口]));"
            进程 = run([Node, "-"], input=脚本, capture_output=True, encoding="utf-8", timeout=10)
            self.assertEqual(进程.returncode, 0, 进程.stderr)
            返回, 类型 = json.loads(进程.stdout)
            self.assertEqual(类型, "object")
            return 返回

        with patch.object(浏览, "浏览器", side_effect=执行注入):
            for 地址 in ("about:blank", "chrome-extension://sample/idle.html#sample",
                       "edge://newtab/", "chrome://newtab/", ""):
                浏览.页面接口()
                self.assertIsNone(浏览.接口页, 地址)
            地址 = "https://example.invalid/ierp/index.html?billFormId=gl_voucher"
            浏览.页面接口()
            self.assertEqual(浏览.接口页, "tab-sample")
            浏览.页面接口()
        self.assertEqual(len(表达式), 6)

    def test_归档回单下载重试与PDF字节兜底(self):
        self.运行前端测试(r"""
const 动作 = 加载('星瀚归档原件');
location = new URL('https://example.invalid/ierp/?formId=eafc_voucher_details&eafcdetailviewId=sample');
const 地址 = '/ierp/attachment/download.do?path=%2Fsample';
window.__星瀚归档原件 = {树: [], 文件: [{fileName: '样本.pdf', downloadUrl: 地址}]};
const PDF = '%PDF-1.4\n样本';
const 附件头 = {'content-disposition': 'attachment; filename=sample.pdf'};
const HTML头 = {'content-type': 'text/html'};
for (const [响应组, 错误, 内容] of [
    [[new Response('异常', {status: 500}), new Response('附件字节', {headers: 附件头})], null, '附件字节'],
    [[new DOMException('超时', 'TimeoutError'), new Response(PDF)], null, PDF],
    [[new Response('', {headers: 附件头}), new Response(PDF, {status: 206}), new Response(PDF)], null, PDF],
    [Array.from({length: 3}, () => new Response('<html>样本</html>', {headers: HTML头})), /HTTP 200.*text\/html/],
    [Array.from({length: 3}, () => new Response('异常', {status: 503, headers: HTML头})), /HTTP 503.*text\/html/],
    [Array.from({length: 3}, () => new DOMException('超时', 'TimeoutError')), /超时/],
]) {
    let 次数 = 0;
    global.fetch = async (url, 配置) => {
        assert.equal(url, new URL(地址, location.href).href);
        assert.equal(配置.credentials, 'same-origin');
        assert.equal(配置.redirect, 'error');
        const 响应 = 响应组[次数++];
        if (响应 instanceof Error) throw 响应;
        return 响应;
    };
    const 结果 = await 动作('下载回单', {序号: 0, 重试间隔: [0, 0]});
    assert.equal(次数, 响应组.length, JSON.stringify(结果));
    const 读取 = await 动作('读取原件', {起点: 0});
    if (错误) {
        assert.match(结果.错误, 错误);
        assert.match(读取.错误, /尚未下载/);
    } else {
        assert.deepEqual(结果, {完成: true, 大小: Buffer.byteLength(内容)});
        assert.equal(Buffer.from(读取.内容, 'base64').toString(), 内容);
    }
}
window.__星瀚归档原件.文件[0].downloadUrl = 'https://other.invalid' + 地址;
global.fetch = async () => assert.fail('跨源链接不能发送请求');
assert.match((await 动作('下载回单', {序号: 0})).错误, /同站/);
""")

    def test_回单树隐藏态精确展开并读取对应文件(self):
        self.运行前端测试(r"""
const 动作 = 加载('星瀚归档原件');
location = new URL('https://example.invalid/ierp/?formId=eafc_voucher_details&eafcdetailviewId=sample');
window.__星瀚页面接口 = 加载('星瀚页面接口')();
const 组名 = '凭证-回单 (1)', 名称 = '样本回单', 编号 = 'sample';
const 接口 = ac => '/ierp/form/batchInvokeAction.do?f=eafc_voucher_details&ac=' + ac;
let 请求, 展开 = false;
const 刷新 = 节点('刷新', {getAttribute: () => 'refresh', __reactFiberSample: {memoizedProps: {model: {key: 'refresh'},
    onClick() { 请求 = fetch(接口('refresh')); }}}});
const 箭头 = 节点('', {__reactPropsSample: {onClick() { 展开 = true; }}});
const 文本 = (名称, 属性) => 节点(名称, {getClientRects: () => [], ...属性});
const 分组 = 文本(组名, {closest: () => ({querySelector: () => 箭头})});
const 条目 = 文本(名称, {__reactFiberSample: {memoizedProps: {nodeid: 编号, onExpand() {},
    onClick() { 请求 = fetch(接口('treeNodeClick')); }}}});
const 无效组件 = {nodeid: 'wrong', onExpand() {}, onClick() { assert.fail('点到了无效节点'); }};
const 干扰项 = [
    文本(名称, {style: {display: 'none'}, __reactPropsSample: 无效组件}),
    文本(名称, {style: {visibility: 'hidden'}, __reactPropsSample: 无效组件}),
    文本(名称 + '后缀', {__reactPropsSample: 无效组件}),
];
global.getComputedStyle = e => ({display: 'block', visibility: 'visible', ...e.style});
document = {visibilityState: 'visible', querySelectorAll: s => {
    if (s === '.kd-cq-toolbar-item') return [刷新];
    assert.equal(s, '.kd-cq-tree-treenode-text');
    return 展开 ? [分组, ...干扰项, 条目] : [分组, ...干扰项];
}};
global.fetch = async url => new Response(JSON.stringify(url === 接口('refresh') ?
    {key: 'eafc_treeviewap', args: [[{text: 组名, children: [{text: 名称, data: {pkId: 编号}}]}]]} :
    [{fileName: '样本.pdf', downloadUrl: '/ierp/attachment/download.do?path=%2Fsample'}]));
assert.equal(await 动作('列回单', {}), null);
await 请求;
assert.deepEqual(await 动作('列回单', {}), {完成: true, 条目: [{编号, 名称, 分组: 组名}]});
assert.equal(await 动作('查回单文件', {编号}), null);
assert.equal(展开, false);
document.visibilityState = 'hidden';
assert.equal(await 动作('查回单文件', {编号}), null);
assert.equal(展开, true);
assert.equal(await 动作('查回单文件', {编号}), null);
await 请求;
assert.deepEqual(await 动作('查回单文件', {编号}), {完成: true, 文件: [{序号: 0, 原名: '样本.pdf'}]});
""")

    def test_等待超时遇到hidden追加窗口提示(self):
        from 星瀚查账 import 会话

        with patch("星瀚查账.启动命令", return_value=[]):
            浏览 = 会话("https://example.invalid/ierp/", None)
        浏览.页 = "tab-sample"
        for 等待, 动作, 基本文案 in [
            (浏览.等待, ("准备",), "网页没有确认完成「准备」"),
            (浏览.等待辅助, ("归档原件", "查回单文件"), "金蝶归档原件页面未确认完成「查回单文件」"),
        ]:
            for 状态 in ("hidden", "visible", OSError("样本断开"), ValueError("样本超时"), RuntimeError("样本探测异常")):
                with self.subTest(动作=动作, 状态=状态):
                    def 探测(*参数, 超时):
                        self.assertEqual(参数, ("eval", "--tab", "tab-sample", "document.visibilityState"))
                        self.assertEqual(超时, 5)
                        if isinstance(状态, Exception):
                            raise 状态
                        return 状态

                    with patch("星瀚查账.monotonic", side_effect=[0, 200]), \
                         patch.object(浏览, "浏览器", side_effect=探测) as 只读探测:
                        with self.assertRaisesRegex(ValueError, 基本文案) as 错误:
                            等待(*动作)
                    if 状态 == "hidden":
                        self.assertRegex(str(错误.exception), "最小化或被完全遮挡.*OpenCLI 后台窗口")
                    else:
                        self.assertEqual(str(错误.exception), 基本文案)
                    self.assertEqual(只读探测.call_count, 1)

    def test_回单下载主控给三次请求留足时间(self):
        from 星瀚查账 import 会话

        with patch("星瀚查账.启动命令", return_value=[]):
            浏览 = 会话("https://example.invalid/ierp/", None)

        def 模拟三次请求(类别, 动作, *, 超时, 序号):
            self.assertEqual((类别, 动作, 序号), ("归档原件", "下载回单", 0))
            if 超时 <= 3 * 25 + 1.3:
                raise ValueError("未等完三次下载请求")
            return {"完成": True, "大小": 12}

        with patch.object(浏览, "辅助动作", side_effect=模拟三次请求):
            self.assertEqual(浏览.等待归档("下载回单", 序号=0)["大小"], 12)

    def test_影像与回单等待不超出剩余预算(self):
        from 星瀚查账 import 会话

        with patch("星瀚查账.启动命令", return_value=[]):
            浏览 = 会话("https://example.invalid/ierp/", None)
        超时组 = []

        def 记录超时(类别, 动作, *, 超时, **参数):
            超时组.append(超时)
            return {"完成": True, "大小": 1}

        with patch.object(浏览, "辅助动作", side_effect=记录超时), \
             patch("星瀚查账.monotonic", side_effect=[0, 95]):
            self.assertEqual(浏览.等待辅助("凭证影像", "下载影像", 超时=90, 文件ID="甲")["大小"], 1)
        self.assertEqual(超时组, [5])

    def test_单任务关标签失败仍保留已登记成果并以非零退出(self):
        from contextlib import redirect_stderr
        from io import StringIO
        from subprocess import CompletedProcess
        from 星瀚查账 import main, 功能

        def 子进程(命令, **参数):
            if 命令[-3:-1] == ["tab", "new"]:
                数据 = {"ok": True, "data": {"page": "样本自建页"}}
            elif 命令[-3:-1] == ["tab", "close"] or 命令[-1] == "close":
                数据 = {"ok": False, "error": {"code": "样本关闭失败"}}
            else:
                数据 = {"ok": True, "data": None}
            return CompletedProcess(命令, 0, json.dumps(数据), "")

        日志 = StringIO()
        with TemporaryDirectory() as 目录:
            路径 = Path(目录)
            清单 = 路径 / "单笔任务.json"
            清单.write_text(json.dumps([{"功能": "科目余额表", "组织": "样本甲", "期间": "1999年3期"}],
                                        ensure_ascii=False), encoding="utf-8")
            参数 = ["星瀚查账.py", "--入口", "https://example.invalid/ierp/", "--配置", "样本配置",
                  "--任务", str(清单), "--输出目录", 目录]
            with (patch.object(sys, "argv", 参数), patch.object(sys, "stdout"), redirect_stderr(日志),
                  patch("星瀚查账.启动命令", return_value=["样本OpenCLI"]), patch("星瀚查账.run", side_effect=子进程),
                  patch("星瀚查账.执行一项", side_effect=lambda 浏览, 任务, *参数: (
                      浏览.打开(*功能[任务["功能"]]), {"专用结果": "样本业务完成"})[1])):
                状态 = main()
            记录 = [json.loads(行) for 行 in (路径 / "星瀚任务清单.jsonl").read_text(encoding="utf-8").splitlines()]
        self.assertEqual(状态, 1)
        self.assertEqual([项["结果"] for 项 in 记录 if "补充" not in 项], ["样本业务完成"])
        self.assertIn("未确认关闭", 日志.getvalue())
        # 停批原因必须写进清单，换助手接续时才能看到上次为什么停。
        self.assertTrue(any("标签未确认关闭" in 项.get("停批", "") for 项 in 记录))

    def test_凭证影像入口按响应识别并移除弹窗(self):
        self.运行前端测试(r"""
const 动作 = 加载('星瀚凭证影像');
location = new URL('https://example.invalid/ierp/index.html?formId=bos_list&billFormId=gl_voucher');
const 地址 = 'https://viewer.example.invalid/imgsys-web/third/imgapprove/?userKey=sample';
const 请求 = '/ierp/form/invokeAction.do?f=gl_voucher&ac=imagereview';
const 其他 = {a: 'showMessage', p: '样本提示'};
for (const [响应, 预期] of [
    [{批次: [{a: 'openUrl', p: {url: 地址}}, 其他]}, {完成: true, 地址}],
    [{消息: '当前凭证无影像'}, {完成: true, 无影像: true}],
    [{消息: '无访问权限'}, /无权|权限/],
    [{批次: [{a: 'openUrl', p: {url: 地址.replace('sample', '')}}]}, /地址/],
]) {
    delete window.__星瀚影像链接;
    const 原请求 = async () => new Response(JSON.stringify(响应));
    global.fetch = 原请求;
    let 页面收到;
    let 已查询;
    const 工具 = {dropDownItems: [{key: 'imagereview', title: '查看影像', opk: 'sample'}],
        model: {key: 'viewinvoice'}, onClick() {}, onDropDownClick(键) {
            assert.equal(键, 'imagereview');
            已查询 = fetch(请求).then(r => r.json()).then(r => { 页面收到 = r; });
        }};
    const 节点 = {getClientRects: () => [1], innerText: '查看发票', getAttribute: () => 'viewinvoice',
        __reactFiberSample: {memoizedProps: 工具}};
    document = {querySelectorAll: () => [节点]};
    window.__星瀚页面接口 = 加载('星瀚页面接口')();
    assert.equal(await 动作('查影像链接', {}), null);
    await 已查询;
    const 结果 = await 动作('查影像链接', {});
    if (预期 instanceof RegExp) assert.match(结果.错误, 预期);
    else assert.deepEqual(结果, 预期);
    if (预期.地址) assert.deepEqual(页面收到, {批次: [其他]});
    if (响应.批次) assert.equal(页面收到.批次.some(项 => 项.a === 'openUrl'), false);
    assert.equal(fetch, 原请求);
}
""")

    def test_凭证影像核对清单并分片读取真实响应字节(self):
        self.运行前端测试(r"""
const 动作 = 加载('星瀚凭证影像');
const 地址 = 'https://viewer.example.invalid/imgsys-web/third/imgapprove?userKey=sample%2Bkey';
location = new URL(地址);
const 影像 = {fid: 9, fscanFileId: 'sample & file', originalFileName: '样本.jpg', extName: 'jpg'};
const 附件 = {fileId: 'pdf', ffileName: '样本.pdf'};
const Fiber = {memoizedProps: {platDataList: [影像, 附件]}};
const 根 = {__reactContainerSample: {stateNode: {current: {child: {sibling: Fiber}}}}};
document = {querySelector: () => 根, readyState: 'complete', body: {innerText: ''}};
assert.match((await 动作('列影像文件', {地址: 地址.replace('sample', 'other')})).错误, /不符|不一致/);
        assert.deepEqual(await 动作('列影像文件', {地址}), {完成: true, 明确无影像: false, 文件: [
            {标识: '9', 文件ID: 'sample & file', 原名: '样本.jpg', 类型: 'jpg'},
            {标识: '1', 文件ID: 'pdf', 原名: '样本.pdf', 类型: ''},
        ]});
const 内容 = Buffer.alloc(512 * 1024 + 17, 157);
global.fetch = async (链接, 选项) => {
    const u = new URL(链接);
    assert.equal(u.origin, location.origin);
    assert.equal(u.pathname, '/imgsys-web/api/imgsys/bill/mongoDB/viewFile');
    assert.equal(u.searchParams.get('fileId'), 影像.fscanFileId);
    assert.equal(u.searchParams.get('userKey'), 'sample+key');
    assert.equal(选项.credentials, 'same-origin');
    assert.equal(选项.redirect, 'error');
    assert.ok(选项.signal instanceof AbortSignal);
    return new Response(内容, {headers: {'content-type': 'text/html'}});
};
assert.match((await 动作('下载影像', {文件ID: '其他文件'})).错误, /清单/);
assert.deepEqual(await 动作('下载影像', {文件ID: 影像.fscanFileId}), {完成: true, 大小: 内容.length});
const 第一 = await 动作('读取影像分片', {起点: 0});
const 第二 = await 动作('读取影像分片', {起点: 512 * 1024});
assert.equal(Buffer.from(第一.内容, 'base64').length, 512 * 1024);
assert.deepEqual(Buffer.concat([第一, 第二].map(片 => Buffer.from(片.内容, 'base64'))), 内容);
assert.match((await 动作('读取影像分片', {起点: -1})).错误, /分片/);
global.fetch = async () => new Response(null, {status: 403});
assert.match((await 动作('下载影像', {文件ID: 'pdf'})).错误, /下载/);
assert.match((await 动作('读取影像分片', {起点: 0})).错误, /尚未|没有/);
Fiber.memoizedProps.platDataList = [{fid: 'missing'}];
assert.match((await 动作('列影像文件', {地址})).错误, /文件.*标识|文件.*ID/);
        Fiber.memoizedProps = {};
        document.body.innerText = '暂无影像';
        assert.deepEqual(await 动作('列影像文件', {地址}), {完成: true, 明确无影像: true, 文件: []});
        // 数据列表为空但页面没有无影像文字，属于状态不明，不得当作业务回报。
        Fiber.memoizedProps = {platDataList: []};
        document.body.innerText = '';
        assert.deepEqual(await 动作('列影像文件', {地址}), {完成: true, 明确无影像: false, 文件: []});
""")

    def test_后台取数支持日报表与账龄日期控件设置(self):
        self.运行前端测试(r"""
const 动作 = 加载('星瀚后台取数');
window.__星瀚页面接口 = 加载('星瀚页面接口')();
const 起日 = '1999-02-01', 止日 = '1999-02-28';
const 组织 = 控件('核算组织', [节点('', {type: 'text', value: '样本组织'})]);
let 查询数 = 0;
const 查询 = 节点('查询', {__reactFiberSample: {memoizedProps: {onSearch() { 查询数++; }}}});
function 创建输入(value, props) {
    return 节点('', {type: 'text', value, __reactFiberSample: {return: {memoizedProps: props}}});
}
const 输入起日 = 创建输入('2026-07-01', {model: {key: 'daterange'}, onChange(值) {
    assert.equal(值, '1999-02-01, 1999-02-28');
    [输入起日.value, 输入止日.value] = 值.split(', ');
}});
const 输入止日 = 创建输入('', {});
const 记账日 = 创建输入('2026-07-01', {model: {key: 'bookeddate'}, onChange(值) { 记账日.value = 值; }});
let 确认生效;
const 账龄日 = 创建输入('2026-07-31', {model: {key: 'expiredate'}, onChange(值) {
    确认生效 = () => { 账龄日.value = 值; };
}});
for (const [标识, 类别, 字段组, 调整] of [
    ['gl_rpt_daily', '日期报表', [控件('记账日期', [输入起日, 输入止日])], [['日报日期范围', `${起日}, ${止日}`]]],
    ['gl_rpt_agingschedule', '账龄', [控件('记账日期', [记账日]), 控件('截止日期', [账龄日])],
        [['记账截止', 起日], ['账龄截止', 止日]]],
]) {
    location = new URL(`https://example.invalid/ierp/index.html?formId=${标识}`);
    document = {querySelectorAll: s => s === '.kd-cq-field' ? [组织, ...字段组] : s === 'div,span,button,a' ? [查询] : []};
    global.fetch = async () => { throw new Error('离线测试不会发出查询请求'); };
    const 运行 = (名, extra = {}) => 动作({动作: 名, 标识, 类别, 任务: {组织: '样本组织', 起日, 止日,
        记账截止: 起日, 账龄截止: 止日}, ...extra});
    assert.deepEqual(运行('准备'), {完成: true, 待设置: 调整.map(([字段, 值]) => ({字段, 值}))});
    assert.match(运行('开始').错误, /筛选条件/);
    for (const [字段, 值] of 调整) {
        assert.deepEqual(运行('打开选择', {字段, 值}), {完成: true});
        if (字段 === '账龄截止') {
            assert.equal(运行('选择', {字段, 值}), null);
            确认生效();
        }
        assert.deepEqual(运行('选择', {字段, 值}), {完成: true});
    }
    assert.deepEqual(运行('准备'), {完成: true, 待设置: []});
    assert.deepEqual(运行('开始'), {完成: true});
}
assert.equal(查询数, 2);
""")

    def test_日报日期回退克隆原值并保留月底(self):
        self.运行前端测试(r"""
const 动作 = 加载('星瀚后台取数');
window.__星瀚页面接口 = 加载('星瀚页面接口')();
location = new URL('https://example.invalid/ierp/index.html?formId=gl_rpt_daily');
class 日期 {
    constructor(值) { this.值 = new Date(值); }
    clone() { return new 日期(this.值); }
    year(值) { this.值.setUTCFullYear(值); return this; }
    month(值) { this.值.setUTCMonth(值); return this; }
    date(值) { this.值.setUTCDate(值); return this; }
    显示() { return this.值.toISOString().slice(0, 10); }
}
const 原值 = [new 日期('2026-01-31'), new 日期('2026-03-31')];
const 起 = 节点('', {type: 'text', value: '2026-01-31'});
const 止 = 节点('', {type: 'text', value: '2026-03-31'});
起.__reactFiberSample = {memoizedProps: {value: 原值, onChange(值) {
    [起.value, 止.value] = 值.map(d => d.显示());
}}};
document = {querySelectorAll: s => s === '.kd-cq-field' ? [控件('记账日期', [起, 止])] : []};
const 参数 = {标识: 'gl_rpt_daily', 类别: '日期报表', 字段: '日报日期范围', 值: '2024-02-01, 2024-02-29',
    任务: {起日: '2024-02-01', 止日: '2024-02-29'}};
assert.deepEqual(动作({动作: '打开选择', ...参数}), {完成: true});
assert.deepEqual(动作({动作: '选择', ...参数}), {完成: true});
assert.deepEqual(原值.map(d => d.显示()), ['2026-01-31', '2026-03-31']);
delete 起.__reactFiberSample;
assert.match(动作({动作: '打开选择', ...参数}).错误, /日期.*接口/);
""")

    def test_后台取数查看影像拦截弹窗并立即回报且核实历史日期(self):
        self.运行前端测试(r"""
const 动作 = 加载('星瀚后台取数');
window.__星瀚页面接口 = 加载('星瀚页面接口')();
location = new URL('https://example.invalid/ierp/index.html?billFormId=gl_voucher');
const 标识 = 'gl_voucher', 类别 = '列表';
const 任务 = {组织: '样本组织', 账簿: '样本账簿', 日期预设: '上一期', 期间: '1999年3期',
    凭证号: '0001', 凭证类型: '样本凭证', 附件: '影像'};
const url = ac => `/ierp/form/batchInvokeAction.do?f=gl_voucher&ac=${ac}`;
const 日期条件 = 控件('记账日期', [], '上一期');
const 过滤 = [控件('核算组织', [], 任务.组织), 控件('账簿类型', [], 任务.账簿), 日期条件,
    控件('状态', [], '暂存 已提交 已审核 已作废')];
const pager = 节点('', {__reactFiberSample: {memoizedProps: {pageSize: 10, current: 1, total: 1, onChange() {}}}});
let 请求;
const 刷新 = 刷新节点(() => { 请求 = fetch(url('refresh')); });
const 工具 = {model: {key: 'viewinvoice'}, onClick() {}, dropDownItems: [{key: 'imagereview', title: '查看影像'}],
    onDropDownClick(操作) { 请求 = fetch(url(操作)); }};
const 影像按钮 = 节点('查看发票', {getAttribute: () => 'viewinvoice', __reactFiberSample: {memoizedProps: 工具}});
document = {querySelectorAll: s => ({'.kd-cq-querypanel-compact-item': 过滤, '.kd-cq-pagination': [pager],
    '.kd-cq-toolbar-item[data-btn-key]': [刷新], '[data-btn-key="viewinvoice"]': [影像按钮],
    'tr[data-rowindex]': [行],
}[s] || [])};
const 首批 = {datacount: 1, dataindex: {org_name: 0, booktype_name: 1, period_name: 2, vouchertype_name: 3,
    billno: 4, gl_voucher_id: 5, rk: 6, bookeddate: 7},
    rows: [[任务.组织, 任务.账簿, '1999年第03期', 任务.凭证类型, 任务.凭证号, 'sample', 'row', '1999-03-10']]};
const 位置 = 'https://viewer.example.invalid/imgsys-web/third/imgapprove/?userKey=sample';
const 保留 = {a: 'refreshArea', p: {key: 'sample'}};
const 行模型 = {primaryKey: r => r, dataSource: ['row'],
    rowSelection: {value: ['row'], onChange() {}}};
const 行 = 节点('', {dataset: {rowindex: '0', rowKey: 'row'}, querySelector: s => ({
    'td[data-code="billno"]': 节点(任务.凭证号), 'td[data-code="org_name"]': 节点(任务.组织),
    'input[type="checkbox"]': 节点('', {type: 'checkbox', checked: true,
        __reactFiberSample: {memoizedProps: {}, return: {memoizedProps: 行模型}}}),
}[s])});
const 运行 = (名, extra = {}) => 动作({动作: 名, 标识, 类别, 任务, ...extra});
for (const [响应, 文案, 状态] of [
    [{批次: [保留, {a: 'openUrl', p: {url: 位置}}]}, /存在关联影像/],
    [{批次: [{a: 'showMessage', p: '没有影像'}]}, /无影像/],
    [{批次: [{a: 'showMessage', p: '没有权限'}]}, /权限/],
    [null, /权限/, 403],
]) {
    global.fetch = async 地址 => 地址 === url('refresh') ? new Response(JSON.stringify(首批)) :
        new Response(响应 ? JSON.stringify(响应) : null, {status: 状态 || 200});
    assert.deepEqual(运行('开始'), {完成: true});
    await 请求;
    assert.deepEqual(运行('进度'), {完成: true, 下一页: null});
    assert.deepEqual(运行('附件定位'), {完成: true});
    assert.deepEqual(运行('附件选中'), {完成: true});
    assert.deepEqual(运行('附件入口'), {完成: true});
    const 页面收到 = await 请求;
    if (文案.source === '存在关联影像') assert.deepEqual(await 页面收到.json(), {批次: [保留]});
    const 回报 = 运行('附件结果');
    assert.match(回报?.专用结果 || 回报?.错误 || '', 文案);
    const 提取 = 运行('结果', {任务: {...任务, 起日: '1999-03-01', 止日: '1999-03-31'}});
    assert.equal(提取.total, 1, 提取.错误);
}
日期条件.innerText = '记账日期1999-03-01至1999-03-31';
assert.deepEqual(运行('选择', {字段: '历史记账日期', 值: '1999-03-01,1999-03-31'}), {完成: true});
日期条件.innerText = '记账日期上一期';
工具.onClick = () => { 请求 = fetch(url('viewinvoice')); };
global.fetch = async 地址 => new Response(JSON.stringify(地址 === url('refresh') ? 首批 :
    [{a: 'showForm', p: {formId: 'rim_view_invoice'}}]));
const 发票 = (步骤) => 运行(步骤, {任务: {...任务, 附件: '发票'}});
assert.deepEqual(发票('开始'), {完成: true});
await 请求;
assert.deepEqual(发票('附件定位'), {完成: true});
assert.deepEqual(发票('附件选中'), {完成: true});
assert.deepEqual(发票('附件入口'), {完成: true});
await 请求;
assert.match(发票('附件结果')?.专用结果 || '', /报账发票视图.*开启保存票面/);
const 结果组 = [];
for (const 提示 of ['未获取到有效发票信息。', '没有获取到有效发票信息', '无有效发票信息',
    '没有关联的发票', '没有关联发票', '未关联发票', '无关联发票', '没有权限', '发票查询中']) {
    global.fetch = async 地址 => new Response(JSON.stringify(地址 === url('refresh') ? 首批 :
        [{a: 'ShowNotificationMsg', p: {duration: 3500, type: 2, content: 提示}}]));
    assert.deepEqual(发票('开始'), {完成: true});
    await 请求;
    for (const 步骤 of ['附件定位', '附件选中', '附件入口']) assert.deepEqual(发票(步骤), {完成: true});
    await 请求;
    结果组.push(发票('附件结果'));
}
assert.deepEqual(结果组, [
    ...Array(7).fill({完成: true, 专用结果: '该凭证无关联发票'}),
    {错误: '当前账号未取得该附件的访问权限'}, null,
]);
""")

    def test_凭证状态前端按集合重设(self):
        self.运行前端测试(r"""
const 动作 = 加载('星瀚后台取数');
window.__星瀚页面接口 = 加载('星瀚页面接口')();
location = new URL('https://example.invalid/ierp/index.html?billFormId=gl_voucher');
const 选项 = [{label: '暂存', value: 'A'}, {label: '已提交', value: 'B'},
    {label: '已审核', value: 'C'}, {label: '已作废', value: 'D'}];
let 回写;
const 控制 = 节点('', {__reactFiberSample: {memoizedProps: {options: 选项, value: ['A', 'B', 'C', 'D'],
    onChange: 值 => { 回写 = 值; }}}});
const 状态 = 控件('状态', [], '暂存 已提交 已审核 已作废');
const 查询 = 状态.querySelector;
状态.querySelector = s => s === '.kd-cq-select' ? 控制 : 查询(s);
const 过滤 = [控件('核算组织', [], '样本组织'), 控件('记账日期', [], '本期'), 状态];
document = {querySelectorAll: s => s === '.kd-cq-querypanel-compact-item' ? 过滤 : []};
const 任务 = {组织: '样本组织', 日期预设: '本期', 期间: '1999年3期', 状态: ['已审核']};
const 调用 = (名, extra = {}) => 动作({动作: 名, 标识: 'gl_voucher', 类别: '列表', 任务, ...extra});
const 条件 = {字段: '凭证状态', 值: '已审核'};
assert.deepEqual(调用('准备'), {完成: true, 待设置: [条件]});
assert.equal(调用('选择', 条件), null);
assert.deepEqual(调用('打开选择', 条件), {完成: true});
assert.deepEqual(回写, ['C']);
状态.innerText = '状态已审核';
assert.deepEqual(调用('选择', 条件), {完成: true});
assert.deepEqual(调用('准备'), {完成: true, 待设置: []});

const 多选 = {任务: {...任务, 状态: ['已审核', '已提交']}, 字段: '凭证状态', 值: '已审核,已提交'};
assert.equal(调用('选择', 多选), null);
assert.deepEqual(调用('打开选择', 多选), {完成: true});
assert.deepEqual(回写, ['C', 'B']);
状态.innerText = '状态已提交 已审核';
assert.deepEqual(调用('选择', 多选), {完成: true});
const 全部 = {任务: {...任务, 状态: '全部'}, 字段: '凭证状态'};
assert.deepEqual(调用('打开选择', 全部), {完成: true});
assert.deepEqual(回写, ['A', 'B', 'C', 'D']);
""")

    def test_凭证状态前端拦截不匹配结果或缺列(self):
        self.运行前端测试(r"""
const 动作 = 加载('星瀚后台取数');
location = new URL('https://example.invalid/ierp/index.html?billFormId=gl_voucher');
document = {querySelectorAll: () => []};
const 任务 = {组织: '样本组织', 期间: '1999年3期', 状态: ['已审核']};
const 调用 = (名, 当前任务 = 任务) => 动作({动作: 名, 标识: 'gl_voucher', 类别: '列表', 任务: 当前任务});
const 列 = {org_name: 0, period_name: 1, rk: 2, billstatus: 3};
const 批次 = 状态组 => 状态组.map((值, i) => ['样本组织', '1999年第03期', `row${i}`, 值]);
const 数据 = (状态组, 列映射 = 列) => {
    window.__星瀚取数 = {列: 列映射, 分段: new Map([[1, 批次(状态组)]]), 应有: 状态组.length};
};
数据(['C', '已审核']);
assert.equal(调用('结果').total, 2);
数据(['C', 'B']);
assert.equal(调用('结果', {...任务, 状态: ['已审核', '已提交']}).total, 2);
assert.match(调用('结果').错误 || '', /列表实际凭证状态与任务筛选不一致/);
assert.match(调用('附件定位', {...任务, 附件: '发票'}).错误 || '', /列表实际凭证状态与任务筛选不一致/);
数据(['C', '已提交']);
assert.match(调用('结果').错误 || '', /列表实际凭证状态与任务筛选不一致/);
数据(['C'], {org_name: 0, period_name: 1, rk: 2});
assert.match(调用('结果').错误 || '', /列表实际凭证状态与任务筛选不一致/);
assert.equal(调用('结果', {...任务, 状态: '全部'}).total, 1);
""")

    def test_列表缺少指定账簿控件时结果强制核对账簿列且报表查询前报错(self):
        self.运行前端测试(r"""
const 动作 = 加载('星瀚后台取数');
location = new URL('https://example.invalid/ierp/index.html?billFormId=gl_voucher');
const 过滤 = [控件('核算组织', [], '样本组织'), 控件('记账日期', [], '上一期'),
    控件('状态', [], '暂存 已提交 已审核 已作废')];
document = {querySelectorAll: s => s === '.kd-cq-querypanel-compact-item' ? 过滤 : []};
const 参数 = {动作: '准备', 标识: 'gl_voucher', 类别: '列表', 任务: {组织: '样本组织', 日期预设: '上一期', 账簿: '指定账簿'}};
assert.deepEqual(动作(参数), {完成: true, 待设置: []});
window.__星瀚取数 = {列: {org_name: 0, period_name: 1, rk: 2}, 分段: new Map([[1, [['样本组织', '2026年11期', 'k1']]]]), 应有: 1};
assert.match(动作({...参数, 动作: '结果', 任务: {...参数.任务, 期间: '2026年11期'}}).错误 || '', /账簿/);
location = new URL('https://example.invalid/ierp/index.html?formId=gl_rpt_accountbalance');
const 报表控件 = [控件('核算组织', [节点('', {type: 'text', value: '样本组织'})], '')];
document = {querySelectorAll: s => s === '.kd-cq-field' ? 报表控件 : []};
const 报表结果 = 动作({动作: '准备', 标识: 'gl_rpt_accountbalance', 类别: '报表', 任务: {组织: '样本组织', 期间: '2026年11期', 账簿: '指定账簿'}});
assert.match(报表结果.错误 || '', /无法核实.*账簿/);
""")

    def test_发票票面横滚采用步进并处理末端与重开(self):
        self.运行前端测试(r"""
const 动作 = 加载('星瀚发票票面');
window.__星瀚页面接口 = 加载('星瀚页面接口')();
location = new URL('https://example.invalid/ierp/index.html?billFormId=gl_voucher');
const 横向 = {clientWidth: 400, scrollWidth: 1500, scrollLeft: 0};
const 列表请求 = '/ierp/form/batchInvokeAction.do?f=sim_vatinvoice&ac=loadData';
const 票面请求 = '/ierp/form/batchInvokeAction.do?f=sim_invoice_show&ac=loadData';
const 地址 = 'https://example.invalid/rpa/free/preview/sample';
let 请求, 打开次数 = 0;
const 工具 = {model: {key: 'viewinvoice'}, onClick() { 请求 = fetch(列表请求); }};
const 按钮 = 节点('查看发票', {getAttribute: () => 'viewinvoice', __reactFiberSample: {memoizedProps: 工具}});
const 票号单元格 = 节点('00001', {__reactPropsSample: {onClick() { 打开次数++; 请求 = fetch(票面请求); }}});
const 列表 = 节点('发票查询', {querySelector: s => s === '.kd-sticky-scroll' ? 横向 : null,
    querySelectorAll: s => s === 'td[data-code="invoiceno"] .link-cell-content' && 横向.scrollLeft >= 560 ? [票号单元格] : []});
document = {querySelectorAll: s => s === '.kd-cq-bill-modal' ? [列表] : [按钮]};
global.fetch = async 请求地址 => new Response(JSON.stringify(请求地址 === 列表请求 ?
    {rows: [['00001'], ['00002']], dataindex: {invoiceno: 0}, datacount: 2} : {v: 地址}));
assert.equal(await 动作('读取发票清单', {}), null);
await 请求;
assert.deepEqual(await 动作('读取发票清单', {}), {完成: true, 票号: ['00001', '00002']});
const 打开 = 票号 => 动作('打开票面', {票号});
assert.equal(await 打开('00001'), null);
assert.equal(横向.scrollLeft, 280);
assert.equal(await 打开('00001'), null);
assert.equal(横向.scrollLeft, 560);
assert.equal(await 打开('00001'), null);
await 请求;
assert.deepEqual(await 打开('00001'), {完成: true, 地址});
assert.deepEqual(await 动作('关闭票面', {}), {完成: true});
assert.equal(await 打开('00001'), null);
await 请求;
assert.equal(打开次数, 2);
assert.deepEqual(await 动作('关闭票面', {}), {完成: true});
assert.equal(await 打开('00002'), null);
assert.equal(横向.scrollLeft, 840);
assert.equal(await 打开('00002'), null);
assert.equal(横向.scrollLeft, 1100);
assert.match((await 打开('00002')).错误, /发票号码/);
""")

    def test_超长前端脚本通过分片注入不超过Windows命令行上限(self):
        import subprocess
        from unittest.mock import patch
        from 星瀚查账 import 会话

        with patch("星瀚查账.启动命令", return_value=["node", "opencli.js"]):
            浏览 = 会话("https://example.invalid/ierp/", None)
        浏览.页 = "tab-1"
        浏览.接口页 = "tab-1"
        填充 = "a" * 34000
        重复语句 = "arg.暂存 = () => 1;\n" * 750
        浏览.网页程序 = (f'function (arg) {{ const s = "{填充}";\n'
                    f'{重复语句}return {{长度: s.length, 动作: arg.动作}}; }}')
        脚本序列 = []

        def 模拟浏览器(*参数, 超时=35):
            脚本序列.append(参数[-1])
            长度 = len(subprocess.list2cmdline([*浏览.命令, *浏览.前缀, *参数]))
            self.assertLess(长度, 24000)
            if "window.__星瀚固定动作(" in 参数[-1]:
                return {"长度": 34000, "动作": "准备"}
            return True

        浏览.浏览器 = 模拟浏览器
        浏览.页面("准备")
        self.assertGreater(len(脚本序列), 2)
        # 按 OpenCLI 2.0.3 的 wrapForEval 判定执行，覆盖分片文本含箭头时的误判。
        代码 = r"""
const window = {};
function wrapForEval(code) {
    if (/^\([\s\S]*\)\s*\(.*\)\s*$/.test(code)) return code;
    if (/^(async\s+)?(\([^)]*\)|[A-Za-z_]\w*)\s*=>/.test(code)) return `(${code})()`;
    if (/^(async\s+)?function[\s(]/.test(code)) return `(${code})()`;
    return code;
}
for (const 命令 of 脚本序列占位) eval(wrapForEval(命令));
""".replace("脚本序列占位", json.dumps(脚本序列, ensure_ascii=False)) + (
            "if (typeof window.__星瀚固定动作 !== 'function') throw new Error('未挂载');\n"
            "const out = window.__星瀚固定动作({动作: '准备'});\n"
            "if (out.长度 !== 34000 || out.动作 !== '准备') throw new Error(JSON.stringify(out));\n"
        )
        r = subprocess.run(["node", "-"], input=代码, capture_output=True, encoding="utf-8", timeout=15)
        self.assertEqual(r.returncode, 0, r.stderr)

    def test_开启下载原件时后台取数不抢先吞掉影像弹窗地址(self):
        self.运行前端测试(r"""
const 后台 = 加载('星瀚后台取数');
const 影像 = 加载('星瀚凭证影像');
window.__星瀚页面接口 = 加载('星瀚页面接口')();
location = new URL('https://example.invalid/ierp/index.html?billFormId=gl_voucher');
const 地址 = 'https://img.example.invalid/imgsys-web/third/imgapprove/?userKey=live-key';
        let 刷新次数 = 0;
        const a = {handleClick(键, 操作) {
            刷新次数 += 1;
            assert.equal(键, 'tblrefresh');
            assert.equal(操作, 'refreshOp');
            assert.equal(刷新次数, 1);
        }};
        const d = 'tblrefresh';
        const f = 'refreshOp';
        const 刷新业务 = function(e){a.handleClick(d,f)};
        const 刷新按钮 = 节点('刷新', {getAttribute: k => k === 'data-btn-key' ? 'tblrefresh' : null,
            click() { throw new Error('刷新按钮不应走 DOM 点击'); },
            __reactFiberSample: {memoizedProps: {model: {key: 'tblrefresh'}, onClick: 刷新业务}}});
const 过滤 = [控件('核算组织', [], '样本组织'), 控件('记账日期', [], '上一期'),
    控件('状态', [], '暂存 已提交 已审核 已作废')];
let 响应Promise;
const 工具 = {model: {key: 'viewinvoice'}, dropDownItems: [{key: 'imagereview', title: '查看影像', opk: 'op1'}],
    onClick() {}, onDropDownClick() {
        响应Promise = fetch('/ierp/form/batchInvokeAction.do?f=gl_voucher&ac=imagereview');
    }};
const 发票按钮 = 节点('查看发票', {getAttribute: () => 'viewinvoice', __reactFiberSample: {memoizedProps: 工具}});
document = {querySelectorAll: s => s === '.kd-cq-querypanel-compact-item' ? 过滤 :
    s === '.kd-cq-toolbar-item[data-btn-key]' ? [刷新按钮] :
    s === '[data-btn-key="viewinvoice"]' ? [发票按钮] : []};
global.fetch = async () => new Response(JSON.stringify([{a: 'openUrl', p: [地址]}]));
const 任务 = {组织: '样本组织', 期间: '2026年11期', 日期预设: '上一期', 账簿: '主账簿',
    凭证类型: '记账凭证', 凭证号: '00092', 附件: '影像', 下载原件: true};
assert.deepEqual(后台({动作: '开始', 标识: 'gl_voucher', 类别: '列表', 任务}), {完成: true});
assert.equal(刷新次数, 1);
window.__星瀚取数.附件 = {目标: {p: 1, i: 0, id: 'v1', 行键: 0}, 结果: null};
assert.equal(await 影像('查影像链接', {}), null);
const 实际响应 = await (await 响应Promise).json();
assert.deepEqual(实际响应, []);
assert.deepEqual(await 影像('查影像链接', {}), {完成: true, 地址});
""")

    def test_非首屏多行分录凭证联动选中全部同凭证行键时确认选中(self):
        self.运行前端测试(r"""
const 后台 = 加载('星瀚后台取数');
window.__星瀚页面接口 = 加载('星瀚页面接口')();
location = new URL('https://example.invalid/ierp/index.html?billFormId=gl_voucher');
const 行键组 = [74, 75, 76];
const 选中值 = [];
const 表格属性 = {
    primaryKey: r => r.rk,
    dataSource: [{rk: 74}, {rk: 75}, {rk: 76}, {rk: 99}],
    rowSelection: {
        value: 选中值,
        onChange(keys) {
            选中值.length = 0;
            if (keys.includes(74)) 选中值.push(74, 75, 76);
        }
    }
};
const 框 = 节点('', {__reactFiberSample: {memoizedProps: 表格属性}});
const 表体 = 节点('', {scrollTop: 0, dispatchEvent() {}, querySelector: s => s === 'td[data-code="billno"]' ? 节点('00001') :
    s === 'input[type="checkbox"]' ? 框 : null});
const 页码 = 节点('', {__reactFiberSample: {memoizedProps: {current: 1, pageSize: 100, total: 100, onChange() {}}}});
document = {querySelectorAll: s => s === '.kd-cq-pagination' ? [页码] :
    s === '.kd-table-body' ? [表体] : []};
const 任务 = {组织: '样本组织', 账簿: '主账簿', 期间: '2026年11期', 凭证类型: '记账凭证', 凭证号: '00104', 附件: '影像'};
window.__星瀚取数 = {
    列: {org_name: 0, booktype_name: 1, period_name: 2, vouchertype_name: 3, billno: 4, gl_voucher_id: 5, rk: 6},
    分段: new Map([[1, 行键组.map(rk => ['样本组织', '主账簿', '2026年11期', '记账凭证', '00104', 'vid104', rk])]])
};
assert.deepEqual(后台({动作: '附件定位', 标识: 'gl_voucher', 类别: '列表', 任务}), {完成: true});
// 目标行未卷入正文：先经共享选行接口纠偏到完整行键组，等正文行出现，不得凭模型提前通过。
assert.equal(后台({动作: '附件选中', 标识: 'gl_voucher', 类别: '列表', 任务}), null);
assert.deepEqual(选中值, [74, 75, 76]);
// 虚拟滚动后正文出现目标行键 74 的首条分录，正文身份核对通过才确认完成。
const 行 = 节点('', {dataset: {rowindex: '0', rowKey: '74'}, querySelector: s => ({
    'td[data-code="billno"]': 节点('00104'), 'td[data-code="org_name"]': 节点('样本组织'),
    'input[type="checkbox"]': 框}[s])});
document.querySelectorAll = s => s === '.kd-cq-pagination' ? [页码] :
    s === '.kd-table-body' ? [表体] : s === 'tr[data-rowindex]' ? [行] : [];
assert.deepEqual(后台({动作: '附件选中', 标识: 'gl_voucher', 类别: '列表', 任务}), {完成: true});
选中值.push(99);
assert.equal(后台({动作: '附件选中', 标识: 'gl_voucher', 类别: '列表', 任务}), null);
""")

    def 运行报账发票前端测试(self, 场景):
        前置 = r"""
const 动作 = 加载('星瀚发票票面');
window.__星瀚页面接口 = 加载('星瀚页面接口')();
location = new URL('https://example.invalid/ierp/index.html?billFormId=gl_voucher');
const 初始 = '/ierp/form/batchInvokeAction.do?f=rim_view_invoice&ac=loadData';
const 切换 = '/ierp/form/invokeAction.do?f=rim_view_invoice&ac=entryRowClick';
const 地址 = '/ierp/attachment/download.do?path=%2Fsample&other=1';
let 请求, 首包, 次包, 下载, 下载请求, 卡片 = [];
const 响应 = (数量, 流水号, 票号, 文件地址 = [地址]) => ({批次: [
    {a: 'u', p: 数量 === null ? [] : [{k: 'invoice_count', text: String(数量)}]},
    {a: 'u', p: 流水号 === null ? [] : [{k: 'v_serial_no', v: 流水号},
        {k: 'l_key_1', text: '其他字段'}, {k: 'l_value_1', text: '禁止误取'},
        {k: 'l_key_3', text: '发票号码'}, {k: 'l_value_3', text: 票号},
        {k: 'invoice_customcontrolap', v: {list: 文件地址.map(downloadUrl => ({fileName: '样本.data', downloadUrl, fileKey: 'sample'}))}}]},
]});
const 工具 = {model: {key: 'viewinvoice'}, onClick() {
    请求 = fetch(初始);
}};
const 按钮 = 节点('查看发票', {getAttribute: () => 'viewinvoice', __reactFiberSample: {memoizedProps: 工具}});
const 弹窗 = 节点('报账发票', {querySelectorAll: s => s === '[id^="typeflexpanel1_"]' ? 卡片 : []});
document = {querySelectorAll: s => ({'[data-btn-key="viewinvoice"]': [按钮], '.kd-cq-bill-modal': [弹窗]})[s] || []};
global.fetch = async (url, 配置) => {
    if (url instanceof URL) url = url.pathname + url.search;
    if (url === 初始 || url === 切换) return new Response(JSON.stringify(url === 初始 ? 首包 : 次包));
    下载请求 = {url, 配置};
    return new Response(下载, {headers: {'content-type': 'application/octet-stream'}});
};
const 读 = () => 动作('读取发票清单', {});
const 初次读取 = async () => {
    assert.equal(await 读(), null);
    await 请求;
    return 读();
};
"""
        self.运行前端测试(前置 + 场景)

    def test_报账发票单张读取票号并下载二进制原件(self):
        PDF, 图片 = [b64encode(内容).decode() for 内容 in (样本PDF(), 样本图片("PNG"))]
        self.运行报账发票前端测试(f"const PDF = '{PDF}', 图片 = '{图片}';\n" + r"""
首包 = 响应(1, 'serialA', '00001', [地址, 地址.replace('sample', 'image')]);
assert.deepEqual(await 初次读取(), {完成: true, 票号: ['00001'], 模式: 'rim'});
for (const [序号, 内容] of [PDF, 图片].entries()) {
    下载 = Buffer.from(内容, 'base64');
    const 参数 = 序号 ? {票号: '00001', 文件序号: 序号} : {票号: '00001'};
    assert.deepEqual(await 动作('下载报账票面', 参数), {完成: true, 大小: 下载.length, 数量: 2});
    assert.equal(new URL(下载请求.url, location.href).href, new URL(序号 ? 地址.replace('sample', 'image') : 地址, location.href).href);
    assert.equal(下载请求.配置.credentials, 'same-origin');
    assert.equal(下载请求.配置.redirect, 'error');
    assert.ok(下载请求.配置.signal instanceof AbortSignal);
    const 片 = await 动作('读取票面文件', {起点: 2, 块大小: 5});
    assert.deepEqual(Buffer.from(片.内容, 'base64'), 下载.subarray(2, 7));
    assert.deepEqual(await 动作('关闭票面', {}), {完成: true});
    assert.match((await 动作('读取票面文件', {起点: 0})).错误 || '', /尚未下载/);
}
下载 = Buffer.alloc(600 * 1024, 7);
await 动作('下载报账票面', {票号: '00001'});
assert.equal(Buffer.from((await 动作('读取票面文件', {起点: 1})).内容, 'base64').length, 256 * 1024);
assert.equal(Buffer.from((await 动作('读取票面文件', {起点: 1, 块大小: 600 * 1024})).内容, 'base64').length, 512 * 1024);
""")

    def test_报账发票多张逐卡片等待新流水号并绑定对应文件(self):
        self.运行报账发票前端测试(r"""
首包 = 响应(2, 'serialB', '00002');
次包 = 响应(null, 'serialB', '00002');
const 等切换 = Promise.withResolvers();
let 点击 = 0;
const 业务动作 = (model, 参数) => ({model, 参数});
const 业务模块 = {842: {click: 业务动作}};
const __webpack_require__ = 编号 => 业务模块[编号];
function 卡片工厂() {
    var a = __webpack_require__(842);
    function 卡片() {}
    卡片.prototype.handleClick = function (e) {
        e.stopPropagation();
        var t = this.props, r = t.model, n = t.dispatch;
        this.props.getLocked(r) || n((0, a.click)(r, []))
    };
    return 卡片;
}
const 卡片类 = 卡片工厂();
const 动作模块 = [[['sample'], {842: 卡片工厂}]];
动作模块.push = 块 => { if (typeof 块[2] === 'function') 块[2](编号 => 业务模块[编号]); };
window['webpackJsonp_bos-platform'] = 动作模块;
const 造卡 = (id, 锁定 = false) => 节点('', {
    id,
    click() { throw new Error('卡片不应走 DOM 点击'); },
    ['__reactFiber$样本']: {stateNode: {props: {
        model: {key: id},
        getLocked: () => 锁定,
        dispatch() {
            点击++;
            请求 = 等切换.promise.then(() => fetch(new URL(切换, location.href)));
        },
    }}, type: 卡片类, return: null},
});
const 第一张 = 造卡('typeflexpanel1_1_1001serialA');
const 第二张 = 造卡('typeflexpanel1_2_1001serialB');
卡片 = [第二张, 节点('', {id: 'typeflexpanel1_hidden', getClientRects: () => []})];
assert.equal(await 初次读取(), null);
assert.equal(点击, 0);
卡片.unshift(第一张);
assert.equal(await 读(), null);
assert.equal(点击, 1);
assert.equal(await 读(), null);
assert.equal(点击, 1);
await fetch(切换);
assert.equal(await 读(), null);
assert.equal(点击, 1);
次包 = 响应(null, 'serialA', '00001', [地址.replace('sample', 'cardA')]);
等切换.resolve();
await 请求;
const 清单 = await 读();
assert.equal(清单?.模式, 'rim');
assert.equal(清单?.完成, true);
assert.deepEqual(清单.票号.slice().sort(), ['00001', '00002']);
下载 = Buffer.from('sample');
for (const [票号, 路径] of [['00001', '/cardA'], ['00002', '/sample']]) {
    assert.equal((await 动作('下载报账票面', {票号})).完成, true);
    assert.equal(new URL(下载请求.url, location.href).searchParams.get('path'), 路径);
    assert.deepEqual(await 动作('关闭票面', {}), {完成: true});
}
// 锁定卡片：只报已锁定，不得发起切换，也不得把下一次轮询当成已读。
delete window.__星瀚发票清单;
点击 = 0;
首包 = 响应(2, 'serialB', '00002');
次包 = 响应(null, 'serialB', '00002');
const 锁定卡 = 造卡('typeflexpanel1_1_1001serialA', true);
卡片 = [锁定卡, 第二张];
const 锁定 = await 初次读取();
assert.match(锁定?.错误 || '', /已锁定|停止切换/);
assert.equal(点击, 0);
// 组件不明（无 fiber 业务卡）：同样只报形态不符，不猜测点击。
delete window.__星瀚发票清单;
点击 = 0;
首包 = 响应(2, 'serialB', '00002');
次包 = 响应(null, 'serialB', '00002');
const 不明卡 = 节点('', {id: 'typeflexpanel1_1_1001serialA',
    click() { throw new Error('卡片不应走 DOM 点击'); }});
卡片 = [不明卡, 第二张];
const 不明 = await 初次读取();
assert.match(不明?.错误 || '', /组件形态不符/);
assert.equal(点击, 0);
// 全新清单：invoice_count=1 但可见两张卡。初始响应是真实发票（唯一流水号 00002），
// 随后访问的第二张才是封面（唯一流水号 serialA，l_key_1=封面编号、l_key_2=采集时间，无发票号）；
// 应只收录发票 00002。相反顺序（首屏即封面）已独立真机实测，此处不重复。
delete window.__星瀚发票清单;
点击 = 0;
首包 = 响应(1, 'serialB', '00002');
次包 = {批次: [
    {a: 'u', p: [{k: 'invoice_count', text: '1'}]},
    {a: 'u', p: [{k: 'v_serial_no', v: 'serialA'},
        {k: 'l_key_1', text: '封面编号'}, {k: 'l_value_1', text: '封面-0001'},
        {k: 'l_key_2', text: '采集时间'}, {k: 'l_value_2', text: '2026-11-30 09:30:00'},
        {k: 'invoice_customcontrolap', v: {list: []}}]},
]};
卡片 = [第一张, 第二张];
assert.equal(await 读(), null);
await 请求;
assert.equal(await 读(), null);
assert.equal(点击, 1);
await 请求;
const 封面清单 = await 读();
assert.equal(封面清单?.完成, true);
assert.deepEqual(封面清单.票号, ['00002']);
下载 = Buffer.from('sample');
assert.deepEqual(await 动作('下载报账票面', {票号: '00002'}), {完成: true, 大小: 下载.length, 数量: 1});
assert.equal(new URL(下载请求.url, location.href).searchParams.get('path'), '/sample');
assert.deepEqual(await 动作('关闭票面', {}), {完成: true});
// 未知无号码卡片（非封面）不得静默跳过，仍按缺发票号拒绝。
delete window.__星瀚发票清单;
点击 = 0;
首包 = 响应(1, 'serialB', '00002');
次包 = {批次: [
    {a: 'u', p: [{k: 'invoice_count', text: '1'}]},
    {a: 'u', p: [{k: 'v_serial_no', v: 'serialA'},
        {k: 'l_key_1', text: '其他字段'}, {k: 'l_value_1', text: '未知内容'},
        {k: 'invoice_customcontrolap', v: {list: [{fileName: '样本.data',
            downloadUrl: 地址.replace('sample', 'unknown'), fileKey: 'sample'}]}}]},
]};
卡片 = [第一张, 第二张];
assert.equal(await 读(), null);
await 请求;
assert.equal(await 读(), null);
assert.equal(点击, 1);
await 请求;
const 未知清单 = await 读();
assert.match(未知清单?.错误 || '', /发票号码/);
""")

    def test_报账发票无发票和缺票号分别回报(self):
        self.运行报账发票前端测试(r"""
首包 = 响应(0, null, null);
assert.deepEqual(await 初次读取(), {完成: true, 票号: [], 模式: 'rim'});
delete window.__星瀚发票清单;
首包 = 响应(1, 'serialA', '');
assert.match((await 初次读取())?.错误 || '', /发票号码/);
delete window.__星瀚发票清单;
首包.批次[1].p = [{k: 'v_serial_no', v: 'serialA'}];
assert.match((await 初次读取())?.错误 || '', /发票号码/);
""")

    def test_无发票新提示在保存票面模式立即完成(self):
        self.运行报账发票前端测试(r"""
工具.onClick = () => { 请求 = fetch('/ierp/form/batchInvokeAction.do?f=gl_voucher&ac=viewinvoice'); };
const 结果组 = [];
for (const 提示 of ['未获取到有效发票信息。', '没有获取到有效发票信息', '无有效发票信息',
    '没有关联的发票', '没有关联发票', '未关联发票', '无关联发票', '没有权限', '发票查询中']) {
    delete window.__星瀚发票清单;
    global.fetch = async () => new Response(JSON.stringify([
        {a: 'ShowNotificationMsg', p: {duration: 3500, type: 2, content: 提示}},
    ]));
    结果组.push(await 初次读取());
}
assert.deepEqual(结果组, [
    ...Array(7).fill({完成: true, 票号: []}),
    {错误: '当前账号无权读取此凭证的关联发票'}, null,
]);
""")

    def test_报账发票拒绝跨源带凭据或路径不符的链接(self):
        self.运行报账发票前端测试(r"""
for (const 链接 of ['https://other.invalid' + 地址, 'https://sample:sample@example.invalid' + 地址,
    地址.replace('download.do', 'preview.do'), 地址.split('?')[0], 地址.replace('%2Fsample', '')]) {
    delete window.__星瀚发票清单;
    首包 = 响应(1, 'serialA', '00001', [地址, 链接]);
    assert.match((await 初次读取())?.错误 || '', /报账发票.*下载链接/);
    assert.equal(下载请求, undefined);
}
""")

    def test_列表零行带占位计数且实计返回隐藏分页器时确认返回零行(self):
        self.运行前端测试(r"""
const 动作 = 加载('星瀚后台取数');
window.__星瀚页面接口 = 加载('星瀚页面接口')();
location = new URL('https://example.invalid/ierp/index.html?billFormId=gl_voucher');
const 过滤 = [控件('核算组织', [], '样本组织'), 控件('记账日期', [], '2026-11-20至2026-11-30'),
    控件('状态', [], '已审核')];
const url = ac => `/ierp/form/batchInvokeAction.do?f=gl_voucher&ac=${ac}`;
let 请求1, 请求2;
const 刷新 = 刷新节点(() => {
    请求1 = fetch(url('refresh'));
    请求2 = fetch(url('getRealCount'));
});
document = {querySelectorAll: s => ({'.kd-cq-querypanel-compact-item': 过滤,
    '.kd-cq-toolbar-item[data-btn-key]': [刷新]}[s] || [])};
const 任务 = {组织: '样本组织', 期间: '2026年11期', 起日: '2026-11-20', 止日: '2026-11-30', 状态: ['已审核']};
const 首批 = {datacount: 100000, limitdatacount: 100000, isgetrealcount: true,
    dataindex: {org_name: 0, period_name: 1, billstatus: 2, rk: 3}, rows: []};
global.fetch = async 地址 => new Response(JSON.stringify(地址 === url('refresh') ? 首批 : [{a: 'u', p: []}]));
assert.deepEqual(动作({动作: '开始', 标识: 'gl_voucher', 类别: '列表', 任务}), {完成: true});
await 请求1;
await 请求2;
assert.deepEqual(动作({动作: '进度', 标识: 'gl_voucher', 类别: '列表', 任务}), {完成: true, 下一页: null});
const 提取 = 动作({动作: '结果', 标识: 'gl_voucher', 类别: '列表', 任务});
assert.equal(提取.total, 0);
assert.deepEqual(提取.rows, []);
""")

    def test_多选组织弹窗切换公司时先清空原已选项(self):
        self.运行前端测试(r"""
const 动作 = 加载('星瀚后台取数');
location = new URL('https://example.invalid/ierp/index.html?billFormId=gl_voucher');
let 已选公司 = ['旧样本公司'];
const 组织输入 = 节点('', {type: 'text', value: '旧样本公司 ；'});
const 组织控件 = 控件('核算组织', [组织输入]);
const 目标勾选 = 节点('', {type: 'checkbox', checked: false});
const 目标行 = 节点('目标样本公司', {
    querySelectorAll: s => s === 'td' ? [节点('目标样本公司')] : [],
    querySelector: s => s.includes('checkbox') ? 目标勾选 : null,
});
const 动作轨迹 = [];
const 清空按钮 = 节点('清空', {__reactPropsSample: {onClick() {
    动作轨迹.push('清空');
    已选公司 = [];
}}});
const 确定按钮 = 节点('确定', {__reactPropsSample: {onClick() {
    动作轨迹.push('确定');
    组织输入.value = 已选公司.join(' ；') + (已选公司.length ? ' ；' : '');
}}});
const 弹窗 = 节点('', {
    get innerText() { return `核算组织\n已选（ ${已选公司.length} ）\n清空\n确定`; },
    querySelectorAll: s => ({
        'tbody tr': [目标行],
        'input': [],
        'div,span,button,a': [清空按钮, 确定按钮],
    }[s] || []),
});
window.__星瀚页面接口 = {
    勾选行(行, 框) {
        动作轨迹.push('勾选');
        框.checked = true;
        if (!已选公司.includes('目标样本公司')) 已选公司.push('目标样本公司');
        return true;
    },
};
window.__星瀚选择 = {字段: '组织', 值: '目标样本公司'};
document = {querySelectorAll: s => ({
    '.kd-cq-querypanel-compact-item': [组织控件],
    '.kd-cq-bill-modal,.kd-cq-modal,[role=dialog]': [弹窗],
}[s] || [])};
const 参数 = {动作: '选择', 标识: 'gl_voucher', 类别: '列表', 字段: '组织', 值: '目标样本公司', 任务: {组织: '目标样本公司'}};
let 结果 = null;
for (let i = 0; i < 6 && !结果; i++) 结果 = 动作(参数);
assert.deepEqual(结果, {完成: true});
assert.deepEqual(动作轨迹, ['清空', '勾选', '确定']);
assert.equal(组织输入.value, '目标样本公司 ；');
""")

    def test_列表少量行隐藏分页器时确认取齐并可选中凭证(self):
        self.运行前端测试(r"""
const 动作 = 加载('星瀚后台取数');
location = new URL('https://example.invalid/ierp/index.html?billFormId=gl_voucher');
const 过滤 = [控件('核算组织', [], '样本组织'), 控件('记账日期', [], '2026-01-12至2026-01-12'),
    控件('状态', [], '暂存、已提交、已审核、已作废')];
const url = ac => `/ierp/form/batchInvokeAction.do?f=gl_voucher&ac=${ac}`;
let 请求1, 请求2;
const 刷新 = 刷新节点(() => {
    请求1 = fetch(url('refresh'));
    请求2 = fetch(url('getRealCount'));
});
const 选框 = 节点('', {type: 'checkbox', checked: false, __reactFiberSample: {memoizedProps: {}, return: null}});
const 选中值 = [];
const 表格属性 = {primaryKey: r => r.rk, dataSource: [{rk: 'rk1'}, {rk: 'rk2'}],
    rowSelection: {value: 选中值, onChange(keys) {
        选中值.length = 0;
        选中值.push(...keys);
        选框.checked = true;
    }}};
选框.__reactFiberSample.return = {memoizedProps: 表格属性};
const 行节点 = 节点('', {
    dataset: {rowindex: '0', rowKey: 'rk1'},
    querySelector: s => ({'td[data-code="billno"]': 节点('00094'), 'td[data-code="org_name"]': 节点('样本组织'),
        'input[type="checkbox"]': 选框}[s] || null),
});
window.__星瀚页面接口 = 加载('星瀚页面接口')();
document = {querySelectorAll: s => ({
    '.kd-cq-querypanel-compact-item': 过滤,
    '.kd-cq-toolbar-item[data-btn-key]': [刷新],
    'tr[data-rowindex]': [行节点],
}[s] || [])};
const 任务 = {组织: '样本组织', 账簿: '主账簿', 期间: '2026年1期', 起日: '2026-01-12', 止日: '2026-01-12',
    凭证类型: '记账凭证', 凭证号: '00094', 附件: '影像'};
const 首批 = {datacount: 100000, limitdatacount: 100000, isgetrealcount: true,
    dataindex: {org_name: 0, booktype_name: 1, period_name: 2, bookeddate: 3, vouchertype_name: 4, billno: 5, gl_voucher_id: 6, rk: 7},
    rows: [
        ['样本组织', '主账簿', '2026年第1期', ['2026-01-12'], '记账凭证', '00094', 'vid1', 'rk1'],
        ['样本组织', '主账簿', '2026年第1期', ['2026-01-12'], '记账凭证', '00094', 'vid1', 'rk2'],
    ]};
global.fetch = async 地址 => new Response(JSON.stringify(地址 === url('refresh') ? 首批 : [{a: 'u', p: []}]));
assert.deepEqual(动作({动作: '开始', 标识: 'gl_voucher', 类别: '列表', 任务}), {完成: true});
await 请求1;
await 请求2;
assert.deepEqual(动作({动作: '进度', 标识: 'gl_voucher', 类别: '列表', 任务}), {完成: true, 下一页: null});
assert.equal(动作({动作: '结果', 标识: 'gl_voucher', 类别: '列表', 任务}).total, 2);
assert.deepEqual(动作({动作: '附件定位', 标识: 'gl_voucher', 类别: '列表', 任务}), {完成: true});
assert.equal(动作({动作: '附件选中', 标识: 'gl_voucher', 类别: '列表', 任务}), null);
assert.deepEqual(动作({动作: '附件选中', 标识: 'gl_voucher', 类别: '列表', 任务}), {完成: true});
""")

    def test_验证影像原件支持办公文档并拒绝伪装压缩包(self):
        from zipfile import ZipFile
        import 星瀚查账 as 查账

        def 样本压缩包(条目):
            with BytesIO() as buf:
                with ZipFile(buf, "w") as z:
                    for 名, 内容 in 条目.items():
                        z.writestr(名, 内容)
                return buf.getvalue()

        DOCX = 样本压缩包({"[Content_Types].xml": "<Types/>", "word/document.xml": "<w:document/>"})
        XLSX = 样本压缩包({"[Content_Types].xml": "<Types/>", "xl/workbook.xml": "<workbook/>"})
        普通ZIP = 样本压缩包({"readme.txt": "hello"})
        XLS = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\x00" * 504 + "Workbook".encode("utf-16-le") + b"\x00" * 32
        DOC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\x00" * 504 + "WordDocument".encode("utf-16-le") + b"\x00" * 32

        # 默认不允许办公文档（报账发票等必须为 PDF 或图片）
        with self.assertRaises(ValueError):
            查账.验证影像原件(DOCX)
        # 凭证影像开启办公文档支持后，按真实字节识别并校验完整性
        self.assertEqual(查账.验证影像原件(DOCX, 允许办公文档=True), (".docx", None))
        self.assertEqual(查账.验证影像原件(XLSX, 允许办公文档=True), (".xlsx", None))
        self.assertEqual(查账.验证影像原件(XLS, 允许办公文档=True), (".xls", None))
        self.assertEqual(查账.验证影像原件(DOC, 允许办公文档=True), (".doc", None))
        for 无效 in (普通ZIP, DOCX[:-10], b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\x00" * 520, b"<html>err</html>"):
            with self.subTest(大小=len(无效)), self.assertRaises(ValueError):
                查账.验证影像原件(无效, 允许办公文档=True)

        # 下载凭证影像时混合图片与 .docx：两者均归档，合并阅读件仅合并可合并的 PDF/图片
        任务 = {**self.附件任务, "附件": "影像", "下载原件": True, "合并阅读件": True}
        浏览 = 附件测试页面()
        浏览.失败ID = None
        浏览.文件 = {"甲": 样本图片("JPEG"), "乙": DOCX}
        with TemporaryDirectory() as 临时目录:
            根 = Path(临时目录)
            结果 = 查账.下载凭证影像(浏览, 任务, 根, {})
            清单 = 结果["原件清单"]
            self.assertTrue(清单[0]["文件"].endswith("_附件01.jpg"))
            self.assertTrue(清单[1]["文件"].endswith("_附件02.docx"))
            self.assertNotIn("页数", 清单[1])
            self.assertEqual(Path(清单[1]["文件"]).read_bytes(), DOCX)
            self.assertEqual(结果["合并阅读件"]["页数"], 1)

    def test_归档回单按节点编号区分同名回单(self):
        self.运行前端测试(r"""
const 动作 = 加载('星瀚归档原件');
location = new URL('https://example.invalid/ierp/?formId=eafc_voucher_details&eafcdetailviewId=sample');
window.__星瀚页面接口 = 加载('星瀚页面接口')();
const 组名 = '凭证-回单 (1)', 同名 = '2026-06-15 银行回单_12345';
const 接口 = ac => '/ierp/form/batchInvokeAction.do?f=eafc_voucher_details&ac=' + ac;
let 请求, 点中 = null;
const 刷新 = 节点('刷新', {getAttribute: () => 'refresh', __reactFiberSample: {memoizedProps: {model: {key: 'refresh'},
    onClick() { 请求 = fetch(接口('refresh')); }}}});
const 同名1 = 节点(同名, {__reactFiberSample: {memoizedProps: {id: 'other_tree_id', nodeid: 'n1', data: {pkId: 'other_pk'},
    onExpand() {}, onClick() { 点中 = 'other'; }}}});
const 同名2 = 节点(同名, {__reactFiberSample: {memoizedProps: {id: 'target_tree_id', nodeid: 'n2', data: {pkId: 'target_pk'},
    onExpand() {}, onClick() { 点中 = 'target'; 请求 = fetch(接口('treeNodeClick')); }}}});
document = {visibilityState: 'visible', querySelectorAll: s => s === '.kd-cq-toolbar-item' ? [刷新] : [同名1, 同名2]};
global.fetch = async url => new Response(JSON.stringify(url === 接口('refresh') ?
    {key: 'eafc_treeviewap', args: [[{text: 组名, children: [{id: 'target_tree_id', text: 同名, data: {pkId: 'target_pk'}}]}]]} :
    [{fileName: '回单.pdf', downloadUrl: '/ierp/attachment/download.do?path=%2Fsample'}]));
assert.equal(await 动作('列回单', {}), null);
await 请求;
assert.deepEqual(await 动作('列回单', {}), {完成: true, 条目: [{编号: 'target_pk', 名称: 同名, 分组: 组名}]});
assert.equal(await 动作('查回单文件', {编号: 'target_pk'}), null);
assert.equal(点中, 'target');
await 请求;
assert.deepEqual(await 动作('查回单文件', {编号: 'target_pk'}), {完成: true, 文件: [{序号: 0, 原名: '回单.pdf'}]});
""")

    def test_附件定位排除合计行重号(self):
        self.运行前端测试(r"""
const 动作 = 加载('星瀚后台取数');
location = new URL('https://example.invalid/ierp/index.html?billFormId=gl_voucher');
document = {querySelectorAll: () => []};
const 列 = {org_name: 0, booktype_name: 1, period_name: 2, vouchertype_name: 3, billno: 4, gl_voucher_id: 5, rk: 6};
const 任务 = {组织: '样本组织', 账簿: '主账簿', 期间: '2026年11期', 凭证类型: '记字', 凭证号: '0001', 附件: '影像'};
// 表尾合计行与目标同号但没有凭证主键，不得当作第二处命中。
window.__星瀚取数 = {列, 分段: new Map([[1, [
    ['样本组织', '主账簿', '2026年11期', '记字', '0001', 'v1', 74],
    ['样本组织', '主账簿', '2026年11期', '记字', '0001', '', ''],
]]])};
assert.deepEqual(动作({动作: '附件定位', 标识: 'gl_voucher', 类别: '列表', 任务}), {完成: true});
assert.deepEqual(window.__星瀚取数.附件.行键组, ['74']);
""")

    def test_附件过渡期等目标行键出现再选(self):
        self.运行前端测试(r"""
const 动作 = 加载('星瀚后台取数');
window.__星瀚页面接口 = 加载('星瀚页面接口')();
location = new URL('https://example.invalid/ierp/index.html?billFormId=gl_voucher');
const 选中值 = [];
const 选框 = 节点('', {type: 'checkbox', checked: false, __reactFiberSample: {memoizedProps: {}, return: null}});
const 表格数据 = [{rk: 30, billno: '00321'}];
const 表格属性 = {
    primaryKey: r => r.rk,
    get dataSource() { return 表格数据; },
    rowSelection: {value: 选中值, onChange(keys) {
        选中值.length = 0;
        if (keys.includes(74)) 选中值.push(74, 75);
        else 选中值.push(...keys);
        选框.checked = true;
    }}
};
选框.__reactFiberSample.return = {memoizedProps: 表格属性};
const 凭证号格 = 节点('00321'), 组织格 = 节点('旧凭证组织');
const 行 = 节点('', {dataset: {rowindex: '0', rowKey: '30'}, querySelector: s => ({
    'td[data-code="billno"]': 凭证号格, 'td[data-code="org_name"]': 组织格,
    'input[type="checkbox"]': 选框}[s])});
const 页码 = 节点('', {__reactFiberSample: {memoizedProps: {current: 1, pageSize: 100, total: 100, onChange() {}}}});
document = {querySelectorAll: s => ({'.kd-cq-pagination': [页码], 'tr[data-rowindex]': [行]}[s] || [])};
const 任务 = {组织: '样本组织', 账簿: '主账簿', 期间: '2026年11期', 凭证类型: '记字', 凭证号: '0001', 附件: '影像'};
window.__星瀚取数 = {
    列: {org_name: 0, booktype_name: 1, period_name: 2, vouchertype_name: 3, billno: 4, gl_voucher_id: 5, rk: 6},
    分段: new Map([[1, [['样本组织', '主账簿', '2026年11期', '记字', '0001', 'v1', 74],
                        ['样本组织', '主账簿', '2026年11期', '记字', '0001', 'v1', 75]]]])
};
assert.deepEqual(动作({动作: '附件定位', 标识: 'gl_voucher', 类别: '列表', 任务}), {完成: true});
// 页码已到目标页但正文与表格模型仍是旧凭证 00321：等待，不得按旧正文行号判「身份不符」。
assert.equal(动作({动作: '附件选中', 标识: 'gl_voucher', 类别: '列表', 任务}), null);
assert.deepEqual(选中值, []);
// 表模型先更新为目标行键、正文还是旧内容：仍要等新正文真正出现。
表格数据.length = 0;
表格数据.push({rk: 74, billno: '0001'}, {rk: 75, billno: '0001'}, {rk: 99, billno: '00999'});
assert.equal(动作({动作: '附件选中', 标识: 'gl_voucher', 类别: '列表', 任务}), null);
assert.deepEqual(选中值, []);
// 正文文本刷新为目标凭证但真实行键还是旧页的 30：同号同组织也不得按行序放行。
凭证号格.innerText = '0001';
组织格.innerText = '样本组织';
assert.equal(动作({动作: '附件选中', 标识: 'gl_voucher', 类别: '列表', 任务}), null);
assert.deepEqual(选中值, []);
// 正文行键也刷新为目标 74 后才勾选，选中集恰为目标行键组，无其他凭证。
行.dataset.rowKey = '74';
assert.equal(动作({动作: '附件选中', 标识: 'gl_voucher', 类别: '列表', 任务}), null);
assert.deepEqual(选中值, [74, 75]);
assert.deepEqual(动作({动作: '附件选中', 标识: 'gl_voucher', 类别: '列表', 任务}), {完成: true});
assert.deepEqual(选中值, [74, 75]);
""")

    def test_勾选回调第三参数为操作行键且无无效键(self):
        self.运行前端测试(r"""
const 动作 = 加载('星瀚后台取数');
window.__星瀚页面接口 = 加载('星瀚页面接口')();
location = new URL('https://example.invalid/ierp/index.html?billFormId=gl_voucher');
const 选中值 = [];
let 第三参数 = null;
const 选框 = 节点('', {type: 'checkbox', checked: false, __reactFiberSample: {memoizedProps: {}, return: null}});
const 表格属性 = {
    primaryKey: r => r.rk,
    dataSource: [{rk: 74}, {rk: 75}],
    rowSelection: {value: 选中值, onChange(keys, 当前键, 操作行键) {
        第三参数 = 操作行键;
        选中值.length = 0;
        选中值.push(...keys);
        选框.checked = true;
    }}
};
选框.__reactFiberSample.return = {memoizedProps: 表格属性};
const 行 = 节点('', {dataset: {rowindex: '0', rowKey: '74'}, querySelector: s => ({
    'td[data-code="billno"]': 节点('0001'), 'td[data-code="org_name"]': 节点('样本组织'),
    'input[type="checkbox"]': 选框}[s])});
const 页码 = 节点('', {__reactFiberSample: {memoizedProps: {current: 1, pageSize: 100, total: 100, onChange() {}}}});
document = {querySelectorAll: s => ({'.kd-cq-pagination': [页码], 'tr[data-rowindex]': [行]}[s] || [])};
const 任务 = {组织: '样本组织', 账簿: '主账簿', 期间: '2026年11期', 凭证类型: '记字', 凭证号: '0001', 附件: '影像'};
window.__星瀚取数 = {
    列: {org_name: 0, booktype_name: 1, period_name: 2, vouchertype_name: 3, billno: 4, gl_voucher_id: 5, rk: 6},
    分段: new Map([[1, [['样本组织', '主账簿', '2026年11期', '记字', '0001', 'v1', 74],
                        ['样本组织', '主账簿', '2026年11期', '记字', '0001', 'v1', 75]]]])
};
assert.deepEqual(动作({动作: '附件定位', 标识: 'gl_voucher', 类别: '列表', 任务}), {完成: true});
assert.equal(动作({动作: '附件选中', 标识: 'gl_voucher', 类别: '列表', 任务}), null);
// 第三参数与页面原生复选框回调同型：本次操作的行键列表，不混入整行对象与无效键。
assert.deepEqual(第三参数, [74, 75]);
assert.deepEqual(选中值, [74, 75]);
assert.deepEqual(动作({动作: '附件选中', 标识: 'gl_voucher', 类别: '列表', 任务}), {完成: true});
""")

    def test_选行退改_非首屏真子集不得当作已选(self):
        # 独立复核反例 1：目标 [74,75,76] 非首屏，当前仅选 [74]，真子集不得当作已选完成。
        self.运行前端测试(r"""
const 后台 = 加载('星瀚后台取数');
window.__星瀚页面接口 = 加载('星瀚页面接口')();
location = new URL('https://example.invalid/ierp/index.html?billFormId=gl_voucher');
const 行键组 = [74, 75, 76];
const 选中值 = [74];
const 表格属性 = {
    primaryKey: r => r.rk,
    dataSource: [{rk: 74}, {rk: 75}, {rk: 76}, {rk: 99}],
    rowSelection: {value: 选中值, onChange(keys) {
        选中值.length = 0;
        选中值.push(...keys);
    }}
};
const 框 = 节点('', {__reactFiberSample: {memoizedProps: 表格属性}});
const 表体 = 节点('', {scrollTop: 0, dispatchEvent() {}, querySelector: s => s === 'td[data-code="billno"]' ? 节点('00104') :
    s === 'input[type="checkbox"]' ? 框 : null});
const 页码 = 节点('', {__reactFiberSample: {memoizedProps: {current: 1, pageSize: 100, total: 100, onChange() {}}}});
document = {querySelectorAll: s => s === '.kd-cq-pagination' ? [页码] :
    s === '.kd-table-body' ? [表体] : []};
const 任务 = {组织: '样本组织', 账簿: '主账簿', 期间: '2026年11期', 凭证类型: '记账凭证', 凭证号: '00104', 附件: '影像'};
const 调用 = (名, extra = {}) => 后台({动作: 名, 标识: 'gl_voucher', 类别: '列表', 任务, ...extra});
window.__星瀚取数 = {
    列: {org_name: 0, booktype_name: 1, period_name: 2, vouchertype_name: 3, billno: 4, gl_voucher_id: 5, rk: 6},
    分段: new Map([[1, 行键组.map(rk => ['样本组织', '主账簿', '2026年11期', '记账凭证', '00104', 'vid104', rk])]])
};
assert.deepEqual(调用('附件定位'), {完成: true});
// 目标行未卷入正文时先把选集纠偏到完整行键组，真子集不得提前通过。
assert.equal(调用('附件选中'), null);
assert.deepEqual(选中值, [74, 75, 76]);
// 虚拟滚动把目标行卷入正文后，正文行键与显示身份一致才确认。
const 行 = 节点('', {dataset: {rowindex: '0', rowKey: '74'}, querySelector: s => ({
    'td[data-code="billno"]': 节点('00104'), 'td[data-code="org_name"]': 节点('样本组织'),
    'input[type="checkbox"]': 框}[s])});
document.querySelectorAll = s => s === '.kd-cq-pagination' ? [页码] :
    s === '.kd-table-body' ? [表体] : s === 'tr[data-rowindex]' ? [行] : [];
assert.deepEqual(调用('附件选中'), {完成: true});
assert.deepEqual(选中值, [74, 75, 76]);
""")

    def test_选行退改_重复已选键必须重选(self):
        # 独立复核反例 2：目标 [74,75]，错误选集 [74,74] 不得按长度与逐项包含放行。
        self.运行前端测试(r"""
const 动作 = 加载('星瀚后台取数');
window.__星瀚页面接口 = 加载('星瀚页面接口')();
location = new URL('https://example.invalid/ierp/index.html?billFormId=gl_voucher');
const 选中值 = [74, 74];
const 表格属性 = {
    primaryKey: r => r.rk,
    dataSource: [{rk: 74}, {rk: 75}],
    rowSelection: {value: 选中值, onChange(keys) {
        选中值.length = 0;
        选中值.push(...keys);
    }}
};
const 选框 = 节点('', {type: 'checkbox', __reactFiberSample: {memoizedProps: 表格属性}});
const 行 = 节点('', {dataset: {rowindex: '0', rowKey: '74'}, querySelector: s => ({
    'td[data-code="billno"]': 节点('0001'), 'td[data-code="org_name"]': 节点('样本组织'),
    'input[type="checkbox"]': 选框}[s])});
const 页码 = 节点('', {__reactFiberSample: {memoizedProps: {current: 1, pageSize: 100, total: 100, onChange() {}}}});
document = {querySelectorAll: s => ({'.kd-cq-pagination': [页码], 'tr[data-rowindex]': [行]}[s] || [])};
const 任务 = {组织: '样本组织', 账簿: '主账簿', 期间: '2026年11期', 凭证类型: '记字', 凭证号: '0001', 附件: '影像'};
const 调用 = (名, extra = {}) => 动作({动作: 名, 标识: 'gl_voucher', 类别: '列表', 任务, ...extra});
window.__星瀚取数 = {
    列: {org_name: 0, booktype_name: 1, period_name: 2, vouchertype_name: 3, billno: 4, gl_voucher_id: 5, rk: 6},
    分段: new Map([[1, [['样本组织', '主账簿', '2026年11期', '记字', '0001', 'v1', 74],
                        ['样本组织', '主账簿', '2026年11期', '记字', '0001', 'v1', 75]]]])
};
assert.deepEqual(调用('附件定位'), {完成: true});
// 已选键重复即与目标键组不全等：先重选，不得凭长度放行。
assert.equal(调用('附件选中'), null);
assert.deepEqual(选中值, [74, 75]);
assert.deepEqual(调用('附件选中'), {完成: true});
assert.deepEqual(选中值, [74, 75]);
""")

    def test_选行退改_旧正文行键不符不得按行序放行(self):
        # 独立复核反例 3：模型与显示凭证号/组织和目标一致，但正文真实 rowKey 是 30 而目标 74。
        self.运行前端测试(r"""
const 动作 = 加载('星瀚后台取数');
window.__星瀚页面接口 = 加载('星瀚页面接口')();
location = new URL('https://example.invalid/ierp/index.html?billFormId=gl_voucher');
const 选中值 = [74, 75];
const 表格属性 = {
    primaryKey: r => r.rk,
    dataSource: [{rk: 74}, {rk: 75}],
    rowSelection: {value: 选中值, onChange(keys) {
        选中值.length = 0;
        选中值.push(...keys);
    }}
};
const 选框 = 节点('', {type: 'checkbox', __reactFiberSample: {memoizedProps: 表格属性}});
const 行 = 节点('', {dataset: {rowindex: '0', rowKey: '30'}, querySelector: s => ({
    'td[data-code="billno"]': 节点('0001'), 'td[data-code="org_name"]': 节点('样本组织'),
    'input[type="checkbox"]': 选框}[s])});
const 页码属性 = {current: 1, pageSize: 100, total: 100, onChange() {}};
const 页码 = 节点('', {__reactFiberSample: {memoizedProps: 页码属性}});
document = {querySelectorAll: s => ({'.kd-cq-pagination': [页码], 'tr[data-rowindex]': [行]}[s] || [])};
const 任务 = {组织: '样本组织', 账簿: '主账簿', 期间: '2026年11期', 凭证类型: '记字', 凭证号: '0001', 附件: '影像'};
const 调用 = (名, extra = {}) => 动作({动作: 名, 标识: 'gl_voucher', 类别: '列表', 任务, ...extra});
window.__星瀚取数 = {
    列: {org_name: 0, booktype_name: 1, period_name: 2, vouchertype_name: 3, billno: 4, gl_voucher_id: 5, rk: 6},
    分段: new Map([[1, [['样本组织', '主账簿', '2026年11期', '记字', '0001', 'v1', 74],
                        ['样本组织', '主账簿', '2026年11期', '记字', '0001', 'v1', 75]]]])
};
assert.deepEqual(调用('附件定位'), {完成: true});
// 旧页：页码不在目标页时不得选行。
页码属性.current = 2;
assert.equal(调用('附件选中'), null);
页码属性.current = 1;
// 正文真实 rowKey 与目标不一致：同号同组织也必须等待，不得按行序号放行。
assert.equal(调用('附件选中'), null);
assert.equal(调用('附件选中'), null);
// 正文真正刷新出目标行键后才确认。
行.dataset.rowKey = '74';
assert.deepEqual(调用('附件选中'), {完成: true});
""")

    def test_选行退改_定位诊断实际凭证号只记实际所见(self):
        # 诊断字段不得把目标号补在实际号里：定位失败时实际凭证号只留实际读到的值。
        self.运行前端测试(r"""
const 动作 = 加载('星瀚后台取数');
location = new URL('https://example.invalid/ierp/index.html?billFormId=gl_voucher');
document = {querySelectorAll: () => []};
const 任务 = {组织: '样本组织', 账簿: '主账簿', 期间: '2026年11期', 凭证类型: '记字', 凭证号: '0001',
    附件: '影像', 状态: ['已审核']};
window.__星瀚取数 = {
    列: {org_name: 0, booktype_name: 1, period_name: 2, billstatus: 3, vouchertype_name: 4, billno: 5, gl_voucher_id: 6, rk: 7},
    分段: new Map([[1, [['样本组织', '主账簿', '2026年11期', 'B', '记字', '0001', 'v1', 74]]]])
};
const 结果 = 动作({动作: '附件定位', 标识: 'gl_voucher', 类别: '列表', 任务});
assert.match(结果.错误 || '', /状态/);
assert.equal(结果.诊断.目标凭证号, '0001');
assert.equal(结果.诊断.实际凭证号, '');
assert.deepEqual(结果.诊断.实际行键, null);
""")

    def test_选行退改_行键跨页或缺失时定位隔离(self):
        self.运行前端测试(r"""
const 动作 = 加载('星瀚后台取数');
location = new URL('https://example.invalid/ierp/index.html?billFormId=gl_voucher');
document = {querySelectorAll: () => []};
const 任务 = {组织: '样本组织', 账簿: '主账簿', 期间: '2026年11期', 凭证类型: '记字', 凭证号: '0001', 附件: '影像'};
const 列 = {org_name: 0, booktype_name: 1, period_name: 2, vouchertype_name: 3, billno: 4, gl_voucher_id: 5, rk: 6};
const 定位 = 分段 => {
    window.__星瀚取数 = {列, 分段};
    return 动作({动作: '附件定位', 标识: 'gl_voucher', 类别: '列表', 任务});
};
// 目标凭证的分录行跨页：单页正文无法核对完整选集，须带原因隔离，不得默认取齐。
const 跨页 = 定位(new Map([[1, [['样本组织', '主账簿', '2026年11期', '记字', '0001', 'v1', 74]]],
                        [2, [['样本组织', '主账簿', '2026年11期', '记字', '0001', 'v1', 75]]]]));
assert.match(跨页.错误 || '', /跨页/);
assert.deepEqual(跨页.诊断.实际行键, ['74', '75']);
// 行键缺失或重复：无法安全勾选目标行，同样带原因隔离。
const 无键 = 定位(new Map([[1, [['样本组织', '主账簿', '2026年11期', '记字', '0001', 'v1', undefined]]]]));
assert.match(无键.错误 || '', /行键/);
assert.deepEqual(无键.诊断.实际行键, ['undefined']);
assert.equal(无键.诊断.实际凭证号, '');
""")

    def test_附件失败记录附结构化诊断(self):
        from contextlib import redirect_stderr
        from io import StringIO
        from 星瀚查账 import 会话, main

        诊断 = {"目标凭证号": "0001", "实际凭证号": "00321", "页码": 3, "预期行键": ["74", "75"],
              "实际行键": ["30"], "无效键个数": 1, "页面隐藏": False}

        # 页面动作返回 {错误, 诊断} 时，会话把诊断随错误透传。
        with patch("星瀚查账.启动命令", return_value=[]):
            浏览 = 会话("https://example.invalid/ierp/", None)
        with patch.object(浏览, "浏览器", return_value={"错误": "当次结果未唯一定位到指定凭证", "诊断": 诊断}):
            with self.assertRaisesRegex(ValueError, "当次结果未唯一定位") as 错误:
                浏览.页面("附件定位", 任务={}, 标识="gl_voucher", 类别="列表")
        self.assertEqual(错误.exception.诊断, 诊断)

        # 等待超时时保留最后一次结构化诊断。
        def 页面桩(动作, **参数):
            if 动作 == "附件诊断":
                return {"完成": True, "诊断": 诊断}
            return None

        with patch("星瀚查账.monotonic", side_effect=[0, 200]), patch("星瀚查账.sleep"), \
             patch.object(浏览, "页面", side_effect=页面桩):
            with self.assertRaisesRegex(ValueError, "网页没有确认完成「附件选中」") as 超时:
                浏览.等待("附件选中", 任务={}, 标识="gl_voucher", 类别="列表")
        self.assertEqual(超时.exception.诊断, 诊断)

        # 批内失败记录写入阶段与诊断键，不含凭据或下载地址。
        def 执行(浏览, 任务, *参数):
            失败 = ValueError("当次结果未唯一定位到指定凭证")
            失败.诊断 = dict(诊断)
            raise 失败

        任务 = {"功能": "凭证", "组织": "样本组织", "账簿": "主账簿", "期间": "2026年11期",
              "凭证类型": "记字", "凭证号": "0001", "附件": "影像", "日期预设": "上一期"}
        with TemporaryDirectory() as 临时目录:
            状态, 记录, _, _ = self.运行单任务批次(Path(临时目录), 任务, "https://example.invalid/ierp/", 执行)
        self.assertEqual(状态, 1)
        写入诊断 = 记录[-1]["诊断"]
        self.assertEqual(set(写入诊断), {"阶段", *诊断})
        self.assertEqual(写入诊断["阶段"], "执行任务")
        for 键, 值 in 诊断.items():
            self.assertEqual(写入诊断[键], 值)
        self.assertNotIn("http", json.dumps(写入诊断, ensure_ascii=False))
        self.assertNotIn("令牌", json.dumps(写入诊断, ensure_ascii=False))

    def 模拟会话子进程(self):
        """模拟 OpenCLI 子进程：按 targetId 记录标签、地址导航与关闭，返回 (子进程, 记录)。"""
        from subprocess import CompletedProcess

        记录 = {"新建": [], "导航": [], "关闭": [], "租约": 0, "标签地址": {},
              "会话": {"新建": [], "关标": [], "租约": []}}

        def 子进程(命令, **参数):
            末段 = 命令[命令.index("--window") + 2:]
            会话名 = 命令[命令.index("--session") + 1] if "--session" in 命令 else ""
            if "windows.getAll" in 命令:
                数据 = [{"id": 1, "tabs": []}]
            elif 末段[:2] == ["tab", "new"]:
                页 = f"标签{len(记录['新建']) + 1}"
                记录["新建"].append((页, 末段[-1]))
                记录["会话"]["新建"].append((会话名, 页))
                记录["标签地址"][页] = 末段[-1]
                数据 = {"page": 页}
            elif 末段[:2] == ["eval", "--tab"] and 末段[-1] == "location.href":
                数据 = 记录["标签地址"].get(末段[2])
            elif 末段[:2] == ["eval", "--tab"] and "location.href =" in 末段[-1]:
                记录["标签地址"][末段[2]] = json.loads(末段[-1].split("=", 1)[1].strip())
                记录["导航"].append((末段[2], 记录["标签地址"][末段[2]]))
                数据 = None
            elif 末段[:2] == ["tab", "close"]:
                记录["关闭"].append(末段[2])
                记录["会话"]["关标"].append((会话名, 末段[2]))
                记录["标签地址"].pop(末段[2], None)
                数据 = None
            elif 末段[0] == "close":
                记录["租约"] += 1
                记录["会话"]["租约"].append(会话名)
                数据 = None
            else:
                数据 = None
            return CompletedProcess(命令, 0, json.dumps({"ok": True, "data": 数据}), "")

        return 子进程, 记录

    def test_批量列表标签整批复用(self):
        from contextlib import redirect_stderr
        from io import StringIO
        from 星瀚查账 import main, 功能

        子进程, 记录 = self.模拟会话子进程()
        组织序 = []

        def 执行(浏览, 任务, *参数):
            浏览.打开(*功能[任务["功能"]])
            浏览.当前页面 = None
            组织序.append(任务["组织"])
            return {"专用结果": "样本业务完成"}

        with TemporaryDirectory() as 目录:
            路径 = Path(目录)
            清单 = 路径 / "样本任务.json"
            输入 = [{"功能": "科目余额表", "组织": 组织, "期间": "1999年3期"}
                  for 组织 in ("样本甲", "样本乙", "样本丙")]
            清单.write_text(json.dumps(输入, ensure_ascii=False), encoding="utf-8")
            参数 = ["星瀚查账.py", "--入口", "https://example.invalid/ierp/", "--配置", "样本配置",
                  "--任务", str(清单), "--输出目录", 目录]
            with (patch.object(sys, "argv", 参数), patch.object(sys, "stdout"), redirect_stderr(StringIO()),
                  patch("星瀚查账.启动命令", return_value=["样本OpenCLI"]),
                  patch("星瀚查账.run", side_effect=子进程), patch("星瀚查账.执行一项", side_effect=执行)):
                状态 = main()
        self.assertEqual(状态, 0)
        self.assertEqual(组织序, ["样本甲", "样本乙", "样本丙"])
        # 三项任务只开一个列表标签，任务间不关闭；批末 finally 才关闭自有标签并释放租约。
        self.assertEqual(len(记录["新建"]), 1)
        self.assertEqual(记录["关闭"], [记录["新建"][0][0]])
        self.assertEqual(记录["租约"], 1)
        self.assertIn("formId=gl_rpt_accountbalance", 记录["新建"][0][1])

    def test_影像查看页独立标签换地址导航(self):
        from base64 import b64encode
        from 星瀚查账 import 会话, 下载凭证影像

        子进程, 记录 = self.模拟会话子进程()
        with patch("星瀚查账.启动命令", return_value=["样本OpenCLI"]), \
             patch("星瀚查账.run", side_effect=子进程):
            浏览 = 会话("https://example.invalid/ierp/", "样本配置")
            浏览.打开("gl_voucher", "列表")
            列表页 = 浏览.页
            内容 = 样本图片("JPEG")
            地址组 = {"甲": "https://viewer.example.invalid/imgsys-web/third/imgapprove/?userKey=甲",
                    "乙": "https://viewer.example.invalid/imgsys-web/third/imgapprove/?userKey=乙"}
            当前链接 = {"值": 地址组["甲"]}
            下载组 = []

            def 等待辅助(类别, 动作, **参数):
                if 动作 == "查影像链接":
                    return {"地址": 当前链接["值"]}
                if 动作 == "列影像文件":
                    return {"文件": [{"标识": "甲", "文件ID": "甲", "原名": "样本.jpg", "类型": "jpg"}]}
                assert 动作 == "下载影像"
                下载组.append(参数["文件ID"])
                return {"大小": len(内容)}

            def 辅助动作(类别, 动作, *, 起点, 块大小):
                return {"内容": b64encode(内容[起点:起点 + 块大小]).decode()}

            任务甲 = {**self.附件任务, "凭证号": "00123", "下载原件": True, "附件": "影像"}
            任务乙 = {**self.附件任务, "凭证号": "00124", "下载原件": True, "附件": "影像"}
            with patch.object(浏览, "等待辅助", side_effect=等待辅助), \
                 patch.object(浏览, "辅助动作", side_effect=辅助动作), \
                 patch("星瀚查账.会话", side_effect=AssertionError("附件链不得另起会话")):
                with TemporaryDirectory() as 临时目录:
                    根 = Path(临时目录)
                    结果甲 = 下载凭证影像(浏览, 任务甲, 根, {})
                    self.assertEqual(下载组, ["甲"])
                    当前链接["值"] = 地址组["乙"]
                    结果乙 = 下载凭证影像(浏览, 任务乙, 根, {})
                    self.assertEqual(下载组, ["甲", "甲"])
                    self.assertTrue(Path(结果甲["原件清单"][0]["文件"]).is_file())
                    self.assertTrue(Path(结果乙["原件清单"][0]["文件"]).is_file())
        # 列表标签全程未关；影像查看页只开一次，第二张凭证换地址导航复用。
        查看页组 = [页 for 页, 地址 in 记录["新建"] if "imgsys-web" in 地址]
        self.assertEqual(len(查看页组), 1)
        self.assertEqual(记录["导航"], [(查看页组[0], 地址组["乙"])])
        self.assertEqual((浏览.列表页, 浏览.页), (列表页, 列表页))
        self.assertIn(列表页, 记录["标签地址"])
        self.assertFalse([页 for 页, _ in 记录["关闭"]])

    def test_查看页标签超限先关最早非列表标签(self):
        from 星瀚查账 import 会话

        子进程, 记录 = self.模拟会话子进程()
        with patch("星瀚查账.启动命令", return_value=["样本OpenCLI"]), \
             patch("星瀚查账.run", side_effect=子进程):
            浏览 = 会话("https://example.invalid/ierp/", "样本配置")
            浏览.打开("gl_voucher", "列表")
            列表页 = 浏览.页
            for 序号 in range(5):
                地址 = f"https://viewer{序号}.example.invalid/imgsys-web/third/imgapprove/?userKey={序号}"
                浏览.查看页(f"查看类{序号}", 地址)
        # 第 4、5 个自有标签开出时最早的两个非列表标签被关，列表标签保留，总数回到上限 4。
        自有页组 = [页 for 页, _ in 记录["新建"]]
        self.assertEqual(记录["关闭"], 自有页组[1:3])
        self.assertEqual(浏览.自有标签, [列表页, 自有页组[3], 自有页组[4], 自有页组[5]])
        self.assertNotIn("查看类0", 浏览.查看标签)
        self.assertNotIn("查看类1", 浏览.查看标签)
        self.assertEqual(浏览.查看标签["查看类4"], 自有页组[5])

    def test_浏览器命令错误保留具体信息(self):
        # OpenCLI 错误信封官方含 message/hint：不得只留代码把具体原因丢掉。
        from subprocess import CompletedProcess
        from 星瀚查账 import 会话

        with patch("星瀚查账.启动命令", return_value=["样本OpenCLI"]):
            浏览 = 会话("https://example.invalid/ierp/", "样本配置")
        输出 = json.dumps({"ok": False, "error": {"code": "unknown_error",
            "message": "Target tab 标签9 is not part of the current browser session.",
            "hint": "re-run opencli browser tab list"}}, ensure_ascii=False)
        with patch("星瀚查账.run", return_value=CompletedProcess([], 0, 输出, "")):
            with self.assertRaisesRegex(ValueError, "not part of the current browser session") as 错误:
                浏览.浏览器("eval", "--tab", "标签9", "1")
        self.assertIn("unknown_error", str(错误.exception))
        self.assertIn("tab list", str(错误.exception))

    def test_浏览器错误信息脱敏保留实质(self):
        # 错误原文保留报错实质，但网址查询串、签名与凭据值必须打码。
        from subprocess import CompletedProcess
        from 星瀚查账 import 会话

        with patch("星瀚查账.启动命令", return_value=["样本OpenCLI"]):
            浏览 = 会话("https://example.invalid/ierp/", "样本配置")
        输出 = json.dumps({"ok": False, "error": {"code": "unknown_error", "message":
            "Target tab 页面9 is not part of the current browser session. "
            "Source https://portal.example.invalid/ierp/index.html?billFormId=gl_voucher&userKey=签名值SIGN123 "
            "and https://账放:密码值@example.invalid/x?q=1", "hint": "re-run tab list"}}, ensure_ascii=False)
        with patch("星瀚查账.run", return_value=CompletedProcess([], 0, 输出, "")):
            with self.assertRaises(ValueError) as 错误:
                浏览.浏览器("eval", "--tab", "页面9", "1")
        文本 = str(错误.exception)
        self.assertIn("not part of the current browser session", 文本)
        self.assertIn("portal.example.invalid/ierp/index.html", 文本)
        self.assertIn("userKey=***", 文本)
        self.assertNotIn("签名值SIGN123", 文本)
        self.assertNotIn("密码值", 文本)
        self.assertIn("***@example.invalid", 文本)
        self.assertIn("tab list", 文本)

    def test_查看页子会话独立持有且批末全量回收(self):
        # 列表批次单独持有列表会话；查看页用独立子会话，批末标签与会话租约逐一实质回收。
        from 星瀚查账 import 会话

        子进程, 记录 = self.模拟会话子进程()
        with patch("星瀚查账.启动命令", return_value=["样本OpenCLI"]), \
             patch("星瀚查账.run", side_effect=子进程):
            浏览 = 会话("https://example.invalid/ierp/", "样本配置")
            浏览.打开("gl_voucher", "列表")
            列表页 = 浏览.页
            列表会话 = 浏览.前缀[2]
            查看页 = 浏览.查看页("凭证影像", "https://viewer.example.invalid/imgsys-web/third/imgapprove/?userKey=甲")
            查看会话 = 浏览.子会话前缀组["凭证影像"][2]
            self.assertNotEqual(列表会话, 查看会话)
            # 每个标签由自己的会话新建，列表会话不因查看页而变化。
            self.assertEqual(记录["会话"]["新建"], [(列表会话, 列表页), (查看会话, 查看页)])
            浏览.关闭()
        # 批末：自有标签按归属会话关闭，列表会话与子会话租约全部释放。
        self.assertEqual(记录["关闭"], [列表页, 查看页])
        self.assertEqual(sorted(记录["会话"]["关标"]), sorted([(列表会话, 列表页), (查看会话, 查看页)]))
        self.assertEqual(sorted(记录["会话"]["租约"]), sorted([列表会话, 查看会话]))
        self.assertEqual((浏览.页, 浏览.自有标签, 浏览.查看标签), (None, [], {}))

    def test_冷启动隔离桌面唤起参数与自有资源清理(self):
        # 冷启动在自建隔离桌面一次启动（实际落桌由 Win32 实进程用例验证），参数与真机实证一致；
        # Edge 在运行时绝不重启；失败整批只标记一次；退出清理只作用于自建桌面与自建进程。
        from contextlib import redirect_stderr
        from io import StringIO
        from subprocess import CompletedProcess
        from 星瀚查账 import main

        def 运行唤起批次(唤起后仍离线=False, 进程在线=False, 进程常驻=True):
            创建记录, 启动记录, 关闭记录, 释放记录, 地址表 = [], [], [], [], {}
            桌面名, 桌面句柄 = "XinghanAudit_隔离桌面样本", object()

            def 创建桌面():
                创建记录.append(桌面名)
                return 桌面名, 桌面句柄

            def 子进程(命令, **参数):
                if "windows.getAll" in 命令:
                    在线 = bool(启动记录) and not 唤起后仍离线
                    out = ({"ok": True, "data": [{"id": 1, "tabs": []}]} if 在线
                           else {"ok": False, "error": {"code": "profile_disconnected"}})
                elif 命令[-2:] == ["profile", "list"]:
                    在线 = bool(启动记录) and not 唤起后仍离线
                    out = {"ok": True, "data": {"profiles": [
                        {"contextId": "样本配置", "alias": "样本配置", "connected": 在线}]}}
                elif 命令[-3:-1] == ["tab", "new"]:
                    地址表["样本自建页"] = 命令[-1]
                    out = {"ok": True, "data": {"page": "样本自建页"}}
                elif "location.href =" in 命令[-1]:
                    地址表[命令[命令.index("--tab") + 1]] = json.loads(命令[-1].split("=", 1)[1].strip())
                    out = {"ok": True, "data": None}
                elif 命令[-1] == "location.href":
                    out = {"ok": True, "data": 地址表.get(命令[命令.index("--tab") + 1])}
                else:
                    out = {"ok": True, "data": None}
                return CompletedProcess(命令, 0, json.dumps(out), "")

            def 执行(浏览, 任务, *参数):
                return {"专用结果": "样本业务完成"}

            日志 = StringIO()
            with TemporaryDirectory() as 目录:
                清单 = Path(目录) / "唤起任务.json"
                输入 = [{"功能": "科目余额表", "组织": 组织, "期间": "1999年3期"}
                      for 组织 in ("样本甲", "样本乙")]
                清单.write_text(json.dumps(输入, ensure_ascii=False), encoding="utf-8")
                参数 = ["星瀚查账.py", "--入口", "https://example.invalid/ierp/", "--配置", "样本配置",
                      "--任务", str(清单), "--输出目录", 目录]
                用户数据 = Path(目录) / "UserData"
                用户数据.mkdir()
                (用户数据 / "Local State").write_text(json.dumps(
                    {"profile": {"info_cache": {"Default": {"name": "Default"}}}}), encoding="utf-8")
                (用户数据 / "Default").mkdir()

                class 假进程标识:
                    def __init__(self, 常驻):
                        self.常驻 = 常驻
                        self.pid = 4321
                        self.已结束 = False

                    def poll(self):
                        return None if self.常驻 else 0

                    def 结束(self):
                        # 关闭()只关闭本次创建进程保留的句柄，必须能作用到同一份归属标识。
                        self.已结束 = True

                def 假创建进程(可执行, 参数组, 桌面名):
                    启动记录.append(([str(可执行), *参数组], 桌面名))
                    return 假进程标识(进程常驻), None

                时钟 = [0]

                def 假睡眠(秒数):
                    if isinstance(秒数, (int, float)):
                        时钟[0] += 秒数

                with (patch.object(sys, "argv", 参数), patch.object(sys, "stdout"), redirect_stderr(日志),
                      patch("星瀚查账.启动命令", return_value=["样本OpenCLI"]),
                      patch("星瀚查账.浏览器进程在线", return_value=进程在线),
                      patch("星瀚查账.边缘用户数据目录", return_value=用户数据),
                      patch("星瀚查账.注册浏览器路径", return_value=Path("C:/样本/Microsoft/Edge/msedge.exe")),
                      patch("星瀚查账.创建后台桌面", side_effect=创建桌面),
                      patch("星瀚查账.隔离桌面创建进程", side_effect=假创建进程),
                      patch("星瀚查账.请求关闭桌面进程",
                            side_effect=lambda 句, 标识: 关闭记录.append((句, 标识))),
                      patch("星瀚查账.释放后台桌面", side_effect=lambda 句: 释放记录.append(句)),
                      patch("星瀚查账.run", side_effect=子进程),
                      patch("星瀚查账.monotonic", side_effect=lambda: 时钟[0]),
                      patch("星瀚查账.sleep", side_effect=假睡眠),
                      patch("星瀚查账.执行一项", side_effect=执行)):
                    状态 = main()
                记录 = [json.loads(行) for 行 in
                      (Path(目录) / "星瀚任务清单.jsonl").read_text(encoding="utf-8").splitlines()]
            return 状态, 记录, 创建记录, 启动记录, 关闭记录, 释放记录, 桌面句柄

        # 冷启动成功：只建一次隔离桌面、只启动一次，参数与真机实证一致，整批完成。
        状态, 记录, 创建, 启动, 关闭, 释放, 句柄 = 运行唤起批次()
        self.assertEqual(状态, 0)
        self.assertEqual(创建, ["XinghanAudit_隔离桌面样本"])
        self.assertEqual(len(启动), 1)
        参数, 桌面名 = 启动[0]
        self.assertEqual(参数[0], str(Path("C:/样本/Microsoft/Edge/msedge.exe")))
        self.assertIn("--profile-directory=Default", 参数)
        self.assertIn("--no-first-run", 参数)
        self.assertIn("--new-window", 参数)
        self.assertIn("https://example.invalid/ierp/", 参数)
        # 启动目标就是本次自建桌面（实际落桌由 Win32 实进程用例验证）。
        self.assertEqual(桌面名, "XinghanAudit_隔离桌面样本")
        self.assertEqual([项["状态"] for 项 in 记录], ["已归档且完整", "已归档且完整"])
        # 退出清理只作用于自建桌面与自建进程，且各恰好一次。
        self.assertEqual(len(关闭), 1)
        self.assertIs(关闭[0][0], 句柄)
        self.assertEqual(关闭[0][1].pid, 4321)
        self.assertTrue(关闭[0][1].已结束)
        self.assertEqual(释放, [句柄])

        # 启动后进程退出（无法常驻）：明确报障、整批只标记一次，剩余项保留「未执行」。
        状态, 记录, 创建, 启动, 关闭, 释放, 退出句柄 = 运行唤起批次(进程常驻=False)
        self.assertEqual(状态, 1)
        self.assertEqual(len(创建), 1)
        self.assertEqual(len(启动), 1)
        self.assertIn("进程已退出", 记录[0]["停批"])
        self.assertEqual(记录[1]["状态"], "未执行")
        self.assertEqual(len(关闭), 1)
        self.assertIs(关闭[0][0], 退出句柄)
        self.assertTrue(关闭[0][1].已结束)
        self.assertEqual(释放, [退出句柄])

        # 已创建进程但工作配置未在限时内连接：同样按已登记的原生进程标识回收，不得遗留。
        状态, 记录, 创建, 启动, 关闭, 释放, 离线句柄 = 运行唤起批次(唤起后仍离线=True)
        self.assertEqual(状态, 1)
        self.assertEqual(创建, ["XinghanAudit_隔离桌面样本"])
        self.assertEqual(len(启动), 1)
        self.assertIn("未在预期时间内连接", 记录[0]["停批"])
        self.assertEqual(记录[1]["状态"], "未执行")
        self.assertEqual(len(关闭), 1)
        self.assertIs(关闭[0][0], 离线句柄)
        self.assertTrue(关闭[0][1].已结束)
        self.assertEqual(释放, [离线句柄])

        # Edge 正在运行（配置未连接）：不建桌面、不启动、不重启，原窗口完全不受影响。
        状态, 记录, 创建, 启动, 关闭, 释放, _ = 运行唤起批次(进程在线=True)
        self.assertEqual(状态, 1)
        self.assertEqual(创建, [])
        self.assertEqual(启动, [])
        self.assertIn("正在运行", 记录[0]["停批"])
        self.assertIn("不重启", 记录[0]["停批"])
        self.assertEqual(记录[1]["状态"], "未执行")
        self.assertEqual(关闭, [])
        self.assertEqual(释放, [])

    def test_隔离桌面实进程落在新建桌面(self):
        # 真 Win32 实证：CreateProcessW 的真实 STARTUPINFOW.lpDesktop 把子进程放到新建桌面。
        # 子进程只读自身 GetThreadDesktop 的 UOI_NAME 写回，父进程比对等于新桌面名；
        # 全程无窗口、只起一个 Python 小进程，不碰 Edge。
        from time import monotonic, sleep
        from 星瀚查账 import 创建后台桌面, 隔离桌面创建进程, 释放后台桌面

        子脚本 = '''
import ctypes, sys
from ctypes import wintypes
u = ctypes.windll.user32
u.GetThreadDesktop.restype = wintypes.HANDLE
u.GetThreadDesktop.argtypes = [wintypes.DWORD]
u.GetUserObjectInformationW.argtypes = [wintypes.HANDLE, ctypes.c_int, wintypes.LPVOID,
                                        wintypes.DWORD, ctypes.POINTER(wintypes.DWORD)]
句柄 = u.GetThreadDesktop(u.GetCurrentThreadId())
缓冲 = ctypes.create_unicode_buffer(256)
长度 = wintypes.DWORD()
u.GetUserObjectInformationW(句柄, 2, 缓冲, ctypes.sizeof(缓冲), ctypes.byref(长度))
open(sys.argv[1], "w", encoding="utf-8").write(缓冲.value)
'''
        with TemporaryDirectory() as 目录:
            回执 = Path(目录) / "桌面名.txt"
            脚本 = Path(目录) / "读桌面.py"
            脚本.write_text(子脚本, encoding="utf-8")
            桌面名, 句柄 = 创建后台桌面()
            self.assertTrue(桌面名)
            标识 = None
            try:
                标识, 失败码 = 隔离桌面创建进程(sys.executable, [str(脚本), str(回执)], 桌面名)
                self.assertTrue(标识, f"CreateProcessW 失败：{失败码}")
                截止 = monotonic() + 20
                while monotonic() < 截止 and 标识.poll() is None:
                    sleep(0.2)
                self.assertEqual(标识.poll(), 0, "子进程未在预期时间内退出")
                self.assertEqual(回执.read_text(encoding="utf-8"), 桌面名)
            finally:
                if 标识:
                    标识.结束()
                释放后台桌面(句柄)

    def test_票面读取复用批内会话(self):
        from 星瀚查账 import 保存发票票面

        PDF = 样本PDF()

        class 票面页面:
            入口 = "https://example.invalid/ierp/"
            配置 = ["--profile", "样本配置"]
            页 = "列表"

            def __init__(self):
                self.查看记录 = []

            def 查看页(self, 类别, 地址):
                self.查看记录.append((类别, 地址))
                self.页 = "票面页"
                return self.页

            def 回列表页(self):
                self.页 = "列表"

            def 等待辅助(self, 类别, 动作, **参数):
                if 动作 == "读取发票清单":
                    return {"票号": ["00001"]}
                if 动作 == "打开票面":
                    return {"地址": "https://viewer.example.invalid/rpa/free/preview/sample"}
                if 动作 == "下载票面":
                    return {"格式": "pdf", "大小": len(PDF)}
                assert 动作 == "关闭票面"
                return {"完成": True}

            def 辅助动作(self, 类别, 动作, *, 起点):
                return {"内容": b64encode(PDF[起点:起点 + 256 * 1024]).decode()}

        浏览 = 票面页面()
        任务 = {**self.附件任务, "附件": "发票", "保存票面": True}
        with TemporaryDirectory() as 临时目录, patch("星瀚查账.会话", side_effect=AssertionError("票面读取不得另起会话")):
            项, = 保存发票票面(浏览, 任务, Path(临时目录), {})["票面清单"]
            # 票面在批内自有查看页打开并读取，没有创建第二个会话或配置。
            self.assertEqual(浏览.查看记录, [("发票票面", "https://viewer.example.invalid/rpa/free/preview/sample")])
            self.assertEqual(浏览.页, "列表")
            self.assertEqual(项["来源"], "网页票面 PDF")
            self.assertEqual(项["来源主机"], "viewer.example.invalid")
            self.assertEqual(Path(项["文件"]).read_bytes(), PDF)

    def test_跨期序时账接线校验与原生字节落盘(self):
        from subprocess import CompletedProcess
        from 星瀚查账 import main, 校验任务

        任务 = 校验任务({"功能": "跨期序时账", "组织": "样本组织", "账簿": "主账簿",
                    "起日": "2026-01-01", "止日": "2026-12-31"})
        self.assertEqual((任务["功能"], 任务["状态"]), ("跨期序时账", "全部"))
        for 坏, 关键 in (
                ({"组织": "样本组织", "起日": "2026-01-01", "止日": "2026-12-31"}, "账簿"),
                ({"组织": "样本组织", "账簿": "主账簿", "起日": "2026-12-01", "止日": "2026-01-01"}, "晚于"),
                ({"组织": "样本组织", "账簿": "主账簿", "起日": "2026-01-01", "止日": "2026-12-31",
                  "期间": "2026年1期"}, "未支持")):
            with self.subTest(坏=坏), self.assertRaisesRegex(ValueError, 关键):
                校验任务({"功能": "跨期序时账", **坏})
        原生 = 样本工作簿(("核算组织", "账簿"), ("样本组织", "主账簿"))
        调用 = {}

        def 导出(浏览, 任务, *参数):
            调用["任务"] = 任务
            return {"文件内容": 原生, "total": 1, "列数": 2,
                  "行数依据": "页面分页total与原生文件数据行数核对一致", "证据": {"列表总数": 1}}

        地址表 = {}

        def 子进程(命令, **参数):
            if "windows.getAll" in 命令:
                数据 = []
            elif 命令[-3:-1] == ["tab", "new"]:
                地址表["样本自建页"] = 命令[-1]
                数据 = {"page": "样本自建页"}
            elif "location.href =" in 命令[-1]:
                地址表[命令[命令.index("--tab") + 1]] = json.loads(命令[-1].split("=", 1)[1].strip())
                数据 = None
            elif 命令[-1] == "location.href":
                数据 = 地址表.get(命令[命令.index("--tab") + 1])
            else:
                数据 = None
            return CompletedProcess(命令, 0, json.dumps({"ok": True, "data": 数据}), "")

        with TemporaryDirectory() as 目录:
            清单 = Path(目录) / "跨期任务.json"
            清单.write_text(json.dumps([{"功能": "跨期序时账", "组织": "样本组织", "账簿": "主账簿",
                                   "起日": "2026-01-01", "止日": "2026-12-31"}], ensure_ascii=False),
                          encoding="utf-8")
            参数 = ["星瀚查账.py", "--入口", "https://example.invalid/ierp/", "--配置", "样本配置",
                  "--任务", str(清单), "--输出目录", 目录]
            with (patch.object(sys, "argv", 参数), patch.object(sys, "stdout"),
                  patch("星瀚查账.启动命令", return_value=["样本OpenCLI"]),
                  patch("星瀚查账.run", side_effect=子进程),
                  patch("星瀚原生序时账.跨期序时账导出", side_effect=导出)):
                状态 = main()
            记录 = [json.loads(行) for 行 in
                  (Path(目录) / "星瀚任务清单.jsonl").read_text(encoding="utf-8").splitlines()]
            self.assertEqual(状态, 0)
            self.assertEqual(调用["任务"]["功能"], "跨期序时账")
            self.assertEqual(记录[0]["状态"], "已归档且完整")
            self.assertEqual(记录[0]["行数"], 1)
            self.assertEqual(记录[0]["证据"], {"列表总数": 1})
            # 原生字节按原样另存，不裁列不合并。
            落盘 = Path(记录[0]["文件"])
            self.assertEqual(落盘.read_bytes(), 原生)
            self.assertIn("跨期序时账", 落盘.name)

    def test_抽凭清单接线读取与批末回填(self):
        import types
        from contextlib import redirect_stderr
        from io import StringIO
        from subprocess import CompletedProcess
        from 星瀚查账 import main

        调用 = {"读": [], "回填": []}
        映射 = {"样本行": [2, 3]}
        清单任务 = [{"功能": "凭证", "组织": "样本甲", "账簿": "主账簿", "期间": "2026年1期",
                  "凭证类型": "记字", "凭证号": "0001", "附件": "影像", "下载原件": True, "日期预设": "上一期"},
                 {"功能": "凭证", "组织": "样本甲", "账簿": "主账簿", "期间": "2026年1期",
                  "凭证类型": "记字", "凭证号": "0001", "附件": "发票", "保存票面": True, "日期预设": "上一期"}]
        模块 = types.ModuleType("星瀚抽凭清单")
        模块.读取抽凭清单 = lambda 路径: (调用["读"].append(Path(路径)), (清单任务, 映射))[1]
        模块.回填抽凭清单 = lambda 路径, 回填映射, 输出目录, *, 入口="": 调用["回填"].append(
            (Path(路径), 回填映射, Path(输出目录), 入口))

        地址表 = {}

        def 子进程(命令, **参数):
            if "windows.getAll" in 命令:
                out = {"ok": True, "data": [{"id": 1, "tabs": []}]}
            elif 命令[-3:-1] == ["tab", "new"]:
                地址表["样本自建页"] = 命令[-1]
                out = {"ok": True, "data": {"page": "样本自建页"}}
            elif "location.href =" in 命令[-1]:
                地址表[命令[命令.index("--tab") + 1]] = json.loads(命令[-1].split("=", 1)[1].strip())
                out = {"ok": True, "data": None}
            elif 命令[-1] == "location.href":
                out = {"ok": True, "data": 地址表.get(命令[命令.index("--tab") + 1])}
            else:
                out = {"ok": True, "data": None}
            return CompletedProcess(命令, 0, json.dumps(out), "")

        def 执行(浏览, 任务, *参数):
            浏览.当前页面 = None
            return {"专用结果": "取得 1 份凭证影像原件，0 项未取得"}

        日志 = StringIO()
        with TemporaryDirectory() as 目录:
            抽凭清单 = Path(目录) / "样本清单.xlsx"
            抽凭清单.write_bytes("样本".encode())
            参数 = ["星瀚查账.py", "--入口", "https://example.invalid/ierp/", "--配置", "样本配置",
                  "--抽凭清单", str(抽凭清单), "--输出目录", 目录]
            with (patch.dict(sys.modules, {"星瀚抽凭清单": 模块}), patch.object(sys, "argv", 参数),
                  patch.object(sys, "stdout"), redirect_stderr(日志),
                  patch("星瀚查账.启动命令", return_value=["样本OpenCLI"]),
                  patch("星瀚查账.run", side_effect=子进程), patch("星瀚查账.执行一项", side_effect=执行)):
                状态 = main()
            记录 = [json.loads(行) for 行 in
                  (Path(目录) / "星瀚任务清单.jsonl").read_text(encoding="utf-8").splitlines()]
            # 模块未就位时入口明确报错，不静默回落到 --任务。
            参数缺 = ["星瀚查账.py", "--入口", "https://example.invalid/ierp/", "--配置", "样本配置",
                   "--抽凭清单", str(抽凭清单), "--输出目录", 目录]
            缺日志 = StringIO()
            with (patch.dict(sys.modules, {"星瀚抽凭清单": None}), patch.object(sys, "argv", 参数缺),
                  patch.object(sys, "stdout"), redirect_stderr(缺日志)):
                with self.assertRaises(SystemExit) as 退出:
                    main()
        self.assertEqual(状态, 0)
        self.assertEqual(调用["读"], [抽凭清单])
        self.assertEqual([项["状态"] for 项 in 记录], ["已归档且完整", "已归档且完整"])
        self.assertEqual(调用["回填"], [(抽凭清单, 映射, Path(目录), "https://example.invalid/ierp/")])
        self.assertEqual(退出.exception.code, 2)
        self.assertIn("并行专属模块尚未就位", 缺日志.getvalue())

    def test_同批同凭证只查询定位一次(self):
        from 星瀚查账 import 执行一项

        class 计数页面:
            入口 = "https://example.invalid/ierp/"

            def __init__(self):
                self.页 = "列表标签"
                self.已定位 = None
                self.调用 = []

            def 打开(self, 标识, 类别):
                self.调用.append("打开")

            def 等待(self, 动作, **参数):
                self.调用.append("等待" + 动作)
                if 动作 == "准备":
                    return {"完成": True, "待设置": []}
                if 动作 == "进度":
                    return {"完成": True, "下一页": None}
                return {"完成": True}

            def 页面(self, 动作, **参数):
                self.调用.append("页面" + 动作)
                if 动作 == "结果":
                    return {"total": 1, "columns": [["billno", "凭证号"]], "rows": [["0001"]]}
                return {"完成": True}

        浏览 = 计数页面()
        任务 = {"功能": "凭证", "组织": "样本组织", "账簿": "主账簿", "期间": "2026年11期",
              "凭证类型": "记字", "凭证号": "0001", "附件": "影像", "日期预设": "上一期"}
        执行一项(浏览, 任务)
        self.assertIn("页面附件定位", 浏览.调用)
        # 同一凭证换一类附件：不再打开、筛选、查询与定位，直接进入附件链。
        浏览.调用.clear()
        执行一项(浏览, {**任务, "附件": "发票"})
        self.assertEqual([调用 for 调用 in 浏览.调用 if 调用 in ("打开", "页面附件定位", "等待准备", "页面开始", "等待进度")], [])
        self.assertIn("等待附件选中", 浏览.调用)
        self.assertIn("页面附件入口", 浏览.调用)
        # 换一张凭证：恢复完整查询与定位。
        浏览.调用.clear()
        执行一项(浏览, {**任务, "凭证号": "0002", "附件": "影像"})
        self.assertIn("打开", 浏览.调用)
        self.assertIn("页面附件定位", 浏览.调用)
