"""验证读取范围、行数和本地工作簿。"""
import json
import os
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


class 附件测试页面:
    入口 = "https://example.invalid/ierp/"
    影像链接 = "https://viewer.example.invalid/imgsys-web/third/imgapprove/?userKey=sample"

    def __init__(self):
        self.页 = "列表"
        self.下载 = []
        self.无影像 = False
        self.失败ID = "乙"
        self.文件 = {"甲": 样本图片("JPEG"), "乙": 样本PDF(), "丙": 样本PDF()}

    def 关闭(self):
        self.页 = None

    def 浏览器(self, 动作, 类型, 地址):
        assert (动作, 类型, self.页) == ("tab", "new", None)
        assert 地址 in (self.影像链接, self.入口 + "?formId=eafc_voucher_details&eafcdetailviewId=sample")
        return {"page": "附件页"}

    def 等待辅助(self, 类别, 动作, **参数):
        assert 类别 == "凭证影像"
        if 动作 == "查影像链接":
            return {"无影像": True} if self.无影像 else {"地址": self.影像链接}
        assert self.页 == "附件页"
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
        self.assertEqual(len(功能), 20)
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

    def test_加载任务进度忽略空行并读取有效记录(self):
        import 星瀚查账
        with TemporaryDirectory() as 临时目录:
            目录 = Path(临时目录)
            进度 = 目录 / "星瀚任务清单.jsonl"
            记录 = {"任务": "测试键", "文件": str(目录 / "导出.xlsx"), "摘要": "测试摘要"}
            进度.write_text("\n  \n" + json.dumps(记录, ensure_ascii=False) + "\n\t\n", encoding="utf-8")
            self.assertTrue(callable(getattr(星瀚查账, "加载任务进度", None)), "缺少可读取含空行进度的入口")
            self.assertEqual(星瀚查账.加载任务进度(进度, 目录), ({"测试键": 记录}, {}))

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
            self.assertEqual(Path(首批[2]["文件"]).read_bytes(), 浏览.文件["丙"])
            self.assertEqual(首批[2]["摘要"], sha256(浏览.文件["丙"]).hexdigest())
            self.assertEqual([首批[0]["页数"], 首批[2]["页数"]], [1, 1])
            进度 = 根 / "星瀚任务清单.jsonl"
            进度.write_text(json.dumps({**首次, "范围": 任务}) + "\n", encoding="utf-8")
            目录 = Path(首批[0]["文件"]).parent
            _, 历史 = 查账.加载任务进度(进度, 根)
            浏览.失败ID = None
            浏览.页 = "列表"
            浏览.下载.clear()
            重试 = 下载(浏览, 任务, 根, 历史[目录])
            self.assertEqual(浏览.下载, ["乙"])
            self.assertEqual([项["序号"] for 项 in 重试["原件清单"]], [1, 2, 3])
            self.assertEqual(重试["原件清单"][1]["编号"], 首批[1]["编号"])
            self.assertTrue(重试["原件清单"][0]["复用"])
            合并 = 重试["合并阅读件"]
            合并文件 = Path(合并["文件"])
            self.assertEqual(合并文件.name, "样本组织_2026年_第07期_记字00123号_样本账簿_合并阅读件.pdf")
            self.assertEqual(查账.校验归档PDF(合并文件.read_bytes()), 3)
            self.assertEqual(合并["摘要"], sha256(合并文件.read_bytes()).hexdigest())
            with 进度.open("a", encoding="utf-8") as 文件:
                文件.write(json.dumps({**重试, "范围": 任务}) + "\n")
            _, 历史 = 查账.加载任务进度(进度, 根)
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

    def test_轻分析工作簿校验支持非科目维度并拒绝空表(self):
        import 星瀚查账
        校验 = getattr(星瀚查账, "校验轻分析工作簿", None)
        self.assertIsNotNone(校验, "缺少轻分析工作簿校验")
        数据 = 样本工作簿(("核算组织", "客户", "金额"), ("组织甲", "客户甲", 1), ("组织甲", "客户乙", 2))
        self.assertEqual(校验(数据), {"文件内容": 数据, "total": 2, "列数": 3})
        带题名 = 样本工作簿(("样本报表",), ("客户", "金额"), ("客户甲", 1))
        self.assertEqual(校验(带题名)["列数"], 2)
        for 无效 in (数据[:100], 样本工作簿(("客户",)), 样本工作簿(("客户",), (None,)),
                   样本工作簿((None,), (None,)), 样本工作簿((1, 2), (3, 4))):
            with self.subTest(大小=len(无效)), self.assertRaises(ValueError):
                校验(无效)

    def test_导出轻分析等待临时下载文件完成(self):
        from 星瀚查账 import 导出轻分析

        class 导出页面:
            def 页面(self, 动作):
                assert 动作 == "轻分析菜单"

            def 等待(self, 动作):
                if 动作 == "轻分析确认":
                    文件.write_bytes(初稿)
                    下载中.write_bytes(b"pending")

        for 后缀 in (".crdownload", ".tmp"):
            with self.subTest(后缀=后缀), TemporaryDirectory() as 临时目录:
                根 = Path(临时目录)
                文件, 下载中 = 根 / "导出.xlsx", 根 / ("导出" + 后缀)
                旧文件 = 根 / "旧下载.tmp"
                旧文件.write_bytes(b"stale")
                os.utime(旧文件, (100, 100))
                初稿 = 样本工作簿(("科目", "金额"), ("样本科目", 9))
                成果 = 样本工作簿(("客户", "金额"), ("样本客户", 1), ("客户乙", 2))

                def 下载落盘(_):
                    self.assertTrue(下载中.is_file(), "已完成的下载仍在等待")
                    下载中.rename(根 / "下载结束")
                    文件.write_bytes(成果)

                with (patch("星瀚查账.浏览器下载目录", return_value=根), patch("星瀚查账.time", return_value=200),
                      patch("星瀚查账.sleep", side_effect=下载落盘)):
                    self.assertEqual(导出轻分析(导出页面(), {}), {"文件内容": 成果, "total": 2, "列数": 2})

    def test_前端辅助脚本均存在且语法有效(self):
        必备 = {"星瀚页面接口.js", "星瀚后台取数.js", "星瀚归档原件.js", "星瀚发票票面.js", "星瀚凭证影像.js"}
        脚本 = {文件.name: 文件 for 文件 in 脚本目录.glob("*.js")}
        self.assertFalse(必备 - 脚本.keys(), f"缺少脚本：{必备 - 脚本.keys()}")
        for 名称, 文件 in 脚本.items():
            with self.subTest(名称=名称):
                r = run([Node, "--check"], input="(" + 文件.read_text(encoding="utf-8") + ")",
                        capture_output=True, encoding="utf-8", timeout=10)
                self.assertEqual(r.returncode, 0, r.stderr)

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
assert.deepEqual(await 动作('列影像文件', {地址}), {完成: true, 文件: [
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
assert.deepEqual(await 动作('列影像文件', {地址}), {完成: true, 文件: []});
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
const 刷新 = 节点('刷新', {__reactPropsSample: {onClick() { 请求 = fetch(url('refresh')); }}});
const 工具 = {model: {key: 'viewinvoice'}, onClick() {}, dropDownItems: [{key: 'imagereview', title: '查看影像'}],
    onDropDownClick(操作) { 请求 = fetch(url(操作)); }};
const 影像按钮 = 节点('查看发票', {getAttribute: () => 'viewinvoice', __reactFiberSample: {memoizedProps: 工具}});
const 行 = 节点('', {dataset: {rowindex: '0'}, querySelector: s => ({
    'td[data-code="billno"]': 节点(任务.凭证号), 'td[data-code="org_name"]': 节点(任务.组织),
    'input[type="checkbox"]': {checked: true},
}[s])});
document = {querySelectorAll: s => ({'.kd-cq-querypanel-compact-item': 过滤, '.kd-cq-pagination': [pager],
    '.kd-cq-toolbar-item[data-btn-key]': [刷新], '[data-btn-key="viewinvoice"]': [影像按钮],
    'tr[data-rowindex]': [行],
}[s] || [])};
const 首批 = {datacount: 1, dataindex: {org_name: 0, booktype_name: 1, period_name: 2, vouchertype_name: 3,
    billno: 4, gl_voucher_id: 5, rk: 6, bookeddate: 7},
    rows: [[任务.组织, 任务.账簿, '1999年第03期', 任务.凭证类型, 任务.凭证号, 'sample', 'row', '1999-03-10']]};
const 位置 = 'https://viewer.example.invalid/imgsys-web/third/imgapprove/?userKey=sample';
const 保留 = {a: 'refreshArea', p: {key: 'sample'}};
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
    assert.match(运行('附件结果')?.专用结果 || '', 文案);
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
        浏览.网页程序 = f'function (arg) {{ const s = "{填充}"; return {{长度: s.length, 动作: arg.动作}}; }}'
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
        代码 = "const window = {};\n" + "\n".join(f"var __r = ({s});" for s in 脚本序列) + (
            "\nif (typeof window.__星瀚固定动作 !== 'function') throw new Error('未挂载');\n"
            "const out = window.__星瀚固定动作({动作: '准备'});\n"
            "if (out.长度 !== 34000 || out.动作 !== '准备') throw new Error(JSON.stringify(out));\n"
        )
        r = subprocess.run(["node", "-"], input=代码, capture_output=True, encoding="utf-8", timeout=15)
        self.assertEqual(r.returncode, 0, r.stderr)

    def test_导出轻分析遇到写入中的半成品xlsx等待重试(self):
        from tempfile import TemporaryDirectory
        from unittest.mock import patch
        from openpyxl import Workbook
        from 星瀚查账 import 导出轻分析

        class 假浏览:
            def __init__(self, 目标):
                self.目标 = 目标

            def 页面(self, 动作, **参数):
                import os
                from time import time as now
                self.目标.write_bytes(b"PK\x03\x04partial-not-finished")
                t = now() + 1
                os.utime(self.目标, (t, t))
                return {"完成": True}

            def 等待(self, 动作, **参数):
                return {"完成": True}

        with TemporaryDirectory() as 目录:
            路径 = Path(目录) / "轻分析.xlsx"
            有效字节 = BytesIO()
            wb = Workbook()
            ws = wb.active
            ws.append(["组织", "金额"])
            ws.append(["样本公司", 100])
            wb.save(有效字节)
            次数 = 0

            def 模拟等待(_):
                nonlocal 次数
                次数 += 1
                if 次数 == 1:
                    路径.write_bytes(有效字节.getvalue())

            with patch("星瀚查账.浏览器下载目录", return_value=Path(目录)), \
                 patch("星瀚查账.sleep", side_effect=模拟等待):
                结果 = 导出轻分析(假浏览(路径), {})
            self.assertEqual(结果["total"], 1)
            self.assertEqual(结果["列数"], 2)
            self.assertGreaterEqual(次数, 1)

    def test_开启下载原件时后台取数不抢先吞掉影像弹窗地址(self):
        self.运行前端测试(r"""
const 后台 = 加载('星瀚后台取数');
const 影像 = 加载('星瀚凭证影像');
window.__星瀚页面接口 = 加载('星瀚页面接口')();
location = new URL('https://example.invalid/ierp/index.html?billFormId=gl_voucher');
const 地址 = 'https://img.example.invalid/imgsys-web/third/imgapprove/?userKey=live-key';
const 刷新按钮 = 节点('刷新', {__reactPropsSample: {onClick() {}}});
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
const 表体 = 节点('', {querySelector: s => s === 'td[data-code="billno"]' ? 节点('00001') :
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
assert.equal(后台({动作: '附件选中', 标识: 'gl_voucher', 类别: '列表', 任务}), null);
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
const 父节点 = 节点('', {__reactPropsSample: {onClick() {
    点击++;
    请求 = 等切换.promise.then(() => fetch(new URL(切换, location.href)));
}}});
const 第一张 = 节点('', {id: 'typeflexpanel1_1_1001serialA', parentElement: 父节点});
const 第二张 = 节点('', {id: 'typeflexpanel1_2_1001serialB'});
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
location = new URL('https://example.invalid/ierp/index.html?billFormId=gl_voucher');
const 过滤 = [控件('核算组织', [], '样本组织'), 控件('记账日期', [], '2026-11-20至2026-11-30'),
    控件('状态', [], '已审核')];
const url = ac => `/ierp/form/batchInvokeAction.do?f=gl_voucher&ac=${ac}`;
let 请求1, 请求2;
const 刷新 = 节点('刷新', {__reactPropsSample: {onClick() {
    请求1 = fetch(url('refresh'));
    请求2 = fetch(url('getRealCount'));
}}});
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
