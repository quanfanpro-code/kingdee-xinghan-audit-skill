"""验证读取范围、行数和本地工作簿。"""
import sys
import unittest
from io import BytesIO
from pathlib import Path

from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from 星瀚查账 import 校验任务, 生成工作簿


class 总账取数测试(unittest.TestCase):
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

    def test_拒绝静默忽略用户的筛选条件(self):
        with self.assertRaisesRegex(ValueError, "未支持"):
            校验任务({"功能": "科目余额表", "组织": "样本公司", "期间": "2026年7期", "只有期末有余额": True})
        with self.assertRaisesRegex(ValueError, "指定状态"):
            校验任务({"功能": "序时账", "组织": "样本公司", "期间": "2026年7期", "状态": "已审核"})

    def test_回单下载与单纯查看分开授权(self):
        任务 = {"功能": "凭证", "组织": "样本公司", "账簿": "主账簿", "期间": "2026年7期",
              "凭证类型": "记字", "凭证号": "00123", "附件": "回单"}
        self.assertNotIn("下载原件", 校验任务(任务))
        self.assertIs(校验任务({**任务, "下载原件": True})["下载原件"], True)
        with self.assertRaisesRegex(ValueError, "下载原件"):
            校验任务({**任务, "下载原件": "是"})
        with self.assertRaisesRegex(ValueError, "下载原件"):
            校验任务({**任务, "附件": "影像", "下载原件": True})

    def test_保存票面保留发票号前导零(self):
        任务 = {"功能": "凭证", "组织": "样本公司", "账簿": "主账簿", "期间": "2026年7期",
              "凭证类型": "记字", "凭证号": "00123", "附件": "发票", "保存票面": True, "发票号": "00012345"}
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
