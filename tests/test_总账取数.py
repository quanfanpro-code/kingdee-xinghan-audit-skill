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

    def test_导出保留前导零和文本并回读数值(self):
        data = {"total": 1, "columns": [["billno", "凭证号"], ["edescription", "摘要"], ["debitlocal", "借方"]],
                "rows": [["00037", "=原样文本", ["￥1,240.60", 1240.6]]]}
        f = load_workbook(BytesIO(生成工作簿("凭证", data)), read_only=True)
        try:
            self.assertEqual(list(f.active.values), [("凭证号", "摘要", "借方"), ("00037", "=原样文本", 1240.6)])
        finally:
            f.close()
