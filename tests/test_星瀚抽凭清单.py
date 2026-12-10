"""抽凭清单 Excel 直读与「下载情况」回填的合成样本测试。

全部用临时目录里的合成工作簿与合成任务记录，不触碰用户原簿和真实数据。
"""
import json
import sys
import unittest
from datetime import datetime
from hashlib import sha256
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

from openpyxl import Workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
import 星瀚抽凭清单
from 星瀚抽凭清单 import 读取抽凭清单, 回填抽凭清单

列名 = ["核算组织", "账簿类型", "期间", "记账日期", "凭证类型", "凭证号", "状态", "原表公式"]


def _行(凭证号, 账簿="主账簿", 日期="2026-05-06", 期间="2026年5期", 状态="已审核", 组织="示例公司"):
    return [组织, 账簿, 期间, 日期, "记账凭证", 凭证号, 状态]


def _建清单(目录, 行值, 带下载情况列=False, 文件名="抽凭清单.xlsx"):
    簿 = Workbook()
    表 = 簿.active
    表.title = "抽凭清单"
    表.append(列名 + (["下载情况"] if 带下载情况列 else []))
    for 行 in 行值:
        表.append(list(行))
    对照 = 簿.create_sheet("原表对照")
    对照["A1"] = "不得修改"
    对照["B1"] = 1
    路径 = 目录 / 文件名
    簿.save(路径)
    簿.close()
    return 路径


def _记录(凭证号, 附件, 入口="https://xh.example.com/ierp/", **extra):
    范围 = {"组织": "示例公司", "账簿": "主账簿", "期间": "2026年5期",
          "起日": "2026-05-06", "止日": "2026-05-06", "凭证类型": "记账凭证",
          "凭证号": 凭证号, "附件": 附件}
    return {"任务": "样例序号", "功能": "凭证", "业务入口": 入口, "范围": 范围, **extra}


def _写记录(目录, 记录们):
    文件 = 目录 / "星瀚任务清单.jsonl"
    文件.write_text("".join(json.dumps(r, ensure_ascii=False) + "\n" for r in 记录们), encoding="utf-8")
    return 文件


def _档案(根, 名称, 内容="样本原件字节".encode("utf-8")):
    """造一个实际归档部件，返回 (绝对路径, 摘要) 供任务记录登记。"""
    文件 = Path(根) / 名称
    文件.parent.mkdir(parents=True, exist_ok=True)
    文件.write_bytes(内容)
    return str(文件.resolve()), sha256(内容).hexdigest()


def _读回(路径):
    簿 = 星瀚抽凭清单.load_workbook(路径)
    表 = 簿["抽凭清单"]
    行们 = {行号: [单元格.value for 单元格 in 行]
          for 行号, 行 in enumerate(表.iter_rows(), 1)}
    对照 = 簿["原表对照"]["A1"].value
    簿.close()
    return 行们, 对照


class 抽凭清单测试(unittest.TestCase):

    def test_直读常见列名保留前导零与原始日期(self):
        with TemporaryDirectory() as 目录:
            路径 = Path(目录) / "抽凭清单.xlsx"
            簿 = Workbook()
            表 = 簿.active
            表.title = "抽凭清单"
            表.append(列名)
            表.append(_行("00001", 日期="2026-05-06", 期间="2026年05期"))
            表.append(_行(1, 日期=datetime(2026, 5, 6)))
            表.cell(row=3, column=6).number_format = "00000"
            表.append(_行("9999999999", 状态=None))
            簿.save(路径)
            簿.close()
            任务列表, 回填映射 = 读取抽凭清单(路径)
            self.assertEqual(len(回填映射), 2)
            键组 = list(回填映射)
            首键项 = 回填映射[键组[0]]
            self.assertEqual(首键项["凭证号"], "00001")
            self.assertEqual(首键项["行号"], [2, 3])
            self.assertEqual(首键项["起日"], "2026-05-06")
            self.assertEqual(首键项["止日"], "2026-05-06")
            self.assertEqual(首键项["期间"], "2026年5期")
            次键项 = 回填映射[键组[1]]
            self.assertEqual(次键项["凭证号"], "9999999999")
            self.assertEqual(len(任务列表), 6)
            for 头三个, 附件名, 选项 in ((任务列表[0], "影像", {"下载原件": True, "合并阅读件": True}),
                                 (任务列表[1], "发票", {"保存票面": True}),
                                 (任务列表[2], "回单", {"下载原件": True})):
                self.assertEqual(头三个["附件"], 附件名)
                self.assertEqual(头三个["功能"], "凭证")
                self.assertEqual(头三个["状态"], "已审核")
                for 键, 值 in 选项.items():
                    self.assertTrue(头三个[键])
            self.assertNotIn("状态", 任务列表[5])
            # 缺必需列时指出缺失列名
            簿 = Workbook()
            表 = 簿.active
            表.append(["核算组织", "账簿类型", "期间", "凭证类型", "凭证号"])
            表.append(["示例公司", "主账簿", "2026年5期", "记账凭证", "00001"])
            缺列路径 = Path(目录) / "缺列.xlsx"
            簿.save(缺列路径)
            簿.close()
            with self.assertRaises(ValueError) as 断言:
                读取抽凭清单(缺列路径)
            self.assertIn("记账日期", str(断言.exception))

    def test_按完整身份去重且跨账簿不并(self):
        with TemporaryDirectory() as 目录:
            路径 = _建清单(Path(目录), [
                _行("00001"),
                _行("00001"),
                _行("00001"),
                _行("00001", 账簿="报表账簿"),
                _行("00001", 日期="2026-05-07"),
            ])
            任务列表, 回填映射 = 读取抽凭清单(路径)
            self.assertEqual(len(回填映射), 3)
            行组 = sorted(项["行号"] for 项 in 回填映射.values())
            self.assertIn([2, 3, 4], 行组)
            self.assertEqual(len(任务列表), 9)
            self.assertTrue(all(任务.get("文件名含账簿") is True for 任务 in 任务列表))

    def test_回填只加一列按原行写四态(self):
        with TemporaryDirectory() as 目录, TemporaryDirectory() as 外部目录:
            根 = Path(目录)
            路径 = _建清单(根, [
                _行("00001"), _行("00001"), _行("00002"), _行("00003"),
                _行("00004"), _行("00005"), _行("00006"), _行("00007"), _行("00008"),
            ])
            影像件, 影像摘要 = _档案(根, "归档/2026年05期记字00001号_1.png")
            回单件, 回单摘要 = _档案(根, "归档/2026年05期记字00001号_1.pdf")
            完整件, 完整摘要 = _档案(根, "归档/2026年05期记字00002号_1.png")
            实件, 实摘要 = _档案(根, "归档/2026年05期记字00005号_1.png")
            外件, 外摘要 = _档案(Path(外部目录), "外部件.png")
            _写记录(根, [
                _记录("00001", "影像", 状态="已归档且完整",
                     原件清单=[{"编号": "1", "文件": 影像件, "摘要": 影像摘要}]),
                _记录("00001", "发票", 状态="网页明确无附件"),
                _记录("00001", "回单", 状态="已归档且完整",
                     原件清单=[{"编号": "1", "文件": 回单件, "摘要": 回单摘要}]),
                # 三类一成两败：已取得部分保留为未下载完整
                _记录("00002", "影像", 状态="已归档且完整",
                     原件清单=[{"编号": "1", "文件": 完整件, "摘要": 完整摘要}]),
                _记录("00002", "发票", 状态="失败"),
                _记录("00002", "回单", 状态="失败"),
                _记录("00003", "影像", 结果="当前凭证无影像", 原件清单=[]),
                _记录("00003", "发票", 结果="该凭证无关联发票", 票面清单=[]),
                _记录("00003", "回单", 结果="该凭证的归档清单没有银行回单", 原件清单=[]),
                # 声明已归档但文件不存在
                _记录("00004", "影像", 状态="已归档且完整",
                     原件清单=[{"编号": "1", "文件": str(根 / "缺号.png"), "摘要": "aa"}]),
                # 实际文件存在但哈希不符
                _记录("00005", "影像", 状态="已归档且完整",
                     原件清单=[{"编号": "1", "文件": 实件, "摘要": "bb"}]),
                # 旧记录任意文案且空清单：不得因文字当成已下载
                _记录("00006", "影像", 结果="未确认附件权限，需要补查", 原件清单=[]),
                # 部件在指定输出目录之外不认取得
                _记录("00007", "影像", 状态="已归档且完整",
                     原件清单=[{"编号": "1", "文件": 外件, "摘要": 外摘要}]),
            ])
            with patch.object(星瀚抽凭清单, "备份根", 根):
                摘要 = 回填抽凭清单(路径, 读取抽凭清单(路径)[1], 根)
            self.assertEqual(摘要["回填行数"], 9)
            行们, 对照 = _读回(路径)
            self.assertEqual(行们[1][-1], "下载情况")
            self.assertEqual(len(行们[1]), len(列名) + 1)
            self.assertEqual(行们[2][-1], "已下载")
            self.assertEqual(行们[3][-1], "已下载")
            self.assertEqual(行们[4][-1], "未下载完整")
            self.assertEqual(行们[5][-1], "该凭证无附件")
            self.assertEqual(行们[6][-1], "未下载")
            self.assertEqual(行们[7][-1], "未下载")
            self.assertEqual(行们[8][-1], "未下载")
            self.assertEqual(行们[9][-1], "未下载")
            self.assertEqual(行们[10][-1], "未下载")
            self.assertEqual(对照, "不得修改")
            # 入口范围外的记录不参与核实
            副本 = 根 / "副本.xlsx"
            副本.write_bytes(路径.read_bytes())
            with patch.object(星瀚抽凭清单, "备份根", 根):
                回填抽凭清单(副本, 读取抽凭清单(副本)[1], 根, 入口="https://other.example.com/ierp/")
            行们, _ = _读回(副本)
            self.assertEqual(len(行们[1]), len(列名) + 1)
            self.assertEqual(行们[2][-1], "未下载")
            self.assertEqual(行们[4][-1], "未下载")
            # 映射与原簿对不上时拒绝回填
            副本.write_bytes(路径.read_bytes())
            任务列表, 回填映射 = 读取抽凭清单(副本)
            键组 = list(回填映射)
            回填映射[键组[0]]["凭证号"] = "99999"
            前 = 副本.read_bytes()
            with patch.object(星瀚抽凭清单, "备份根", 根):
                with self.assertRaises(ValueError):
                    回填抽凭清单(副本, 回填映射, 根)
            self.assertEqual(副本.read_bytes(), 前)

    def test_回填前备份核验且原子保存(self):
        with TemporaryDirectory() as 目录:
            根 = Path(目录)
            路径 = _建清单(根, [_行("00001"), _行("00002")])
            文件, 摘要 = _档案(根, "归档/2026年05期记字00001号_1.png")
            回填映射 = 读取抽凭清单(路径)[1]
            _写记录(根, [_记录("00001", "影像", 状态="已归档且完整",
                           原件清单=[{"编号": "1", "文件": 文件, "摘要": 摘要}])])
            原字节 = 路径.read_bytes()
            用户临时 = 路径.parent / (路径.name + ".回填临时.xlsx")
            用户临时.write_bytes("用户原有文件内容".encode("utf-8"))
            with patch.object(星瀚抽凭清单, "备份根", 根):
                结果 = 回填抽凭清单(路径, 回填映射, 根)
            备份文件 = Path(结果["备份"])
            self.assertTrue(备份文件.is_file())
            self.assertEqual(sha256(备份文件.read_bytes()).hexdigest(),
                             sha256(原字节).hexdigest())
            行们, _ = _读回(路径)
            # 只有影像一类完成记录：其余类别未核实，按未下载完整而非已下载
            self.assertEqual(行们[2][-1], "未下载完整")
            self.assertEqual(行们[3][-1], "未下载")
            # 用户目录里已有的同名旧临时文件不被覆盖或删除
            self.assertEqual(用户临时.read_bytes(), "用户原有文件内容".encode("utf-8"))
            self.assertFalse(list(根.glob("*.回填临时_*.xlsx")))
            # 保存中途失败：原簿字节不变，自有临时文件清理，锁释放
            副本 = 根 / "中断.xlsx"
            副本.write_bytes(原字节)
            映射 = 读取抽凭清单(副本)[1]
            前 = 副本.read_bytes()
            with patch.object(星瀚抽凭清单, "备份根", 根):
                with patch.object(星瀚抽凭清单.os, "replace", side_effect=OSError("模拟中断")):
                    with self.assertRaises(OSError):
                        回填抽凭清单(副本, 映射, 根)
            self.assertEqual(副本.read_bytes(), 前)
            self.assertFalse(list(副本.parent.glob("*.回填临时_*.xlsx")))
            # 其他程序在中途改写原簿：检测到变动即放弃保存
            副本.write_bytes(原字节)
            映射 = 读取抽凭清单(副本)[1]
            真装载 = 星瀚抽凭清单.load_workbook
            篡改字节 = 原字节 + "被其他程序改动".encode("utf-8")

            def 装载后篡改(*参数, **选项):
                簿 = 真装载(*参数, **选项)
                副本.write_bytes(篡改字节)
                return 簿

            with patch.object(星瀚抽凭清单, "备份根", 根):
                with patch.object(星瀚抽凭清单, "load_workbook", 装载后篡改):
                    with self.assertRaises(ValueError) as 断言:
                        回填抽凭清单(副本, 映射, 根)
            self.assertIn("修改", str(断言.exception))
            # 本次回填不得覆盖其他程序的改动
            self.assertEqual(副本.read_bytes(), 篡改字节)
            self.assertFalse(list(副本.parent.glob("*.回填临时_*.xlsx")))
            # 备份校验不一致时保留备份文件供人工核对，不得删除
            副本.write_bytes(原字节)
            映射 = 读取抽凭清单(副本)[1]
            真写字节 = Path.write_bytes

            def 写坏(自身, 数据):
                # 只在受补丁范围内生效：备份落盘字节被写坏，真实比较自然失配。
                return 真写字节(自身, 数据 + "写入损坏".encode("utf-8"))

            前 = 副本.read_bytes()
            with patch.object(星瀚抽凭清单, "备份根", 根):
                with patch.object(星瀚抽凭清单.Path, "write_bytes", 写坏):
                    with self.assertRaises(ValueError) as 断言:
                        回填抽凭清单(副本, 映射, 根)
            self.assertIn("备份校验", str(断言.exception))
            最新备份 = max(根.glob("星瀚抽凭_*"), key=lambda 项: 项.stat().st_mtime)
            self.assertTrue((最新备份 / 副本.name).is_file())
            self.assertEqual(副本.read_bytes(), 前)
            # 上面的失败流程结束后锁已释放，可再次完整回填
            with patch.object(星瀚抽凭清单, "备份根", 根):
                回填抽凭清单(副本, 读取抽凭清单(副本)[1], 根)
            行们, _ = _读回(副本)
            self.assertEqual(行们[2][-1], "未下载完整")

    def test_旧JSON清单不受影响(self):
        with TemporaryDirectory() as 目录:
            根 = Path(目录)
            清单JSON = 根 / "任务.json"
            清单JSON.write_text(json.dumps([{"功能": "凭证", "组织": "示例公司"}], ensure_ascii=False),
                            encoding="utf-8")
            with self.assertRaises(ValueError) as 断言:
                读取抽凭清单(清单JSON)
            self.assertIn("JSON", str(断言.exception))
            # 任务清单缺失时拒绝回填，不得把异常标成该凭证无附件
            路径 = _建清单(根, [_行("00001")])
            映射 = 读取抽凭清单(路径)[1]
            前 = 路径.read_bytes()
            with self.assertRaises(ValueError) as 断言:
                回填抽凭清单(路径, 映射, 根)
            self.assertIn("未回填", str(断言.exception))
            self.assertEqual(路径.read_bytes(), 前)
            # 任务清单有损坏行时同样拒绝回填
            _写记录(根, [_记录("00001", "影像", 状态="已归档且完整")])
            文件 = 根 / "星瀚任务清单.jsonl"
            文件.write_bytes(文件.read_bytes() + "{损坏\n".encode("utf-8"))
            with self.assertRaises(ValueError) as 断言:
                回填抽凭清单(路径, 映射, 根)
            self.assertIn("未回填", str(断言.exception))
            self.assertEqual(路径.read_bytes(), 前)


if __name__ == "__main__":
    unittest.main()
