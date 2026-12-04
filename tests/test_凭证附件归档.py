"""在 Windows 检查凭证原件的实际归档结果。"""
from pathlib import Path
from tempfile import TemporaryDirectory
import sys
import unittest
from unittest.mock import patch

from PIL import Image
from pypdf import PdfReader

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from 归档凭证附件 import 归档
from 星瀚查账 import 凭证归档目录


class 凭证目录测试(unittest.TestCase):
    范围 = {"组织": "示例公司", "账簿": "示例账簿", "凭证类型": "记字", "凭证号": "900001号"}

    def test_默认扁平目录的期间为两位(self):
        根 = Path("示例输出")
        for 期间, 名称 in (("2026年1期", "2026年01期记字900001号"),
                       ("2026年10期", "2026年10期记字900001号")):
            with self.subTest(期间=期间):
                范围 = {**self.范围, "期间": 期间}
                self.assertEqual(凭证归档目录(根, 范围), 根 / "示例公司" / 名称)
                self.assertEqual(凭证归档目录(根, {**范围, "文件名含账簿": False}),
                                 根 / "示例公司" / 名称)

    def test_开启账簿时凭证目录可区分(self):
        根 = Path("示例输出")
        范围 = {**self.范围, "期间": "2026年1期", "文件名含账簿": True}
        self.assertEqual(凭证归档目录(根, 范围), 根 / "示例公司" / "2026年01期_示例账簿_记字900001号")
        范围["账簿"] = "示例/调整账簿"
        self.assertEqual(凭证归档目录(根, 范围), 根 / "示例公司" / "2026年01期_示例／调整账簿_记字900001号")

    def test_归档目录禁止越界(self):
        with self.assertRaisesRegex(ValueError, "输出位置"):
            凭证归档目录(Path("示例输出"), {**self.范围, "组织": "..", "期间": "2026年1期"})


class 凭证附件测试(unittest.TestCase):
    def setUp(self):
        临时 = TemporaryDirectory()
        self.addCleanup(临时.cleanup)
        self.根 = Path(临时.name)
        self.目录 = self.根 / "底稿"
        self.原图 = []
        for 位置, 宽度 in [("甲", 30), ("乙", 60)]:
            文件 = self.根 / 位置 / "扫描.jpg"
            文件.parent.mkdir()
            Image.new("RGB", (宽度, 30)).save(文件)
            self.原图.append(文件)

    def 保存(self, 序号="1", 文件=None, **更改):
        参数 = dict(目录=self.目录, 公司="青禾商贸有限公司", 年份="2026", 期间="9",
                  凭证字号="记字00037号", 项目=序号, 来源=文件 or self.原图[:1])
        return 归档(**(参数 | 更改))

    def test_两份原件及合并件的名称内容和页序(self):
        一 = self.保存()
        二 = self.保存("2", self.原图[1:])
        合并 = self.保存("合并", [一, 二])
        前缀 = "青禾商贸有限公司_2026年_第09期_记字00037号_"
        self.assertEqual([f.name for f in (一, 二, 合并)],
                         [前缀 + x for x in ["附件01.jpg", "附件02.jpg", "合并阅读件.pdf"]])
        for 副本, 源 in zip([一, 二], self.原图):
            self.assertEqual(副本.read_bytes(), 源.read_bytes())
        页 = PdfReader(合并).pages
        self.assertEqual([round(float(p.mediabox.width), 1) for p in 页], [14.4, 28.8])

    def test_跨公司年度期间字号和账簿可区分(self):
        样本 = [{}, {"公司": "乙公司"}, {"年份": "2025"}, {"期间": "13"},
              {"凭证字号": "付字00037号"}, {"账簿": "主账簿"}, {"账簿": "调整账簿"}]
        名称 = [self.保存(**项).name for 项 in 样本]
        self.assertEqual(len(set(名称)), len(样本))
        self.assertIn("_第13期_", 名称[3])
        self.assertIn("_记字00037号_调整账簿_附件01", 名称[-1])

    def test_重取或冲突保住已有文件及序号(self):
        一 = self.保存()
        内容 = 一.read_bytes()
        with self.assertRaises(FileExistsError):
            self.保存("01", self.原图[1:], 期间="09")
        self.assertEqual(一.read_bytes(), 内容)
        self.assertTrue(self.保存("3").name.endswith("_附件03.jpg"))

    def test_票面图片按顺序生成独立的发票票面(self):
        with self.assertRaisesRegex(ValueError, "票号"):
            self.保存("发票票面", self.原图)
        票面 = self.保存("发票票面", self.原图, 发票号="001234")
        self.assertTrue(票面.name.endswith("_记字00037号_发票票面_001234.pdf"))
        页 = PdfReader(票面).pages
        self.assertEqual([round(float(p.mediabox.width), 1) for p in 页], [14.4, 28.8])
        副本 = self.保存("发票票面", [票面], 发票号="001235")
        self.assertEqual(副本.read_bytes(), 票面.read_bytes())

    def test_字段缺失或顺序不明不归档(self):
        for 参数 in [{"公司": ""}, {"年份": "26"}, {"期间": "0"},
                     {"凭证字号": " "}, {"项目": "0"}, {"项目": "发票"}, {"来源": self.原图}]:
            with self.subTest(参数=参数), self.assertRaises(ValueError):
                self.保存(**参数)
        self.assertFalse(self.目录.exists())

    def test_名称含斜杠仍只生成一个文件(self):
        路径 = self.保存(公司="青禾/上海", 凭证字号="记:00001")
        self.assertEqual(路径.parent, self.目录)
        self.assertTrue(路径.name.startswith("青禾／上海_2026年_第09期_记：00001_"))

    def test_写入中断不发布半份原件(self):
        def 中断(源, 目标):
            Path(目标).write_bytes(b"partial")
            raise OSError("模拟中断")

        with patch("归档凭证附件.copyfile", 中断), self.assertRaises(OSError):
            self.保存()
        self.assertEqual(list(self.目录.iterdir()), [])
