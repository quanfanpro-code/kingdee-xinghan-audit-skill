# -*- coding: utf-8 -*-
"""merge_attachments.py 的单元测试。运行:
python -m unittest tests.test_merge_attachments -v
"""
import os
import sys
import tempfile
import unittest

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "scripts"))

from merge_attachments import merge_to_pdf  # noqa: E402

try:
    from PIL import Image
    from pypdf import PdfReader, PdfWriter
    HAS_DEPS = True
except ImportError:
    HAS_DEPS = False


def make_png(path, size=(60, 40), color=(200, 30, 30)):
    img = Image.new("RGB", size, color)
    img.save(path, "PNG")


def make_pdf(path, pages=2):
    w = PdfWriter()
    for _ in range(pages):
        w.add_blank_page(width=400, height=300)
    with open(path, "wb") as f:
        w.write(f)


@unittest.skipUnless(HAS_DEPS, "缺少 Pillow 或 pypdf")
class TestMergeToPdf(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="星瀚审计测试_")
        self.img1 = os.path.join(self.tmp, "封面.png")
        self.img2 = os.path.join(self.tmp, "发票影像.jpg")
        self.pdf2p = os.path.join(self.tmp, "发票扫描件.pdf")
        self.out = os.path.join(self.tmp, "合并结果", "记-00001.pdf")
        make_png(self.img1, color=(200, 30, 30))
        make_png(self.img2, size=(80, 50), color=(30, 200, 30))
        make_pdf(self.pdf2p, pages=2)
        os.makedirs(os.path.dirname(self.out), exist_ok=True)

    def test_两张图片合并为一个两页PDF(self):
        n = merge_to_pdf([self.img1, self.img2], self.out)
        self.assertEqual(n, 2)
        self.assertTrue(os.path.exists(self.out))
        self.assertTrue(open(self.out, "rb").read(4).startswith(b"%PDF"))
        self.assertEqual(len(PdfReader(self.out).pages), 2)

    def test_图片与PDF混合按顺序合并(self):
        out = os.path.join(self.tmp, "混合.pdf")
        n = merge_to_pdf([self.img1, self.pdf2p, self.img2], out)
        self.assertEqual(n, 4)  # 1图 + 2页PDF + 1图
        self.assertEqual(len(PdfReader(out).pages), 4)

    def test_单个PDF原样合并保留页数(self):
        out = os.path.join(self.tmp, "仅PDF.pdf")
        n = merge_to_pdf([self.pdf2p], out)
        self.assertEqual(n, 2)
        self.assertEqual(len(PdfReader(out).pages), 2)

    def test_全无效输入抛ValueError(self):
        with self.assertRaises(ValueError):
            merge_to_pdf([os.path.join(self.tmp, "不存在.png")], self.out)

    def test_空列表抛ValueError(self):
        with self.assertRaises(ValueError):
            merge_to_pdf([], self.out)


if __name__ == "__main__":
    unittest.main()
