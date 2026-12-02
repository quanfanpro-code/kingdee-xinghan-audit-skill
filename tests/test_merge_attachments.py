# -*- coding: utf-8 -*-
"""merge_attachments.py 的单元测试。运行:
python -m unittest tests.test_merge_attachments -v
"""
import os
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "scripts"))

from merge_attachments import merge_to_pdf  # noqa: E402

from PIL import Image
from pypdf import PdfReader, PdfWriter


def make_png(path, size=(60, 40), color=(200, 30, 30)):
    img = Image.new("RGB", size, color)
    img.save(path)


def make_pdf(path, pages=2):
    w = PdfWriter()
    w.add_metadata({"/Title": "原始扫描件"})
    for _ in range(pages):
        w.add_blank_page(width=400, height=300)
    with open(path, "wb") as f:
        w.write(f)


class TestMergeToPdf(unittest.TestCase):
    def setUp(self):
        scratch = tempfile.TemporaryDirectory(prefix="星瀚审计测试_")
        self.addCleanup(scratch.cleanup)
        self.tmp = scratch.name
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
        self.assertTrue(Path(self.out).read_bytes().startswith(b"%PDF"))
        self.assertEqual(len(PdfReader(self.out).pages), 2)

    def test_图片与PDF混合按顺序合并(self):
        out = os.path.join(self.tmp, "混合.pdf")
        n = merge_to_pdf([self.img1, self.pdf2p, self.img2], out)
        self.assertEqual(n, 4)  # 1图 + 2页PDF + 1图
        self.assertEqual(len(PdfReader(out).pages), 4)
        widths = [round(float(p.mediabox.width), 1) for p in PdfReader(out).pages]
        self.assertEqual(widths, [28.8, 400, 400, 38.4])

    def test_单个PDF原样合并保留页数(self):
        out = os.path.join(self.tmp, "仅PDF.pdf")
        n = merge_to_pdf([self.pdf2p], out)
        self.assertEqual(n, 2)
        self.assertEqual(len(PdfReader(out).pages), 2)
        self.assertEqual(Path(out).read_bytes(), Path(self.pdf2p).read_bytes())

    def test_多页扫描件和路径对象(self):
        scan = Path(self.tmp, "连续扫描.tif")
        Image.new("RGB", (50, 40)).save(
            scan, save_all=True, append_images=[Image.new("RGB", (100, 40))]
        )
        self.assertEqual(merge_to_pdf([scan], Path(self.out)), 2)
        widths = [float(page.mediabox.width) for page in PdfReader(self.out).pages]
        self.assertEqual(widths, [24, 48])

    def test_部分输入缺失或不可读时整批失败(self):
        folder = Path(self.tmp)
        (folder / "错误页.bin").write_bytes(b"<html>Login</html>")
        (folder / "坏扫描.jpg").write_bytes(b"bad")
        make_pdf(str(folder / "零页.pdf"), pages=0)
        for name in ["不存在.pdf", "错误页.bin", "坏扫描.jpg", "零页.pdf"]:
            with self.subTest(name=name):
                with self.assertRaisesRegex(ValueError, name):
                    merge_to_pdf([self.img1, str(folder / name)], self.out)
                self.assertFalse(Path(self.out).exists())

    def test_保留原PDF和已有成果(self):
        old = Path(self.out)
        old.write_bytes(b"previous output")
        for target in [old, Path(self.pdf2p)]:
            with self.subTest(target=target):
                original = target.read_bytes()
                with self.assertRaises(FileExistsError):
                    merge_to_pdf([self.pdf2p, self.img2], target)
                self.assertEqual(target.read_bytes(), original)

    def test_原件目录里的同名文件受保护(self):
        neighbour = Path(self.img1 + ".__tmp_page.pdf")
        neighbour.write_bytes(b"existing file")
        merge_to_pdf([self.img1], self.out)
        self.assertTrue(neighbour.exists())
        self.assertEqual(neighbour.read_bytes(), b"existing file")

    def test_写入中断不会发布残缺文件(self):
        def interrupted(writer, stream):
            stream.write(b"%PDF-incomplete")
            raise OSError("模拟写入中断")

        with patch.object(PdfWriter, "write", interrupted):
            with self.assertRaises(OSError):
                merge_to_pdf([self.pdf2p, self.pdf2p], self.out)
        self.assertEqual(list(Path(self.out).parent.iterdir()), [])

    def test_扩展名未知仍可读取有效图片(self):
        image = Path(self.tmp, "影像.bin")
        image.write_bytes(Path(self.img1).read_bytes())
        self.assertEqual(merge_to_pdf([str(image)], self.out), 1)

    def test_全无效输入抛ValueError(self):
        with self.assertRaises(ValueError):
            merge_to_pdf([os.path.join(self.tmp, "不存在.png")], self.out)

    def test_空列表抛ValueError(self):
        with self.assertRaises(ValueError):
            merge_to_pdf([], self.out)


if __name__ == "__main__":
    unittest.main()
