# -*- coding: utf-8 -*-
"""将一张凭证的图片和 PDF 按清单顺序合并。最后一个命令行参数为新建的 PDF。"""
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory

try:
    from PIL import Image, ImageSequence
    from pypdf import PdfReader, PdfWriter
    from pypdf.errors import PyPdfError
except ImportError as exc:
    if __name__ == "__main__":
        raise SystemExit(f"附件工具需要 Pillow 和 pypdf，请检查本机解释器的依赖。{exc}") from exc
    raise


def merge_to_pdf(paths, out_path):
    """返回写入的页数。任一附件不可读时整批失败，已有目标文件受保护。"""
    sources = [Path(p) for p in paths]
    if not sources:
        raise ValueError("附件清单为空")
    target = Path(out_path)
    if target.exists():
        raise FileExistsError(f"目标已存在，请另选文件名：{target}")

    writer = PdfWriter()
    original_pdf = None
    total = 0
    for source in sources:
        try:
            if source.suffix.lower() == ".pdf":
                data = source.read_bytes()
                with BytesIO(data) as stream:
                    reader = PdfReader(stream)
                    count = len(reader.pages)
                    if not count:
                        raise ValueError("PDF 没有页面")
                    if len(sources) == 1:
                        original_pdf = data
                    else:
                        for page in reader.pages:
                            writer.add_page(page)
                    total += count
            else:
                with Image.open(source) as image:
                    for frame in ImageSequence.Iterator(image):
                        with BytesIO() as stream, frame.convert("RGB") as rgb:
                            rgb.save(stream, format="PDF", resolution=150)
                            writer.add_page(PdfReader(stream).pages[0])
                            total += 1
        except (OSError, ValueError, SyntaxError, PyPdfError) as exc:
            raise ValueError(f"无法合并附件 {source.name}：{exc}") from exc

    target.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=target.parent) as staging:
        staged = Path(staging, "result.pdf")
        with staged.open("wb") as stream:
            if original_pdf is None:
                writer.write(stream)
            else:
                stream.write(original_pdf)
        # Windows 同卷重命名在遇到同名文件时失败，两个任务同时归档也能保住先完成的成果。
        staged.rename(target)
    return total


def main(argv):
    if len(argv) < 3:
        raise SystemExit("用法：merge_attachments.py <附件1> [附件2 ...] <新建.pdf>")
    *inputs, out = argv[1:]
    try:
        pages = merge_to_pdf(inputs, out)
    except (ValueError, OSError) as exc:
        raise SystemExit(str(exc)) from exc
    print(f"已生成 {out}（共 {pages} 页）")


if __name__ == "__main__":
    import sys
    main(sys.argv)
