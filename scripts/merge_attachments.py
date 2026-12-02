# -*- coding: utf-8 -*-
"""凭证附件合并工具：把一张凭证名下的附件（图片/PDF）按顺序合并成一个 PDF。

用法（供星瀚审计技能调用）:
    python merge_attachments.py <附件1> [附件2 ...] <输出.pdf>

编程接口:
    merge_to_pdf(paths, out_path) -> 合并后的总页数
规则:
    - 图片（png/jpg/jpeg/bmp/tiff/webp）逐张转为 PDF 页
    - PDF 文件整本按页并入
    - 一律按传入顺序排列
    - 无任何可用输入时抛 ValueError
"""
import os

try:
    from PIL import Image
    from pypdf import PdfReader, PdfWriter
except ImportError as e:  # 依赖缺失时给出明确指引
    raise SystemExit("缺少依赖库：%s。请先安装 Pillow 和 pypdf。" % e)

IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff", ".webp"}
PDF_EXT = ".pdf"


def merge_to_pdf(paths, out_path):
    """把 paths 中的图片与 PDF 按顺序合并写入 out_path，返回总页数。"""
    valid = [p for p in paths if os.path.isfile(p)]
    if not valid:
        raise ValueError("没有可合并的附件文件：%r" % (paths,))

    writer = PdfWriter()
    tmp_pdf_files = []

    for p in valid:
        ext = os.path.splitext(p)[1].lower()
        if ext == PDF_EXT:
            reader = PdfReader(p)
            for page in reader.pages:
                writer.add_page(page)
        elif ext in IMAGE_EXTS:
            # Pillow 可直接把图片写成一个单页 PDF，先落临时文件再并入
            tmp_pdf = p + ".__tmp_page.pdf"
            with Image.open(p) as img:
                img.load()
                img.convert("RGB").save(tmp_pdf, format="PDF", resolution=150)
            tmp_pdf_files.append(tmp_pdf)
            reader = PdfReader(tmp_pdf)
            for page in reader.pages:
                writer.add_page(page)
        else:
            # 未识别扩展名：尝试按图片读，失败则跳过
            try:
                tmp_pdf = p + ".__tmp_page.pdf"
                with Image.open(p) as img:
                    img.load()
                    img.convert("RGB").save(tmp_pdf, format="PDF", resolution=150)
                tmp_pdf_files.append(tmp_pdf)
                reader = PdfReader(tmp_pdf)
                for page in reader.pages:
                    writer.add_page(page)
            except Exception:
                continue

    if len(writer.pages) == 0:
        for t in tmp_pdf_files:
            try:
                os.remove(t)
            except OSError:
                pass
        raise ValueError("附件均无法解析出可用页面：%r" % (valid,))

    out_dir = os.path.dirname(os.path.abspath(out_path))
    os.makedirs(out_dir, exist_ok=True)
    with open(out_path, "wb") as f:
        writer.write(f)

    for t in tmp_pdf_files:
        try:
            os.remove(t)
        except OSError:
            pass

    return len(writer.pages)


def main(argv):
    if len(argv) < 3:
        raise SystemExit("用法: python merge_attachments.py <附件1> [附件2 ...] <输出.pdf>")
    *inputs, out = argv[1:]
    pages = merge_to_pdf(inputs, out)
    print("已生成 %s（共 %d 页）" % (out, pages))


if __name__ == "__main__":
    import sys
    main(sys.argv)
