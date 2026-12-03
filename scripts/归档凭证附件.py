"""把已核对的凭证原件、发票票面和合并阅读件按凭证身份归档。"""
import argparse
from pathlib import Path
import re
from shutil import copyfile
from tempfile import TemporaryDirectory


def 文件名字段(文字):
    文字 = 文字.strip()
    if not 文字:
        raise ValueError("归档所需的公司、凭证字号或账簿名称为空")
    替换 = str.maketrans('<>:"/\\|?*', '＜＞：＂／＼｜？＊')
    return re.sub(r"[\x00-\x1f]", "＿", 文字.translate(替换))


def 两位正数(值, 字段):
    if not re.fullmatch(r"[0-9]+", 值) or int(值) == 0:
        raise ValueError(f"{字段}须为正整数，收到「{值}」")
    return f"{int(值):02d}"


def 归档(目录, 公司, 年份, 期间, 凭证字号, 项目, 来源, 账簿=None, 发票号=None):
    if not re.fullmatch(r"[0-9]{4}", 年份) or 年份 == "0000":
        raise ValueError("请提供凭证所属的四位会计年份")
    字段 = [文件名字段(公司), 年份 + "年", "第" + 两位正数(期间, "会计期间") + "期",
          文件名字段(凭证字号)]
    if 账簿 is not None:
        字段.append(文件名字段(账簿))
    前缀 = "_".join(字段)
    来源 = [Path(文件) for 文件 in 来源]
    if 项目 in ("合并", "发票票面"):
        from merge_attachments import merge_to_pdf

        if 项目 == "发票票面":
            if not 发票号 or not 发票号.strip():
                raise ValueError("保存发票票面须填写已核对的票号")
            后缀 = "_发票票面_" + 文件名字段(发票号)
        else:
            后缀 = "_合并阅读件"
        目标 = Path(目录) / (前缀 + 后缀 + ".pdf")
        merge_to_pdf(来源, 目标)
        return 目标

    序号 = 两位正数(项目, "附件序号")
    if len(来源) != 1:
        raise ValueError("每个附件序号对应一份已核对的原件")
    原件 = 来源[0]
    if not re.fullmatch(r"\.[A-Za-z0-9]+", 原件.suffix):
        raise ValueError("请按已核实的文件格式为下载副本补上扩展名")
    if not 原件.is_file() or not 原件.stat().st_size:
        raise ValueError(f"缺少可归档的原件或文件为空：{原件}")
    目标 = Path(目录) / (前缀 + "_附件" + 序号 + 原件.suffix.lower())
    if 目标.exists():
        raise FileExistsError(f"已有同名附件，请核对归档清单：{目标}")
    目标.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=目标.parent) as 临时目录:
        暂存 = Path(临时目录) / "原件"
        copyfile(原件, 暂存)
        # 同卷暂存后一次发布。Windows 在另一个任务抢先写入同名文件时会拒绝替换。
        暂存.rename(目标)
    return 目标


if __name__ == "__main__":
    解析 = argparse.ArgumentParser(description=__doc__)
    for 名称 in ("目录", "公司", "年份", "期间", "凭证字号"):
        解析.add_argument(名称)
    解析.add_argument("项目", help="原件填清单序号，生成阅读件填“合并”，保存票面填“发票票面”")
    解析.add_argument("来源", nargs="+", help="已核对的下载副本，合并时按清单顺序传入")
    解析.add_argument("--账簿", help="多账簿同号时填写经核对的账簿全称")
    解析.add_argument("--发票号", help="保存发票票面时填写已核对的完整票号")
    try:
        print(归档(**vars(解析.parse_args())))
    except (OSError, ValueError) as 错误:
        解析.exit(1, f"归档失败。{错误}\n")
