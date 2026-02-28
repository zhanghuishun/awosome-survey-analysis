"""
survey_loader.py — 问卷数据预处理脚本

用法：
    python survey_loader.py "<问卷文件路径>"

输出：
    - <工作目录>/data_cleaned.xlsx  清洗后数据
    - <工作目录>/metadata.json      元数据（题型、选项、有效数等）
    - 控制台打印 Markdown 格式的元数据核对表
"""

import sys
import os
import json
import re
from datetime import datetime
from pathlib import Path

import pandas as pd
import numpy as np


# ─────────────────────────────────────────────
# 1. 工具函数
# ─────────────────────────────────────────────

def create_work_dir(survey_path: str) -> Path:
    """在问卷文件同级目录下创建日期命名工作目录。"""
    survey_file = Path(survey_path)
    date_str = datetime.today().strftime("%Y%m%d")
    work_dir = survey_file.parent / f"{date_str}_survey_analysis"
    work_dir.mkdir(parents=True, exist_ok=True)
    return work_dir


def load_excel(path: str) -> pd.DataFrame:
    """
    读取 Excel 文件，自动处理：
    - 合并单元格（向下填充）
    - 多级表头（拼接为单行列名）
    - 空行过滤
    """
    # 先尝试读取，检测是否有多级表头
    raw = pd.read_excel(path, header=None, dtype=str)

    # 找到数据起始行：第一行全为非空且看起来像表头
    header_rows = _detect_header_rows(raw)

    if len(header_rows) == 1:
        df = pd.read_excel(path, header=header_rows[0], dtype=str)
    else:
        # 多级表头：拼接
        df = pd.read_excel(path, header=header_rows, dtype=str)
        df.columns = ["_".join(str(c) for c in col if "Unnamed" not in str(c)).strip("_")
                      for col in df.columns]

    # 向下填充合并单元格留下的 NaN（仅对非数据列）
    df = df.ffill(axis=0)

    # 过滤全空行
    df = df.dropna(how="all").reset_index(drop=True)

    # 列名清理：去除首尾空格、换行符
    df.columns = [str(c).strip().replace("\n", " ") for c in df.columns]

    return df


def _detect_header_rows(raw: pd.DataFrame) -> list:
    """
    启发式检测表头行数。
    规则：若第 0 行与第 1 行中，第 1 行的非空值数量 < 第 0 行的 50%，
    则认为只有一行表头；否则可能是多级表头。
    简化处理：默认返回 [0]，遇到明显多级时返回 [0, 1]。
    """
    if raw.shape[0] < 2:
        return [0]
    row0_nonempty = raw.iloc[0].notna().sum()
    row1_nonempty = raw.iloc[1].notna().sum()
    # 若第1行非空数 < 第0行的30%，可能是多级表头的第二行（大量合并）
    if row0_nonempty > 0 and row1_nonempty / row0_nonempty < 0.3:
        return [0, 1]
    return [0]


# ─────────────────────────────────────────────
# 2. ID 列处理
# ─────────────────────────────────────────────

def ensure_id_column(df: pd.DataFrame) -> tuple[pd.DataFrame, bool]:
    """
    检测是否存在 ID 列。
    若无，在第一列插入 respondent_id（从 1 递增）。
    返回 (df, was_added)。
    """
    id_patterns = re.compile(r"(^id$|respondent|编号|序号|流水)", re.IGNORECASE)
    has_id = any(id_patterns.search(str(c)) for c in df.columns)

    if has_id:
        return df, False

    df.insert(0, "respondent_id", range(1, len(df) + 1))
    return df, True


# ─────────────────────────────────────────────
# 3. 题型识别
# ─────────────────────────────────────────────

MULTI_CHOICE_PATTERNS = re.compile(r"多选|【多选】|（多选）|\(多选\)|multi", re.IGNORECASE)
RATING_PATTERNS = re.compile(r"评分|满意度|重要性|打分|评价|程度|rating|score|nps", re.IGNORECASE)
OPEN_PATTERNS = re.compile(r"建议|意见|原因|描述|其他|补充|说明|open|comment|remark", re.IGNORECASE)
ID_PATTERNS = re.compile(r"(^id$|respondent|编号|序号|流水|时间|timestamp|date)", re.IGNORECASE)


def infer_question_type(col_name: str, series: pd.Series) -> str:
    """
    根据列名和数据内容推断题型。
    返回：'id' / '单选' / '多选' / '评分' / '开放'
    """
    col = str(col_name).strip()
    valid = series.dropna()

    # ID / 时间列
    if ID_PATTERNS.search(col):
        return "id"

    # 多选题（列名标记优先）
    if MULTI_CHOICE_PATTERNS.search(col):
        return "多选"

    # 单列含分隔符的多选
    if valid.dtype == object:
        sample = valid.head(20).astype(str)
        sep_ratio = sample.str.contains(r"[;；,，、]").mean()
        if sep_ratio > 0.3:
            return "多选"

    # 评分题（列名标记）
    if RATING_PATTERNS.search(col):
        # 再验证数据是否为数值
        numeric = pd.to_numeric(valid, errors="coerce")
        if numeric.notna().mean() > 0.7:
            return "评分"

    # 数值型 + 唯一值少 → 评分题
    numeric = pd.to_numeric(valid, errors="coerce")
    if numeric.notna().mean() > 0.8:
        unique_vals = numeric.dropna().unique()
        val_range = unique_vals.max() - unique_vals.min() if len(unique_vals) > 0 else 0
        if len(unique_vals) <= 11 and val_range <= 10:
            return "评分"

    # 开放题（列名标记）
    if OPEN_PATTERNS.search(col):
        return "开放"

    # 高基数文本 → 开放题
    if valid.dtype == object:
        unique_ratio = valid.nunique() / max(len(valid), 1)
        avg_len = valid.astype(str).str.len().mean()
        if unique_ratio > 0.5 and avg_len > 8:
            return "开放"

    # 低基数文本 → 单选题
    if valid.nunique() <= 15:
        return "单选"

    return "开放"


def get_options_summary(series: pd.Series, q_type: str) -> str:
    """返回选项或量表范围的简要描述。"""
    valid = series.dropna()
    if q_type == "评分":
        numeric = pd.to_numeric(valid, errors="coerce").dropna()
        if len(numeric) > 0:
            return f"{int(numeric.min())}~{int(numeric.max())}"
        return "数值型"
    if q_type in ("单选", "多选"):
        if q_type == "多选":
            # 展开分隔符
            all_opts = valid.astype(str).str.split(r"[;；,，、]").explode().str.strip()
            opts = all_opts.value_counts().head(6).index.tolist()
        else:
            opts = valid.value_counts().head(6).index.tolist()
        summary = "/".join(str(o) for o in opts)
        if valid.nunique() > 6:
            summary += f"/...（共{valid.nunique()}项）"
        return summary
    if q_type == "开放":
        return f"文本（均长约{int(valid.astype(str).str.len().mean())}字）"
    return "-"


# ─────────────────────────────────────────────
# 4. 元数据生成
# ─────────────────────────────────────────────

def build_metadata(df: pd.DataFrame) -> list[dict]:
    """为每列生成元数据字典。"""
    metadata = []
    for i, col in enumerate(df.columns):
        series = df[col]
        q_type = infer_question_type(col, series)
        valid_count = series.notna().sum()
        missing_count = series.isna().sum()
        options = get_options_summary(series, q_type)

        metadata.append({
            "index": i + 1,
            "column": col,
            "type": q_type,
            "options": options,
            "valid_count": int(valid_count),
            "missing_count": int(missing_count),
        })
    return metadata


def print_metadata_table(metadata: list[dict], total_rows: int, id_added: bool, work_dir: Path):
    """在控制台打印 Markdown 格式的元数据核对表。"""
    print(f"\n## 数据预处理结果\n")
    print(f"- **总行数（含表头）**：{total_rows + 1}")
    print(f"- **有效数据行数**：{total_rows}")
    if id_added:
        print(f"- **ID 列**：原数据无 ID 列，已自动插入 `respondent_id`（1 ~ {total_rows}）")
    else:
        print(f"- **ID 列**：已检测到，无需补全")
    print(f"- **工作目录**：`{work_dir}`")
    print(f"- **清洗后数据**：`{work_dir / 'data_cleaned.xlsx'}`\n")

    print("| # | 列名 | 推断题型 | 选项/量表范围 | 有效回答数 | 缺失值数 |")
    print("|---|------|----------|--------------|-----------|---------|")
    for m in metadata:
        print(f"| {m['index']} | {m['column']} | {m['type']} | {m['options']} | {m['valid_count']} | {m['missing_count']} |")

    print(f"\n---")
    print(f"\n> 以上是数据预处理结果，请确认题型标注是否正确。如有需要，您可以：")
    print(f'> - 修正某题的题型（如"Q5 应为多选题，不是开放题"）')
    print(f'> - 标记需要排除的无效行（如"排除第3行，该行为测试数据"）')
    print(f'> - 确认无误后，请说"确认"或"进入第二阶段"')


# ─────────────────────────────────────────────
# 5. 主流程
# ─────────────────────────────────────────────

def main(survey_path: str):
    print(f"正在读取文件：{survey_path}")

    # 创建工作目录
    work_dir = create_work_dir(survey_path)

    # 读取数据
    df = load_excel(survey_path)

    # 补全 ID 列
    df, id_added = ensure_id_column(df)

    # 保存清洗后数据
    cleaned_path = work_dir / "data_cleaned.xlsx"
    df.to_excel(cleaned_path, index=False)

    # 生成元数据
    metadata = build_metadata(df)

    # 保存元数据 JSON
    meta_output = {
        "survey_file": str(survey_path),
        "work_dir": str(work_dir),
        "total_rows": len(df),
        "id_column_added": id_added,
        "columns": metadata,
    }
    meta_path = work_dir / "metadata.json"
    with open(meta_path, "w", encoding="utf-8") as f:
        json.dump(meta_output, f, ensure_ascii=False, indent=2)

    # 打印核对表
    print_metadata_table(metadata, len(df), id_added, work_dir)

    print(f"\n元数据已保存至：{meta_path}")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("用法：python survey_loader.py <问卷文件路径>")
        sys.exit(1)
    main(sys.argv[1])
