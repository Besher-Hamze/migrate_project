"""
دمج كل ملفات Excel في المجلد الحالي في ملف واحد.
الأعمدة: الدكتور المشرف، العام الدراسي، اسم المشروع، وصف المشروع
"""

from pathlib import Path

import pandas as pd

# الأعمدة القياسية (بعد توحيد الأسماء)
COL_SUPERVISOR = "الدكتور المشرف"
COL_YEAR = "العام الدراسي"
COL_TITLE = "اسم المشروع"
COL_DESC = "وصف المشروع"

EXPECTED = [COL_SUPERVISOR, COL_YEAR, COL_TITLE, COL_DESC]

# أحياناً يُحذف "ا" الأولى من عمود المشرف
SUPERVISOR_ALIASES = {COL_SUPERVISOR, "لدكتور المشرف"}


def _normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    rename = {}
    for c in df.columns:
        if c in SUPERVISOR_ALIASES:
            rename[c] = COL_SUPERVISOR
            break
    if rename:
        df = df.rename(columns=rename)
    # احتفظ فقط بالأعمدة المعروفة وبنفس الترتيب
    present = [c for c in EXPECTED if c in df.columns]
    if len(present) != 4:
        missing = set(EXPECTED) - set(present)
        raise ValueError(f"أعمدة ناقصة أو غير متطابقة: {missing}. الموجود: {list(df.columns)}")
    return df[present].copy()


def merge_xlsx_files(
    folder: Path | None = None,
    output_path: Path | None = None,
    pattern: str = "*.xlsx",
) -> Path:
    folder = folder or Path(__file__).resolve().parent
    output_path = output_path or (folder / "merged.xlsx")

    paths = sorted(folder.glob(pattern))
    # لا تدمج ملف الإخراج إذا كان موجوداً من تشغيل سابق
    paths = [p for p in paths if p.resolve() != output_path.resolve()]

    if not paths:
        raise FileNotFoundError(f"لا يوجد ملفات {pattern} في {folder}")

    frames: list[pd.DataFrame] = []
    for path in paths:
        df = pd.read_excel(path, engine="openpyxl")
        df = _normalize_columns(df)
        frames.append(df)

    merged = pd.concat(frames, ignore_index=True)
    merged.to_excel(output_path, index=False, engine="openpyxl")
    return output_path


if __name__ == "__main__":
    out = merge_xlsx_files()
    print(f"تم الدمج في: {out}")
