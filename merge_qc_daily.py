# -*- coding: utf-8 -*-
"""
merge_qc_daily.py

خروجی نهایی: qc_final.xlsx با ستون‌های:
- داده‌های اصلی QC
- کیفیت روزانه از QCCities
- نمرات NPS از nps.xlsx (QC_CC)
- تعداد جذب روزانه از fielddataall.xlsx (daily_acq)
- ستون‌های tatbigh.xlsx (Activation, Tatbigh, تعداد راننده فعال، عکس، ... ، 4 طرف خودرو)
- تاریخ شمسی و هفته شمسی
"""

import os
import pandas as pd
import jdatetime

# =========================
# تنظیم مسیر و اسم فایل‌ها
# =========================
BASE_PATH       = r"C:\Users\Anita.Filabi\Desktop\Certificate"

QC_FILE         = os.path.join(BASE_PATH, "qc.xlsx")
QCCITIES_FILE   = os.path.join(BASE_PATH, "QCCities.xlsx")
NPS_FILE        = os.path.join(BASE_PATH, "nps.xlsx")
FIELDDATA_FILE  = os.path.join(BASE_PATH, "fielddataall.xlsx")
TATBIGH_FILE    = os.path.join(BASE_PATH, "tatbigh.xlsx")

OUT_FILE        = os.path.join(BASE_PATH, "qc_final.xlsx")

tat_cols_all = [
    "Tatbigh",
    "عکس",
    "بیمه",
    "ویدئو",
    "قرارداد",
    "مغایرت",
    "ثبت اشتباه",
    "فاقد مدارک",
    "کارت ماشین",
    "معاینه فنی",
    "گواهینامه",
    "وضوح",
    "4 طرف خودرو",
]

nps_cols = [
    "Presence Score",
    "Eduction Score",
    "مراجعه",
    "وضعیت حضور",
    "پوشش و رفتار مناسب",
    "مدت زمان ثبت نام",
    "مزایا",
    "تسویه روزانه",
    "پشتیبانی",
    "وعده ی غیرواقعی",
]

# =========================
# 1) خواندن فایل‌ها
# =========================
df_qc      = pd.read_excel(QC_FILE)
df_cities  = pd.read_excel(QCCITIES_FILE)
df_nps     = pd.read_excel(NPS_FILE, sheet_name="QC_CC")
df_field   = pd.read_excel(FIELDDATA_FILE)
df_tat     = pd.read_excel(TATBIGH_FILE)

# =========================
# 2) تاریخ‌ها
# =========================
df_qc["date"]     = pd.to_datetime(df_qc["date"])
df_cities["date"] = pd.to_datetime(df_cities["date"])
df_nps["date"]    = pd.to_datetime(df_nps["date"], dayfirst=True)
df_field["approvalDate"] = pd.to_datetime(df_field["approvalDate"])
df_tat["Date"]    = pd.to_datetime(df_tat["Date"])

# =========================
# 8) تاریخ شمسی و هفته شمسی
# =========================
def to_jalali_str(dt):
    if pd.isna(dt):
        return None
    jdt = jdatetime.datetime.fromgregorian(datetime=dt)
    return f"{jdt.year:04d}-{jdt.month:02d}-{jdt.day:02d}"

def to_jalali_week(dt):
    if pd.isna(dt):
        return None
    jdt = jdatetime.datetime.fromgregorian(datetime=dt)
    jdate = jdatetime.date(jdt.year, jdt.month, jdt.day)
    start_of_year = jdatetime.date(jdt.year, 1, 1)
    delta_days = (jdate - start_of_year).days
    week = delta_days // 7 + 1
    return week

# محاسبه تاریخ شمسی و هفته شمسی برای تمامی دیتافریم‌ها
df_qc["شمسی دیت"] = df_qc["date"].apply(to_jalali_str)
df_qc["هفته شمسی"] = df_qc["date"].apply(to_jalali_week)

df_field["شمسی دیت"] = df_field["approvalDate"].apply(to_jalali_str)
df_field["هفته شمسی"] = df_field["approvalDate"].apply(to_jalali_week)

df_tat["شمسی دیت"] = df_tat["Date"].apply(to_jalali_str)
df_tat["هفته شمسی"] = df_tat["Date"].apply(to_jalali_week)

# تبدیل ستون ID به id برای سازگاری با سایر دیتافریم‌ها
if "ID" in df_tat.columns:
    df_tat["id"] = df_tat["ID"]
elif "id" not in df_tat.columns:
    raise ValueError("ستون 'ID' یا 'id' در فایل tatbigh.xlsx یافت نشد!")

# حالا ستون‌های `شمسی دیت` و `هفته شمسی` برای تمام دیتافریم‌ها وجود دارند.

# =========================
# 4) تجمیع QCCities در سطح (date, id)
# =========================
agg_daily = (
    df_cities
    .groupby(["date", "id"], as_index=False)
    .agg(
        presenceQuality_daily=("presenceQuality", "mean"),
        banner_daily=("banner", "mean"),
        bannerQuality_daily=("bannerQuality", "mean"),
    )
)

df_qc_merged = df_qc.merge(
    agg_daily,
    on=["date", "id"],
    how="left",
)

# =========================
# 5) مرج NPS در سطح (date_only, id)
# =========================
df_qc_merged["date_only"] = df_qc_merged["date"].dt.date
df_nps["date_only"]       = df_nps["date"].dt.date

df_nps_sub = df_nps[["date_only", "id"] + nps_cols].copy()

df_final = df_qc_merged.merge(
    df_nps_sub,
    on=["date_only", "id"],
    how="left",
)

# =========================
# 6) daily_acq و Activation از fielddataall به صورت هفتگی
# =========================

# تبدیل تاریخ approvalDate به تاریخ شمسی و هفته شمسی
df_field["date_only"] = df_field["approvalDate"].dt.date

# محاسبه daily_acq (تعداد جذب روزانه) برای هر approverId در هر روز
acq_daily = (
    df_field
    .groupby(["date_only", "approverId"])["driverId"]
    .nunique()  # تعداد یکتای driverId در هر روز
    .reset_index(name="daily_acq")
)

# محاسبه weekly_acq (تعداد جذب هفتگی) برای هر approverId در بازه زمانی مشخص
acq_weekly = (
    df_field
    .groupby(["شمسی دیت", "approverId"])["approvalDate"]
    .count()
    .reset_index(name="weekly_acq")
)

# محاسبه تعداد راننده‌های فعال به صورت هفتگی
active_drivers_weekly = (
    df_field
    .groupby(["شمسی دیت", "approverId"])
    .agg(
        active_drivers=("firstWeekRideCount", lambda x: (x >= 3).sum())  # تعداد رانندگان فعال
    )
    .reset_index()
)

# محاسبه Activation به صورت هفتگی (نسبت رانندگان فعال به کل جذب)
activation_weekly = (
    active_drivers_weekly
    .merge(acq_weekly, on=["شمسی دیت", "approverId"], how="left")
    .assign(
        Activation=lambda x: (x["active_drivers"] / x["weekly_acq"] * 100).fillna(0).round(2)
    )
    .drop(columns=["weekly_acq"])  # حذف ستون موقت weekly_acq
)

# =========================
# مرج daily_acq، weekly_acq و Activation به df_final
# =========================
df_final = df_final.merge(
    acq_daily,
    left_on=["date_only", "id"],  # استفاده از "id" یا "approverId" برای بازاریاب‌ها
    right_on=["date_only", "approverId"],
    how="left"
)

df_final = df_final.merge(
    acq_weekly,
    left_on=["شمسی دیت", "id"],  # استفاده از "id" یا "approverId" برای بازاریاب‌ها
    right_on=["شمسی دیت", "approverId"],
    how="left"
)

df_final = df_final.merge(
    activation_weekly,
    left_on=["شمسی دیت", "id"],  # استفاده از "id" یا "approverId" برای بازاریاب‌ها
    right_on=["شمسی دیت", "approverId"],
    how="left",
    suffixes=("", "_from_field")
)

# =========================
# 7) مرج ستون‌های خاص از tatbigh به df_final
# =========================
# بررسی وجود ستون‌های مورد نظر در df_tat
available_tat_cols = [col for col in tat_cols_all if col in df_tat.columns]
missing_cols = [col for col in tat_cols_all if col not in df_tat.columns]

if missing_cols:
    print(f"⚠️ هشدار: ستون‌های زیر در فایل tatbigh.xlsx یافت نشد: {missing_cols}")

# بررسی وجود ستون‌های کلیدی برای مرج
if "شمسی دیت" not in df_tat.columns:
    raise ValueError("ستون 'شمسی دیت' در df_tat یافت نشد!")
if "id" not in df_tat.columns:
    raise ValueError("ستون 'id' در df_tat یافت نشد!")

# انتخاب ستون‌های موجود برای مرج
merge_cols = ["شمسی دیت", "id"] + available_tat_cols
df_final = df_final.merge(
    df_tat[merge_cols],  # فقط ستون‌های موجود را از df_tat اضافه می‌کنیم
    on=["شمسی دیت", "id"],  # مرج کردن با تاریخ شمسی و id
    how="left"
)

# در صورت وجود ستون Activation از fielddataall، آن را جایگزین می‌کنیم
if "Activation_from_field" in df_final.columns:
    df_final["Activation"] = df_final["Activation_from_field"].fillna(df_final.get("Activation", None))
    df_final.drop(columns=["Activation_from_field"], inplace=True, errors="ignore")

# =========================
# ذخیره‌سازی خروجی نهایی
# =========================
df_final.to_excel(OUT_FILE, index=False)

print("✅ تمام شد. فایل خروجی با ستون‌های جدید ساخته شد:")
print(OUT_FILE)
