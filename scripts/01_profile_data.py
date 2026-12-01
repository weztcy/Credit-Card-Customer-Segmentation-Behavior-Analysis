"""Stage 2-3: Data Understanding and Profiling Script for CC GENERAL.csv."""

import os
import pandas as pd
import numpy as np

RAW_PATH = os.path.join("dataset", "CC GENERAL.csv")
df = pd.read_csv(RAW_PATH)

print("=== BASIC SHAPE & DTYPES ===")
print("Rows:", len(df), "Cols:", len(df.columns))
print(df.dtypes)

print("\n=== MISSING VALUES ===")
missing = df.isnull().sum()
missing_pct = (missing / len(df)) * 100
print(pd.DataFrame({"missing": missing, "pct": missing_pct.round(4)}))

print("\n=== DUPLICATES & CUST_ID ===")
print("Exact duplicate rows:", df.duplicated().sum())
print("Duplicate CUST_ID:", df["CUST_ID"].duplicated().sum())
print("CUST_ID pattern non-matching C+digits:", (~df["CUST_ID"].astype(str).str.match(r"^C\d+$")).sum())
print("CUST_ID min/max:", df["CUST_ID"].min(), df["CUST_ID"].max())

print("\n=== DESCRIPTIVE STATS ===")
num_cols = df.select_dtypes(include=[np.number]).columns.tolist()
desc = df[num_cols].describe(percentiles=[0.01, 0.05, 0.25, 0.5, 0.75, 0.95, 0.99]).T
desc["skew"] = df[num_cols].skew()
desc["zeros"] = (df[num_cols] == 0).sum()
desc["negatives"] = (df[num_cols] < 0).sum()
print(desc[["count", "mean", "std", "min", "25%", "50%", "75%", "95%", "99%", "max", "skew", "zeros", "negatives"]].to_string())

print("\n=== CONSISTENCY & VALIDITY CHECKS ===")
# 1. PURCHASES vs ONEOFF_PURCHASES + INSTALLMENTS_PURCHASES
diff_purch = (df["PURCHASES"] - (df["ONEOFF_PURCHASES"] + df["INSTALLMENTS_PURCHASES"])).abs()
print("PURCHASES != ONEOFF + INSTALLMENTS (abs diff > 0.01):", (diff_purch > 0.01).sum())
print("PURCHASES != ONEOFF + INSTALLMENTS (abs diff > 1.00):", (diff_purch > 1.00).sum())
if (diff_purch > 0.01).sum() > 0:
    print(df.loc[diff_purch > 0.01, ["CUST_ID", "PURCHASES", "ONEOFF_PURCHASES", "INSTALLMENTS_PURCHASES"]].head(10).to_string())

# 2. Frequencies outside [0, 1]
freq_cols = [c for c in num_cols if "FREQUENCY" in c or c == "PRC_FULL_PAYMENT"]
for c in freq_cols:
    gt1 = (df[c] > 1.0).sum()
    lt0 = (df[c] < 0.0).sum()
    print(f"{c}: <0={lt0}, >1={gt1}, max={df[c].max():.6f}")
    if gt1 > 0:
        print(df.loc[df[c] > 1.0, ["CUST_ID", c, "CASH_ADVANCE", "CASH_ADVANCE_TRX", "TENURE"]].head(10).to_string())

# 3. PURCHASES == 0 vs PURCHASES_TRX > 0 or PURCHASES_FREQUENCY > 0
print("PURCHASES == 0 & PURCHASES_TRX > 0:", ((df["PURCHASES"] == 0) & (df["PURCHASES_TRX"] > 0)).sum())
print("PURCHASES > 0 & PURCHASES_TRX == 0:", ((df["PURCHASES"] > 0) & (df["PURCHASES_TRX"] == 0)).sum())
print("CASH_ADVANCE == 0 & CASH_ADVANCE_TRX > 0:", ((df["CASH_ADVANCE"] == 0) & (df["CASH_ADVANCE_TRX"] > 0)).sum())
print("CASH_ADVANCE > 0 & CASH_ADVANCE_TRX == 0:", ((df["CASH_ADVANCE"] > 0) & (df["CASH_ADVANCE_TRX"] == 0)).sum())

# 4. Missing MINIMUM_PAYMENTS details
mp_null = df[df["MINIMUM_PAYMENTS"].isnull()]
print("\nMINIMUM_PAYMENTS null count:", len(mp_null))
print("Among MINIMUM_PAYMENTS null, PAYMENTS == 0:", (mp_null["PAYMENTS"] == 0).sum())
print("Among MINIMUM_PAYMENTS null, PAYMENTS > 0:", (mp_null["PAYMENTS"] > 0).sum())
print("Among MINIMUM_PAYMENTS null, BALANCE == 0:", (mp_null["BALANCE"] == 0).sum())
print("Among MINIMUM_PAYMENTS null, BALANCE > 0:", (mp_null["BALANCE"] > 0).sum())
print(mp_null[["CUST_ID", "BALANCE", "PAYMENTS", "PURCHASES", "CASH_ADVANCE", "CREDIT_LIMIT", "TENURE"]].describe().to_string())

# 5. Missing CREDIT_LIMIT row
print("\nCREDIT_LIMIT null row:")
print(df[df["CREDIT_LIMIT"].isnull()].to_string())

# 6. TENURE value counts
print("\nTENURE distribution:")
print(df["TENURE"].value_counts().sort_index())

# 7. IQR outliers count per column
print("\n=== IQR OUTLIER COUNTS (1.5 * IQR) ===")
for c in num_cols:
    q1 = df[c].quantile(0.25)
    q3 = df[c].quantile(0.75)
    iqr = q3 - q1
    lower = q1 - 1.5 * iqr
    upper = q3 + 1.5 * iqr
    out_cnt = ((df[c] < lower) | (df[c] > upper)).sum()
    print(f"{c}: outliers={out_cnt} ({out_cnt/len(df)*100:.2f}%), bounds=[{lower:.2f}, {upper:.2f}]")
