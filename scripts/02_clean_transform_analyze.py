"""End-to-end Data Cleaning, Feature Engineering, EDA, Segmentation & Statistical Analysis.

Reads raw dataset/CC GENERAL.csv (read-only), generates:
- dataset/cc_general_cleaned.csv
- dataset/cc_general_transformed.csv
- scripts/analysis_summary.json (verified metrics for reports and validation)
"""

import json
import os
import numpy as np
import pandas as pd
from scipy import stats
from sklearn.cluster import KMeans
from sklearn.decomposition import PCA
from sklearn.metrics import calinski_harabasz_score, davies_bouldin_score, silhouette_score
from sklearn.preprocessing import StandardScaler

RAW_PATH = os.path.join("dataset", "CC GENERAL.csv")
CLEAN_PATH = os.path.join("dataset", "cc_general_cleaned.csv")
TRANS_PATH = os.path.join("dataset", "cc_general_transformed.csv")
SUMMARY_PATH = os.path.join("script", "analysis_summary.json")


def clean_dataset(raw_df: pd.DataFrame) -> tuple[pd.DataFrame, dict]:
    """Apply documented cleaning rules while preserving raw distributions."""
    df = raw_df.copy()
    audit = {"raw_rows": int(len(df)), "raw_cols": int(len(df.columns))}

    # 1. CREDIT_LIMIT missing (1 row: C15349, TENURE == 6)
    cl_missing_mask = df["CREDIT_LIMIT"].isna()
    tenure6_median_cl = float(df.loc[df["TENURE"] == 6, "CREDIT_LIMIT"].median())
    df["IS_CREDIT_LIMIT_IMPUTED"] = cl_missing_mask.astype(int)
    df.loc[cl_missing_mask, "CREDIT_LIMIT"] = tenure6_median_cl
    audit["credit_limit_imputed_count"] = int(cl_missing_mask.sum())
    audit["credit_limit_impute_value_tenure6_median"] = tenure6_median_cl

    # 2. MINIMUM_PAYMENTS missing (313 rows)
    mp_missing_mask = df["MINIMUM_PAYMENTS"].isna()
    mp_bal0_mask = mp_missing_mask & (df["BALANCE"] == 0)
    mp_bal_pos_mask = mp_missing_mask & (df["BALANCE"] > 0)

    valid_pos = df.loc[df["MINIMUM_PAYMENTS"].notna() & (df["BALANCE"] > 0)]
    median_mp_bal_ratio = float((valid_pos["MINIMUM_PAYMENTS"] / valid_pos["BALANCE"]).median())

    df["IS_MIN_PAYMENTS_IMPUTED"] = mp_missing_mask.astype(int)
    df.loc[mp_bal0_mask, "MINIMUM_PAYMENTS"] = 0.0
    df.loc[mp_bal_pos_mask, "MINIMUM_PAYMENTS"] = df.loc[mp_bal_pos_mask, "BALANCE"] * median_mp_bal_ratio

    audit["min_payments_imputed_total"] = int(mp_missing_mask.sum())
    audit["min_payments_imputed_zero_balance"] = int(mp_bal0_mask.sum())
    audit["min_payments_imputed_pos_balance"] = int(mp_bal_pos_mask.sum())
    audit["median_mp_to_balance_ratio"] = round(median_mp_bal_ratio, 6)

    # 3. CASH_ADVANCE_FREQUENCY > 1.0 (8 rows)
    ca_gt1_mask = df["CASH_ADVANCE_FREQUENCY"] > 1.0
    df["CASH_ADVANCE_FREQUENCY_RAW"] = df["CASH_ADVANCE_FREQUENCY"]
    df["IS_CA_FREQ_CAPPED"] = ca_gt1_mask.astype(int)
    df["CASH_ADVANCE_FREQUENCY"] = df["CASH_ADVANCE_FREQUENCY"].clip(upper=1.0)
    audit["ca_freq_capped_count"] = int(ca_gt1_mask.sum())

    # 4. Flag arithmetic mismatches without altering raw spend amounts
    purch_diff = (df["PURCHASES"] - (df["ONEOFF_PURCHASES"] + df["INSTALLMENTS_PURCHASES"])).abs()
    df["IS_PURCHASE_SUM_MISMATCH"] = (purch_diff > 0.01).astype(int)
    df["IS_PURCHASE_TRX_MISMATCH"] = (
        ((df["PURCHASES"] == 0) & (df["PURCHASES_TRX"] > 0))
        | ((df["PURCHASES"] > 0) & (df["PURCHASES_TRX"] == 0))
    ).astype(int)
    audit["purchase_sum_mismatch_count"] = int(df["IS_PURCHASE_SUM_MISMATCH"].sum())
    audit["purchase_trx_mismatch_count"] = int(df["IS_PURCHASE_TRX_MISMATCH"].sum())

    audit["cleaned_rows"] = int(len(df))
    audit["cleaned_cols"] = int(len(df.columns))
    audit["remaining_nulls"] = int(df.isna().sum().sum())
    return df, audit


def engineer_features(clean_df: pd.DataFrame) -> pd.DataFrame:
    """Create behavioral, utilization, channel, and repayment features."""
    df = clean_df.copy()

    # Financial & behavioral ratios
    df["UTILIZATION_RATIO"] = df["BALANCE"] / df["CREDIT_LIMIT"]
    df["MONTHLY_AVG_PURCHASES"] = df["PURCHASES"] / df["TENURE"]
    df["MONTHLY_AVG_CASH_ADVANCE"] = df["CASH_ADVANCE"] / df["TENURE"]
    df["MONTHLY_AVG_PAYMENTS"] = df["PAYMENTS"] / df["TENURE"]
    df["TOTAL_VOLUME"] = df["PURCHASES"] + df["CASH_ADVANCE"]

    df["AVG_PURCHASE_TICKET"] = np.where(
        df["PURCHASES_TRX"] > 0, df["PURCHASES"] / df["PURCHASES_TRX"], 0.0
    )
    df["AVG_CASH_ADVANCE_TICKET"] = np.where(
        df["CASH_ADVANCE_TRX"] > 0, df["CASH_ADVANCE"] / df["CASH_ADVANCE_TRX"], 0.0
    )
    df["PAYMENT_TO_MIN_RATIO"] = np.where(
        df["MINIMUM_PAYMENTS"] > 0, df["PAYMENTS"] / df["MINIMUM_PAYMENTS"], 0.0
    )
    df["PAYMENT_TO_BALANCE_RATIO"] = np.where(
        df["BALANCE"] > 0, df["PAYMENTS"] / df["BALANCE"], 0.0
    )
    df["CASH_ADVANCE_SHARE"] = np.where(
        df["TOTAL_VOLUME"] > 0, df["CASH_ADVANCE"] / df["TOTAL_VOLUME"], 0.0
    )
    sub_sum = df["ONEOFF_PURCHASES"] + df["INSTALLMENTS_PURCHASES"]
    df["INSTALLMENT_SHARE"] = np.where(
        sub_sum > 0, df["INSTALLMENTS_PURCHASES"] / sub_sum, 0.0
    )

    # Categorical behavioral tiers (Bahasa Indonesia labels for business readiness)
    df["UTILIZATION_TIER"] = pd.cut(
        df["UTILIZATION_RATIO"],
        bins=[-0.001, 0.10, 0.30, 0.75, 100.0],
        labels=["Rendah (<10%)", "Moderat (10-30%)", "Tinggi (30-75%)", "Kritis (>75%)"],
    ).astype(str)

    conditions_channel = [
        (df["ONEOFF_PURCHASES"] == 0) & (df["INSTALLMENTS_PURCHASES"] == 0),
        (df["ONEOFF_PURCHASES"] > 0) & (df["INSTALLMENTS_PURCHASES"] == 0),
        (df["ONEOFF_PURCHASES"] == 0) & (df["INSTALLMENTS_PURCHASES"] > 0),
        (df["ONEOFF_PURCHASES"] > 0) & (df["INSTALLMENTS_PURCHASES"] > 0),
    ]
    choices_channel = ["Non-Pembeli", "One-Off Saja", "Cicilan Saja", "Campuran"]
    df["PURCHASE_CHANNEL_TYPE"] = np.select(conditions_channel, choices_channel, default="Lainnya")

    conditions_repay = [
        df["PRC_FULL_PAYMENT"] == 0,
        (df["PRC_FULL_PAYMENT"] > 0) & (df["PRC_FULL_PAYMENT"] < 1.0),
        df["PRC_FULL_PAYMENT"] >= 1.0,
    ]
    choices_repay = ["Revolver Murni (0%)", "Pembayar Penuh Sebagian", "Pembayar Penuh Konsisten (100%)"]
    df["REPAYMENT_PROFILE"] = np.select(conditions_repay, choices_repay, default="Lainnya")

    df["CASH_ADVANCE_USER_FLAG"] = np.where(df["CASH_ADVANCE"] > 0, "Pengguna Tarik Tunai", "Non-Tarik Tunai")

    df["TENURE_GROUP"] = pd.cut(
        df["TENURE"],
        bins=[0, 9, 11, 12],
        labels=["Pendek (6-9 Bln)", "Menengah (10-11 Bln)", "Penuh (12 Bln)"],
    ).astype(str)

    return df


def run_segmentation(df: pd.DataFrame) -> tuple[pd.DataFrame, dict]:
    """Run K-Means clustering with k=2..8 validation and select k=5."""
    features = [
        "BALANCE", "BALANCE_FREQUENCY", "PURCHASES", "ONEOFF_PURCHASES", "INSTALLMENTS_PURCHASES",
        "CASH_ADVANCE", "PURCHASES_FREQUENCY", "ONEOFF_PURCHASES_FREQUENCY",
        "PURCHASES_INSTALLMENTS_FREQUENCY", "CASH_ADVANCE_FREQUENCY", "CASH_ADVANCE_TRX",
        "PURCHASES_TRX", "CREDIT_LIMIT", "PAYMENTS", "MINIMUM_PAYMENTS", "PRC_FULL_PAYMENT", "TENURE",
    ]
    log_cols = [
        "BALANCE", "PURCHASES", "ONEOFF_PURCHASES", "INSTALLMENTS_PURCHASES", "CASH_ADVANCE",
        "CASH_ADVANCE_TRX", "PURCHASES_TRX", "CREDIT_LIMIT", "PAYMENTS", "MINIMUM_PAYMENTS",
    ]

    X = df[features].copy()
    for c in log_cols:
        X[c] = np.log1p(X[c])
    scaler = StandardScaler()
    Xs = scaler.fit_transform(X)

    k_eval = []
    for k in range(2, 9):
        km = KMeans(n_clusters=k, random_state=42, n_init=20)
        lbl = km.fit_predict(Xs)
        k_eval.append({
            "k": k,
            "inertia": round(float(km.inertia_), 2),
            "silhouette": round(float(silhouette_score(Xs, lbl)), 4),
            "calinski_harabasz": round(float(calinski_harabasz_score(Xs, lbl)), 2),
            "davies_bouldin": round(float(davies_bouldin_score(Xs, lbl)), 4),
        })

    # Optimal k = 5
    km5 = KMeans(n_clusters=5, random_state=42, n_init=20)
    raw_labels = km5.fit_predict(Xs)

    # Order clusters deterministically by behavioral persona
    temp = df.copy()
    temp["RAW_CL"] = raw_labels
    means = temp.groupby("RAW_CL")[["PURCHASES", "CASH_ADVANCE", "INSTALLMENTS_PURCHASES", "BALANCE"]].mean()

    # Map each cluster ID cleanly by dominant signature
    mapping = {}
    for cid, row in means.iterrows():
        if row["PURCHASES"] > 2000 and row["CASH_ADVANCE"] < 200:
            mapping[cid] = ("Segmen 1: Pembeli Aktif Bernilai Tinggi", "High-Value Active Shoppers")
        elif row["BALANCE"] > 2800 and row["CASH_ADVANCE"] > 2000 and row["PURCHASES"] > 1000:
            mapping[cid] = ("Segmen 2: Hibrida Utilitas Tinggi", "High-Utilization Hybrid Revolvers")
        elif row["CASH_ADVANCE"] > 1000 and row["PURCHASES"] < 200:
            mapping[cid] = ("Segmen 3: Dominan Tarik Tunai", "Cash Advance Reliant Revolvers")
        elif row["INSTALLMENTS_PURCHASES"] > 400 and row["PURCHASES"] < 1000:
            mapping[cid] = ("Segmen 4: Pengguna Cicilan Rutin", "Frequent Installment Payers")
        else:
            mapping[cid] = ("Segmen 5: Pemegang Kartu Pasif", "Low-Activity Dormant Holders")

    out = df.copy()
    out["CLUSTER_ID"] = raw_labels
    out["SEGMENT_NAME"] = [mapping[c][0] for c in raw_labels]
    out["SEGMENT_NAME_EN"] = [mapping[c][1] for c in raw_labels]

    pca = PCA(n_components=2, random_state=42)
    coords = pca.fit_transform(Xs)
    out["PCA_1"] = np.round(coords[:, 0], 4)
    out["PCA_2"] = np.round(coords[:, 1], 4)

    seg_meta = {
        "k_selected": 5,
        "features_used": features,
        "log1p_features": log_cols,
        "k_evaluation": k_eval,
        "pca_2d_explained_variance_ratio": [round(float(v), 4) for v in pca.explained_variance_ratio_],
        "pca_2d_total_variance": round(float(pca.explained_variance_ratio_.sum()), 4),
    }
    return out, seg_meta


def compute_analysis_summary(raw_df: pd.DataFrame, clean_df: pd.DataFrame, trans_df: pd.DataFrame, audit: dict, seg_meta: dict) -> dict:
    """Generate comprehensive summary statistics, Kruskal-Wallis tests, and breakdowns."""
    summary = {"audit": audit, "segmentation_meta": seg_meta}

    # Portfolio KPIs
    summary["portfolio_kpis"] = {
        "total_customers": int(len(trans_df)),
        "total_balance": round(float(trans_df["BALANCE"].sum()), 2),
        "avg_balance": round(float(trans_df["BALANCE"].mean()), 2),
        "median_balance": round(float(trans_df["BALANCE"].median()), 2),
        "total_purchases": round(float(trans_df["PURCHASES"].sum()), 2),
        "avg_purchases": round(float(trans_df["PURCHASES"].mean()), 2),
        "median_purchases": round(float(trans_df["PURCHASES"].median()), 2),
        "total_oneoff_purchases": round(float(trans_df["ONEOFF_PURCHASES"].sum()), 2),
        "total_installments_purchases": round(float(trans_df["INSTALLMENTS_PURCHASES"].sum()), 2),
        "total_cash_advance": round(float(trans_df["CASH_ADVANCE"].sum()), 2),
        "avg_cash_advance": round(float(trans_df["CASH_ADVANCE"].mean()), 2),
        "total_credit_limit": round(float(trans_df["CREDIT_LIMIT"].sum()), 2),
        "avg_credit_limit": round(float(trans_df["CREDIT_LIMIT"].mean()), 2),
        "median_credit_limit": round(float(trans_df["CREDIT_LIMIT"].median()), 2),
        "total_payments": round(float(trans_df["PAYMENTS"].sum()), 2),
        "avg_payments": round(float(trans_df["PAYMENTS"].mean()), 2),
        "portfolio_weighted_utilization": round(float(trans_df["BALANCE"].sum() / trans_df["CREDIT_LIMIT"].sum()), 4),
        "avg_utilization_ratio": round(float(trans_df["UTILIZATION_RATIO"].mean()), 4),
        "median_utilization_ratio": round(float(trans_df["UTILIZATION_RATIO"].median()), 4),
        "pct_util_over_75": round(float((trans_df["UTILIZATION_RATIO"] > 0.75).mean() * 100), 2),
        "pct_cash_advance_users": round(float((trans_df["CASH_ADVANCE"] > 0).mean() * 100), 2),
        "pct_zero_purchasers": round(float((trans_df["PURCHASES"] == 0).mean() * 100), 2),
        "pct_never_full_pay": round(float((trans_df["PRC_FULL_PAYMENT"] == 0).mean() * 100), 2),
        "pct_always_full_pay": round(float((trans_df["PRC_FULL_PAYMENT"] == 1.0).mean() * 100), 2),
        "avg_prc_full_payment": round(float(trans_df["PRC_FULL_PAYMENT"].mean()), 4),
        "avg_tenure": round(float(trans_df["TENURE"].mean()), 2),
    }

    # Segment profiles
    seg_cols = [
        "BALANCE", "PURCHASES", "ONEOFF_PURCHASES", "INSTALLMENTS_PURCHASES", "CASH_ADVANCE",
        "PURCHASES_FREQUENCY", "CASH_ADVANCE_FREQUENCY", "PURCHASES_TRX", "CASH_ADVANCE_TRX",
        "CREDIT_LIMIT", "PAYMENTS", "MINIMUM_PAYMENTS", "PRC_FULL_PAYMENT",
        "UTILIZATION_RATIO", "TENURE", "MONTHLY_AVG_PURCHASES", "AVG_PURCHASE_TICKET",
    ]
    seg_profiles = {}
    for seg_name, grp in trans_df.groupby("SEGMENT_NAME"):
        seg_profiles[seg_name] = {
            "count": int(len(grp)),
            "pct_customers": round(float(len(grp) / len(trans_df) * 100), 2),
            "share_balance_pct": round(float(grp["BALANCE"].sum() / trans_df["BALANCE"].sum() * 100), 2),
            "share_purchases_pct": round(float(grp["PURCHASES"].sum() / trans_df["PURCHASES"].sum() * 100), 2),
            "share_cash_advance_pct": round(float(grp["CASH_ADVANCE"].sum() / trans_df["CASH_ADVANCE"].sum() * 100), 2),
            "share_payments_pct": round(float(grp["PAYMENTS"].sum() / trans_df["PAYMENTS"].sum() * 100), 2),
            "share_credit_limit_pct": round(float(grp["CREDIT_LIMIT"].sum() / trans_df["CREDIT_LIMIT"].sum() * 100), 2),
            "means": {c: round(float(grp[c].mean()), 4) for c in seg_cols},
            "medians": {c: round(float(grp[c].median()), 4) for c in seg_cols},
        }
    summary["segment_profiles"] = seg_profiles

    # Kruskal-Wallis H-tests across the 5 segments
    kw_results = {}
    groups = [grp for _, grp in trans_df.groupby("SEGMENT_NAME")]
    for c in ["BALANCE", "PURCHASES", "CASH_ADVANCE", "CREDIT_LIMIT", "PAYMENTS", "UTILIZATION_RATIO", "PRC_FULL_PAYMENT", "TENURE"]:
        h_stat, p_val = stats.kruskal(*[g[c].values for g in groups])
        kw_results[c] = {"H_stat": round(float(h_stat), 2), "p_value": float(p_val)}
    summary["kruskal_wallis_by_segment"] = kw_results

    # Breakdowns by categorical tiers
    summary["utilization_tier_breakdown"] = (
        trans_df.groupby("UTILIZATION_TIER")
        .agg(
            customers=("CUST_ID", "count"),
            avg_balance=("BALANCE", "mean"),
            avg_cash_advance=("CASH_ADVANCE", "mean"),
            avg_purchases=("PURCHASES", "mean"),
            avg_prc_full_payment=("PRC_FULL_PAYMENT", "mean"),
        )
        .round(4)
        .to_dict(orient="index")
    )
    summary["channel_breakdown"] = (
        trans_df.groupby("PURCHASE_CHANNEL_TYPE")
        .agg(
            customers=("CUST_ID", "count"),
            total_purchases=("PURCHASES", "sum"),
            avg_purchases=("PURCHASES", "mean"),
            avg_balance=("BALANCE", "mean"),
            avg_prc_full_payment=("PRC_FULL_PAYMENT", "mean"),
        )
        .round(4)
        .to_dict(orient="index")
    )
    summary["repayment_breakdown"] = (
        trans_df.groupby("REPAYMENT_PROFILE")
        .agg(
            customers=("CUST_ID", "count"),
            avg_balance=("BALANCE", "mean"),
            avg_utilization=("UTILIZATION_RATIO", "mean"),
            avg_cash_advance=("CASH_ADVANCE", "mean"),
            avg_purchases=("PURCHASES", "mean"),
        )
        .round(4)
        .to_dict(orient="index")
    )
    summary["tenure_breakdown"] = (
        trans_df.groupby("TENURE")
        .agg(
            customers=("CUST_ID", "count"),
            avg_balance=("BALANCE", "mean"),
            avg_purchases=("PURCHASES", "mean"),
            avg_cash_advance=("CASH_ADVANCE", "mean"),
            avg_credit_limit=("CREDIT_LIMIT", "mean"),
            avg_utilization=("UTILIZATION_RATIO", "mean"),
        )
        .round(4)
        .to_dict(orient="index")
    )

    # Top Spearman correlations with key outcomes
    corr_cols = [
        "BALANCE", "PURCHASES", "ONEOFF_PURCHASES", "INSTALLMENTS_PURCHASES",
        "CASH_ADVANCE", "PURCHASES_FREQUENCY", "CASH_ADVANCE_FREQUENCY",
        "CREDIT_LIMIT", "PAYMENTS", "PRC_FULL_PAYMENT", "UTILIZATION_RATIO", "TENURE",
    ]
    spearman = trans_df[corr_cols].corr(method="spearman").round(4)
    pearson = trans_df[corr_cols].corr(method="pearson").round(4)
    summary["spearman_corr"] = spearman.to_dict()
    summary["pearson_corr"] = pearson.to_dict()

    return summary


def main() -> None:
    raw_df = pd.read_csv(RAW_PATH)
    clean_df, audit = clean_dataset(raw_df)
    clean_df.to_csv(CLEAN_PATH, index=False)

    feat_df = engineer_features(clean_df)
    trans_df, seg_meta = run_segmentation(feat_df)
    trans_df.to_csv(TRANS_PATH, index=False)

    summary = compute_analysis_summary(raw_df, clean_df, trans_df, audit, seg_meta)
    with open(SUMMARY_PATH, "w", encoding="utf-8") as f:
        json.dump(summary, f, indent=2)

    print("Cleaned saved:", CLEAN_PATH, clean_df.shape)
    print("Transformed saved:", TRANS_PATH, trans_df.shape)
    print("Summary saved:", SUMMARY_PATH)
    print("Portfolio Weighted Utilization:", summary["portfolio_kpis"]["portfolio_weighted_utilization"])
    print("\nSegment distribution:")
    for k, v in summary["segment_profiles"].items():
        print(f"  {k}: n={v['count']} ({v['pct_customers']}%), bal_share={v['share_balance_pct']}%, purch_share={v['share_purchases_pct']}%, ca_share={v['share_cash_advance_pct']}%")


if __name__ == "__main__":
    main()
