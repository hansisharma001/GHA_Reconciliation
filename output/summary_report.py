import pandas as pd
 
 
def build_summary(final_mapping_df: pd.DataFrame) -> pd.DataFrame:
    """
    Build Business Summary from Final Mapping.
    """
 
    df = final_mapping_df.copy()
 
    # -----------------------------
    # Approval Date -> Month
    # -----------------------------
    df["ApprovalDate"] = pd.to_datetime(
        df["ApprovalDate"],
        errors="coerce"
    )
 
    df["Month"] = df["ApprovalDate"].dt.strftime("%Y-%m")

 
    # -----------------------------
    # Numeric Columns
    # -----------------------------
    for col in [
        "PaymentAmount",
        "Cash Amount",
        "Credit Card Amount",
        "Amount_DSR",
    ]:
        if col in df.columns:
            df[col] = (
                pd.to_numeric(df[col], errors="coerce")
                .fillna(0)
            )
 
    # -----------------------------
    # Only matched rows
    # -----------------------------
    matched = df[
        df["PNR_Matched"].astype(str).str.upper() == "YES"
    ].copy()
 
    # -----------------------------
    # NAV Collection
    # -----------------------------
    nav_collection = (
        df.groupby(
            ["Month", "Location", "Currency"],
            as_index=False
        )["PaymentAmount"]
        .sum()
        .rename(columns={
            "PaymentAmount": "NAV Collection"
        })
    )
 
    # -----------------------------
    # Matched Cash
    # -----------------------------
    matched_cash = (
        matched.groupby(
            ["Month", "Location", "Currency"],
            as_index=False
        )["Cash Amount"]
        .sum()
        .rename(columns={
            "Cash Amount": "Matched Cash"
        })
    )
 
    # -----------------------------
    # Matched Other Than Cash
    # -----------------------------
    matched_card = (
        matched.groupby(
            ["Month", "Location", "Currency"],
            as_index=False
        )["Credit Card Amount"]
        .sum()
        .rename(columns={
            "Credit Card Amount": "Matched Other Than Cash"
        })
    )
 
    # -----------------------------
    # DSR Total
    # -----------------------------
    dsr_total = (
        matched.groupby(
            ["Month", "Location", "Currency"],
            as_index=False
        )["Amount_DSR"]
        .sum()
        .rename(columns={
            "Amount_DSR": "DSR Total"
        })
    )
 
    # -----------------------------
    # Merge Everything
    # -----------------------------
    summary = nav_collection
 
    summary = summary.merge(
        matched_cash,
        how="left",
        on=["Month", "Location", "Currency"]
    )
 
    summary = summary.merge(
        matched_card,
        how="left",
        on=["Month", "Location", "Currency"]
    )
 
    summary = summary.merge(
        dsr_total,
        how="left",
        on=["Month", "Location", "Currency"]
    )
 
    summary.fillna(0, inplace=True)
 
    # -----------------------------
    # Exception
    # -----------------------------
    summary["Exception Status"] = summary.apply(
        lambda x:
        "PASS"
        if round(x["NAV Collection"], 2)
        == round(x["DSR Total"], 2)
        else "FAIL",
        axis=1,
    )
 
    summary = summary[
        [
            "Month",
            "Location",
            "Currency",
            "NAV Collection",
            "Matched Cash",
            "Matched Other Than Cash",
            "DSR Total",
            "Exception Status",
        ]
    ]
 
    return summary