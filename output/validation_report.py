import pandas as pd
from pipeline.matcher import aggregate_dsr
 
def create_validation_report(master_df, mapping_df):
    """
    Validate Mapping against AGGREGATED DSR.
    Uses the same level of data as Mapping.
    """
 
    dsr = master_df.copy()
    mapping = mapping_df.copy()
 
    # -------------------------------------------------------
# Build Amount_dsr if it doesn't exist
# -------------------------------------------------------
    if "Amount_DSR" not in dsr.columns:
      dsr["Amount_DSR"] = (
        pd.to_numeric(dsr["Cash Amount"], errors="coerce").fillna(0)
        +
        pd.to_numeric(dsr["Credit Card Amount"], errors="coerce").fillna(0)
    )
 
# -------------------------------------------------------
# Normalize DSR exactly like matcher
# -------------------------------------------------------
    dsr["Location"] = (
    dsr["Location"]
    .astype(str)
    .str.strip()
    .str.upper()
)
 
    dsr["PNR"] = (
    dsr["PNR"]
    .astype(str)
    .str.strip()
    .str.upper()
)
 
# -------------------------------------------------------
# Aggregate DSR
# -------------------------------------------------------
    dsr_group = (
    dsr.groupby(
        ["Location", "PNR"],
        as_index=False,
        dropna=False
    )
    .agg({
        "Amount_DSR": "sum"
    })
)
 
    dsr_group["Amount_DSR"] = (
    pd.to_numeric(
        dsr_group["Amount_DSR"],
        errors="coerce"
    )
    .fillna(0)
    .round(2)
)
    mapping_keys = set(
    zip(
        mapping["Location"].astype(str).str.strip().str.upper(),
        mapping["PNR_DSR"].astype(str).str.strip().str.upper(),
        mapping["Amount_DSR"].round(2)
    )
)
 
    dsr_group["KEY"] = list(
    zip(
        dsr_group["Location"].astype(str).str.strip().str.upper(),
        dsr_group["PNR"].astype(str).str.strip().str.upper(),
        dsr_group["Amount_DSR"].round(2)
    )
)
 
    extra = dsr_group[~dsr_group["KEY"].isin(mapping_keys)]
 
   
 
 
# -------------------------------------------------------
# Normalize Mapping
# -------------------------------------------------------
    mapping["Location"] = (
    mapping["Location"]
    .astype(str)
    .str.strip()
    .str.upper()
)
 
    mapping["PNR_DSR"] = (
    mapping["PNR_DSR"]
    .astype(str)
    .str.strip()
    .str.upper()
)
 
    mapping["Amount_DSR"] = (
    pd.to_numeric(
        mapping["Amount_DSR"],
        errors="coerce"
    )
    .fillna(0)
    .round(2)
)
 
    
    # ----------------------------------------------------------
    # Compare
    # ----------------------------------------------------------
    results = []

    for _, dsr_row in dsr_group.iterrows():
 
        location = str(dsr_row["Location"]).strip()
        pnr = str(dsr_row["PNR"]).strip()
        amount = dsr_row["Amount_DSR"]
 
        pnr_match = mapping[
            mapping["PNR_DSR"].astype(str).str.strip() == pnr
        ]
 
        if pnr_match.empty:
 
            reason = "PNR NOT FOUND"
 
        else:
 
            loc_match = pnr_match[
                pnr_match["Location"].astype(str).str.strip() == location
            ]
 
            if loc_match.empty:
 
                reason = "LOCATION MISMATCH"
 
            else:
 
                amt_match = loc_match[
                    loc_match["Amount_DSR"] == amount
                ]
 
                if amt_match.empty:
 
                    reason = "AMOUNT MISMATCH"
 
                else:
                    continue
 
            results.append({
            "Location": location,
            "PNR": pnr,
            "Amount_DSR": amount,
            "Validation_Status": reason,
            "Rows_Clubbed": dsr_row.get("_dsr_clubbed", False)
        })
 
    missing_df = pd.DataFrame(results)
 
    
 
    if not missing_df.empty:
        print("\nBreakup:")
        print(missing_df["Validation_Status"].value_counts())
 
    return missing_df
 