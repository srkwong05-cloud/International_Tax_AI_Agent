
import pandas as pd
from pathlib import Path
from datetime import datetime

def apply_approved_correction(
    entity,
    field,
    corrected_value,
    approved_by="Associate"
):
    source_file = Path("sample_5471_review.xlsx")
    output_file = Path("corrected_5471_review.xlsx")
    log_file = Path("correction_audit_log.xlsx")

    # Preserve the original source workbook
    if output_file.exists():
        df = pd.read_excel(output_file, dtype=object)
    else:
        df = pd.read_excel(source_file, dtype=object)

    # Locate the specific entity and field
    matching_rows = (
        (df["Entity"] == entity) &
        (df["Field"] == field)
    )

    if matching_rows.sum() != 1:
        raise ValueError(
            "Correction requires exactly one matching record."
        )

    old_value = df.loc[
        matching_rows, "Current Year"
    ].iloc[0]

    # Apply the approved correction
    df.loc[matching_rows, "Current Year"] = corrected_value

    # Save corrected copy
    df.to_excel(output_file, index=False)

    # Record the correction
    log_entry = pd.DataFrame([{
        "Timestamp": datetime.now().isoformat(timespec="seconds"),
        "Entity": entity,
        "Field": field,
        "Original Value": old_value,
        "Corrected Value": corrected_value,
        "Approved By": approved_by,
        "Status": "Applied to simulated dataset"
    }])

    if log_file.exists():
        existing_log = pd.read_excel(log_file)
        log_entry = pd.concat(
            [existing_log, log_entry],
            ignore_index=True
        )

    log_entry.to_excel(log_file, index=False)

    return {
        "entity": entity,
        "field": field,
        "old_value": old_value,
        "new_value": corrected_value,
        "output_file": str(output_file)
    }
