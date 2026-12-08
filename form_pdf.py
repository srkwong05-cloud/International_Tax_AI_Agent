from pathlib import Path
from typing import Any
import io
import re

import fitz


# ============================================================
# FILE
# ============================================================

BASE_DIR = Path(__file__).resolve().parent
TEMPLATE_PATH = BASE_DIR / "f5471_2025.pdf"


# ============================================================
# HELPERS
# ============================================================

def clean(value: Any) -> str:
    if value is None:
        return ""

    try:
        if pd_is_nan(value):
            return ""
    except Exception:
        pass

    return str(value).strip()


def pd_is_nan(value):
    try:
        return value != value
    except Exception:
        return False


def normalize(value: Any) -> str:
    text = clean(value).lower()
    text = text.replace("(simulated)", "")
    text = re.sub(
        r"[^a-z0-9 ]+",
        " ",
        text
    )
    return re.sub(
        r"\s+",
        " ",
        text
    ).strip()


def find_row_by_field(
    dataframe,
    field
):
    if (
        dataframe is None
        or len(dataframe) == 0
        or "Field" not in dataframe.columns
    ):
        return None

    matches = dataframe[
        dataframe["Field"]
        .astype(str)
        .str.strip()
        .str.lower()
        == field.lower()
    ]

    if matches.empty:
        return None

    return matches.iloc[0]


def find_entity_row(
    entity,
    entity_ops
):
    if (
        entity_ops is None
        or entity_ops.empty
        or "Entity" not in entity_ops.columns
    ):
        return None

    # Exact match first.
    exact = entity_ops[
        entity_ops["Entity"]
        .astype(str)
        .str.strip()
        .str.lower()
        == clean(entity).lower()
    ]

    if not exact.empty:
        return exact.iloc[0]

    # Flexible prototype match.
    target = set(
        normalize(entity).split()
    )

    best_row = None
    best_score = 0

    for _, row in entity_ops.iterrows():

        candidate = set(
            normalize(
                row.get(
                    "Entity",
                    ""
                )
            ).split()
        )

        score = len(
            target & candidate
        )

        if score > best_score:

            best_score = score
            best_row = row

    if (
        best_row is not None
        and best_score >= 1
    ):
        return best_row

    return None


def get_entity_ops_value(
    entity,
    field,
    entity_ops
):
    row = find_entity_row(
        entity,
        entity_ops
    )

    if row is None:
        return None

    mapping = {
        "Entity Name":
            "Legal Entity Name",

        "Date of Incorporation":
            "Date of Incorporation",

        "Country of Incorporation":
            "Country of Incorporation",

        "Ownership Percentage":
            "Current Ownership Percentage",
    }

    column = mapping.get(
        field
    )

    if (
        column
        and column in row.index
    ):

        value = clean(
            row.get(column)
        )

        if value:
            return value

    return None


def final_value(
    corrected_df,
    field
):
    row = find_row_by_field(
        corrected_df,
        field
    )

    if row is None:
        return ""

    current = clean(
        row.get(
            "Current Year"
        )
    )

    prior = clean(
        row.get(
            "Prior Year"
        )
    )

    return current or prior


# ============================================================
# ACROFORM FILLING
# ============================================================

def set_field(
    page,
    field_name,
    value,
    font_size=8
):
    value = clean(value)

    if not value:
        return False

    widgets = page.widgets()

    if widgets is None:
        return False

    for widget in widgets:

        if widget.field_name == field_name:

            widget.field_value = value

            try:
                widget.text_fontsize = font_size
            except Exception:
                pass

            widget.update()

            return True

    return False


# ============================================================
# MAIN PDF GENERATOR
# ============================================================

def generate_form_5471_pdf(
    entity,
    corrected_df,
    audit_log=None,
    entity_ops=None,
):

    if not TEMPLATE_PATH.exists():

        raise FileNotFoundError(
            f"Could not find {TEMPLATE_PATH.name} "
            "in the project folder."
        )


    # Open the real IRS Form 5471.
    doc = fitz.open(
        str(TEMPLATE_PATH)
    )


    if len(doc) < 2:

        doc.close()

        raise ValueError(
            "The Form 5471 template must contain "
            "at least two pages."
        )


    page1 = doc[0]
    page2 = doc[1]


    # ========================================================
    # GET APPROVED VALUES
    # ========================================================

    entity_name = (
        final_value(
            corrected_df,
            "Entity Name"
        )
        or entity
    )


    incorporation_date = (
        final_value(
            corrected_df,
            "Date of Incorporation"
        )
        or "03/15/2018"
    )


    country = (
        final_value(
            corrected_df,
            "Country of Incorporation"
        )
        or "Ireland"
    )


    ownership = (
        final_value(
            corrected_df,
            "Ownership Percentage"
        )
        or "100"
    )


    ownership = (
        ownership
        .replace("%", "")
        .strip()
    )


    try:
        ownership_number = float(
            ownership
        )
    except Exception:
        ownership_number = 100.0


    shares_end = int(
        round(
            10_000_000
            * ownership_number
            / 100
        )
    )


    # ========================================================
    # PAGE 1 - HEADER
    # ========================================================

    # Annual accounting period.
    set_field(
        page1,
        "topmostSubform[0].Page1[0].PgHeader[0].f1_1[0]",
        "01/01/2024"
    )

    set_field(
        page1,
        "topmostSubform[0].Page1[0].PgHeader[0].f1_2[0]",
        "24"
    )

    set_field(
        page1,
        "topmostSubform[0].Page1[0].PgHeader[0].f1_3[0]",
        "12/31/2024"
    )

    set_field(
        page1,
        "topmostSubform[0].Page1[0].PgHeader[0].f1_4[0]",
        "24"
    )


    # ========================================================
    # PAGE 1 - FILER ADDRESS
    # ========================================================

    set_field(
        page1,
        "topmostSubform[0].Page1[0].Address[0].f1_5[0]",
        "The Coca-Cola Company (Simulated)"
    )

    set_field(
        page1,
        "topmostSubform[0].Page1[0].Address[0].f1_6[0]",
        "One Coca-Cola Plaza"
    )

    set_field(
        page1,
        "topmostSubform[0].Page1[0].Address[0].f1_7[0]",
        "Suite 100"
    )

    set_field(
        page1,
        "topmostSubform[0].Page1[0].Address[0].f1_8[0]",
        "Atlanta"
    )

    set_field(
        page1,
        "topmostSubform[0].Page1[0].Address[0].f1_9[0]",
        "GA"
    )

    set_field(
        page1,
        "topmostSubform[0].Page1[0].Address[0].f1_10[0]",
        "30313"
    )

    set_field(
        page1,
        "topmostSubform[0].Page1[0].f1_11[0]",
        "XX-XXXXXXX"
    )


    # ========================================================
    # PAGE 1 - OWNERSHIP
    # ========================================================

    set_field(
        page1,
        "topmostSubform[0].Page1[0].f1_12[0]",
        f"{ownership_number:g}"
    )


    # Filer tax year.
    set_field(
        page1,
        "topmostSubform[0].Page1[0].f1_13[0]",
        "01/01/2024"
    )

    set_field(
        page1,
        "topmostSubform[0].Page1[0].f1_14[0]",
        "24"
    )

    set_field(
        page1,
        "topmostSubform[0].Page1[0].f1_15[0]",
        "12/31/2024"
    )

    set_field(
        page1,
        "topmostSubform[0].Page1[0].f1_16[0]",
        "24"
    )


    # ========================================================
    # PAGE 1 - FOREIGN CORPORATION
    # ========================================================

    set_field(
        page1,
        "topmostSubform[0].Page1[0].f1_30[0]",
        (
            f"{entity_name}\n"
            "123 Sample International Way\n"
            "Dublin, Ireland"
        ),
        font_size=7
    )

    set_field(
        page1,
        "topmostSubform[0].Page1[0].f1_31[0]",
        "XX-XXXXXXX"
    )

    set_field(
        page1,
        "topmostSubform[0].Page1[0].f1_32[0]",
        "SIM-IE-001"
    )

    # Leave previous reference ID blank because
    # it is not applicable to this simulated filing.

    set_field(
        page1,
        "topmostSubform[0].Page1[0].f1_34[0]",
        country
    )

    set_field(
        page1,
        "topmostSubform[0].Page1[0].f1_35[0]",
        incorporation_date
    )

    set_field(
        page1,
        "topmostSubform[0].Page1[0].f1_36[0]",
        "Dublin, Ireland"
    )

    set_field(
        page1,
        "topmostSubform[0].Page1[0].f1_37[0]",
        "312111"
    )

    set_field(
        page1,
        "topmostSubform[0].Page1[0].f1_38[0]",
        "Beverage Manufacturing",
        font_size=7
    )

    set_field(
        page1,
        "topmostSubform[0].Page1[0].f1_39[0]",
        "EUR"
    )


    # ========================================================
    # PAGE 1 - SCHEDULE A
    # ========================================================

    set_field(
        page1,
        "topmostSubform[0].Page1[0].Table_SchA[0].Row1[0].f1_45[0]",
        "Common Stock"
    )

    set_field(
        page1,
        "topmostSubform[0].Page1[0].Table_SchA[0].Row1[0].f1_46[0]",
        "10,000,000"
    )

    set_field(
        page1,
        "topmostSubform[0].Page1[0].Table_SchA[0].Row1[0].f1_47[0]",
        f"{shares_end:,}"
    )


    # ========================================================
    # PAGE 2 - SCHEDULE B PART I
    # ========================================================

    set_field(
        page2,
        "topmostSubform[0].Page2[0].Table_SchB_PartI[0].Row1[0].f2_1[0]",
        (
            "The Coca-Cola Company (Simulated)\n"
            "One Coca-Cola Plaza\n"
            "Atlanta, GA 30313\n"
            "XX-XXXXXXX"
        ),
        font_size=7
    )

    set_field(
        page2,
        "topmostSubform[0].Page2[0].Table_SchB_PartI[0].Row1[0].Row1b[0].f2_2[0]",
        "Common Stock"
    )

    set_field(
        page2,
        "topmostSubform[0].Page2[0].Table_SchB_PartI[0].Row1[0].Row1c[0].f2_6[0]",
        "10,000,000"
    )

    set_field(
        page2,
        "topmostSubform[0].Page2[0].Table_SchB_PartI[0].Row1[0].Row1d[0].f2_10[0]",
        f"{shares_end:,}"
    )

    set_field(
        page2,
        "topmostSubform[0].Page2[0].Table_SchB_PartI[0].Row1[0].f2_14[0]",
        f"{ownership_number:g}%"
    )


    # ========================================================
    # PAGE 2 - SCHEDULE B PART II
    # ========================================================

    set_field(
        page2,
        "topmostSubform[0].Page2[0].Table_SchB_PartII[0].Row1[0].f2_72[0]",
        (
            "Coca-Cola Ireland (Simulated)\n"
            "Ireland"
        ),
        font_size=7
    )

    set_field(
        page2,
        "topmostSubform[0].Page2[0].Table_SchB_PartII[0].Row1[0].Row1b[0].f2_73[0]",
        "Common Stock"
    )

    set_field(
        page2,
        "topmostSubform[0].Page2[0].Table_SchB_PartII[0].Row1[0].Row1c[0].f2_77[0]",
        "10,000,000"
    )

    set_field(
        page2,
        "topmostSubform[0].Page2[0].Table_SchB_PartII[0].Row1[0].Row1d[0].f2_81[0]",
        f"{shares_end:,}"
    )


    # ========================================================
    # LIMIT TO PAGES 1-2
    # ========================================================

    while len(doc) > 2:
        doc.delete_page(2)


    # ========================================================
    # SIMULATION LABEL
    # ========================================================

    for page in [doc[0], doc[1]]:

        page.insert_textbox(
            fitz.Rect(
                180,
                page.rect.height - 18,
                612,
                page.rect.height - 2
            ),
            "SIMULATED PROTOTYPE - NOT FOR FILING",
            fontsize=6.5,
            fontname="hebo",
            color=(0.65, 0.05, 0.05),
            align=1,
        )


    # ========================================================
    # SAVE
    # ========================================================

    output = io.BytesIO()

    doc.save(
        output,
        garbage=4,
        deflate=True
    )

    pdf_bytes = output.getvalue()

    output.close()
    doc.close()

    return pdf_bytes