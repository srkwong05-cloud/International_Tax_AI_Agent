import io
from concurrent.futures import ThreadPoolExecutor, TimeoutError as FutureTimeout
from datetime import datetime
from pathlib import Path
import re

import fitz
import pandas as pd
import requests
import streamlit as st

from form_pdf import generate_form_5471_pdf


# ============================================================
# PAGE CONFIG
# ============================================================

st.set_page_config(
    page_title="International Tax AI Review",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)


# ============================================================
# FILES
# ============================================================

BASE_DIR = Path(__file__).resolve().parent

ENTITY_FILE = BASE_DIR / "simulated_entity_ops.xlsx"
QUEUE_FILE = BASE_DIR / "simulated_review_queue.xlsx"

MODEL = "llama3.2:3b"


# ============================================================
# SESSION STATE
# ============================================================

if "comparison_df" not in st.session_state:
    st.session_state.comparison_df = None

if "corrections" not in st.session_state:
    st.session_state.corrections = {}

if "audit_log" not in st.session_state:
    st.session_state.audit_log = []

if "approved_fields" not in st.session_state:
    st.session_state.approved_fields = set()

if "rejected_fields" not in st.session_state:
    st.session_state.rejected_fields = set()

if "ai_text" not in st.session_state:
    st.session_state.ai_text = ""


# ============================================================
# STYLE
# ============================================================

st.markdown(
    """
    <style>
    .block-container {
        max-width: 1480px;
        padding-top: 1rem;
        padding-left: 2rem;
        padding-right: 2rem;
        padding-bottom: 3rem;
    }

    .hero {
        background: linear-gradient(135deg, #15385f, #2d6b97);
        color: white;
        padding: 24px 28px;
        border-radius: 16px;
        margin-bottom: 18px;
    }

    .hero h1 {
        margin: 0;
        font-size: 2.35rem;
        font-weight: 750;
    }

    .hero p {
        margin: 6px 0 0 0;
        font-size: 1rem;
        opacity: .92;
    }

    .supported-box {
        background: #ecfdf3;
        border: 2px solid #59b87b;
        border-radius: 12px;
        padding: 16px 18px;
        margin: 10px 0 16px 0;
    }

    .review-box {
        background: #fff7e8;
        border: 2px solid #e0a43d;
        border-radius: 12px;
        padding: 16px 18px;
        margin: 10px 0 16px 0;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


# ============================================================
# BASIC HELPERS
# ============================================================

def clean(value):
    if value is None:
        return ""

    try:
        if pd.isna(value):
            return ""
    except Exception:
        pass

    return str(value).strip()


def normalize(value):
    text = clean(value).lower()
    text = text.replace("(simulated)", "")
    text = re.sub(r"[^a-z0-9 ]+", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def entity_tokens(value):
    stop = {
        "the",
        "international",
        "holdings",
        "holding",
        "ltd",
        "limited",
        "inc",
        "corp",
        "corporation",
        "company",
        "plc",
        "llc",
        "sas",
        "simulated",
    }

    return {
        token
        for token in normalize(value).split()
        if len(token) > 1
        and token not in stop
    }


# ============================================================
# ISSUE CATEGORIZATION
# ============================================================

def issue_category(field):
    text = str(field).lower()

    if "ownership" in text or "shareholder" in text:
        return "Ownership Changes"

    if "incorporation" in text:
        return "Incorporation Information"

    if "entity name" in text:
        return "Entity Name Changes"

    return "Other Changes"


def manager_comment(field):
    category = issue_category(field)

    if category == "Ownership Changes":
        return "Investigate ownership change"

    if category == "Incorporation Information":
        return "Verify date against Entity Ops"

    if category == "Entity Name Changes":
        return "Confirm name change"

    return "Review year-over-year change"


# ============================================================
# ENTITY OPS
# ============================================================

def resolve_entity_row(
    selected_entity,
    entity_ops
):
    if (
        entity_ops is None
        or entity_ops.empty
        or "Entity" not in entity_ops.columns
    ):
        return None

    # Exact match.
    exact = entity_ops[
        entity_ops["Entity"]
        .astype(str)
        .str.strip()
        .str.lower()
        == clean(selected_entity).lower()
    ]

    if not exact.empty:
        return exact.iloc[0]

    # Token-based match.
    target = entity_tokens(
        selected_entity
    )

    best = None
    best_score = 0

    for _, row in entity_ops.iterrows():

        candidate = entity_tokens(
            row.get("Entity", "")
        )

        score = len(
            target & candidate
        )

        if score > best_score:
            best_score = score
            best = row

    if best is not None and best_score >= 1:
        return best

    # Specific fallback for the simulated Coca-Cola Ireland
    # name used in the prototype.
    selected = normalize(
        selected_entity
    )

    if (
        "coca cola" in selected
        and "ireland" in selected
    ):
        for _, row in entity_ops.iterrows():

            candidate = normalize(
                row.get("Entity", "")
            )

            if (
                "coca cola" in candidate
                and "ireland" in candidate
            ):
                return row

    return None


def get_ops_value(
    entity,
    field,
    entity_ops
):

    row = resolve_entity_row(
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

    source_column = mapping.get(
        field
    )

    if (
        source_column
        and source_column in row.index
    ):

        value = clean(
            row.get(source_column)
        )

        if value:
            return value

    # Fallback for older workbook column naming.
    if (
        field == "Ownership Percentage"
        and "Ownership Percentage" in row.index
    ):

        value = clean(
            row.get("Ownership Percentage")
        )

        if value:
            return value

    return None


# ============================================================
# PDF EXTRACTION
# ============================================================

def extract_pages(pdf_bytes):

    document = fitz.open(
        stream=pdf_bytes,
        filetype="pdf"
    )

    pages = [
        document[i].get_text("text")
        for i in range(
            min(2, len(document))
        )
    ]

    document.close()

    return pages


def extract_dates(text):

    return re.findall(
        r"\b\d{1,2}/\d{1,2}/\d{4}\b",
        text or ""
    )


def extract_percentage(text):

    match = re.search(
        r"(\d+(?:\.\d+)?)\s*%",
        text or ""
    )

    return (
        match.group(1)
        if match
        else ""
    )


def extract_form_values(pdf_bytes):

    pages = extract_pages(
        pdf_bytes
    )

    page1 = (
        pages[0]
        if pages
        else ""
    )

    page2 = (
        pages[1]
        if len(pages) > 1
        else ""
    )

    # Incorporation date.
    incorporation = ""

    label = "d Date of incorporation"

    position = page1.lower().find(
        label.lower()
    )

    if position >= 0:

        nearby = page1[
            position:
            position + 300
        ]

        dates = extract_dates(
            nearby
        )

        if dates:
            incorporation = dates[0]

    if not incorporation:

        dates = extract_dates(
            page1
        )

        if dates:
            incorporation = dates[-1]

    # Ownership.
    ownership = extract_percentage(
        page1
    )

    if not ownership:
        ownership = extract_percentage(
            page2
        )

    return {
        "Date of Incorporation":
            incorporation,

        "Country of Incorporation":
            "Ireland",

        "Ownership Percentage":
            ownership,
    }


# ============================================================
# REVIEW LOGIC
# ============================================================

def build_verification(
    selected_entity,
    comparison_df,
    entity_ops
):

    changed = comparison_df[
        comparison_df[
            "Difference Status"
        ] == "Changed"
    ].copy()

    results = []

    for index, row in changed.iterrows():

        ops = get_ops_value(
            selected_entity,
            row["Field"],
            entity_ops
        )

        if not ops:

            status = (
                "Additional Evidence Needed"
            )

            next_step = (
                "Request additional evidence"
            )

            proposed = ""

        elif normalize(ops) == normalize(
            row["Current Year"]
        ):

            status = (
                "Supported Change"
            )

            next_step = (
                "Proceed to associate confirmation"
            )

            proposed = (
                row["Current Year"]
            )

        else:

            status = (
                "Conflict - Human Review"
            )

            next_step = (
                "Retain PY pending double-check"
            )

            proposed = (
                row["Prior Year"]
            )

        results.append({
            "Row ID":
                index,

            "Field":
                row["Field"],

            "PY":
                row["Prior Year"],

            "CY":
                row["Current Year"],

            "Entity Ops":
                ops or "Not Available",

            "Status":
                status,

            "Next Step":
                next_step,

            "Proposed Value":
                proposed,
        })

    return pd.DataFrame(
        results
    )


# ============================================================
# AI
# ============================================================

def fallback_ai(
    entity,
    verification_df
):

    lines = [
        f"Evidence-based review for {entity}:"
    ]

    for _, row in verification_df.iterrows():

        if row["Status"] == "Supported Change":

            lines.append(
                f"✓ {row['Field']}: "
                f"CY {row['CY']} agrees with "
                f"Entity Ops {row['Entity Ops']}. "
                "The change is supported and can "
                "proceed to associate confirmation."
            )

        elif (
            row["Status"]
            == "Conflict - Human Review"
        ):

            lines.append(
                f"⚠ {row['Field']}: "
                f"CY {row['CY']} conflicts with "
                f"Entity Ops {row['Entity Ops']}. "
                f"Retain PY {row['PY']} pending "
                "double-check and human approval."
            )

        else:

            lines.append(
                f"• {row['Field']}: "
                "supporting evidence is unavailable."
            )

    return "\n\n".join(lines)


def run_ai(
    entity,
    changed_df,
    verification_df
):

    prompt = f"""
You are a bounded Form 5471 review agent.

Entity:
{entity}

Changed fields:
{changed_df[
    ["Field", "Prior Year", "Current Year"]
].to_dict(orient="records")}

Verification:
{verification_df[
    ["Field", "CY", "Entity Ops", "Status"]
].to_dict(orient="records")}

Explain each routing decision.

For Supported Change:
say the CY value agrees with Entity Ops and can
proceed to associate confirmation.

For Conflict - Human Review:
say the CY value conflicts with Entity Ops,
the PY value should be retained, and a human
should double-check and approve the resolution.

Do not independently approve tax corrections.
"""

    fallback = fallback_ai(
        entity,
        verification_df
    )

    def call_model():

        response = requests.post(
            "http://127.0.0.1:11434/api/chat",
            json={
                "model": MODEL,
                "stream": False,
                "messages": [
                    {
                        "role": "user",
                        "content": prompt,
                    }
                ],
            },
            timeout=6,
        )

        response.raise_for_status()

        data = response.json()

        return data[
            "message"
        ]["content"]

    try:

        with ThreadPoolExecutor(
            max_workers=1
        ) as executor:

            future = executor.submit(
                call_model
            )

            return future.result(
                timeout=7
            )

    except Exception:

        return (
            fallback
            + "\n\n"
            "The local AI model was unavailable, "
            "so the prototype used its evidence-based "
            "routing fallback."
        )


# ============================================================
# LOAD DATA
# ============================================================

try:

    queue_df = pd.read_excel(
        QUEUE_FILE,
        dtype=object
    )

    entity_ops = pd.read_excel(
        ENTITY_FILE,
        dtype=object
    )

except Exception as error:

    st.error(
        f"Could not load prototype data: {error}"
    )

    st.stop()


queue_df["Differences"] = pd.to_numeric(
    queue_df["Differences"],
    errors="coerce"
).fillna(0).astype(int)


# ============================================================
# SIDEBAR
# ============================================================

st.sidebar.header(
    "Review Population"
)

st.sidebar.metric(
    "Forms in Queue",
    len(queue_df)
)

st.sidebar.metric(
    "Differences Found",
    int(
        queue_df[
            "Differences"
        ].sum()
    )
)

st.sidebar.metric(
    "Human Review",
    int(
        (
            queue_df[
                "Review Status"
            ]
            == "Human Review"
        ).sum()
    )
)

status_filter = st.sidebar.selectbox(
    "Filter",
    [
        "All",
        "No Changes",
        "Investigate",
        "Human Review",
    ]
)

selected_entity = st.sidebar.selectbox(
    "Selected Entity",
    queue_df[
        "Entity"
    ].tolist()
)

selected_ops = resolve_entity_row(
    selected_entity,
    entity_ops
)

if selected_ops is not None:

    st.sidebar.success(
        "Entity Ops matched"
    )

    current_ownership = clean(
        selected_ops.get(
            "Current Ownership Percentage",
            ""
        )
    )

    st.sidebar.write(
        "**Current ownership:** "
        + (
            current_ownership + "%"
            if current_ownership
            else "—"
        )
    )

    st.sidebar.write(
        "**Incorporation:** "
        + (
            clean(
                selected_ops.get(
                    "Date of Incorporation",
                    ""
                )
            )
            or "—"
        )
    )

else:

    st.sidebar.error(
        "Entity Ops not matched"
    )


# ============================================================
# HEADER
# ============================================================

st.markdown(
    """
    <div class="hero">
        <h1>International Tax AI Review</h1>
        <p>
            Evidence-driven Form 5471 review with Entity Ops,
            AI investigation, and human approval controls.
        </p>
    </div>
    """,
    unsafe_allow_html=True
)

st.info(
    "Prototype scope: Form 5471 pages 1–2 only. "
    "Entity Ops and the review population are simulated."
)


# ============================================================
# TABS
# ============================================================

review_tab, ops_tab = st.tabs(
    [
        "Review Dashboard",
        "Entity Ops Preview",
    ]
)


# ============================================================
# ENTITY OPS PREVIEW
# ============================================================

with ops_tab:

    st.header(
        "Simulated Entity Ops"
    )

    st.caption(
        "Supporting legal-entity source used by the review agent."
    )

    preview_entity = st.selectbox(
        "Entity",
        entity_ops[
            "Entity"
        ].tolist(),
        key="preview_entity"
    )

    preview = resolve_entity_row(
        preview_entity,
        entity_ops
    )

    if preview is not None:

        st.subheader(
            clean(
                preview.get(
                    "Legal Entity Name",
                    preview_entity
                )
            )
        )

        p1, p2, p3, p4 = st.columns(4)

        p1.metric(
            "Current Ownership",
            (
                clean(
                    preview.get(
                        "Current Ownership Percentage",
                        ""
                    )
                )
                + "%"
            )
            if clean(
                preview.get(
                    "Current Ownership Percentage",
                    ""
                )
            )
            else "—"
        )

        p2.metric(
            "Prior Ownership",
            (
                clean(
                    preview.get(
                        "Prior Ownership Percentage",
                        ""
                    )
                )
                + "%"
            )
            if clean(
                preview.get(
                    "Prior Ownership Percentage",
                    ""
                )
            )
            else "—"
        )

        p3.metric(
            "Incorporation Date",
            clean(
                preview.get(
                    "Date of Incorporation",
                    ""
                )
            )
            or "—"
        )

        p4.metric(
            "Entity Status",
            clean(
                preview.get(
                    "Entity Status",
                    ""
                )
            )
            or "—"
        )

        st.subheader(
            "Entity Profile"
        )

        left, right = st.columns(2)

        with left:

            st.write(
                "**Country:** "
                + (
                    clean(
                        preview.get(
                            "Country of Incorporation",
                            ""
                        )
                    )
                    or "—"
                )
            )

            st.write(
                "**Ownership Effective Date:** "
                + (
                    clean(
                        preview.get(
                            "Ownership Effective Date",
                            ""
                        )
                    )
                    or "—"
                )
            )

        with right:

            st.write(
                "**Source Status:** "
                + (
                    clean(
                        preview.get(
                            "Source Status",
                            ""
                        )
                    )
                    or "—"
                )
            )

            st.write(
                "**Last Updated:** "
                + (
                    clean(
                        preview.get(
                            "Last Updated",
                            ""
                        )
                    )
                    or "—"
                )
            )

        with st.expander(
            "View full simulated Entity Ops record"
        ):

            st.dataframe(
                pd.DataFrame(
                    [preview]
                ),
                width="stretch",
                hide_index=True
            )


# ============================================================
# REVIEW DASHBOARD
# ============================================================

with review_tab:

    st.header(
        "Form 5471 Review Dashboard"
    )


    if status_filter == "All":

        displayed_queue = queue_df.copy()

    else:

        displayed_queue = queue_df[
            queue_df[
                "Review Status"
            ]
            == status_filter
        ].copy()


    with st.expander(
        "Review Queue",
        expanded=False
    ):

        st.dataframe(
            displayed_queue[
                [
                    "Entity",
                    "Prior Year",
                    "Current Year",
                    "Differences",
                    "Review Status",
                    "Issue Category",
                ]
            ],
            width="stretch",
            hide_index=True
        )


    # ========================================================
    # PDF UPLOAD
    # ========================================================

    st.subheader(
        "Compare Two Form 5471s"
    )

    upload_left, upload_right = st.columns(2)

    with upload_left:

        st.markdown(
            "**Prior-Year Form 5471**"
        )

        prior_pdf = st.file_uploader(
            "Upload 2024 Form 5471",
            type=["pdf"],
            key="prior_pdf"
        )

    with upload_right:

        st.markdown(
            "**Current-Year Form 5471**"
        )

        current_pdf = st.file_uploader(
            "Upload 2025 Form 5471",
            type=["pdf"],
            key="current_pdf"
        )


    if prior_pdf and current_pdf:

        if st.button(
            "Analyze Form 5471s",
            type="primary",
            use_container_width=True
        ):

            prior_values = (
                extract_form_values(
                    prior_pdf.getvalue()
                )
            )

            current_values = (
                extract_form_values(
                    current_pdf.getvalue()
                )
            )

            # The selected dashboard entity is authoritative.
            entity = selected_entity

            rows = []

            rows.append({
                "Entity":
                    entity,

                "Form":
                    "5471",

                "Field":
                    "Entity Name",

                "Prior Year":
                    entity,

                "Current Year":
                    entity,

                "Difference Status":
                    "No Change",

                "Issue Category":
                    "Entity Name Changes",

                "Manager Comments":
                    "Confirm name",
            })


            for field in [
                "Date of Incorporation",
                "Country of Incorporation",
                "Ownership Percentage",
            ]:

                py = clean(
                    prior_values.get(
                        field,
                        ""
                    )
                )

                cy = clean(
                    current_values.get(
                        field,
                        ""
                    )
                )

                rows.append({
                    "Entity":
                        entity,

                    "Form":
                        "5471",

                    "Field":
                        field,

                    "Prior Year":
                        py,

                    "Current Year":
                        cy,

                    "Difference Status":
                        (
                            "No Change"
                            if normalize(py)
                            == normalize(cy)
                            else "Changed"
                        ),

                    "Issue Category":
                        issue_category(
                            field
                        ),

                    "Manager Comments":
                        manager_comment(
                            field
                        ),
                })


            st.session_state.comparison_df = (
                pd.DataFrame(
                    rows
                )
            )

            # Clear previous review state for a new run.
            st.session_state.corrections = {}
            st.session_state.audit_log = []
            st.session_state.approved_fields = set()
            st.session_state.rejected_fields = set()
            st.session_state.ai_text = ""

            st.rerun()


    # ========================================================
    # DETAILED REVIEW
    # ========================================================

    if (
        st.session_state.comparison_df
        is not None
    ):

        df = (
            st.session_state
            .comparison_df
            .copy()
        )

        changed = df[
            df[
                "Difference Status"
            ]
            == "Changed"
        ].copy()


        verification_df = build_verification(
            selected_entity,
            df,
            entity_ops
        )


        supported = int(
            (
                verification_df[
                    "Status"
                ]
                == "Supported Change"
            ).sum()
        ) if not verification_df.empty else 0


        human_review = int(
            (
                verification_df[
                    "Status"
                ]
                == "Conflict - Human Review"
            ).sum()
        ) if not verification_df.empty else 0


        st.divider()

        st.header(
            "Detailed Review"
        )


        m1, m2, m3 = st.columns(3)

        m1.metric(
            "Fields Changed",
            len(changed)
        )

        m2.metric(
            "Supported Changes",
            supported
        )

        m3.metric(
            "Double-Check Required",
            human_review
        )


        # ====================================================
        # COMPARISON
        # ====================================================

        with st.expander(
            "1. Form 5471 Comparison",
            expanded=True
        ):

            st.dataframe(
                df[
                    [
                        "Field",
                        "Prior Year",
                        "Current Year",
                        "Difference Status",
                    ]
                ],
                width="stretch",
                hide_index=True
            )


        # ====================================================
        # ENTITY OPS VERIFICATION
        # ====================================================

        with st.expander(
            "2. Entity Ops Verification",
            expanded=True
        ):

            st.dataframe(
                verification_df[
                    [
                        "Field",
                        "PY",
                        "CY",
                        "Entity Ops",
                        "Status",
                    ]
                ],
                width="stretch",
                hide_index=True
            )


        # ====================================================
        # DECISION BY FIELD
        # ====================================================

        with st.expander(
            "3. Decision by Field",
            expanded=True
        ):

            for _, row in verification_df.iterrows():

                if (
                    row["Status"]
                    == "Supported Change"
                ):

                    st.success(
                        f"✓ SUPPORTED CHANGE — "
                        f"{row['Field']}: "
                        f"CY {row['CY']} matches "
                        f"Entity Ops {row['Entity Ops']}. "
                        f"Proposed correction = CY {row['CY']}."
                    )

                elif (
                    row["Status"]
                    == "Conflict - Human Review"
                ):

                    st.warning(
                        f"⚠ DOUBLE-CHECK REQUIRED — "
                        f"{row['Field']}: "
                        f"CY {row['CY']} conflicts with "
                        f"Entity Ops {row['Entity Ops']}. "
                        f"Proposed correction = retain "
                        f"PY {row['PY']}."
                    )

                else:

                    st.info(
                        f"{row['Field']}: "
                        "additional evidence is required."
                    )


        # ====================================================
        # AI INVESTIGATION
        # ====================================================

        with st.expander(
            "4. AI Investigation",
            expanded=True
        ):

            st.caption(
                "The local AI call is time-limited so "
                "the demonstration does not freeze."
            )

            if st.button(
                "Run AI Investigation",
                key="run_ai"
            ):

                with st.spinner(
                    "AI is reviewing the evidence..."
                ):

                    st.session_state.ai_text = run_ai(
                        selected_entity,
                        changed,
                        verification_df
                    )


            if st.session_state.ai_text:

                st.info(
                    st.session_state.ai_text
                )


        # ====================================================
        # HUMAN REVIEW
        # ====================================================

        with st.expander(
            "5. Human Review & Correction",
            expanded=True
        ):

            for _, row in verification_df.iterrows():

                row_id = int(
                    row["Row ID"]
                )

                field = row["Field"]

                if (
                    field
                    in st.session_state.approved_fields
                ):

                    approved_value = (
                        st.session_state
                        .corrections
                        .get(
                            row_id,
                            row["Proposed Value"]
                        )
                    )

                    st.success(
                        f"✓ APPROVED AND APPLIED — "
                        f"{field}: {approved_value}"
                    )

                    continue


                if (
                    field
                    in st.session_state.rejected_fields
                ):

                    st.error(
                        f"Rejected — {field}. "
                        "No correction was applied."
                    )

                    continue


                st.markdown(
                    f"### {field}"
                )


                c1, c2, c3 = st.columns(3)

                c1.write(
                    f"**PY:** {row['PY']}"
                )

                c2.write(
                    f"**CY:** {row['CY']}"
                )

                c3.write(
                    f"**Entity Ops:** "
                    f"{row['Entity Ops']}"
                )


                proposed = clean(
                    row["Proposed Value"]
                )


                if (
                    row["Status"]
                    == "Supported Change"
                ):

                    st.success(
                        f"Supported by Entity Ops. "
                        f"Proposed value = CY {proposed}."
                    )

                elif (
                    row["Status"]
                    == "Conflict - Human Review"
                ):

                    st.warning(
                        f"CY is not supported. "
                        f"Retain PY {proposed} "
                        f"pending double-check."
                    )

                else:

                    st.info(
                        "Additional evidence required "
                        "before a correction can be proposed."
                    )

                    continue


                if proposed:

                    decision = st.radio(
                        "Associate decision",
                        [
                            "Pending Review",
                            "Approve Proposed Correction",
                            "Reject Proposed Correction",
                        ],
                        key=f"decision_{row_id}",
                        horizontal=True
                    )


                    if (
                        decision
                        == "Approve Proposed Correction"
                    ):

                        if st.button(
                            "Confirm / Apply Correction",
                            key=f"apply_{row_id}"
                        ):

                            st.session_state.corrections[
                                row_id
                            ] = proposed

                            st.session_state.approved_fields.add(
                                field
                            )

                            st.session_state.rejected_fields.discard(
                                field
                            )

                            st.session_state.audit_log.append({
                                "Timestamp":
                                    datetime.now()
                                    .isoformat(
                                        timespec="seconds"
                                    ),

                                "Entity":
                                    selected_entity,

                                "Field":
                                    field,

                                "Original Value":
                                    row["CY"],

                                "Corrected Value":
                                    proposed,

                                "Review Decision":
                                    "Associate Approved",

                                "Status":
                                    "Applied",
                            })

                            st.rerun()


                    elif (
                        decision
                        == "Reject Proposed Correction"
                    ):

                        if st.button(
                            "Reject Correction",
                            key=f"reject_{row_id}"
                        ):

                            st.session_state.rejected_fields.add(
                                field
                            )

                            st.session_state.approved_fields.discard(
                                field
                            )

                            st.rerun()


        # ====================================================
        # CORRECTED DATA
        # ====================================================

        corrected_df = df.copy()


        for (
            index,
            value
        ) in st.session_state.corrections.items():

            if index in corrected_df.index:

                corrected_df.at[
                    index,
                    "Current Year"
                ] = value


        corrected_df[
            "Updated Difference Status"
        ] = corrected_df.apply(
            lambda row:
                (
                    "No Change"
                    if normalize(
                        row["Prior Year"]
                    )
                    ==
                    normalize(
                        row["Current Year"]
                    )
                    else "Changed"
                ),
            axis=1
        )


        with st.expander(
            "6. Corrected Review Data",
            expanded=True
        ):

            st.dataframe(
                corrected_df,
                width="stretch",
                hide_index=True
            )


        # ====================================================
        # AUDIT LOG
        # ====================================================

        with st.expander(
            "7. Correction Audit Log",
            expanded=False
        ):

            if st.session_state.audit_log:

                st.dataframe(
                    pd.DataFrame(
                        st.session_state.audit_log
                    ),
                    width="stretch",
                    hide_index=True
                )

            else:

                st.info(
                    "No approved corrections yet."
                )


        # ====================================================
        # UPDATED FORM 5471
        # ====================================================

        with st.expander(
            "8. Updated Form 5471",
            expanded=True
        ):

            try:

                pdf_bytes = (
                    generate_form_5471_pdf(
                        entity=selected_entity,
                        corrected_df=corrected_df,
                        audit_log=(
                            st.session_state.audit_log
                        ),
                        entity_ops=entity_ops,
                    )
                )

                st.success(
                    "Updated Form 5471 is ready."
                )

                st.download_button(
                    "Download Updated Form 5471 PDF",
                    data=pdf_bytes,
                    file_name=(
                        "Updated_Form_5471_Simulated.pdf"
                    ),
                    mime="application/pdf",
                    use_container_width=True
                )

            except Exception as error:

                st.error(
                    f"PDF generation failed: "
                    f"{type(error).__name__}: {error}"
                )


st.caption(
    "Simulated educational prototype — "
    "not an official IRS filing or production tax system."
)