
import pandas as pd

# Fictional Form 5471 review data
data = [
    {
        "Entity": "ABC Ireland Ltd.",
        "Form": "5471",
        "Field": "Date of Incorporation",
        "Prior Year": "03/15/2018",
        "Current Year": "03/15/2019",
        "Associate Notes": "",
        "Manager Comments": "Verify date against Entity Ops"
    },
    {
        "Entity": "XYZ UK Holdings Ltd.",
        "Form": "5471",
        "Field": "Entity Name",
        "Prior Year": "XYZ UK Ltd.",
        "Current Year": "XYZ UK Holdings Ltd.",
        "Associate Notes": "",
        "Manager Comments": "Confirm name change"
    },
    {
        "Entity": "Pacific Germany GmbH",
        "Form": "5471",
        "Field": "Ownership Percentage",
        "Prior Year": 100,
        "Current Year": 85,
        "Associate Notes": "",
        "Manager Comments": "Investigate ownership change"
    },
    {
        "Entity": "Global France SAS",
        "Form": "5471",
        "Field": "Country of Incorporation",
        "Prior Year": "France",
        "Current Year": "France",
        "Associate Notes": "",
        "Manager Comments": ""
    },
    {
        "Entity": "Asia Singapore Pte Ltd.",
        "Form": "5471",
        "Field": "Gross Income",
        "Prior Year": 500000,
        "Current Year": 650000,
        "Associate Notes": "",
        "Manager Comments": ""
    },
    {
        "Entity": "Pacific Germany GmbH",
        "Form": "5471",
        "Field": "Schedule B - Shareholder Ownership",
        "Prior Year": 100,
        "Current Year": 85,
        "Associate Notes": "",
        "Manager Comments": "Related to ownership change"
    },
    {
        "Entity": "Pacific Germany GmbH",
        "Form": "5471",
        "Field": "Schedule O - Stock Ownership Information",
        "Prior Year": 100,
        "Current Year": 85,
        "Associate Notes": "",
        "Manager Comments": "Related to ownership change"
    },
    {
        "Entity": "Pacific Germany GmbH",
        "Form": "5471",
        "Field": "Ownership Change Explanation",
        "Prior Year": "No ownership change",
        "Current Year": "15% ownership reduction",
        "Associate Notes": "",
        "Manager Comments": "Verify ownership change"
    }
    ]

df = pd.DataFrame(data)

df.to_excel("sample_5471_review.xlsx", index=False)

print("Sample Form 5471 review workbook created!")