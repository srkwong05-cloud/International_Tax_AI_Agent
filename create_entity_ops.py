import pandas as pd


data = [
    {
        "Entity": "Coca-Cola International Holdings (Ireland) Ltd. (Simulated)",
        "Legal Entity Name": "Coca-Cola International Holdings (Ireland) Ltd. (Simulated)",
        "Date of Incorporation": "03/15/2018",
        "Country of Incorporation": "Ireland",
        "Ownership Percentage": "100",
        "Prior Ownership Percentage": "100",
        "Current Ownership Percentage": "100",
        "Ownership Effective Date": "",
        "Entity Status": "Active",
        "Last Updated": "2025-12-31",
        "Source Status": "Verified - Simulated Entity Ops",
    },
    {
        "Entity": "Coca-Cola Japan Holdings Ltd. (Simulated)",
        "Legal Entity Name": "Coca-Cola Japan Holdings Ltd. (Simulated)",
        "Date of Incorporation": "06/22/2017",
        "Country of Incorporation": "Japan",
        "Ownership Percentage": "100",
        "Prior Ownership Percentage": "100",
        "Current Ownership Percentage": "100",
        "Ownership Effective Date": "",
        "Entity Status": "Active",
        "Last Updated": "2025-12-31",
        "Source Status": "Verified - Simulated Entity Ops",
    },
    {
        "Entity": "Coca-Cola France Holdings S.A.S. (Simulated)",
        "Legal Entity Name": "Coca-Cola France Holdings S.A.S. (Simulated)",
        "Date of Incorporation": "01/12/2019",
        "Country of Incorporation": "France",
        "Ownership Percentage": "100",
        "Prior Ownership Percentage": "100",
        "Current Ownership Percentage": "100",
        "Ownership Effective Date": "",
        "Entity Status": "Active",
        "Last Updated": "2025-12-31",
        "Source Status": "Verified - Simulated Entity Ops",
    },
    {
        "Entity": "Coca-Cola Asia Holdings Ltd. (Simulated)",
        "Legal Entity Name": "Coca-Cola Asia Holdings Ltd. (Simulated)",
        "Date of Incorporation": "09/10/2015",
        "Country of Incorporation": "Singapore",
        "Ownership Percentage": "85",
        "Prior Ownership Percentage": "100",
        "Current Ownership Percentage": "85",
        "Ownership Effective Date": "07/01/2025",
        "Entity Status": "Ownership Change",
        "Last Updated": "2025-12-31",
        "Source Status": "Verified - Simulated Entity Ops",
    },
]


df = pd.DataFrame(data)

df.to_excel(
    "simulated_entity_ops.xlsx",
    index=False
)

print("Simulated Entity Ops database created successfully.")