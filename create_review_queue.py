import pandas as pd

data = [
    ["Coca-Cola Ireland (Simulated)", "2024", "2025", 1, "Human Review", "Ownership Change"],
    ["Coca-Cola Japan (Simulated)", "2024", "2025", 0, "No Changes", ""],
    ["Coca-Cola France (Simulated)", "2024", "2025", 2, "Investigate", "Entity Information"],
    ["Coca-Cola Asia (Simulated)", "2024", "2025", 4, "Human Review", "Ownership Change"],
    ["Coca-Cola Germany (Simulated)", "2024", "2025", 0, "No Changes", ""],
    ["Coca-Cola UK (Simulated)", "2024", "2025", 1, "Investigate", "Entity Name"],
    ["Coca-Cola Brazil (Simulated)", "2024", "2025", 0, "No Changes", ""],
    ["Coca-Cola Mexico (Simulated)", "2024", "2025", 3, "Human Review", "Ownership Change"],
    ["Coca-Cola Spain (Simulated)", "2024", "2025", 1, "Investigate", "Incorporation"],
    ["Coca-Cola Australia (Simulated)", "2024", "2025", 0, "No Changes", ""],
    ["Coca-Cola Canada (Simulated)", "2024", "2025", 2, "Investigate", "Other Change"],
    ["Coca-Cola Netherlands (Simulated)", "2024", "2025", 0, "No Changes", ""],
]


columns = [
    "Entity",
    "Prior Year",
    "Current Year",
    "Differences",
    "Review Status",
    "Issue Category",
]

df = pd.DataFrame(data, columns=columns)

df.to_excel(
    "simulated_review_queue.xlsx",
    index=False
)

print("Simulated review queue created.")