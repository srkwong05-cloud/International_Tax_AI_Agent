
import ollama

def analyze_manager_comment(
    entity, field, comment, current_value=None, entity_ops_value=None
):
    prompt = f"""
    You are an international tax Form 5471 review assistant.

    Entity: {entity}
    Field: {field}
    Manager Comment: {comment}
    Current-Year Form Value: {current_value}
    Retrieved Entity Ops Value: {entity_ops_value}

    Use the retrieved Entity Ops value as supporting evidence.
    Compare it with the current-year value.
    If they differ, explain the discrepancy and propose a correction
    for associate approval.
    Do not claim a correction has already been made.
    Your task:
    1. Identify the issue raised by the manager.
    2. Identify which supporting source should be checked.
    3. Recommend the next action.
    4. Explain whether human review is required.

    Important rules:
    - Do not invent supporting evidence.
    - Do not claim to have accessed Entity Ops.
    - Do not automatically approve corrections.
    - Escalate unclear or unsupported issues.

    Keep your response concise and professional.
    """

    response = ollama.chat(
        model="llama3.2:3b",
        messages=[
            {"role": "user", "content": prompt}
        ]
    )

    return response["message"]["content"]


if __name__ == "__main__":
    result = analyze_manager_comment(
        entity="ABC Ireland Ltd.",
        field="Date of Incorporation",
        comment="Verify date against Entity Ops"
    )

    print(result)

def analyze_discrepancy_group(entity, category, discrepancies, evidence):
    prompt = f"""
    You are an AI assistant reviewing international tax Form 5471.

    Entity: {entity}
    Issue Category: {category}

    Related Discrepancies:
    {discrepancies}

    Retrieved Supporting Evidence:
    {evidence}

    Your tasks:
    1. Determine whether the discrepancies may share
       the same underlying cause.
    2. Compare the current-year values against the
       supporting evidence.
    3. Identify which fields appear inconsistent.
    4. Explain whether additional evidence is needed.
    5. Recommend whether to document the changes,
       propose corrections, or escalate for review.

    Important rules:
    - Use only the supplied evidence.
    - Do not invent ownership transactions or explanations.
    - Do not assume that related fields must have
      identical values.
    - Do not automatically approve corrections.
    - If evidence is insufficient, request human review.
    - Keep the response concise and professional.
    """

    response = ollama.chat(
        model="llama3.2:3b",
        messages=[
            {"role": "user", "content": prompt}
        ]
    )

    return response["message"]["content"]
