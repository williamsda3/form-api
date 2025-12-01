"""
Form creation logic for Teams bot
Extracted from process_new_forms.py
"""
import re
import json
from typing import List, Dict, Tuple
from difflib import SequenceMatcher
from datetime import datetime


def similarity(a: str, b: str) -> float:
    """Calculate similarity ratio between two strings"""
    return SequenceMatcher(None, a.lower(), b.lower()).ratio()


def match_field_type(question: str, master_fields: List[Dict]) -> Tuple[str, float]:
    """
    Match a question to a field type from master list
    Returns (field_type, confidence)
    """
    # Try exact match first
    for field in master_fields:
        if field["name"].lower() == question.lower():
            return (field["type"], 1.0)

    # Try fuzzy match
    best_match = None
    best_score = 0.0

    for field in master_fields:
        score = similarity(question, field["name"])
        if score > best_score:
            best_score = score
            best_match = field["type"]

    # If good enough match, use it
    if best_score > 0.8:
        return (best_match, best_score)

    # Auto-detect based on keywords
    question_lower = question.lower()

    if any(keyword in question_lower for keyword in ["date", "day"]):
        return ("Date", 0.6)
    elif any(keyword in question_lower for keyword in ["time", "hour"]):
        return ("Text", 0.6)
    elif any(keyword in question_lower for keyword in ["email", "e-mail"]):
        return ("Text", 0.6)
    elif any(keyword in question_lower for keyword in ["url", "link", "website"]):
        return ("URL", 0.6)
    elif any(keyword in question_lower for keyword in ["number", "total", "count", "#"]):
        return ("Number", 0.6)
    elif any(keyword in question_lower for keyword in ["yes/no", "y/n", "true/false"]):
        return ("Choice (Yes/No)", 0.6)
    elif any(keyword in question_lower for keyword in ["comment", "notes", "description"]):
        return ("Text", 0.6)

    # Default to Text
    return ("Text", 0.5)


def map_field_type_to_sharepoint(field_type: str) -> Dict:
    """Map our field types to SharePoint column types"""
    type_lower = field_type.lower()

    if type_lower == "text":
        return {"text": {}}
    elif type_lower == "number":
        return {"number": {}}
    elif type_lower == "date":
        return {"dateTime": {"format": "dateOnly"}}
    elif type_lower == "url":
        return {"text": {}}
    elif "yes/no" in type_lower or "choice" in type_lower:
        if "yes/no" in type_lower:
            return {"choice": {"choices": ["Yes", "No"]}}
        else:
            return {"text": {}}
    else:
        return {"text": {}}


def parse_questions_from_text(content: str) -> List[str]:
    """Parse questions from text content (one per line)"""
    questions = [
        line.strip()
        for line in content.split("\n")
        if line.strip() and not line.strip().startswith("#")
    ]
    return questions


def prepare_columns(questions: List[str], master_fields: List[Dict]) -> List[Dict]:
    """
    Match questions to field types and prepare column definitions
    Returns list of column definitions ready for SharePoint
    """
    columns = []

    for question in questions:
        field_type, confidence = match_field_type(question, master_fields)

        # Create internal name (no spaces, special chars)
        internal_name = re.sub(r'[^a-zA-Z0-9]', '', question.replace(" ", ""))

        columns.append({
            "name": internal_name,
            "display_name": question,
            "detected_type": field_type,
            "type_definition": map_field_type_to_sharepoint(field_type),
            "confidence": confidence
        })

    return columns


def get_newform_url(hostname: str, list_name: str) -> str:
    """Generate the NewForm.aspx URL for direct form submission"""
    encoded_name = list_name.replace(" ", "%20")
    return f"https://{hostname}/Lists/{encoded_name}/NewForm.aspx"


def get_allitems_url(hostname: str, list_name: str) -> str:
    """Generate the AllItems.aspx URL to view all responses"""
    encoded_name = list_name.replace(" ", "%20")
    return f"https://{hostname}/Lists/{encoded_name}/AllItems.aspx"


def load_forms_registry(sp_client, drive_id: str, registry_path: str) -> Dict:
    """Load the forms registry from SharePoint"""
    try:
        content = sp_client.download_file(drive_id, registry_path)
        return json.loads(content)
    except:
        return {"forms": []}


def update_forms_registry(sp_client, drive_id: str, registry_path: str, form_info: Dict) -> None:
    """Add a newly created form to the registry"""
    registry = load_forms_registry(sp_client, drive_id, registry_path)
    registry["forms"].append(form_info)
    content = json.dumps(registry, indent=2)
    sp_client.upload_file_content(drive_id, registry_path, content)


def load_master_field_types(sp_client, drive_id: str, master_path: str) -> List[Dict]:
    """Load master field types from SharePoint"""
    try:
        content = sp_client.download_file(drive_id, master_path)
        data = json.loads(content)
        return data.get("fields", [])
    except Exception:
        return []


def create_form(
    sp_client,
    form_name: str,
    questions: List[str],
    master_fields: List[Dict],
    hostname: str,
    drive_id: str,
    registry_path: str
) -> Dict:
    """
    Main function to create a SharePoint form
    Returns form info dict
    """
    # Prepare columns
    columns = prepare_columns(questions, master_fields)

    # Create the SharePoint list
    list_id = sp_client.create_sharepoint_list(form_name, columns)

    # Generate URLs
    list_url = f"https://{hostname}/Lists/{form_name.replace(' ', '%20')}"
    newform_url = get_newform_url(hostname, form_name)
    allitems_url = get_allitems_url(hostname, form_name)

    # Prepare form info
    form_info = {
        "name": form_name,
        "list_id": list_id,
        "created_date": datetime.utcnow().isoformat() + "Z",
        "list_url": list_url,
        "newform_url": newform_url,
        "allitems_url": allitems_url,
        "columns": columns
    }

    # Update registry
    update_forms_registry(sp_client, drive_id, registry_path, form_info)

    return form_info
