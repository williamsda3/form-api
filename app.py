"""
Flask REST API for SharePoint Form Management
Handles form creation, export, and listing operations
"""
from flask import Flask, request, jsonify
from flask_cors import CORS
import os
import logging
from datetime import datetime
import sys

# Add shared module to path
sys.path.append(os.path.join(os.path.dirname(__file__), 'shared'))

from shared.sharepoint_client import SharePointClient
from shared.form_creator import (
    create_form,
    load_master_field_types,
    load_forms_registry
)
from shared.form_exporter import export_form_to_excel

# Initialize Flask app
app = Flask(__name__)
CORS(app)  # Enable CORS for Azure Functions to call this API

# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)

# API version
API_VERSION = "1.0.0"


def get_sharepoint_client():
    """Initialize and return SharePoint client with environment config"""
    tenant_id = os.environ.get("TENANT_ID")
    client_id = os.environ.get("CLIENT_ID")
    client_secret = os.environ.get("CLIENT_SECRET")
    hostname = os.environ.get("SHAREPOINT_HOSTNAME", "neonichestrategies.sharepoint.com")
    site_path = os.environ.get("SHAREPOINT_SITE_PATH", "")

    if not all([tenant_id, client_id, client_secret]):
        raise ValueError("Missing required environment variables: TENANT_ID, CLIENT_ID, CLIENT_SECRET")

    return SharePointClient(
        tenant_id=tenant_id,
        client_id=client_id,
        client_secret=client_secret,
        hostname=hostname,
        site_path=site_path
    )


@app.route('/api/health', methods=['GET'])
def health_check():
    """Health check endpoint for monitoring"""
    return jsonify({
        "status": "healthy",
        "version": API_VERSION,
        "timestamp": datetime.utcnow().isoformat() + "Z"
    }), 200


@app.route('/api/create-form', methods=['POST'])
def create_form_endpoint():
    """
    Create a new SharePoint form

    Request Body:
    {
        "form_name": "Event Feedback",
        "questions": ["Question 1", "Question 2", ...]
    }
    """
    try:
        # Parse request
        if not request.is_json:
            return jsonify({
                "success": False,
                "error": "Request must be JSON"
            }), 400

        data = request.get_json()
        form_name = data.get("form_name")
        questions = data.get("questions", [])

        # Validate input
        if not form_name:
            return jsonify({
                "success": False,
                "error": "Missing required field: form_name"
            }), 400

        if not questions or len(questions) == 0:
            return jsonify({
                "success": False,
                "error": "No questions provided"
            }), 400

        logger.info(f"Creating form: {form_name} with {len(questions)} questions")

        # Get configuration
        drive_name = os.environ.get("DRIVE_NAME", "Documents")
        registry_path = os.environ.get("CREATED_FORMS_REGISTRY_PATH",
                                       "/AI & Automation/created_forms_registry.json")
        master_path = os.environ.get("FIELD_TYPES_MASTER_PATH",
                                     "/AI & Automation/field_types_master.json")
        hostname = os.environ.get("SHAREPOINT_HOSTNAME", "neonichestrategies.sharepoint.com")

        # Initialize SharePoint client
        sp_client = get_sharepoint_client()

        # Get drive ID
        drive_id = sp_client.get_drive_id_by_name(drive_name)

        # Load master field types
        master_fields = load_master_field_types(sp_client, drive_id, master_path)

        # Create the form
        form_info = create_form(
            sp_client=sp_client,
            form_name=form_name,
            questions=questions,
            master_fields=master_fields,
            hostname=hostname,
            drive_id=drive_id,
            registry_path=registry_path
        )

        logger.info(f"Form created successfully: {form_info['list_id']}")

        # Return success response
        return jsonify({
            "success": True,
            "message": f"Form '{form_name}' created with {len(form_info['columns'])} fields",
            "form_url": form_info['newform_url'],
            "form_name": form_name,
            "fields_created": len(form_info['columns']),
            "list_id": form_info['list_id']
        }), 200

    except Exception as e:
        logger.error(f"Error creating form: {str(e)}", exc_info=True)
        return jsonify({
            "success": False,
            "error": str(e)
        }), 500


@app.route('/api/export-form', methods=['POST'])
def export_form_endpoint():
    """
    Export form responses to Excel

    Request Body:
    {
        "form_name": "Event Feedback"
    }
    """
    try:
        # Parse request
        if not request.is_json:
            return jsonify({
                "success": False,
                "error": "Request must be JSON"
            }), 400

        data = request.get_json()
        form_name = data.get("form_name")

        # Validate input
        if not form_name:
            return jsonify({
                "success": False,
                "error": "Missing required field: form_name"
            }), 400

        logger.info(f"Exporting form: {form_name}")

        # Get configuration
        drive_name = os.environ.get("DRIVE_NAME", "Documents")
        registry_path = os.environ.get("CREATED_FORMS_REGISTRY_PATH",
                                       "/AI & Automation/created_forms_registry.json")
        exports_folder = os.environ.get("FORM_EXPORTS_FOLDER",
                                        "/AI & Automation/Form Exports")

        # Initialize SharePoint client
        sp_client = get_sharepoint_client()

        # Get drive ID
        drive_id = sp_client.get_drive_id_by_name(drive_name)

        # Load forms registry
        registry = load_forms_registry(sp_client, drive_id, registry_path)

        # Find the form
        form_info = None
        for form in registry.get("forms", []):
            if form["name"] == form_name:
                form_info = form
                break

        if not form_info:
            return jsonify({
                "success": False,
                "error": f"Form '{form_name}' not found in registry"
            }), 404

        # Export to Excel
        export_result = export_form_to_excel(
            sp_client=sp_client,
            list_id=form_info["list_id"],
            list_name=form_name,
            drive_id=drive_id,
            exports_folder=exports_folder
        )

        logger.info(f"Form exported successfully: {export_result['file_name']}")

        # Return success response
        return jsonify({
            "success": True,
            "message": f"Exported {export_result['num_responses']} responses from {form_name}",
            "download_url": export_result['web_url'],
            "form_name": form_name,
            "response_count": export_result['num_responses']
        }), 200

    except ValueError as e:
        logger.warning(f"Validation error: {str(e)}")
        return jsonify({
            "success": False,
            "error": str(e)
        }), 400

    except Exception as e:
        logger.error(f"Error exporting form: {str(e)}", exc_info=True)
        return jsonify({
            "success": False,
            "error": str(e)
        }), 500


@app.route('/api/list-forms', methods=['GET'])
def list_forms_endpoint():
    """
    List all created forms

    Returns list of forms from the registry
    """
    try:
        logger.info("Listing all forms")

        # Get configuration
        drive_name = os.environ.get("DRIVE_NAME", "Documents")
        registry_path = os.environ.get("CREATED_FORMS_REGISTRY_PATH",
                                       "/AI & Automation/created_forms_registry.json")

        # Initialize SharePoint client
        sp_client = get_sharepoint_client()

        # Get drive ID
        drive_id = sp_client.get_drive_id_by_name(drive_name)

        # Load forms registry
        registry = load_forms_registry(sp_client, drive_id, registry_path)

        forms = registry.get("forms", [])

        logger.info(f"Found {len(forms)} forms")

        # Return success response
        return jsonify({
            "success": True,
            "forms": forms,
            "count": len(forms)
        }), 200

    except Exception as e:
        logger.error(f"Error listing forms: {str(e)}", exc_info=True)
        return jsonify({
            "success": False,
            "error": str(e)
        }), 500


@app.errorhandler(404)
def not_found(error):
    """Handle 404 errors"""
    return jsonify({
        "success": False,
        "error": "Endpoint not found"
    }), 404


@app.errorhandler(500)
def internal_error(error):
    """Handle 500 errors"""
    return jsonify({
        "success": False,
        "error": "Internal server error"
    }), 500


if __name__ == '__main__':
    # For local development
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port, debug=True)
