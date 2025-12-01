# SharePoint Form Management API

Flask REST API for managing SharePoint forms via Microsoft Teams bot integration.

## Features

- Create SharePoint forms with intelligent field type detection
- Export form responses to formatted Excel files
- List all created forms
- Health check endpoint for monitoring

## API Endpoints

### Health Check
```
GET /api/health
```
Returns API status and version information.

### Create Form
```
POST /api/create-form
Content-Type: application/json

{
  "form_name": "Event Feedback",
  "questions": [
    "What did you enjoy?",
    "What could be improved?",
    "Rate your experience (1-5)"
  ]
}
```

### Export Form
```
POST /api/export-form
Content-Type: application/json

{
  "form_name": "Event Feedback"
}
```

### List Forms
```
GET /api/list-forms
```

## Local Development

### Prerequisites
- Python 3.9 or higher
- SharePoint site with appropriate permissions
- Azure AD app registration with client credentials

### Setup

1. Clone the repository
```bash
git clone <repository-url>
cd form-api
```

2. Create virtual environment
```bash
python -m venv venv
source venv/bin/activate  # On Windows: venv\Scripts\activate
```

3. Install dependencies
```bash
pip install -r requirements.txt
```

4. Configure environment variables
```bash
cp .env.example .env
# Edit .env with your actual credentials
```

5. Run the API locally
```bash
python app.py
```

The API will be available at `http://localhost:5000`

## Deploy to Render

### Prerequisites
- GitHub account
- Render account (free tier works)

### Deployment Steps

1. **Create GitHub Repository**
   - Create a new repository on GitHub
   - Push this code to the repository

2. **Connect to Render**
   - Log in to [Render](https://render.com)
   - Click "New +" → "Web Service"
   - Connect your GitHub repository

3. **Configure Service**
   - **Name:** `form-api` (or your preferred name)
   - **Environment:** Python 3
   - **Build Command:** `pip install -r requirements.txt`
   - **Start Command:** `gunicorn app:app --bind 0.0.0.0:$PORT`

4. **Set Environment Variables**
   Add the following environment variables in Render dashboard:
   - `TENANT_ID`
   - `CLIENT_ID`
   - `CLIENT_SECRET`
   - `SHAREPOINT_HOSTNAME`
   - `SHAREPOINT_SITE_PATH`
   - `DRIVE_NAME`
   - `FORM_EXPORTS_FOLDER`
   - `CREATED_FORMS_REGISTRY_PATH`
   - `FIELD_TYPES_MASTER_PATH`

5. **Deploy**
   - Click "Create Web Service"
   - Render will automatically build and deploy
   - Your API will be available at `https://your-app.onrender.com`

## Testing

Test the health endpoint:
```bash
curl https://your-app.onrender.com/api/health
```

Test form creation:
```bash
curl -X POST https://your-app.onrender.com/api/create-form \
  -H "Content-Type: application/json" \
  -d '{
    "form_name": "Test Form",
    "questions": ["Question 1", "Question 2"]
  }'
```

## Architecture

```
Teams Bot (Azure Functions)
    ↓ HTTP POST
Flask API (Render)
    ↓ Microsoft Graph API
SharePoint Online
```

## Environment Variables

| Variable | Description | Example |
|----------|-------------|---------|
| `TENANT_ID` | Azure AD tenant ID | `xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx` |
| `CLIENT_ID` | Azure AD app client ID | `xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx` |
| `CLIENT_SECRET` | Azure AD app client secret | `your-secret-value` |
| `SHAREPOINT_HOSTNAME` | SharePoint hostname | `yourcompany.sharepoint.com` |
| `SHAREPOINT_SITE_PATH` | SharePoint site path | `/sites/YourSite` |
| `DRIVE_NAME` | SharePoint document library name | `Documents` |
| `FORM_EXPORTS_FOLDER` | Folder for Excel exports | `/AI & Automation/Form Exports` |
| `CREATED_FORMS_REGISTRY_PATH` | Path to forms registry JSON | `/AI & Automation/created_forms_registry.json` |
| `FIELD_TYPES_MASTER_PATH` | Path to field types master JSON | `/AI & Automation/field_types_master.json` |

## Security Notes

- Never commit `.env` file or credentials to version control
- Use Render's environment variables feature for production secrets
- Rotate client secrets regularly
- Limit SharePoint permissions to minimum required scopes

## Troubleshooting

### API returns 500 error
- Check Render logs for detailed error messages
- Verify all environment variables are set correctly
- Confirm SharePoint credentials have proper permissions

### Form creation fails
- Verify `field_types_master.json` exists in SharePoint
- Check that the form name doesn't already exist
- Ensure questions array is not empty

### Export fails
- Verify form exists in the registry
- Confirm form has at least one response
- Check export folder path is correct

## Support

For issues or questions:
- Check Render logs for error details
- Review SharePoint permissions
- Verify Azure AD app registration settings

## License

Copyright © 2025 NeoNiche Strategies
