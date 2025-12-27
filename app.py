# Dot Work-to-Client
# Handles deliverables being sent to clients
# Standalone version - no external dependencies

import os
import json
from datetime import date, timedelta
from flask import Flask, request, jsonify
from anthropic import Anthropic
import httpx

app = Flask(__name__)

# ===================
# CONFIG
# ===================

AIRTABLE_API_KEY = os.environ.get('AIRTABLE_API_KEY')
AIRTABLE_BASE_ID = 'app8CI7NAZqhQ4G1Y'
AIRTABLE_PROJECTS_TABLE = 'Projects'
AIRTABLE_UPDATES_TABLE = 'Updates'

ANTHROPIC_API_KEY = os.environ.get('ANTHROPIC_API_KEY')
ANTHROPIC_MODEL = 'claude-sonnet-4-20250514'

# Anthropic client
anthropic_client = Anthropic(
    api_key=ANTHROPIC_API_KEY,
    http_client=httpx.Client(timeout=60.0, follow_redirects=True)
)

# Load prompt
PROMPT_PATH = os.path.join(os.path.dirname(__file__), 'prompt.txt')
with open(PROMPT_PATH, 'r') as f:
    WORK_TO_CLIENT_PROMPT = f.read()


# ===================
# HELPERS
# ===================

def strip_markdown_json(content):
    """Strip markdown code blocks from Claude's JSON response"""
    content = content.strip()
    if content.startswith('```'):
        content = content.split('\n', 1)[1] if '\n' in content else content[3:]
    if content.endswith('```'):
        content = content.rsplit('```', 1)[0]
    return content.strip()


def _get_airtable_headers():
    """Get standard Airtable headers"""
    return {
        'Authorization': f'Bearer {AIRTABLE_API_KEY}',
        'Content-Type': 'application/json'
    }


def get_next_working_day(start_date, days=5):
    """Add working days (skipping weekends) to a date."""
    current = start_date
    added = 0
    while added < days:
        current += timedelta(days=1)
        if current.weekday() < 5:
            added += 1
    return current


# ===================
# AIRTABLE FUNCTIONS
# ===================

def get_project_by_job_number(job_number):
    """Look up existing project by job number."""
    if not AIRTABLE_API_KEY:
        print("No Airtable API key configured")
        return None
    
    try:
        search_url = f"https://api.airtable.com/v0/{AIRTABLE_BASE_ID}/{AIRTABLE_PROJECTS_TABLE}"
        params = {'filterByFormula': f"{{Job Number}}='{job_number}'"}
        
        response = httpx.get(search_url, headers=_get_airtable_headers(), params=params, timeout=10.0)
        response.raise_for_status()
        
        records = response.json().get('records', [])
        
        if not records:
            print(f"Job '{job_number}' not found in Airtable")
            return None
        
        record = records[0]
        fields = record['fields']
        
        client_name = fields.get('Client', '')
        if isinstance(client_name, list):
            client_name = client_name[0] if client_name else ''
        
        return {
            'recordId': record['id'],
            'jobNumber': fields.get('Job Number', job_number),
            'jobName': fields.get('Project Name', ''),
            'clientName': client_name,
            'stage': fields.get('Stage', ''),
            'status': fields.get('Status', ''),
            'round': fields.get('Round', 0) or 0,
            'withClient': fields.get('With Client?', False),
            'teamsChannelId': fields.get('Teams Channel ID', None)
        }
        
    except Exception as e:
        print(f"Error looking up project in Airtable: {e}")
        return None


def increment_project_round(job_number):
    """Increment the Round counter on a project.
    
    Returns the new round number.
    """
    if not AIRTABLE_API_KEY:
        print("No Airtable API key configured")
        return None
    
    try:
        project = get_project_by_job_number(job_number)
        
        if not project:
            return None
        
        current_round = project.get('round', 0) or 0
        new_round = current_round + 1
        
        update_url = f"https://api.airtable.com/v0/{AIRTABLE_BASE_ID}/{AIRTABLE_PROJECTS_TABLE}/{project['recordId']}"
        update_data = {'fields': {'Round': new_round}}
        
        response = httpx.patch(update_url, headers=_get_airtable_headers(), json=update_data, timeout=10.0)
        response.raise_for_status()
        
        print(f"Incremented round for {job_number}: {new_round}")
        return new_round
        
    except Exception as e:
        print(f"Error incrementing round in Airtable: {e}")
        return None


def create_update(project_record_id, update_text, update_due=None):
    """Create a new update record in the Updates table."""
    if not AIRTABLE_API_KEY:
        print("No Airtable API key configured")
        return False
    
    try:
        if not update_due:
            update_due = get_next_working_day(date.today(), 5).isoformat()
        
        update_data = {
            'fields': {
                'Project Link': [project_record_id],
                'Update': update_text,
                'Updated on': date.today().isoformat(),
                'Update due': update_due
            }
        }
        
        create_url = f"https://api.airtable.com/v0/{AIRTABLE_BASE_ID}/{AIRTABLE_UPDATES_TABLE}"
        response = httpx.post(create_url, headers=_get_airtable_headers(), json=update_data, timeout=10.0)
        response.raise_for_status()
        
        print(f"Created update for project {project_record_id}: {update_text}")
        return True
        
    except Exception as e:
        print(f"Error creating update in Airtable: {e}")
        return False


def update_project_fields(record_id, updates):
    """Update specific fields on a Project record."""
    if not AIRTABLE_API_KEY:
        print("No Airtable API key configured")
        return False
    
    try:
        update_url = f"https://api.airtable.com/v0/{AIRTABLE_BASE_ID}/{AIRTABLE_PROJECTS_TABLE}/{record_id}"
        update_data = {'fields': updates}
        
        response = httpx.patch(update_url, headers=_get_airtable_headers(), json=update_data, timeout=10.0)
        response.raise_for_status()
        
        print(f"Updated project {record_id}: {updates}")
        return True
        
    except Exception as e:
        print(f"Error updating project in Airtable: {e}")
        return False


# ===================
# WORK-TO-CLIENT ENDPOINT
# ===================

@app.route('/work-to-client', methods=['POST'])
def work_to_client():
    """Process deliverables being sent to client.
    
    Accepts:
        - jobNumber: The job this relates to
        - emailContent: The email content
        - attachmentNames: List of files being sent
        - externalRecipient: Client email address
    
    Returns:
        - newRound: The incremented round number
        - folderPath: SharePoint folder path for filing
        - teamsPost: Message to post in Teams
        - chargeableFlag: True if Round 3+
    """
    try:
        data = request.get_json()
        
        job_number = data.get('jobNumber')
        email_content = data.get('emailContent', '')
        attachment_names = data.get('attachmentNames', [])
        external_recipient = data.get('externalRecipient', '')
        
        if not job_number:
            return jsonify({'error': 'No job number provided'}), 400
        
        # Get project details from Airtable
        project = get_project_by_job_number(job_number)
        
        if not project:
            return jsonify({
                'error': 'job_not_found',
                'jobNumber': job_number,
                'message': f"Could not find job {job_number} in the system"
            }), 404
        
        # Increment the round counter
        new_round = increment_project_round(job_number)
        
        if new_round is None:
            new_round = 1  # Fallback if increment failed
        
        # Check if this is a chargeable round (Round 3+)
        chargeable_flag = new_round >= 3
        
        # Generate folder path for SharePoint
        folder_path = f"/{job_number}/Round {new_round}/"
        
        # Build content for Claude to generate update text
        wtc_content = f"""Job Number: {job_number}
Job Name: {project['jobName']}
Client Name: {project['clientName']}
Round: {new_round}
Files sent: {', '.join(attachment_names) if attachment_names else 'Not specified'}
Sent to: {external_recipient}
Email content:
{email_content}"""
        
        # Call Claude to generate update summary
        response = anthropic_client.messages.create(
            model=ANTHROPIC_MODEL,
            max_tokens=1000,
            temperature=0.2,
            system=WORK_TO_CLIENT_PROMPT,
            messages=[
                {'role': 'user', 'content': wtc_content}
            ]
        )
        
        # Parse response
        content = response.content[0].text
        content = strip_markdown_json(content)
        analysis = json.loads(content)
        
        # Create update record
        update_text = analysis.get('updateText', f"Round {new_round} sent to client")
        update_created = create_update(
            project_record_id=project['recordId'],
            update_text=update_text
        )
        
        # Update project - set With Client to true
        update_project_fields(project['recordId'], {'With Client?': True})
        
        # Build Teams post
        teams_post = f"SENT TO CLIENT | Round {new_round}"
        if chargeable_flag:
            teams_post += " ⚠️ Additional round - confirm chargeability"
        
        return jsonify({
            'jobNumber': job_number,
            'jobName': project['jobName'],
            'clientName': project['clientName'],
            'newRound': new_round,
            'folderPath': folder_path,
            'teamsPost': teams_post,
            'chargeableFlag': chargeable_flag,
            'updateText': update_text,
            'updateCreated': update_created,
            'teamsChannelId': project['teamsChannelId'],
            'projectRecordId': project['recordId']
        })
        
    except json.JSONDecodeError as e:
        return jsonify({
            'error': 'Claude returned invalid JSON',
            'details': str(e),
            'raw_response': content if 'content' in locals() else 'No response'
        }), 500
    except Exception as e:
        return jsonify({
            'error': 'Internal server error',
            'details': str(e)
        }), 500


# ===================
# HEALTH CHECK
# ===================

@app.route('/health', methods=['GET'])
def health():
    """Health check endpoint"""
    return jsonify({
        'status': 'healthy',
        'service': 'Dot Work-to-Client',
        'version': '2.0'
    })


if __name__ == '__main__':
    port = int(os.environ.get('PORT', 8080))
    app.run(host='0.0.0.0', port=port)
