import os
import django
import json
import requests
from datetime import datetime, timedelta

os.environ.setdefault('DJANGO_SETTINGS_MODULE', 'core.settings')
django.setup()

from reservas.microsoft_utils import MicrosoftGraphClient

client = MicrosoftGraphClient()
client.authenticate()

rooms, _ = client.get_rooms()
if not rooms:
    print("No rooms found.")
    exit()

room_email = rooms[0]['emailAddress']
print(f"Auditing Room: {room_email}")

# Look at events from yesterday to 7 days in the future
start_date = (datetime.now() - timedelta(days=1)).strftime('%Y-%m-%dT00:00:00-05:00')
end_date = (datetime.now() + timedelta(days=7)).strftime('%Y-%m-%dT23:59:59-05:00')

endpoint = f"https://graph.microsoft.com/v1.0/users/{room_email}/calendarView"
headers = {
    'Authorization': f'Bearer {client.access_token}',
    'Prefer': 'outlook.timezone="SA Pacific Standard Time"'
}
params = {
    'startDateTime': start_date,
    'endDateTime': end_date,
    '$select': 'subject,start,end,showAs,attendees,organizer,isOrganizer,responseStatus,transactionId,iCalUId,categories'
}

response = requests.get(endpoint, headers=headers, params=params)

if response.status_code == 200:
    events = response.json().get('value', [])
    print(f"Total events found: {len(events)}\n")
    for e in events:
        print(f"--- EVENT: {e.get('subject')} ---")
        print(json.dumps(e, indent=2))
        print("\n")
else:
    print("Error querying Graph API:")
    print(response.text)
