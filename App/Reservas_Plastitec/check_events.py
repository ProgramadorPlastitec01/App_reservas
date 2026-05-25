import os
import django
import json

os.environ.setdefault('DJANGO_SETTINGS_MODULE', 'core.settings')
django.setup()

from reservas.microsoft_utils import MicrosoftGraphClient

client = MicrosoftGraphClient()
client.authenticate()

rooms, _ = client.get_rooms()
print('Rooms:', [r['emailAddress'] for r in rooms])

import requests

start = '2026-05-15T00:00:00-05:00'
end = '2026-05-15T23:59:59-05:00'

for r in rooms:
    email = r['emailAddress']
    print(f'\n--- Room: {email} ---')
    endpoint = f"https://graph.microsoft.com/v1.0/users/{email}/calendarView"
    headers = {'Authorization': f'Bearer {client.access_token}', 'Prefer': 'outlook.timezone="SA Pacific Standard Time"'}
    params = {'startDateTime': start, 'endDateTime': end, '$select': 'subject,start,end,showAs,attendees,organizer,isOrganizer'}
    response = requests.get(endpoint, headers=headers, params=params)
    if response.status_code == 200:
        print(json.dumps(response.json().get('value', []), indent=2))
    else:
        print("Error:", response.text)
