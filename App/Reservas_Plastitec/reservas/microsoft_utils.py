import os
import msal
import requests
from datetime import datetime

def get_azure_credentials():
    """Reads Azure AD credentials from ID_Azure.txt."""
    credentials = {}
    base_path = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    file_path = os.path.join(base_path, 'ID_Azure.txt')
    
    if os.path.exists(file_path):
        with open(file_path, 'r') as f:
            lines = f.readlines()
            for line in lines:
                line_lower = line.lower()
                if 'client id' in line_lower:
                    credentials['client_id'] = line.split(':', 1)[1].strip()
                elif 'tenant id' in line_lower:
                    credentials['tenant_id'] = line.split(':', 1)[1].strip()
                elif 'client_secret' in line_lower:
                    credentials['client_secret'] = line.split(':', 1)[1].strip()
    return credentials

class MicrosoftGraphClient:
    def __init__(self):
        self.creds = get_azure_credentials()
        self.client_id = self.creds.get('client_id')
        self.tenant_id = self.creds.get('tenant_id')
        self.client_secret = self.creds.get('client_secret')
        self.authority = f"https://login.microsoftonline.com/{self.tenant_id}"
        self.scope = ["https://graph.microsoft.com/.default"]
        self.access_token = None
        self.timezone = "SA Pacific Standard Time"

    def authenticate(self):
        if not all([self.client_id, self.tenant_id, self.client_secret]):
            return False, "Credenciales incompletas"
        try:
            app = msal.ConfidentialClientApplication(
                self.client_id, authority=self.authority, client_credential=self.client_secret
            )
            result = app.acquire_token_for_client(scopes=self.scope)
            if "access_token" in result:
                self.access_token = result["access_token"]
                return True, "OK"
            return False, result.get('error_description', 'Error auth')
        except Exception as e:
            return False, str(e)

    def get_rooms(self):
        if not self.access_token:
            success, _ = self.authenticate()
            if not success: return None, "Auth error"
        headers = {'Authorization': f'Bearer {self.access_token}'}
        endpoint = "https://graph.microsoft.com/v1.0/places/microsoft.graph.room"
        try:
            response = requests.get(endpoint, headers=headers)
            if response.status_code == 200:
                return response.json().get('value', []), "Salas obtenidas"
            return None, f"Error Graph: {response.status_code}"
        except Exception as e:
            return None, str(e)

    def get_calendar_view(self, room_email, start_iso, end_iso):
        if not self.access_token:
            success, _ = self.authenticate()
            if not success: return None, "Auth error"
        headers = {
            'Authorization': f'Bearer {self.access_token}',
            'Prefer': f'outlook.timezone="{self.timezone}"'
        }
        endpoint = f"https://graph.microsoft.com/v1.0/users/{room_email}/calendarView"
        params = {
            'startDateTime': start_iso,
            'endDateTime': end_iso,
            '$select': 'subject,start,end,showAs'
        }
        try:
            response = requests.get(endpoint, headers=headers, params=params)
            if response.status_code == 200:
                # Filter out cancelled events if any (usually showAs 'free' or not present)
                return response.json().get('value', []), "OK"
            return None, f"Error {response.status_code}"
        except Exception as e:
            return None, str(e)

    def create_event(self, room_email, subject, start_dt, end_dt, user_name, user_email, description=""):
        if not self.access_token:
            success, _ = self.authenticate()
            if not success: return False, "Auth error"

        headers = {
            'Authorization': f'Bearer {self.access_token}',
            'Content-Type': 'application/json',
            'Prefer': f'outlook.timezone="{self.timezone}"'
        }
        
        endpoint = f"https://graph.microsoft.com/v1.0/users/{room_email}/calendar/events"
        
        event_body = {
            "subject": subject,
            "body": {
                "contentType": "HTML",
                "content": f"<b>Reserva Corporativa Plastitec</b><br>Solicitante: {user_name}<br>Correo: {user_email}<br><br>{description}"
            },
            "start": {"dateTime": start_dt, "timeZone": self.timezone},
            "end": {"dateTime": end_dt, "timeZone": self.timezone},
            "location": {"displayName": room_email, "locationEmailAddress": room_email},
            "showAs": "busy",
            "isReminderOn": True,
            "responseRequested": False,
            "attendees": [
                {
                    "emailAddress": {"address": user_email, "name": user_name},
                    "type": "required"
                },
                {
                    "emailAddress": {"address": room_email},
                    "type": "resource"
                }
            ]
        }

        try:
            response = requests.post(endpoint, headers=headers, json=event_body)
            if response.status_code == 201:
                return True, response.json()
            return False, response.text
        except Exception as e:
            return False, str(e)

    def delete_event(self, room_email, event_id):
        """Deletes an event from the room mailbox calendar."""
        if not self.access_token:
            success, _ = self.authenticate()
            if not success: return False, "Auth error"

        headers = {'Authorization': f'Bearer {self.access_token}'}
        endpoint = f"https://graph.microsoft.com/v1.0/users/{room_email}/events/{event_id}"
        
        try:
            response = requests.delete(endpoint, headers=headers)
            if response.status_code == 204:
                return True, "Evento eliminado"
            return False, f"Error al eliminar: {response.status_code} - {response.text}"
        except Exception as e:
            return False, str(e)
