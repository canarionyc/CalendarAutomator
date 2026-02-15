import os
import pandas as pd
from datetime import datetime, timedelta
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build

# --- CONFIGURATION ---
DATA_DIR = r"C:\Users\tglla\OneDrive - Universidad de La Laguna\Desktop"
PRIVATE_DIR = r'C:\dev\CalendarAutomator\data\private'
CREDENTIALS_FILE = os.path.join(PRIVATE_DIR, 'credentials.json')
TOKEN_FILE = os.path.join(PRIVATE_DIR, 'token.json')
EXCEL_FILE = os.path.join(DATA_DIR, 'CalendarEvents.xlsx')
SCOPES = ['https://www.googleapis.com/auth/calendar.events']


def get_calendar_service():
    """Authenticates user and returns the Calendar Service."""
    creds = None
    if os.path.exists(TOKEN_FILE):
        creds = Credentials.from_authorized_user_file(TOKEN_FILE, SCOPES)

    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            print("Initiating Login...")
            flow = InstalledAppFlow.from_client_secrets_file(CREDENTIALS_FILE, SCOPES)
            creds = flow.run_local_server(port=0)

        # Save the credentials for the next run
        with open(TOKEN_FILE, 'w') as token:
            token.write(creds.to_json())

    return build('calendar', 'v3', credentials=creds)


def parse_reminders(reminder_str):
    """Converts '60, 1440' string into Google API format."""
    overrides = []
    if pd.isna(reminder_str) or str(reminder_str).strip() == '':
        return {'useDefault': True}  # Use default if cell is empty

    try:
        # Split by comma and clean up whitespace
        minutes_list = [int(m.strip()) for m in str(reminder_str).split(',') if m.strip().isdigit()]
        for minutes in minutes_list:
            overrides.append({'method': 'popup', 'minutes': minutes})

        return {'useDefault': False, 'overrides': overrides}
    except ValueError:
        print(f"Warning: Could not parse reminder '{reminder_str}'. Using default.")
        return {'useDefault': True}


def create_event(service, row):
    """Creates a single event from a Dataframe row."""
    # Convert Excel timestamps to ISO format strings
    start_dt = pd.to_datetime(row['Start Time'])
    end_dt = pd.to_datetime(row['End Time'])

    event_body = {
        'summary': row['Subject'],
        'description': str(row['Description']),
        'start': {
            'dateTime': start_dt.isoformat(),
            'timeZone': 'Europe/Madrid',  # Change to your timezone if needed
        },
        'end': {
            'dateTime': end_dt.isoformat(),
            'timeZone': 'Europe/Madrid',
        },
        'reminders': parse_reminders(row['Reminders']),
        # 'colorId': '10' # Optional: Green color
    }

    try:
        event = service.events().insert(calendarId='primary', body=event_body).execute()
        print(f"✅ Created: {row['Subject']} ({start_dt})")
    except Exception as e:
        print(f"❌ Failed to create {row['Subject']}: {e}")


def main():
    if not os.path.exists(EXCEL_FILE):
        print(f"Error: Could not find file at {EXCEL_FILE}")
        return

    print(f"Reading events from {EXCEL_FILE}...")
    df = pd.read_excel(EXCEL_FILE)

    # Connect to Google
    service = get_calendar_service()

    # Loop through rows
    for index, row in df.iterrows():
        create_event(service, row)

    print("\nAll done!")


if __name__ == '__main__':
    main()