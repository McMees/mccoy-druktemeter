import streamlit as st
import requests
from msal import PublicClientApplication
from datetime import datetime, timedelta

# Microsoft App Credentials
CLIENT_ID = "da17e4ea-e5ad-4a98-9f94-63ef5312009e"
TENANT_ID = "91f2f599-24f7-4b73-bdcf-d30f018c1002"
AUTHORITY = f"https://login.microsoftonline.com/{TENANT_ID}"
SCOPES = ["User.Read", "Calendars.Read", "Places.Read.All"]
REDIRECT_URI = "http://localhost:8501"

st.title("🏢 Outlook Room Availability Viewer")

app = PublicClientApplication(CLIENT_ID, authority=AUTHORITY)

# Step 1: Sign in
if "token" not in st.session_state:
    auth_url = app.get_authorization_request_url(SCOPES, redirect_uri=REDIRECT_URI)
    st.markdown(f"[Click here to sign in with Microsoft]({auth_url})")
else:
    st.success("✅ Logged in")

# Step 2: Handle Redirect
query_params = st.experimental_get_query_params()
if "code" in query_params and "token" not in st.session_state:
    code = query_params["code"][0]
    token_result = app.acquire_token_by_authorization_code(code, SCOPES, redirect_uri=REDIRECT_URI)
    if "access_token" in token_result:
        st.session_state.token = token_result["access_token"]
        st.experimental_rerun()

# Step 3: Fetch Room List
if "token" in st.session_state:
    headers = {"Authorization": f"Bearer {st.session_state.token}"}

    st.subheader("📋 Available Rooms")

    # Get all rooms
    rooms_url = "https://graph.microsoft.com/v1.0/places/microsoft.graph.room"
    response = requests.get(rooms_url, headers=headers)
    if response.status_code == 200:
        rooms = response.json().get("value", [])
        room_names = [r["displayName"] for r in rooms]
        selected_room = st.selectbox("Select a Room", room_names)

        if selected_room:
            # Step 4: Check availability for next 2 hours
            start_time = datetime.utcnow()
            end_time = start_time + timedelta(hours=2)

            schedule_body = {
                "schedules": [selected_room],
                "startTime": {
                    "dateTime": start_time.strftime("%Y-%m-%dT%H:%M:%S"),
                    "timeZone": "UTC"
                },
                "endTime": {
                    "dateTime": end_time.strftime("%Y-%m-%dT%H:%M:%S"),
                    "timeZone": "UTC"
                },
                "availabilityViewInterval": 30
            }

            schedule_url = "https://graph.microsoft.com/v1.0/me/calendar/getSchedule"
            sched_response = requests.post(schedule_url, headers={**headers, "Content-Type": "application/json"}, json=schedule_body)

            if sched_response.status_code == 200:
                availability = sched_response.json()["value"][0]["availabilityView"]
                if "0" * len(availability) == availability:
                    st.success("✅ Room is fully available for the next 2 hours!")
                else:
                    st.warning("⚠️ Room is partially or fully booked.")
            else:
                st.error("Error checking availability: " + sched_response.text)
    else:
        st.error("Could not fetch rooms: " + response.text)
