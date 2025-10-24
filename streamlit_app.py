import streamlit as st
import requests
from datetime import datetime, timedelta

# ========== CONFIG ==========
TENANT_ID = "91f2f599-24f7-4b73-bdcf-d30f018c1002"
CLIENT_ID = "da17e4ea-e5ad-4a98-9f94-63ef5312009e"
CLIENT_SECRET = "7d6c94a1-69ff-4d02-8657-b79e9bbf75c9"

AUTH_URL = f"https://login.microsoftonline.com/{TENANT_ID}/oauth2/v2.0/token"
GRAPH_URL = "https://graph.microsoft.com/v1.0"

# ========== FUNCTIONS ==========

@st.cache_data(ttl=3500)
def get_access_token():
    data = {
        "grant_type": "client_credentials",
        "client_id": CLIENT_ID,
        "client_secret": CLIENT_SECRET,
        "scope": "https://graph.microsoft.com/.default"
    }
    response = requests.post(AUTH_URL, data=data)
    response.raise_for_status()
    return response.json()["access_token"]

def get_rooms(token):
    headers = {"Authorization": f"Bearer {token}"}
    res = requests.get(f"{GRAPH_URL}/places/microsoft.graph.room", headers=headers)
    res.raise_for_status()
    return res.json().get("value", [])

def get_room_availability(token, room_email):
    headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}

    start_time = datetime.utcnow()
    end_time = start_time + timedelta(hours=2)

    payload = {
        "schedules": [room_email],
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

    res = requests.post(f"{GRAPH_URL}/me/calendar/getSchedule", headers=headers, json=payload)
    res.raise_for_status()
    return res.json()["value"][0]["availabilityView"]

# ========== STREAMLIT UI ==========

st.title("🏢 Outlook Room Availability (App-Only Demo)")

try:
    token = get_access_token()
except Exception as e:
    st.error(f"❌ Failed to get access token: {e}")
    st.stop()

rooms = get_rooms(token)
if not rooms:
    st.warning("No rooms found. Check API permissions or directory setup.")
    st.stop()

room_names = [f"{r['displayName']} ({r['emailAddress']})" for r in rooms]
selected = st.selectbox("Select a meeting room:", room_names)

if selected:
    selected_room = next(r for r in rooms if r["displayName"] in selected)
    room_email = selected_room["emailAddress"]

    if st.button("🔍 Check Availability"):
        availability = get_room_availability(token, room_email)

        if "0" * len(availability) == availability:
            st.success("✅ This room is free for the next 2 hours!")
        else:
            st.warning(f"⚠️ Room is partially or fully booked (Availability view: {availability})")
