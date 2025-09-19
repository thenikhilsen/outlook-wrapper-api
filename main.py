from fastapi import FastAPI, HTTPException
import requests

app = FastAPI()

GRAPH_BASE_URL = "https://graph.microsoft.com/v1.0"

@app.get("/emails/{user_email}")
def get_clean_emails(user_email: str, token: str):
    """
    Fetch emails from Microsoft Graph and return only important fields
    """
    url = f"{GRAPH_BASE_URL}/users/{user_email}/messages"
    headers = {"Authorization": f"Bearer {token}"}

    response = requests.get(url, headers=headers)

    if response.status_code != 200:
        raise HTTPException(status_code=response.status_code, detail=response.json())

    data = response.json()
    clean_data = []

    for msg in data.get("value", []):
        clean_data.append({
            "id": msg.get("id"),
            "subject": msg.get("subject"),
            "from": msg.get("from", {}).get("emailAddress", {}).get("address") if msg.get("from") else None,
            "receivedDateTime": msg.get("receivedDateTime"),
            "isRead": msg.get("isRead"),
            "preview": msg.get("bodyPreview"),
            "link": msg.get("webLink")
        })

    return {"emails": clean_data}
