import os
import requests
import msal
from dotenv import load_dotenv

load_dotenv()

TENANT_ID = os.getenv("TENANT_ID")
CLIENT_ID = os.getenv("CLIENT_ID")
CLIENT_SECRET = os.getenv("CLIENT_SECRET")
SHARED_MAILBOX = os.getenv("SHARED_MAILBOX")

AUTHORITY = f"https://login.microsoftonline.com/{TENANT_ID}"
SCOPE = ["https://graph.microsoft.com/.default"]

def get_access_token() -> str:
    app = msal.ConfidentialClientApplication(
        client_id=CLIENT_ID,
        authority=AUTHORITY,
        client_credential=CLIENT_SECRET,
    )

    result = app.acquire_token_for_client(scopes=SCOPE)

    if "access_token" not in result:
        raise Exception(
            f"Could not get access token. "
            f"Error: {result.get('error')}, "
            f"Description: {result.get('error_description')}"
        )

    return result["access_token"]


def send_email(
    to_email: str,
    subject: str,
    body_html: str,
    save_to_sent_items: bool = True,
):
    token = get_access_token()

    endpoint = f"https://graph.microsoft.com/v1.0/users/{SHARED_MAILBOX}/sendMail"

    payload = {
        "message": {
            "subject": subject,
            "body": {
                "contentType": "HTML",
                "content": body_html,
            },
            "toRecipients": [
                {
                    "emailAddress": {
                        "address": to_email
                    }
                }
            ],
        },
        "saveToSentItems": save_to_sent_items,
    }

    headers = {
        "Authorization": f"Bearer {token}",
        "Content-Type": "application/json",
    }

    response = requests.post(endpoint, headers=headers, json=payload)

    if response.status_code == 202:
        print("Email sent successfully.")
    else:
        print("Failed to send email.")
        print("Status code:", response.status_code)
        print("Response:", response.text)


if __name__ == "__main__":
    print(os.getenv("SHARED_MAILBOX"))
    # send_email(
    #     to_email="recipient@yourdomain.com",
    #     subject="Test email from shared mailbox",
    #     body_html="""
    #     <p>Hello,</p>
    #     <p>This email was sent using Microsoft Graph from a shared mailbox.</p>
    #     <p>Regards,<br>Security Automation</p>
    #     """
    # )