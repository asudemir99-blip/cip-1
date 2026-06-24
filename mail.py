import time
import win32com.client
from datetime import datetime
import os

def download_attachment_in_outlook():
    outlook = win32com.client.Dispatch('outlook.application')
    namespace = outlook.GetNamespace("MAPI")
    sent_items = namespace.GetDefaultFolder(5)  # 5 is the number for the Sent Items folder

    # Specify the directory to save attachments
    save_directory = "C:\\GBSProjects\\CIP-1"

    # Get today's date
    today = datetime.now().date()

    # Format today's date in the required format for the subject filter
    formatted_date = today.strftime("%d.%m.%Y")

    # Filter messages to only include those sent today with "Launch Schedule <today's date>" in the subject
    sent_today = f"[SentOn] >= '{today} 00:00' AND [SentOn] <= '{today} 23:59'"
    subject_filter = f"[Subject] = 'Launch Schedule {formatted_date}'"

    messages = sent_items.Items.Restrict(f"{sent_today} AND {subject_filter}")

    # Process all matching messages
    for message in messages:
        # Iterate through attachments
        for attachment in message.Attachments:
            # Save attachment if it has a specific extension (e.g., .xlsx)
            if attachment.FileName.endswith('.xlsx'):
                # Define the full path to save the attachment
                attachment_path = os.path.join(save_directory, attachment.FileName)

                # Save the attachment
                attachment.SaveAsFile(attachment_path)
                print(f"Attachment saved: {attachment_path}")

# İçerideki kodu çalıştırmak için bu if bloğunu kullanabilirsiniz.
if __name__ == "__main__":
    download_attachment_in_outlook()
