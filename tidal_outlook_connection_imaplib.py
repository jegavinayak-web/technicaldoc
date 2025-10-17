import imaplib
import email
from email.header import decode_header
import logging

# Logging setup
logging.basicConfig(level=logging.INFO, format="%(asctime)s - %(levelname)s - %(message)s")

def connect_to_imap_server():
    """
    Connects to the IMAP server and logs in.
    Returns:
        IMAP4_SSL object: Connection to the IMAP server.
    """
    try:
        # IMAP server details
        imap_server = "outlook.office365.com"
        imap_port = 993  # Port for SSL/TLS
        email_user = "c.jegadish-ext@hpe.com"  # Replace with your email address
        email_password = "boa.tea.fab-14"  # Replace with your password or App Password

        # Connect to the server
        logging.info("Connecting to IMAP server...")
        mail = imaplib.IMAP4_SSL(imap_server, imap_port)

        # Login to the account
        mail.login(email_user, email_password)
        logging.info("Logged in to IMAP server.")
        return mail
    except Exception as e:
        logging.error(f"Error connecting to IMAP server: {e}")
        raise

def read_emails(mail, folder="INBOX", subject_filter=None):
    """
    Reads emails from the specified folder.

    Args:
        mail (IMAP4_SSL object): Connection to the IMAP server.
        folder (str): The folder to read emails from (default is 'INBOX').
        subject_filter (str): Filter emails by subject (optional).

    Returns:
        None
    """
    try:
        # Select the folder
        mail.select(folder)
        logging.info(f"Selected folder: {folder}")

        # Search for emails
        search_criteria = "ALL" if not subject_filter else f'SUBJECT "{subject_filter}"'
        status, messages = mail.search(None, search_criteria)

        if status != "OK" or not messages[0]:
            logging.info("No emails found.")
            return

        # Convert messages to a list of email IDs
        email_ids = messages[0].split()

        for email_id in email_ids:
            # Fetch the email
            status, msg_data = mail.fetch(email_id, "(RFC822)")
            if status != "OK":
                logging.warning(f"Failed to fetch email ID {email_id}.")
                continue

            # Parse the email
            for response_part in msg_data:
                if isinstance(response_part, tuple):
                    msg = email.message_from_bytes(response_part[1])

                    # Decode the subject
                    subject = decode_header(msg["Subject"])[0][0]
                    if isinstance(subject, bytes):
                        subject = subject.decode()

                    # Decode the sender
                    sender = msg.get("From")

                    logging.info(f"Subject: {subject}")
                    logging.info(f"From: {sender}")

                    # Check for attachments
                    if msg.is_multipart():
                        for part in msg.walk():
                            if part.get_content_disposition() == "attachment":
                                filename = part.get_filename()
                                if filename:
                                    logging.info(f"Attachment found: {filename}")
                    else:
                        logging.info("No attachments found.")
        logging.info("Finished reading emails.")
    except Exception as e:
        logging.error(f"Error reading emails: {e}")
        raise

def main():
    try:
        # Connect to IMAP server
        mail = connect_to_imap_server()

        # Read emails from the inbox
        read_emails(mail, folder="INBOX", subject_filter="Test Subject")

        # Logout from the server
        mail.logout()
        logging.info("Logged out from IMAP server.")
    except Exception as e:
        logging.error(f"Error: {e}")

if __name__ == "__main__":
    main()
