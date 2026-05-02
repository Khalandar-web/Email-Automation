import pythoncom
import win32com.client
from datetime import date

def count_sent_today(account_email):
    """Count emails sent today from the specified account"""
    pythoncom.CoInitialize()
    try:
        outlook = win32com.client.Dispatch("Outlook.Application")
        namespace = outlook.GetNamespace("MAPI")
        account_object = get_account_object(outlook, account_email)
        if account_object is None:
            print(f"Account not found for: {account_email}")
            return 0
        root_folder = namespace.Folders(account_object.DisplayName)
        sent_folder = root_folder.Folders['Sent Items']
        count = 0
        today = date.today()
        messages = sent_folder.Items
        messages.Sort("[ReceivedTime]", True)
        for i in range(messages.Count):
            try:
                mail = messages[i]
                if mail.Class == 43 and mail.Sent:
                    sent_date = mail.SentOn.date()
                    if sent_date == today:
                        count += 1
                    else:
                        if sent_date < today:
                            break
            except Exception:
                continue
        return count
    finally:
        pythoncom.CoUninitialize()

def get_account_object(outlook, account_email):
    namespace = outlook.GetNamespace("MAPI")
    for account in namespace.Accounts:
        if account.SmtpAddress.lower() == account_email.lower():
            return account
    return None

def check_and_log_daily_quotas(email_list):
    daily_limit = 300
    print("Starting email sending process...")
    for email in email_list:
        sent_count = count_sent_today(email)
        remaining = daily_limit - sent_count
        print(f"{email} already sent {sent_count} emails today. Remaining quota: {remaining}")

if __name__ == "__main__":
    # Take comma-separated emails as input from user
    input_emails = input("Enter comma-separated Outlook email addresses: ")
    emails = [email.strip() for email in input_emails.split(",") if email.strip()]
    if not emails:
        print("No valid email addresses entered.")
    else:
        check_and_log_daily_quotas(emails)
