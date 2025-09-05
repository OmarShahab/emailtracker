# Email Issue Tracker with Gemini AI

## Setup

1. Install dependencies:
   ```
   pip install pandas openpyxl google-generativeai python-dotenv
   ```

2. Create a `.env` file in this folder:
   ```
   IMAP_SERVER=imap.gmail.com
   EMAIL_USER=your_email@gmail.com
   APP_PASSWORD=your_app_password
   GEMINI_API_KEY=your_gemini_api_key
   ```

   - For Gmail, use an [App Password](https://support.google.com/accounts/answer/185833).
   - For Gemini, get your API key from [Google AI Studio](https://aistudio.google.com/app/apikey).

3. Run the script:
   ```
   python email_issue_tracker.py
   ```

## What it does

- Connects to your mailbox, fetches unread emails.
- Uses Gemini AI to summarize, categorize, and detect status.
- Tracks issues and threads in `issue_tracker.xlsx`.
- Prints logs for every email processed.

## Columns in Excel

- IssueID, Summary, Category, Status, From, Date, ThreadID, History

## Notes

- Only unread emails are processed.
- Threading is tracked via "In-Reply-To" and "Message-ID".
