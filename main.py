
# HOW TO SET UP AND RUN THE APPLICATION:
# 1. Install Dependencies:
#    - Run: pip install -r requirements.txt
#
# 2. Gmail API Credentials:
#    - Create a new project in the Google Cloud Console (https://console.cloud.google.com/).
#    - Enable the Gmail API.
#    - Create OAuth 2.0 Client IDs for a "Desktop app".
#    - Download the JSON credential file for each Gmail account you want to use for sending.
#    - Place these JSON files in a folder named `credentials` in the same directory as this script.
#    - Rename each JSON file to match the email address it belongs to, e.g., `user1@gmail.com.json`.
#
# 3. OpenAI API Key:
#    - Create a file named `.env` in the project root.
#    - Add your OpenAI API key to this file like this: OPENAI_API_KEY="your_api_key_here"
#    - If you don't have a key, the application will use a mock generator.
#
# 4. ChromeDriver:
#    - Download and install ChromeDriver that matches your version of Google Chrome.
#    - Ensure the `chromedriver` executable is in your system's PATH.
#
# 5. Running the App:
#    - Run the script: python main.py
#    - The first time you run it, click "Capture Tokens". A browser window will open for each credential file.
#    - Log in to each Gmail account and grant the requested permissions.
#    - Once tokens are captured, they are stored in `tokens.json` and you won't need to log in again.
#    - Drag and drop your Excel file of recipients, fill in the details, and click "Start Sending".
#
# WARNING:
# Bulk emailing can violate Gmail's terms of service and anti-spam laws like CAN-SPAM/GDPR.
# Use this application responsibly and only send emails to recipients who have consented.

import os
import re
import time
import random
import base64
import json
import logging
import threading
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText

# GUI
import tkinter as tk
from tkinter import ttk, scrolledtext, messagebox
from tkinterdnd2 import DND_FILES, TkinterDnD

# Google API
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError

# Other Libraries
import pandas as pd
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager


import openai
from dotenv import load_dotenv

load_dotenv()

# --- Configuration ---
CREDENTIALS_DIR = 'credentials'
TOKEN_FILE = 'tokens.json'
LOG_FILE = 'send_log.txt'
SCOPES = ['https://www.googleapis.com/auth/gmail.send']

# --- Logging Setup ---
logging.basicConfig(filename=LOG_FILE, level=logging.INFO,
                    format='%(asctime)s - %(levelname)s - %(message)s')

# --- Core Classes ---

class TokenManager:
    """Handles OAuth 2.0 token capture, storage, and retrieval."""

    def __init__(self, credentials_dir=CREDENTIALS_DIR, token_file=TOKEN_FILE):
        self.credentials_dir = credentials_dir
        self.token_file = token_file
        self.tokens = self.load_tokens()
        os.makedirs(self.credentials_dir, exist_ok=True)

    def load_tokens(self):
        """Loads stored tokens from the token file."""
        if os.path.exists(self.token_file):
            with open(self.token_file, 'r') as f:
                return json.load(f)
        return {}

    def save_tokens(self):
        """Saves current tokens to the token file."""
        with open(self.token_file, 'w') as f:
            json.dump(self.tokens, f)

    def capture_tokens_sequentially(self, status_callback):
        """
        Automates the OAuth 2.0 flow for each credential file using Selenium.
        This process runs sequentially and blocks until all tokens are captured.
        """
        credential_files = [f for f in os.listdir(self.credentials_dir) if f.endswith('.json')]
        if not credential_files:
            status_callback("Error: No JSON credential files found in 'credentials' folder.")
            return

        all_tokens = {}
        try:
            options = webdriver.ChromeOptions()
            options.add_argument("--incognito")
            service = Service(ChromeDriverManager().install())
            driver = webdriver.Chrome(service=service, options=options)

            for filename in credential_files:
                user_email = os.path.splitext(filename)[0]
                status_callback(f"Capturing token for {user_email}...")
                
                creds_path = os.path.join(self.credentials_dir, filename)
                flow = InstalledAppFlow.from_client_secrets_file(creds_path, SCOPES)
                flow.redirect_uri = 'http://localhost:8080/'
                auth_url, _ = flow.authorization_url(prompt='consent')

                driver.get(auth_url)

                # The user must now manually log in. We wait for the redirect.
                WebDriverWait(driver, 300).until(
                    EC.url_contains('localhost')
                )
                redirect_url = driver.current_url
                
                flow.fetch_token(authorization_response=redirect_url)
                
                creds = flow.credentials
                all_tokens[user_email] = {
                    'token': creds.token,
                    'refresh_token': creds.refresh_token,
                    'token_uri': creds.token_uri,
                    'client_id': creds.client_id,
                    'client_secret': creds.client_secret,
                    'scopes': creds.scopes
                }
                status_callback(f"Successfully captured token for {user_email}.")
            
            self.tokens = all_tokens
            self.save_tokens()
            status_callback("All tokens captured and saved successfully.")

        except Exception as e:
            error_msg = f"An error occurred during token capture: {e}"
            logging.error(error_msg)
            status_callback(error_msg)
        finally:
            if 'driver' in locals() and driver:
                driver.quit()


    def get_service(self, user_email):
        """Builds and returns a Gmail service object for a given user."""
        if user_email not in self.tokens:
            raise ValueError(f"No token found for {user_email}. Please capture tokens first.")

        token_info = self.tokens[user_email]
        creds = Credentials.from_authorized_user_info(token_info, SCOPES)

        if creds.expired and creds.refresh_token:
            try:
                creds.refresh(Request())
                self.tokens[user_email] = json.loads(creds.to_json())
                self.save_tokens()
            except Exception as e:
                logging.error(f"Failed to refresh token for {user_email}: {e}")
                raise

        return build('gmail', 'v1', credentials=creds)

class EmailContentGenerator:
    """Generates dynamic HTML email content using OpenAI or a mock function."""

    def __init__(self):
        self.api_key = os.getenv("OPENAI_API_KEY")
        if self.api_key:
            openai.api_key = self.api_key

    def _mock_generate(self, prompt, recipient_email):
        """A mock generator for when OpenAI API is not available."""
        personalized_greeting = f"Hello {recipient_email.split('@')[0]},"
        promo_body = "This is a promotional email for our amazing new crypto trading platform. Join now for exclusive benefits!"
        if "promotional" in prompt:
             return f"""
            <html>
            <body style="font-family: Arial, sans-serif; line-height: 1.6;">
                <h2>Crypto Trading Platform Promotion</h2>
                <p>{personalized_greeting}</p>
                <p>{promo_body}</p>
                <p>We noticed you're interested in innovative financial technologies, and we believe our platform is the perfect fit for you.</p>
                <p>Best regards,<br>The Marketing Team</p>
                <br>
                <p style="font-size: 10px; color: #777;">To unsubscribe, please <a href="http://example.com/unsubscribe">click here</a>.</p>
            </body>
            </html>
            """
        return f"<html><body><p>{prompt} for {recipient_email}</p></body></html>"


    def generate_html(self, prompt, recipient_email):
        """Generates HTML content, using OpenAI if available, otherwise mocks it."""
        full_prompt = f"{prompt}. Personalize it for the recipient with email '{recipient_email}'. The output should be clean, mobile-responsive HTML content. Include an unsubscribe link. Avoid spammy words."

        if not self.api_key:
            return self._mock_generate(prompt, recipient_email)

        try:
            response = openai.ChatCompletion.create(
                model="gpt-3.5-turbo",
                messages=[
                    {"role": "system", "content": "You are an expert email marketer who writes clean, mobile-responsive HTML emails that avoid spam filters."},
                    {"role": "user", "content": full_prompt}
                ]
            )
            return response.choices[0].message['content']
        except Exception as e:
            logging.error(f"OpenAI API call failed: {e}. Falling back to mock generator.")
            return self._mock_generate(prompt, recipient_email)


class EmailSender:
    """Handles the process of sending emails in bulk."""

    def __init__(self, token_manager, content_generator, status_callback, progress_callback):
        self.token_manager = token_manager
        self.content_generator = content_generator
        self.status_callback = status_callback
        self.progress_callback = progress_callback

    def _create_message(self, sender, to, subject, html_content):
        """Creates an email message object."""
        message = MIMEMultipart('alternative')
        message['to'] = to
        message['from'] = sender
        message['subject'] = subject
        message.attach(MIMEText(html_content, 'html'))
        return {'raw': base64.urlsafe_b64encode(message.as_bytes()).decode()}

    def _is_valid_email(self, email):
        """Basic regex check for email validation."""
        return re.match(r"[^@]+@[^@]+\.[^@]+", email)

    def send_bulk_emails(self, recipients, subject, prompt, sender_accounts):
        """Manages the bulk email sending campaign."""
        if not sender_accounts:
            self.status_callback("Error: No sender accounts selected or available.")
            return
            
        total_recipients = len(recipients)
        sent_count = 0
        
        for i, recipient_email in enumerate(recipients):
            if not self._is_valid_email(recipient_email):
                log_msg = f"Skipping invalid email: {recipient_email}"
                logging.warning(log_msg)
                self.status_callback(log_msg)
                continue

            try:
                # Rotate sender account
                sender_email = sender_accounts[i % len(sender_accounts)]
                self.status_callback(f"Sending to {recipient_email} from {sender_email}...")
                
                service = self.token_manager.get_service(sender_email)
                
                # Generate unique content
                html_content = self.content_generator.generate_html(prompt, recipient_email)
                
                # Create and send message
                message = self._create_message(sender_email, recipient_email, subject, html_content)
                sent_message = service.users().messages().send(userId='me', body=message).execute()
                
                sent_count += 1
                log_msg = f"Successfully sent email to {recipient_email} from {sender_email}. Message ID: {sent_message['id']}"
                logging.info(log_msg)
                self.status_callback(log_msg)

                # Update progress bar
                progress = int((i + 1) / total_recipients * 100)
                self.progress_callback(progress)

                # Add a random delay
                time.sleep(random.uniform(1, 5))

            except HttpError as error:
                log_msg = f"An HTTP error occurred sending to {recipient_email}: {error}"
                logging.error(log_msg)
                self.status_callback(log_msg)
            except Exception as e:
                log_msg = f"A general error occurred sending to {recipient_email}: {e}"
                logging.error(log_msg)
                self.status_callback(log_msg)
        
        self.status_callback(f"Finished sending. Total sent: {sent_count}/{total_recipients}.")
        self.progress_callback(100)


class App(TkinterDnD.Tk):
    """The main GUI for the application."""

    def __init__(self):
        super().__init__()
        self.title("Bulk Email Sender")
        self.geometry("800x700")

        self.token_manager = TokenManager()
        self.content_generator = EmailContentGenerator()
        self.recipients = []
        self.excel_path = ""

        self._setup_widgets()
        self._load_sender_accounts()

    def _setup_widgets(self):
        main_frame = ttk.Frame(self, padding="10")
        main_frame.pack(fill=tk.BOTH, expand=True)

        # --- File Drop Section ---
        drop_frame = ttk.LabelFrame(main_frame, text="1. Drop Excel File Here")
        drop_frame.pack(fill=tk.X, padx=5, pady=5)
        self.drop_target_label = ttk.Label(drop_frame, text="Drag and drop your .xlsx file here", padding=20)
        self.drop_target_label.pack(fill=tk.X)
        self.drop_target_label.drop_target_register(DND_FILES)
        self.drop_target_label.dnd_bind('<<Drop>>', self._on_drop)

        # --- Recipient Column Section ---
        col_frame = ttk.Frame(main_frame)
        col_frame.pack(fill=tk.X, padx=15, pady=5)
        ttk.Label(col_frame, text="Recipient Email Column Index:").pack(side=tk.LEFT)
        self.col_entry = ttk.Entry(col_frame, width=10)
        self.col_entry.insert(0, "1")
        self.col_entry.pack(side=tk.LEFT, padx=5)

        # --- Sender & Token Section ---
        sender_frame = ttk.LabelFrame(main_frame, text="2. Sender Accounts")
        sender_frame.pack(fill=tk.X, padx=5, pady=5)
        
        self.sender_listbox = tk.Listbox(sender_frame, selectmode=tk.MULTIPLE, height=4)
        self.sender_listbox.pack(fill=tk.X, expand=True, padx=5, pady=5)
        
        self.capture_tokens_btn = ttk.Button(sender_frame, text="Capture/Refresh Tokens", command=self._capture_tokens)
        self.capture_tokens_btn.pack(pady=5)
        
        # --- Email Content Section ---
        content_frame = ttk.LabelFrame(main_frame, text="3. Email Content")
        content_frame.pack(fill=tk.X, padx=5, pady=5)
        
        ttk.Label(content_frame, text="Subject:").pack(anchor=tk.W, padx=5)
        self.subject_entry = ttk.Entry(content_frame)
        self.subject_entry.pack(fill=tk.X, padx=5, pady=2)
        
        ttk.Label(content_frame, text="ChatGPT-style Prompt:").pack(anchor=tk.W, padx=5, pady=(10, 0))
        self.prompt_text = scrolledtext.ScrolledText(content_frame, height=6, wrap=tk.WORD)
        self.prompt_text.insert(tk.END, "Write a promotional email for a new crypto trading platform, personalized with the recipient’s email.")
        self.prompt_text.pack(fill=tk.X, expand=True, padx=5, pady=2)
        
        # --- Action Section ---
        action_frame = ttk.LabelFrame(main_frame, text="4. Start Sending")
        action_frame.pack(fill=tk.X, padx=5, pady=10)
        
        self.start_btn = ttk.Button(action_frame, text="Start Sending", command=self._start_sending_thread)
        self.start_btn.pack(pady=10)
        
        self.progress_bar = ttk.Progressbar(action_frame, orient=tk.HORIZONTAL, length=100, mode='determinate')
        self.progress_bar.pack(fill=tk.X, padx=10, pady=5)
        
        # --- Status & Log Section ---
        status_frame = ttk.LabelFrame(main_frame, text="Status Log")
        status_frame.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        self.status_text = scrolledtext.ScrolledText(status_frame, state='disabled', height=10, wrap=tk.WORD)
        self.status_text.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)

    def _on_drop(self, event):
        filepath = event.data.strip('{}')
        if filepath.endswith('.xlsx'):
            self.excel_path = filepath
            self.drop_target_label.config(text=f"Loaded: {os.path.basename(filepath)}")
            self._update_status(f"Excel file loaded: {self.excel_path}")
        else:
            messagebox.showerror("Error", "Please drop a valid .xlsx file.")

    def _load_sender_accounts(self):
        self.sender_listbox.delete(0, tk.END)
        sender_emails = self.token_manager.tokens.keys()
        if sender_emails:
            for email in sender_emails:
                self.sender_listbox.insert(tk.END, email)
            self.sender_listbox.select_set(0) # Select first by default
        else:
            self.sender_listbox.insert(tk.END, "No tokens found. Please capture tokens.")


    def _update_status(self, message):
        self.status_text.config(state='normal')
        self.status_text.insert(tk.END, message + '\n')
        self.status_text.see(tk.END)
        self.status_text.config(state='disabled')
        self.update_idletasks()
        
    def _update_progress(self, value):
        self.progress_bar['value'] = value
        self.update_idletasks()

    def _capture_tokens(self):
        self._update_status("Starting token capture process... This may take a while.")
        self.capture_tokens_btn.config(state=tk.DISABLED)
        # Run in a thread to not freeze the GUI
        thread = threading.Thread(target=self._run_token_capture)
        thread.daemon = True
        thread.start()

    def _run_token_capture(self):
        self.token_manager.capture_tokens_sequentially(self._update_status)
        self._load_sender_accounts() # Refresh the listbox
        self.capture_tokens_btn.config(state=tk.NORMAL)


    def _start_sending_thread(self):
        # Validate inputs before starting the thread
        if not self.excel_path:
            messagebox.showerror("Error", "Please drop an Excel file first.")
            return

        try:
            col_index = int(self.col_entry.get()) - 1
            if col_index < 0: raise ValueError
        except ValueError:
            messagebox.showerror("Error", "Please enter a valid column number (e.g., 1 for A).")
            return

        subject = self.subject_entry.get()
        prompt = self.prompt_text.get("1.0", tk.END).strip()
        selected_indices = self.sender_listbox.curselection()
        
        if not subject or not prompt:
            messagebox.showerror("Error", "Subject and Prompt cannot be empty.")
            return

        if not selected_indices:
            messagebox.showerror("Error", "Please select at least one sender account.")
            return
            
        selected_senders = [self.sender_listbox.get(i) for i in selected_indices]
        
        try:
            df = pd.read_excel(self.excel_path)
            recipients = df.iloc[:, col_index].dropna().astype(str).tolist()
            self._update_status(f"Loaded {len(recipients)} recipients.")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to read Excel file: {e}")
            return
            
        self.start_btn.config(state=tk.DISABLED)
        self.progress_bar['value'] = 0
        
        # Start the sending process in a new thread
        email_sender = EmailSender(self.token_manager, self.content_generator, self._update_status, self._update_progress)
        thread = threading.Thread(target=email_sender.send_bulk_emails, args=(recipients, subject, prompt, selected_senders))
        thread.daemon = True
        thread.start()
        
        # Periodically check if the thread is alive to re-enable the button
        self.after(100, self._check_thread, thread)

    def _check_thread(self, thread):
        if thread.is_alive():
            self.after(100, self._check_thread, thread)
        else:
            self.start_btn.config(state=tk.NORMAL)

if __name__ == "__main__":
    app = App()
    app.mainloop()
