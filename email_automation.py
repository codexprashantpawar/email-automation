import pandas as pd
import smtplib
import time
import random
import json
import os
import threading
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from datetime import datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext


class EmailAutomationGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("Email Automation - Prashant Pawar")
        
        # Make window responsive - start with reasonable size
        screen_width = self.root.winfo_screenwidth()
        screen_height = self.root.winfo_screenheight()
        
        # Set window size to 80% of screen, but max 900x750
        window_width = min(int(screen_width * 0.8), 900)
        window_height = min(int(screen_height * 0.85), 750)
        
        # Center the window
        x = (screen_width - window_width) // 2
        y = (screen_height - window_height) // 2
        
        self.root.geometry(f"{window_width}x{window_height}+{x}+{y}")
        self.root.resizable(True, True)  # Allow resizing
        self.root.minsize(700, 600)  # Set minimum size
        
        # Variables
        self.excel_file = tk.StringVar()
        self.smtp_email = tk.StringVar()
        self.smtp_password = tk.StringVar()
        self.daily_limit = tk.IntVar(value=50)
        self.sent_log_file = "sent_emails_log.json"
        self.sent_emails = self.load_sent_log()
        self.is_sending = False
        
        self.create_widgets()
        
    def load_sent_log(self):
        """Load the log of previously sent emails"""
        if os.path.exists(self.sent_log_file):
            try:
                with open(self.sent_log_file, 'r') as f:
                    return json.load(f)
            except:
                return {}
        return {}
    
    def save_sent_log(self):
        """Save the log of sent emails"""
        with open(self.sent_log_file, 'w') as f:
            json.dump(self.sent_emails, f, indent=2)
    
    def create_widgets(self):
        """Create all GUI widgets"""
        
        # Title
        title_frame = tk.Frame(self.root, bg="#2c3e50", height=50)
        title_frame.pack(fill=tk.X)
        title_frame.pack_propagate(False)
        
        title_label = tk.Label(
            title_frame, 
            text="📧 Email Automation System", 
            font=("Arial", 16, "bold"),
            bg="#2c3e50",
            fg="white"
        )
        title_label.pack(pady=12)
        
        # Main container with scrollbar
        main_canvas = tk.Canvas(self.root)
        scrollbar = tk.Scrollbar(self.root, orient="vertical", command=main_canvas.yview)
        scrollable_frame = tk.Frame(main_canvas)
        
        scrollable_frame.bind(
            "<Configure>",
            lambda e: main_canvas.configure(scrollregion=main_canvas.bbox("all"))
        )
        
        main_canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        main_canvas.configure(yscrollcommand=scrollbar.set)
        
        # Pack scrollbar and canvas
        scrollbar.pack(side="right", fill="y")
        main_canvas.pack(side="left", fill="both", expand=True)
        
        # Content frame inside scrollable frame
        main_frame = tk.Frame(scrollable_frame, padx=15, pady=10)
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # Excel File Section
        excel_frame = tk.LabelFrame(main_frame, text="1. Select Excel File", font=("Arial", 9, "bold"), padx=8, pady=8)
        excel_frame.pack(fill=tk.X, pady=3)
        
        excel_entry = tk.Entry(excel_frame, textvariable=self.excel_file, state='readonly')
        excel_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=3)
        tk.Button(excel_frame, text="📁 Browse", command=self.browse_excel, bg="#3498db", fg="white", width=10).pack(side=tk.LEFT, padx=3)
        
        # Gmail Credentials Section
        gmail_frame = tk.LabelFrame(main_frame, text="2. Gmail Settings", font=("Arial", 9, "bold"), padx=8, pady=8)
        gmail_frame.pack(fill=tk.X, pady=3)
        
        # Gmail grid
        tk.Label(gmail_frame, text="Gmail Address:", font=("Arial", 8)).grid(row=0, column=0, sticky=tk.W, pady=3)
        tk.Entry(gmail_frame, textvariable=self.smtp_email, font=("Arial", 8)).grid(row=0, column=1, sticky=tk.EW, pady=3, padx=3)
        
        tk.Label(gmail_frame, text="App Password:", font=("Arial", 8)).grid(row=1, column=0, sticky=tk.W, pady=3)
        tk.Entry(gmail_frame, textvariable=self.smtp_password, show="*", font=("Arial", 8)).grid(row=1, column=1, sticky=tk.EW, pady=3, padx=3)
        
        gmail_frame.columnconfigure(1, weight=1)
        
        help_btn = tk.Button(
            gmail_frame, 
            text="❓ How to get App Password", 
            command=self.show_app_password_help,
            bg="#e67e22",
            fg="white",
            font=("Arial", 8)
        )
        help_btn.grid(row=2, column=1, sticky=tk.W, pady=3, padx=3)
        
        # Settings Section
        settings_frame = tk.LabelFrame(main_frame, text="3. Email Settings", font=("Arial", 9, "bold"), padx=8, pady=8)
        settings_frame.pack(fill=tk.X, pady=3)
        
        tk.Label(settings_frame, text="Daily Email Limit (5-100):", font=("Arial", 8)).pack(side=tk.LEFT, padx=3)
        tk.Spinbox(settings_frame, from_=5, to=100, textvariable=self.daily_limit, width=8, font=("Arial", 8)).pack(side=tk.LEFT)
        
        # Statistics Section
        stats_frame = tk.LabelFrame(main_frame, text="📊 Statistics", font=("Arial", 9, "bold"), padx=8, pady=8)
        stats_frame.pack(fill=tk.X, pady=3)
        
        self.stats_label = tk.Label(stats_frame, text="Ready to send emails...", justify=tk.LEFT, anchor=tk.W, font=("Arial", 8))
        self.stats_label.pack(fill=tk.X)
        
        self.update_statistics()
        
        # Progress Section
        progress_frame = tk.LabelFrame(main_frame, text="📝 Progress Log", font=("Arial", 9, "bold"), padx=8, pady=8)
        progress_frame.pack(fill=tk.BOTH, expand=True, pady=3)
        
        self.log_text = scrolledtext.ScrolledText(progress_frame, height=10, font=("Consolas", 8), wrap=tk.WORD)
        self.log_text.pack(fill=tk.BOTH, expand=True)
        
        # Control Buttons
        button_frame = tk.Frame(main_frame)
        button_frame.pack(fill=tk.X, pady=8)
        
        self.send_btn = tk.Button(
            button_frame, 
            text="🚀 Start Sending Emails", 
            command=self.start_sending,
            bg="#27ae60",
            fg="white",
            font=("Arial", 10, "bold"),
            height=2
        )
        self.send_btn.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=3)
        
        self.stop_btn = tk.Button(
            button_frame, 
            text="⏸ Stop", 
            command=self.stop_sending,
            bg="#e74c3c",
            fg="white",
            font=("Arial", 10, "bold"),
            height=2,
            state=tk.DISABLED
        )
        self.stop_btn.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=3)
        
        tk.Button(
            button_frame, 
            text="🗑 Clear Log", 
            command=self.clear_log,
            bg="#95a5a6",
            fg="white",
            font=("Arial", 10, "bold"),
            height=2
        ).pack(side=tk.LEFT, padx=3)
    
    def browse_excel(self):
        """Open file dialog to select Excel file"""
        filename = filedialog.askopenfilename(
            title="Select Excel File",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        if filename:
            self.excel_file.set(filename)
            self.log_message(f"✓ Selected file: {filename}")
            self.preview_excel(filename)
    
    def preview_excel(self, filename):
        """Preview Excel file data"""
        try:
            df = pd.read_excel(filename)
            self.log_message(f"✓ Found {len(df)} rows in Excel file")
            self.log_message(f"✓ Columns: {', '.join(df.columns.tolist())}")
            
            if 'Organization Name' not in df.columns or 'Email Address' not in df.columns:
                messagebox.showwarning(
                    "Column Warning",
                    "Excel file should have columns: 'Organization Name' and 'Email Address'"
                )
        except Exception as e:
            messagebox.showerror("Error", f"Could not read Excel file: {e}")
    
    def show_app_password_help(self):
        """Show help for creating Gmail App Password"""
        help_text = """How to Create Gmail App Password:

1. Go to: https://myaccount.google.com/apppasswords

2. Sign in to your Google Account

3. Under "Select app", choose "Mail"

4. Under "Select device", choose "Windows Computer"

5. Click "Generate"

6. Copy the 16-character password (it will look like: xxxx xxxx xxxx xxxx)

7. Paste it in the "App Password" field above

⚠️ IMPORTANT: Use App Password, NOT your regular Gmail password!

This is more secure and allows the app to send emails on your behalf."""
        
        messagebox.showinfo("Gmail App Password Help", help_text)
    
    def update_statistics(self):
        """Update statistics display"""
        today = datetime.now().strftime("%Y-%m-%d")
        emails_sent_today = sum(1 for log in self.sent_emails.values() if log.get('date') == today)
        total_sent = len(self.sent_emails)
        
        stats_text = f"""Today: {emails_sent_today} emails sent | Total: {total_sent} emails sent | Limit: {self.daily_limit.get()} per day"""
        self.stats_label.config(text=stats_text)
    
    def log_message(self, message):
        """Add message to log"""
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.log_text.insert(tk.END, f"[{timestamp}] {message}\n")
        self.log_text.see(tk.END)
        self.root.update()
    
    def clear_log(self):
        """Clear the log"""
        self.log_text.delete(1.0, tk.END)
    
    def validate_inputs(self):
        """Validate all inputs before sending"""
        if not self.excel_file.get():
            messagebox.showerror("Error", "Please select an Excel file!")
            return False
        
        if not os.path.exists(self.excel_file.get()):
            messagebox.showerror("Error", "Excel file not found!")
            return False
        
        if not self.smtp_email.get():
            messagebox.showerror("Error", "Please enter your Gmail address!")
            return False
        
        if not self.smtp_password.get():
            messagebox.showerror("Error", "Please enter your Gmail App Password!")
            return False
        
        if not self.smtp_email.get().endswith("@gmail.com"):
            messagebox.showerror("Error", "Please enter a valid Gmail address!")
            return False
        
        return True
    
    def create_email_content(self, org_name, notes=""):
        """Create personalized email content"""
        subject = f"Modern Website Design Services for {org_name}"
        
        body_html = f"""
        <html>
            <body style="font-family: Arial, sans-serif; line-height: 1.6; color: #333;">
                <p>Dear {org_name} team,</p>
                
                <p>I hope you are doing well.</p>
                
                <p>I recently visited {org_name}'s website and truly admire the important work you are doing. 
                I noticed the website could be enhanced with a modern, attractive, and user-friendly design, 
                especially on mobile devices.</p>
                
                <p>I am a web designer and can help you with:</p>
                <ul>
                    <li>Modern and professional website design</li>
                    <li>Fully responsive layouts (mobile, tablet, desktop)</li>
                    <li>Clean and user-friendly UI/UX</li>
                    <li>SEO-friendly structure</li>
                </ul>
                
                <p>I have completed websites for schools, colleges, and other organizations, and I can share 
                real design examples with you before starting. You will receive full project files, ready to 
                deploy on your domain.</p>
                
                <p><strong>Pricing:</strong> ₹1,000 – ₹10,000, depending on the website size and requirements.</p>
                
                <p><strong>Sample work:</strong></p>
                <ul>
                    <li>College Website: <a href="https://acs-sooty-beta.vercel.app/">https://acs-sooty-beta.vercel.app/</a></li>
                    <li>E-commerce Website: <a href="https://codexprashant.lovable.app/">https://codexprashant.lovable.app/</a></li>
                </ul>
        """
        
        if notes and str(notes).strip():
            body_html += f"""
                <p><em>Note: {notes}</em></p>
            """
        
        body_html += """
                <p>If this interests you, I would be happy to discuss your requirements and share custom design options.</p>
                
                <p>Thank you for your time, and I look forward to your response.</p>
                
                <p>Warm regards,<br>
                <strong>Prashant Pawar</strong><br>
                Web Designer<br>
                📱 7499598429<br>
                ✉️ <a href="mailto:aaryan100m@gmail.com">aaryan100m@gmail.com</a></p>
            </body>
        </html>
        """
        
        return subject, body_html
    
    def send_single_email(self, to_email, subject, body_html):
        """Send a single email"""
        try:
            msg = MIMEMultipart('alternative')
            msg['From'] = self.smtp_email.get()
            msg['To'] = to_email
            msg['Subject'] = subject
            
            html_part = MIMEText(body_html, 'html')
            msg.attach(html_part)
            
            with smtplib.SMTP('smtp.gmail.com', 587) as server:
                server.starttls()
                server.login(self.smtp_email.get(), self.smtp_password.get())
                server.send_message(msg)
            
            return True, "Success"
        except Exception as e:
            return False, str(e)
    
    def send_emails_thread(self):
        """Thread function to send emails"""
        try:
            # Load Excel data
            df = pd.read_excel(self.excel_file.get())
            
            if 'Notes' not in df.columns:
                df['Notes'] = ''
            
            df = df.dropna(subset=['Email Address'])
            
            today = datetime.now().strftime("%Y-%m-%d")
            emails_sent_today = sum(1 for log in self.sent_emails.values() if log.get('date') == today)
            
            if emails_sent_today >= self.daily_limit.get():
                self.log_message(f"⚠️ Daily limit reached ({self.daily_limit.get()} emails). Try again tomorrow.")
                messagebox.showwarning("Daily Limit", f"You've already sent {emails_sent_today} emails today.")
                return
            
            self.log_message("=" * 60)
            self.log_message("🚀 STARTING EMAIL CAMPAIGN")
            self.log_message("=" * 60)
            
            sent_count = 0
            failed_count = 0
            skipped_count = 0
            
            for idx, row in df.iterrows():
                if not self.is_sending:
                    self.log_message("\n⏸ Stopped by user")
                    break
                
                org_name = row['Organization Name']
                email = row['Email Address']
                notes = row.get('Notes', '')
                
                # Check if already sent
                if email in self.sent_emails:
                    self.log_message(f"⊘ Skipped: {org_name} ({email}) - Already sent")
                    skipped_count += 1
                    continue
                
                # Check daily limit
                if emails_sent_today + sent_count >= self.daily_limit.get():
                    self.log_message(f"\n⚠️ Daily limit of {self.daily_limit.get()} emails reached")
                    break
                
                # Create and send email
                subject, body_html = self.create_email_content(org_name, notes)
                
                self.log_message(f"\n📧 Sending to: {org_name} ({email})")
                success, message = self.send_single_email(email, subject, body_html)
                
                if success:
                    self.log_message(f"   ✓ Sent successfully")
                    sent_count += 1
                    
                    self.sent_emails[email] = {
                        'organization': org_name,
                        'date': today,
                        'timestamp': datetime.now().isoformat()
                    }
                    self.save_sent_log()
                    self.update_statistics()
                    
                    delay = random.randint(5, 15)
                    self.log_message(f"   ⏳ Waiting {delay} seconds...")
                    time.sleep(delay)
                else:
                    self.log_message(f"   ❌ Failed: {message}")
                    failed_count += 1
            
            # Summary
            self.log_message("\n" + "=" * 60)
            self.log_message("📊 CAMPAIGN SUMMARY")
            self.log_message("=" * 60)
            self.log_message(f"✓ Successfully sent: {sent_count}")
            self.log_message(f"❌ Failed: {failed_count}")
            self.log_message(f"⊘ Skipped: {skipped_count}")
            self.log_message(f"📊 Total processed: {sent_count + failed_count + skipped_count}")
            self.log_message("=" * 60)
            
            messagebox.showinfo("Complete", f"Campaign finished!\n\nSent: {sent_count}\nFailed: {failed_count}\nSkipped: {skipped_count}")
            
        except Exception as e:
            self.log_message(f"\n❌ Error: {e}")
            messagebox.showerror("Error", f"An error occurred: {e}")
        
        finally:
            self.is_sending = False
            self.send_btn.config(state=tk.NORMAL)
            self.stop_btn.config(state=tk.DISABLED)
    
    def start_sending(self):
        """Start sending emails"""
        if not self.validate_inputs():
            return
        
        confirm = messagebox.askyesno(
            "Confirm",
            f"Ready to send emails?\n\n"
            f"Excel file: {os.path.basename(self.excel_file.get())}\n"
            f"From: {self.smtp_email.get()}\n"
            f"Daily limit: {self.daily_limit.get()}\n\n"
            f"Continue?"
        )
        
        if not confirm:
            return
        
        self.is_sending = True
        self.send_btn.config(state=tk.DISABLED)
        self.stop_btn.config(state=tk.NORMAL)
        
        # Start sending in a separate thread
        thread = threading.Thread(target=self.send_emails_thread, daemon=True)
        thread.start()
    
    def stop_sending(self):
        """Stop sending emails"""
        self.is_sending = False
        self.send_btn.config(state=tk.NORMAL)
        self.stop_btn.config(state=tk.DISABLED)
        self.log_message("⏸ Stopping... (will finish current email)")


def main():
    root = tk.Tk()
    app = EmailAutomationGUI(root)
    root.mainloop()


if __name__ == "__main__":
    main()