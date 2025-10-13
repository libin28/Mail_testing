import logging
import threading
import time
from datetime import datetime, timedelta
from apscheduler.schedulers.background import BackgroundScheduler
from apscheduler.triggers.date import DateTrigger
from apscheduler.events import EVENT_JOB_EXECUTED, EVENT_JOB_ERROR, EVENT_JOB_MISSED
import pandas as pd
import smtplib
import ssl
from email.mime.text import MIMEText
import json
import os

# Setup logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler('scheduler.log'),
        logging.StreamHandler()
    ]
)

logger = logging.getLogger(__name__)

class EmailScheduler:
    _instance = None
    _lock = threading.Lock()
    
    def __new__(cls):
        """Singleton pattern to ensure only one scheduler instance"""
        if cls._instance is None:
            with cls._lock:
                if cls._instance is None:
                    cls._instance = super(EmailScheduler, cls).__new__(cls)
                    cls._instance._initialized = False
        return cls._instance
    
    def __init__(self):
        if self._initialized:
            return
        
        # Detect deployment environment and configure timezone accordingly
        import pytz
        import os
        
        # Check if running in Streamlit Cloud or local environment
        is_streamlit_cloud = (
            os.getenv('STREAMLIT_SHARING_MODE') or 
            os.getenv('STREAMLIT_CLOUD') or
            'streamlit.app' in os.getenv('HOSTNAME', '') or
            os.path.exists('/app')  # Common Streamlit Cloud indicator
        )
        
        if is_streamlit_cloud:
            # For Streamlit Cloud, use UTC and handle timezone conversion in scheduling
            scheduler_tz = 'UTC'
            logger.info("Detected Streamlit Cloud deployment - using UTC timezone")
        else:
            # For local deployment, use local timezone
            scheduler_tz = 'Asia/Kolkata'
            logger.info("Detected local deployment - using Asia/Kolkata timezone")
        
        self.deployment_timezone = scheduler_tz
        self.is_cloud_deployment = is_streamlit_cloud
        
        self.scheduler = BackgroundScheduler(
            timezone=scheduler_tz,
            job_defaults={
                'coalesce': True,  # Enable coalescing to avoid duplicate executions
                'max_instances': 1,  # Only one instance per job
                'misfire_grace_time': 300,  # 5 minutes grace period (reduced for cloud)
                'replace_existing': True
            }
        )
        
        # Add event listeners
        self.scheduler.add_listener(self._job_executed, EVENT_JOB_EXECUTED)
        self.scheduler.add_listener(self._job_error, EVENT_JOB_ERROR)
        self.scheduler.add_listener(self._job_missed, EVENT_JOB_MISSED)
        
        self.scheduler.start()
        self._initialized = True
        logger.info("EmailScheduler initialized and started")
    
    def _job_executed(self, event):
        """Handle successful job execution"""
        logger.info(f"Job {event.job_id} executed successfully at {datetime.now()}")
    
    def _job_error(self, event):
        """Handle job execution errors"""
        logger.error(f"Job {event.job_id} failed: {event.exception}")
    
    def _job_missed(self, event):
        """Handle missed job executions"""
        logger.warning(f"Job {event.job_id} missed execution time")
    
    def load_email_config(self):
        """Load email configuration from admin management or fallback to old config"""
        try:
            # Try to import and use the new email account system
            import sys
            import base64
            sys.path.append('.')
            from auth import get_default_email_account

            default_account = get_default_email_account()
            if default_account:
                # The password from admin management is base64 encoded, decode it
                password = default_account['password']
                try:
                    # Check if it looks like base64 (no spaces, proper length)
                    if ' ' not in password and len(password) % 4 == 0:
                        decoded_password = base64.b64decode(password).decode('utf-8')
                        password = decoded_password
                        logger.debug("Successfully decoded base64 password")
                    else:
                        logger.debug("Password doesn't appear to be base64, using as-is")
                except Exception as e:
                    logger.warning(f"Failed to decode password: {e}, using as-is")
                    # If decoding fails, use the password as-is

                logger.info(f"Loaded email config from admin management: {default_account['email']}")
                return {
                    'sender_email': default_account['email'],
                    'app_password': password
                }
        except Exception as e:
            logger.warning(f"Could not load from admin management: {e}")

        # Fallback to old config system
        config_file = "email_config.json"
        if os.path.exists(config_file):
            with open(config_file, 'r') as f:
                config = json.load(f)
                logger.info(f"Loaded email config from file: {config.get('sender_email', 'N/A')}")
                return config

        logger.error("No email configuration found")
        return {}
    
    def load_reminders(self):
        """Load reminders from Excel file"""
        excel_file = "payment_reminders.xlsx"
        try:
            if os.path.exists(excel_file):
                return pd.read_excel(excel_file, sheet_name="Reminders")
            return pd.DataFrame()
        except Exception as e:
            logger.error(f"Error loading reminders: {e}")
            return pd.DataFrame()
    
    def save_reminders(self, df):
        """Save reminders to Excel file"""
        excel_file = "payment_reminders.xlsx"
        try:
            with pd.ExcelWriter(excel_file, engine='openpyxl') as writer:
                df.to_excel(writer, sheet_name="Reminders", index=False)
            return True
        except Exception as e:
            logger.error(f"Error saving reminders: {e}")
            return False
    
    def send_email(self, recipient, subject, body, sender_email, app_password, retry_count=3):
        """Enhanced email sending with retry logic and better error handling"""
        
        for attempt in range(retry_count):
            try:
                logger.info(f"Attempting to send email to {recipient} from {sender_email} (Attempt {attempt + 1}/{retry_count})")

                msg = MIMEText(body, 'plain', 'utf-8')
                msg['Subject'] = subject
                msg['From'] = sender_email
                msg['To'] = recipient

                # Try multiple SMTP configurations for better compatibility
                smtp_configs = [
                    {'host': 'smtp.gmail.com', 'port': 587, 'use_tls': True, 'timeout': 30},
                    {'host': 'smtp.gmail.com', 'port': 465, 'use_ssl': True, 'timeout': 30}
                ]

                for config in smtp_configs:
                    try:
                        logger.debug(f"Trying SMTP {config['host']}:{config['port']} ({'TLS' if config.get('use_tls') else 'SSL'})")

                        if config.get('use_ssl'):
                            # SSL connection
                            context = ssl.create_default_context()
                            server = smtplib.SMTP_SSL(config['host'], config['port'], context=context, timeout=config.get('timeout', 30))
                        else:
                            # TLS connection
                            server = smtplib.SMTP(config['host'], config['port'], timeout=config.get('timeout', 30))
                            if config.get('use_tls'):
                                server.starttls()

                        # Login and send
                        server.login(sender_email, app_password)
                        server.sendmail(sender_email, recipient, msg.as_string())
                        server.quit()

                        logger.info(f"Email sent successfully to {recipient} via {config['host']}:{config['port']}")

                        # Update email usage statistics if using admin management
                        try:
                            import sys
                            sys.path.append('.')
                            from auth import load_email_accounts, save_email_accounts
                            accounts = load_email_accounts()
                            if sender_email in accounts:
                                accounts[sender_email]["total_sent"] = accounts[sender_email].get("total_sent", 0) + 1
                                accounts[sender_email]["last_used"] = datetime.now().isoformat()
                                save_email_accounts(accounts)
                                logger.info(f"Updated email statistics for {sender_email}")
                        except Exception as stats_error:
                            logger.warning(f"Could not update email statistics: {stats_error}")

                        return True

                    except Exception as e:
                        logger.warning(f"Failed to send via {config['host']}:{config['port']}: {e}")
                        try:
                            server.quit()
                        except:
                            pass
                        continue

                logger.warning(f"All SMTP configurations failed for attempt {attempt + 1}")
                if attempt < retry_count - 1:
                    time.sleep(2 ** attempt)  # Exponential backoff

            except Exception as e:
                logger.error(f"Error in attempt {attempt + 1} sending email to {recipient}: {e}")
                if attempt < retry_count - 1:
                    time.sleep(2 ** attempt)  # Exponential backoff

        logger.error(f"All {retry_count} attempts failed to send email to {recipient}")
        return False
    
    def send_reminder_email(self, reminder_id):
        """Send a specific reminder email with enhanced error handling"""
        logger.info(f"Executing scheduled reminder: {reminder_id}")
        
        max_retries = 3
        for retry in range(max_retries):
            try:
                # Load current data
                config = self.load_email_config()
                df = self.load_reminders()
                
                if not config.get('sender_email') or not config.get('app_password'):
                    logger.error("Email configuration not set")
                    return False
                
                if df.empty:
                    logger.error("No reminders found")
                    return False
                
                # Find the specific reminder
                reminder_row = df[df['ID'] == reminder_id]
                if reminder_row.empty:
                    logger.error(f"Reminder {reminder_id} not found")
                    return False
                
                row = reminder_row.iloc[0]
                
                # Check if reminder is still active
                if row.get('Status', 'Active') != 'Active':
                    logger.info(f"Reminder {reminder_id} is inactive, skipping")
                    return False
        
                # Send email with proper error handling and field name fallback
                try:
                    # Safely get header name with fallback for old data
                    header_name = row.get('Header Name', row.get('Agreement Name', 'Reminder'))

                    subject = f"Reminder - {header_name}"
                    body = f"Dear {row['Name']},\n\n{row['Message']}\n\nRegards,\nAccounts Team"

                    logger.info(f"Attempting to send email to {row['Email']} from {config['sender_email']}")

                    success = self.send_email(
                        row['Email'],
                        subject,
                        body,
                        config['sender_email'],
                        config['app_password']
                    )

                    if success:
                        # Update last sent timestamp
                        df.loc[df['ID'] == reminder_id, 'Last Sent'] = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                        self.save_reminders(df)
                        logger.info(f"Reminder {reminder_id} sent successfully to {row['Email']}")
                        return True
                    else:
                        logger.warning(f"Failed to send reminder {reminder_id} to {row['Email']} on attempt {retry + 1}")
                        if retry < max_retries - 1:
                            time.sleep(5 * (retry + 1))  # Increasing delay between retries
                            continue
                        else:
                            logger.error(f"All {max_retries} attempts failed for reminder {reminder_id}")
                            return False

                except Exception as e:
                    logger.error(f"Error processing reminder {reminder_id} on attempt {retry + 1}: {str(e)}")
                    if retry < max_retries - 1:
                        time.sleep(5 * (retry + 1))
                        continue
                    else:
                        return False

            except Exception as outer_e:
                logger.error(f"Critical error in send_reminder_email for {reminder_id}: {str(outer_e)}")
                if retry < max_retries - 1:
                    time.sleep(5 * (retry + 1))
                    continue
                else:
                    return False
        
        return False
    
    def schedule_reminder(self, reminder_id, due_date, due_time):
        """Schedule a reminder email with cloud deployment timezone handling"""
        try:
            import pytz
            
            # Parse the due date and time
            if isinstance(due_date, str):
                due_date = datetime.strptime(due_date, '%Y-%m-%d').date()
            
            if isinstance(due_time, str):
                due_time = datetime.strptime(due_time, '%H:%M').time()
            
            # Combine date and time in user's timezone (Asia/Kolkata)
            user_tz = pytz.timezone('Asia/Kolkata')
            scheduled_datetime = datetime.combine(due_date, due_time)
            
            # Handle timezone conversion based on deployment environment
            if self.is_cloud_deployment:
                # For cloud deployment: convert from IST to UTC
                scheduled_datetime_ist = user_tz.localize(scheduled_datetime)
                scheduled_datetime_utc = scheduled_datetime_ist.astimezone(pytz.UTC)
                scheduled_datetime = scheduled_datetime_utc.replace(tzinfo=None)  # Remove timezone for scheduler
                
                logger.info(f"Cloud deployment: Converting {scheduled_datetime_ist} IST to {scheduled_datetime} UTC")
            else:
                # For local deployment: use as-is (assuming local timezone)
                logger.info(f"Local deployment: Using {scheduled_datetime} as local time")
            
            # Check if the scheduled time is in the future (with some buffer)
            now = datetime.utcnow() if self.is_cloud_deployment else datetime.now()
            if scheduled_datetime <= now:
                logger.warning(f"Scheduled time {scheduled_datetime} is in the past for reminder {reminder_id}")
                return False
            
            # Check if it's too far in the future (more than 1 year)
            if (scheduled_datetime - now).days > 365:
                logger.warning(f"Scheduled time {scheduled_datetime} is too far in the future for reminder {reminder_id}")
                return False
            
            # Create job ID
            job_id = f"reminder_{reminder_id}"
            
            # Remove existing job if it exists
            try:
                existing_job = self.scheduler.get_job(job_id)
                if existing_job:
                    self.scheduler.remove_job(job_id)
                    logger.info(f"Removed existing job {job_id}")
            except:
                pass  # Job doesn't exist, which is fine
            
            # Schedule the job with additional configuration
            job = self.scheduler.add_job(
                func=self.send_reminder_email,
                trigger=DateTrigger(run_date=scheduled_datetime),
                args=[reminder_id],
                id=job_id,
                name=f"Email reminder for {reminder_id}",
                replace_existing=True,
                max_instances=1,
                coalesce=True
            )
            
            logger.info(f"Scheduled reminder {reminder_id} for {scheduled_datetime} (Job ID: {job_id})")
            
            # Save job info for recovery (optional enhancement)
            self._save_job_info(job_id, reminder_id, scheduled_datetime)
            
            return True
            
        except Exception as e:
            logger.error(f"Error scheduling reminder {reminder_id}: {e}")
            return False
    
    def _save_job_info(self, job_id, reminder_id, scheduled_time):
        """Save job information for recovery after restart"""
        try:
            jobs_file = "scheduled_jobs.json"
            jobs_info = {}
            
            if os.path.exists(jobs_file):
                with open(jobs_file, 'r') as f:
                    jobs_info = json.load(f)
            
            jobs_info[job_id] = {
                'reminder_id': reminder_id,
                'scheduled_time': scheduled_time.isoformat(),
                'created_at': datetime.now().isoformat()
            }
            
            with open(jobs_file, 'w') as f:
                json.dump(jobs_info, f, indent=2)
                
        except Exception as e:
            logger.warning(f"Could not save job info: {e}")
    
    def cancel_reminder(self, reminder_id):
        """Cancel a scheduled reminder"""
        job_id = f"reminder_{reminder_id}"
        try:
            self.scheduler.remove_job(job_id)
            logger.info(f"Cancelled reminder {reminder_id}")
            return True
        except Exception as e:
            logger.warning(f"Could not cancel reminder {reminder_id}: {e}")
            return False
    
    def get_scheduled_jobs(self):
        """Get list of scheduled jobs"""
        jobs = []
        for job in self.scheduler.get_jobs():
            jobs.append({
                'id': job.id,
                'name': job.name,
                'next_run': job.next_run_time,
                'trigger': str(job.trigger)
            })
        return jobs
    
    def reschedule_all_active_reminders(self):
        """Reschedule all active reminders (useful after app restart)"""
        logger.info("Rescheduling all active reminders...")
        
        df = self.load_reminders()
        if df.empty:
            logger.info("No reminders to reschedule")
            return
        
        scheduled_count = 0
        failed_count = 0
        
        for _, row in df.iterrows():
            if row.get('Status', 'Active') == 'Active':
                try:
                    due_date = pd.to_datetime(row['Due Date']).date()
                    due_time = row.get('Due Time', '09:00')
                    
                    # Check if reminder is in the future using appropriate timezone
                    import pytz
                    user_tz = pytz.timezone('Asia/Kolkata')
                    scheduled_datetime = datetime.combine(due_date, datetime.strptime(due_time, '%H:%M').time())
                    
                    if self.is_cloud_deployment:
                        # For cloud: check against current IST time
                        now_utc = datetime.utcnow()
                        now_ist = pytz.utc.localize(now_utc).astimezone(user_tz).replace(tzinfo=None)
                        is_future = scheduled_datetime > now_ist
                        logger.debug(f"Cloud check: {scheduled_datetime} IST vs {now_ist} IST = {is_future}")
                    else:
                        # For local: check against local time
                        is_future = scheduled_datetime > datetime.now()
                        logger.debug(f"Local check: {scheduled_datetime} vs {datetime.now()} = {is_future}")
                    
                    if is_future:
                        if self.schedule_reminder(row['ID'], due_date, due_time):
                            scheduled_count += 1
                        else:
                            failed_count += 1
                            logger.warning(f"Failed to reschedule reminder {row['ID']}")
                    else:
                        logger.debug(f"Skipping past reminder {row['ID']} scheduled for {scheduled_datetime}")
                except Exception as e:
                    failed_count += 1
                    logger.error(f"Error rescheduling reminder {row.get('ID', 'unknown')}: {e}")
        
        logger.info(f"Rescheduled {scheduled_count} active reminders, {failed_count} failed")
        
        # Perform health check
        self.health_check()
    
    def health_check(self):
        """Perform a health check of the scheduler system"""
        try:
            logger.info("Performing scheduler health check...")
            
            # Check if scheduler is running
            if not self.scheduler.running:
                logger.error("Scheduler is not running!")
                return False
            
            # Check email configuration
            config = self.load_email_config()
            if not config.get('sender_email') or not config.get('app_password'):
                logger.error("Email configuration is incomplete!")
                return False
            
            # Check job count
            jobs = self.get_scheduled_jobs()
            logger.info(f"Health check: {len(jobs)} jobs scheduled, scheduler running: {self.scheduler.running}")
            
            # Validate each job
            valid_jobs = 0
            now = datetime.now()
            for job in jobs:
                next_run = job.get('next_run')
                if next_run:
                    # Handle timezone-aware datetime comparison
                    if hasattr(next_run, 'tzinfo') and next_run.tzinfo is not None:
                        # Convert to naive datetime for comparison
                        next_run = next_run.replace(tzinfo=None)
                    
                    if next_run > now:
                        valid_jobs += 1
            
            logger.info(f"Health check: {valid_jobs} valid future jobs")
            return True
            
        except Exception as e:
            logger.error(f"Health check failed: {e}")
            return False
    
    def shutdown(self):
        """Shutdown the scheduler"""
        if hasattr(self, 'scheduler') and self.scheduler.running:
            self.scheduler.shutdown()
            logger.info("Scheduler shutdown")

# Global scheduler instance
email_scheduler = EmailScheduler()

def get_scheduler():
    """Get the global scheduler instance"""
    return email_scheduler

def schedule_reminder(reminder_id, due_date, due_time):
    """Convenience function to schedule a reminder"""
    return email_scheduler.schedule_reminder(reminder_id, due_date, due_time)

def cancel_reminder(reminder_id):
    """Convenience function to cancel a reminder"""
    return email_scheduler.cancel_reminder(reminder_id)

def get_scheduled_jobs():
    """Convenience function to get scheduled jobs"""
    return email_scheduler.get_scheduled_jobs()

def reschedule_all_reminders():
    """Convenience function to reschedule all reminders"""
    return email_scheduler.reschedule_all_active_reminders()
