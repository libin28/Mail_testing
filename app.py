import streamlit as st
import pandas as pd
import smtplib
import ssl
from email.mime.text import MIMEText
from datetime import datetime, timedelta
import os
import json
import uuid
import logging
import time

# Cloud deployment detection and initialization
def detect_and_setup_cloud():
    """Detect if running in cloud and setup accordingly"""
    is_cloud = (
        os.getenv('STREAMLIT_SHARING_MODE') or 
        os.getenv('STREAMLIT_CLOUD') or
        'streamlit.app' in os.getenv('HOSTNAME', '') or
        os.path.exists('/app')
    )
    
    if is_cloud and 'cloud_setup_done' not in st.session_state:
        try:
            from streamlit_cloud_startup import cloud_startup
            cloud_startup()
            st.session_state.cloud_setup_done = True
            logging.info("Cloud setup completed successfully")
        except Exception as e:
            logging.error(f"Cloud setup failed: {e}")

# Run cloud setup if needed
detect_and_setup_cloud()

# Import custom modules
from auth import (
    require_admin_login, show_admin_management, get_current_admin, get_current_user_info,
    is_admin_logged_in, is_user_logged_in, show_login_page, get_current_user, show_user_header
)
from scheduler_manager import schedule_reminder, cancel_reminder, get_scheduled_jobs, reschedule_all_reminders

# Logging setup
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

# Streamlit page setup
st.set_page_config(
    page_title="Mail Automation System",
    page_icon="📧",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Authentication check
if not is_admin_logged_in() and not is_user_logged_in():
    show_login_page()
    st.stop()

# Constants
EXCEL_FILE = "payment_reminders.xlsx"
CONFIG_FILE = "email_config.json"

# Initialize session state
if "reminders_df" not in st.session_state:
    st.session_state.reminders_df = pd.DataFrame()
if "email_config" not in st.session_state:
    st.session_state.email_config = {}
if "selected_reminders" not in st.session_state:
    st.session_state.selected_reminders = []
if "edit_mode" not in st.session_state:
    st.session_state.edit_mode = False
if "edit_reminder_id" not in st.session_state:
    st.session_state.edit_reminder_id = None
if "scheduler_initialized" not in st.session_state:
    st.session_state.scheduler_initialized = False
    reschedule_all_reminders()
    st.session_state.scheduler_initialized = True


def load_email_config():
    if os.path.exists(CONFIG_FILE):
        with open(CONFIG_FILE, "r") as f:
            return json.load(f)
    return {}


def save_email_config(config):
    with open(CONFIG_FILE, "w") as f:
        json.dump(config, f, indent=2)


def load_reminders():
    try:
        if os.path.exists(EXCEL_FILE):
            df = pd.read_excel(EXCEL_FILE, sheet_name="Reminders")
            
            # Clean up duplicate columns and ensure required columns exist
            required_columns = ["ID", "Name", "Email", "Header Name", "Due Date", "Due Time", "Message", "Status", "Last Sent", "Created"]
            
            # Add missing columns
            for col in required_columns:
                if col not in df.columns:
                    if col == "ID":
                        df["ID"] = [str(uuid.uuid4()) for _ in range(len(df))]
                    elif col == "Created":
                        df["Created"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    else:
                        df[col] = ""
            
            # Remove duplicate columns like "Created At" if "Created" exists
            if "Created At" in df.columns and "Created" in df.columns:
                df = df.drop(columns=["Created At"])
            elif "Created At" in df.columns and "Created" not in df.columns:
                df = df.rename(columns={"Created At": "Created"})
            
            # Keep only required columns in the right order
            df = df[required_columns]
            
            # Save cleaned version
            save_reminders(df)
            return df
        else:
            columns = ["ID", "Name", "Email", "Header Name", "Due Date", "Due Time", "Message", "Status", "Last Sent", "Created"]
            return pd.DataFrame(columns=columns)
    except Exception as e:
        st.error(f"Error loading reminders: {str(e)}")
        return pd.DataFrame()


def save_reminders(df):
    try:
        with pd.ExcelWriter(EXCEL_FILE, engine="openpyxl") as writer:
            df.to_excel(writer, sheet_name="Reminders", index=False)
        return True
    except Exception as e:
        st.error(f"Error saving reminders: {str(e)}")
        return False


def send_email(recipient, subject, body, sender_email=None, app_password=None):
    try:
        if not sender_email or not app_password:
            from auth import get_default_email_account
            default_account = get_default_email_account()
            if not default_account:
                st.error("No email account configured in admin management")
                return False
            sender_email = default_account["email"]
            app_password = default_account["password"]

        msg = MIMEText(body)
        msg["Subject"] = subject
        msg["From"] = sender_email
        msg["To"] = recipient

        smtp_configs = [
            {"host": "smtp.gmail.com", "port": 587, "use_tls": True},
            {"host": "smtp.gmail.com", "port": 465, "use_ssl": True}
        ]

        last_error = None
        for config in smtp_configs:
            try:
                if config.get("use_ssl"):
                    context = ssl.create_default_context()
                    server = smtplib.SMTP_SSL(config["host"], config["port"], context=context)
                else:
                    server = smtplib.SMTP(config["host"], config["port"])
                    if config.get("use_tls"):
                        server.starttls()

                server.login(sender_email, app_password)
                server.sendmail(sender_email, recipient, msg.as_string())
                server.quit()

                try:
                    from auth import load_email_accounts, save_email_accounts
                    accounts = load_email_accounts()
                    if sender_email in accounts:
                        accounts[sender_email]["total_sent"] = accounts[sender_email].get("total_sent", 0) + 1
                        accounts[sender_email]["last_used"] = datetime.now().isoformat()
                        save_email_accounts(accounts)
                except:
                    pass

                return True

            except Exception as e:
                last_error = e
                try:
                    server.quit()
                except:
                    pass
                continue

        st.error(f"Error sending email to {recipient}: {last_error}")
        return False

    except Exception as e:
        st.error(f"Error sending email: {str(e)}")
        return False


def check_and_send_reminders():
    try:
        import base64
        from auth import get_default_email_account
        default_account = get_default_email_account()
        if not default_account:
            return "No email account configured in Admin Management"

        sender_email = default_account["email"]
        app_password = default_account["password"]

        try:
            decoded_password = base64.b64decode(app_password).decode("utf-8")
            app_password = decoded_password
        except:
            pass

    except Exception as e:
        config = load_email_config()
        if not config.get("sender_email") or not config.get("app_password"):
            return f"Email configuration not set: {str(e)}"
        sender_email = config["sender_email"]
        app_password = config["app_password"]

    df = load_reminders()
    if df.empty:
        return "No reminders found"

    today = datetime.today().date()
    current_time = datetime.now().time()
    sent_count = 0

    for index, row in df.iterrows():
        if pd.notna(row["Due Date"]):
            due_date = pd.to_datetime(row["Due Date"]).date()
            due_time = pd.to_datetime(row.get("Due Time", "09:00")).time() if pd.notna(row.get("Due Time")) else datetime.strptime("09:00", "%H:%M").time()

            if due_date == today and current_time >= due_time and row.get("Status", "Active") == "Active":
                try:
                    header_name = row.get("Header Name", row.get("Agreement Name", "Reminder"))
                    subject = f"Reminder - {header_name}"
                    body = f"Dear {row['Name']},\n\n{row['Message']}\n\nRegards,\nAccounts Team"

                    if send_email(row["Email"], subject, body, sender_email, app_password):
                        df.at[index, "Last Sent"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                        sent_count += 1
                except Exception as e:
                    logger.error(f"Error processing reminder {row.get('ID', 'unknown')}: {str(e)}")

    if sent_count > 0:
        save_reminders(df)

    return f"Sent {sent_count} reminders"


def send_selected_reminders(selected_ids):
    try:
        import base64
        from auth import get_default_email_account
        # Cloud scheduler functionality handled by scheduler_manager

        default_account = get_default_email_account()
        if not default_account:
            return "No email account configured in Admin Management"

        sender_email = default_account["email"]
        app_password = default_account["password"]

        try:
            decoded_password = base64.b64decode(app_password).decode("utf-8")
            app_password = decoded_password
        except:
            pass

    except Exception as e:
        config = load_email_config()
        if not config.get("sender_email") or not config.get("app_password"):
            return f"Email configuration not set: {str(e)}"
        sender_email = config["sender_email"]
        app_password = config["app_password"]

    df = load_reminders()
    if df.empty:
        return "No reminders found"

    sent_count = 0
    failed_count = 0

    for reminder_id in selected_ids:
        row = df[df["ID"] == reminder_id].iloc[0] if not df[df["ID"] == reminder_id].empty else None
        if row is not None:
            try:
                header_name = row.get("Header Name", row.get("Agreement Name", "Reminder"))
                subject = f"Reminder - {header_name}"
                body = f"Dear {row['Name']},\n\n{row['Message']}\n\nRegards,\nAccounts Team"

                if send_email(row["Email"], subject, body, sender_email, app_password):
                    df.loc[df["ID"] == reminder_id, "Last Sent"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    sent_count += 1
                else:
                    failed_count += 1
            except Exception as e:
                logger.error(f"Error processing reminder {reminder_id}: {str(e)}")
                failed_count += 1

    if sent_count > 0:
        save_reminders(df)

    return f"Sent {sent_count} reminders, {failed_count} failed"


def delete_selected_reminders(selected_ids):
    df = load_reminders()
    if df.empty:
        return "No reminders found"

    initial_count = len(df)
    for reminder_id in selected_ids:
        cancel_reminder(reminder_id)
        logger.info(f"Cancelled scheduled job for deleted reminder {reminder_id}")

    df = df[~df["ID"].isin(selected_ids)]
    deleted_count = initial_count - len(df)

    if deleted_count > 0:
        save_reminders(df)
        st.session_state.reminders_df = df

    return f"Deleted {deleted_count} reminders"


def update_reminder(reminder_id, updated_data):
    df = load_reminders()
    if df.empty or reminder_id not in df["ID"].values:
        return False

    old_row = df[df["ID"] == reminder_id].iloc[0]
    old_due_date = old_row["Due Date"]
    old_due_time = old_row.get("Due Time", "09:00")
    old_status = old_row.get("Status", "Active")

    for key, value in updated_data.items():
        df.loc[df["ID"] == reminder_id, key] = value

    if save_reminders(df):
        st.session_state.reminders_df = df
        new_due_date = updated_data.get("Due Date", old_due_date)
        new_due_time = updated_data.get("Due Time", old_due_time)
        new_status = updated_data.get("Status", old_status)
        cancel_reminder(reminder_id)

        if new_status == "Active":
            if isinstance(new_due_date, str):
                new_due_date = datetime.strptime(new_due_date, "%Y-%m-%d").date()

            scheduled_datetime = datetime.combine(new_due_date, datetime.strptime(new_due_time, "%H:%M").time())
            if scheduled_datetime > datetime.now():
                schedule_reminder(reminder_id, new_due_date, new_due_time)
                logger.info(f"Rescheduled reminder {reminder_id} for {scheduled_datetime}")

        return True
    return False


# Sidebar navigation
st.sidebar.title("📧 Reminder System")

if is_admin_logged_in():
    current_user = get_current_admin()
    user_type = "👑 Admin"
    st.sidebar.success(f"{user_type}: {current_user}")
    
    # Add logout button for admin
    st.sidebar.markdown("---")
    if st.sidebar.button("🚪 Logout", type="secondary", use_container_width=True):
        from auth import logout_admin
        logout_admin()
        st.success("✅ Logged out successfully!")
        time.sleep(1)
        st.rerun()
        
elif is_user_logged_in():
    current_user = get_current_user()
    user_type = "👤 User"
    st.sidebar.info(f"{user_type}: {current_user}")
    
    # Add logout button for user
    st.sidebar.markdown("---")
    if st.sidebar.button("🚪 Logout", type="secondary", use_container_width=True):
        from auth import logout_user
        logout_user()
        st.success("✅ Logged out successfully!")
        time.sleep(1)
        st.rerun()

# Add navigation section
st.sidebar.markdown("---")
st.sidebar.markdown("### 📍 Navigation")

if st.session_state.edit_mode and st.session_state.edit_reminder_id:
    page = "✏️ Edit Reminder"
    st.sidebar.info("📝 Currently editing a reminder")
    if st.sidebar.button("❌ Cancel Edit"):
        st.session_state.edit_mode = False
        st.session_state.edit_reminder_id = None
        st.rerun()
else:
    if "page" not in st.session_state:
        st.session_state.page = "🏠 Dashboard"

    if is_admin_logged_in():
        page = st.sidebar.selectbox("Navigate", [
            "🏠 Dashboard",
            "➕ Add Reminder",
            "📋 Manage Reminders",
            "🎯 Selective Mailing",
            "⚙️ Email Settings",
            "📤 Send Now",
            "🔧 Scheduler Status",
            "👥 Admin Management"
        ])
    else:
        page = st.sidebar.selectbox("Navigate", [
            "🏠 Dashboard",
            "➕ Add Reminder",
            "📋 Manage Reminders",
            "🎯 Selective Mailing",
            "📤 Send Now",
            "🔧 Scheduler Status"
        ])

    st.session_state.page = page

st.session_state.reminders_df = load_reminders()
st.session_state.email_config = load_email_config()

# === Dashboard ===
if page == "🏠 Dashboard":

    def setup_cloud_scheduler():
        if "cloud_scheduler_setup" not in st.session_state:
            st.session_state.cloud_scheduler_setup = True
            # Cloud scheduler initialization handled by scheduler_manager

    # Show appropriate header based on user type
    if is_admin_logged_in():
        # Clean header for admin
        user_info = get_current_user_info()
        admin_email = get_current_admin()
        role = user_info.get("role", "admin")
        role_display = "Primary Admin" if role == "primary_admin" else "Administrator"
        
        st.markdown(f"# Mail Automation System")
        st.markdown(f"**Logged in as:** {role_display} • {admin_email}")
    else:
        # Show user header
        show_user_header()
    
    st.divider()

    # Summary metrics
    col1, col2, col3, col4 = st.columns(4)
    df = st.session_state.reminders_df

    with col1:
        st.metric("Total", len(df))
    with col2:
        active_count = len(df[df.get("Status", "Active") == "Active"]) if not df.empty else 0
        st.metric("Active", active_count)
    with col3:
        today = datetime.today().date()
        if not df.empty and "Due Date" in df.columns:
            due_today = len(df[pd.to_datetime(df["Due Date"], errors="coerce").dt.date == today])
        else:
            due_today = 0
        st.metric("Due Today", due_today)
    with col4:
        jobs = get_scheduled_jobs()
        st.metric("Scheduled", len(jobs))

    # System status
    if len(jobs) > 0:
        st.success(f"✅ System Running • {len(jobs)} reminders scheduled")
    else:
        st.info("✅ System Ready • No reminders scheduled")

    st.subheader("📅 Upcoming Reminders")
    if not df.empty and "Due Date" in df.columns:
        upcoming_df = df[pd.to_datetime(df["Due Date"], errors="coerce").dt.date >= today].copy()
        if not upcoming_df.empty:
            upcoming_df["Due Date"] = pd.to_datetime(upcoming_df["Due Date"])
            upcoming_df = upcoming_df.sort_values("Due Date").head(10)
            st.dataframe(upcoming_df[["Name", "Header Name", "Due Date", "Email"]], use_container_width=True)
        else:
            st.info("No upcoming reminders")
    else:
        st.info("No reminders configured yet")

    st.subheader("⚡ Quick Actions")


    # Quick actions
    st.divider()
    col_q1, col_q2, col_q3, col_q4 = st.columns(4)
    
    with col_q1:
        if st.button("➕ Add New", type="primary"):
            st.session_state.page = "➕ Add Reminder"
            st.rerun()
    
    with col_q2:
        if st.button("📋 Manage All"):
            st.session_state.page = "📋 Manage Reminders"
            st.rerun()
    
    with col_q3:
        if st.button("📤 Send Due"):
            st.session_state.page = "📤 Send Now"
            st.rerun()
    
    with col_q4:
        if is_admin_logged_in():
            if st.button("⚙️ Settings"):
                st.session_state.page = "👥 Admin Management"
                st.rerun()

elif page == "➕ Add Reminder":
    # Show appropriate header based on user type
    if is_admin_logged_in():
        st.title("Add New Reminder")
    else:
        show_user_header()
        st.markdown("## ➕ Add New Reminder")
    
    with st.form("add_reminder_form"):
        col1, col2 = st.columns(2)
        
        with col1:
            name = st.text_input("Contact Name *", placeholder="Enter the person's name")
            email = st.text_input("Email Address *", placeholder="Enter email address")
            header_name = st.text_input("Agreement/Header Name", placeholder="e.g., Rental Agreement, Invoice")
            
        with col2:
            due_date = st.date_input("Due Date *", value=datetime.now().date() + timedelta(days=1))
            due_time = st.time_input("Due Time", value=datetime.strptime("09:00", "%H:%M").time())
            status = st.selectbox("Status", ["Active", "Inactive"], index=0)
        
        message = st.text_area("Custom Message", 
                              placeholder="Enter your reminder message here...",
                              value="This is a friendly reminder about your upcoming payment. Please contact us if you have any questions.")
        
        if name and header_name and message:
            st.markdown("**Email Preview:**")
            preview_subject = f"Reminder - {header_name}"
            preview_body = f"Dear {name},\n\n{message}\n\nRegards,\nAccounts Team"
            st.code(f"Subject: {preview_subject}\n\n{preview_body}", language="text")
        
        col_submit1, col_submit2 = st.columns(2)
        with col_submit1:
            submitted = st.form_submit_button("✅ Add Reminder", type="primary")
        with col_submit2:
            clear_form = st.form_submit_button("🔄 Clear Form")
    
    if submitted:
        if not name or not email or not due_date:
            st.error("⚠️ Please fill in all required fields (marked with *)")
        else:
            try:
                # Load existing reminders
                df = load_reminders()
                
                # Create new reminder
                new_reminder = {
                    "ID": str(uuid.uuid4()),
                    "Name": name,
                    "Email": email,
                    "Header Name": header_name if header_name else "Payment Reminder",
                    "Message": message,
                    "Due Date": due_date.strftime("%Y-%m-%d"),
                    "Due Time": due_time.strftime("%H:%M"),
                    "Status": status,
                    "Created": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    "Last Sent": ""
                }
                
                # Add to dataframe
                if df.empty:
                    df = pd.DataFrame([new_reminder])
                else:
                    df = pd.concat([df, pd.DataFrame([new_reminder])], ignore_index=True)
                
                # Save reminders
                save_reminders(df)
                
                # Schedule the reminder if it's active
                if status == "Active":
                    try:
                        schedule_reminder(new_reminder["ID"], due_date, due_time.strftime("%H:%M"))
                        reminder_datetime = datetime.combine(due_date, due_time)
                        st.success(f"✅ Reminder added successfully and scheduled for {reminder_datetime.strftime('%Y-%m-%d %H:%M')}")
                    except Exception as e:
                        st.warning(f"⚠️ Reminder added but scheduling failed: {str(e)}")
                else:
                    st.success("✅ Reminder added successfully (inactive)")
                
                # Update session state
                st.session_state.reminders_df = df
                
                # Option to add another or go to manage
                col_action1, col_action2 = st.columns(2)
                with col_action1:
                    if st.button("➕ Add Another Reminder"):
                        st.rerun()
                with col_action2:
                    if st.button("📋 View All Reminders"):
                        st.session_state.page = "📋 Manage Reminders"
                        st.rerun()
                        
            except Exception as e:
                st.error(f"❌ Error adding reminder: {str(e)}")
    
    if clear_form:
        st.rerun()

elif page == "🔧 Scheduler Status":
    # Show appropriate header based on user type
    if is_admin_logged_in():
        st.title("Scheduler Status")
    else:
        show_user_header()
        st.markdown("## 🔧 Scheduler Status")
    
    # Show scheduler status
    jobs = get_scheduled_jobs()
    st.success(f"✅ Scheduler Running - {len(jobs)} jobs scheduled")
    
    if jobs:
        st.subheader("📋 Scheduled Jobs")
        for job in jobs:
            # Handle both dict and job object formats
            if isinstance(job, dict):
                job_id = job.get('id', 'Unknown')
                next_run = job.get('next_run_time', 'Unknown')
            else:
                job_id = job.id
                next_run = job.next_run_time
            st.info(f"🔔 Job ID: {job_id} - Next run: {next_run}")
    else:
        st.info("📭 No jobs currently scheduled")
    
    # Show current time
    st.info(f"🕐 Current Server Time: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    
    # Show reminders summary
    try:
        df = pd.read_excel('payment_reminders.xlsx', sheet_name='Reminders')
        active_reminders = df[df.get('Status', 'Active') == 'Active']
        st.metric("📋 Active Reminders", len(active_reminders))
        
        # Show next few due reminders
        now = datetime.now()
        upcoming = []
        for _, row in active_reminders.iterrows():
            try:
                due_date = pd.to_datetime(row['Due Date']).date()
                due_time = datetime.strptime(row.get('Due Time', '09:00'), '%H:%M').time()
                scheduled_datetime = datetime.combine(due_date, due_time)
                
                if scheduled_datetime > now and (pd.isna(row.get('Last Sent', '')) or row.get('Last Sent', '') == ''):
                    upcoming.append({
                        'name': row['Name'],
                        'email': row['Email'],
                        'time': scheduled_datetime
                    })
            except:
                continue
        
        upcoming.sort(key=lambda x: x['time'])
        
        if upcoming:
            st.subheader("📅 Upcoming Reminders")
            for reminder in upcoming[:5]:
                st.info(f"📧 {reminder['name']} ({reminder['email']}) - {reminder['time'].strftime('%Y-%m-%d %H:%M')}")
        
    except Exception as e:
        st.error(f"Error loading reminders: {e}")

elif page == "👥 Admin Management":
    st.title("Admin Management")
    show_admin_management()

elif page == "📋 Manage Reminders":
    # Show appropriate header based on user type
    if is_admin_logged_in():
        st.title("Manage Reminders")
    else:
        show_user_header()
        st.markdown("## 📋 Manage Reminders")
    
    df = load_reminders()
    
    if df.empty:
        st.info("No reminders found. Add some reminders to get started!")
        if st.button("Add First Reminder", type="primary"):
            st.session_state.page = "➕ Add Reminder"
            st.rerun()
    else:
        
        # Filter options
        col_filter1, col_filter2, col_filter3 = st.columns(3)
        with col_filter1:
            status_filter = st.selectbox("Filter by Status", ["All", "Active", "Inactive"])
        with col_filter2:
            if not df.empty and "Due Date" in df.columns:
                date_filter = st.selectbox("Filter by Due Date", ["All", "Today", "This Week", "Overdue"])
            else:
                date_filter = "All"
        with col_filter3:
            search_term = st.text_input("Search by Name/Email", placeholder="Type to search...")
        
        # Apply filters
        filtered_df = df.copy()
        
        if status_filter != "All":
            filtered_df = filtered_df[filtered_df.get("Status", "Active") == status_filter]
        
        if date_filter != "All" and not filtered_df.empty and "Due Date" in filtered_df.columns:
            today = datetime.now().date()
            if date_filter == "Today":
                filtered_df = filtered_df[pd.to_datetime(filtered_df["Due Date"], errors="coerce").dt.date == today]
            elif date_filter == "This Week":
                week_end = today + timedelta(days=7)
                filtered_df = filtered_df[
                    (pd.to_datetime(filtered_df["Due Date"], errors="coerce").dt.date >= today) &
                    (pd.to_datetime(filtered_df["Due Date"], errors="coerce").dt.date <= week_end)
                ]
            elif date_filter == "Overdue":
                filtered_df = filtered_df[pd.to_datetime(filtered_df["Due Date"], errors="coerce").dt.date < today]
        
        if search_term:
            mask = (
                filtered_df["Name"].str.contains(search_term, case=False, na=False) |
                filtered_df["Email"].str.contains(search_term, case=False, na=False)
            )
            filtered_df = filtered_df[mask]
        
        if len(filtered_df) != len(df):
            st.caption(f"Showing {len(filtered_df)} of {len(df)} reminders")
        
        if not filtered_df.empty:
            # Display reminders
            for idx, row in filtered_df.iterrows():
                with st.expander(f"📧 {row['Name']} - {row.get('Header Name', 'Reminder')}"):
                    col1, col2 = st.columns(2)
                    
                    with col1:
                        st.write(f"**Email:** {row['Email']}")
                        st.write(f"**Due Date:** {row['Due Date']}")
                        st.write(f"**Due Time:** {row.get('Due Time', '09:00')}")
                        st.write(f"**Status:** {row.get('Status', 'Active')}")
                    
                    with col2:
                        st.write(f"**Last Sent:** {row.get('Last Sent', 'Never')}")
                        st.write(f"**Created:** {row.get('Created', 'N/A')}")
                    
                    st.write(f"**Message:** {row.get('Message', 'No message')}")
                    
                    # Action buttons
                    col_btn1, col_btn2, col_btn3, col_btn4 = st.columns(4)
                    
                    with col_btn1:
                        if st.button("Edit", key=f"edit_{row['ID']}", type="secondary"):
                            st.session_state.edit_reminder_id = row['ID']
                            st.session_state.edit_mode = True
                            st.rerun()
                    
                    with col_btn2:
                        if st.button("Send", key=f"send_{row['ID']}", type="primary"):
                            result = send_selected_reminders([row['ID']])
                            st.success(result)
                            st.rerun()
                    
                    with col_btn3:
                        status_toggle = "Inactive" if row.get("Status", "Active") == "Active" else "Active"
                        if st.button(status_toggle, key=f"toggle_{row['ID']}"):
                            df.loc[df["ID"] == row["ID"], "Status"] = status_toggle
                            save_reminders(df)
                            st.success(f"Status changed to {status_toggle}")
                            st.rerun()
                    
                    with col_btn4:
                        if st.button("Delete", key=f"delete_{row['ID']}"):
                            result = delete_selected_reminders([row['ID']])
                            st.success(result)
                            st.rerun()
        else:
            st.info("No reminders match your current filters.")

elif page == "🎯 Selective Mailing":
    # Show appropriate header based on user type
    if is_admin_logged_in():
        st.title("Selective Mailing")
    else:
        show_user_header()
        st.markdown("## 🎯 Selective Mailing")
    
    df = load_reminders()
    
    if df.empty:
        st.info("No reminders found. Add some reminders first!")
    else:
        
        # Selection checkboxes
        selected_ids = []
        
        for idx, row in df.iterrows():
            col1, col2 = st.columns([1, 4])
            with col1:
                if st.checkbox("Select", key=f"select_{row['ID']}", label_visibility="collapsed"):
                    selected_ids.append(row['ID'])
            with col2:
                status_badge = "🟢" if row.get("Status", "Active") == "Active" else "🔴"
                st.write(f"{status_badge} **{row['Name']}** ({row['Email']}) - Due: {row['Due Date']}")
        
        if selected_ids:
            st.caption(f"{len(selected_ids)} reminders selected")
            col_action1, col_action2 = st.columns(2)
            
            with col_action1:
                if st.button("Send Selected", type="primary"):
                    with st.spinner("Sending reminders..."):
                        result = send_selected_reminders(selected_ids)
                        st.success(result)
                        st.rerun()
            
            with col_action2:
                if st.button("Delete Selected", type="secondary"):
                    result = delete_selected_reminders(selected_ids)
                    st.success(result)
                    st.rerun()

elif page == "⚙️ Email Settings":
    st.title("Email Settings")
    
    st.info("💡 Email settings are managed through Admin Management. Configure your default email account there.")
    
    # Show current email config
    try:
        from auth import get_default_email_account
        default_account = get_default_email_account()
        
        if default_account:
            st.success("✅ Email account configured!")
            st.write(f"**Email:** {default_account['email']}")
            st.write(f"**Status:** Active")
        else:
            st.warning("⚠️ No email account configured")
            
    except Exception as e:
        st.error(f"Error checking email configuration: {str(e)}")
    
    if st.button("👥 Go to Admin Management"):
        st.session_state.page = "👥 Admin Management"
        st.rerun()

elif page == "✏️ Edit Reminder":
    st.title("Edit Reminder")
    
    if st.session_state.edit_reminder_id:
        df = load_reminders()
        edit_row = df[df["ID"] == st.session_state.edit_reminder_id]
        
        if not edit_row.empty:
            reminder = edit_row.iloc[0]
            
            with st.form("edit_reminder_form"):
                
                col1, col2 = st.columns(2)
                
                with col1:
                    name = st.text_input("Contact Name *", value=reminder.get("Name", ""))
                    email = st.text_input("Email Address *", value=reminder.get("Email", ""))
                    header_name = st.text_input("Agreement/Header Name", value=reminder.get("Header Name", ""))
                    
                with col2:
                    # Handle date conversion
                    try:
                        current_date = pd.to_datetime(reminder["Due Date"]).date() if pd.notna(reminder.get("Due Date")) else datetime.now().date()
                    except:
                        current_date = datetime.now().date()
                    
                    due_date = st.date_input("Due Date *", value=current_date)
                    
                    # Handle time conversion
                    try:
                        current_time = datetime.strptime(str(reminder.get("Due Time", "09:00")), "%H:%M").time()
                    except:
                        current_time = datetime.strptime("09:00", "%H:%M").time()
                    
                    due_time = st.time_input("Due Time", value=current_time)
                    status = st.selectbox("Status", ["Active", "Inactive"], 
                                        index=0 if reminder.get("Status", "Active") == "Active" else 1)
                
                message = st.text_area("Custom Message", 
                                      value=reminder.get("Message", ""),
                                      placeholder="Enter your reminder message here...")
                
                st.markdown("**Preview:**")
                if name and header_name:
                    preview_subject = f"Reminder - {header_name}"
                    preview_body = f"Dear {name},\n\n{message}\n\nRegards,\nAccounts Team"
                else:
                    preview_subject = "Reminder - [Agreement Name]"
                    preview_body = f"Dear [Contact Name],\n\n{message}\n\nRegards,\nAccounts Team"
                    
                st.code(f"Subject: {preview_subject}\n\n{preview_body}", language="text")
                
                col_submit1, col_submit2, col_submit3 = st.columns(3)
                
                with col_submit1:
                    update_submitted = st.form_submit_button("✅ Update Reminder", type="primary")
                with col_submit2:
                    cancel_edit = st.form_submit_button("❌ Cancel Edit")
                with col_submit3:
                    delete_reminder = st.form_submit_button("🗑️ Delete Reminder", type="secondary")
            
            if update_submitted:
                if not name or not email or not due_date:
                    st.error("⚠️ Please fill in all required fields (marked with *)")
                else:
                    try:
                        # Update the reminder data
                        updated_data = {
                            "Name": name,
                            "Email": email,
                            "Header Name": header_name if header_name else "Payment Reminder",
                            "Message": message,
                            "Due Date": due_date.strftime("%Y-%m-%d"),
                            "Due Time": due_time.strftime("%H:%M"),
                            "Status": status
                        }
                        
                        # Update in dataframe
                        for key, value in updated_data.items():
                            df.loc[df["ID"] == st.session_state.edit_reminder_id, key] = value
                        
                        # Save changes
                        save_reminders(df)
                        
                        # Update scheduler if status changed or date/time changed
                        old_status = reminder.get("Status", "Active")
                        if status == "Active":
                            try:
                                # Cancel old job if it exists
                                cancel_reminder(st.session_state.edit_reminder_id)
                                # Schedule new job with correct parameters
                                schedule_reminder(st.session_state.edit_reminder_id, due_date, due_time.strftime("%H:%M"))
                                reminder_datetime = datetime.combine(due_date, due_time)
                                st.success(f"✅ Reminder updated and rescheduled for {reminder_datetime.strftime('%Y-%m-%d %H:%M')}")
                            except Exception as e:
                                st.warning(f"⚠️ Reminder updated but scheduling failed: {str(e)}")
                        else:
                            # Cancel job if status changed to inactive
                            try:
                                cancel_reminder(st.session_state.edit_reminder_id)
                                st.success("✅ Reminder updated and deactivated")
                            except:
                                st.success("✅ Reminder updated")
                        
                        # Exit edit mode
                        st.session_state.edit_mode = False
                        st.session_state.edit_reminder_id = None
                        st.session_state.page = "📋 Manage Reminders"
                        st.rerun()
                        
                    except Exception as e:
                        st.error(f"❌ Error updating reminder: {str(e)}")
            
            if cancel_edit:
                st.session_state.edit_mode = False
                st.session_state.edit_reminder_id = None
                st.session_state.page = "📋 Manage Reminders"
                st.rerun()
            
            if delete_reminder:
                try:
                    result = delete_selected_reminders([st.session_state.edit_reminder_id])
                    st.success(result)
                    st.session_state.edit_mode = False
                    st.session_state.edit_reminder_id = None
                    st.session_state.page = "📋 Manage Reminders"
                    st.rerun()
                except Exception as e:
                    st.error(f"❌ Error deleting reminder: {str(e)}")
        else:
            st.error("❌ Reminder not found!")
            st.session_state.edit_mode = False
            st.session_state.edit_reminder_id = None
            if st.button("🔙 Back to Manage Reminders"):
                st.session_state.page = "📋 Manage Reminders"
                st.rerun()
    else:
        st.error("❌ No reminder selected for editing!")
        if st.button("🔙 Back to Manage Reminders"):
            st.session_state.page = "📋 Manage Reminders"
            st.rerun()

elif page == "📤 Send Now":
    # Show appropriate header based on user type
    if is_admin_logged_in():
        st.title("Send Reminders")
    else:
        show_user_header()
        st.markdown("## 📤 Send Reminders")
    
    df = load_reminders()
    
    if df.empty:
        st.info("📭 No reminders found.")
    else:
        # Find due reminders
        today = datetime.now().date()
        current_time = datetime.now().time()
        
        due_reminders = []
        
        for idx, row in df.iterrows():
            if row.get("Status", "Active") == "Active":
                try:
                    due_date = pd.to_datetime(row["Due Date"]).date()
                    due_time = datetime.strptime(row.get("Due Time", "09:00"), "%H:%M").time()
                    
                    # Check if reminder is due
                    if (due_date < today) or (due_date == today and due_time <= current_time):
                        # Check if not already sent today
                        last_sent = row.get("Last Sent", "")
                        if not last_sent or pd.to_datetime(last_sent, errors="coerce").date() != today:
                            due_reminders.append(row)
                except:
                    continue
        
        if due_reminders:
            st.success(f"{len(due_reminders)} reminders are due")
            
            for reminder in due_reminders:
                st.write(f"• **{reminder['Name']}** ({reminder['Email']}) - Due: {reminder['Due Date']} {reminder.get('Due Time', '09:00')}")
            
            if st.button("Send All Due Reminders", type="primary"):
                with st.spinner("Sending reminders..."):
                    reminder_ids = [r['ID'] for r in due_reminders]
                    result = send_selected_reminders(reminder_ids)
                    st.success(result)
                    st.rerun()
        else:
            st.info("No reminders are currently due")
            
            # Show next upcoming reminders
            future_reminders = []
            for idx, row in df.iterrows():
                if row.get("Status", "Active") == "Active":
                    try:
                        due_date = pd.to_datetime(row["Due Date"]).date()
                        if due_date >= today:
                            future_reminders.append({
                                'name': row['Name'],
                                'email': row['Email'],
                                'date': due_date,
                                'time': row.get('Due Time', '09:00')
                            })
                    except:
                        continue
            
            future_reminders.sort(key=lambda x: x['date'])
            
            if future_reminders:
                st.subheader("Upcoming Reminders")
                for reminder in future_reminders[:5]:
                    st.write(f"• **{reminder['name']}** - {reminder['date']} at {reminder['time']}")
        
        # Force send option
        st.divider()
        st.subheader("Force Send All")
        st.warning("This will send ALL active reminders regardless of due date/time")
        
        col_force1, col_force2 = st.columns(2)
        
        with col_force1:
            force_confirm = st.checkbox("I understand this will send ALL active reminders")
        
        with col_force2:
            if st.button("⚡ Force Send All", type="secondary", disabled=not force_confirm):
                active_reminders = df[df.get("Status", "Active") == "Active"]
                if not active_reminders.empty:
                    with st.spinner("Force sending all active reminders..."):
                        all_ids = active_reminders["ID"].tolist()
                        result = send_selected_reminders(all_ids)
                        st.success(result)
                        st.rerun()
                else:
                    st.info("No active reminders to send.")