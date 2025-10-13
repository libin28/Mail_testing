#!/usr/bin/env python3
"""
Email Monitoring and Diagnostic Tool
This script helps diagnose email scheduling and sending issues
"""

import json
import os
import pandas as pd
from datetime import datetime, timedelta
import smtplib
import ssl
from email.mime.text import MIMEText
import logging

def test_email_connection():
    """Test email connection and authentication"""
    print("🔍 Testing Email Connection...")
    
    # Load configuration
    config = {}
    try:
        with open("email_config.json", 'r') as f:
            config = json.load(f)
    except Exception as e:
        print(f"❌ Failed to load email config: {e}")
        return False
    
    if not config.get('sender_email') or not config.get('app_password'):
        print("❌ Email configuration incomplete")
        return False
    
    # Test connection
    try:
        server = smtplib.SMTP('smtp.gmail.com', 587, timeout=30)
        server.starttls()
        server.login(config['sender_email'], config['app_password'])
        server.quit()
        print(f"✅ Email connection successful for {config['sender_email']}")
        return True
    except Exception as e:
        print(f"❌ Email connection failed: {e}")
        return False

def check_reminders_data():
    """Check reminders data integrity"""
    print("\n📋 Checking Reminders Data...")
    
    try:
        df = pd.read_excel("payment_reminders.xlsx", sheet_name="Reminders")
        print(f"✅ Found {len(df)} reminders")
        
        # Check for required columns
        required_cols = ['ID', 'Name', 'Email', 'Due Date', 'Due Time', 'Status']
        missing_cols = [col for col in required_cols if col not in df.columns]
        
        if missing_cols:
            print(f"⚠️  Missing columns: {missing_cols}")
        else:
            print("✅ All required columns present")
        
        # Check active reminders
        active_reminders = df[df.get('Status', 'Active') == 'Active']
        print(f"📊 Active reminders: {len(active_reminders)}")
        
        # Check future reminders
        now = datetime.now()
        future_reminders = 0
        
        for _, row in active_reminders.iterrows():
            try:
                due_date = pd.to_datetime(row['Due Date']).date()
                due_time = row.get('Due Time', '09:00')
                scheduled_datetime = datetime.combine(due_date, datetime.strptime(due_time, '%H:%M').time())
                
                if scheduled_datetime > now:
                    future_reminders += 1
            except Exception as e:
                print(f"⚠️  Invalid date/time for reminder {row.get('ID', 'unknown')}: {e}")
        
        print(f"🕒 Future reminders to be scheduled: {future_reminders}")
        return True
        
    except Exception as e:
        print(f"❌ Failed to check reminders: {e}")
        return False

def check_scheduler_status():
    """Check scheduler status and jobs"""
    print("\n⚙️ Checking Scheduler Status...")
    
    try:
        from scheduler_manager import get_scheduled_jobs, email_scheduler
        
        if hasattr(email_scheduler, 'scheduler') and email_scheduler.scheduler.running:
            print("✅ Scheduler is running")
        else:
            print("❌ Scheduler is not running")
            return False
        
        jobs = get_scheduled_jobs()
        print(f"📅 Scheduled jobs: {len(jobs)}")
        
        if jobs:
            print("\nScheduled Jobs:")
            for job in jobs:
                next_run = job.get('next_run')
                if next_run:
                    time_until = next_run - datetime.now()
                    print(f"  • {job['name']}: {next_run} (in {time_until})")
                else:
                    print(f"  • {job['name']}: No next run time")
        
        return True
        
    except Exception as e:
        print(f"❌ Failed to check scheduler: {e}")
        return False

def send_test_email():
    """Send a test email"""
    print("\n📧 Sending Test Email...")
    
    try:
        # Load configuration
        with open("email_config.json", 'r') as f:
            config = json.load(f)
        
        test_recipient = input("Enter test email address: ").strip()
        if not test_recipient:
            print("❌ No email address provided")
            return False
        
        # Send test email
        msg = MIMEText("This is a test email from your Mail Automation System. If you receive this, email sending is working correctly!")
        msg['Subject'] = "Test Email - Mail Automation System"
        msg['From'] = config['sender_email']
        msg['To'] = test_recipient
        
        server = smtplib.SMTP('smtp.gmail.com', 587, timeout=30)
        server.starttls()
        server.login(config['sender_email'], config['app_password'])
        server.sendmail(config['sender_email'], test_recipient, msg.as_string())
        server.quit()
        
        print(f"✅ Test email sent successfully to {test_recipient}")
        return True
        
    except Exception as e:
        print(f"❌ Failed to send test email: {e}")
        return False

def check_logs():
    """Check recent logs for errors"""
    print("\n📄 Checking Recent Logs...")
    
    try:
        if os.path.exists("scheduler.log"):
            with open("scheduler.log", 'r') as f:
                lines = f.readlines()
            
            # Get recent lines (last 50)
            recent_lines = lines[-50:] if len(lines) > 50 else lines
            
            errors = [line for line in recent_lines if 'ERROR' in line]
            warnings = [line for line in recent_lines if 'WARNING' in line]
            
            print(f"📊 Recent log entries: {len(recent_lines)}")
            print(f"⚠️  Warnings: {len(warnings)}")
            print(f"❌ Errors: {len(errors)}")
            
            if errors:
                print("\nRecent Errors:")
                for error in errors[-5:]:  # Show last 5 errors
                    print(f"  {error.strip()}")
            
            if warnings:
                print("\nRecent Warnings:")
                for warning in warnings[-3:]:  # Show last 3 warnings
                    print(f"  {warning.strip()}")
            
            return True
        else:
            print("❌ No log file found")
            return False
            
    except Exception as e:
        print(f"❌ Failed to check logs: {e}")
        return False

def main():
    """Main diagnostic function"""
    print("🔧 Mail Automation System Diagnostics")
    print("=" * 50)
    
    # Run all checks
    checks = [
        ("Email Connection", test_email_connection),
        ("Reminders Data", check_reminders_data),
        ("Scheduler Status", check_scheduler_status),
        ("Recent Logs", check_logs)
    ]
    
    results = {}
    for check_name, check_func in checks:
        try:
            results[check_name] = check_func()
        except Exception as e:
            print(f"❌ {check_name} check failed: {e}")
            results[check_name] = False
    
    # Summary
    print("\n" + "=" * 50)
    print("📋 Diagnostic Summary:")
    
    passed = sum(results.values())
    total = len(results)
    
    for check_name, passed in results.items():
        status = "✅ PASS" if passed else "❌ FAIL"
        print(f"  {check_name}: {status}")
    
    print(f"\nOverall: {passed}/{total} checks passed")
    
    if passed == total:
        print("🎉 All systems are working correctly!")
    else:
        print("⚠️  Some issues detected. Check the logs and fix the failing components.")
    
    # Offer additional tests
    while True:
        print("\nAdditional Tests:")
        print("1. Send test email")
        print("2. Exit")
        
        choice = input("\nEnter your choice (1-2): ").strip()
        
        if choice == '1':
            send_test_email()
        elif choice == '2':
            break
        else:
            print("Invalid choice. Please enter 1 or 2.")

if __name__ == "__main__":
    main()