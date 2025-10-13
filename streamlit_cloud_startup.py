#!/usr/bin/env python3
"""
Streamlit Cloud Startup Script
Handles initialization and timezone setup for cloud deployment
"""

import os
import sys
import logging
from datetime import datetime

# Set up logging for cloud deployment
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
    handlers=[
        logging.StreamHandler(sys.stdout)  # Use stdout for cloud logs
    ]
)

logger = logging.getLogger(__name__)

def setup_cloud_environment():
    """Set up environment variables for Streamlit Cloud"""
    
    # Set timezone environment variable
    os.environ['TZ'] = 'UTC'
    
    # Mark as cloud deployment
    os.environ['STREAMLIT_CLOUD'] = 'true'
    
    # Set Python timezone
    try:
        import time
        time.tzset()
        logger.info("Timezone set to UTC for cloud deployment")
    except AttributeError:
        # tzset() is not available on all platforms
        logger.info("tzset() not available, using default timezone handling")
    
    logger.info(f"Cloud environment setup complete at {datetime.utcnow()} UTC")

def initialize_scheduler():
    """Initialize the email scheduler for cloud deployment"""
    try:
        from scheduler_manager import email_scheduler
        
        # Force re-initialization if needed
        if hasattr(email_scheduler, '_initialized'):
            email_scheduler._initialized = False
        
        # Initialize with cloud settings
        email_scheduler.__init__()
        
        # Reschedule all active reminders
        email_scheduler.reschedule_all_active_reminders()
        
        logger.info("Scheduler initialized successfully for cloud deployment")
        return True
        
    except Exception as e:
        logger.error(f"Failed to initialize scheduler: {e}")
        return False

def verify_email_config():
    """Verify email configuration is available"""
    try:
        from scheduler_manager import EmailScheduler
        scheduler = EmailScheduler()
        config = scheduler.load_email_config()
        
        if config.get('sender_email') and config.get('app_password'):
            logger.info(f"Email config verified: {config['sender_email']}")
            return True
        else:
            logger.error("Email configuration incomplete")
            return False
            
    except Exception as e:
        logger.error(f"Failed to verify email config: {e}")
        return False

def cloud_startup():
    """Main startup function for Streamlit Cloud"""
    logger.info("=== Streamlit Cloud Startup ===")
    
    # Setup environment
    setup_cloud_environment()
    
    # Verify email configuration
    if not verify_email_config():
        logger.warning("Email configuration issues detected - emails may not send")
    
    # Initialize scheduler
    if initialize_scheduler():
        logger.info("✅ Cloud startup completed successfully")
    else:
        logger.error("❌ Cloud startup failed - scheduler not initialized")
    
    logger.info("=== Startup Complete ===")

if __name__ == "__main__":
    cloud_startup()