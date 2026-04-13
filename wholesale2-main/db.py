import psycopg2
from db_config import DB_CONFIG

def get_connection():
    """Get database connection with error handling"""
    try:
        conn = psycopg2.connect(**DB_CONFIG)
        return conn
    except psycopg2.OperationalError as e:
        error_msg = str(e)
        if "could not connect" in error_msg.lower() or "connection refused" in error_msg.lower():
            raise ConnectionError(
                "❌ Could not establish database connection!\n\n"
                "Please check:\n"
                "1. Is PostgreSQL service running? (services.msc)\n"
                "2. Are the information in db_config.py correct?\n"
                "3. Is firewall blocking the connection?\n\n"
                f"Error details: {error_msg}"
            )
        elif "password authentication failed" in error_msg.lower():
            raise ConnectionError(
                "❌ Password error!\n\n"
                "The password in db_config.py may be incorrect.\n"
                f"Error details: {error_msg}"
            )
        elif "database" in error_msg.lower() and "does not exist" in error_msg.lower():
            raise ConnectionError(
                "❌ Database not found!\n\n"
                "The wholesale_db database does not exist.\n"
                "Please run init_db.py file.\n\n"
                f"Error details: {error_msg}"
            )
        else:
            raise ConnectionError(f"❌ Database connection error: {error_msg}")
    except Exception as e:
        raise ConnectionError(f"❌ Unexpected error: {str(e)}")

