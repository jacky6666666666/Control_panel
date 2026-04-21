# services/database_service.py
"""Database service for the application."""

import mysql.connector
from mysql.connector import Error
from datetime import datetime

from config import MYSQL_CONFIG

def init_database():
    """Initialize the MySQL database for storing session data."""
    try:
        # Create a connection to MySQL server
        connection = mysql.connector.connect(
            host=MYSQL_CONFIG['host'],
            user=MYSQL_CONFIG['user'],
            password=MYSQL_CONFIG['password']
        )

        # Get a cursor
        cursor = connection.cursor()

        # Create the database if it doesn't exist
        cursor.execute(f"CREATE DATABASE IF NOT EXISTS {MYSQL_CONFIG['database']}")

        # Use the database
        cursor.execute(f"USE {MYSQL_CONFIG['database']}")

        # Check if table exists
        cursor.execute("SHOW TABLES LIKE 'session_data'")
        table_exists = cursor.fetchone() is not None

        if table_exists:
            # Check for needed columns
            cursor.execute("DESCRIBE session_data")
            columns = {row[0] for row in cursor.fetchall()}

            # Add missing columns if needed
            missing_columns = []
            if 'start_date' not in columns:
                missing_columns.append("ADD COLUMN start_date VARCHAR(50) AFTER name")
            if 'end_time' not in columns:
                missing_columns.append("ADD COLUMN end_time VARCHAR(50) AFTER end_date")
            if 'endorsed_by' not in columns:
                missing_columns.append("ADD COLUMN endorsed_by VARCHAR(50) AFTER active")

            # Apply schema updates if needed
            if missing_columns:
                print(f"Upgrading database schema with {len(missing_columns)} new columns")
                for alter_statement in missing_columns:
                    alter_sql = f"ALTER TABLE session_data {alter_statement}"
                    print(f"Executing: {alter_sql}")
                    cursor.execute(alter_sql)
                    connection.commit()
        else:
            # Create table with complete schema
            cursor.execute('''
            CREATE TABLE IF NOT EXISTS session_data (
                name VARCHAR(50) PRIMARY KEY,
                start_date VARCHAR(50),
                end_date VARCHAR(50),
                end_time VARCHAR(50),
                active BOOLEAN,
                endorsed_by VARCHAR(50),
                last_updated TIMESTAMP DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP
            )
            ''')

        connection.commit()
        cursor.close()
        connection.close()
        print(f"MySQL database initialized at {MYSQL_CONFIG['host']}")
        return True
    except Error as e:
        print(f"Error initializing MySQL database: {e}")
        return False

def save_session_data(session_names, start_dates, end_dates, end_times, activated_status, endorsed_by=None):
    """Save session data to MySQL database."""
    try:
        # Connect to MySQL
        connection = mysql.connector.connect(
            host=MYSQL_CONFIG['host'],
            user=MYSQL_CONFIG['user'],
            password=MYSQL_CONFIG['password'],
            database=MYSQL_CONFIG['database']
        )

        cursor = connection.cursor()

        # Check if endorsed_by column exists, if not add it
        cursor.execute("DESCRIBE session_data")
        columns = {row[0] for row in cursor.fetchall()}

        if 'endorsed_by' not in columns:
            cursor.execute("ALTER TABLE session_data ADD COLUMN endorsed_by VARCHAR(50)")
            connection.commit()
            print("Added 'endorsed_by' column to database schema")

        # Insert or update data for each session
        for i, name in enumerate(session_names):
            endorsed = endorsed_by[i] if endorsed_by and i < len(endorsed_by) else ""

            query = '''
            INSERT INTO session_data (name, start_date, end_date, end_time, active, endorsed_by) 
            VALUES (%s, %s, %s, %s, %s, %s)
            ON DUPLICATE KEY UPDATE 
                start_date = %s,
                end_date = %s,
                end_time = %s,
                active = %s,
                endorsed_by = %s
            '''

            cursor.execute(
                query,
                (name, start_dates[i], end_dates[i], end_times[i], int(activated_status[i]), endorsed,
                 start_dates[i], end_dates[i], end_times[i], int(activated_status[i]), endorsed)
            )

        connection.commit()
        cursor.close()
        connection.close()
        print(f"Session data saved to MySQL database: {session_names}")
        return True
    except Error as e:
        print(f"Error saving to MySQL database: {e}")
        return False

def load_session_data():
    """Load session data from MySQL database."""
    try:
        # Connect to MySQL
        connection = mysql.connector.connect(
            host=MYSQL_CONFIG['host'],
            user=MYSQL_CONFIG['user'],
            password=MYSQL_CONFIG['password'],
            database=MYSQL_CONFIG['database']
        )

        cursor = connection.cursor()

        # Check if endorsed_by column exists
        cursor.execute("DESCRIBE session_data")
        columns = {row[0] for row in cursor.fetchall()}

        if 'endorsed_by' in columns:
            cursor.execute('SELECT name, start_date, end_date, end_time, active, endorsed_by FROM session_data')
        else:
            cursor.execute('SELECT name, start_date, end_date, end_time, active FROM session_data')

        rows = cursor.fetchall()
        cursor.close()
        connection.close()

        if not rows:
            print("No session data found in MySQL database")
            return None

        # Process the data
        names = []
        start_dates = []
        end_dates = []
        end_times = []
        active_status = []
        endorsed_by = []

        for row in rows:
            names.append(row[0])
            start_dates.append(row[1] or "")
            end_dates.append(row[2] or "")
            end_times.append(row[3] or "")
            active_status.append(bool(row[4]))
            # Add endorsed_by if available
            if len(row) > 5:
                endorsed_by.append(row[5] or "")
            else:
                endorsed_by.append("")

        print(f"Loaded {len(names)} sessions from MySQL database")
        return names, start_dates, end_dates, end_times, active_status, endorsed_by

    except Error as e:
        print(f"Error loading from MySQL database: {e}")
        return None