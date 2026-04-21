# utils/date_utils.py
"""Date and time utilities for the application."""

from datetime import datetime, timedelta

def parse_excel_date_time(end_date_str, end_time_str):
    """Parse Excel date and time strings into components for datetime object."""
    try:
        # Try to parse date in different formats
        try:
            # First try "DD-MMM-YY" format from Excel (e.g., "12-Mar-26")
            day, month_str, year_short = end_date_str.split('-')
            day = int(day)

            # Convert month string to number
            month_dict = {
                'Jan': 1, 'Feb': 2, 'Mar': 3, 'Apr': 4, 'May': 5, 'Jun': 6,
                'Jul': 7, 'Aug': 8, 'Sep': 9, 'Oct': 10, 'Nov': 11, 'Dec': 12
            }
            month = month_dict.get(month_str, 1)  # Default to January if not found

            # Convert 2-digit year to 4-digit year
            year = 2000 + int(year_short) if len(year_short) == 2 else int(year_short)

        except ValueError:
            # If that fails, try MM/DD/YYYY format
            try:
                month, day, year = map(int, end_date_str.split('/'))
            except ValueError:
                return None, None, None, None, None  # Cannot parse date

        # Parse time (assuming HH:MM format)
        if end_time_str and ':' in end_time_str:
            try:
                hour, minute = map(int, end_time_str.split(':'))
            except ValueError:
                # Default to end of day if invalid time format
                hour, minute = 23, 59
        else:
            # Default to end of day if no valid time
            hour, minute = 23, 59

        return year, month, day, hour, minute
    except Exception as e:
        print(f"Error parsing date/time: {e}")
        return None, None, None, None, None

def calculate_time_remaining(end_dates, end_times):
    """Calculate time remaining for each session."""
    time_remaining = []
    now = datetime.now()

    for i in range(len(end_dates)):
        try:
            # Parse date and time
            end_date_str = end_dates[i] if i < len(end_dates) else ""
            end_time_str = end_times[i] if i < len(end_times) else ""

            # Skip if invalid data
            if not end_date_str:
                time_remaining.append("No end date")
                continue

            # Parse date components
            year, month, day, hour, minute = parse_excel_date_time(end_date_str, end_time_str)
            if year is None:
                time_remaining.append("Invalid date format")
                continue

            # Create datetime object
            try:
                end_datetime = datetime(year, month, day, hour, minute)
            except ValueError as e:
                print(f"Invalid date components: year={year}, month={month}, day={day}, hour={hour}, minute={minute}")
                time_remaining.append(f"Invalid date: {str(e)}")
                continue

            # Calculate difference
            diff = end_datetime - now

            if diff.total_seconds() <= 0:
                time_remaining.append("Expired")
            else:
                days = diff.days
                hours = diff.seconds // 3600
                minutes = (diff.seconds % 3600) // 60

                # Format based on remaining time
                if days > 0:
                    time_remaining.append(f"{days}d {hours}h {minutes}m")
                elif hours > 0:
                    time_remaining.append(f"{hours}h {minutes}m")
                else:
                    time_remaining.append(f"{minutes}m")
        except Exception as e:
            print(f"Error calculating time for entry {i}: {e}")
            time_remaining.append("Invalid date/time")

    return time_remaining

def get_end_datetimes(end_dates, end_times):
    """Get the raw datetime objects for session end times for live countdown."""
    end_datetimes = []

    for i in range(len(end_dates)):
        try:
            # Parse date and time
            end_date_str = end_dates[i] if i < len(end_dates) else ""
            end_time_str = end_times[i] if i < len(end_times) else ""

            # Skip if invalid data
            if not end_date_str:
                end_datetimes.append(None)
                continue

            # Parse date components
            year, month, day, hour, minute = parse_excel_date_time(end_date_str, end_time_str)
            if year is None:
                end_datetimes.append(None)
                continue

            # Create datetime object
            try:
                end_datetime = datetime(year, month, day, hour, minute)
                end_datetimes.append(end_datetime)
            except ValueError:
                end_datetimes.append(None)
                continue

        except Exception as e:
            print(f"Error getting datetime for entry {i}: {e}")
            end_datetimes.append(None)

    return end_datetimes