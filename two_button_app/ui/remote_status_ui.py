# ui/remote_status_ui.py
"""UI components for remote session status."""

from kivy.uix.boxlayout import BoxLayout
from kivy.uix.anchorlayout import AnchorLayout
from kivy.uix.gridlayout import GridLayout
from kivy.uix.label import Label
from kivy.metrics import dp

from two_button_app.config import SESSION_NAME_MAPPING
from two_button_app.ui.widgets import StatusIndicator, CountdownLabel


class RemoteSessionStatusGrid(BoxLayout):
    """Grid to display remote session status with live updates."""

    def __init__(self, **kwargs):
        super(RemoteSessionStatusGrid, self).__init__(**kwargs)
        self.orientation = 'vertical'
        self.spacing = 5
        self.padding = [10, 10]
        self.size_hint_y = None
        self.height = dp(180)  # Fixed height

        # Initialize with standard session names and order
        self.standard_names = ["HKEC", "HKWC", "KCC", "KEC", "KWC", "NTEC", "NTWC"]
        self.session_status = [False] * 7
        self.time_remaining = [""] * 7
        self.expired_status = [False] * 7  # Track expired status
        self.end_datetimes = [None] * 7  # Store end datetimes for live countdown

        # Use the standard names for initial display
        self.session_names = self.standard_names.copy()

        # Create layouts
        self.names_row = BoxLayout(size_hint_y=None, height=dp(40))
        self.status_row = BoxLayout(size_hint_y=None, height=dp(80))
        self.time_row = BoxLayout(size_hint_y=None, height=dp(40))

        # Add rows to the main layout
        self.add_widget(self.names_row)
        self.add_widget(self.status_row)
        self.add_widget(self.time_row)

        # Build initial display
        self.build_status_grid()

    def build_status_grid(self):
        """Build the status grid UI with current data."""
        # Clear existing widgets
        self.names_row.clear_widgets()
        self.status_row.clear_widgets()
        self.time_row.clear_widgets()

        # Add session name labels
        for name in self.session_names:
            self.names_row.add_widget(
                Label(text=name, font_size=16, bold=True)
            )

        # Add status indicators
        for i, name in enumerate(self.session_names):
            # Get status for this session
            status_index = i if i < len(self.session_status) else 0
            status = self.session_status[status_index]

            # Get expired status for this session
            expired_index = i if i < len(self.expired_status) else 0
            expired = self.expired_status[expired_index]

            box = BoxLayout(orientation='vertical', padding=[0, 5])
            indicator = StatusIndicator(active=status, expired=expired)
            status_text = Label(
                text="Active" if status else "Inactive",
                font_size=14
            )

            indicator_layout = AnchorLayout(anchor_x='center', size_hint_y=0.7)
            indicator_layout.add_widget(indicator)

            box.add_widget(indicator_layout)
            box.add_widget(status_text)
            self.status_row.add_widget(box)

        # Add time remaining labels with end_datetime for live countdown
        for i, name in enumerate(self.session_names):
            # Get time, status, and end datetime for this session
            time_index = i if i < len(self.time_remaining) else 0
            status_index = i if i < len(self.session_status) else 0
            datetime_index = i if i < len(self.end_datetimes) else 0

            time_text = self.time_remaining[time_index]
            is_active = self.session_status[status_index]
            end_datetime = self.end_datetimes[datetime_index]

            countdown = CountdownLabel(
                time_text=time_text,
                active=is_active,
                end_datetime=end_datetime
            )
            self.time_row.add_widget(countdown)

    def update_data(self, session_names, activated_status, end_dates, time_remaining, end_times=None,
                    end_datetimes=None):
        """Update grid with new session data."""
        if not session_names:
            # If no new data provided, don't change anything
            return

        # Create a clean data structure to eliminate duplicates
        session_data = {}

        # First process the incoming data and map to standard names
        for i, full_name in enumerate(session_names):
            # Map full session names to short codes
            short_name = SESSION_NAME_MAPPING.get(full_name, full_name)

            # Skip duplicate entries - only keep the first occurrence of each session
            if short_name in session_data:
                continue

            # Get activation status and time remaining for this session
            is_active = activated_status[i] if i < len(activated_status) else False
            time_text = time_remaining[i] if i < len(time_remaining) else ""
            is_expired = "Expired" in time_text  # Check if session has expired

            # Get end datetime if available
            end_datetime = None
            if end_datetimes and i < len(end_datetimes):
                end_datetime = end_datetimes[i]

            # Store in our clean data structure
            session_data[short_name] = {
                'active': is_active,
                'time': time_text,
                'expired': is_expired,
                'end_datetime': end_datetime
            }

        # Now build organized lists in the standard order
        updated_names = []
        updated_status = []
        updated_times = []
        updated_expired = []
        updated_datetimes = []  # Track end datetimes

        # Use our standard name order to maintain consistency
        for name in self.standard_names:
            if name in session_data:
                updated_names.append(name)
                updated_status.append(session_data[name]['active'])
                updated_times.append(session_data[name]['time'])
                updated_expired.append(session_data[name]['expired'])
                updated_datetimes.append(session_data[name]['end_datetime'])

        # Update the instance variables
        self.session_names = updated_names
        self.session_status = updated_status
        self.time_remaining = updated_times
        self.expired_status = updated_expired
        self.end_datetimes = updated_datetimes

        # Rebuild the UI with the clean, deduplicated data
        self.build_status_grid()