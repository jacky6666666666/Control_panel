from kivy.app import App
from kivy.uix.anchorlayout import AnchorLayout
from kivy.uix.button import Button
from kivy.uix.boxlayout import BoxLayout
import subprocess
from pathlib import Path
import sys
import os
from kivy.uix.gridlayout import GridLayout
from kivy.uix.togglebutton import ToggleButton
from kivy.core.window import Window
from kivy.uix.scrollview import ScrollView
from kivy.uix.label import Label
from kivy.uix.widget import Widget
from kivy.graphics import Color, Rectangle, Ellipse
from kivy.clock import Clock
from kivy.properties import ListProperty, BooleanProperty, StringProperty, ObjectProperty, NumericProperty
from kivy.metrics import dp
import threading
import time
from datetime import datetime, timedelta
import webbrowser

# Import from the separate module for remote session status
import remote_session_status

# Paths
Google_hot_key_path = r"C:\Users\320163620\Desktop\block wifi\calling_HA"
Firefox_hot_key_path = r"C:\Users\320163620\Desktop\block wifi\calling_HA\firefox"
main_logic_path = r"C:\Users\320163620\Desktop\block wifi"

# Excel URL
EXCEL_URL = ""

# Session name mapping
SESSION_NAME_MAPPING = {
    "Philips_hkec_ivan & Philips_hkec_rho": "HKEC",
    "Philips_hkwc_ivan & Philips_hkwc_rho": "HKWC",
    "Philips_KCC_ivan & Philips_KCC_rho": "KCC",
    "Philips_KEC_ivan & Philips_KEC_rho": "KEC",
    "Philips_kwc_ivan & Philips_KWC_rho": "KWC",
    "Philips_NTEC_ivan & Philips_NTEC_rho": "NTEC",
    "Philips_NTWC_ivan & Philips_NTWC_rho": "NTWC"
}


class SessionStatusGrid(GridLayout):
    def __init__(self, **kwargs):
        super(SessionStatusGrid, self).__init__(**kwargs)
        self.cols = 4  # Four columns for Name, Status, End Date, and Remaining Time
        self.spacing = [10, 5]  # Space between cells
        self.padding = [10, 10, 10, 10]  # Padding around the grid
        self.size_hint_y = None  # Don't automatically expand height
        self.bind(minimum_height=self.setter('height'))  # Bind to minimum height

        # Initialize data storage
        self.session_names = []
        self.activated_status = []
        self.end_dates = []
        self.time_remaining = []

        # Initial rows (just header)
        self.rows = 1

        # Build header
        self.build_header()

    def build_header(self):
        # Add header row
        headers = ["Session Name", "Status", "End Date", "Remaining Time"]
        for header in headers:
            lbl = Label(
                text=header,
                bold=True,
                size_hint_y=None,
                height=40,
                color=(0.9, 0.9, 0.9, 1)
            )
            self.add_widget(lbl)

    def update_data(self, session_names, activated_status, end_dates, time_remaining):
        # Map the full session names to their shorter versions
        mapped_names = []
        for name in session_names:
            mapped_name = SESSION_NAME_MAPPING.get(name, name)
            mapped_names.append(mapped_name)

        # Store the new data
        self.session_names = mapped_names if mapped_names else []
        self.activated_status = activated_status if activated_status else []
        self.end_dates = end_dates if end_dates else []
        self.time_remaining = time_remaining if time_remaining else []

        # Update the grid with new data
        self.clear_widgets()  # Clear all widgets including header

        # Calculate total rows needed (data rows + header)
        data_rows = max(1, len(self.session_names))  # At least 1 for "No data" message
        self.rows = data_rows + 1  # +1 for header row

        # Rebuild the grid
        self.build_header()
        self.populate_data_rows()

    def populate_data_rows(self):
        # If no data, show a message
        if not self.session_names:
            # Create a "no data" message that spans all columns
            for i in range(self.cols):
                if i == 0:  # First column shows the message
                    self.add_widget(Label(
                        text="No session data available",
                        size_hint_y=None,
                        height=40,
                        color=(0.7, 0.7, 0.7, 1)
                    ))
                else:  # Other columns are empty
                    self.add_widget(Label(
                        text="",
                        size_hint_y=None,
                        height=40
                    ))
            return

        # Add data rows
        for i in range(len(self.session_names)):
            # Name column
            self.add_widget(Label(
                text=self.session_names[i],
                size_hint_y=None,
                height=40,
                halign='left',
                color=(1, 1, 1, 1)
            ))

            # Status column
            status_active = i < len(self.activated_status) and self.activated_status[i]
            status_text = "Active" if status_active else "Inactive"
            status_color = (0, 0.7, 0, 1) if status_active else (0.7, 0, 0, 1)

            self.add_widget(Label(
                text=status_text,
                size_hint_y=None,
                height=40,
                color=status_color
            ))

            # End date column
            end_date = self.end_dates[i] if i < len(self.end_dates) else ""
            self.add_widget(Label(
                text=end_date,
                size_hint_y=None,
                height=40,
                color=(0.9, 0.9, 0.9, 1)
            ))

            # Time remaining column
            time_text = self.time_remaining[i] if i < len(self.time_remaining) else ""
            time_color = (1, 1, 1, 1)  # Default color

            if "Expired" in time_text:
                time_color = (0.8, 0, 0, 1)  # Red for expired
                #self.status_color = (0.8, 0, 0, 1)
                #self.status_text = "Inactive"


            elif "d" in time_text:  # Has days
                time_color = (0, 0.7, 0, 1)  # Green for plenty of time
            elif "h" in time_text:  # Has hours but no days
                time_color = (0.9, 0.7, 0, 1)  # Yellow/orange for hours
            elif "m" in time_text:  # Just minutes
                time_color = (0.9, 0.5, 0, 1)  # Darker orange for minutes

            self.add_widget(Label(
                text=time_text,
                size_hint_y=None,
                height=40,
                color=time_color
            ))


# RebootButton implementation
class RebootButton(Button):
    def __init__(self, **kwargs):
        super(RebootButton, self).__init__(**kwargs)
        self.text = "Reboot"
        self.size_hint = (None, None)
        self.size = (100, 40)
        self.background_color = (1, 0.5, 0.5, 1)


# Status Indicator widget
class StatusIndicator(Widget):
    color = ListProperty([1, 0, 0, 1])  # Default to red (inactive)
    active = BooleanProperty(False)
    expired = BooleanProperty(False)  # Added expired property

    def __init__(self, active=False, expired=False, **kwargs):
        super(StatusIndicator, self).__init__(**kwargs)
        self.active = active
        self.expired = expired
        self.update_color()
        self.size_hint = (None, None)
        self.size = (40, 40)
        self.bind(pos=self.update_ellipse, size=self.update_ellipse)
        self.bind(active=self.update_color)
        self.bind(expired=self.update_color)

    def update_ellipse(self, *args):
        self.canvas.clear()
        with self.canvas:
            Color(*self.color)
            # Draw the bulb
            Ellipse(pos=self.pos, size=self.size)
            # Draw the base of the bulb
            base_width = self.width * 0.6
            base_height = self.height * 0.2
            base_x = self.x + (self.width - base_width) / 2
            base_y = self.y
            Rectangle(pos=(base_x, base_y), size=(base_width, base_height))

    def update_color(self, *args):
        # Set color based on expired and active state
        if self.expired:
            self.color = [1, 0, 0, 1]  # Red for expired, overrides active
        else:
            self.color = [0, 1, 0, 1] if self.active else [1, 0, 0, 1]  # Green if active, red if not

        self.update_ellipse()

    def update_active(self, value):
        self.active = value
        self.update_color()

    def update_expired(self, value):
        self.expired = value
        self.update_color()


# MODIFIED: Countdown Timer Label with live updating
class CountdownLabel(Label):
    time_text = StringProperty("")
    active = BooleanProperty(False)
    # ADDED: New properties to store end time
    end_datetime = ObjectProperty(None)  # The target end time
    seconds_remaining = NumericProperty(0)  # Seconds remaining for countdown

    def __init__(self, **kwargs):
        self.time_text = kwargs.pop('time_text', "")
        self.active = kwargs.pop('active', False)
        self.end_datetime = kwargs.pop('end_datetime', None)
        super(CountdownLabel, self).__init__(**kwargs)
        self.font_size = 14

        # ADDED: Calculate seconds remaining if we have an end datetime
        self.update_seconds_remaining()

        # Start the countdown
        self.update_display()

        # ADDED: Schedule periodic updates if active and has valid end time
        if self.active and self.end_datetime:
            Clock.schedule_interval(self.update_countdown, 1)  # Update every second

    def on_time_text(self, instance, value):
        self.update_display()

    def on_active(self, instance, value):
        self.update_display()

        # ADDED: Start/stop the timer based on active status
        if value and self.end_datetime:
            Clock.schedule_interval(self.update_countdown, 1)
        else:
            Clock.unschedule(self.update_countdown)

    def on_end_datetime(self, instance, value):
        # ADDED: Update seconds remaining when end datetime changes
        self.update_seconds_remaining()
        self.update_display()

        # Restart timer if needed
        if self.active and value:
            Clock.unschedule(self.update_countdown)  # Clear any existing timer
            Clock.schedule_interval(self.update_countdown, 1)  # Update every second

    # ADDED: Method to calculate seconds remaining
    def update_seconds_remaining(self, *args):
        if not self.end_datetime:
            self.seconds_remaining = 0
            return

        now = datetime.now()
        diff = self.end_datetime - now

        # If expired, set to 0 and don't continue counting
        if diff.total_seconds() <= 0:
            self.seconds_remaining = 0
            Clock.unschedule(self.update_countdown)
        else:
            self.seconds_remaining = int(diff.total_seconds())

    # ADDED: Live countdown update method
    def update_countdown(self, dt):
        # Update seconds remaining
        self.update_seconds_remaining()

        # Update display
        if self.seconds_remaining <= 0:
            self.time_text = "Expired"
            #self.status_color = (0.8, 0, 0, 1)
            #self.status_text = "Inactive"
            #StatusIndicator.update_expired(self, self.)



        else:
            # Format time nicely
            days = self.seconds_remaining // 86400
            hours = (self.seconds_remaining % 86400) // 3600
            minutes = (self.seconds_remaining % 3600) // 60
            seconds = self.seconds_remaining % 60

            if days > 0:
                self.time_text = f"{days}d {hours}h {minutes}m"
            elif hours > 0:
                self.time_text = f"{hours}h {minutes}m"
            elif minutes > 0:
                self.time_text = f"{minutes}m {seconds}s"
            else:
                self.time_text = f"{seconds}s"

        self.update_display()
        return True

    def update_display(self):
        if not self.active:
            self.text = "Inactive"
            self.color = [0.7, 0.7, 0.7, 1]  # Gray
            return

        if not self.time_text:
            self.text = "No data"
            self.color = [0.7, 0.7, 0.7, 1]  # Gray
            return

        self.text = self.time_text

        # Set color based on content
        if "Expired" in self.time_text:
            self.color = [1, 0, 0, 1]  # Red
        elif "d " in self.time_text:  # Has days
            self.color = [0, 0.7, 0, 1]  # Green
        elif "h " in self.time_text:  # Has hours but no days
            self.color = [1, 0.5, 0, 1]  # Orange
        else:  # Minutes only
            self.color = [1, 0.3, 0.3, 1]  # Light red


# Remote Session Status Grid - Completely redesigned and modified for live countdown
class RemoteSessionStatusGrid(BoxLayout):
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
        self.end_datetimes = [None] * 7  # ADDED: Store end datetimes for live countdown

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

        # MODIFIED: Add time remaining labels with end_datetime for live countdown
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
                end_datetime=end_datetime  # Pass the end datetime for live countdown
            )
            self.time_row.add_widget(countdown)

    def update_data(self, session_names, activated_status, end_dates, time_remaining, end_times=None,
                    end_datetimes=None):
        """Update grid with new session data"""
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

            # ADDED: Get end datetime if available
            end_datetime = None
            if end_datetimes and i < len(end_datetimes):
                end_datetime = end_datetimes[i]

            # Store in our clean data structure
            session_data[short_name] = {
                'active': is_active,
                'time': time_text,
                'expired': is_expired,
                'end_datetime': end_datetime  # ADDED: Include end_datetime
            }

        # Now build organized lists in the standard order
        updated_names = []
        updated_status = []
        updated_times = []
        updated_expired = []
        updated_datetimes = []  # ADDED: Track end datetimes

        # Use our standard name order to maintain consistency
        for name in self.standard_names:
            if name in session_data:
                updated_names.append(name)
                updated_status.append(session_data[name]['active'])
                updated_times.append(session_data[name]['time'])
                updated_expired.append(session_data[name]['expired'])
                updated_datetimes.append(session_data[name]['end_datetime'])  # ADDED: Add end datetime

        # Update the instance variables
        self.session_names = updated_names
        self.session_status = updated_status
        self.time_remaining = updated_times
        self.expired_status = updated_expired
        self.end_datetimes = updated_datetimes  # ADDED: Update end datetimes

        # Rebuild the UI with the clean, deduplicated data
        self.build_status_grid()


# Button to open Excel directly
class OpenExcelButton(Button):
    def __init__(self, **kwargs):
        super(OpenExcelButton, self).__init__(**kwargs)
        self.text = "Open Excel in Browser"
        self.size_hint = (None, None)
        self.size = (200, 40)
        self.background_color = (0.2, 0.6, 1, 1)

    def open_excel(self, instance):
        """Opens the Excel file directly in the default browser"""
        print("Opening Excel in default browser")
        webbrowser.open(EXCEL_URL)


class MyApp(App):
    def build(self):
        # Initialize database
        remote_session_status.init_database()

        Window.size = (800, 900)
        self.icon = r'C:\Users\320163620\Desktop'

        self.main_layout = BoxLayout(padding=30, orientation='vertical', spacing=10)

        # --- REBOOT BUTTON SECTION ---
        self.reboot_layout = BoxLayout(size_hint=(1, None), height=50, orientation='horizontal')
        spacer = Widget(size_hint=(1, 1))
        self.reboot_layout.add_widget(spacer)

        btn_reboot = RebootButton()
        btn_reboot.bind(on_release=self.run_rebootScript)
        self.reboot_layout.add_widget(btn_reboot)

        # --- REMOTE SESSION STATUS SECTION ---
        session_status_container = BoxLayout(
            orientation='vertical',
            size_hint=(1, None),
            height=dp(300),
            spacing=10
        )

        session_status_title = Label(
            text="Remote Session Status",
            font_size=20,
            bold=True,
            size_hint=(1, None),
            height=40
        )

        # Create the remote session status grid with the new implementation
        self.session_status_grid = RemoteSessionStatusGrid()

        # Create status update controls
        status_controls = BoxLayout(
            orientation='horizontal',
            size_hint=(1, None),
            height=dp(50),
            spacing=10
        )

        # Status message label
        self.status_label = Label(
            text="",
            size_hint=(1, None),
            height=dp(30),
            color=(0.7, 0.7, 0.7, 1)
        )

        # Button to update status
        btn_remote = Button(
            text='Update Remote Session status',
            size_hint=(0.7, 1),
            background_color=(0.2, 0.7, 0.3, 1)
        )
        btn_remote.bind(on_release=self.trigger_update_remote_session)

        # Excel button
        self.open_excel_btn = OpenExcelButton(size_hint=(0.3, 1))
        self.open_excel_btn.bind(on_release=self.open_excel_btn.open_excel)

        status_controls.add_widget(btn_remote)
        status_controls.add_widget(self.open_excel_btn)

        session_status_container.add_widget(session_status_title)
        session_status_container.add_widget(self.session_status_grid)
        session_status_container.add_widget(status_controls)
        session_status_container.add_widget(self.status_label)

        # --- MAIN CONTROLS SECTION ---
        grid_layout = GridLayout(cols=1, row_default_height=60, size_hint=(1, None), height=dp(150))

        # Button to open the vbs file
        btn_vbs = Button(text='never connect to Philips wifi', size_hint=(1, .7))
        btn_vbs.bind(on_release=self.run_vbs)
        grid_layout.add_widget(btn_vbs)

        # Button to open the bat file
        btn_stop = Button(text='stop the program', size_hint=(.6, .6), padding=20)
        btn_stop.bind(on_release=self.run_blockWifiBat)
        grid_layout.add_widget(btn_stop)

        # --- HA TOKENS SECTION ---
        box_layout = BoxLayout(size_hint=(1, None), height=dp(50))

        # HA Tokens button
        btn_ha = Button(
            text='HA Tokens',
            size_hint=(1, 1),
            background_color=(255, 255, 255, 1),
            color=(1, 0, 0, 1)
        )
        btn_ha.bind(on_press=self.run_startWebBat)
        btn_ha.bind(on_press=self.on_button_press_color)
        btn_ha.bind(on_release=self.on_button_release_color)
        box_layout.add_widget(btn_ha)

        # --- BROWSER SELECTION SECTION ---
        box_layout_browser = BoxLayout(size_hint=(1, None), height=dp(50))

        # Browser toggle buttons
        self.toggle_google = ToggleButton(text='Google', group='browser', state='down')
        self.toggle_google.bind(on_press=self.check_toggle_button)

        self.toggle_firefox = ToggleButton(text='Firefox', group='browser')
        self.toggle_firefox.bind(on_press=self.check_toggle_button)

        box_layout_browser.add_widget(self.toggle_google)
        box_layout_browser.add_widget(self.toggle_firefox)

        # --- CLUSTER BUTTONS SECTION ---
        # Create a ScrollView to contain the cluster buttons
        scroll_view = ScrollView(
            size_hint=(1, 1),
            do_scroll_x=False,
            do_scroll_y=True,
            bar_width=10  # Make scrollbar more visible
        )

        # Container for all cluster layouts
        self.cluster_container = BoxLayout(
            orientation='vertical',
            size_hint_y=None,
            spacing=5
        )
        self.cluster_container.bind(minimum_height=self.cluster_container.setter('height'))

        # Create all the buttons for the clusters
        self.create_cluster_buttons()

        # Add the default cluster to the container
        self.cluster_container.add_widget(self.grid_layout_cluster_default)

        # Add the container to the ScrollView
        scroll_view.add_widget(self.cluster_container)

        # --- ASSEMBLE MAIN LAYOUT ---
        self.main_layout.add_widget(self.reboot_layout)
        self.main_layout.add_widget(session_status_container)
        self.main_layout.add_widget(grid_layout)
        self.main_layout.add_widget(box_layout)
        self.main_layout.add_widget(box_layout_browser)
        self.main_layout.add_widget(scroll_view)

        # MODIFIED: Fetch initial session data from database only (not Excel) in a separate thread
        self.update_status_message("Loading session data from database...")
        threading.Thread(target=self.load_from_database_only, daemon=True).start()

        print("Layout built successfully.")
        return self.main_layout

    # ADDED: New method to load from database only (no Excel fetch)
    def load_from_database_only(self):
        """Load session data from database only without accessing Excel"""
        try:
            # Load data from database
            db_data = remote_session_status.load_session_data()

            if db_data:
                names, start_dates, end_dates, end_times, active_status, endorsed_by = db_data
                time_remaining = remote_session_status.calculate_time_remaining(end_dates, end_times)
                end_datetimes = remote_session_status.get_end_datetimes(end_dates, end_times)

                # Update UI with database data
                self.update_session_data(
                    names, active_status, end_dates, time_remaining, end_times, end_datetimes,
                    "Data loaded from database", (0, 0.5, 0.7, 1)
                )
            else:
                self.update_status_message("No data found in database. Please press 'Update Remote Session status'.",
                                           (1, 0.5, 0, 1))
        except Exception as e:
            self.update_status_message(f"Error loading data from database: {e}", (1, 0, 0, 1))

    def create_cluster_buttons(self):
        # Create grid layout for Google buttons (default cluster) - 2 columns
        self.grid_layout_cluster_default = GridLayout(
            cols=2,  # Change to 2 columns
            spacing=5,
            size_hint_y=None,
            row_default_height=55,
            row_force_default=True
        )
        # Set height dynamically based on number of rows
        self.grid_layout_cluster_default.bind(minimum_height=self.grid_layout_cluster_default.setter('height'))

        # Create grid layout for Google buttons (hidden cluster) - 2 columns
        self.grid_layout_cluster = GridLayout(
            cols=2,  # Change to 2 columns
            spacing=5,
            size_hint_y=None,
            row_default_height=55,
            row_force_default=True
        )
        self.grid_layout_cluster.bind(minimum_height=self.grid_layout_cluster.setter('height'))

        # Create grid layout for Firefox buttons - 2 columns
        self.grid_layout_cluster_firefox = GridLayout(
            cols=2,  # Change to 2 columns
            spacing=5,
            size_hint_y=None,
            row_default_height=55,
            row_force_default=True
        )
        self.grid_layout_cluster_firefox.bind(minimum_height=self.grid_layout_cluster_firefox.setter('height'))

        # Google buttons (default cluster) - now in 2 columns
        self.btn_kwcAHK1 = Button(text='KWC_Google', size_hint_y=None, height=55)
        self.btn_kwcAHK1.bind(on_release=self.run_kwcAHK)
        self.grid_layout_cluster_default.add_widget(self.btn_kwcAHK1)

        self.btn_kecAHK1 = Button(text='KEC_Google', size_hint_y=None, height=55)
        self.btn_kecAHK1.bind(on_release=self.run_kecAHK)
        self.grid_layout_cluster_default.add_widget(self.btn_kecAHK1)

        self.btn_kccAHK1 = Button(text='KCC_Google', size_hint_y=None, height=55)
        self.btn_kccAHK1.bind(on_release=self.run_kccAHK)
        self.grid_layout_cluster_default.add_widget(self.btn_kccAHK1)

        self.btn_ntwcAHK1 = Button(text='NTWC_Google', size_hint_y=None, height=55)
        self.btn_ntwcAHK1.bind(on_release=self.run_ntwcAHK)
        self.grid_layout_cluster_default.add_widget(self.btn_ntwcAHK1)

        self.btn_ntecAHK1 = Button(text='NTEC_Google', size_hint_y=None, height=55)
        self.btn_ntecAHK1.bind(on_release=self.run_ntecAHK)
        self.grid_layout_cluster_default.add_widget(self.btn_ntecAHK1)

        self.btn_hkwcAHK1 = Button(text='HKWC_Google', size_hint_y=None, height=55)
        self.btn_hkwcAHK1.bind(on_release=self.run_hkwcAHK)
        self.grid_layout_cluster_default.add_widget(self.btn_hkwcAHK1)

        self.btn_hkecAHK1 = Button(text='HKEC_Google', size_hint_y=None, height=55)
        self.btn_hkecAHK1.bind(on_release=self.run_hkecAHK)
        self.grid_layout_cluster_default.add_widget(self.btn_hkecAHK1)

        # Google buttons (hidden cluster) - now in 2 columns
        self.btn_kwcAHK = Button(text='KWC_Google', size_hint_y=None, height=55)
        self.btn_kwcAHK.bind(on_release=self.run_kwcAHK)
        self.grid_layout_cluster.add_widget(self.btn_kwcAHK)

        self.btn_kecAHK = Button(text='KEC_Google', size_hint_y=None, height=55)
        self.btn_kecAHK.bind(on_release=self.run_kecAHK)
        self.grid_layout_cluster.add_widget(self.btn_kecAHK)

        self.btn_kccAHK = Button(text='KCC_Google', size_hint_y=None, height=55)
        self.btn_kccAHK.bind(on_release=self.run_kccAHK)
        self.grid_layout_cluster.add_widget(self.btn_kccAHK)

        self.btn_ntwcAHK = Button(text='NTWC_Google', size_hint_y=None, height=55)
        self.btn_ntwcAHK.bind(on_release=self.run_ntwcAHK)
        self.grid_layout_cluster.add_widget(self.btn_ntwcAHK)

        self.btn_ntecAHK = Button(text='NTEC_Google', size_hint_y=None, height=55)
        self.btn_ntecAHK.bind(on_release=self.run_ntecAHK)
        self.grid_layout_cluster.add_widget(self.btn_ntecAHK)

        self.btn_hkwcAHK = Button(text='HKWC_Google', size_hint_y=None, height=55)
        self.btn_hkwcAHK.bind(on_release=self.run_hkwcAHK)
        self.grid_layout_cluster.add_widget(self.btn_hkwcAHK)

        self.btn_hkecAHK = Button(text='HKEC_Google', size_hint_y=None, height=55)
        self.btn_hkecAHK.bind(on_release=self.run_hkecAHK)
        self.grid_layout_cluster.add_widget(self.btn_hkecAHK)

        # Firefox buttons - now in 2 columns
        self.btn_kwcAHK_firefox = Button(text='KWC_Firefox', size_hint_y=None, height=55)
        self.btn_kwcAHK_firefox.bind(on_release=self.run_kwcAHK_firefox)
        self.grid_layout_cluster_firefox.add_widget(self.btn_kwcAHK_firefox)

        self.btn_kecAHK_firefox = Button(text='KEC_Firefox', size_hint_y=None, height=55)
        self.btn_kecAHK_firefox.bind(on_release=self.run_kecAHK_firefox)
        self.grid_layout_cluster_firefox.add_widget(self.btn_kecAHK_firefox)

        self.btn_kccAHK_firefox = Button(text='KCC_Firefox', size_hint_y=None, height=55)
        self.btn_kccAHK_firefox.bind(on_release=self.run_kccAHK_firefox)
        self.grid_layout_cluster_firefox.add_widget(self.btn_kccAHK_firefox)

        self.btn_ntwcAHK_firefox = Button(text='NTWC_Firefox', size_hint_y=None, height=55)
        self.btn_ntwcAHK_firefox.bind(on_release=self.run_ntwcAHK_firefox)
        self.grid_layout_cluster_firefox.add_widget(self.btn_ntwcAHK_firefox)

        self.btn_ntecAHK_firefox = Button(text='NTEC_Firefox', size_hint_y=None, height=55)
        self.btn_ntecAHK_firefox.bind(on_release=self.run_ntecAHK_firefox)
        self.grid_layout_cluster_firefox.add_widget(self.btn_ntecAHK_firefox)

        self.btn_hkwcAHK_firefox = Button(text='HKWC_Firefox', size_hint_y=None, height=55)
        self.btn_hkwcAHK_firefox.bind(on_release=self.run_hkwcAHK_firefox)
        self.grid_layout_cluster_firefox.add_widget(self.btn_hkwcAHK_firefox)

        self.btn_hkecAHK_firefox = Button(text='HKEC_Firefox', size_hint_y=None, height=55)
        self.btn_hkecAHK_firefox.bind(on_release=self.run_hkecAHK_firefox)
        self.grid_layout_cluster_firefox.add_widget(self.btn_hkecAHK_firefox)

    def update_status_message(self, message, color=(0.7, 0.7, 0.7, 1)):
        """Update the status message label"""

        def update_ui_callback(dt):
            self.status_label.text = message
            self.status_label.color = color

        Clock.schedule_once(update_ui_callback, 0)

    # MODIFIED: Added end_times and end_datetimes parameters
    def update_session_data(self, session_names, activated_status, end_dates, time_remaining,
                            end_times=None, end_datetimes=None, message=None, message_color=None):
        """Callback for when session data is fetched"""

        # Update the UI on the main thread
        def update_ui_callback(dt):
            # Update session grid if we have data
            if session_names is not None and activated_status is not None:
                self.session_status_grid.update_data(session_names, activated_status, end_dates,
                                                     time_remaining, end_times, end_datetimes)

            # Update status message if provided
            if message:
                self.update_status_message(message, message_color or (0, 0.7, 0, 1))
            elif session_names:
                # Default message if data was received but no message provided
                self.update_status_message(
                    f"Session data updated at {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
                    (0, 0.7, 0, 1)
                )

        Clock.schedule_once(update_ui_callback, 0)

    # MODIFIED: This function is no longer used at startup - only called manually
    def fetch_session_data(self):
        """Fetch session data in a background thread"""
        try:
            # Use the remote_session_status.fetch_session_data function
            remote_session_status.fetch_session_data(self.update_session_data)
        except Exception as e:
            self.update_status_message(f"Error fetching data: {e}", (1, 0, 0, 1))

    # MODIFIED: Updated to show "Connecting to Excel" message
    def trigger_update_remote_session(self, instance):
        """Handler for the 'Update Remote Session Status' button"""
        # Show connecting message
        self.update_status_message("Connecting to Excel to update data...", (0.5, 0.5, 0, 1))
        # Use the remote_session_status.update_remote_session_status function
        remote_session_status.update_remote_session_status(instance, self.update_session_data)

    def run_rebootScript(self, instance):
        print("rebooting the application...")
        self.update_status_message("Rebooting application...", (1, 0.5, 0, 1))
        rebootScript = os.path.join(main_logic_path, r'reboot_app_script\reboot_script.bat')
        subprocess.Popen(['cmd', '/c', rebootScript], shell=True)

    def run_vbs(self, instance):
        print("Running VBS file...")
        startVBS = os.path.join(main_logic_path, r"hide_disconnect_redirect_ver3.vbs")
        subprocess.Popen(['cscript', startVBS], shell=True)

    def run_blockWifiBat(self, instance):
        print("Running BAT file...")
        startBlockWifiBat = os.path.join(main_logic_path, r"shutdown_disconnect_redirect_ver3.bat")
        subprocess.Popen(['cmd', '/c', startBlockWifiBat], shell=True)

    def run_startWebBat(self, instance):
        print("Running BAT file...")
        startWebBat = os.path.join(main_logic_path, r"start_webLink.bat")
        subprocess.Popen(['cmd', '/c', startWebBat], shell=True)

    def run_kwcAHK(self, instance):
        print("running kwc.ahk")
        ahk_script = os.path.join(Google_hot_key_path, "kwc.ahk")
        subprocess.Popen(["autohotkey", ahk_script], shell=True)

    def run_kecAHK(self, instance):
        print("running kec.ahk")
        ahk_script = os.path.join(Google_hot_key_path, "kec.ahk")
        subprocess.Popen(["autohotkey", ahk_script], shell=True)

    def run_kccAHK(self, instance):
        print("running kcc.ahk")
        ahk_script = os.path.join(Google_hot_key_path, "kcc.ahk")
        subprocess.Popen(["autohotkey", ahk_script], shell=True)

    def run_ntwcAHK(self, instance):
        print("running ntwc.ahk")
        ahk_script = os.path.join(Google_hot_key_path, "ntwc.ahk")
        subprocess.Popen(["autohotkey", ahk_script], shell=True)

    def run_ntecAHK(self, instance):
        print("running ntec.ahk")
        ahk_script = os.path.join(Google_hot_key_path, "ntec.ahk")
        subprocess.Popen(["autohotkey", ahk_script], shell=True)

    def run_hkwcAHK(self, instance):
        print("running hkwc.ahk")
        ahk_script = os.path.join(Google_hot_key_path, "hkwc.ahk")
        subprocess.Popen(["autohotkey", ahk_script], shell=True)


    def run_hkecAHK(self, instance):
        print("running hkec.ahk")
        ahk_script = os.path.join(Google_hot_key_path, "hkec.ahk")
        subprocess.Popen(["autohotkey", ahk_script], shell=True)

    def run_hkecAHK_firefox(self, instance):
        print("running hkec_firefox.ahk")
        ahk_script = os.path.join(Firefox_hot_key_path, "hkec_firefox.ahk")
        subprocess.Popen(["autohotkey", ahk_script], shell=True)

    def run_hkwcAHK_firefox(self, instance):
        print("running hkwc_firefox.ahk")
        ahk_script = os.path.join(Firefox_hot_key_path, "hkwc_firefox.ahk")
        subprocess.Popen(["autohotkey", ahk_script], shell=True)

    def run_kecAHK_firefox(self, instance):
        print("running kec_firefox.ahk")
        ahk_script = os.path.join(Firefox_hot_key_path, "kec_firefox.ahk")
        subprocess.Popen(["autohotkey", ahk_script], shell=True)

    def run_kwcAHK_firefox(self, instance):
        print("running kwc_firefox.ahk")
        ahk_script = os.path.join(Firefox_hot_key_path, "kwc_firefox.ahk")
        subprocess.Popen(["autohotkey", ahk_script], shell=True)

    def run_kccAHK_firefox(self, instance):
        print("running kcc_firefox.ahk")
        ahk_script = os.path.join(Firefox_hot_key_path, "kcc_firefox.ahk")
        subprocess.Popen(["autohotkey", ahk_script], shell=True)

    def run_ntecAHK_firefox(self, instance):
        print("running ntec_firefox.ahk")
        ahk_script = os.path.join(Firefox_hot_key_path, "ntec_firefox.ahk")
        subprocess.Popen(["autohotkey", ahk_script], shell=True)

    def run_ntwcAHK_firefox(self, instance):
        print("running ntwc_firefox.ahk")
        ahk_script = os.path.join(Firefox_hot_key_path, "ntwc_firefox.ahk")
        subprocess.Popen(["autohotkey", ahk_script], shell=True)

    def check_toggle_button(self, instance):
        # Remove default cluster
        if self.grid_layout_cluster_default in self.cluster_container.children:
            self.cluster_container.remove_widget(self.grid_layout_cluster_default)

        # Remove other clusters if present
        if self.grid_layout_cluster in self.cluster_container.children:
            self.cluster_container.remove_widget(self.grid_layout_cluster)

        if self.grid_layout_cluster_firefox in self.cluster_container.children:
            self.cluster_container.remove_widget(self.grid_layout_cluster_firefox)

        # Add appropriate cluster based on toggle state
        if self.toggle_firefox.state == "down":
            self.cluster_container.add_widget(self.grid_layout_cluster_firefox)
        else:  # Google is selected or default
            self.cluster_container.add_widget(self.grid_layout_cluster)

        # Force layout recalculation
        self.cluster_container.height = self.cluster_container.minimum_height

    def on_button_press_color(self, instance):
        # Change color when button is pressed
        instance.background_color = (0.37, 0.63, 1, 0.4)  # Converted from (95, 160, 255, 0.4)

    def on_button_release_color(self, instance):
        # Change color back when button is released
        instance.background_color = (1, 1, 1, 1)


if __name__ == '__main__':
    print("Starting the app...")
    MyApp().run()
    print("App has exited.")