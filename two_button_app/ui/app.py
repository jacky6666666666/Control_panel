# ui/app.py
"""Main application UI."""

from kivy.app import App
from kivy.uix.boxlayout import BoxLayout
from kivy.uix.anchorlayout import AnchorLayout
from kivy.uix.gridlayout import GridLayout
from kivy.uix.label import Label
from kivy.uix.button import Button
from kivy.uix.togglebutton import ToggleButton
from kivy.uix.widget import Widget
from kivy.uix.scrollview import ScrollView
from kivy.core.window import Window
from kivy.clock import Clock
from kivy.metrics import dp
from datetime import datetime
import threading
import webbrowser

# Import configuration
from two_button_app.config import EXCEL_URL, GOOGLE_HOTKEY_PATH, FIREFOX_HOTKEY_PATH, MAIN_LOGIC_PATH

# Import services
from two_button_app.services.database_service import init_database, load_session_data
from two_button_app.services.excel_service import update_remote_session_status, open_excel_in_browser
from two_button_app.services.external_service import (
    run_reboot_script, run_vbs_script, run_block_wifi_bat,
    run_start_web_bat, run_ahk_script
)

# Import UI components
from two_button_app.ui.remote_status_ui import RemoteSessionStatusGrid
from two_button_app.ui.cluster_ui import ClusterButtonGrid
from two_button_app.ui.widgets import RebootButton, OpenExcelButton

# Import utilities
from two_button_app.utils.date_utils import calculate_time_remaining, get_end_datetimes


class MyApp(App):
    """Main application class."""

    def build(self):
        """Build the application UI."""
        # Initialize database
        init_database()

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

        # Create the remote session status grid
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
        self.open_excel_btn.bind(on_release=self.open_excel)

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

        # Create cluster button grids for each browser type
        self.google_cluster_grid = ClusterButtonGrid(browser_type="google")
        self.firefox_cluster_grid = ClusterButtonGrid(browser_type="firefox")

        # Bind callbacks to buttons
        self.google_cluster_grid.bind_callbacks(self.run_cluster_ahk)
        self.firefox_cluster_grid.bind_callbacks(self.run_cluster_ahk)

        # Add the default cluster to the container
        self.cluster_container.add_widget(self.google_cluster_grid)

        # Add the container to the ScrollView
        scroll_view.add_widget(self.cluster_container)

        # --- ASSEMBLE MAIN LAYOUT ---
        self.main_layout.add_widget(self.reboot_layout)
        self.main_layout.add_widget(session_status_container)
        self.main_layout.add_widget(grid_layout)
        self.main_layout.add_widget(box_layout)
        self.main_layout.add_widget(box_layout_browser)
        self.main_layout.add_widget(scroll_view)

        # Fetch initial session data from database only in a separate thread
        self.update_status_message("Loading session data from database...")
        threading.Thread(target=self.load_from_database_only, daemon=True).start()

        print("Layout built successfully.")
        return self.main_layout

    # --- DATA LOADING METHODS ---

    def load_from_database_only(self):
        """Load session data from database only without accessing Excel."""
        try:
            # Load data from database
            db_data = load_session_data()

            if db_data:
                names, start_dates, end_dates, end_times, active_status, endorsed_by = db_data
                time_remaining = calculate_time_remaining(end_dates, end_times)
                end_datetimes = get_end_datetimes(end_dates, end_times)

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

    # --- UI UPDATE METHODS ---

    def update_status_message(self, message, color=(0.7, 0.7, 0.7, 1)):
        """Update the status message label."""

        def update_ui_callback(dt):
            self.status_label.text = message
            self.status_label.color = color

        Clock.schedule_once(update_ui_callback, 0)

    def update_session_data(self, session_names, activated_status, end_dates, time_remaining,
                            end_times=None, end_datetimes=None, message=None, message_color=None):
        """Callback for when session data is fetched."""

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

    def trigger_update_remote_session(self, instance):
        """Handler for the 'Update Remote Session Status' button."""
        # Show connecting message
        self.update_status_message("Connecting to Excel to update data...", (0.5, 0.5, 0, 1))
        # Use the remote_session_status.update_remote_session_status function
        update_remote_session_status(instance, self.update_session_data)

    def check_toggle_button(self, instance):
        """Handler for browser toggle buttons."""
        # Remove clusters from container
        self.cluster_container.clear_widgets()

        # Add appropriate cluster based on toggle state
        if self.toggle_firefox.state == "down":
            self.cluster_container.add_widget(self.firefox_cluster_grid)
        else:  # Google is selected or default
            self.cluster_container.add_widget(self.google_cluster_grid)

        # Force layout recalculation
        self.cluster_container.height = self.cluster_container.minimum_height

    # --- BUTTON HANDLERS ---

    def run_rebootScript(self, instance):
        print("Rebooting the application...")
        self.update_status_message("Rebooting application...", (1, 0.5, 0, 1))
        run_reboot_script()

    def run_vbs(self, instance):
        print("Running VBS file...")
        run_vbs_script()

    def run_blockWifiBat(self, instance):
        print("Running BAT file...")
        run_block_wifi_bat()

    def run_startWebBat(self, instance):
        print("Running BAT file...")
        run_start_web_bat()

    def open_excel(self, instance):
        """Open Excel in browser."""
        open_excel_in_browser()

    def run_cluster_ahk(self, instance, cluster, browser_type):
        """Run AHK script for a specific cluster."""
        print(f"Running {cluster}.ahk for {browser_type}")
        run_ahk_script(cluster, browser_type)

    def on_button_press_color(self, instance):
        # Change color when button is pressed
        instance.background_color = (0.37, 0.63, 1, 0.4)  # Converted from (95, 160, 255, 0.4)

    def on_button_release_color(self, instance):
        # Change color back when button is released
        instance.background_color = (1, 1, 1, 1)