# ui/widgets.py
"""Common widgets used across the application UI."""

from kivy.uix.button import Button
from kivy.uix.label import Label
from kivy.uix.widget import Widget
from kivy.graphics import Color, Rectangle, Ellipse
from kivy.properties import ListProperty, BooleanProperty, StringProperty, ObjectProperty, NumericProperty
from kivy.clock import Clock
from datetime import datetime


class RebootButton(Button):
    """Button for rebooting the application."""

    def __init__(self, **kwargs):
        super(RebootButton, self).__init__(**kwargs)
        self.text = "Reboot"
        self.size_hint = (None, None)
        self.size = (100, 40)
        self.background_color = (1, 0.5, 0.5, 1)


class OpenExcelButton(Button):
    """Button for opening Excel in browser."""

    def __init__(self, **kwargs):
        super(OpenExcelButton, self).__init__(**kwargs)
        self.text = "Open Excel in Browser"
        self.size_hint = (None, None)
        self.size = (200, 40)
        self.background_color = (0.2, 0.6, 1, 1)

    def open_excel(self, instance):
        """Opens the Excel file directly in the default browser"""
        print("Opening Excel in default browser")
        # The actual implementation is in services.excel_service
        # This will be bound to the proper function at runtime


class StatusIndicator(Widget):
    """Visual indicator for session status."""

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


class CountdownLabel(Label):
    """Label with live countdown functionality."""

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

    def update_countdown(self, dt):
        # Update seconds remaining
        self.update_seconds_remaining()

        # Update display
        if self.seconds_remaining <= 0:
            self.time_text = "Expired"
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