# ui/cluster_ui.py
"""UI components for cluster buttons."""

from kivy.uix.gridlayout import GridLayout
from kivy.uix.button import Button


class ClusterButtonGrid(GridLayout):
    """Grid for cluster buttons with specified browser type."""

    def __init__(self, browser_type="google", **kwargs):
        super(ClusterButtonGrid, self).__init__(**kwargs)
        self.cols = 2  # 2 columns
        self.spacing = 5
        self.size_hint_y = None
        self.row_default_height = 55
        self.row_force_default = True
        self.browser_type = browser_type

        # Bind to minimum_height for proper scrolling
        self.bind(minimum_height=self.setter('height'))

        # Create buttons for all clusters
        self.create_buttons()

    def create_buttons(self):
        """Create buttons for all clusters with the specified browser type."""
        # Clear existing buttons first
        self.clear_widgets()

        # Define all clusters
        clusters = ["KWC", "KEC", "KCC", "NTWC", "NTEC", "HKWC", "HKEC"]

        # Create a button for each cluster
        for cluster in clusters:
            button_text = f"{cluster}_{self.browser_type.capitalize()}"
            button = Button(text=button_text, size_hint_y=None, height=55)

            # The actual callback will be bound when this component is used
            # This just creates the UI structure
            self.add_widget(button)

    def bind_callbacks(self, callback_function):
        """Bind all buttons to the specified callback function."""
        for child in self.children:
            if isinstance(child, Button):
                # Extract the cluster code from the button text
                cluster_code = child.text.split('_')[0].lower()

                # Bind with cluster_code as argument
                child.bind(on_release=lambda instance, cluster=cluster_code:
                callback_function(instance, cluster, self.browser_type))