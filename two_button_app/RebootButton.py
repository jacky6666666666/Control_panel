from kivy.app import App
from kivy.uix.button import Button
from kivy.uix.boxlayout import BoxLayout

class RebootButton(Button):
    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        self.background_normal = r'C:\Users\320163620\Desktop\block wifi\icon\reboot\bootIcon3.jpg'
        #self.background_down = 'path/to/your/icon_pressed.png'  # Optional: different image when pressed
        #self.text = ""  # If you don't want any text on the button
        self.size_hint = size_hint=(0.11,0.3)
        #self.size = (10, 10)  # Set the size of the button