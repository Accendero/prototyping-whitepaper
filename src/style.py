from tkinter import ttk

class StyleManager:
    """Manages the visual styling of the application widgets."""

    def __init__(self, master):
        self.style = ttk.Style(master)
        self.style.theme_use("clam")  # A modern, clean theme to build upon
        self._define_colors()
        self._configure_styles()

    def _define_colors(self):
        """Defines the color palette based on the wireframe."""
        self.colors = {
            "primary": "#2196f3",
            "primary_dark": "#1976d2",
            "secondary": "#37474f",
            "secondary_dark": "#263238",
            "white": "#ffffff",
            "light_gray": "#eceff1",
            "medium_gray": "#b0bec5",
            "dark_gray": "#78909c",
            "text_dark": "#263238",
            "success": "#4caf50",
            "success_dark": "#388e3c",
            "warning": "#ff9800",
            "error": "#f44336",
            "info_bg": "#e3f2fd",
            "row_alt": "#f5f7fa",
        }

    def _configure_styles(self):
        """Configures ttk styles for various widgets."""
        # --- General Widget Configurations ---
        self.style.configure("TFrame", background=self.colors["white"])
        self.style.configure("TLabel", background=self.colors["white"], foreground=self.colors["text_dark"], font=("Arial", 10))
        self.style.configure("TLabelFrame", background=self.colors["white"], bordercolor=self.colors["medium_gray"], font=("Arial", 12, "bold"))
        self.style.configure("TLabelFrame.Label", background=self.colors["white"], foreground=self.colors["text_dark"])

        # --- Button Styles ---
        self.style.configure("TButton",
                             font=("Arial", 10, "bold"),
                             padding=(10, 5),
                             borderwidth=1,
                             relief="raised")
        self.style.map("TButton",
                       foreground=[("!active", self.colors["white"])],
                       background=[("!active", self.colors["primary"]), ("active", self.colors["primary_dark"])],
                       bordercolor=[("!active", self.colors["primary_dark"])])

        self.style.configure("Secondary.TButton",
                             background=self.colors["dark_gray"],
                             bordercolor="#6a7b83")
        self.style.map("Secondary.TButton",
                       background=[("active", "#5a6870")])

        self.style.configure("Success.TButton",
                             background=self.colors["success"],
                             bordercolor=self.colors["success_dark"])
        self.style.map("Success.TButton",
                       background=[("active", self.colors["success_dark"])])

        # --- Treeview Style ---
        self.style.configure("Treeview",
                             background=self.colors["white"],
                             fieldbackground=self.colors["white"],
                             foreground=self.colors["text_dark"],
                             rowheight=28,
                             font=("Arial", 10))
        self.style.configure("Treeview.Heading",
                             background=self.colors["secondary"],
                             foreground=self.colors["white"],
                             font=("Arial", 11, "bold"),
                             padding=8)
        self.style.map("Treeview.Heading",
                       background=[("active", self.colors["secondary_dark"])])

        # Define tags for alternating row colors
        self.style.configure("oddrow", background=self.colors["row_alt"])
        self.style.configure("evenrow", background=self.colors["white"])

        # --- Frame Styles ---
        self.style.configure("Header.TFrame", background=self.colors["secondary"])
        self.style.configure("Nav.TFrame", background=self.colors["secondary_dark"])
        self.style.configure("Nav.Active.TFrame", background=self.colors["primary"])
        self.style.configure("Subtitle.TFrame", background=self.colors["light_gray"])
        self.style.configure("Status.TFrame", background=self.colors["white"], relief="sunken", borderwidth=1)
        self.style.configure("Info.TFrame", background=self.colors["info_bg"], borderwidth=1, relief="solid", bordercolor=self.colors["primary"])
        self.style.configure("InputArea.TFrame", background=self.colors["row_alt"], relief="solid", borderwidth=2, bordercolor=self.colors["medium_gray"])

        # --- Label Styles ---
        self.style.configure("Header.TLabel", background=self.colors["secondary"], foreground=self.colors["white"])
        self.style.configure("Nav.Active.TLabel", background=self.colors["primary"], foreground=self.colors["white"])
        self.style.configure("Subtitle.TLabel", background=self.colors["light_gray"], foreground=self.colors["text_dark"])
        self.style.configure("DB.Connected.TLabel", foreground=self.colors["success"], background=self.colors["secondary"])
        self.style.configure("DB.Disconnected.TLabel", foreground=self.colors["error"], background=self.colors["secondary"])
        self.style.configure("Info.TLabel", background=self.colors["info_bg"], foreground=self.colors["text_dark"], font=("Arial", 10, "bold"))
        self.style.configure("Muted.TLabel", foreground=self.colors["dark_gray"], background=self.colors["row_alt"])