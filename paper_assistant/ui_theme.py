"""Shared light theme for the local writing workspace (no business logic)."""

from __future__ import annotations

from dataclasses import dataclass
import tkinter as tk
from tkinter import font as tkfont, ttk


COLORS = {
    "background": "#f4f6f9",
    "surface": "#ffffff",
    "field": "#f8fafc",
    "text": "#1f2937",
    "muted": "#526173",
    "border": "#d8dee8",
    "rule": "#e9edf3",
    "primary": "#2563eb",
    "primary_hover": "#1d4ed8",
    "primary_pressed": "#1e40af",
    "primary_soft": "#eff6ff",
    "selection": "#dbeafe",
    "success": "#15803d",
    "warning": "#92400e",
    "danger": "#b91c1c",
    "disabled": "#94a3b8",
}


@dataclass
class WorkspaceTheme:
    scale: float
    ui: tkfont.Font
    body: tkfont.Font
    title: tkfont.Font
    heading: tkfont.Font
    small: tkfont.Font
    bold: tkfont.Font

    def px(self, value: float) -> int:
        """Convert a design distance once, using Tk's point-to-pixel scale."""
        return max(1, round(value * self.scale)) if value else 0


def configure_workspace_theme(root: tk.Tk) -> WorkspaceTheme:
    # Keep named Font objects alive: tk.Text and ttk must share the same metrics.
    families = set(tkfont.families(root))
    ui_family = "Microsoft YaHei UI" if "Microsoft YaHei UI" in families else "TkDefaultFont"
    body_family = "宋体" if "宋体" in families else (
        "SimSun" if "SimSun" in families else ui_family
    )
    if ui_family == "TkDefaultFont":
        ui_family = str(tkfont.nametofont("TkDefaultFont", root=root).cget("family"))
    theme = WorkspaceTheme(
        scale=max(0.75, min(3.5, float(root.tk.call("tk", "scaling")) / (96 / 72))),
        ui=tkfont.Font(root=root, family=ui_family, size=10),
        body=tkfont.Font(root=root, family=body_family, size=12),
        title=tkfont.Font(root=root, family=ui_family, size=17, weight="bold"),
        heading=tkfont.Font(root=root, family=ui_family, size=12, weight="bold"),
        small=tkfont.Font(root=root, family=ui_family, size=9),
        bold=tkfont.Font(root=root, family=ui_family, size=10, weight="bold"),
    )
    c = COLORS
    px = theme.px
    root.configure(background=c["background"])
    root.option_add("*Font", theme.ui)
    root.option_add("*Menu.font", theme.ui)
    root.option_add("*Menu.background", c["surface"])
    root.option_add("*Menu.foreground", c["text"])
    root.option_add("*Menu.activeBackground", c["primary_soft"])
    root.option_add("*Menu.activeForeground", c["primary_hover"])
    root.option_add("*TCombobox*Listbox.font", theme.ui)
    root.option_add("*TCombobox*Listbox.background", c["surface"])
    root.option_add("*TCombobox*Listbox.foreground", c["text"])
    root.option_add("*TCombobox*Listbox.selectBackground", c["selection"])
    root.option_add("*TCombobox*Listbox.selectForeground", c["text"])

    style = ttk.Style(root)
    # Native vista buttons ignore parts of the background state map. Clam provides
    # consistent primary/disabled/focus states without custom-drawn widgets.
    if "clam" in style.theme_names():
        style.theme_use("clam")
    style.configure(".", font=theme.ui, background=c["surface"], foreground=c["text"])
    style.configure("TFrame", background=c["surface"])
    style.configure("Workspace.TFrame", background=c["background"])
    style.configure("Card.TFrame", background=c["surface"], bordercolor=c["border"],
                    relief="solid", borderwidth=1)
    style.configure("TLabel", background=c["surface"], foreground=c["text"])
    style.configure("Title.TLabel", font=theme.title)
    style.configure("Heading.TLabel", font=theme.heading)
    style.configure("Subheading.TLabel", font=theme.bold)
    style.configure("Subtitle.TLabel", foreground=c["muted"])
    style.configure("Muted.TLabel", foreground=c["muted"])
    style.configure("Small.TLabel", font=theme.small, foreground=c["muted"])
    style.configure("Info.TLabel", font=theme.small, foreground=c["muted"])
    for name, color in (("Success", "success"), ("Warning", "warning"),
                        ("Danger", "danger")):
        style.configure(f"{name}.TLabel", foreground=c[color])
    style.configure("Badge.TLabel", foreground=c["primary_hover"],
                    background=c["primary_soft"], padding=(px(7), px(4)))
    style.configure("TSeparator", background=c["rule"])
    style.configure("TButton", padding=(px(12), px(7)), width=0,
                    background=c["surface"], foreground=c["text"],
                    bordercolor=c["border"], lightcolor=c["surface"],
                    darkcolor=c["surface"], borderwidth=1, relief="flat",
                    focusthickness=1, focuscolor=c["primary"])
    style.map("TButton",
              background=[("disabled", c["field"]), ("pressed", c["selection"]),
                          ("active", c["primary_soft"])],
              foreground=[("disabled", c["disabled"])],
              bordercolor=[("focus", c["primary"]), ("active", c["primary"])])
    style.configure("Accent.TButton", font=theme.bold, background=c["primary"],
                    foreground=c["surface"], bordercolor=c["primary"],
                    lightcolor=c["primary"], darkcolor=c["primary"], focuscolor="#ffffff")
    style.map("Accent.TButton",
              background=[("disabled", c["field"]), ("pressed", c["primary_pressed"]),
                          ("active", c["primary_hover"])],
              foreground=[("disabled", c["disabled"]), ("!disabled", c["surface"])],
              bordercolor=[("disabled", c["border"]), ("!disabled", c["primary"])])
    style.configure("Quiet.TButton", borderwidth=0, foreground=c["muted"])
    style.configure("Danger.TButton", foreground=c["danger"])
    style.map("Danger.TButton", foreground=[("disabled", c["disabled"]),
                                           ("!disabled", c["danger"])])
    style.configure("TMenubutton", padding=(px(10), px(7)), width=0,
                    background=c["surface"], foreground=c["text"],
                    bordercolor=c["border"], borderwidth=1, relief="flat")
    style.map("TMenubutton", background=[("active", c["primary_soft"])])
    style.configure("TEntry", padding=(px(8), px(7)), fieldbackground=c["surface"],
                    foreground=c["text"], bordercolor=c["border"],
                    lightcolor=c["surface"], darkcolor=c["surface"], insertcolor=c["text"])
    style.map("TEntry", bordercolor=[("focus", c["primary"])])
    for name in ("TCombobox", "TSpinbox"):
        style.configure(name, padding=(px(8), px(5)), fieldbackground=c["surface"],
                        background=c["field"], foreground=c["text"],
                        arrowcolor=c["muted"], bordercolor=c["border"])
        style.map(name, fieldbackground=[("readonly", c["surface"])],
                  selectbackground=[("readonly", c["surface"])],
                  selectforeground=[("readonly", c["text"])],
                  bordercolor=[("focus", c["primary"])])
    style.configure("TCheckbutton", background=c["surface"], padding=(0, px(3)))
    style.map("TCheckbutton", background=[("active", c["surface"])])
    # Word control strip uses the subtle field background.
    style.configure("Strip.TCheckbutton", background=c["field"], padding=(0, px(2)))
    style.map("Strip.TCheckbutton",
              background=[("active", c["field"])],
              foreground=[("disabled", c["disabled"])])
    style.configure("TRadiobutton", background=c["surface"])
    style.configure("TNotebook", background=c["surface"], borderwidth=0, tabmargins=0)
    style.configure("TNotebook.Tab", padding=(px(16), px(10)),
                    background=c["surface"], foreground=c["muted"], borderwidth=0)
    style.map("TNotebook.Tab", background=[("selected", c["primary_soft"])],
              foreground=[("selected", c["primary_hover"]), ("active", c["text"])])
    style.configure("Treeview", font=theme.ui,
                    rowheight=max(px(30), theme.ui.metrics("linespace") + px(12)),
                    background=c["surface"], fieldbackground=c["surface"],
                    foreground=c["text"], bordercolor=c["border"], borderwidth=1)
    style.configure("Treeview.Heading", font=theme.bold, background=c["field"],
                    foreground=c["muted"], padding=(px(6), px(7)), relief="flat")
    style.map("Treeview", background=[("selected", c["selection"])],
              foreground=[("selected", c["text"])])
    style.configure("TLabelframe", background=c["surface"], bordercolor=c["border"],
                    relief="solid", borderwidth=1)
    style.configure("TLabelframe.Label", background=c["surface"],
                    foreground=c["text"], font=theme.bold)
    style.configure("Vertical.TScrollbar", background="#cbd5e1", troughcolor=c["field"],
                    borderwidth=0, arrowsize=px(12), arrowcolor=c["muted"])
    style.configure("Horizontal.TScrollbar", background="#cbd5e1", troughcolor=c["field"],
                    borderwidth=0, arrowsize=px(12), arrowcolor=c["muted"])
    style.configure("Horizontal.TProgressbar", background=c["primary"],
                    troughcolor=c["primary_soft"], borderwidth=0, thickness=px(4))
    return theme
