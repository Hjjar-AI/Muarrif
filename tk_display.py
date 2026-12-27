"""Display Arabic on Linux Tk versions that lack bidirectional rendering."""
import re
import sys
import tkinter as tk
from tkinter import ttk


class DisplayText:
    def __init__(self, root):
        version = root.tk.call("package", "provide", "Tk")
        self.legacy_linux = sys.platform.startswith("linux") and root.tk.call(
            "package", "vcompare", version, "9.1"
        ) < 0
        if self.legacy_linux:
            import arabic_reshaper
            from bidi.algorithm import get_display

            self.reshape = arabic_reshaper.ArabicReshaper(
                configuration={"delete_harakat": False, "shift_harakat_position": True}
            ).reshape
            self.reorder = get_display

    def __call__(self, text):
        if not self.legacy_linux:
            return text
        return "\n".join(
            self.reorder(self.reshape(line), base_dir="R")
            if re.search(r"[\u0600-\u06ff]", line) else line
            for line in str(text).split("\n")
        )


class ChoiceBox(ttk.Combobox):
    """Keep the choice values distinct from the text drawn by Tk."""
    def __init__(self, parent, display_text, textvariable=None, values=(), **options):
        self.display_text = display_text
        self.value = textvariable if textvariable is not None else tk.StringVar(parent)
        self.display_value = tk.StringVar(parent)
        self.originals = ()
        self.updating = False
        super().__init__(parent, textvariable=self.display_value, **options)
        self.set_options(values)
        self.traces = (
            (self.value, self.value.trace_add("write", self.update_display)),
            (self.display_value, self.display_value.trace_add("write", self.update_value)),
        )
        self.bind("<<ComboboxSelected>>", self.choose, add=True)

    def destroy(self):
        for variable, callback in self.traces:
            variable.trace_remove("write", callback)
        super().destroy()

    def set_options(self, values):
        self.originals = tuple(values)
        self.configure(values=[self.display_text(value) for value in self.originals])
        self.update_display()

    def update_display(self, *_):
        if not self.updating:
            self.updating = True
            value = self.value.get()
            self.display_value.set(self.display_text(value) if self.instate(("readonly",)) else value)
            self.updating = False

    def update_value(self, *_):
        if not self.updating and not self.instate(("readonly",)):
            self.updating = True
            self.value.set(self.display_value.get())
            self.updating = False

    def choose(self, _event):
        index = self.current()
        if index >= 0:
            self.value.set(self.originals[index])


class DisplayEntry(ttk.Entry):
    """Show shaped text at rest and keep edits in the original Unicode order."""

    def __init__(self, parent, display_text, textvariable, **options):
        self.display_text = display_text
        self.value = textvariable
        self.display_value = tk.StringVar(parent)
        self.editing = False
        self.updating = False
        super().__init__(parent, textvariable=self.display_value, **options)
        self.traces = (
            (self.value, self.value.trace_add("write", self.update_display)),
            (self.display_value, self.display_value.trace_add("write", self.update_value)),
        )
        self.bind("<FocusIn>", self.begin_edit)
        self.bind("<FocusOut>", self.end_edit)
        self.update_display()

    def destroy(self):
        for variable, callback in self.traces:
            variable.trace_remove("write", callback)
        super().destroy()

    def begin_edit(self, _event):
        self.editing = True
        self.update_display()

    def end_edit(self, _event):
        self.editing = False
        self.update_display()

    def update_display(self, *_):
        if not self.updating:
            self.updating = True
            value = self.value.get()
            self.display_value.set(value if self.editing else self.display_text(value))
            self.updating = False

    def update_value(self, *_):
        if self.editing and not self.updating:
            self.updating = True
            self.value.set(self.display_value.get())
            self.updating = False
