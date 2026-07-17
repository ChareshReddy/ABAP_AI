import os
import re
import sys
import threading
import time
import tkinter as tk
from tkinter import messagebox, ttk
from tkinter.scrolledtext import ScrolledText
import win32com.client
import requests

# Custom Theme Colors
COLOR_BG = "#121214"          # Deep Space Background
COLOR_CARD = "#1E1E24"        # Dark slate container background
COLOR_BORDER = "#2D2D35"      # Border color
COLOR_TEXT_MAIN = "#F3F4F6"   # Main body text
COLOR_TEXT_MUTED = "#9CA3AF"  # Secondary label text
COLOR_ACCENT = "#8B5CF6"      # AI Purple / Violet
COLOR_ACCENT_HOVER = "#7C3AED"# Darker Purple
COLOR_SUCCESS = "#10B981"     # Emerald Green
COLOR_SUCCESS_HOVER = "#059669" # Darker Emerald
COLOR_ERROR = "#EF4444"       # Crimson Red
COLOR_CODE_BG = "#111827"     # Very dark code-block background

class PlaceholderText(tk.Text):
    def __init__(self, master=None, placeholder="", placeholder_color="#6B7280", color="#F3F4F6", **kwargs):
        super().__init__(master, **kwargs)
        self.placeholder = placeholder
        self.placeholder_color = placeholder_color
        self.color = color
        
        self.bind("<FocusIn>", self._focus_in)
        self.bind("<FocusOut>", self._focus_out)
        self.put_placeholder()
        
    def put_placeholder(self):
        self.config(fg=self.placeholder_color)
        self.delete("1.0", "end")
        self.insert("1.0", self.placeholder)
        self.is_placeholder = True
        
    def _focus_in(self, event):
        if self.is_placeholder:
            self.delete("1.0", "end")
            self.config(fg=self.color)
            self.is_placeholder = False
            
    def _focus_out(self, event):
        if not self.get("1.0", "end-1c").strip():
            self.put_placeholder()
            
    def get_text(self):
        if self.is_placeholder:
            return ""
        return self.get("1.0", "end-1c").strip()


class AbapAiAssistantApp:
    def __init__(self, root):
        self.root = root
        self.root.title("ABAP AI Assistant")
        self.root.configure(bg=COLOR_BG)
        
        # Position window on the right side of the screen as a floating utility
        screen_width = self.root.winfo_screenwidth()
        screen_height = self.root.winfo_screenheight()
        width = 480
        height = 720
        x = max(screen_width - width - 50, 100)
        y = max((screen_height - height) // 2 - 50, 50)
        self.root.geometry(f"{width}x{height}+{x}+{y}")
        self.root.minsize(400, 500)
        
        # State variables
        self.sap_connected = False
        self.api_running = False
        self.extracted_code = None
        self.always_on_top_var = tk.BooleanVar(value=True)
        self.current_mode = "review" # "review" or "generate"
        
        # Background thread communication
        self.api_response_text = ""
        self.api_error = ""
        
        # Set always on top by default
        self.root.attributes("-topmost", self.always_on_top_var.get())
        
        # Build the user interface
        self.build_ui()
        
        # Start the periodic SAP status checker
        self.check_sap_connection_loop()
        
        # Load API key warning on startup if missing
        self.root.after(500, self.check_api_key_on_startup)

    def build_ui(self):
        # 1. Header Frame
        header_frame = tk.Frame(self.root, bg=COLOR_BG, padx=15, pady=10)
        header_frame.pack(fill="x", side="top")
        
        title_label = tk.Label(
            header_frame, 
            text="ABAP AI Assistant", 
            font=("Segoe UI", 14, "bold"), 
            bg=COLOR_BG, 
            fg=COLOR_ACCENT
        )
        title_label.pack(side="left")
        
        # Connection status light
        self.sap_status_label = tk.Label(
            header_frame,
            text="● SAP: Disconnected",
            font=("Segoe UI", 9, "bold"),
            bg=COLOR_BG,
            fg=COLOR_ERROR,
            padx=10
        )
        self.sap_status_label.pack(side="left", pady=3)
        
        # Always on top checkbox
        always_on_top_cb = tk.Checkbutton(
            header_frame,
            text="Pin Window",
            variable=self.always_on_top_var,
            command=self.toggle_always_on_top,
            bg=COLOR_BG,
            fg=COLOR_TEXT_MUTED,
            selectcolor=COLOR_BG,
            activebackground=COLOR_BG,
            activeforeground=COLOR_TEXT_MAIN,
            font=("Segoe UI", 8),
            bd=0,
            highlightthickness=0
        )
        always_on_top_cb.pack(side="right")
        
        # 2. Main Controller Card
        ctrl_frame = tk.Frame(self.root, bg=COLOR_CARD, bd=1, relief="solid", highlightbackground=COLOR_BORDER)
        ctrl_frame.pack(fill="x", padx=15, pady=5)
        
        inner_ctrl = tk.Frame(ctrl_frame, bg=COLOR_CARD, padx=15, pady=15)
        inner_ctrl.pack(fill="both")
        
        # Tab selector row
        tab_row = tk.Frame(inner_ctrl, bg=COLOR_CARD)
        tab_row.pack(fill="x", pady=(0, 10))
        
        self.btn_tab_review = tk.Button(
            tab_row,
            text="Review Code",
            font=("Segoe UI", 9, "bold"),
            relief="flat",
            borderwidth=0,
            highlightthickness=0,
            padx=10,
            pady=6,
            cursor="hand2",
            command=lambda: self.switch_mode("review")
        )
        self.btn_tab_review.pack(side="left", fill="x", expand=True, padx=(0, 2))
        
        self.btn_tab_generate = tk.Button(
            tab_row,
            text="Generate Report",
            font=("Segoe UI", 9, "bold"),
            relief="flat",
            borderwidth=0,
            highlightthickness=0,
            padx=10,
            pady=6,
            cursor="hand2",
            command=lambda: self.switch_mode("generate")
        )
        self.btn_tab_generate.pack(side="right", fill="x", expand=True, padx=(2, 0))
        
        # Bind hovers to tabs
        self.btn_tab_review.bind("<Enter>", lambda e: self.btn_tab_review.config(bg=COLOR_ACCENT_HOVER) if self.current_mode != "review" else None)
        self.btn_tab_review.bind("<Leave>", lambda e: self.btn_tab_review.config(bg=COLOR_CARD) if self.current_mode != "review" else None)
        self.btn_tab_generate.bind("<Enter>", lambda e: self.btn_tab_generate.config(bg=COLOR_ACCENT_HOVER) if self.current_mode != "generate" else None)
        self.btn_tab_generate.bind("<Leave>", lambda e: self.btn_tab_generate.config(bg=COLOR_CARD) if self.current_mode != "generate" else None)
        
        # Panel container (pack toggle)
        self.panel_container = tk.Frame(inner_ctrl, bg=COLOR_CARD)
        self.panel_container.pack(fill="both", expand=True, pady=(0, 10))
        
        # Review Panel
        self.review_panel = tk.Frame(self.panel_container, bg=COLOR_CARD)
        
        instructions = tk.Label(
            self.review_panel,
            text="Open an ABAP program in SE38/SE80 edit mode, then click review below.",
            font=("Segoe UI", 9),
            bg=COLOR_CARD,
            fg=COLOR_TEXT_MUTED,
            wraplength=400,
            justify="left"
        )
        instructions.pack(anchor="w", pady=(0, 10))
        
        self.review_btn = self.create_flat_button(
            self.review_panel,
            text="Review Current Code",
            command=self.trigger_review,
            bg_color=COLOR_ACCENT,
            hover_color=COLOR_ACCENT_HOVER
        )
        self.review_btn.pack(fill="x")
        
        # Generate Panel
        self.generate_panel = tk.Frame(self.panel_container, bg=COLOR_CARD)
        
        desc_label = tk.Label(
            self.generate_panel,
            text="Report Description:",
            font=("Segoe UI", 9, "bold"),
            bg=COLOR_CARD,
            fg=COLOR_TEXT_MAIN
        )
        desc_label.pack(anchor="w", pady=(0, 5))
        
        # Placeholder text box
        self.desc_input = PlaceholderText(
            self.generate_panel,
            placeholder="Describe the report you want, e.g. 'Report showing all sales orders above ₹10,000 for last month'",
            bg=COLOR_CODE_BG,
            fg=COLOR_TEXT_MAIN,
            insertbackground=COLOR_TEXT_MAIN,
            font=("Segoe UI", 9),
            height=4,
            relief="solid",
            borderwidth=1,
            highlightthickness=0,
            wrap="word"
        )
        self.desc_input.pack(fill="x", pady=(0, 10))
        
        self.generate_btn = self.create_flat_button(
            self.generate_panel,
            text="Generate Report",
            command=self.trigger_generate,
            bg_color=COLOR_ACCENT,
            hover_color=COLOR_ACCENT_HOVER
        )
        self.generate_btn.pack(fill="x")
        
        # Divider Line
        divider = tk.Frame(inner_ctrl, height=1, bg=COLOR_BORDER)
        divider.pack(fill="x", pady=(5, 10))
        
        # Insert Button (full-width shared insert button)
        self.insert_btn = self.create_flat_button(
            inner_ctrl,
            text="Insert AI Suggestion",
            command=self.trigger_insert,
            bg_color=COLOR_SUCCESS,
            hover_color=COLOR_SUCCESS_HOVER
        )
        self.set_button_state(self.insert_btn, "disabled", COLOR_SUCCESS)
        self.insert_btn.pack(fill="x")
        
        # 3. Output Section
        output_label = tk.Label(
            self.root,
            text="AI FEEDBACK & SUGGESTIONS",
            font=("Segoe UI", 8, "bold"),
            bg=COLOR_BG,
            fg=COLOR_TEXT_MUTED,
            padx=15
        )
        output_label.pack(anchor="w", pady=(15, 2))
        
        # Scrollable Text Pane
        text_container = tk.Frame(self.root, bg=COLOR_CARD, bd=1, relief="solid", highlightbackground=COLOR_BORDER)
        text_container.pack(fill="both", expand=True, padx=15, pady=(0, 10))
        
        self.text_area = ScrolledText(
            text_container,
            bg=COLOR_CARD,
            fg=COLOR_TEXT_MAIN,
            insertbackground=COLOR_TEXT_MAIN,
            font=("Segoe UI", 10),
            wrap="word",
            borderwidth=0,
            highlightthickness=0,
            padx=10,
            pady=10
        )
        self.text_area.pack(fill="both", expand=True)
        self.text_area.insert("1.0", "No review fetched yet. Click 'Review Current Code' or switch to 'Generate Report' to create code.")
        self.text_area.config(state="disabled")
        
        # 4. Status Bar
        self.status_bar = tk.Frame(self.root, bg=COLOR_CARD, height=25, bd=0)
        self.status_bar.pack(fill="x", side="bottom")
        
        self.status_label = tk.Label(
            self.status_bar,
            text="Ready",
            font=("Segoe UI", 9),
            bg=COLOR_CARD,
            fg=COLOR_TEXT_MUTED,
            padx=10
        )
        self.status_label.pack(side="left")

    def switch_mode(self, mode):
        self.current_mode = mode
        if mode == "review":
            self.btn_tab_review.config(bg=COLOR_ACCENT, fg="#FFFFFF")
            self.btn_tab_generate.config(bg=COLOR_CARD, fg=COLOR_TEXT_MUTED)
            self.generate_panel.pack_forget()
            self.review_panel.pack(fill="both", expand=True)
        else:
            self.btn_tab_review.config(bg=COLOR_CARD, fg=COLOR_TEXT_MUTED)
            self.btn_tab_generate.config(bg=COLOR_ACCENT, fg="#FFFFFF")
            self.review_panel.pack_forget()
            self.generate_panel.pack(fill="both", expand=True)

    # Helper to generate beautiful flat buttons
    def create_flat_button(self, parent, text, command, bg_color, hover_color):
        btn = tk.Button(
            parent,
            text=text,
            command=command,
            bg=bg_color,
            fg="#FFFFFF",
            activebackground=hover_color,
            activeforeground="#FFFFFF",
            font=("Segoe UI", 9, "bold"),
            relief="flat",
            borderwidth=0,
            highlightthickness=0,
            padx=10,
            pady=8,
            cursor="hand2"
        )
        btn.bind("<Enter>", lambda e: btn.config(bg=hover_color) if btn["state"] == "normal" else None)
        btn.bind("<Leave>", lambda e: btn.config(bg=bg_color) if btn["state"] == "normal" else None)
        return btn

    # Helper to change flat button states nicely
    def set_button_state(self, btn, state, normal_bg, disabled_bg="#2A2A30", normal_fg="#FFFFFF", disabled_fg="#6B7280"):
        if state == "disabled":
            btn.config(state="disabled", bg=disabled_bg, fg=disabled_fg, cursor="arrow")
        else:
            btn.config(state="normal", bg=normal_bg, fg=normal_fg, cursor="hand2")

    def toggle_always_on_top(self):
        self.root.attributes("-topmost", self.always_on_top_var.get())

    # Startup checks
    def check_api_key_on_startup(self):
        api_key = self.get_api_key()
        if not api_key:
            messagebox.showwarning(
                "Missing API Key",
                "OpenRouter API Key was not detected in environment variable OPENROUTER_API_KEY.\n\n"
                "Please configure this environment variable and restart the application, or create a local .env file."
            )
            self.update_status("Error: OPENROUTER_API_KEY environment variable missing.", is_error=True)

    def get_api_key(self):
        api_key = os.environ.get("OPENROUTER_API_KEY")
        if not api_key and os.path.exists(".env"):
            # Fallback to reading a local .env file
            try:
                with open(".env", "r") as f:
                    for line in f:
                        if line.strip().startswith("OPENROUTER_API_KEY="):
                            api_key = line.split("=", 1)[1].strip().strip('"').strip("'")
                            break
            except Exception:
                pass
        return api_key

    # SAP Scripting Engine Core Methods
    def get_sap_session(self):
        try:
            sap_gui = win32com.client.GetObject("SAPGUI")
            if not sap_gui:
                return None, "SAP Logon is not running or not accessible."
            
            application = sap_gui.GetScriptingEngine
            if not application:
                return None, "SAP GUI Scripting is disabled. Enable it in SAP Logon options."
            
            # Enumerate ALL connections and sessions to find one with an active window containing "ABAP Editor" or related
            candidate_session = None
            first_found_session = None
            
            for i in range(application.Connections.Count):
                conn = application.Connections.Item(i)
                for j in range(conn.Sessions.Count):
                    session = conn.Sessions.Item(j)
                    if session:
                        if not first_found_session:
                            first_found_session = session
                        try:
                            title = getattr(session.ActiveWindow, "Text", "")
                            # Title match to find the active ABAP editor window
                            if "ABAP" in title or "Editor" in title or "SE38" in title or "SE80" in title:
                                candidate_session = session
                                break
                        except Exception:
                            pass
                if candidate_session:
                    break
            
            selected_session = candidate_session or first_found_session
            if not selected_session:
                try:
                    selected_session = application.ActiveSession
                except Exception:
                    pass
            
            if selected_session:
                return selected_session, None
                                
            return None, "No active SAP sessions found. Please open an SAP GUI session."
        except Exception as e:
            err_msg = str(e)
            if "Scripting is not enabled" in err_msg or "0x80010105" in err_msg:
                return None, "SAP GUI Scripting is disabled. Ask your SAP admin to enable it."
            return None, f"Failed to connect to SAP GUI: {err_msg}\nEnsure SAP is running and scripting is enabled."

    def is_abap_editor_control(self, control):
        try:
            c_type = getattr(control, "Type", "")
            c_subtype = getattr(control, "SubType", "")
            c_name = getattr(control, "Name", "")
            
            # Match 1: Standard GuiShell of SubType TextEdit
            if c_type == "GuiShell" and c_subtype == "TextEdit":
                return True
                
            # Match 2: Control Type contains TextEdit or GuiTextedit directly
            if "textedit" in c_type.lower() or "textedit" in c_subtype.lower():
                return True
                
            # Match 3: Control Name contains TEXTEDIT or EDITOR
            if "textedit" in c_name.upper() or "EDITOR" in c_name.upper():
                # Verify it supports text retrieval/manipulation interface
                if hasattr(control, "Text") or hasattr(control, "text") or hasattr(control, "GetLineText"):
                    return True
        except Exception:
            pass
        return False

    def find_abap_editor_recursive(self, control, depth=0, log_lines=None):
        if log_lines is None:
            log_lines = []
            
        indent = "  " * depth
        try:
            c_id = getattr(control, "Id", "None")
            c_type = getattr(control, "Type", "None")
            c_subtype = getattr(control, "SubType", "None")
            c_name = getattr(control, "Name", "None")
            log_line = f"{indent}- ID: {c_id} | Type: {c_type} | SubType: {c_subtype} | Name: {c_name}"
            log_lines.append(log_line)
            print(log_line)
        except Exception as e:
            log_lines.append(f"{indent}- Error: {e}")
            
        if self.is_abap_editor_control(control):
            return control, log_lines
            
        try:
            children = getattr(control, "Children", None)
            if children:
                try:
                    for child in children:
                        result, _ = self.find_abap_editor_recursive(child, depth + 1, log_lines)
                        if result:
                            return result, log_lines
                except Exception:
                    try:
                        for i in range(children.Count):
                            child = children.Item(i)
                            result, _ = self.find_abap_editor_recursive(child, depth + 1, log_lines)
                            if result:
                                return result, log_lines
                    except Exception:
                        pass
        except Exception:
            pass
            
        return None, log_lines

    def find_abap_editor(self, control):
        editor, _ = self.find_abap_editor_recursive(control, 0, [])
        return editor

    def get_editor_text(self, editor):
        # Try both capitalizations of Text property
        for attr in ["Text", "text"]:
            try:
                val = getattr(editor, attr, None)
                if val is not None and isinstance(val, str):
                    return val
            except Exception:
                pass
        raise Exception("Could not retrieve text from the editor. Ensure editor is active.")

    def set_editor_text(self, editor, code_text):
        for attr in ["Text", "text"]:
            try:
                setattr(editor, attr, code_text)
                return True
            except Exception:
                pass
        raise Exception("Could not replace editor content. The editor may be in display (read-only) mode.")

    # Status checking loops
    def check_sap_connection_loop(self):
        # Lightweight check
        try:
            sap_gui = win32com.client.GetObject("SAPGUI")
            if sap_gui:
                app = sap_gui.GetScriptingEngine
                if app and app.Connections.Count > 0:
                    conn = app.Connections.Item(0)
                    if conn.Sessions.Count > 0:
                        self.sap_status_label.config(text="● SAP: Connected", fg=COLOR_SUCCESS)
                        self.sap_connected = True
                    else:
                        self.sap_status_label.config(text="● SAP: Disconnected", fg=COLOR_ERROR)
                        self.sap_connected = False
                else:
                    self.sap_status_label.config(text="● SAP: Disconnected", fg=COLOR_ERROR)
                    self.sap_connected = False
            else:
                self.sap_status_label.config(text="● SAP: Disconnected", fg=COLOR_ERROR)
                self.sap_connected = False
        except Exception:
            self.sap_status_label.config(text="● SAP: Disconnected", fg=COLOR_ERROR)
            self.sap_connected = False
            
        # Re-schedule in 4 seconds
        self.root.after(4000, self.check_sap_connection_loop)

    def update_status(self, message, is_error=False):
        color = COLOR_ERROR if is_error else COLOR_TEXT_MUTED
        self.status_label.config(text=message, fg=color)

    # Core Action triggers
    def trigger_review(self):
        if self.api_running:
            return
            
        self.update_status("Connecting to SAP GUI...")
        
        # 1. Connect to SAP and find active session
        session, err = self.get_sap_session()
        if err:
            messagebox.showerror("SAP GUI Connection Error", err)
            self.update_status("Connection error", is_error=True)
            return
            
        # 5. Retry / Focus step: Bring SAP to foreground and wait 300ms
        try:
            self.update_status("Focusing SAP Window...")
            session.ActiveWindow.SetFocus()
            time.sleep(0.3)
        except Exception as focus_err:
            print(f"Could not focus SAP window: {focus_err}")
            
        self.update_status("Locating active ABAP editor...")
        
        # Search recursively and log control tree
        log_lines = []
        editor, log_lines = self.find_abap_editor_recursive(session.ActiveWindow, 0, log_lines)
        
        # Save scanned tree structure to debug log
        log_filename = "sap_tree_debug.log"
        try:
            with open(log_filename, "w", encoding="utf-8") as f:
                f.write(f"Active Window: {getattr(session.ActiveWindow, 'Text', 'None')}\n")
                f.write("\n".join(log_lines))
            print(f"Scanned control tree saved to: {os.path.abspath(log_filename)}")
        except Exception as log_err:
            print(f"Failed to write log file: {log_err}")
            
        if not editor:
            msg = f"Could not locate an active ABAP Editor in the current window.\n\n" \
                  f"We scanned the entire screen element tree and saved the results to:\n" \
                  f"'{os.path.abspath(log_filename)}'\n\n" \
                  f"Please open Transaction SE38/SE80, verify you are in Edit/Change mode, and try again."
            messagebox.showerror("Editor Not Found", msg)
            
            # Show the tree in the text area for self-diagnosis!
            self.text_area.config(state="normal")
            self.text_area.delete("1.0", "end")
            self.text_area.insert("1.0", f"EDITOR DETECTION FAILED.\nScanned Control Tree:\n\n" + "\n".join(log_lines))
            self.text_area.config(state="disabled")
            
            self.update_status("ABAP editor not found", is_error=True)
            return
            
        try:
            code_content = self.get_editor_text(editor)
        except Exception as e:
            messagebox.showerror("Error Reading Code", str(e))
            self.update_status("Error reading code", is_error=True)
            return
            
        if not code_content.strip():
            messagebox.showwarning("Empty Editor", "The active ABAP editor has no code content to review.")
            self.update_status("ABAP editor is empty")
            return
            
        # Clear previous states
        self.extracted_code = None
        self.set_button_state(self.insert_btn, "disabled", COLOR_SUCCESS)
        
        # Prepare for API call
        self.api_running = True
        self.set_button_state(self.review_btn, "disabled", COLOR_ACCENT)
        self.update_status("Calling OpenRouter API...")
        
        # Clear UI text box and show spinner/dots
        self.text_area.config(state="normal")
        self.text_area.delete("1.0", "end")
        self.text_area.insert("1.0", "Grabbing code and analyzing with DeepSeek-v4-Flash via OpenRouter...\nThis might take a moment. Please wait.")
        self.text_area.config(state="disabled")
        
        # Start background execution
        self.api_response_text = ""
        self.api_error = ""
        system_prompt = "You are an expert SAP ABAP developer. Review the following ABAP code for bugs, performance issues, and bad practices. Suggest specific fixes."
        api_thread = threading.Thread(target=self.call_claude_api, args=(code_content, system_prompt), daemon=True)
        api_thread.start()
        
        # Monitor thread status
        self.animation_step = 0
        self.root.after(100, self.monitor_api_thread)

    def trigger_generate(self):
        if self.api_running:
            return
            
        desc_content = self.desc_input.get_text()
        if not desc_content:
            messagebox.showwarning("Empty Description", "Please enter a description for the report you want to generate.")
            return
            
        # Clear previous states
        self.extracted_code = None
        self.set_button_state(self.insert_btn, "disabled", COLOR_SUCCESS)
        
        # Prepare for API call
        self.api_running = True
        self.set_button_state(self.generate_btn, "disabled", COLOR_ACCENT)
        self.update_status("Calling OpenRouter API...")
        
        # Clear UI text box
        self.text_area.config(state="normal")
        self.text_area.delete("1.0", "end")
        self.text_area.insert("1.0", "Generating ABAP report code with DeepSeek-v4-Flash via OpenRouter...\nThis might take a moment. Please wait.")
        self.text_area.config(state="disabled")
        
        # Start background execution
        self.api_response_text = ""
        self.api_error = ""
        system_prompt = "You are an expert SAP ABAP developer. Generate clean, working ABAP report code based on the user's description. Include comments explaining key logic. Wrap the code in a ```abap code block."
        api_thread = threading.Thread(target=self.call_claude_api, args=(desc_content, system_prompt), daemon=True)
        api_thread.start()
        
        # Monitor thread status
        self.animation_step = 0
        self.root.after(100, self.monitor_api_thread)

    def monitor_api_thread(self):
        if self.api_running:
            # Animate the status bar with pulsing dots
            self.animation_step = (self.animation_step + 1) % 4
            dots = "." * self.animation_step
            self.update_status(f"Calling OpenRouter API{dots}")
            
            # Check back in 150ms
            self.root.after(150, self.monitor_api_thread)
        else:
            # Thread finished
            if self.current_mode == "review":
                self.set_button_state(self.review_btn, "normal", COLOR_ACCENT)
            else:
                self.set_button_state(self.generate_btn, "normal", COLOR_ACCENT)
            
            if self.api_error:
                messagebox.showerror("API Error", self.api_error)
                self.update_status("Request failed", is_error=True)
                
                # Show error message inside text area
                self.text_area.config(state="normal")
                self.text_area.delete("1.0", "end")
                self.text_area.insert("1.0", f"Error returned by OpenRouter API:\n\n{self.api_error}")
                self.text_area.config(state="disabled")
            else:
                self.update_status("Done")
                self.render_ai_review(self.api_response_text)
                
                # Try to extract code blocks from response
                self.extracted_code = self.extract_abap_code_from_markdown(self.api_response_text)
                if self.extracted_code:
                    self.set_button_state(self.insert_btn, "normal", COLOR_SUCCESS)
                    self.update_status("Done. Suggestion loaded. Ready to insert.")
                else:
                    self.update_status("Done. No clean code block found to insert.")

    def call_claude_api(self, code_content, system_prompt):
        # We keep the method name to avoid modifying other callers in the script
        try:
            api_key = self.get_api_key()
            if not api_key:
                self.api_error = "OpenRouter API Key is not configured.\n\nPlease check that OPENROUTER_API_KEY is set in your environment variables."
                self.api_running = False
                return
                
            headers = {
                "Authorization": f"Bearer {api_key}",
                "Content-Type": "application/json"
            }
            
            data = {
                "model": "deepseek/deepseek-v4-flash",
                "messages": [
                    {
                        "role": "system", 
                        "content": system_prompt
                    },
                    {
                        "role": "user", 
                        "content": code_content
                    }
                ]
            }
            
            response = requests.post(
                "https://openrouter.ai/api/v1/chat/completions",
                headers=headers,
                json=data,
                timeout=60
            )
            
            if response.status_code != 200:
                try:
                    err_json = response.json()
                    err_msg = err_json.get("error", {}).get("message", response.text)
                    self.api_error = f"OpenRouter Error (HTTP {response.status_code}): {err_msg}"
                except Exception:
                    self.api_error = f"HTTP Error {response.status_code}: {response.text}"
                return
                
            res_json = response.json()
            if "choices" in res_json and len(res_json["choices"]) > 0:
                self.api_response_text = res_json["choices"][0]["message"]["content"]
                self.api_error = ""
            else:
                self.api_error = f"Invalid API response structure: {response.text}"
        except Exception as e:
            self.api_error = f"Network or API Error: {str(e)}"
        finally:
            self.api_running = False

    # Extract ABAP code blocks from Markdown content
    def extract_abap_code_from_markdown(self, markdown):
        # Pattern 1: look for ```abap ... ```
        blocks = re.findall(r"```abap\s*\n(.*?)\n\s*```", markdown, re.DOTALL | re.IGNORECASE)
        if blocks:
            return blocks[0].strip()
            
        # Pattern 2: look for general code blocks
        generic_blocks = re.findall(r"```\s*\n(.*?)\n\s*```", markdown, re.DOTALL)
        if generic_blocks:
            return generic_blocks[0].strip()
            
        return None

    # Trigger replacement of code back in SAP editor
    def trigger_insert(self):
        if not self.extracted_code:
            messagebox.showwarning("No Suggestion", "No corrected code suggestion available to insert.")
            return
            
        # Confirm with the user
        confirm = messagebox.askyesno(
            "Confirm Replace Code",
            "Are you sure you want to replace the code in your active SAP GUI Editor with the suggested code?\n\n"
            "Warning: This will overwrite all text in the active SAP GUI editor. You can use Ctrl+Z in SAP to undo after inserting."
        )
        if not confirm:
            return
            
        self.update_status("Connecting to SAP GUI...")
        session, err = self.get_sap_session()
        if err:
            messagebox.showerror("SAP GUI Connection Error", err)
            return
            
        self.update_status("Locating editor...")
        editor = self.find_abap_editor(session.ActiveWindow)
        if not editor:
            messagebox.showerror("Editor Not Found", "Could not locate the active ABAP Editor container. Is SE38/SE80 still open?")
            return
            
        try:
            self.update_status("Replacing editor code...")
            success = self.set_editor_text(editor, self.extracted_code)
            if success:
                messagebox.showinfo("Success", "Corrected code successfully inserted into SAP GUI editor!")
                self.update_status("Code inserted successfully")
        except Exception as e:
            messagebox.showerror("Insert Failed", str(e))
            self.update_status("Insert failed", is_error=True)

    # Render review text with beautiful custom markdown formatting
    def render_ai_review(self, response_content):
        self.text_area.config(state="normal")
        self.text_area.delete("1.0", "end")
        
        # Configure text styles and colors
        self.text_area.tag_configure("h1", font=("Segoe UI", 12, "bold"), foreground="#C084FC", spacing1=12, spacing2=6)
        self.text_area.tag_configure("h2", font=("Segoe UI", 10, "bold"), foreground="#E9D5FF", spacing1=10, spacing2=4)
        self.text_area.tag_configure("body", font=("Segoe UI", 9), foreground=COLOR_TEXT_MAIN, spacing1=4, spacing2=4)
        self.text_area.tag_configure("bullet", font=("Segoe UI", 9), foreground=COLOR_TEXT_MAIN, lmargin1=15, lmargin2=25, spacing1=4)
        self.text_area.tag_configure("code_block", font=("Consolas", 9), foreground="#38BDF8", background=COLOR_CODE_BG, lmargin1=15, rmargin1=15, spacing1=8, spacing2=8)
        self.text_area.tag_configure("inline_code", font=("Consolas", 9), foreground="#F472B6", background=COLOR_CODE_BG)
        self.text_area.tag_configure("bold", font=("Segoe UI", 9, "bold"), foreground="#FFFFFF")
        
        lines = response_content.split("\n")
        in_code_block = False
        code_buffer = []
        
        for line in lines:
            # Handle code blocks
            if line.strip().startswith("```"):
                if in_code_block:
                    # Flush accumulated code block content
                    block_content = "\n".join(code_buffer) + "\n"
                    self.text_area.insert("end", block_content, "code_block")
                    self.text_area.insert("end", "\n", "body")
                    code_buffer = []
                    in_code_block = False
                else:
                    in_code_block = True
                continue
                
            if in_code_block:
                code_buffer.append(line)
                continue
                
            # Parse headers
            if line.startswith("# "):
                self.text_area.insert("end", line[2:] + "\n", "h1")
            elif line.startswith("## ") or line.startswith("### "):
                header_text = line.split(maxsplit=1)[1] if len(line.split(maxsplit=1)) > 1 else line
                self.text_area.insert("end", header_text + "\n", "h2")
            # Parse list bullets
            elif line.strip().startswith("- ") or line.strip().startswith("* "):
                stripped = line.strip()
                self.text_area.insert("end", "  •  ", "bullet")
                self.insert_formatted_inline_text(stripped[2:] + "\n", "bullet")
            # Parse numbered lists
            elif re.match(r"^\d+\.\s", line.strip()):
                stripped = line.strip()
                num_part = re.match(r"^(\d+\.)\s", stripped).group(1)
                content_part = stripped[len(num_part)+1:]
                self.text_area.insert("end", f"  {num_part}  ", "bullet")
                self.insert_formatted_inline_text(content_part + "\n", "bullet")
            else:
                self.insert_formatted_inline_text(line + "\n", "body")
                
        self.text_area.config(state="disabled")

    def insert_formatted_inline_text(self, text, base_tag):
        # Highlight inline tags: bold (**) and inline code (`)
        pattern = r"(\*\*.*?\*\*|`.*?`)"
        segments = re.split(pattern, text)
        
        for segment in segments:
            if segment.startswith("**") and segment.endswith("**"):
                self.text_area.insert("end", segment[2:-2], ("bold", base_tag))
            elif segment.startswith("`") and segment.endswith("`"):
                self.text_area.insert("end", segment[1:-1], ("inline_code", base_tag))
            else:
                self.text_area.insert("end", segment, base_tag)

if __name__ == "__main__":
    # Standard Tkinter entry
    root = tk.Tk()
    app = AbapAiAssistantApp(root)
    root.mainloop()
