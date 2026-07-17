# ABAP AI Assistant (Desktop Tool)

A local Python-based floating desktop widget that connects directly to your active SAP GUI session, extracts ABAP code from the editor screen, requests an AI review using the **DeepSeek-v4-Flash** model via **OpenRouter**, and provides the option to insert the suggested fixes back into the SAP editor with a single click.

---

## Features

- **Direct SAP GUI Integration**: Connects via COM to active SAP Logon sessions.
- **Auto-Editor Detection**: Recursively searches the active window for any `GuiTextedit` control (works in SE38, SE80, etc.).
- **Async AI Execution**: Calls the OpenRouter endpoint in a background thread to keep the GUI fluid and responsive.
- **DeepSeek AI Powered**: Utilizes `deepseek/deepseek-v4-flash` via OpenRouter to analyze and review ABAP code for bugs, performance issues, and bad practices.
- **Rich Text Preview**: Renders the AI response with custom markdown styling (headers, inline code, syntax-like colored code blocks, bullet points).
- **One-Click Insert**: Compares code blocks and lets you replace your active SAP editor code with the corrected code (requires user confirmation).
- **First-Run Checks**: Warns you if SAP GUI is not running, if a session is not open, if client-side scripting is disabled, or if the server-side parameter is off.

---

## Setup Instructions

### 1. Prerequisites

Make sure you have Python 3.x installed. The following libraries are required:
- `pywin32` (installed by default in many Windows environments)
- `requests` (for posting HTTP calls to OpenRouter API)

If you need to install them, run:
```bash
pip install pywin32 requests
```

### 2. Enable SAP GUI Scripting

For the tool to be able to read and write from SAP GUI:
1. **Client-Side Activation**:
   - Open **SAP Logon**.
   - Click the top-left icon to open **Options**.
   - Go to **Accessibility & Scripting** -> **Scripting**.
   - Check **Enable scripting**.
   - Uncheck the notification boxes (e.g. "Notify when a script attaches...") to prevent annoying confirmation popups every time the tool reads code.
2. **Server-Side Activation**:
   - Ensure the profile parameter `sapgui/user_scripting` is set to `TRUE` on your SAP Application Server (done via transaction `RZ11` by an administrator).

### 3. Set the OpenRouter API Key

The tool requires an OpenRouter API Key to communicate. Set it in your Windows Command Prompt or PowerShell before running:

**Command Prompt (cmd):**
```cmd
set OPENROUTER_API_KEY=your_actual_api_key_here
```

**PowerShell:**
```powershell
$env:OPENROUTER_API_KEY="your_actual_api_key_here"
```

Alternatively, you can create a local `.env` file in the same directory as the script containing:
```env
OPENROUTER_API_KEY=your_actual_api_key_here
```

---

## Running the Application

Once your API key is set and you have a session open in SAP GUI:

1. Navigate to the ABAP editor in SAP GUI (e.g., Transaction `SE38` or `SE80` and open a program).
2. Start the desktop assistant:
   ```bash
   python abap_ai_assistant.py
   ```
3. The floating window will appear on top.
4. Click **Review Current Code**.
5. Once the review is displayed, click **Insert AI Suggestion** to paste the corrected code back into your SAP GUI editor.
