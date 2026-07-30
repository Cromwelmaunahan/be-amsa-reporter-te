# Workflow: Create a BE AMSA Report TE

This uses the **be-amsa-reporter-te** MCP server. It drives **AMSA 5.1** end-to-end and
builds a PowerPoint Gage R&R (Gr&R) review from four EFF files. Follow the steps in order.

---

## Part A — One-time install (do this once per PC)

Skip to **Part B** if the server already shows up in your GitHub Copilot chat.

1. **Install the prerequisites.**
   - **Git** — https://git-scm.com/download/win
   - **Python 3.11** — https://www.python.org/downloads/ (tick *Add python to PATH*).
   - **AMSA 5.1** — must already be installed. The default shortcut is:
     `C:\ProgramData\Microsoft\Windows\Start Menu\Programs\AMSA 5.1\AMSA 5.1.lnk`
   - **VS Code** with the **GitHub Copilot** and **GitHub Copilot Chat** extensions.

2. **Create the MCP servers folder** (yes — you create it under `.copilot`).
   - Open a PowerShell terminal and run:
     ```pwsh
     New-Item -ItemType Directory -Force -Path "$env:USERPROFILE\.copilot\MCPservers"
     ```
   - This makes `C:\Users\<you>\.copilot\MCPservers` if it does not exist yet.

3. **Clone the repository into that folder.**
   ```pwsh
   cd "$env:USERPROFILE\.copilot\MCPservers"
   git clone https://github.com/Cromwelmaunahan/be-amsa-reporter-te.git
   ```
   - You should now have `C:\Users\<you>\.copilot\MCPservers\be-amsa-reporter-te`.
   - (If you can't use Git, download the ZIP from the GitHub page → *Code* → *Download ZIP*,
     then extract it into `C:\Users\<you>\.copilot\MCPservers` and rename the folder to
     `be-amsa-reporter-te`.)

4. **Install the Python dependencies.**
   ```pwsh
   cd "$env:USERPROFILE\.copilot\MCPservers\be-amsa-reporter-te"
   python3.11 -m pip install -r requirements.txt
   ```

5. **Register the server in your Copilot `mcp.json`.**
   - Open the file `C:\Users\<you>\AppData\Roaming\Code\User\mcp.json`
     (create it if it doesn't exist — it just needs a top-level `"servers": { }`).
   - Add this entry inside `"servers"` (replace `<you>` with your Windows username):
     ```jsonc
     "be-amsa-reporter-te": {
       "type": "stdio",
       "command": "C:/Users/<you>/AppData/Local/Microsoft/WindowsApps/python3.11.exe",
       "args": ["-m", "be_amsa_reporter_te.server"],
       "cwd": "C:/Users/<you>/.copilot/MCPservers/be-amsa-reporter-te",
       "env": {
         "BEAR_BASE_ROOT": "\\\\Mucsdn31\\ATV_Power_Pro\\MOSFET_TE\\Test_program_status_tracking\\Copilot_BE_AMSA",
         "BEAR_AMSA_LNK": "C:\\ProgramData\\Microsoft\\Windows\\Start Menu\\Programs\\AMSA 5.1\\AMSA 5.1.lnk"
       }
     }
     ```
   - A minimal complete file looks like:
     ```jsonc
     {
       "servers": {
         "be-amsa-reporter-te": { /* ...the entry above... */ }
       }
     }
     ```

6. **Start / verify the server.**
   - In VS Code: `Ctrl+Shift+P` → **MCP: List Servers** → **be-amsa-reporter-te** → **Start**.
   - If you later edit any code or `mcp.json`, restart it the same way (a running server
     keeps the old code in memory).

---

## Part B — Prepare the input data (every run)

The server needs **one folder** that holds exactly **four EFF files**, one per site/repeat:

| Suffix on the EFF file name | Meaning        |
|-----------------------------|----------------|
| `_S1R1`                     | Site 1, Rep 1  |
| `_S1R2`                     | Site 1, Rep 2  |
| `_S2R1`                     | Site 2, Rep 1  |
| `_S2R2`                     | Site 2, Rep 2  |

1. **Create your data folder** under the effdata share:
   - `\\Mucsdn31\ATV_Power_Pro\MOSFET_TE\Test_program_status_tracking\Copilot_BE_AMSA\effdata`
   - Example: `...\Copilot_BE_AMSA\effdata\P1234_IAU123456B`

2. **Copy the four EFF files** into that folder.
   - Exactly one file must end with each of `_S1R1`, `_S1R2`, `_S2R1`, `_S2R2` (no duplicates).
   - If a suffix is missing or duplicated, the server stops and tells you what to fix.

---

## Part C — Run the report (every run)

1. **Start the MCP server.**
   - `Ctrl+Shift+P` → **MCP: List Servers** → **be-amsa-reporter-te** → **Start**.

2. **Trigger it in Copilot chat.**
   - Type: **`create a backend amsa report`**

3. **Pick your folder.**
   - The server lists the sub-folders under `...\Copilot_BE_AMSA\effdata`.
   - Select the folder you prepared in Part B (e.g. `P1234_IAU123456B`).

4. **Let it run — do not touch the mouse/keyboard.**
   - It drives AMSA 5.1 automatically: `File > New` → adds the 4 EFFs (TestSetup 1,1,2,2) →
     sets the options → `Start` → excludes the listed tests → reads the results grid.
   - For every test with **Gr&R ≥ 10 %** it marks both **S** (Scatter) and **P** (Probability)
     plots, then writes the HTML report + `Graphs\` folder.
   - A heartbeat message shows the current phase every ~10 s, so it never looks stuck.
     A watchdog force-kills AMSA if a run ever exceeds ~20 minutes.

5. **Collect the PowerPoint.**
   - Saved to: `\\Mucsdn31\ATV_Power_Pro\MOSFET_TE\Test_program_status_tracking\Copilot_BE_AMSA\generatedppt\<folder>.pptx`
   - Slides: (1) title, (2) the four EFF file names, (3) Gr&R > 25 % and 10–25 % lists,
     (4) all-tests Gr&R bar chart with 10 %/25 % red boundary lines, (5+) one slide per
     Gr&R ≥ 10 % test with its scatter + probability plot and an assessment note.

6. **Stop the server** when done.
   - `Ctrl+Shift+P` → **MCP: List Servers** → **be-amsa-reporter-te** → **Stop**.

---

## Troubleshooting

- **"not a valid window handle" / run dies mid-way** — a stale AMSA is stuck. Close all AMSA
  windows, then in PowerShell run `taskkill /F /IM GageAnalysis.exe /T` and retry.
- **Validation error about `_S1R1/_S1R2/_S2R1/_S2R2`** — check the four EFF file names in your
  folder; there must be exactly one of each suffix.
- **Server not listed in chat** — confirm the `mcp.json` entry, then `Ctrl+Shift+P` →
  **MCP: List Servers** → **be-amsa-reporter-te** → **Restart**.
