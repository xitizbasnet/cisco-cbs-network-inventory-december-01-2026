# Cisco CBS Network Discovery & Inventory

A multi-threaded Python automation tool that connects via SSH to Cisco Small Business switches (CBS350 / CBS Series), collects hardware, interface, and Layer 2 neighbor topology data, and generates a formatted, multi-worksheet Excel inventory report.

---

## What This Script Does

Manual network auditing across dozens of switches is slow and error-prone. This script automates the entire discovery workflow in a single run:

* **Authenticates and Validates Access:** Prompts for your SSH credentials once and verifies them against the first reachable switch before starting the bulk scan.
* **Connects to Switches in Parallel:** Establishes concurrent SSH sessions across your switch list instead of scanning one device at a time.
* **Extracts Switch, Port, and Neighbor Data:** Runs standard Cisco CLI `show` commands, automatically handles CLI pagination, strips terminal escape codes, and parses unstructured CLI output into structured records.
* **Builds an Audit-Ready Excel Workbook:** Exports all collected data into a styled, multi-tab `.xlsx` file stamped with the generation date, time, and the full name of the engineer who ran the scan.

---

## How It Performs (Step-by-Step Workflow)

1. **Startup & Exporter Attribution**
   * Displays the total number of configured switches and active worker threads.
   * Prompts for the **Report Exporter Full Name** (required for audit tracking and embedded into both the filename and the `Summary` tab).

2. **Interactive Credential Verification Loop**
   * Prompts for the Cisco SSH username and password (password input is masked via `getpass`).
   * Tests login against the configured switch list until it finds a reachable switch.
   * Supports standard SSH password authentication, `keyboard-interactive`, and the interactive `User Name:` / `Password:` login prompts specific to Cisco CBS350 switches.
   * If credentials are rejected, the script alerts you immediately and lets you re-enter them instead of crashing or locking out accounts across all switches.

3. **Multi-Threaded SSH Execution (`ThreadPoolExecutor`)**
   * Launches parallel worker threads (default: `MAX_WORKERS = 10`) to query switches simultaneously.
   * On each switch, the script opens a VT100 PTY shell and executes seven commands in sequence:
     * `show system` — extracts hostname, uptime, system contact, location, MAC address, and OID.
     * `show version` — extracts active firmware version.
     * `show inventory` — extracts chassis model, Product ID (PID), hardware version, and serial number.
     * `show interfaces description` — maps every interface to its configured port description.
     * `show interfaces status` — collects link state, speed, duplex, negotiation, flow control, back pressure, and MDIX status, merging each port with its description.
     * `show cdp neighbors detail` — discovers connected Cisco devices, remote ports, IP addresses, platforms, capabilities, and native VLANs.
     * `show lldp neighbors detail` — discovers multi-vendor neighbors (such as access points, IP phones, and servers) via LLDP.

4. **Pagination & Output Sanitization**
   * Automatically detects CBS350 pagination prompts (`More: <space>, Quit: ...`, `--More--`) and sends spacebar keypresses until full command output is retrieved.
   * Removes ANSI color codes, control characters, and leftover pagination strings so Excel cells remain clean and valid.

5. **Excel Export & Auto-Launch**
   * Resolves the active Windows user's Desktop path dynamically (including OneDrive-redirected Desktop folders) using Windows `shell32` APIs.
   * Saves the workbook as `cisco_Inventory_<mon>_<dd>_<yyyy>_<hh>_<mm>_<ss>_by_<Exporter_Name>.xlsx` and opens it automatically in Excel.

---

## Generated Excel Report Structure

The output `.xlsx` file is styled with a blue-and-white theme, frozen header rows, auto-filters, inside/outside cell borders, hidden gridlines, and auto-fitted column widths across **six worksheets**:

### 1. `Summary`
An executive overview of the scan run:
* **Report Exported By** & **Report Generated** (exact timestamp)
* **Total Switches**, **Successful Switches**, and **Failed Switches**
* **Total Port Records**, **Ports With Description**, and **Connected Ports** (`up` / `connected`)
* **CDP Neighbors** & **LLDP Neighbors** discovered
* **Excel File** full output path

### 2. `Switch Inventory`
Hardware and system metadata for every reachable switch:
* `Hostname`, `IP Address`, `Model`, `Serial Number`, `Product ID`, `Hardware Version`, `Firmware Version`, `System Description`, `Uptime`, `System Contact`, `System Location`, `MAC Address`, `System Object ID`

### 3. `Port Inventory`
Interface-level breakdown across all scanned switches:
* `Hostname`, `IP Address`, `Interface`, `Description`, `Type`, `Status`, `Speed`, `Duplex`, `Negotiation`, `Flow Control`, `Back Pressure`, `MDIX`

### 4. `CDP Neighbors`
Layer 2 topology details gathered via Cisco Discovery Protocol:
* `Local Hostname`, `Local IP`, `Neighbor Hostname`, `Device ID`, `Neighbor IP`, `Platform`, `Capabilities`, `Local Interface`, `Neighbor Interface`, `Holdtime`, `Version`, `Duplex`, `Native VLAN`

### 5. `LLDP Neighbors`
Layer 2 topology details gathered via Link Layer Discovery Protocol:
* `Local Hostname`, `Local IP`, `Neighbor`, `Neighbor IP`, `Platform`, `Local Interface`, `Neighbor Interface`, `System Description`

### 6. `Failed Devices`
Audit log of any configured switches that could not be scanned:
* `IP Address`, `Error` (e.g., connection timeout, unreachable host, or prompt detection failure)

---

## Prerequisites

* **Python:** 3.8 or higher
* **Network Access:** TCP Port `22` (SSH) open from your workstation to the target switches
* **Dependencies:** `paramiko`, `pandas`, `openpyxl`

---

## Installation & Configuration

1. **Clone the repository:**
   ```bash
   git clone https://github.com/<your-username>/cisco-cbs-network-inventory.git
   cd cisco-cbs-network-inventory
   ```

2. **Install required Python libraries:**
   ```bash
   pip install -r requirements.txt
   ```

3. **Configure target switch IPs:**
   Open `cisco_inventory.py` and edit the `SWITCH_IPS` list and worker count under the `CONFIGURATION` section:
   ```python
   SWITCH_IPS = [
       "192.168.1.10",
       "192.168.1.11",
       "192.168.1.12",
   ]

   MAX_WORKERS = 10
   SSH_PORT = 22
   ```

---

## Usage

Run the script from Command Prompt, PowerShell, or your terminal:

```bash
python cisco_inventory.py
```

Follow the interactive prompts:
1. Type your **Full Name** when asked for the report exporter.
2. Enter your **Cisco SSH Username** and **Password**.
3. Wait for the parallel scan to finish. A summary will print in the console and the generated Excel report will open automatically.
