# Cisco CBS Network Discovery & Inventory

A multi-threaded Python tool that connects to Cisco Small Business switches (CBS350 / CBS Series) via SSH, gathers hardware, interface, and neighbor discovery data, and exports a formatted, multi-tab Excel report to the user's Desktop.

## Features

* **Multi-Threaded Discovery:** Scans up to 10 switches concurrently using `ThreadPoolExecutor` for fast execution across larger switch stacks.
* **CBS350 Authentication & Pagination Handling:** Supports standard password, keyboard-interactive, and CBS350 interactive shell prompts, while automatically handling `--More--` CLI pagination.
* **Pre-Scan Credential Verification:** Validates SSH credentials against the first reachable switch before launching parallel scans.
* **Automated Excel Reporting:** Generates a styled `.xlsx` workbook on the active Windows user's Desktop (including OneDrive-redirected Desktops) and opens it upon completion.
* **Audit Logging:** Timestamps every report and records the name of the engineer who generated it.

## Collected Data & Excel Worksheets

The generated report (`cisco_Inventory_<timestamp>_by_<exporter>.xlsx`) contains six structured tabs:

1. **Summary:** Scan timestamp, exporter name, reachable/unreachable switch counts, port metrics, and neighbor totals.
2. **Switch Inventory:** Hostname, IP address, model, serial number, PID, hardware/firmware versions, uptime, MAC address, contact, and location[cite: 1].
3. **Port Inventory:** Interface names, descriptions, link status, speed, duplex, negotiation, flow control, and MDIX state[cite: 1].
4. **CDP Neighbors:** Connected Cisco Discovery Protocol devices, local/remote interfaces, platforms, capabilities, IP addresses, and native VLANs[cite: 1].
5. **LLDP Neighbors:** Link Layer Discovery Protocol neighbor details, management IPs, and port descriptions[cite: 1].
6. **Failed Devices:** Unreachable IP addresses along with specific connection or timeout error messages[cite: 1].

## Prerequisites

* Python 3.8 or higher
* Network connectivity (SSH / TCP Port 22) to target Cisco switches[cite: 1]
* Valid SSH credentials with privilege access to run `show` commands[cite: 1]

