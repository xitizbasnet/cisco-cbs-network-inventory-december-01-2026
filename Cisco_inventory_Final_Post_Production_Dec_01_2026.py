import paramiko
import pandas as pd
import time
import getpass
import re
import os
from pathlib import Path
from datetime import datetime
from concurrent.futures import ThreadPoolExecutor, as_completed
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# Enable ANSI escape colors in Windows CMD / PowerShell
os.system("")

# ANSI Color Constants
RED = "\033[91m"
GREEN = "\033[92m"
YELLOW = "\033[93m"
RESET = "\033[0m"


# ============================================================
# CISCO NETWORK DISCOVERY & INVENTORY
# Cisco CBS350 / CBS Series
# ============================================================


# ============================================================
# CONFIGURATION
# ============================================================

SWITCH_IPS = [
    "192.168.1.2",
    "192.168.1.3",
    "192.168.1.4",
    "192.168.1.5",
    "192.168.1.6",
    # "192.168.1.7",
    "192.168.1.8",
    "192.168.1.9",
    "192.168.1.10",
    "192.168.1.11",
    "192.168.1.12",
    "192.168.1.13",
    "192.168.1.14",
    "192.168.1.15",
    "192.168.1.16",
    "192.168.1.17",
    "192.168.1.19",
    "192.168.1.20",
    "192.168.1.21",
    # "172.16.1.254",
]


# Maximum number of switches scanned simultaneously
MAX_WORKERS = 10


# SSH port
SSH_PORT = 22


# ============================================================
# DESKTOP LOCATION
# ============================================================

def get_desktop():

    # Resolve the Desktop of the Windows account currently running
    # this program. No username is hard-coded.
    # Handles normal Desktop and redirected/OneDrive Desktop.

    try:
        import ctypes
        from ctypes import wintypes

        CSIDL_DESKTOPDIRECTORY = 0x0010
        SHGFP_TYPE_CURRENT = 0

        buffer = ctypes.create_unicode_buffer(wintypes.MAX_PATH)

        result = ctypes.windll.shell32.SHGetFolderPathW(
            None,
            CSIDL_DESKTOPDIRECTORY,
            None,
            SHGFP_TYPE_CURRENT,
            buffer
        )

        if result == 0 and buffer.value:
            desktop = Path(buffer.value)
            desktop.mkdir(parents=True, exist_ok=True)
            return desktop

    except Exception:
        pass

    home = Path.home()

    desktop = home / "Desktop"
    if desktop.exists():
        return desktop

    onedrive_desktop = home / "OneDrive" / "Desktop"
    if onedrive_desktop.exists():
        return onedrive_desktop

    desktop.mkdir(parents=True, exist_ok=True)
    return desktop


DESKTOP = get_desktop()


# ============================================================
# CLEAN TEXT
# ============================================================

def clean_text(value):

    if value is None:
        return ""

    value = str(value)

    # Remove ANSI escape sequences
    value = re.sub(
        r"\x1B(?:[@-Z\\-_]|\[[0-?]*[ -/]*[@-~])",
        "",
        value
    )

    # Remove invalid Excel control characters
    value = re.sub(
        r"[\x00-\x08\x0B\x0C\x0E-\x1F]",
        "",
        value
    )

    # Remove pagination strings
    value = value.replace("--More--", "")
    value = value.replace("-- More --", "")

    return value.strip()


# ============================================================
# CLEAN DATAFRAME
# ============================================================

def clean_dataframe(df):

    for column in df.columns:
        df[column] = df[column].apply(clean_text)

    return df


# ============================================================
# READ FROM SSH CHANNEL
# ============================================================

def read_channel(channel, timeout=5):

    output = ""
    start_time = time.time()
    last_data_time = time.time()

    while time.time() - start_time < timeout:

        received = False

        while channel.recv_ready():

            data = channel.recv(65535)

            if not data:
                break

            text = data.decode("utf-8", errors="ignore")
            output += text
            received = True
            last_data_time = time.time()

        if received:
            start_time = time.time()
        else:
            if time.time() - last_data_time > 1:
                break
            time.sleep(0.1)

    return output


# ============================================================
# AUTHENTICATE & OPEN SHELL HELPER
# ============================================================

def open_authenticated_shell(ip, username, password):
    """
    Connects to a Cisco switch, authenticates (supporting password,
    keyboard-interactive, and CBS350 auth_none interactive prompts),
    and returns (transport, channel) once the CLI prompt is reached.
    Raises paramiko.AuthenticationException on invalid credentials.
    """
    transport = None
    channel = None

    try:
        transport = paramiko.Transport((ip, SSH_PORT))
        transport.start_client(timeout=10)

        try:
            transport.auth_password(username, password)
        except paramiko.BadAuthenticationType as auth_err:
            if "keyboard-interactive" in auth_err.allowed_types:
                transport.auth_interactive(
                    username,
                    lambda title, instructions, prompt_list: [
                        password for _ in prompt_list
                    ]
                )
            else:
                transport.auth_none(username)

        channel = transport.open_session()
        channel.get_pty(term="vt100", width=200, height=50)
        channel.invoke_shell()

        final_login = ""
        deadline = time.time() + 12
        username_sent = False
        password_sent = False

        auth_fail_indicators = (
            "authentication failed",
            "login invalid",
            "invalid password",
            "invalid username",
            "access denied",
            "bad password",
            "authorization failed",
            "% authentication failed",
        )

        while time.time() < deadline:
            chunk = read_channel(channel, timeout=1.5)
            final_login += chunk
            lower_all = final_login.lower()
            lower_chunk = chunk.lower()

            # Check for explicit login failure after credentials were sent
            if (username_sent or password_sent) and any(
                err in lower_all for err in auth_fail_indicators
            ):
                raise paramiko.AuthenticationException(
                    "Invalid Cisco username or password."
                )

            # Check if switch already reached CLI prompt
            if re.search(r"[^\r\n]+[>#]\s*$", final_login, re.MULTILINE):
                return transport, channel

            # Interactive Username prompt (CBS350 behavior)
            if not username_sent and any(
                p in lower_all for p in ("user name:", "username:")
            ):
                channel.send(username + "\n")
                username_sent = True
                continue

            # If switch re-prompts for username after password was already sent
            if password_sent and any(
                p in lower_chunk for p in ("user name:", "username:")
            ):
                raise paramiko.AuthenticationException(
                    "Invalid Cisco username or password."
                )

            # Interactive Password prompt (CBS350 behavior)
            if username_sent and not password_sent and "password:" in lower_all:
                channel.send(password + "\n")
                password_sent = True
                continue

            # Handle post-login pagination/banner if present
            if (
                "more:" in lower_chunk
                or "--more--" in lower_chunk
                or "-- more --" in lower_chunk
            ):
                channel.send(" ")
                continue

            # Nudge terminal if output stalled without prompt
            if not chunk and final_login:
                channel.send("\n")
                time.sleep(0.5)
                final_login += read_channel(channel, timeout=1.5)

        if username_sent or password_sent:
            raise paramiko.AuthenticationException(
                "Invalid Cisco username or password."
            )

        raise Exception(
            f"Cisco switch prompt not detected. Last output: {clean_text(final_login)[-120:]}"
        )

    except Exception:
        if channel:
            try:
                channel.close()
            except Exception:
                pass
        if transport:
            try:
                transport.close()
            except Exception:
                pass
        raise


# ============================================================
# CREDENTIAL VERIFICATION LOOP
# ============================================================

def verify_cisco_credentials():
    """
    Prompts for Cisco username and password in a loop until valid
    credentials are confirmed against the first reachable switch.
    """
    while True:
        username = input("Enter Cisco Username: ").strip()
        password = getpass.getpass("Enter Cisco Password: ")

        if not username or not password:
            print(f"{RED}[ERROR] Username and password cannot be empty. Please try again.{RESET}\n")
            continue

        print("Verifying credentials...")

        reachable_tested = False

        for ip in SWITCH_IPS:
            transport = None
            channel = None
            try:
                transport, channel = open_authenticated_shell(ip, username, password)
                print(f"{GREEN}[SUCCESS] Login successful! Verified against {ip}.{RESET}\n")
                return username, password

            except paramiko.AuthenticationException:
                print(f"{RED}[ERROR] Username or password is incorrect. Please try again.{RESET}\n")
                reachable_tested = True
                break

            except Exception:
                # Switch unreachable or timed out; try next switch in list
                continue

            finally:
                if channel:
                    try:
                        channel.close()
                    except Exception:
                        pass
                if transport:
                    try:
                        transport.close()
                    except Exception:
                        pass

        if not reachable_tested:
            raise RuntimeError(
                "Unable to reach any configured switch to verify credentials. Check network connectivity."
            )


# ============================================================
# SEND COMMAND
# ============================================================

def send_command(channel, command, wait_time=1.5):

    channel.send(command + "\n")
    time.sleep(wait_time)

    output = ""
    last_data_time = time.time()

    while True:

        received = False

        while channel.recv_ready():

            data = channel.recv(65535)

            if not data:
                break

            text = data.decode("utf-8", errors="ignore")
            output += text
            received = True
            last_data_time = time.time()

        lower_output = output.lower()

        # ====================================================
        # CBS350 PAGINATION
        # ====================================================

        pagination = (
            "more:" in lower_output
            or "--more--" in lower_output
            or "-- more --" in lower_output
            or "<space>, quit:" in lower_output
            or "one line: <return>" in lower_output
        )

        if pagination:

            output = re.sub(
                r"more:\s*<space>,\s*quit:.*",
                "",
                output,
                flags=re.IGNORECASE
            )
            output = re.sub(r"--more--", "", output, flags=re.IGNORECASE)
            output = re.sub(r"--\s*more\s*--", "", output, flags=re.IGNORECASE)

            channel.send(" ")
            time.sleep(0.7)
            continue

        # ====================================================
        # PROMPT DETECTION
        # ====================================================

        prompt_found = re.search(
            r"[^\r\n]+[>#]\s*$",
            output,
            re.MULTILINE
        )

        if prompt_found:
            time.sleep(0.3)
            if channel.recv_ready():
                continue
            break

        # ====================================================
        # TIMEOUT
        # ====================================================

        if not received and time.time() - last_data_time > 3:
            break

        time.sleep(0.1)

    return output


# ============================================================
# PARSE SHOW SYSTEM
# ============================================================

def parse_system(output):

    data = {
        "System Description": "",
        "System Up Time": "",
        "System Contact": "",
        "System Name": "",
        "System Location": "",
        "System MAC Address": "",
        "System Object ID": "",
        "System Model": "",
    }

    for raw_line in output.splitlines():

        line = clean_text(raw_line)

        if ":" not in line:
            continue

        key, value = line.split(":", 1)
        key = key.strip()
        value = value.strip()

        if key in data:
            data[key] = value

    match = re.search(r"^\s*1\s+(\S+)", output, re.MULTILINE)
    if match:
        data["System Model"] = match.group(1)

    return data


# ============================================================
# PARSE SHOW VERSION
# ============================================================

def parse_version(output):

    version = ""
    match = re.search(r"\bVersion:\s*([^\s]+)", output, re.IGNORECASE)
    if match:
        version = match.group(1)

    return version


# ============================================================
# PARSE SHOW INVENTORY
# ============================================================

def parse_inventory(output):

    data = {
        "Model": "",
        "Serial Number": "",
        "Product ID": "",
        "Hardware Version": "",
        "Description": "",
    }

    match = re.search(
        r'NAME:\s*"1"\s+'
        r'DESCR:\s*"([^"]+)"\s+'
        r'PID:\s*(\S+)\s+'
        r'VID:\s*(\S+)\s+'
        r'SN:\s*(\S+)',
        output,
        re.IGNORECASE
    )

    if match:
        data["Description"] = match.group(1)
        data["Model"] = match.group(2)
        data["Hardware Version"] = match.group(3)
        data["Serial Number"] = match.group(4)
        data["Product ID"] = match.group(2)

    return data


# ============================================================
# PARSE INTERFACE DESCRIPTIONS
# ============================================================

def parse_interface_descriptions(output):

    descriptions = {}

    for raw_line in output.splitlines():

        line = clean_text(raw_line)
        if not line:
            continue

        lower = line.lower()

        if (
            lower.startswith("more:")
            or "<space>" in lower
            or "quit:" in lower
            or "one line:" in lower
        ):
            continue

        if "show interfaces description" in lower:
            continue

        if lower.startswith("port"):
            continue

        if line.startswith("-"):
            continue

        match = re.match(
            r"^((?:Gi|Fa|Te|Tw|Eth|Fo|Hu|Po)[A-Za-z0-9/.-]+)\s+(.*)$",
            line,
            re.IGNORECASE
        )

        if not match:
            continue

        interface = match.group(1).strip()
        description = match.group(2).strip()

        if interface.lower() == "more":
            continue

        descriptions[interface.lower()] = description

    return descriptions


# ============================================================
# PARSE INTERFACE STATUS
# ============================================================

def parse_interface_status(output, hostname, ip, descriptions):

    ports = []

    valid_prefixes = (
        "gi",
        "fa",
        "te",
        "tw",
        "eth",
        "fo",
        "hu",
        "po",
    )

    for raw_line in output.splitlines():

        line = clean_text(raw_line)
        if not line:
            continue

        lower = line.lower()

        if (
            lower.startswith("more:")
            or "<space>" in lower
            or "quit:" in lower
            or "one line:" in lower
        ):
            continue

        if "show interfaces status" in lower:
            continue

        if lower.startswith("port"):
            continue

        if line.startswith("-"):
            continue

        parts = line.split()
        if not parts:
            continue

        interface = parts[0]
        if not interface.lower().startswith(valid_prefixes):
            continue

        port_type = parts[1] if len(parts) > 1 else ""
        duplex = parts[2] if len(parts) > 2 else ""
        speed = parts[3] if len(parts) > 3 else ""
        negotiation = parts[4] if len(parts) > 4 else ""
        flow_control = parts[5] if len(parts) > 5 else ""
        link_state = parts[6] if len(parts) > 6 else ""
        back_pressure = parts[7] if len(parts) > 7 else ""
        mdix = parts[8] if len(parts) > 8 else ""

        description = descriptions.get(interface.lower(), "")

        ports.append({
            "Hostname": hostname,
            "IP Address": ip,
            "Interface": interface,
            "Description": description,
            "Type": port_type,
            "Status": link_state,
            "Speed": speed,
            "Duplex": duplex,
            "Negotiation": negotiation,
            "Flow Control": flow_control,
            "Back Pressure": back_pressure,
            "MDIX": mdix,
        })

    return ports


# ============================================================
# PARSE CBS350 CDP
# ============================================================

def parse_cdp(output, hostname, ip):

    neighbors = []

    current = {
        "Device ID": "",
        "Neighbor IP": "",
        "Platform": "",
        "Capabilities": "",
        "Local Interface": "",
        "Neighbor Interface": "",
        "Holdtime": "",
        "Version": "",
        "Duplex": "",
        "Native VLAN": "",
        "Neighbor Hostname": "",
    }

    def save_neighbor():

        if not (current["Device ID"] or current["Neighbor Hostname"]):
            return

        neighbors.append({
            "Local Hostname": hostname,
            "Local IP": ip,
            "Neighbor Hostname": current["Neighbor Hostname"],
            "Device ID": current["Device ID"],
            "Neighbor IP": current["Neighbor IP"],
            "Platform": current["Platform"],
            "Capabilities": current["Capabilities"],
            "Local Interface": current["Local Interface"],
            "Neighbor Interface": current["Neighbor Interface"],
            "Holdtime": current["Holdtime"],
            "Version": current["Version"],
            "Duplex": current["Duplex"],
            "Native VLAN": current["Native VLAN"],
        })

    for raw_line in output.splitlines():

        line = clean_text(raw_line)
        if not line:
            continue

        if line.startswith("--------------------------------"):
            save_neighbor()
            current = {
                "Device ID": "",
                "Neighbor IP": "",
                "Platform": "",
                "Capabilities": "",
                "Local Interface": "",
                "Neighbor Interface": "",
                "Holdtime": "",
                "Version": "",
                "Duplex": "",
                "Native VLAN": "",
                "Neighbor Hostname": "",
            }
            continue

        if line.startswith("Device-ID:"):
            current["Device ID"] = line.split("Device-ID:", 1)[1].strip()
            continue

        if line.startswith("Platform:"):
            current["Platform"] = line.split("Platform:", 1)[1].strip()
            continue

        if line.startswith("Capabilities:"):
            current["Capabilities"] = line.split("Capabilities:", 1)[1].strip()
            continue

        if line.startswith("Interface:"):
            value = line.split("Interface:", 1)[1].strip()
            match = re.match(
                r"([^,]+),\s*Port ID \(outgoing port\):\s*(.+)",
                value,
                re.IGNORECASE
            )
            if match:
                current["Local Interface"] = match.group(1).strip()
                current["Neighbor Interface"] = match.group(2).strip()
            else:
                current["Local Interface"] = value
            continue

        if line.startswith("Holdtime:"):
            current["Holdtime"] = line.split("Holdtime:", 1)[1].strip()
            continue

        if line.startswith("Version:"):
            current["Version"] = line.split("Version:", 1)[1].strip()
            continue

        if line.startswith("Duplex:"):
            current["Duplex"] = line.split("Duplex:", 1)[1].strip()
            continue

        if line.startswith("Native VLAN:"):
            current["Native VLAN"] = line.split("Native VLAN:", 1)[1].strip()
            continue

        if line.startswith("SysName:"):
            current["Neighbor Hostname"] = line.split("SysName:", 1)[1].strip()
            continue

        ip_match = re.match(r"^\s*IP\s+(\d+\.\d+\.\d+\.\d+)", line, re.IGNORECASE)
        if ip_match:
            current["Neighbor IP"] = ip_match.group(1)
            continue

    save_neighbor()
    return neighbors


# ============================================================
# PARSE LLDP
# ============================================================

def parse_lldp(output, hostname, ip):

    neighbors = []

    current = {
        "Neighbor": "",
        "Neighbor IP": "",
        "Platform": "",
        "Local Interface": "",
        "Neighbor Interface": "",
        "System Description": "",
    }

    def save_neighbor():

        if not (current["Neighbor"] or current["Neighbor Interface"]):
            return

        neighbors.append({
            "Local Hostname": hostname,
            "Local IP": ip,
            "Neighbor": current["Neighbor"],
            "Neighbor IP": current["Neighbor IP"],
            "Platform": current["Platform"],
            "Local Interface": current["Local Interface"],
            "Neighbor Interface": current["Neighbor Interface"],
            "System Description": current["System Description"],
        })

    for raw_line in output.splitlines():

        line = clean_text(raw_line)
        if not line:
            continue

        lower = line.lower()

        if "more:" in lower or "<space>" in lower or "quit:" in lower:
            continue

        if (
            line.startswith("Device ID:")
            or line.startswith("Device-ID:")
            or line.startswith("System Name:")
        ):
            save_neighbor()
            if ":" in line:
                current["Neighbor"] = line.split(":", 1)[1].strip()
            continue

        if line.startswith("Local Interface:"):
            current["Local Interface"] = line.split(":", 1)[1].strip()
            continue

        if line.startswith("Port ID:"):
            current["Neighbor Interface"] = line.split(":", 1)[1].strip()
            continue

        if line.startswith("Port Description:"):
            current["System Description"] = line.split(":", 1)[1].strip()
            continue

        if line.startswith("System Description:"):
            current["System Description"] = line.split(":", 1)[1].strip()
            continue

        if line.startswith("Management Address:"):
            current["Neighbor IP"] = line.split(":", 1)[1].strip()
            continue

        ip_match = re.search(r"\b(\d+\.\d+\.\d+\.\d+)\b", line)
        if ip_match and not current["Neighbor IP"]:
            current["Neighbor IP"] = ip_match.group(1)

    save_neighbor()
    return neighbors


# ============================================================
# COLLECT ONE SWITCH
# ============================================================

def collect_switch(ip, username, password):

    transport = None
    channel = None

    result = {
        "success": False,
        "ip": ip,
        "switch": {},
        "ports": [],
        "cdp": [],
        "lldp": [],
        "error": "",
    }

    try:

        print(f"[START] Connecting to {ip}")

        transport, channel = open_authenticated_shell(ip, username, password)

        print(f"{GREEN}[LOGIN SUCCESS] {ip}{RESET}")

        # ====================================================
        # SHOW SYSTEM
        # ====================================================

        print("[COMMAND] show system")
        system_output = send_command(channel, "show system", 2)
        system = parse_system(system_output)
        hostname = system["System Name"] or "Unknown"
        print(f"[HOSTNAME] {hostname}")

        # ====================================================
        # SHOW VERSION
        # ====================================================

        print("[COMMAND] show version")
        version_output = send_command(channel, "show version", 2)
        firmware = parse_version(version_output)

        # ====================================================
        # SHOW INVENTORY
        # ====================================================

        print("[COMMAND] show inventory")
        inventory_output = send_command(channel, "show inventory", 2)
        inventory = parse_inventory(inventory_output)

        # ====================================================
        # PORT DESCRIPTIONS
        # ====================================================

        print("[COMMAND] show interfaces description")
        description_output = send_command(channel, "show interfaces description", 2)
        descriptions = parse_interface_descriptions(description_output)
        print(f"[DESCRIPTIONS] {len(descriptions)}")

        # ====================================================
        # INTERFACE STATUS
        # ====================================================

        print("[COMMAND] show interfaces status")
        status_output = send_command(channel, "show interfaces status", 2)
        ports = parse_interface_status(status_output, hostname, ip, descriptions)

        # ====================================================
        # ADD DESCRIPTION-ONLY PORTS
        # ====================================================

        existing = {row["Interface"].lower() for row in ports}

        for interface, description in descriptions.items():
            if interface not in existing:
                ports.append({
                    "Hostname": hostname,
                    "IP Address": ip,
                    "Interface": interface,
                    "Description": description,
                    "Type": "",
                    "Status": "",
                    "Speed": "",
                    "Duplex": "",
                    "Negotiation": "",
                    "Flow Control": "",
                    "Back Pressure": "",
                    "MDIX": "",
                })

        # ====================================================
        # CDP
        # ====================================================

        print("[COMMAND] show cdp neighbors detail")
        cdp_output = send_command(channel, "show cdp neighbors detail", 2)
        cdp = parse_cdp(cdp_output, hostname, ip)
        print(f"[CDP] {len(cdp)} neighbors")

        # ====================================================
        # LLDP
        # ====================================================

        print("[COMMAND] show lldp neighbors detail")
        lldp_output = send_command(channel, "show lldp neighbors detail", 2)
        lldp = parse_lldp(lldp_output, hostname, ip)
        print(f"[LLDP] {len(lldp)} neighbors")

        # ====================================================
        # SWITCH RECORD
        # ====================================================

        switch_record = {
            "Hostname": hostname,
            "IP Address": ip,
            "Model": (inventory["Model"] or system["System Model"]),
            "Serial Number": inventory["Serial Number"],
            "Product ID": inventory["Product ID"],
            "Hardware Version": inventory["Hardware Version"],
            "Firmware Version": firmware,
            "System Description": system["System Description"],
            "Uptime": system["System Up Time"],
            "System Contact": system["System Contact"],
            "System Location": system["System Location"],
            "MAC Address": system["System MAC Address"],
            "System Object ID": system["System Object ID"],
        }

        # ====================================================
        # SAVE RESULTS
        # ====================================================

        result["success"] = True
        result["switch"] = switch_record
        result["ports"] = ports
        result["cdp"] = cdp
        result["lldp"] = lldp

        print()
        print(f"{GREEN}[SUCCESS] {hostname} ({ip}){RESET}")
        print(f"          Model: {switch_record['Model']}")
        print(f"          Serial: {switch_record['Serial Number']}")
        print(f"          Firmware: {switch_record['Firmware Version']}")
        print(f"          Port records: {len(ports)}")
        print(f"          Descriptions: {len(descriptions)}")
        print(f"          CDP neighbors: {len(cdp)}")
        print(f"          LLDP neighbors: {len(lldp)}")

    except Exception as error:

        result["error"] = clean_text(str(error))

        print()
        print(f"{RED}[FAILED] {ip}{RESET}")
        print(f"         {error}")

    finally:

        if channel:
            try:
                channel.close()
            except Exception:
                pass

        if transport:
            try:
                transport.close()
            except Exception:
                pass

    return result


# ============================================================
# FORMAT EXCEL WORKSHEETS
# ============================================================

def format_excel(writer):

    workbook = writer.book

    # Blue and white theme colors
    header_fill = PatternFill(
        start_color="1F4E78",
        end_color="1F4E78",
        fill_type="solid"
    )
    header_font = Font(
        name="Calibri",
        size=11,
        bold=True,
        color="FFFFFF"
    )

    even_row_fill = PatternFill(
        start_color="D9E1F2",
        end_color="D9E1F2",
        fill_type="solid"
    )
    odd_row_fill = PatternFill(
        start_color="FFFFFF",
        end_color="FFFFFF",
        fill_type="solid"
    )
    body_font = Font(
        name="Calibri",
        size=10,
        color="000000"
    )

    # Full inside and outside borders
    thin_side = Side(style="thin", color="8EA9DB")
    medium_blue = Side(style="medium", color="1F4E78")

    for worksheet in workbook.worksheets:

        # Hide background gridlines on all sheets
        worksheet.views.sheetView[0].showGridLines = False

        # Freeze header row
        worksheet.freeze_panes = "A2"

        max_row = worksheet.max_row
        max_col = worksheet.max_column

        # Autofilter when data rows exist
        if max_row > 1 and max_col >= 1:
            worksheet.auto_filter.ref = worksheet.dimensions

        # Apply blue & white table styling and inside/outside borders
        for row_idx in range(1, max_row + 1):

            is_header = row_idx == 1
            if is_header:
                worksheet.row_dimensions[row_idx].height = 24
            else:
                worksheet.row_dimensions[row_idx].height = 20

            for col_idx in range(1, max_col + 1):

                cell = worksheet.cell(row=row_idx, column=col_idx)

                # Determine outer vs inner border sides
                top_border = medium_blue if row_idx == 1 else thin_side
                bottom_border = (
                    medium_blue if row_idx in (1, max_row) else thin_side
                )
                left_border = medium_blue if col_idx == 1 else thin_side
                right_border = medium_blue if col_idx == max_col else thin_side

                cell.border = Border(
                    top=top_border,
                    bottom=bottom_border,
                    left=left_border,
                    right=right_border,
                )

                if is_header:
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.alignment = Alignment(
                        horizontal="left",
                        vertical="center",
                        wrap_text=True
                    )
                else:
                    cell.fill = (
                        even_row_fill if row_idx % 2 == 0 else odd_row_fill
                    )
                    cell.font = body_font
                    cell.alignment = Alignment(
                        horizontal="left",
                        vertical="center"
                    )

        # Auto-fit all columns completely across every sheet
        for col_idx in range(1, max_col + 1):
            column_letter = worksheet.cell(row=1, column=col_idx).column_letter
            max_length = 0

            for row_idx in range(1, max_row + 1):
                val = worksheet.cell(row=row_idx, column=col_idx).value
                if val is not None:
                    # Measure longest line if cell contains line breaks
                    lines = str(val).splitlines() or [str(val)]
                    longest_line = max(len(line) for line in lines)
                    if longest_line > max_length:
                        max_length = longest_line

            # Add comfortable padding (extra space on header for filter dropdown arrow)
            worksheet.column_dimensions[column_letter].width = max(max_length + 5, 14)


# ============================================================
# MAIN
# ============================================================

def main():

    print()
    print("=" * 70)
    print("       CISCO NETWORK DISCOVERY & INVENTORY")
    print("=" * 70)
    print()
    print(f"Switches configured: {len(SWITCH_IPS)}")
    print(f"Parallel connections: {MAX_WORKERS}")
    print()

    # ========================================================
    # EXPORTER & CREDENTIALS
    # ========================================================

    while True:
        exporter_name = input("Enter Report Exporter Full Name: ").strip()
        if exporter_name:
            break
        print(f"{RED}[ERROR] Exporter full name is required for record keeping.{RESET}")

    print()
    username, password = verify_cisco_credentials()

    # Build filename: cisco_Inventory_dec_01_2026_10_36_25_by_<exporter_name>.xlsx
    safe_exporter = re.sub(r'[\\/*?:"<>|]', "", exporter_name).strip()
    safe_exporter = re.sub(r"\s+", "_", safe_exporter)
    now = datetime.now()
    month_abbr = now.strftime("%b").lower()
    date_time_str = now.strftime(f"{month_abbr}_%d_%Y_%H_%M_%S")
    excel_file = DESKTOP / f"cisco_Inventory_{date_time_str}_by_{safe_exporter}.xlsx"

    print("Excel report will be saved to:")
    print(excel_file)
    print()
    print("Starting discovery...")
    print()

    results = []

    # ========================================================
    # PARALLEL DISCOVERY
    # ========================================================

    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:

        futures = {}

        for ip in SWITCH_IPS:
            future = executor.submit(collect_switch, ip, username, password)
            futures[future] = ip

        for future in as_completed(futures):

            ip = futures[future]

            try:
                results.append(future.result())
            except Exception as error:
                results.append({
                    "success": False,
                    "ip": ip,
                    "switch": {},
                    "ports": [],
                    "cdp": [],
                    "lldp": [],
                    "error": str(error),
                })

    # ========================================================
    # PREPARE DATA
    # ========================================================

    switch_rows = []
    port_rows = []
    cdp_rows = []
    lldp_rows = []
    failed_rows = []

    for result in results:

        if result["success"]:
            switch_rows.append(result["switch"])
            port_rows.extend(result["ports"])
            cdp_rows.extend(result["cdp"])
            lldp_rows.extend(result["lldp"])
        else:
            failed_rows.append({
                "IP Address": result["ip"],
                "Error": result["error"],
            })

    # ========================================================
    # DATAFRAMES
    # ========================================================

    df_switch = clean_dataframe(pd.DataFrame(switch_rows))
    df_ports = clean_dataframe(pd.DataFrame(port_rows))
    df_cdp = clean_dataframe(pd.DataFrame(cdp_rows))
    df_lldp = clean_dataframe(pd.DataFrame(lldp_rows))
    df_failed = clean_dataframe(pd.DataFrame(failed_rows))

    # ========================================================
    # STATISTICS
    # ========================================================

    total_switches = len(SWITCH_IPS)
    successful = len(switch_rows)
    failed = len(failed_rows)
    total_ports = len(port_rows)

    ports_with_description = sum(
        1 for row in port_rows if row.get("Description", "").strip()
    )

    connected_ports = sum(
        1 for row in port_rows if row.get("Status", "").lower() in ("up", "connected")
    )

    cdp_count = len(cdp_rows)
    lldp_count = len(lldp_rows)

    # ========================================================
    # SUMMARY
    # ========================================================

    df_summary = pd.DataFrame({
        "Metric": [
            "Report Exported By",
            "Report Generated",
            "Total Switches",
            "Successful Switches",
            "Failed Switches",
            "Total Port Records",
            "Ports With Description",
            "Connected Ports",
            "CDP Neighbors",
            "LLDP Neighbors",
            "Excel File",
        ],
        "Value": [
            clean_text(exporter_name),
            datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            total_switches,
            successful,
            failed,
            total_ports,
            ports_with_description,
            connected_ports,
            cdp_count,
            lldp_count,
            str(excel_file),
        ],
    })

    # ========================================================
    # CREATE EXCEL
    # ========================================================

    print()
    print("Creating Excel report...")

    with pd.ExcelWriter(excel_file, engine="openpyxl") as writer:

        df_summary.to_excel(writer, sheet_name="Summary", index=False)
        df_switch.to_excel(writer, sheet_name="Switch Inventory", index=False)
        df_ports.to_excel(writer, sheet_name="Port Inventory", index=False)
        df_cdp.to_excel(writer, sheet_name="CDP Neighbors", index=False)
        df_lldp.to_excel(writer, sheet_name="LLDP Neighbors", index=False)
        df_failed.to_excel(writer, sheet_name="Failed Devices", index=False)

        format_excel(writer)

    # ========================================================
    # FINAL RESULT
    # ========================================================

    print()
    print("=" * 70)
    print(f"{GREEN}             SCAN COMPLETED{RESET}")
    print("=" * 70)
    print()
    print(f"Exported by            : {exporter_name}")
    print(f"Total switches         : {total_switches}")
    print(f"Successful             : {successful}")
    print(f"Failed                 : {failed}")
    print(f"Total port records     : {total_ports}")
    print(f"Ports with description : {ports_with_description}")
    print(f"Connected ports        : {connected_ports}")
    print(f"CDP neighbors          : {cdp_count}")
    print(f"LLDP neighbors         : {lldp_count}")
    print()
    print(f"{GREEN}Excel report created successfully!{RESET}")
    print()
    print("Saved to:")
    print(excel_file)
    print()
    print("The Excel file has been saved to the Desktop of the")
    print("Windows user account currently running this program.")
    print()
    print("Opening Excel report automatically...")

    try:
        os.startfile(str(excel_file))
        print(f"{GREEN}[OK] Excel report opened successfully.{RESET}")
    except Exception as error:
        print(f"{RED}[WARNING] Could not open Excel automatically.{RESET}")
        print(f"          {error}")

    print()
    print("=" * 70)
    print()
    print("SCAN FINISHED.")
    print("The Excel report is saved at:")
    print(excel_file)
    print()
    print("This window will remain open.")
    input("Press ENTER to close this window...")


# ============================================================
# START PROGRAM
# ============================================================

if __name__ == "__main__":

    try:
        main()
    except Exception as error:
        print()
        print("=" * 70)
        print(f"{RED}PROGRAM ERROR{RESET}")
        print("=" * 70)
        print()
        print(error)
        print()
        input("Press ENTER to close this window...")