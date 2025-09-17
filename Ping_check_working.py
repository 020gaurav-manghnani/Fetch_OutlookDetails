import win32com.client
import re
import subprocess
import platform

# Configuration
FOLDER_PATH = "gaurav.manghnani@kochcc.com/Compass"
SUBJECT_PATTERN = r"Incident INC7129442 - Assigned to My Group"

def is_ip_reachable(ip: str, count: int = 2, timeout: int = 1000) -> bool:
    """
    Ping the IP address to check reachability.
    
    Parameters:
    - ip: IP address to ping
    - count: number of ping attempts
    - timeout: timeout in milliseconds for each ping
    
    Returns True if reachable, False otherwise.
    """
    system_name = platform.system().lower()
    param_count = "-n" if system_name == "windows" else "-c"
    param_timeout = "-w" if system_name == "windows" else "-W"

    # Convert timeout to seconds for Linux/macOS (ping expects seconds)
    timeout_sec = timeout if system_name == "windows" else int(timeout / 1000)

    command = ["ping", param_count, str(count), param_timeout, str(timeout_sec), ip]

    try:
        result = subprocess.run(command, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)
        output = result.stdout.lower()

        if system_name == "windows":
            # Windows ping success indicator often includes "ttl="
            return "ttl=" in output
        else:
            # Unix-like systems usually include "bytes from" when ping is successful
            return "bytes from" in output
    except Exception:
        return False


# Connect to Outlook
outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")

# Find folder
path_parts = FOLDER_PATH.split('/')
current_folder = None

# Find root folder
for folder in outlook.Folders:
    if folder.Name.lower() == path_parts[0].lower():
        current_folder = folder
        break

# Navigate to subfolder(s)
for folder_name in path_parts[1:]:
    for subfolder in current_folder.Folders:
        if subfolder.Name.lower() == folder_name.lower():
            current_folder = subfolder
            break

# Get and sort messages by received time descending
messages = current_folder.Items
messages.Sort("[ReceivedTime]", True)

# Regex patterns
logicmonitor_pattern = re.compile(
    r"(LOGICMONITOR SOURCE DETAILS\s*-+\s*\n.*?)(?=\n[A-Z\s]+-{2,}|\Z)",
    re.DOTALL | re.IGNORECASE
)

ip_line_pattern = re.compile(r"IP address\(es\):\s*(.*)", re.IGNORECASE)
ip_10_pattern = re.compile(r"\b10(?:\.\d{1,3}){3}\b")  # Matches IPv4 starting with 10.


# Search for matching emails
for message in messages:
    try:
        if message.Class == 43 and re.search(SUBJECT_PATTERN, message.Subject, re.IGNORECASE):
            print(f"Subject: {message.Subject}")
            print(f"From: {message.SenderName}")
            print(f"Received: {message.ReceivedTime}")

            body = message.Body
            logicmonitor_match = logicmonitor_pattern.search(body)

            if logicmonitor_match:
                logicmonitor_section = logicmonitor_match.group(1).strip()
                print("\nLOGICMONITOR SOURCE DETAILS SECTION:\n")
                print(logicmonitor_section)

                ip_line_match = ip_line_pattern.search(logicmonitor_section)
                if ip_line_match:
                    ip_addresses_str = ip_line_match.group(1)
                    ip_10_list = ip_10_pattern.findall(ip_addresses_str)

                    if ip_10_list:
                        print("\nChecking reachability of IPv4 addresses starting with '10.':")
                        for ip in ip_10_list:
                            reachable = is_ip_reachable(ip)
                            status = "working" if reachable else "host status"
                            print(f"{ip}: {status}")
                    else:
                        print("\nNo IPv4 address starting with '10.' found in IP address(es).")
                else:
                    print("\nIP address(es) line not found in LOGICMONITOR SOURCE DETAILS section.")
            else:
                print("\nLOGICMONITOR SOURCE DETAILS section not found in the email body.")

            break  # Exit after first matching email found
    except Exception as e:
        # Uncomment below line to debug exceptions if needed
        # print(f"Error processing message: {e}")
        continue