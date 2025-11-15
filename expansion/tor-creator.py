import pandas as pd
import re
from pathlib import Path

"""
Purpose and workflow of the script:
 Description:
 - During the network expansion, the L2 configuration of TOR switches within the three-layer architecture will be standardized across 
   most devices. All configuration details are derived from the LLD input file, which must adhere to a specific schema (example attached
   in the resources folder. 

 Workflow:
 - As the TOR-EOR expansion involves configuring individual switches, the input argument target_network_element specifies the name of the switch."
 - Helper functions act as data extractors for most of the information in the LLD
 
 Port Naming:
 - V - Infrastructure Management and Storage Data Ports
 - C - Management Ports (out-of-band (OOB) management access to the switch)
 - B - Storage Management Ports between TOR and DiskArray
 - E - Storage Data       Ports between TOR and DiskArray
 - X - M-LAG DAD (detecting duplicates and validating connectivity between M-LAG peers)
 - S - M-LAG Peer-Link (Syncs forwarding info, MAC tables, VLANs, and acts as heartbeat between switches)
 - H - Uplink Ports of Infrastructure Management to EOR 
 - K - Inter vAPP Traffic Ports
"""
# Name of the file
target_network_element = 'Name of the switch from LLD'

# Load Excel file
excel_path = "resources/source.xlsx"
df = pd.read_excel(excel_path)

# Filter by 'Local NE' if needed
df = df[df['Local NE'] == target_network_element]


# Helper functions
def clean_port(port):
    return port.replace(" ", "")


def extract_vlan_info(vlan_str):
    vlan_range = re.search(r"(\d+)-(\d+)", vlan_str)
    pvid = re.search(r"PVID=(\d+)", vlan_str)
    if vlan_range and pvid:
        vlan_start, vlan_end = vlan_range.groups()
        return f"{vlan_start} to {vlan_end}", pvid.group(1)
    return "", ""


def extract_single_vlan(vlan_str):
    match = re.match(r"(\d+)", str(vlan_str))
    return match.group(1) if match else ""


def extract_trunk_number(trunk_str):
    match = re.search(r"Eth-Trunk (\d+)", str(trunk_str))
    return match.group(1) if match else ""


def extract_port_rate(port):
    match = re.match(r"(\d+)", port)
    return match.group(1) if match else ""


# Part 1: Header commands
header = [
    f"""1. BACKUP CONFIGURATION AND ALARMS
save
screen-length 0 temporary
display current
display interface brief     
display alarm active

system-view
commit label {target_network_element}

2. LOAD CONFIGURATION
"""
]

trunk_blocks = []
# trunk_rollback_blocks = []
seen_trunks = set()
# Part 1: Add new Eth-Trunk
if any(key in target_network_element for key in ["Media", "EOR", "Ctr"]):
    for _, row in df.iterrows():
        peer_ne = str(row.get('Peer NE', '')).strip()
        allowed = str(row.get('Add VLAN(Allowed)', ''))
        disallowed = str(row.get('VLAN(Disallowed)', ''))
        link_agg = str(row.get('Link Aggregation', ''))
        trunk_id = extract_trunk_number(link_agg)

        if trunk_id and trunk_id not in seen_trunks:
            trunk_lines = [
                f"interface Eth-Trunk{trunk_id}",
                f"description {peer_ne}",
                "port link-type trunk",
                f"undo port trunk allow-pass vlan {disallowed}",
                f"port trunk allow-pass vlan {allowed}",
                # Conditional STP setting
                "stp disable" if "EOR" in target_network_element else "stp edged-port enable",
                "mode lacp-static"
            ]

            # Conditional extra line for Media peer
            if "Media" in peer_ne:
                trunk_lines.append("least active-linknumber 2")

            trunk_lines += [
                "lacp timeout fast",
                f"dfs-group 1 m-lag {trunk_id}"
            ]

            trunk_blocks.append("\n".join(trunk_lines))
            seen_trunks.add(trunk_id)

# Append trunk blocks only if they were generated
if trunk_blocks:
    header += [""] + trunk_blocks

# Part 2: Configuration
config_blocks = []
for _, row in df.iterrows():
    legend = str(row['Legend']).strip().upper()
    local_port = clean_port(str(row['Local Port']))
    peer_ne = row.get('Peer NE', '')
    peer_port = row.get('Peer Port', '')
    vlan_info = str(row.get('Add VLAN(Allowed)', ''))
    link_agg = str(row.get('Link Aggregation', ''))

    config_lines = []
    if legend.startswith('V'):
        vlan_range, pvid = extract_vlan_info(vlan_info)
        port_rate = extract_port_rate(local_port)
        config_lines = [
            f"interface {local_port}",
            f"description {peer_ne} {peer_port} ({legend})",
            "port link-type trunk",
            f"port trunk pvid vlan {pvid}",
            "undo port trunk allow-pass vlan 1",
            f"port trunk allow-pass vlan {vlan_range}",
            "storm suppression unknown-unicast 5",
            "storm suppression multicast packets 1000",
            "storm suppression broadcast packets 1000",
            "port crc-statistics trigger error-down",
            "trap-threshold crc-statistics 100 interval 10",
            f"device transceiver {port_rate}GBASE-FIBER",
            "flow-control input"
        ]
    elif legend.startswith(('C', 'B', 'E')):
        vlan = extract_single_vlan(vlan_info)
        config_lines = [
            f"interface {local_port}",
            f"description {peer_ne} {peer_port} ({legend})",
            f"port default vlan {vlan}",
            "stp edged-port enable",
            "storm suppression unknown-unicast 5",
            "storm suppression multicast packets 1000",
            "storm suppression broadcast packets 1000",
            "port crc-statistics trigger error-down",
            "trap-threshold crc-statistics 100 interval 10",
            "device transceiver 10GBASE-FIBER" if legend.startswith('E') else "device transceiver 1000BASE-T"
        ]
        config_lines = [line for line in config_lines if line]
    elif legend.startswith(('X', 'S')):
        port_rate = extract_port_rate(local_port)
        trunk = extract_trunk_number(link_agg)
        desc_type = "DAD Link" if legend.startswith('X') else "M-LAG Peer Link"
        config_lines = [
            f"interface {local_port}",
            f"description to {peer_ne} {peer_port} {desc_type} ({legend})",
            f"eth-trunk {trunk}",
            f"device transceiver {port_rate}GBASE-FIBER"
        ]
    elif legend.startswith('H'):
        port_rate = extract_port_rate(local_port)
        trunk = extract_trunk_number(link_agg)
        config_lines = [
            f"interface {local_port}",
            f"description to {peer_ne} {peer_port} ({legend})",
            f"eth-trunk {trunk}",
            f"device transceiver {port_rate}GBASE-FIBER"
        ]
    elif legend.startswith('K'):
        port_rate = extract_port_rate(local_port)
        trunk = extract_trunk_number(link_agg)
        config_lines = [
            f"interface {local_port}",
            f"description {peer_ne} {peer_port} ({legend})",
            f"eth-trunk {trunk}",
            "storm suppression unknown-unicast 5",
            "storm suppression multicast packets 1000",
            "storm suppression broadcast packets 1000",
            "port crc-statistics trigger error-down",
            "trap-threshold crc-statistics 100 interval 10",
            f"device transceiver {port_rate}GBASE-FIBER",
            "flow-control input"
        ]
    config_blocks.append("\n".join(config_lines))

# Part 3: Post-config save block
post_config_block = [
    """
3. SAVE CONFIGURATION
commit
save    
    """
]
# Separate loop to add display commands sequentially
display_transceiver = []
for _, row in df.iterrows():
    local_port = clean_port(str(row['Local Port']))
    display_transceiver.extend([
        f"display interface {local_port} transceiver brief"
    ])

display_brief = []
for _, row in df.iterrows():
    local_port = clean_port(str(row['Local Port']))
    display_transceiver.extend([
        f"display interface brief | in {local_port}"
    ])
# Part 4: Pre-rollback block
pre_rollback_block = [
    f"""
4. ROLLBACK
rollback to configuration to label {target_network_element}
"""
]
# Part 5: Post-rollback save
post_rollback_block = [
    """
5. SAVE CONFIGURATION
commit
save
    """
]
# Combine all parts
final_output = "\n\n".join(
    header +
    config_blocks +
    post_config_block +
    display_transceiver +
    display_brief +
    pre_rollback_block +
    post_config_block)
# Save to txt file
output_path = Path(target_network_element + ".txt")
output_path.write_text(final_output)
