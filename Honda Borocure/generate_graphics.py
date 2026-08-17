import os
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.patches as patches

output_dir = r"C:\Users\Administrator\source\repos\Honda\Tool Lifecycle Managament System\Honda V2\V 1.4.4\Honda\Honda Borocure"
os.makedirs(output_dir, exist_ok=True)

# ----------------------------------------------------
# 1. GENERATE TALLER, NEAT & SPACIOUS SYSTEM ARCHITECTURE DIAGRAM (honda_architecture.png)
# ----------------------------------------------------
fig, ax = plt.subplots(figsize=(12, 7.8), dpi=300)
fig.patch.set_facecolor('#FFFFFF')
ax.set_facecolor('#FFFFFF')

ax.set_xlim(0, 100)
ax.set_ylim(0, 100)
ax.axis('off')

# Title
ax.text(50, 96, "UNIFIED TOOL LIFECYCLE MANAGEMENT SYSTEM ARCHITECTURE", color='#003366', fontsize=13, fontweight='bold', ha='center')

# Column Definitions: (left_x, width, bg_color, border_color, header_bg, header_title)
columns = [
    (2, 21.5, '#F8FAFC', '#94A3B8', '#334155', '1. HARDWARE LAYER'),
    (27, 21.5, '#F0F9FF', '#0284C7', '#0284C7', '2. INGESTION & COMM'),
    (52, 21.5, '#F0FDFA', '#0D9488', '#0D9488', '3. CORE LOGIC ENGINE'),
    (77, 21.5, '#FFFBEB', '#D97706', '#B45309', '4. CENTRAL DATA LAYER')
]

# Draw Column Containers & Header Ribbons
for left_x, width, bg_col, border_col, header_bg, header_title in columns:
    # Outer column box (height=87, y=4)
    col_box = patches.FancyBboxPatch((left_x, 4), width, 87, boxstyle="round,pad=0.5", fc=bg_col, ec=border_col, lw=1.5)
    ax.add_patch(col_box)
    
    # Header ribbon (height=9.5, y=80.5)
    header_box = patches.FancyBboxPatch((left_x, 80.5), width, 9.5, boxstyle="round,pad=0.4", fc=header_bg, ec=header_bg, lw=1)
    ax.add_patch(header_box)
    ax.text(left_x + width/2, 85.2, header_title, color='#FFFFFF', fontsize=9.5, fontweight='bold', ha='center', va='center')

# Internal Cards per Column: (center_x, center_y, title_text, detail_text, border_color)
col_cards = [
    # Column 1 Cards (center_x = 12.75)
    (12.75, 67, "Measuring Instruments", "Vernier, Micrometer,\nBore & Depth Gauges", '#CBD5E1'),
    (12.75, 43, "Precision Gauges", "Plug, Ring, Snap &\nHeight Masters", '#CBD5E1'),
    (12.75, 19, "RFID Hardware", "USB Desktop Reader &\nWiFi Handheld Gun", '#CBD5E1'),

    # Column 2 Cards (center_x = 37.75)
    (37.75, 67, "CommManager.vb", "USB Serial Driver &\nHex Protocol Parsing", '#7DD3FC'),
    (37.75, 43, "RFIDApiServer.vb", "Embedded Kestrel REST\n(Port 8080 Listener)", '#7DD3FC'),
    (37.75, 19, "RFIDGunClient.vb", "WiFi Gun Integration\n(Real-time Tag Push)", '#7DD3FC'),

    # Column 3 Cards (center_x = 62.75)
    (62.75, 67, "6-Month Dual Cycle", "Yellow Cycle (Jan-Jun)\nGreen Cycle (Jul-Dec)", '#6EE7B7'),
    (62.75, 43, "35+ Metrology Engines", "4-Trial Mean, Error &\nTMU Uncertainty Calc", '#6EE7B7'),
    (62.75, 19, "Lifecycle Transitions", "Pending -> Issued -> Received\nWOP / WriteOff / Reintro", '#6EE7B7'),

    # Column 4 Cards (center_x = 87.75)
    (87.75, 67, "Dynamic Table Arch", "Auto-created SQL table\nper Type Category", '#FDE68A'),
    (87.75, 43, "Central Data Tables", "interchangeability &\nregular_calibration", '#FDE68A'),
    (87.75, 19, "EPPlus & Audit Trail", "Excel Scheduled Export\n& PDF Cert Storage", '#FDE68A')
]

# Draw Cards
for cx, cy, title, detail, card_border in col_cards:
    card = patches.FancyBboxPatch((cx-9.3, cy-9.5), 18.6, 19, boxstyle="round,pad=0.5", fc='#FFFFFF', ec=card_border, lw=1.2)
    ax.add_patch(card)
    ax.text(cx, cy+4, title, color='#0F172A', fontsize=9, fontweight='bold', ha='center', va='center')
    ax.text(cx, cy-4, detail, color='#475569', fontsize=8, fontweight='normal', ha='center', va='center', multialignment='center')

# Connecting Flow Arrows between Columns
arrow_props = dict(arrowstyle="-|>", lw=2, color='#00646E', mutation_scale=13)

# Connector Y positions
for y_pos in [67, 43, 19]:
    # Col 1 -> Col 2
    ax.annotate("", xy=(26.8, y_pos), xytext=(23.7, y_pos), arrowprops=arrow_props)
    # Col 2 -> Col 3
    ax.annotate("", xy=(51.8, y_pos), xytext=(48.7, y_pos), arrowprops=arrow_props)
    # Col 3 -> Col 4
    ax.annotate("", xy=(76.8, y_pos), xytext=(73.7, y_pos), arrowprops=arrow_props)

plt.tight_layout()
arch_path = os.path.join(output_dir, "honda_architecture.png")
plt.savefig(arch_path, bbox_inches='tight', dpi=300, facecolor=fig.get_facecolor(), transparent=False)
plt.close()
print("Saved taller neat honda_architecture.png")


# ----------------------------------------------------
# 2. GENERATE INTERCHANGE LIFECYCLE WORKFLOW (honda_workflow.png) - NEAT & SPACIOUS
# ----------------------------------------------------
fig, ax = plt.subplots(figsize=(11, 5.2), dpi=300)
fig.patch.set_facecolor('#FFFFFF')
ax.set_facecolor('#FFFFFF')
ax.set_xlim(0, 100)
ax.set_ylim(0, 100)
ax.axis('off')

# Title
ax.text(50, 94, "TOOL LIFECYCLE STATE TRANSITION MATRIX", color='#003366', fontsize=12, fontweight='bold', ha='center')

# Node definitions: (center_x, center_y, bg_color, border_color, title_text)
nodes = {
    'Pending': (16, 70, '#FFFBEB', '#D97706', 'Pending'),
    'Issued': (50, 70, '#EFF6FF', '#2563EB', 'Issued'),
    'Received': (84, 70, '#ECFDF5', '#059669', 'Received'),
    'WOP': (16, 22, '#FEF2F2', '#DC2626', 'WOP\n(Without Possession)'),
    'Temp Issue': (40, 22, '#FFFBEB', '#B45309', 'Temp Issuance'),
    'Write Off': (64, 22, '#FEF2F2', '#B91C1C', 'Write Off'),
    'Reintroduced': (88, 22, '#EEF2FF', '#4F46E5', 'Reintroduced')
}

# Draw boxes
for key, (cx, cy, bg, border, label) in nodes.items():
    patch = patches.FancyBboxPatch((cx-9, cy-7), 18, 14, boxstyle="round,pad=0.5", fc=bg, ec=border, lw=1.8)
    ax.add_patch(patch)
    ax.text(cx, cy, label, color='#1E293B', fontsize=8.5, fontweight='bold', ha='center', va='center', multialignment='center')

# Helper for neat arrows with label backgrounds
def draw_step_arrow(start_pos, end_pos, label_text, color, label_offset=(0, 0)):
    arrow_props = dict(arrowstyle="-|>", lw=2, color=color, mutation_scale=12)
    ax.annotate("", xy=end_pos, xytext=start_pos, arrowprops=arrow_props)
    
    mid_x = (start_pos[0] + end_pos[0]) / 2 + label_offset[0]
    mid_y = (start_pos[1] + end_pos[1]) / 2 + label_offset[1]
    
    bbox_props = dict(boxstyle="round,pad=0.3", fc='#FFFFFF', ec=color, lw=1)
    ax.text(mid_x, mid_y, label_text, color=color, fontsize=8, fontweight='bold', ha='center', va='center', bbox=bbox_props)

# 1. Pending -> Issued (Horizontal)
draw_step_arrow((25.5, 70), (40.5, 70), "Issue", '#2563EB', label_offset=(0, 0))

# 2. Issued -> Received (Horizontal)
draw_step_arrow((59.5, 70), (74.5, 70), "Receive", '#059669', label_offset=(0, 0))

# 3. Pending -> WOP (Vertical Down)
draw_step_arrow((16, 62.5), (16, 29.5), "Missing Tool", '#DC2626', label_offset=(0, 0))

# 4. Issued -> Temp Issue (Diagonal Down-Left)
draw_step_arrow((47, 62.5), (42, 29.5), "Temp Loan", '#B45309', label_offset=(0, 0))

# 5. Received -> Write Off (Diagonal Down-Left)
draw_step_arrow((81, 62.5), (67, 29.5), "Scrap / PDF", '#B91C1C', label_offset=(0, 0))

# 6. Write Off -> Reintroduced (Horizontal)
draw_step_arrow((73.5, 22), (78.5, 22), "Recovered", '#4F46E5', label_offset=(0, 0))

plt.tight_layout()
wf_path = os.path.join(output_dir, "honda_workflow.png")
plt.savefig(wf_path, bbox_inches='tight', dpi=300, facecolor=fig.get_facecolor(), transparent=False)
plt.close()
print("Saved neat honda_workflow.png")
