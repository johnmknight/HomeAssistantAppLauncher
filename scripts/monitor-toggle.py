"""
Desk monitor: flip the AOC AG493UCX input between this PC (DP1) and the laptop (HDMI1).

Invoked by the HA App Launcher when HA hits /launch-monitor-toggle (the John's Office
dashboard "Screen" tile). Delegates to C:\\Users\\john_\\dev\\AocInputSwitch\\Toggle-AocInput.vbs,
the same target the Stream Deck key uses (AocSettings.exe --toggle when built, else
the PowerShell fallback). Rule: DP1 -> HDMI1, anything else -> DP1.

The launcher keeps running on the PC while the monitor shows the laptop, so the
dashboard can always switch it back.
"""
import subprocess
import sys

VBS = r"C:\Users\john_\dev\AocInputSwitch\Toggle-AocInput.vbs"
CREATE_NO_WINDOW = 0x08000000

r = subprocess.run(["wscript.exe", "//B", "//NoLogo", VBS], creationflags=CREATE_NO_WINDOW, timeout=30)
print("[monitor-toggle] wscript exit", r.returncode)
sys.exit(r.returncode)
