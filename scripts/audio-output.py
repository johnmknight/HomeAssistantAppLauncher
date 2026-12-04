"""
Desk audio: set the Windows default output, exactly as the Stream Deck keys do.

Invoked by the HA App Launcher when HA hits /launch-audio-output?key=<device>
(the John's Office dashboard "Headphones / Speakers" tile). Runs the same
.vbs targets as the Stream Deck Mini keys:
    toggle     -> C:\\Users\\john_\\dev\\AudioOutputToggle\\Toggle-AudioOutput.vbs
                  (flips Captain 780 <-> Monitor Speakers, badge + chime on the PC)
    headphones -> "Captain 780"       (via C:\\Users\\john_\\.dotnet\\tools\\Set-AudioOutput.ps1)
    speakers   -> "Monitor Speakers"
"""
import subprocess
import sys

TOOLS = r"C:\Users\john_\.dotnet\tools"
TARGETS = {
    "toggle": r"C:\Users\john_\dev\AudioOutputToggle\Toggle-AudioOutput.vbs",
    "headphones": TOOLS + r"\AudioOutput-Headphones.vbs",
    "speakers": TOOLS + r"\AudioOutput-Speakers.vbs",
}
CREATE_NO_WINDOW = 0x08000000

key = (sys.argv[1] if len(sys.argv) > 1 else "").lower()
if key not in TARGETS:
    print("[audio-output] unknown device:", key or "(none)", "- expected", "/".join(TARGETS))
    sys.exit(2)

r = subprocess.run(["wscript.exe", "//B", "//NoLogo", TARGETS[key]], creationflags=CREATE_NO_WINDOW, timeout=30)
print("[audio-output]", key, "wscript exit", r.returncode)
sys.exit(r.returncode)
