"""Export each slide of the deliverable to build/png/SlideN.PNG via PowerPoint COM (1600x900)."""
import os
import sys

import win32com.client

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
PPTX = os.path.join(ROOT, "deliverables", "Eduardo_Nicacio_GAIBL_Project.pptx")
OUT_DIR = os.path.join(ROOT, "build", "png")


def main():
    os.makedirs(OUT_DIR, exist_ok=True)
    app = win32com.client.Dispatch("PowerPoint.Application")
    pres = app.Presentations.Open(os.path.abspath(PPTX), ReadOnly=True, Untitled=False, WithWindow=False)
    try:
        pres.Export(os.path.abspath(OUT_DIR), "PNG", 1600, 900)
    finally:
        pres.Close()
        app.Quit()
    files = sorted(f for f in os.listdir(OUT_DIR) if f.lower().endswith(".png"))
    print("exported", len(files), "to", OUT_DIR)
    return 0


if __name__ == "__main__":
    sys.exit(main())
