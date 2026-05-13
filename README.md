# Driver Fatigue Detection System

A real-time driver fatigue monitoring system that uses computer vision and facial landmark analysis to detect and track signs of driver fatigue during a shift. The system captures eye and facial metrics from a webcam feed, logs structured session data, and presents it through an interactive live web dashboard with PDF report export.

---

## Project Description

The Driver Fatigue Detection System is designed to improve road safety by continuously analyzing a driver's facial behaviour throughout a shift. Using MediaPipe for facial landmark detection and OpenCV for video capture, the system measures key fatigue indicators in real time — including eye aspect ratio (EAR), PERCLOS, mouth aspect ratio (MAR), blink rate, yawn frequency, micro-sleep events, and head pose angles. These metrics are combined into a composite **Driver Fatigue Risk Index (DFRI)** score that classifies a driver's state as Normal, Mild, Moderate, Severe, or Critical.

Session data is logged continuously to both a CSV file and a formatted Excel workbook. At the end of a session, the system generates post-drive analytics including fatigue timelines, heatmaps, and event distribution charts. Shift assignment is automatic — the system reads the system clock at startup and maps the current time to a pre-configured driver and shift.

The companion dashboard (`launch_dashboard_V2.py`) serves a local web UI that watches the session data directory, polls for updates every 4 seconds, and displays all session metrics, charts, and alert distributions. Any session can be exported as a professionally formatted PDF report directly from the browser.

---

## Project Structure

```
.
├── module4.py                  # Core fatigue detection engine and data logger
├── launch_dashboard_V2.py      # Live web dashboard and PDF report server
└── fatigue_detection_data/     # Auto-created at runtime
    └── session_YYYYMMDD_HHMMSS/
        ├── metrics.csv
        ├── fatigue_data.xlsx
        ├── events.json
        ├── alerts.json
        ├── session_summary.json
        └── visualizations/
            ├── fatigue_timeline.png
            ├── fatigue_heatmap.png
            └── event_distribution.png
```

---

## Usage

### 1. Run the Fatigue Detector

Start the real-time detection engine. The system will auto-detect your current shift and begin logging.

```bash
python module4.py
```

**In-session keyboard controls:**

| Key | Action |
|-----|--------|
| `q` | Quit and generate end-of-session report |
| `r` | Reset calibration (counters are preserved) |
| `s` | Print quick stats to terminal |
| `g` | Generate visualisation charts immediately |
| `v` | View current session data directory info |

### 2. Launch the Live Dashboard

In a separate terminal, start the dashboard server. It will open a browser window automatically.

```bash
python launch_dashboard_V2.py
```

The dashboard is served at `http://localhost:8765` and refreshes automatically every 4 seconds as new session data arrives. To download a PDF report for any session, select the session and click **Download PDF Report** in the browser.

> Both scripts can run simultaneously. Start `module4.py` first, then `launch_dashboard_V2.py`.

---

## Prerequisites

### System Requirements

- **OS:** Windows (required for `winsound` audio alerts in `module4.py`)
- **Python:** 3.8 or higher
- **Webcam:** Any USB or built-in webcam accessible at index 0, 1, or 2

### Python Dependencies

Install all required packages via pip:

```bash
pip install opencv-python mediapipe numpy matplotlib seaborn openpyxl reportlab
```

| Package | Purpose |
|---------|---------|
| `opencv-python` | Webcam capture and frame rendering |
| `mediapipe` | Facial landmark detection (468 landmarks) |
| `numpy` | Numerical computations for metric calculations |
| `matplotlib` | Post-session chart and visualisation generation |
| `seaborn` | Heatmap generation |
| `openpyxl` | Excel workbook creation and logging |
| `reportlab` | Server-side PDF report generation |

> `openpyxl`, `reportlab`, and `matplotlib` are also auto-installed by `launch_dashboard_V2.py` on first run if not already present.

### Shift Configuration

Driver and shift assignments are defined in the `AutoDriverShiftManager.SHIFT_TABLE` in `module4.py`. Edit this table to match your actual drivers and shift times before deployment:

```python
SHIFT_TABLE = [
    (6,  14, "Day",   "Driver One",   "DRV-001"),
    (14, 22, "Mid",   "Driver Two",   "DRV-002"),
    (22,  6, "Night", "Driver Three", "DRV-003"),
]
```

---

## Key Metrics Tracked

| Metric | Description |
|--------|-------------|
| **DFRI Score** | Composite Driver Fatigue Risk Index (0–100) |
| **EAR** | Eye Aspect Ratio — measures eye openness |
| **PERCLOS** | Percentage of eye closure over time |
| **MAR** | Mouth Aspect Ratio — yawn detection |
| **Blink Rate** | Blinks per 30-second window |
| **Micro-Sleeps** | Detected involuntary eye closure events |
| **Head Pitch / Yaw** | Head pose for nodding and distraction detection |
| **Alert Level** | 0 (None) to 3 (High) severity classification |
| **Break Urgency** | None / Moderate / High recommendation |
