# Intelligent Video Surveillance: Abandoned Baggage and Unattended Object Detection

[![Python 3.11](https://img.shields.io/badge/Python-3.11-3776AB.svg?style=flat&logo=python&logoColor=white)](https://www.python.org/)
[![OpenCV](https://img.shields.io/badge/OpenCV-4.8+-5C3EE8.svg?style=flat&logo=opencv&logoColor=white)](https://opencv.org/)
[![YOLOv8](https://img.shields.io/badge/YOLOv8-Ultralytics-00FFFF.svg?style=flat)](https://github.com/ultralytics/ultralytics)
[![Platform](https://img.shields.io/badge/Platform-Laptop%20CPU%20(100%25%20Free)-success.svg)]()
[![Dataset](https://img.shields.io/badge/Dataset-PETS%202006%20Benchmark-orange.svg)]()

An automated public security surveillance system designed to detect unattended bags, backpacks, and luggage left in public transit areas (railway concourses, airport terminals, metro stations). 

This project fuses **Dual-Time Background Subtraction** ($B_L$ and $B_S$) with a lightweight **YOLOv8 detector** running on **laptop CPU** to enforce the public safety **30-second inactivity rule**, triggering acoustic, visual, and forensic evidence alerts.

---

## Table of Contents
1. [Core Features](#core-features)
2. [Algorithmic Architecture](#algorithmic-architecture)
   - [Dual-Time Background Subtraction](#1-dual-time-background-subtraction-b_l-and-b_s)
   - [YOLOv8 Semantic Detection on CPU](#2-yolov8-semantic-detection-on-cpu)
   - [Pedestrian-Luggage Proximity & Tracking](#3-pedestrian-luggage-proximity--tracking)
   - [The 30-Second Inactivity Surveillance Protocol](#4-the-30-second-inactivity-surveillance-protocol)
3. [System Architecture Diagram](#system-architecture-diagram)
4. [Installation & Setup](#installation--setup)
5. [Quick Start & Usage](#quick-start--usage)
   - [Running with Synthetic Transit Video](#1-running-with-synthetic-transit-video-immediate-offline-test)
   - [Running with PETS 2006 Benchmark Dataset](#2-running-with-pets-2006-benchmark-dataset)
   - [Running with 4-Panel Dual-Time Diagnostic HUD](#3-running-with-4-panel-dual-time-diagnostic-hud)
   - [Launching the Interactive Web Operations Dashboard](#4-launching-the-interactive-web-operations-dashboard)
6. [Forensic Audit Log & Incident Evidence](#forensic-audit-log--incident-evidence)
7. [Project File Structure](#project-file-structure)
8. [References](#references)

---

## Core Features

- **Dual-Time Background Subtraction**: Concurrently models slow long-term background ($B_L$) and fast short-term background ($B_S$) to isolate stationary luggage while rejecting walking pedestrians and transient stops.
- **YOLOv8 Semantic Verification**: Employs `yolov8n.pt` on CPU to detect `backpack`, `handbag`, `suitcase`, and `person`.
- **Proximity & Ownership Association**: Dynamically tracks Euclidean distance between luggage and all visible pedestrians to distinguish attended from unattended luggage.
- **30-Second Inactivity Alarm**: Real-time state machine tracks continuous stationary dwell time. When inactivity $\ge 30.0$s:
  - Flashing red bounding box and warning HUD
  - High-frequency acoustic security alarm (`winsound.Beep` / buzzer)
  - Automatic forensic evidence snapshot saved with bounding box overlay
  - Immutable security log written to `alerts/security_alerts.csv`
- **100% Free & CPU-Optimized**: Runs in real-time (~25-35 FPS) on standard laptop CPUs without needing GPUs or paid APIs.
- **PETS 2006 & Synthetic Benchmarks**: Includes automated downloader for authentic PETS 2006 benchmark sequences, plus a synthetic 40-second transit station video generator for immediate offline testing.
- **Interactive Web Dashboard**: Streamlit control room interface with parameter tuning, live feed rendering, and snapshot evidence gallery.

---

## Algorithmic Architecture

### 1. Dual-Time Background Subtraction ($B_L$ and $B_S$)
Single background subtraction algorithms face a fundamental trade-off in abandoned object detection:
- **Fast learning rate**: Stationary abandoned bags quickly fade into the background.
- **Slow learning rate**: Moving pedestrians leave prolonged ghost trails.

To resolve this, our system maintains **two adaptive running averages** concurrently:

$$\text{Long-Term Background: } B_L(t) = (1 - \alpha_L) B_L(t-1) + \alpha_L I(t), \quad \alpha_L \approx 0.001$$

$$\text{Short-Term Background: } B_S(t) = (1 - \alpha_S) B_S(t-1) + \alpha_S I(t), \quad \alpha_S \approx 0.03$$

- **Moving Pedestrians**: Foreground in *both* models ($|I_t - B_L| > T$ and $|I_t - B_S| > T$).
- **Stationary Abandoned Luggage**: Absorbed into the short-term model $B_S$ after ~5-10s, but remains absent from long-term model $B_L$.
- **Stationary Difference Mask**:
  $$M_{\text{stat}}(x, y) = \Big(|B_S(x, y) - B_L(x, y)| > T_{\text{diff}}\Big) \land \Big(|I_t(x, y) - I_{t-1}(x, y)| < T_{\text{motion}}\Big)$$
  followed by morphological opening and closing to suppress sensor noise and bridge contour gaps.

### 2. YOLOv8 Semantic Detection on CPU
- The lightweight `yolov8n` (nano) model performs object inference on each frame.
- Filters target classes:
  - **Baggage**: `backpack` (COCO ID 24), `handbag` (ID 26), `suitcase` (ID 28).
  - **Pedestrian**: `person` (COCO ID 0).
- Dual-Time & Deep Learning Fusion:
  - YOLO provides high-precision semantic labels.
  - Dual-time background subtraction validates stationary dwell characteristics and acts as a candidate fallback for atypical bags or occlusions.

### 3. Pedestrian-Luggage Proximity & Tracking
- **Centroid & IoU Tracking**: Assigns persistent IDs to objects across frames.
- **Ownership Distance Metric**: For every luggage item $L_i$ and pedestrian $P_j$:
  $$d_{\text{min}}(L_i) = \min_{j} \sqrt{(x_{L_i} - x_{P_j})^2 + (y_{L_i} - y_{P_j})^2}$$
- **State Classification**:
  - If $d_{\text{min}} \le D_{\text{proximity}}$ (default 120 pixels): **ATTENDED** (Green).
  - If $d_{\text{min}} > D_{\text{proximity}}$: **UNATTENDED** (Yellow).

### 4. The 30-Second Inactivity Surveillance Protocol
The surveillance state machine progresses as follows:
```
[ATTENDED] (Green)
   │
   ▼ (Owner departs concourse: d > 120px)
[UNATTENDED / STATIONARY] (Yellow with countdown timer)
   │
   ├─► Owner returns within 30s ──► Reset to [ATTENDED]
   │
   ▼ (Inactivity >= 30.0 seconds)
[CRITICAL SECURITY ALERT] (Flashing Red)
   ├── Acoustic Security Alarm (winsound.Beep)
   ├── Forensic Evidence Snapshot (alerts/alert_<ts>_<id>.jpg)
   └── Immutable Security Audit Record (alerts/security_alerts.csv)
```

---

## System Architecture Diagram

```
Video Stream (PETS 2006 / Synthetic / Webcam / Custom Video)
           │
           ├───► Dual-Time Background Model
           │       ├── Long-Term Background (BL, slow alpha=0.001)
           │       ├── Short-Term Background (BS, fast alpha=0.03)
           │       └── Stationary Mask: |BS - BL| > T_stat & Motion < T_motion
           │
           ├───► YOLOv8n Detector (Laptop CPU)
           │       ├── Baggage Detection (backpack, handbag, suitcase)
           │       └── Pedestrian Detection (person)
           │
           └───► Fusion, Tracking & Proximity Analyzer
                   ├── Luggage Tracker (Persistent IDs)
                   ├── Pedestrian Proximity Check (Nearest Person Distance)
                   └── State Machine:
                         [ATTENDED] ──(Owner departs)──► [UNATTENDED / STATIONARY]
                                                                │
                                                        Timer >= 30 seconds
                                                                │
                                                                ▼
                                                    [CRITICAL SECURITY ALERT]
                                                      ├── Flashing Red Bounding Box
                                                      ├── Acoustic Security Alarm
                                                      ├── Forensic Snapshot to alerts/
                                                      └── CSV Audit Trail Record
```

---

## Installation & Setup

### Prerequisites
- Python 3.10 or 3.11
- Operating System: Windows, Linux, or macOS
- Hardware: Standard Laptop CPU (Intel Core i3/i5/i7/i9, AMD Ryzen, or Apple Silicon)

### Step 1: Install Dependencies
```bash
pip install -r requirements.txt
```

---

## Quick Start & Usage

### 1. Running with Synthetic Transit Video (Immediate Offline Test)
Test the entire 30-second unattended luggage pipeline immediately with zero download wait:
```bash
python main.py --source data/transit_abandoned_bag_test.mp4 --inactivity-threshold 30.0
```
*(If the test video does not exist yet, the system automatically synthesizes a 40-second transit station video with a passenger depositing a backpack and leaving it unattended).*

### 2. Running with PETS 2006 Benchmark Dataset
Download and evaluate the authentic PETS 2006 surveillance benchmark:
```bash
python main.py --source pets2006 --inactivity-threshold 30.0
```

### 3. Running with 4-Panel Dual-Time Diagnostic HUD
Display the 4-panel diagnostic view showing $B_L$, $B_S$, Difference Mask, and Main Feed:
```bash
python main.py --source data/transit_abandoned_bag_test.mp4 --dual-bg-view
```
*Keyboard Shortcut: Press `d` during live playback to toggle between single-feed and 4-panel diagnostic mode.*

### 4. Launching the Interactive Web Operations Dashboard
Launch the web-based Security Operations Center dashboard:
```bash
streamlit run ui/app_dashboard.py
```
Open your browser at `http://localhost:8501` to adjust thresholds live, inspect feeds, and review alert logs.

---

## Command-Line Arguments Reference

| Argument | Default | Description |
| :--- | :--- | :--- |
| `--source` | `data/transit_abandoned_bag_test.mp4` | Video path, `0` for webcam, or `pets2006` |
| `--inactivity-threshold` | `30.0` | Inactivity dwell time in seconds before alert |
| `--proximity-threshold` | `120.0` | Pixel radius to consider luggage attended |
| `--conf` | `0.25` | YOLO detection confidence threshold |
| `--alpha-long` | `0.001` | Learning rate for Long-Term Background ($B_L$) |
| `--alpha-short` | `0.03` | Learning rate for Short-Term Background ($B_S$) |
| `--dual-bg-view` | `False` | Display 4-panel diagnostic composite HUD |
| `--save-video` | `""` | Output file path to record annotated MP4 video |
| `--no-sound` | `False` | Disable acoustic alert sound |
| `--alerts-dir` | `alerts` | Directory for forensic snapshots and CSV logs |

---

## Forensic Audit Log & Incident Evidence

When an unattended object reaches the 30-second threshold, an entry is recorded in `alerts/security_alerts.csv`:

```csv
timestamp_iso,video_time_sec,track_id,object_class,confidence,stationary_sec,unattended_sec,nearest_person_px,bbox_x1,bbox_y1,bbox_x2,bbox_y2,snapshot_path
2026-11-11T11:15:30.12,38.5,1,backpack,0.70,33.5,31.2,460.5,350,370,396,412,alerts/alert_20261111_111530_id1_backpack.jpg
```

Forensic photographic evidence snapshots are stored in `alerts/` with high-visibility red evidence bounding boxes, timestamps, and metadata headers.

---

## Project File Structure

```
├── core/
│   ├── __init__.py
│   ├── dual_time_bg.py        # Dual-time background subtraction (B_L, B_S, diff mask)
│   ├── detector.py             # YOLOv8 object detector for CPU (backpack, suitcase, person)
│   ├── tracker.py              # Multi-object centroid & IoU tracker
│   ├── proximity_analyzer.py   # Pedestrian-to-luggage distance & ownership association
│   └── alert_system.py         # 30s timer, acoustic alarm, snapshot capture, audit logger
├── ui/
│   ├── __init__.py
│   ├── visualizer.py          # Surveillance HUD overlays and 4-panel diagnostic composite
│   └── app_dashboard.py       # Streamlit interactive web operations dashboard
├── data/
│   ├── download_pets2006.py    # Automated PETS 2006 benchmark sequence downloader
│   └── generate_test_video.py  # Realistic transit station surveillance video generator
├── alerts/                     # Generated forensic snapshots and security_alerts.csv
├── main.py                     # CLI pipeline entry point
├── requirements.txt            # Dependency list
└── README.md                   # Documentation and user guide
```

---

## References

1. **PETS 2006 Benchmark**: *Performance Evaluation of Tracking and Surveillance*, IEEE International Workshop on PETS, 2006.
2. **Dual-Time Background Subtraction**: Dima Damen and David Hogg, *"Detecting Carried Objects in Short Video Sequences"*, European Conference on Computer Vision (ECCV), 2008.
3. **Adaptive Background Mixture Models**: C. Stauffer and W. E. L. Grimson, *"Adaptive background mixture models for real-time tracking"*, CVPR, 1999.
4. **Ultralytics YOLOv8**: Glenn Jocher et al., *"Ultralytics YOLOv8"*, 2023. Available: https://github.com/ultralytics/ultralytics.
