"""
Streamlit Web Operations Dashboard for Public Transit Security Surveillance.

Provides an interactive graphical interface to:
- Select surveillance video feeds (PETS 2006, Synthetic Transit Sim, Webcam, or Upload)
- Tune parameters live (Inactivity Threshold [default 30s], Proximity Radius, Background Alphas)
- View 4-Panel Dual-Time Background Diagnostics
- Review real-time security alerts, forensic evidence snapshots, and export audit logs
"""

import os
import glob
import pandas as pd
import streamlit as st
import cv2
import numpy as np
from PIL import Image

# Add root directory to path for imports
import sys
sys.path.append(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from core.dual_time_bg import DualTimeBackgroundModel
from core.detector import YOLOSurveillanceDetector
from core.tracker import ObjectTracker
from core.proximity_analyzer import ProximityAnalyzer
from core.alert_system import AlertSystem, AlertState
from ui.visualizer import SurveillanceVisualizer
from data.generate_test_video import generate_transit_simulation_video


def setup_page():
    st.set_page_config(
        page_title="Intelligent Video Surveillance - Unattended Object Detection",
        page_icon="🛡️",
        layout="wide"
    )

    st.markdown("""
        <style>
        .main-header {
            font-size: 2.2rem;
            font-weight: 700;
            color: #00d2ff;
            margin-bottom: 0.2rem;
        }
        .sub-header {
            font-size: 1.1rem;
            color: #a0aec0;
            margin-bottom: 1.5rem;
        }
        .metric-card {
            background-color: #1a202c;
            border-radius: 8px;
            padding: 15px;
            border-left: 4px solid #00d2ff;
        }
        .alert-card {
            background-color: #4a1515;
            border-radius: 8px;
            padding: 15px;
            border-left: 4px solid #ff3333;
        }
        </style>
    """, unsafe_allow_html=True)


def main():
    setup_page()

    st.markdown('<div class="main-header">🛡️ Public Transit Security Surveillance System</div>', unsafe_allow_html=True)
    st.markdown('<div class="sub-header">Automated Abandoned Baggage and Unattended Object Detection using Dual-Time Background Subtraction & YOLOv8</div>', unsafe_allow_html=True)

    # Sidebar Configuration
    st.sidebar.header("⚙️ Surveillance Settings")

    feed_option = st.sidebar.selectbox(
        "Surveillance Video Feed",
        [
            "Synthetic Transit Station Sim (40s, 30s Abandoned Bag)",
            "PETS 2006 Benchmark Sequence",
            "Upload Custom Video File"
        ]
    )

    inactivity_thresh = st.sidebar.slider(
        "⏱️ Inactivity Alert Threshold (seconds)",
        min_value=5.0,
        max_value=60.0,
        value=30.0,
        step=1.0,
        help="Standard public transit protocol is 30 seconds."
    )

    proximity_thresh = st.sidebar.slider(
        "🚶 Owner Proximity Radius (pixels)",
        min_value=40.0,
        max_value=300.0,
        value=120.0,
        step=10.0,
        help="Max distance between luggage and nearest pedestrian to consider it attended."
    )

    st.sidebar.subheader("🔬 Dual-Time Background Model")
    alpha_long = st.sidebar.number_input("Long-Term Alpha (B_L, slow)", value=0.001, format="%.4f")
    alpha_short = st.sidebar.number_input("Short-Term Alpha (B_S, fast)", value=0.03, format="%.3f")
    dual_bg_view = st.sidebar.checkbox("Show 4-Panel Diagnostic HUD", value=True)

    st.sidebar.subheader("🤖 YOLOv8 Detector")
    conf_thresh = st.sidebar.slider("Confidence Threshold", 0.15, 0.90, 0.25, 0.05)

    # Determine video file path
    video_path = ""
    if "Synthetic" in feed_option:
        video_path = "data/transit_abandoned_bag_test.mp4"
        if not os.path.exists(video_path):
            with st.spinner("Generating realistic transit surveillance simulation video..."):
                generate_transit_simulation_video(video_path)
    elif "PETS 2006" in feed_option:
        video_path = "data/pets2006_sample.mp4"
        if not os.path.exists(video_path):
            st.info("Downloading PETS 2006 benchmark sequence...")
            from data.download_pets2006 import setup_pets2006_data
            video_path = setup_pets2006_data()
    else:
        uploaded_file = st.sidebar.file_uploader("Upload Surveillance Video", type=["mp4", "avi", "mov"])
        if uploaded_file is not None:
            video_path = os.path.join("data", uploaded_file.name)
            os.makedirs("data", exist_ok=True)
            with open(video_path, "wb") as f:
                f.write(uploaded_file.getbuffer())

    # Dashboard Metrics Row
    col1, col2, col3, col4 = st.columns(4)
    with col1:
        st.metric("Inactivity Limit", f"{inactivity_thresh:.0f} sec")
    with col2:
        st.metric("Proximity Radius", f"{proximity_thresh:.0f} px")
    with col3:
        st.metric("Detector Model", "YOLOv8n (CPU)")
    with col4:
        st.metric("Background Model", "Dual-Time (|B_S - B_L|)")

    # Processing and Live Feed Area
    st.subheader("📹 Live Surveillance Monitoring Feed")

    run_button = st.button("▶️ Start Surveillance Analysis", type="primary")

    video_placeholder = st.empty()
    status_placeholder = st.empty()

    if run_button and video_path and os.path.exists(video_path):
        cap = cv2.VideoCapture(video_path)
        fps = cap.get(cv2.CAP_PROP_FPS) or 25.0

        dual_bg = DualTimeBackgroundModel(
            alpha_long=alpha_long,
            alpha_short=alpha_short,
            threshold_diff=25
        )
        detector = YOLOSurveillanceDetector(
            model_name="yolov8n.pt",
            conf_threshold=conf_thresh,
            device="cpu"
        )
        luggage_tracker = ObjectTracker(max_missing_frames=20, max_distance=80.0)
        person_tracker = ObjectTracker(max_missing_frames=15, max_distance=100.0)
        proximity_analyzer = ProximityAnalyzer(proximity_threshold=proximity_thresh)
        alert_system = AlertSystem(inactivity_threshold=inactivity_thresh, alerts_dir="alerts")
        visualizer = SurveillanceVisualizer(inactivity_threshold=inactivity_thresh)

        frame_idx = 0
        stop_btn = st.button("⏹️ Stop Stream")

        while cap.isOpened() and not stop_btn:
            ret, frame = cap.read()
            if not ret:
                break

            frame_idx += 1
            v_time = frame_idx / fps

            stationary_mask, candidates = dual_bg.update(frame)
            lug_dets, person_dets = detector.detect(frame)

            # Fallback fusion for candidates
            if len(lug_dets) == 0 and len(candidates) > 0:
                for cand in candidates:
                    cw, ch = cand["bbox"][2], cand["bbox"][3]
                    if 20 <= cw <= 200 and 20 <= ch <= 200:
                        x1, y1, x2, y2 = cand["coords"]
                        lug_dets.append({
                            "bbox": (x1, y1, x2, y2),
                            "xywh": cand["bbox"],
                            "centroid": cand["centroid"],
                            "confidence": 0.70,
                            "class_id": 24,
                            "class_name": "backpack"
                        })

            lug_tracks = luggage_tracker.update(lug_dets, v_time)
            person_tracks = person_tracker.update(person_dets, v_time)

            proximity_analyzer.analyze(
                lug_tracks, person_tracks, stationary_mask, candidates, v_time
            )

            alert_system.evaluate_tracks(lug_tracks, frame, v_time)

            active_threats = sum(
                1 for l in lug_tracks
                if getattr(l, "alert_state", None) == AlertState.ABANDONED_ALERT
            )

            hud = visualizer.render_hud(
                frame=frame,
                luggage_tracks=lug_tracks,
                person_tracks=person_tracks,
                video_time=v_time,
                fps=fps,
                active_alerts_count=active_threats
            )

            if dual_bg_view:
                disp = visualizer.create_composite_view(hud, dual_bg.get_diagnostics())
            else:
                disp = hud

            disp_rgb = cv2.cvtColor(disp, cv2.COLOR_BGR2RGB)
            video_placeholder.image(disp_rgb, channels="RGB", use_container_width=True)

            status_placeholder.info(
                f"Video Time: {v_time:.1f}s | Tracked Luggage: {len(lug_tracks)} | "
                f"Tracked Persons: {len(person_tracks)} | Threats: {active_threats}"
            )

        cap.release()
        st.success("Surveillance stream analysis completed.")

    # Forensic Incident Audit Log & Evidence Section
    st.divider()
    st.subheader("🚨 Incident Evidence & Forensic Audit Trail")

    log_csv = "alerts/security_alerts.csv"
    if os.path.exists(log_csv):
        df = pd.read_csv(log_csv)
        if not df.empty:
            st.dataframe(df, use_container_width=True)

            # Snapshots Gallery
            st.markdown("#### 📸 Captured Forensic Evidence Snapshots")
            snapshot_files = sorted(glob.glob("alerts/*.jpg"), key=os.path.getmtime, reverse=True)
            if snapshot_files:
                cols = st.columns(min(3, len(snapshot_files)))
                for idx, snap_path in enumerate(snapshot_files[:6]):
                    with cols[idx % 3]:
                        img = Image.open(snap_path)
                        st.image(img, caption=os.path.basename(snap_path), use_container_width=True)
        else:
            st.info("No security incidents logged yet. Run surveillance to evaluate feeds.")
    else:
        st.info("No alerts recorded yet. Incidents exceeding 30s inactivity will be logged here.")


if __name__ == "__main__":
    main()
