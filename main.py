"""
Intelligent Video Surveillance - Abandoned Baggage and Unattended Object Detection.

Main execution entry point combining:
1. Dual-Time Background Subtraction (B_L and B_S)
2. YOLOv8 Object Detection on CPU (backpack, handbag, suitcase, person)
3. Pedestrian-Luggage Proximity Analysis & Persistent Tracking
4. 30-Second Inactivity Surveillance Protocol with Automated Alarms & Snapshots
"""

import os
import sys
import time
import argparse
import cv2
import numpy as np

from core.dual_time_bg import DualTimeBackgroundModel
from core.detector import YOLOSurveillanceDetector
from core.tracker import ObjectTracker, TrackedObject
from core.proximity_analyzer import ProximityAnalyzer
from core.alert_system import AlertSystem, AlertState
from ui.visualizer import SurveillanceVisualizer
from data.generate_test_video import generate_transit_simulation_video


def parse_arguments():
    """Parse command-line arguments."""
    parser = argparse.ArgumentParser(
        description="Intelligent Video Surveillance - Abandoned Baggage and Unattended Object Detection"
    )
    parser.add_argument(
        "--source",
        type=str,
        default="data/transit_abandoned_bag_test.mp4",
        help="Path to video file, '0' for webcam, or 'pets2006' for benchmark sequence."
    )
    parser.add_argument(
        "--inactivity-threshold",
        type=float,
        default=30.0,
        help="Inactivity threshold in seconds before triggering security alert (default: 30.0s)."
    )
    parser.add_argument(
        "--proximity-threshold",
        type=float,
        default=120.0,
        help="Max pixel distance between person and luggage to consider it attended (default: 120px)."
    )
    parser.add_argument(
        "--conf",
        type=float,
        default=0.25,
        help="YOLO detection confidence threshold (default: 0.25)."
    )
    parser.add_argument(
        "--alpha-long",
        type=float,
        default=0.001,
        help="Long-term background model learning rate B_L (default: 0.001)."
    )
    parser.add_argument(
        "--alpha-short",
        type=float,
        default=0.03,
        help="Short-term background model learning rate B_S (default: 0.03)."
    )
    parser.add_argument(
        "--dual-bg-view",
        action="store_true",
        help="Display 4-panel composite view showing B_L, B_S, Difference Mask, and Main Feed."
    )
    parser.add_argument(
        "--save-video",
        type=str,
        default="",
        help="Optional output path to export annotated surveillance video."
    )
    parser.add_argument(
        "--alerts-dir",
        type=str,
        default="alerts",
        help="Directory to save forensic alert snapshots and CSV audit log."
    )
    parser.add_argument(
        "--no-sound",
        action="store_true",
        help="Disable acoustic alarm sound."
    )
    parser.add_argument(
        "--max-frames",
        type=int,
        default=0,
        help="Stop processing after N frames (useful for headless automated tests)."
    )
    parser.add_argument(
        "--headless",
        action="store_true",
        help="Run without displaying OpenCV GUI window."
    )

    return parser.parse_args()


def resolve_video_source(source_arg: str) -> str:
    """Resolve video source argument to an accessible file or camera."""
    if source_arg == "0" or source_arg == "webcam":
        return 0

    if source_arg == "pets2006":
        from data.download_pets2006 import setup_pets2006_data
        pets_path = setup_pets2006_data()
        if pets_path and os.path.exists(pets_path):
            return pets_path
        print("[Notice] PETS 2006 download unavailable, falling back to synthetic test video.")
        source_arg = "data/transit_abandoned_bag_test.mp4"

    # If the default synthetic test video doesn't exist yet, generate it automatically
    if source_arg == "data/transit_abandoned_bag_test.mp4" and not os.path.exists(source_arg):
        print("[Info] Synthetic transit test video not found. Generating now...")
        generate_transit_simulation_video(source_arg, duration_sec=40.0, fps=25)

    return source_arg


def run_surveillance_pipeline(args):
    """Execute the surveillance detection, tracking, and alerting pipeline."""
    video_source = resolve_video_source(args.source)
    print(f"\n==================================================================")
    print(f"  INTELLIGENT VIDEO SURVEILLANCE SYSTEM")
    print(f"  Abandoned Baggage and Unattended Object Detection")
    print(f"==================================================================")
    print(f"  Source Video:         {video_source}")
    print(f"  Inactivity Threshold: {args.inactivity_threshold:.1f} seconds")
    print(f"  Proximity Threshold:  {args.proximity_threshold:.1f} pixels")
    print(f"  Background Alphas:    Long={args.alpha_long}, Short={args.alpha_short}")
    print(f"  Dual-BG 4-Panel View: {args.dual_bg_view}")
    print(f"  Alerts Storage:       {args.alerts_dir}/")
    print(f"==================================================================\n")

    # Open video capture
    cap = cv2.VideoCapture(video_source)
    if not cap.isOpened():
        print(f"[Fatal Error] Could not open video source: {video_source}")
        return

    fps = cap.get(cv2.CAP_PROP_FPS) or 25.0
    frame_width = int(cap.get(cv2.CAP_PROP_FRAME_WIDTH))
    frame_height = int(cap.get(cv2.CAP_PROP_FRAME_HEIGHT))
    total_frames = int(cap.get(cv2.CAP_PROP_FRAME_COUNT))

    print(f"[Camera] Stream initialized: {frame_width}x{frame_height} @ {fps:.1f} FPS "
          f"({total_frames} frames / {total_frames / fps:.1f}s)\n")

    # Initialize subsystems
    dual_bg = DualTimeBackgroundModel(
        alpha_long=args.alpha_long,
        alpha_short=args.alpha_short,
        threshold_diff=25,
        threshold_motion=15,
        min_blob_area=120
    )

    detector = YOLOSurveillanceDetector(
        model_name="yolov8n.pt",
        conf_threshold=args.conf,
        device="cpu"
    )

    luggage_tracker = ObjectTracker(max_missing_frames=20, max_distance=80.0)
    person_tracker = ObjectTracker(max_missing_frames=15, max_distance=100.0)

    proximity_analyzer = ProximityAnalyzer(proximity_threshold=args.proximity_threshold)

    alert_system = AlertSystem(
        inactivity_threshold=args.inactivity_threshold,
        alerts_dir=args.alerts_dir,
        sound_alerts=not args.no_sound
    )

    visualizer = SurveillanceVisualizer(inactivity_threshold=args.inactivity_threshold)

    # Optional video writer
    video_writer = None
    if args.save_video:
        os.makedirs(os.path.dirname(args.save_video) or ".", exist_ok=True)
        out_w, out_h = (1280, 720) if args.dual_bg_view else (frame_width, frame_height)
        video_writer = cv2.VideoWriter(
            args.save_video,
            cv2.VideoWriter_fourcc(*"mp4v"),
            fps,
            (out_w, out_h)
        )
        print(f"[Export] Recording annotated output to: {args.save_video}")

    frame_idx = 0
    t_start = time.time()
    real_fps = fps

    # Target window name
    window_name = "Intelligent Video Surveillance - Unattended Baggage Detection"
    if not args.headless:
        cv2.namedWindow(window_name, cv2.WINDOW_NORMAL)
        cv2.resizeWindow(window_name, 1280, 720)

    try:
        while True:
            ret, frame = cap.read()
            if not ret:
                print("\n[Stream] End of video stream reached.")
                break

            frame_idx += 1
            video_time = frame_idx / fps

            # Compute real-time processing FPS
            if frame_idx % 10 == 0:
                elapsed = time.time() - t_start
                real_fps = frame_idx / max(elapsed, 0.001)

            # 1. Update Dual-Time Background Model
            stationary_mask, candidates = dual_bg.update(frame)

            # 2. Run YOLOv8 Object Detection on CPU
            luggage_dets, person_dets = detector.detect(frame)

            # Fused fallback: if YOLO didn't detect a bag but dual-time background model
            # detected an isolated stationary blob with luggage-like dimensions, inject as candidate
            if len(luggage_dets) == 0 and len(candidates) > 0:
                for cand in candidates:
                    cw, ch = cand["bbox"][2], cand["bbox"][3]
                    # Luggage dimension filter: typical bag between 25px and 180px
                    if 20 <= cw <= 200 and 20 <= ch <= 200:
                        x1, y1, x2, y2 = cand["coords"]
                        luggage_dets.append({
                            "bbox": (x1, y1, x2, y2),
                            "xywh": cand["bbox"],
                            "centroid": cand["centroid"],
                            "confidence": 0.70,
                            "class_id": 24,
                            "class_name": "backpack"
                        })

            # 3. Multi-Object Tracking across consecutive frames
            luggage_tracks = luggage_tracker.update(luggage_dets, video_time)
            person_tracks = person_tracker.update(person_dets, video_time)

            # 4. Proximity Evaluation & Dual-Time Cross-Verification
            proximity_analyzer.analyze(
                luggage_tracks, person_tracks, stationary_mask, candidates, video_time
            )

            # 5. Alert Escalation (30-second inactivity check)
            alert_system.evaluate_tracks(luggage_tracks, frame, video_time)

            # Count active threats
            active_threats = sum(
                1 for l in luggage_tracks
                if getattr(l, "alert_state", None) == AlertState.ABANDONED_ALERT
            )

            # 6. Render HUD Overlay
            hud_frame = visualizer.render_hud(
                frame=frame,
                luggage_tracks=luggage_tracks,
                person_tracks=person_tracks,
                video_time=video_time,
                fps=real_fps,
                active_alerts_count=active_threats
            )

            # 7. Multi-panel composite view if requested
            if args.dual_bg_view:
                diagnostics = dual_bg.get_diagnostics()
                display_frame = visualizer.create_composite_view(
                    hud_frame, diagnostics, target_size=(1280, 720)
                )
            else:
                display_frame = hud_frame

            # Save video frame if enabled
            if video_writer is not None:
                video_writer.write(display_frame)

            # Display window unless headless
            if not args.headless:
                cv2.imshow(window_name, display_frame)
                key = cv2.waitKey(1) & 0xFF
                if key == ord("q") or key == 27:  # 'q' or ESC
                    print("[User] Interrupted by user.")
                    break
                elif key == ord("d"):
                    # Toggle dual-view live
                    args.dual_bg_view = not args.dual_bg_view

            # Max frames cutoff for automated testing
            if args.max_frames > 0 and frame_idx >= args.max_frames:
                print(f"[Test] Reached max frames cutoff: {args.max_frames}")
                break

    finally:
        cap.release()
        if video_writer is not None:
            video_writer.release()
        if not args.headless:
            cv2.destroyAllWindows()

    total_time = time.time() - t_start
    print(f"\n==================================================================")
    print(f"  SURVEILLANCE SESSION SUMMARY")
    print(f"==================================================================")
    print(f"  Processed Frames:     {frame_idx} ({frame_idx / fps:.1f}s video time)")
    print(f"  Processing Time:      {total_time:.2f}s (Average FPS: {frame_idx / max(total_time, 0.001):.1f})")
    print(f"  Total Incidents Log:  {len(alert_system.incident_history)} alerts logged")
    print(f"  Audit Log Location:   {alert_system.log_file}")
    print(f"==================================================================\n")


if __name__ == "__main__":
    cli_args = parse_arguments()
    run_surveillance_pipeline(cli_args)
