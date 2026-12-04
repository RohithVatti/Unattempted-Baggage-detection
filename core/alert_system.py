"""
Public Security Alert System and Threat Escalation Engine.

Enforces the 30-Second Inactivity Surveillance Protocol:
- If a luggage item is unattended and stationary for >= 30 seconds:
  1. Triggers high-priority visual alert state
  2. Sounds acoustic alarm (audible security beep)
  3. Saves photographic forensic evidence snapshot to disk
  4. Records immutable entry in security audit log CSV
"""

import os
import csv
import time
import threading
from datetime import datetime
from enum import Enum
from typing import List, Dict, Any, Optional
import cv2
import numpy as np
from .tracker import TrackedObject


class AlertState(Enum):
    """Surveillance alert progression levels."""
    ATTENDED = "ATTENDED"                    # Green: Owner nearby or object actively moving
    UNATTENDED_PENDING = "UNATTENDED_PENDING"# Yellow: Stationary and solitary, countdown timer running
    ABANDONED_ALERT = "ABANDONED_ALERT"      # Red: 30+ seconds threshold breached! Security threat


class AlertSystem:
    """
    Manages security threat levels, automated snapshot capture, and event logging.
    """

    def __init__(
        self,
        inactivity_threshold: float = 30.0,
        alerts_dir: str = "alerts",
        sound_alerts: bool = True
    ):
        """
        Initialize Alert System.

        Args:
            inactivity_threshold: Seconds of stationary unattended dwell time to trigger alert (default 30.0s).
            alerts_dir: Directory path for snapshot storage and CSV audit log.
            sound_alerts: Whether to emit acoustic alarms upon alert trigger.
        """
        self.inactivity_threshold = float(inactivity_threshold)
        self.alerts_dir = alerts_dir
        self.sound_alerts = sound_alerts
        self.log_file = os.path.join(alerts_dir, "security_alerts.csv")

        # In-memory history of alert records
        self.incident_history: List[Dict[str, Any]] = []

        # Ensure alerts output folder exists
        os.makedirs(self.alerts_dir, exist_ok=True)
        self._init_csv_log()

    def _init_csv_log(self):
        """Create header row in security audit CSV if not present."""
        if not os.path.exists(self.log_file):
            with open(self.log_file, mode="w", newline="", encoding="utf-8") as f:
                writer = csv.writer(f)
                writer.writerow([
                    "timestamp_iso",
                    "video_time_sec",
                    "track_id",
                    "object_class",
                    "confidence",
                    "stationary_sec",
                    "unattended_sec",
                    "nearest_person_px",
                    "bbox_x1", "bbox_y1", "bbox_x2", "bbox_y2",
                    "snapshot_path"
                ])

    def evaluate_tracks(
        self,
        luggage_tracks: List[TrackedObject],
        frame: np.ndarray,
        video_timestamp: float
    ) -> List[Dict[str, Any]]:
        """
        Evaluate all luggage tracks and escalate threat levels.

        Args:
            luggage_tracks: Active luggage objects.
            frame: Current raw BGR surveillance frame (for snapshot capture).
            video_timestamp: Current playback timestamp in seconds.

        Returns:
            List of triggered alert dictionaries in current frame.
        """
        triggered_this_frame = []

        for lug in luggage_tracks:
            # Inactivity is accrued when the object is stationary AND unattended
            # Use the minimum of stationary duration and unattended duration as true inactivity
            if lug.is_stationary and lug.is_unattended:
                inactivity_sec = min(lug.stationary_duration, lug.unattended_duration)
            elif lug.is_unattended and lug.dual_time_confirmed:
                # If dual-time model firmly confirmed stationary background absorption
                inactivity_sec = lug.unattended_duration
            else:
                inactivity_sec = 0.0

            # Determine alert level
            if inactivity_sec >= self.inactivity_threshold:
                alert_level = AlertState.ABANDONED_ALERT
            elif lug.is_unattended and inactivity_sec > 1.0:
                alert_level = AlertState.UNATTENDED_PENDING
            else:
                alert_level = AlertState.ATTENDED

            lug.alert_state = alert_level

            # If threshold reached and alarm hasn't fired yet for this object
            if alert_level == AlertState.ABANDONED_ALERT and not lug.alert_triggered:
                lug.alert_triggered = True
                record = self._trigger_alert(lug, frame, video_timestamp, inactivity_sec)
                triggered_this_frame.append(record)

        return triggered_this_frame

    def _trigger_alert(
        self,
        lug: TrackedObject,
        frame: np.ndarray,
        video_timestamp: float,
        inactivity_sec: float
    ) -> Dict[str, Any]:
        """Execute physical actions when an abandoned object is confirmed."""
        now = datetime.now()
        timestamp_str = now.strftime("%Y%m%d_%H%M%S")
        timestamp_iso = now.isoformat()

        # 1. Capture photographic forensic snapshot
        snapshot_filename = f"alert_{timestamp_str}_id{lug.track_id}_{lug.class_name}.jpg"
        snapshot_path = os.path.join(self.alerts_dir, snapshot_filename)

        # Draw red evidence box on snapshot
        annotated_snapshot = frame.copy()
        x1, y1, x2, y2 = lug.bbox
        cv2.rectangle(annotated_snapshot, (x1, y1), (x2, y2), (0, 0, 255), 3)

        header_text = f"CRITICAL SECURITY ALERT: UNATTENDED {lug.class_name.upper()} (ID: {lug.track_id})"
        sub_text = f"Inactivity: {inactivity_sec:.1f}s | Proximity: {lug.nearest_person_dist:.0f}px"
        cv2.putText(annotated_snapshot, header_text, (20, 40), cv2.FONT_HERSHEY_SIMPLEX, 0.8, (0, 0, 255), 2)
        cv2.putText(annotated_snapshot, sub_text, (20, 75), cv2.FONT_HERSHEY_SIMPLEX, 0.7, (0, 255, 255), 2)

        cv2.imwrite(snapshot_path, annotated_snapshot)
        lug.alert_snapshot_path = snapshot_path

        # 2. Acoustic alarm in background thread
        if self.sound_alerts:
            threading.Thread(target=self._play_alarm_sound, daemon=True).start()

        # 3. Security Audit Log Record
        record = {
            "timestamp_iso": timestamp_iso,
            "video_time_sec": round(video_timestamp, 2),
            "track_id": lug.track_id,
            "object_class": lug.class_name,
            "confidence": round(float(lug.confidence), 3),
            "stationary_sec": round(float(lug.stationary_duration), 1),
            "unattended_sec": round(float(lug.unattended_duration), 1),
            "nearest_person_px": round(float(lug.nearest_person_dist), 1),
            "bbox": lug.bbox,
            "snapshot_path": snapshot_path
        }

        self.incident_history.append(record)

        try:
            with open(self.log_file, mode="a", newline="", encoding="utf-8") as f:
                writer = csv.writer(f)
                writer.writerow([
                    record["timestamp_iso"],
                    record["video_time_sec"],
                    record["track_id"],
                    record["object_class"],
                    record["confidence"],
                    record["stationary_sec"],
                    record["unattended_sec"],
                    record["nearest_person_px"],
                    x1, y1, x2, y2,
                    snapshot_path
                ])
        except Exception as e:
            print(f"[AlertSystem] Warning: could not write to CSV log: {e}")

        print(
            f"\n🚨 [CRITICAL ALERT] {lug.class_name.upper()} (Track #{lug.track_id}) "
            f"ABANDONED for {inactivity_sec:.1f}s! Snapshot: {snapshot_path}\n"
        )

        return record

    def _play_alarm_sound(self):
        """Emit alert beep on Windows system or terminal bell fallback."""
        try:
            import winsound
            # 3 rapid alarm beeps
            for _ in range(3):
                winsound.Beep(2200, 200)
                time.sleep(0.08)
        except Exception:
            # Fallback printable bell
            print("\a", end="", flush=True)
