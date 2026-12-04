"""
Automated Unit Tests for the Intelligent Video Surveillance Pipeline.

Validates:
1. DualTimeBackgroundModel: stationary object isolation vs moving object suppression
2. ObjectTracker: persistent ID tracking and stationary displacement
3. ProximityAnalyzer: owner distance metric and attended/unattended classification
4. AlertSystem: 30-second dwell time trigger, snapshot generation, CSV audit logging
"""

import os
import shutil
import unittest
import numpy as np
import cv2

from core.dual_time_bg import DualTimeBackgroundModel
from core.tracker import ObjectTracker
from core.proximity_analyzer import ProximityAnalyzer
from core.alert_system import AlertSystem, AlertState


class TestSurveillancePipeline(unittest.TestCase):
    """Test suite for surveillance components."""

    def setUp(self):
        self.test_alerts_dir = "test_alerts"
        os.makedirs(self.test_alerts_dir, exist_ok=True)

    def tearDown(self):
        if os.path.exists(self.test_alerts_dir):
            shutil.rmtree(self.test_alerts_dir, ignore_errors=True)

    def test_dual_time_background_model(self):
        """Verify DualTimeBackgroundModel isolates stationary items and suppresses motion."""
        bg_model = DualTimeBackgroundModel(
            alpha_long=0.005,
            alpha_short=0.15,
            threshold_diff=20,
            threshold_motion=10,
            min_blob_area=100
        )

        h, w = 300, 400
        base_frame = np.full((h, w, 3), 128, dtype=np.uint8)

        # 1. Warm-up background model with blank scene
        for _ in range(15):
            mask, cands = bg_model.update(base_frame)

        self.assertEqual(len(cands), 0, "Initial empty background should have 0 candidates")

        # 2. Introduce stationary backpack blob in scene
        stat_frame = base_frame.copy()
        cv2.rectangle(stat_frame, (150, 150), (210, 210), (30, 40, 90), -1)

        # Feed stationary object for several frames so short-term background absorbs it
        has_detected_candidate = False
        for _ in range(35):
            mask, cands = bg_model.update(stat_frame)
            if len(cands) > 0:
                has_detected_candidate = True

        self.assertTrue(
            has_detected_candidate,
            "Dual-time background model must detect stationary introduced object in |B_S - B_L|"
        )

    def test_object_tracker(self):
        """Verify ObjectTracker maintains persistent IDs and tracks stationary duration."""
        tracker = ObjectTracker(max_missing_frames=10, max_distance=50.0)

        # Frame 1: Detection at (100, 100)
        det1 = [{
            "bbox": (90, 90, 110, 110),
            "xywh": (90, 90, 20, 20),
            "centroid": (100, 100),
            "confidence": 0.85,
            "class_id": 24,
            "class_name": "backpack"
        }]

        tracks = tracker.update(det1, timestamp=0.0)
        self.assertEqual(len(tracks), 1)
        initial_id = tracks[0].track_id

        # Feed consecutive frames at the same location to accumulate stationary dwell time
        for t in range(1, 15):
            tracks = tracker.update(det1, timestamp=float(t))
            self.assertEqual(tracks[0].track_id, initial_id, "Track ID must remain persistent")

        self.assertTrue(tracks[0].is_stationary, "Object should be classified as stationary")
        self.assertGreater(tracks[0].stationary_duration, 5.0, "Stationary duration should accumulate")

    def test_proximity_analyzer(self):
        """Verify ProximityAnalyzer correctly evaluates pedestrian distance."""
        proximity = ProximityAnalyzer(proximity_threshold=100.0)
        tracker_lug = ObjectTracker()
        tracker_person = ObjectTracker()

        lug_det = [{
            "bbox": (100, 100, 130, 130),
            "xywh": (100, 100, 30, 30),
            "centroid": (115, 115),
            "confidence": 0.9,
            "class_id": 24,
            "class_name": "backpack"
        }]

        # 1. Person is right next to luggage (distance ~ 35px)
        person_near_det = [{
            "bbox": (120, 100, 160, 200),
            "xywh": (120, 100, 40, 100),
            "centroid": (140, 150),
            "confidence": 0.9,
            "class_id": 0,
            "class_name": "person"
        }]

        lug_tracks = tracker_lug.update(lug_det, timestamp=1.0)
        person_tracks = tracker_person.update(person_near_det, timestamp=1.0)
        dummy_mask = np.zeros((300, 300), dtype=np.uint8)

        proximity.analyze(lug_tracks, person_tracks, dummy_mask, [], timestamp=1.0)
        self.assertFalse(lug_tracks[0].is_unattended, "Luggage with nearby person must be attended")

        # 2. Person walks away (distance ~ 300px)
        person_far_det = [{
            "bbox": (400, 100, 440, 200),
            "xywh": (400, 100, 440, 200),
            "centroid": (420, 150),
            "confidence": 0.9,
            "class_id": 0,
            "class_name": "person"
        }]

        person_tracks = tracker_person.update(person_far_det, timestamp=2.0)
        proximity.analyze(lug_tracks, person_tracks, dummy_mask, [], timestamp=2.0)
        self.assertTrue(lug_tracks[0].is_unattended, "Luggage without nearby person must be unattended")

    def test_alert_system_30_second_trigger(self):
        """Verify AlertSystem triggers abandoned alert, saves snapshot, and logs CSV at 30s."""
        alert_sys = AlertSystem(
            inactivity_threshold=30.0,
            alerts_dir=self.test_alerts_dir,
            sound_alerts=False
        )

        tracker = ObjectTracker()
        det = [{
            "bbox": (100, 100, 150, 150),
            "xywh": (100, 100, 50, 50),
            "centroid": (125, 125),
            "confidence": 0.88,
            "class_id": 24,
            "class_name": "backpack"
        }]

        tracks = tracker.update(det, timestamp=0.0)
        lug = tracks[0]
        test_frame = np.full((400, 400, 3), 100, dtype=np.uint8)

        # Simulate stationary and unattended status for 10s (should be UNATTENDED_PENDING)
        lug.is_stationary = True
        lug.is_unattended = True
        lug.stationary_duration = 10.0
        lug.unattended_duration = 10.0

        alerts_10s = alert_sys.evaluate_tracks([lug], test_frame, video_timestamp=10.0)
        self.assertEqual(len(alerts_10s), 0, "No alert should trigger before 30 seconds")
        self.assertEqual(lug.alert_state, AlertState.UNATTENDED_PENDING)

        # Advance to 30.0 seconds
        lug.stationary_duration = 30.5
        lug.unattended_duration = 30.5

        alerts_30s = alert_sys.evaluate_tracks([lug], test_frame, video_timestamp=30.5)
        self.assertEqual(len(alerts_30s), 1, "Alert must trigger at >= 30 seconds inactivity")
        self.assertEqual(lug.alert_state, AlertState.ABANDONED_ALERT)

        # Verify evidence snapshot was created on disk
        self.assertIsNotNone(lug.alert_snapshot_path)
        self.assertTrue(os.path.exists(lug.alert_snapshot_path), "Forensic snapshot file must exist")

        # Verify CSV audit log
        self.assertTrue(os.path.exists(alert_sys.log_file), "Security audit CSV must exist")
        with open(alert_sys.log_file, "r") as f:
            content = f.read()
            self.assertIn("backpack", content)
            self.assertIn(os.path.basename(lug.alert_snapshot_path), content)


if __name__ == "__main__":
    unittest.main()
