"""
Multi-Object Tracker for Surveillance Baggage and Pedestrians.

Maintains persistent IDs across video frames, tracks displacement/velocity,
and computes stationary dwell time.
"""

import math
from typing import List, Dict, Any, Tuple, Optional
import numpy as np


class TrackedObject:
    """Represents a tracked entity (luggage item or pedestrian)."""

    def __init__(self, track_id: int, detection: Dict[str, Any], timestamp: float):
        self.track_id = track_id
        self.class_name = detection["class_name"]
        self.class_id = detection["class_id"]
        self.confidence = detection["confidence"]
        self.bbox = detection["bbox"]  # (x1, y1, x2, y2)
        self.centroid = detection["centroid"]  # (cx, cy)

        # History tracking
        self.centroid_history: List[Tuple[int, int]] = [self.centroid]
        self.bbox_history: List[Tuple[int, int, int, int]] = [self.bbox]

        # Temporal metrics
        self.first_seen_time = timestamp
        self.last_seen_time = timestamp
        self.missing_frames = 0

        # Stationary state
        self.stationary_start_time: Optional[float] = None
        self.stationary_duration: float = 0.0
        self.is_stationary: bool = False

        # Attendance / Ownership state
        self.is_unattended: bool = False
        self.unattended_start_time: Optional[float] = None
        self.unattended_duration: float = 0.0
        self.nearest_person_dist: float = 99999.0
        self.nearest_person_id: Optional[int] = None

        # Dual-time background confirmation
        self.dual_time_confirmed: bool = False
        self.dual_time_overlap_ratio: float = 0.0

        # Alert state
        self.alert_triggered: bool = False
        self.alert_snapshot_path: Optional[str] = None

    def update(
        self,
        detection: Dict[str, Any],
        timestamp: float,
        stationary_movement_threshold: float = 12.0
    ):
        """Update tracked object with new frame detection."""
        self.bbox = detection["bbox"]
        self.confidence = detection["confidence"]
        self.last_seen_time = timestamp
        self.missing_frames = 0

        new_cx, new_cy = detection["centroid"]
        self.centroid = (new_cx, new_cy)
        self.centroid_history.append((new_cx, new_cy))
        if len(self.centroid_history) > 100:
            self.centroid_history.pop(0)

        self.bbox_history.append(self.bbox)
        if len(self.bbox_history) > 100:
            self.bbox_history.pop(0)

        # Determine stationary status based on spatial displacement over recent frames
        # Check window of recent centroids (e.g. last 15-30 frames)
        window = self.centroid_history[-20:]
        if len(window) >= 5:
            xs = [pt[0] for pt in window]
            ys = [pt[1] for pt in window]
            disp = math.hypot(max(xs) - min(xs), max(ys) - min(ys))

            if disp <= stationary_movement_threshold:
                if self.stationary_start_time is None:
                    self.stationary_start_time = timestamp
                self.is_stationary = True
                self.stationary_duration = max(0.0, timestamp - self.stationary_start_time)
            else:
                # Significant movement occurred - reset stationary timer
                self.stationary_start_time = timestamp
                self.is_stationary = False
                self.stationary_duration = 0.0
        else:
            self.stationary_duration = 0.0

    def mark_missing(self):
        """Increment missing frame counter when not detected in current frame."""
        self.missing_frames += 1


class ObjectTracker:
    """
    Centroid and IoU-based multi-object tracker for surveillance luggage and pedestrians.
    """

    def __init__(
        self,
        max_missing_frames: int = 15,
        max_distance: float = 80.0,
        stationary_movement_threshold: float = 12.0
    ):
        """
        Initialize Object Tracker.

        Args:
            max_missing_frames: Frames an object can disappear before track is deleted.
            max_distance: Max Euclidean pixel distance to match detection to existing track.
            stationary_movement_threshold: Max displacement to consider an object stationary.
        """
        self.max_missing_frames = max_missing_frames
        self.max_distance = max_distance
        self.stationary_movement_threshold = stationary_movement_threshold

        self.next_id: int = 1
        self.tracks: Dict[int, TrackedObject] = {}

    def update(
        self, detections: List[Dict[str, Any]], timestamp: float
    ) -> List[TrackedObject]:
        """
        Match current frame detections to existing tracks.

        Args:
            detections: List of detection dictionaries.
            timestamp: Video timestamp in seconds.

        Returns:
            List of active TrackedObject instances.
        """
        # If no tracks exist, initialize all detections
        if len(self.tracks) == 0:
            for det in detections:
                self.tracks[self.next_id] = TrackedObject(self.next_id, det, timestamp)
                self.next_id += 1
            return list(self.tracks.values())

        track_ids = list(self.tracks.keys())

        # If no detections in current frame, mark all tracks as missing
        if len(detections) == 0:
            for tid in track_ids:
                self.tracks[tid].mark_missing()
                if self.tracks[tid].missing_frames > self.max_missing_frames:
                    del self.tracks[tid]
            return list(self.tracks.values())

        # Build distance matrix between active tracks and detections
        det_centroids = [d["centroid"] for d in detections]
        track_centroids = [self.tracks[tid].centroid for tid in track_ids]

        # Calculate pairwise Euclidean distance
        dist_matrix = np.zeros((len(track_ids), len(detections)), dtype=np.float32)
        for i, t_pt in enumerate(track_centroids):
            for j, d_pt in enumerate(det_centroids):
                dist_matrix[i, j] = math.hypot(t_pt[0] - d_pt[0], t_pt[1] - d_pt[1])

        # Greedy bipartite matching
        matched_tracks = set()
        matched_dets = set()

        # Sort all pairs by distance
        rows, cols = np.unravel_index(np.argsort(dist_matrix, axis=None), dist_matrix.shape)
        for r, c in zip(rows, cols):
            if r in matched_tracks or c in matched_dets:
                continue
            if dist_matrix[r, c] > self.max_distance:
                continue

            # Check class compatibility (luggage should match luggage)
            tid = track_ids[r]
            det = detections[c]
            # Ensure person does not morph into luggage
            if (self.tracks[tid].class_name == "person") != (det["class_name"] == "person"):
                continue

            self.tracks[tid].update(
                det, timestamp, self.stationary_movement_threshold
            )
            matched_tracks.add(r)
            matched_dets.add(c)

        # Unmatched existing tracks
        for r, tid in enumerate(track_ids):
            if r not in matched_tracks:
                self.tracks[tid].mark_missing()
                if self.tracks[tid].missing_frames > self.max_missing_frames:
                    del self.tracks[tid]

        # Unmatched detections become new tracks
        for c, det in enumerate(detections):
            if c not in matched_dets:
                self.tracks[self.next_id] = TrackedObject(self.next_id, det, timestamp)
                self.next_id += 1

        return list(self.tracks.values())
