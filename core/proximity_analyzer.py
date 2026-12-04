"""
Pedestrian-to-Luggage Proximity and Ownership Association Analyzer.

Determines whether a piece of luggage has an accompanying person nearby,
computes unattended dwell time, and cross-validates stationary state
with the Dual-Time Background Model.
"""

import math
from typing import List, Dict, Any, Tuple
import numpy as np
from .tracker import TrackedObject


class ProximityAnalyzer:
    """
    Analyzes spatial relationships between tracked pedestrians and luggage items.
    """

    def __init__(self, proximity_threshold: float = 120.0):
        """
        Initialize Proximity Analyzer.

        Args:
            proximity_threshold: Maximum Euclidean distance in pixels between luggage
                                 and person to consider the luggage 'attended'.
        """
        self.proximity_threshold = proximity_threshold

    def analyze(
        self,
        luggage_tracks: List[TrackedObject],
        person_tracks: List[TrackedObject],
        stationary_mask: np.ndarray,
        dual_time_candidates: List[Dict[str, Any]],
        timestamp: float
    ):
        """
        Perform spatial proximity evaluation and dual-time background cross-verification.

        Args:
            luggage_tracks: Active luggage tracks.
            person_tracks: Active person tracks.
            stationary_mask: Binary mask from DualTimeBackgroundModel.
            dual_time_candidates: List of candidate blobs from DualTimeBackgroundModel.
            timestamp: Video timestamp in seconds.
        """
        for lug in luggage_tracks:
            # 1. Proximity to nearest person
            min_dist = float("inf")
            nearest_pid = None

            lx, ly = lug.centroid
            for person in person_tracks:
                # Only currently visible (non-missing) persons can attend luggage
                if person.missing_frames > 0:
                    continue
                px, py = person.centroid
                dist = math.hypot(lx - px, ly - py)
                if dist < min_dist:
                    min_dist = dist
                    nearest_pid = person.track_id

            lug.nearest_person_dist = min_dist
            lug.nearest_person_id = nearest_pid

            # 2. Attendance determination
            # If a person is within the threshold distance, object is attended
            if min_dist <= self.proximity_threshold:
                lug.is_unattended = False
                lug.unattended_start_time = None
                lug.unattended_duration = 0.0
            else:
                # No person within proximity radius -> Unattended
                lug.is_unattended = True
                if lug.unattended_start_time is None:
                    lug.unattended_start_time = timestamp
                lug.unattended_duration = max(0.0, timestamp - lug.unattended_start_time)

            # 3. Dual-Time Background Cross-Verification
            # Verify if luggage bounding box aligns with stationary blob in |B_S - B_L|
            x1, y1, x2, y2 = lug.bbox
            h, w = stationary_mask.shape[:2]
            x1_c = max(0, min(x1, w - 1))
            y1_c = max(0, min(y1, h - 1))
            x2_c = max(0, min(x2, w))
            y2_c = max(0, min(y2, h))

            box_area = max(1, (x2_c - x1_c) * (y2_c - y1_c))
            roi = stationary_mask[y1_c:y2_c, x1_c:x2_c]
            stationary_pixels = np.count_nonzero(roi)
            overlap_ratio = float(stationary_pixels) / box_area

            lug.dual_time_overlap_ratio = overlap_ratio
            # Object is confirmed by dual-time model if at least 10% of its area
            # is stationary foreground or if a dual-time candidate centroid falls inside
            lug.dual_time_confirmed = overlap_ratio >= 0.10

            if not lug.dual_time_confirmed:
                for cand in dual_time_candidates:
                    cx, cy = cand["centroid"]
                    if x1 <= cx <= x2 and y1 <= cy <= y2:
                        lug.dual_time_confirmed = True
                        break
