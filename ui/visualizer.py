"""
Surveillance Heads-Up Display (HUD) and Multi-View Diagnostic Visualizer.

Provides high-resolution overlays:
- Color-coded bounding boxes (Green=Attended, Yellow=Unattended, Red=Abandoned Alert)
- Proximity lines connecting luggage to nearest owner/pedestrian
- Countdown timer badges towards 30-second security threshold
- 4-Panel composite view showing Dual-Time Backgrounds (B_L, B_S, Difference Mask, and Main Feed)
"""

import math
import time
from typing import List, Dict, Any, Optional, Tuple
import cv2
import numpy as np

from core.tracker import TrackedObject
from core.alert_system import AlertState


class SurveillanceVisualizer:
    """
    Renders professional security overlays and multi-camera / multi-model composite panels.
    """

    COLOR_ATTENDED = (46, 204, 113)       # Clean Green (BGR)
    COLOR_PENDING = (0, 215, 255)          # Bright Yellow/Amber
    COLOR_ALERT = (0, 0, 255)              # Alarm Red
    COLOR_PERSON = (240, 180, 50)          # Cyan / Blue
    COLOR_BG_PANEL = (30, 30, 30)          # Dark Slate
    COLOR_TEXT = (255, 255, 255)           # White

    def __init__(self, inactivity_threshold: float = 30.0):
        self.inactivity_threshold = inactivity_threshold
        self.flash_state: bool = False
        self.last_flash_time: float = time.time()

    def _update_flash(self):
        """Toggle flashing state every 0.3s for visual alarm effects."""
        now = time.time()
        if now - self.last_flash_time > 0.3:
            self.flash_state = not self.flash_state
            self.last_flash_time = now

    def render_hud(
        self,
        frame: np.ndarray,
        luggage_tracks: List[TrackedObject],
        person_tracks: List[TrackedObject],
        video_time: float,
        fps: float,
        active_alerts_count: int
    ) -> np.ndarray:
        """
        Draw annotations, bounding boxes, timers, and proximity links on surveillance feed.
        """
        self._update_flash()
        annotated = frame.copy()
        h, w = annotated.shape[:2]

        # 1. Draw Pedestrians
        for person in person_tracks:
            x1, y1, x2, y2 = person.bbox
            cv2.rectangle(annotated, (x1, y1), (x2, y2), self.COLOR_PERSON, 2)
            label = f"Person #{person.track_id}"
            self._draw_badge(annotated, label, (x1, y1 - 8), self.COLOR_PERSON, (0, 0, 0))

        # 2. Draw Luggage Items & Proximity Links
        for lug in luggage_tracks:
            x1, y1, x2, y2 = lug.bbox
            lx, ly = lug.centroid

            # Proximity line to nearest person
            if lug.nearest_person_id is not None and lug.nearest_person_dist < 400:
                # Find the person track
                person_match = next((p for p in person_tracks if p.track_id == lug.nearest_person_id), None)
                if person_match:
                    px, py = person_match.centroid
                    line_color = self.COLOR_ATTENDED if not lug.is_unattended else (100, 100, 200)
                    cv2.line(annotated, (lx, ly), (px, py), line_color, 1, cv2.LINE_AA)
                    # Show distance label at midpoint
                    mx, my = (lx + px) // 2, (ly + py) // 2
                    dist_text = f"{lug.nearest_person_dist:.0f}px"
                    cv2.putText(annotated, dist_text, (mx, my), cv2.FONT_HERSHEY_SIMPLEX, 0.4, (200, 200, 200), 1)

            # Determine visual state and color
            state = getattr(lug, "alert_state", AlertState.ATTENDED)
            inactivity = min(lug.stationary_duration, lug.unattended_duration) if (lug.is_stationary and lug.is_unattended) else 0.0

            if state == AlertState.ABANDONED_ALERT:
                box_color = self.COLOR_ALERT if self.flash_state else (0, 100, 255)
                thickness = 4
                badge_bg = (0, 0, 255)
                badge_text = f"! ALERT ! ABANDONED {lug.class_name.upper()} ({inactivity:.1f}s)"
            elif state == AlertState.UNATTENDED_PENDING:
                box_color = self.COLOR_PENDING
                thickness = 2
                badge_bg = (0, 165, 255)
                badge_text = f"{lug.class_name.title()} #{lug.track_id} [Unattended {inactivity:.1f}/{self.inactivity_threshold:.0f}s]"
            else:
                box_color = self.COLOR_ATTENDED
                thickness = 2
                badge_bg = (46, 139, 87)
                badge_text = f"{lug.class_name.title()} #{lug.track_id} [Attended]"

            # Draw bounding box
            cv2.rectangle(annotated, (x1, y1), (x2, y2), box_color, thickness)

            # Draw badge above luggage
            self._draw_badge(annotated, badge_text, (x1, y1 - 10), badge_bg, (255, 255, 255))

            # Draw progress timer bar for pending objects
            if state == AlertState.UNATTENDED_PENDING and self.inactivity_threshold > 0:
                progress = min(1.0, inactivity / self.inactivity_threshold)
                bar_w = max(20, x2 - x1)
                bar_h = 6
                bx1, by1 = x1, y2 + 4
                bx2 = bx1 + int(bar_w * progress)
                cv2.rectangle(annotated, (bx1, by1), (bx1 + bar_w, by1 + bar_h), (50, 50, 50), -1)
                cv2.rectangle(annotated, (bx1, by1), (bx2, by1 + bar_h), self.COLOR_PENDING, -1)

        # 3. Top System Header Bar
        cv2.rectangle(annotated, (0, 0), (w, 42), self.COLOR_BG_PANEL, -1)
        title = "INTELLIGENT SURVEILLANCE | UNATTENDED BAGGAGE DETECTOR"
        cv2.putText(annotated, title, (14, 26), cv2.FONT_HERSHEY_SIMPLEX, 0.65, (0, 220, 255), 2)

        telemetry = f"TIME: {video_time:05.1f}s | FPS: {fps:4.1f} | LUGGAGE: {len(luggage_tracks)} | THREATS: {active_alerts_count}"
        cv2.putText(annotated, telemetry, (w - 470, 26), cv2.FONT_HERSHEY_SIMPLEX, 0.5, (220, 220, 220), 1)

        # 4. Flashing Alarm Banner across bottom if alert is active
        if active_alerts_count > 0:
            banner_color = (0, 0, 200) if self.flash_state else (0, 0, 255)
            cv2.rectangle(annotated, (0, h - 38), (w, h), banner_color, -1)
            alarm_msg = f"SECURITY ALERT: {active_alerts_count} UNATTENDED OBJECT(S) EXCEEDED {self.inactivity_threshold:.0f}s INACTIVITY THRESHOLD!"
            text_size = cv2.getTextSize(alarm_msg, cv2.FONT_HERSHEY_SIMPLEX, 0.6, 2)[0]
            tx = max(10, (w - text_size[0]) // 2)
            cv2.putText(annotated, alarm_msg, (tx, h - 13), cv2.FONT_HERSHEY_SIMPLEX, 0.6, (255, 255, 255), 2)

        return annotated

    def create_composite_view(
        self,
        main_hud: np.ndarray,
        diagnostics: Dict[str, np.ndarray],
        target_size: Tuple[int, int] = (1280, 720)
    ) -> np.ndarray:
        """
        Build 2x2 grid displaying:
        - Top-Left: Main Surveillance HUD
        - Top-Right: Short-Term Background (B_S)
        - Bottom-Left: Long-Term Background (B_L)
        - Bottom-Right: Stationary Difference Mask (|B_S - B_L|)
        """
        tw, th = target_size
        hw, hh = tw // 2, th // 2

        # Resize each quadrant
        p1 = cv2.resize(main_hud, (hw, hh))
        p2 = cv2.resize(diagnostics.get("bg_short", p1), (hw, hh))
        p3 = cv2.resize(diagnostics.get("bg_long", p1), (hw, hh))
        p4 = cv2.resize(diagnostics.get("stationary_mask", p1), (hw, hh))

        # Add quadrant label titles
        self._add_panel_label(p1, "1. SURVEILLANCE LIVE FEED + YOLOv8 + TRACKING", (0, 255, 255))
        self._add_panel_label(p2, "2. SHORT-TERM BACKGROUND (B_S - FAST ADAPTATION)", (100, 255, 100))
        self._add_panel_label(p3, "3. LONG-TERM BACKGROUND (B_L - PERMANENT SCENE)", (100, 200, 255))
        self._add_panel_label(p4, "4. DUAL-TIME STATIONARY MASK |B_S - B_L|", (255, 100, 255))

        top_row = np.hstack([p1, p2])
        bottom_row = np.hstack([p3, p4])
        composite = np.vstack([top_row, bottom_row])

        return composite

    def _add_panel_label(self, img: np.ndarray, text: str, color: Tuple[int, int, int]):
        """Overlay semi-transparent panel header."""
        cv2.rectangle(img, (0, 0), (img.shape[1], 26), (20, 20, 20), -1)
        cv2.putText(img, text, (8, 18), cv2.FONT_HERSHEY_SIMPLEX, 0.45, color, 1)

    def _draw_badge(
        self,
        img: np.ndarray,
        text: str,
        pos: Tuple[int, int],
        bg_color: Tuple[int, int, int],
        text_color: Tuple[int, int, int]
    ):
        """Draw filled rectangular badge with crisp text."""
        x, y = pos
        (tw, th), baseline = cv2.getTextSize(text, cv2.FONT_HERSHEY_SIMPLEX, 0.45, 1)
        y = max(y, th + 4)
        x = max(2, min(x, img.shape[1] - tw - 6))

        cv2.rectangle(img, (x, y - th - 4), (x + tw + 6, y + baseline), bg_color, -1)
        cv2.putText(img, text, (x + 3, y - 2), cv2.FONT_HERSHEY_SIMPLEX, 0.45, text_color, 1, cv2.LINE_AA)
