"""
Dual-Time Background Subtraction Model for Stationary Object Detection.

Maintains two adaptive background models simultaneously:
1. Long-Term Background (B_L): Updates slowly (low alpha_L), capturing permanent scene structure.
2. Short-Term Background (B_S): Updates rapidly (higher alpha_S), quickly absorbing stationary items.

The difference between Short-Term and Long-Term backgrounds (|B_S - B_L|), combined with
motion suppression (|I_t - I_{t-1}|), directly reveals stationary abandoned luggage.
"""

import cv2
import numpy as np
from typing import Tuple, List, Dict, Any, Optional


class DualTimeBackgroundModel:
    """
    Dual-time background subtraction model for isolating stationary objects in surveillance video.
    """

    def __init__(
        self,
        alpha_long: float = 0.001,
        alpha_short: float = 0.03,
        threshold_diff: int = 30,
        threshold_motion: int = 15,
        min_blob_area: int = 150,
        max_blob_area: int = 50000,
        blur_kernel_size: int = 5,
        morph_kernel_size: int = 5
    ):
        """
        Initialize the Dual-Time Background Model.

        Args:
            alpha_long: Learning rate for long-term background model (slow adaptation).
            alpha_short: Learning rate for short-term background model (fast adaptation).
            threshold_diff: Intensity threshold for |B_S - B_L| to consider a pixel stationary foreground.
            threshold_motion: Threshold for frame difference |I_t - I_{t-1}| to filter out moving objects.
            min_blob_area: Minimum contour area in pixels for valid candidate stationary objects.
            max_blob_area: Maximum contour area in pixels for candidate objects (filters whole-screen shifts).
            blur_kernel_size: Kernel size for Gaussian pre-filtering.
            morph_kernel_size: Kernel size for morphological opening and closing.
        """
        self.alpha_long = float(alpha_long)
        self.alpha_short = float(alpha_short)
        self.threshold_diff = int(threshold_diff)
        self.threshold_motion = int(threshold_motion)
        self.min_blob_area = int(min_blob_area)
        self.max_blob_area = int(max_blob_area)
        self.blur_ksize = (blur_kernel_size, blur_kernel_size)

        # Morphological structuring elements
        self.morph_kernel = cv2.getStructuringElement(
            cv2.MORPH_RECT, (morph_kernel_size, morph_kernel_size)
        )

        # Background state (float32 for running averages)
        self.bg_long: Optional[np.ndarray] = None
        self.bg_short: Optional[np.ndarray] = None
        self.prev_gray: Optional[np.ndarray] = None

        # Diagnostic masks
        self.stationary_mask: Optional[np.ndarray] = None
        self.motion_mask: Optional[np.ndarray] = None
        self.diff_mag: Optional[np.ndarray] = None

        self.frame_count: int = 0

    def update(
        self, frame: np.ndarray, frozen_mask: Optional[np.ndarray] = None
    ) -> Tuple[np.ndarray, List[Dict[str, Any]]]:
        """
        Process the incoming video frame, update background models, and extract stationary blobs.

        Args:
            frame: Current BGR video frame.
            frozen_mask: Optional binary mask of confirmed stationary objects to inhibit update
                         into the long-term background model (selective background maintenance).

        Returns:
            Tuple of:
            - binary stationary candidate mask (uint8 0 or 255)
            - list of candidate stationary bounding boxes and properties:
              [{'bbox': (x, y, w, h), 'area': area, 'centroid': (cx, cy), 'contour': contour}, ...]
        """
        self.frame_count += 1

        # Convert to grayscale and apply slight Gaussian blur to suppress camera sensor noise
        gray = cv2.cvtColor(frame, cv2.COLOR_BGR2GRAY)
        gray_blurred = cv2.GaussianBlur(gray, self.blur_ksize, 0)
        gray_f32 = gray_blurred.astype(np.float32)

        # Initialize background models on first frame
        if self.bg_long is None or self.bg_short is None:
            self.bg_long = gray_f32.copy()
            self.bg_short = gray_f32.copy()
            self.prev_gray = gray_blurred.copy()
            h, w = gray.shape
            self.stationary_mask = np.zeros((h, w), dtype=np.uint8)
            self.motion_mask = np.zeros((h, w), dtype=np.uint8)
            self.diff_mag = np.zeros((h, w), dtype=np.uint8)
            return self.stationary_mask, []

        # 1. Update Short-Term Background Model (fast adaptation)
        # B_S(t) = (1 - alpha_S) * B_S(t-1) + alpha_S * I(t)
        cv2.accumulateWeighted(gray_f32, self.bg_short, self.alpha_short)

        # 2. Update Long-Term Background Model (slow adaptation with optional selective freezing)
        # If frozen_mask is provided, pixels in candidate regions are NOT assimilated into B_L
        if frozen_mask is not None and np.any(frozen_mask > 0):
            # Update only non-frozen pixels
            update_mask = (frozen_mask == 0).astype(np.float32)
            alpha_effective = self.alpha_long * update_mask
            self.bg_long = (1.0 - alpha_effective) * self.bg_long + alpha_effective * gray_f32
        else:
            cv2.accumulateWeighted(gray_f32, self.bg_long, self.alpha_long)

        # 3. Compute Dual-Time Background Difference: |B_S - B_L|
        bs_u8 = cv2.convertScaleAbs(self.bg_short)
        bl_u8 = cv2.convertScaleAbs(self.bg_long)
        self.diff_mag = cv2.absdiff(bs_u8, bl_u8)

        # Threshold the background discrepancy
        _, stat_thresh = cv2.threshold(
            self.diff_mag, self.threshold_diff, 255, cv2.THRESH_BINARY
        )

        # 4. Motion Suppression: Reject pixels that have dynamic motion |I_t - I_{t-1}|
        frame_diff = cv2.absdiff(gray_blurred, self.prev_gray)
        _, self.motion_mask = cv2.threshold(
            frame_diff, self.threshold_motion, 255, cv2.THRESH_BINARY
        )
        self.prev_gray = gray_blurred.copy()

        # Suppress motion regions from stationary mask: stationary = (stat_thresh) AND NOT (motion)
        # Dilate motion mask slightly to ensure edge-motion around moving people is cleared
        motion_dilated = cv2.dilate(self.motion_mask, self.morph_kernel, iterations=1)
        stationary_raw = cv2.bitwise_and(stat_thresh, cv2.bitwise_not(motion_dilated))

        # 5. Morphological filtering to clean noise and bridge small gaps
        # Opening removes isolated stray noise pixels
        # Closing fills internal holes inside solid baggage contours
        mask_clean = cv2.morphologyEx(stationary_raw, cv2.MORPH_OPEN, self.morph_kernel)
        self.stationary_mask = cv2.morphologyEx(mask_clean, cv2.MORPH_CLOSE, self.morph_kernel)

        # 6. Extract candidate stationary contours and bounding boxes
        contours, _ = cv2.findContours(
            self.stationary_mask, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE
        )

        candidates: List[Dict[str, Any]] = []
        for cnt in contours:
            area = cv2.contourArea(cnt)
            if self.min_blob_area <= area <= self.max_blob_area:
                x, y, w, h = cv2.boundingRect(cnt)
                # Compute centroid
                M = cv2.moments(cnt)
                if M["m00"] != 0:
                    cx = int(M["m10"] / M["m00"])
                    cy = int(M["m01"] / M["m00"])
                else:
                    cx = x + w // 2
                    cy = y + h // 2

                aspect_ratio = float(w) / max(h, 1)
                # Luggage typically has aspect ratio between 0.2 and 4.0 (not an infinite sliver)
                if 0.2 <= aspect_ratio <= 4.0:
                    candidates.append({
                        "bbox": (x, y, w, h),
                        "coords": (x, y, x + w, y + h),
                        "area": area,
                        "centroid": (cx, cy),
                        "aspect_ratio": aspect_ratio,
                        "contour": cnt
                    })

        return self.stationary_mask, candidates

    def get_diagnostics(self) -> Dict[str, np.ndarray]:
        """
        Retrieve diagnostic visual frames for surveillance dashboard.
        """
        bs_vis = cv2.convertScaleAbs(self.bg_short) if self.bg_short is not None else np.zeros((100, 100), dtype=np.uint8)
        bl_vis = cv2.convertScaleAbs(self.bg_long) if self.bg_long is not None else np.zeros((100, 100), dtype=np.uint8)
        stat_mask = self.stationary_mask if self.stationary_mask is not None else np.zeros((100, 100), dtype=np.uint8)
        diff_mag = self.diff_mag if self.diff_mag is not None else np.zeros((100, 100), dtype=np.uint8)

        return {
            "bg_short": cv2.cvtColor(bs_vis, cv2.COLOR_GRAY2BGR),
            "bg_long": cv2.cvtColor(bl_vis, cv2.COLOR_GRAY2BGR),
            "stationary_mask": cv2.cvtColor(stat_mask, cv2.COLOR_GRAY2BGR),
            "diff_magnitude": cv2.applyColorMap(diff_mag, cv2.COLORMAP_JET)
        }
