"""
Transit Station Surveillance Simulation Generator.

Synthesizes a realistic 40-second surveillance video (768x576 @ 25 FPS = 1000 frames)
matching the PETS 2006 benchmark format.

Scenario Timeline:
- 00:00 - 00:02: Quiet station concourse
- 00:02 - 00:05: Passenger A enters from left carrying a backpack
- 00:05 - 00:07: Passenger A stops at station center and deposits the backpack on the floor
- 00:07 - 00:11: Passenger A walks away and exits the scene, leaving the backpack unattended
- 00:11 - 00:37: Backpack sits motionless on the transit floor (inactivity timer reaches 30s)
- 00:18 - 00:24: Background Passenger B walks across concourse
- 00:28 - 00:34: Foreground Passenger C walks past without approaching the bag
- 00:37.0+     : 30-Second Inactivity Alert activates! Red alarm and forensic snapshot captured
"""

import os
import math
import cv2
import numpy as np


def create_transit_station_background(width: int = 768, height: int = 576) -> np.ndarray:
    """Generate a realistic public transit station concourse background."""
    bg = np.zeros((height, width, 3), dtype=np.uint8)

    # Floor perspective gradient (warm grey transit tiles)
    for y in range(height):
        ratio = y / height
        val = int(140 + 55 * ratio)
        bg[y, :] = (val - 15, val, val + 5)

    # Floor tile grid lines with perspective
    grid_color = (120, 125, 130)
    for y in range(150, height, 40):
        cv2.line(bg, (0, y), (width, y), grid_color, 1)

    for x in range(0, width, 70):
        cv2.line(bg, (x, 150), (int(x * 1.3 - 100), height), grid_color, 1)

    # Upper concourse wall / ticket hall partition
    cv2.rectangle(bg, (0, 0), (width, 150), (90, 95, 105), -1)
    cv2.rectangle(bg, (0, 140), (width, 150), (50, 55, 60), -1)

    # Station informational display / platform sign
    cv2.rectangle(bg, (220, 30), (548, 80), (30, 35, 40), -1)
    cv2.rectangle(bg, (225, 35), (543, 75), (20, 25, 30), -1)
    cv2.putText(bg, "PLATFORM 3 & 4 | CENTRAL TRANSIT CONCOURSE", (240, 62),
                cv2.FONT_HERSHEY_SIMPLEX, 0.45, (0, 220, 255), 1)

    # Architectural pillars
    for px in [120, 640]:
        cv2.rectangle(bg, (px - 25, 60), (px + 25, height), (75, 80, 85), -1)
        cv2.rectangle(bg, (px - 20, 60), (px - 10, height), (95, 100, 105), -1)  # highlight
        cv2.rectangle(bg, (px + 10, 60), (px + 20, height), (60, 65, 70), -1)    # shadow

    # Subtle trash bin / station bench
    cv2.rectangle(bg, (40, 280), (80, 340), (80, 85, 90), -1)
    cv2.circle(bg, (60, 280), 20, (100, 105, 110), -1)

    return bg


def draw_pedestrian(
    frame: np.ndarray,
    x: int,
    y: int,
    scale: float = 1.0,
    walk_cycle: float = 0.0,
    has_bag: bool = False
):
    """Draw a styled pedestrian silhouette suitable for surveillance test feeds."""
    h = int(140 * scale)
    w = int(45 * scale)

    # Head
    head_r = int(12 * scale)
    head_center = (x, y - h + head_r)
    cv2.circle(frame, head_center, head_r, (40, 45, 60), -1)

    # Torso (jacket/coat)
    torso_top = y - h + head_r * 2
    torso_bot = y - int(55 * scale)
    cv2.rectangle(frame, (x - int(16 * scale), torso_top), (x + int(16 * scale), torso_bot), (60, 75, 110), -1)

    # Legs with walking stride
    leg_offset = int(math.sin(walk_cycle) * 16 * scale)
    cv2.line(frame, (x - int(8 * scale), torso_bot), (x - int(8 * scale) + leg_offset, y), (30, 35, 45), int(8 * scale))
    cv2.line(frame, (x + int(8 * scale), torso_bot), (x + int(8 * scale) - leg_offset, y), (30, 35, 45), int(8 * scale))

    # Carried backpack on back/shoulder
    if has_bag:
        bx = x + int(14 * scale)
        by = torso_top + int(10 * scale)
        bw = int(18 * scale)
        bh = int(32 * scale)
        cv2.rectangle(frame, (bx, by), (bx + bw, by + bh), (30, 50, 130), -1)
        cv2.rectangle(frame, (bx + 2, by + 4), (bx + bw - 2, by + bh - 4), (20, 35, 90), -1)


def draw_backpack(frame: np.ndarray, x: int, y: int, scale: float = 1.0):
    """Draw a realistic backpack on the transit floor."""
    bw = int(46 * scale)
    bh = int(42 * scale)

    # Shadow under backpack
    cv2.ellipse(frame, (x + bw // 2, y + bh), (int(bw * 0.65), int(bh * 0.25)), 0, 0, 360, (50, 55, 60), -1)

    # Main backpack body (dark navy / tactical black with red accents)
    cv2.rectangle(frame, (x, y), (x + bw, y + bh), (35, 45, 95), -1)
    cv2.rectangle(frame, (x + 3, y + 3), (x + bw - 3, y + int(bh * 0.6)), (25, 35, 75), -1)

    # Front compartment zipper & strap
    cv2.rectangle(frame, (x + 6, y + int(bh * 0.6) + 2), (x + bw - 6, y + bh - 4), (20, 25, 55), -1)
    cv2.line(frame, (x + 6, y + int(bh * 0.6) + 2), (x + bw - 6, y + int(bh * 0.6) + 2), (0, 0, 180), 2)  # Red trim

    # Top handle
    cv2.ellipse(frame, (x + bw // 2, y), (int(bw * 0.25), int(bh * 0.15)), 0, 180, 360, (20, 25, 30), 2)


def generate_transit_simulation_video(
    output_path: str = "data/transit_abandoned_bag_test.mp4",
    duration_sec: float = 40.0,
    fps: int = 25,
    width: int = 768,
    height: int = 576
):
    """
    Generate synthetic transit surveillance test video with unattended baggage.
    """
    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    total_frames = int(duration_sec * fps)

    fourcc = cv2.VideoWriter_fourcc(*"mp4v")
    out = cv2.VideoWriter(output_path, fourcc, fps, (width, height))

    if not out.isOpened():
        print(f"[Error] Could not open VideoWriter for {output_path}")
        return

    print(f"Generating realistic transit surveillance video ({total_frames} frames @ {fps} FPS)...")

    base_bg = create_transit_station_background(width, height)

    # Backpack drop coordinates on the concourse floor
    bag_x, bag_y = 350, 370
    bag_dropped = False

    for f in range(total_frames):
        t = f / fps
        frame = base_bg.copy()

        # Passenger A: enters from left, drops bag at t=5s, departs at t=7s, exits at t=11s
        if t < 5.0:
            # Walking to bag drop location
            progress = min(1.0, (t - 1.0) / 4.0) if t >= 1.0 else 0.0
            pa_x = int(-50 + (350 - (-50)) * progress)
            pa_y = 370
            walk_cyc = f * 0.4
            draw_pedestrian(frame, pa_x, pa_y, scale=1.0, walk_cycle=walk_cyc, has_bag=True)
        elif 5.0 <= t < 7.0:
            # Standing still while placing bag down
            pa_x, pa_y = 350, 370
            draw_pedestrian(frame, pa_x, pa_y, scale=1.0, walk_cycle=0.0, has_bag=False)
            bag_dropped = True
        elif 7.0 <= t < 11.5:
            # Walking away towards upper left exit
            progress = (t - 7.0) / 4.5
            pa_x = int(350 - (350 - (-60)) * progress)
            pa_y = int(370 - (370 - 240) * progress)
            walk_cyc = f * 0.45
            draw_pedestrian(frame, pa_x, pa_y, scale=0.85, walk_cycle=walk_cyc, has_bag=False)
            bag_dropped = True
        else:
            # Passenger A has completely left the scene
            bag_dropped = True

        # Passenger B: background passenger walking from right to left (t=16s to t=24s)
        if 16.0 <= t <= 24.0:
            prog_b = (t - 16.0) / 8.0
            pb_x = int(width + 40 - (width + 80) * prog_b)
            pb_y = 260  # Far away in background
            draw_pedestrian(frame, pb_x, pb_y, scale=0.7, walk_cycle=f * 0.35, has_bag=False)

        # Passenger C: foreground pedestrian crossing (t=27s to t=33s)
        if 27.0 <= t <= 33.0:
            prog_c = (t - 27.0) / 6.0
            pc_x = int(-50 + (width + 100) * prog_c)
            pc_y = 500  # Foreground bottom
            draw_pedestrian(frame, pc_x, pc_y, scale=1.25, walk_cycle=f * 0.4, has_bag=False)

        # Draw stationary backpack once deposited
        if bag_dropped:
            draw_backpack(frame, bag_x, bag_y, scale=1.0)

        # Add subtle camera sensor grain
        noise = np.random.normal(0, 1.5, frame.shape).astype(np.int16)
        frame_noisy = np.clip(frame.astype(np.int16) + noise, 0, 255).astype(np.uint8)

        out.write(frame_noisy)

        if (f + 1) % 150 == 0 or (f + 1) == total_frames:
            print(f"  Rendered {f + 1}/{total_frames} frames ({(f + 1)/fps:.1f}s)")

    out.release()
    print(f"[Done] Test video saved successfully: {output_path}")


if __name__ == "__main__":
    generate_transit_simulation_video()
