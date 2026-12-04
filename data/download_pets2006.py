"""
Automated Downloader and Converter for the PETS 2006 Surveillance Benchmark Dataset.

Fetches the authentic PETS 2006 benchmark sequence (public transit station camera)
from academic mirrors and converts image sequences into an MP4 surveillance video.
"""

import os
import zipfile
import requests
import cv2
import glob


MIRROR_URLS = [
    {
        "name": "PETS 2006 Benchmark Video (BMVA)",
        "url": "https://dimadamen.github.io/BaggageDetection/BMVA_s.avi",
        "type": "video",
        "filename": "pets2006_bmva.avi"
    },
    {
        "name": "PETS 2006 Set 1 Sequence (JPEGs)",
        "url": "https://dimadamen.github.io/BaggageDetection/Set1Ex.zip",
        "type": "zip",
        "filename": "Set1Ex.zip"
    }
]


def download_file(url: str, dest_path: str):
    """Download a file with progress reporting."""
    print(f"Downloading from: {url}")
    response = requests.get(url, stream=True, timeout=30)
    response.raise_for_status()

    total_bytes = int(response.headers.get("content-length", 0))
    downloaded = 0
    chunk_size = 64 * 1024

    with open(dest_path, "wb") as f:
        for chunk in response.iter_content(chunk_size=chunk_size):
            if chunk:
                f.write(chunk)
                downloaded += len(chunk)
                if total_bytes > 0:
                    pct = (downloaded / total_bytes) * 100
                    print(f"  Progress: {pct:.1f}% ({downloaded / (1024*1024):.2f} MB)", end="\r")

    print(f"\n  Saved: {dest_path}")


def convert_image_sequence_to_video(
    image_dir: str, output_video: str, fps: int = 25
):
    """Convert a directory of sequential images (e.g. frame_*.jpg) to an MP4 video."""
    image_files = sorted(
        glob.glob(os.path.join(image_dir, "**", "*.jpg"), recursive=True) +
        glob.glob(os.path.join(image_dir, "**", "*.png"), recursive=True) +
        glob.glob(os.path.join(image_dir, "**", "*.bmp"), recursive=True)
    )

    if not image_files:
        print(f"[Warning] No image files found in {image_dir}")
        return

    first_frame = cv2.imread(image_files[0])
    h, w = first_frame.shape[:2]

    fourcc = cv2.VideoWriter_fourcc(*"mp4v")
    out = cv2.VideoWriter(output_video, fourcc, fps, (w, h))

    print(f"Converting {len(image_files)} frames to {output_video} ({w}x{h} @ {fps} FPS)...")
    for img_path in image_files:
        frame = cv2.imread(img_path)
        if frame is not None:
            out.write(frame)

    out.release()
    print(f"[Done] Video created: {output_video}")


def setup_pets2006_data(data_dir: str = "data") -> str:
    """
    Download and prepare the PETS 2006 surveillance dataset.
    Returns path to the ready-to-use video file.
    """
    os.makedirs(data_dir, exist_ok=True)
    target_mp4 = os.path.join(data_dir, "pets2006_sample.mp4")

    if os.path.exists(target_mp4):
        print(f"[Info] PETS 2006 sample video already exists: {target_mp4}")
        return target_mp4

    # Try downloading the AVI benchmark video first
    for mirror in MIRROR_URLS:
        dest_file = os.path.join(data_dir, mirror["filename"])
        try:
            print(f"\nAttempting download: {mirror['name']}...")
            download_file(mirror["url"], dest_file)

            if mirror["type"] == "video":
                # Convert AVI/MPEG to standard MP4
                cap = cv2.VideoCapture(dest_file)
                if cap.isOpened():
                    fps = cap.get(cv2.CAP_PROP_FPS) or 25
                    w = int(cap.get(cv2.CAP_PROP_FRAME_WIDTH))
                    h = int(cap.get(cv2.CAP_PROP_FRAME_HEIGHT))
                    out = cv2.VideoWriter(target_mp4, cv2.VideoWriter_fourcc(*"mp4v"), fps, (w, h))

                    while True:
                        ret, frame = cap.read()
                        if not ret:
                            break
                        out.write(frame)
                    cap.release()
                    out.release()
                    print(f"[Success] Converted {dest_file} to {target_mp4}")
                    return target_mp4

            elif mirror["type"] == "zip":
                extract_dir = os.path.join(data_dir, "pets2006_frames")
                os.makedirs(extract_dir, exist_ok=True)
                with zipfile.ZipFile(dest_file, "r") as z:
                    z.extractall(extract_dir)
                convert_image_sequence_to_video(extract_dir, target_mp4, fps=25)
                return target_mp4

        except Exception as e:
            print(f"[Warning] Failed to download from {mirror['url']}: {e}")
            continue

    print("[Notice] Could not download from academic mirrors. You can generate a synthetic test video instead.")
    return ""


if __name__ == "__main__":
    setup_pets2006_data()
