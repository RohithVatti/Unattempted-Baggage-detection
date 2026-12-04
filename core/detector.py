"""
YOLOv8 Object Detector for Public Transit Surveillance.

Focuses on security-critical classes:
- Person (COCO ID 0)
- Backpack (COCO ID 24)
- Handbag (COCO ID 26)
- Suitcase (COCO ID 28)

Optimized for fast CPU inference on laptops.
"""

from typing import List, Dict, Any, Tuple, Optional
import numpy as np


class YOLOSurveillanceDetector:
    """
    Lightweight YOLOv8 object detector configured for public security surveillance.
    """

    # Target COCO class indices
    PERSON_CLASS_ID = 0
    LUGGAGE_CLASS_IDS = {
        24: "backpack",
        26: "handbag",
        28: "suitcase"
    }

    def __init__(
        self,
        model_name: str = "yolov8n.pt",
        conf_threshold: float = 0.25,
        iou_threshold: float = 0.45,
        device: str = "cpu"
    ):
        """
        Initialize YOLOv8 Surveillance Detector.

        Args:
            model_name: Path or name of YOLOv8 model (default 'yolov8n.pt' for nano CPU speed).
            conf_threshold: Confidence threshold for candidate detections.
            iou_threshold: NMS IoU threshold.
            device: 'cpu' or 'cuda' (default 'cpu' for 100% free laptop execution).
        """
        self.conf_threshold = conf_threshold
        self.iou_threshold = iou_threshold
        self.device = device
        self.model_name = model_name
        self.model = None

        self._load_model()

    def _load_model(self):
        """Load the Ultralytics YOLO model."""
        try:
            from ultralytics import YOLO
            self.model = YOLO(self.model_name)
        except Exception as e:
            print(f"[YOLOSurveillanceDetector] Error loading YOLO model '{self.model_name}': {e}")
            self.model = None

    def detect(
        self, frame: np.ndarray, infer_size: int = 640
    ) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]:
        """
        Run inference on the surveillance frame and partition detections into
        Luggage items and Persons.

        Args:
            frame: Input BGR image.
            infer_size: Image dimension for YOLO inference (default 640).

        Returns:
            Tuple of:
            - luggage_detections: List of dicts for backpack, handbag, suitcase
            - person_detections: List of dicts for persons
        """
        luggage_detections: List[Dict[str, Any]] = []
        person_detections: List[Dict[str, Any]] = []

        if self.model is None:
            return luggage_detections, person_detections

        # Run inference on CPU
        results = self.model.predict(
            source=frame,
            conf=self.conf_threshold,
            iou=self.iou_threshold,
            imgsz=infer_size,
            device=self.device,
            verbose=False
        )

        if not results:
            return luggage_detections, person_detections

        res = results[0]
        boxes = res.boxes

        if boxes is None or len(boxes) == 0:
            return luggage_detections, person_detections

        # Process detected bounding boxes
        xyxy_arr = boxes.xyxy.cpu().numpy()
        conf_arr = boxes.conf.cpu().numpy()
        cls_arr = boxes.cls.cpu().numpy().astype(int)

        for i in range(len(cls_arr)):
            cls_id = int(cls_arr[i])
            conf = float(conf_arr[i])
            x1, y1, x2, y2 = map(int, xyxy_arr[i])
            cx = (x1 + x2) // 2
            cy = (y1 + y2) // 2
            w = x2 - x1
            h = y2 - y1

            det = {
                "bbox": (x1, y1, x2, y2),
                "xywh": (x1, y1, w, h),
                "centroid": (cx, cy),
                "confidence": conf,
                "class_id": cls_id,
            }

            if cls_id == self.PERSON_CLASS_ID:
                det["class_name"] = "person"
                person_detections.append(det)
            elif cls_id in self.LUGGAGE_CLASS_IDS:
                det["class_name"] = self.LUGGAGE_CLASS_IDS[cls_id]
                luggage_detections.append(det)

        return luggage_detections, person_detections
