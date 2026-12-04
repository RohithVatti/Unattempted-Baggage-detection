"""
Core modules for Intelligent Video Surveillance - Abandoned Baggage and Unattended Object Detection.
"""

from .dual_time_bg import DualTimeBackgroundModel
from .detector import YOLOSurveillanceDetector
from .tracker import ObjectTracker, TrackedObject
from .proximity_analyzer import ProximityAnalyzer
from .alert_system import AlertSystem, AlertState

__all__ = [
    "DualTimeBackgroundModel",
    "YOLOSurveillanceDetector",
    "ObjectTracker",
    "TrackedObject",
    "ProximityAnalyzer",
    "AlertSystem",
    "AlertState"
]
