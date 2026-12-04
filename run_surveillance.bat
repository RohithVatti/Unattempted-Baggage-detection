@echo off
echo Starting Intelligent Video Surveillance Pipeline...
"C:\Users\vatti\AppData\Local\Programs\Python\Python311\python.exe" main.py --source data/transit_abandoned_bag_test.mp4 --inactivity-threshold 30.0 --dual-bg-view
pause
