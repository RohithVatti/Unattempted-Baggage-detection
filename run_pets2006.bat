@echo off
echo Running Surveillance on PETS 2006 Benchmark Dataset...
"C:\Users\vatti\AppData\Local\Programs\Python\Python311\python.exe" main.py --source data/pets2006_sample.mp4 --inactivity-threshold 30.0 --dual-bg-view
pause
