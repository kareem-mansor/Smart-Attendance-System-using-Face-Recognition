# Smart Attendance System using Face Recognition

## Overview
The **Smart Attendance System** is an AI-powered desktop application built with Python that automates attendance tracking using real-time face recognition.

The system uses a webcam to detect and recognize faces, records attendance across multiple checkpoints, and exports attendance reports to Excel files.

The project combines:
- Computer Vision
- Face Recognition
- GUI Development
- Database Management
- Real-time Monitoring

It was developed using Python with libraries such as OpenCV, Face Recognition, PyQt5, SQLite, and OpenPyXL.

---

# Features

- Real-time face recognition using webcam
- User registration with face encoding storage
- Automatic attendance tracking
- Multiple attendance checkpoints
- Final attendance evaluation
- GUI dashboard using PyQt5
- Circular countdown timer
- Progress bar visualization
- Attendance export to Excel
- Snapshot saving for detected users
- Pause / Resume attendance session
- User management (Add / Delete Users)

---

# Technologies Used

- Python
- OpenCV
- Face Recognition
- PyQt5
- SQLite3
- OpenPyXL
- Multithreading

---

# Project Structure

```bash
Smart-Attendance-System/
│
├── main.py
├── face_recognitio 44.db
├── attendance.xlsx
├── snapshots/
│   ├── user1_12-30-15.jpg
│   └── ...
│
└── README.md
```

---

# Installation

## 1. Clone the repository

```bash
git clone https://github.com/your-username/smart-attendance-system.git
cd smart-attendance-system
```

## 2. Install dependencies

```bash
pip install opencv-python
pip install face-recognition
pip install pyqt5
pip install openpyxl
```

Or install everything using:

```bash
pip install -r requirements.txt
```

---

# Run the Project

```bash
python main.py
```

---

# How It Works

1. Start the system
2. Webcam captures live video
3. Faces are detected and encoded
4. System compares detected faces with stored users
5. Attendance is marked automatically
6. Attendance checkpoints are updated every minute
7. Final attendance is calculated based on checkpoint count
8. Reports can be exported to Excel

---

# Attendance Logic

- The session contains **5 checkpoints**
- Each checkpoint occurs every **60 seconds**
- If a user is detected in at least **3 checkpoints**, final attendance becomes:

```python
True
```

Otherwise:

```python
False
```

---

# GUI Components

- Live camera feed
- Circular countdown timer
- Progress bar
- Attendance table
- Start / Pause / Resume buttons
- User registration & deletion
- Excel export system

---

# Database

The system uses SQLite database to store:
- User names
- Face encodings

Face encodings are serialized using `pickle`.

---

# Snapshots

Whenever attendance is detected:
- A snapshot is automatically saved
- Stored inside the `snapshots/` directory
- File name format:

```bash
username_HH-MM-SS.jpg
```

---

# Future Improvements

- Arduino integration
- RFID support
- Cloud database integration
- Mobile app connectivity
- AI analytics dashboard
- Multiple camera support
- Web-based dashboard
- Student ID integration

---

# Screenshots

Add screenshots of:
- Main GUI
- Face recognition process
- Attendance table
- Excel report

Example:

```markdown
![GUI Screenshot](screenshots/gui.png)
```

---

# Requirements

Create a `requirements.txt` file:

```txt
opencv-python
face-recognition
pyqt5
openpyxl
numpy
dlib
```

---

# Author

Developed by كريم منصور سعد البيطاني  
Mechatronics Engineering Student  
Interested in:
- Embedded Systems
- Computer Vision
- Machine Learning
- AI Applications

---

# License

This project is licensed under the MIT License.

