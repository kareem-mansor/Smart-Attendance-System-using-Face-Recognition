# ================= IMPORTS =================
import cv2
import face_recognition
import sqlite3
import pickle
import sys
import os
import threading
import winsound

from datetime import datetime

from openpyxl import Workbook

from PyQt5.QtWidgets import (
    QApplication,
    QMainWindow,
    QLabel,
    QPushButton,
    QVBoxLayout,
    QWidget,
    QMessageBox,
    QInputDialog,
    QHBoxLayout,
    QTableWidget,
    QTableWidgetItem,
    QProgressBar
)

from PyQt5.QtGui import (
    QImage,
    QPixmap,
    QPainter,
    QColor,
    QPen,
    QFont
)

from PyQt5.QtCore import (
    QTimer,
    Qt,
    QRectF
)


# ================= PATHS =================
db_path = os.path.join(
    os.path.dirname(__file__),
    'face_recognitio 44.db'
)

snapshots_dir = "snapshots"

os.makedirs(
    snapshots_dir,
    exist_ok=True
)


# ================= DB =================
def load_users_from_db():

    conn = sqlite3.connect(db_path)

    c = conn.cursor()

    c.execute(
        "SELECT name, face_encoding FROM users"
    )

    users = {}

    for name, encoding_blob in c.fetchall():

        users[name] = pickle.loads(
            encoding_blob
        )

    conn.close()

    return users


def save_user_to_db(name, encoding):

    conn = sqlite3.connect(db_path)

    c = conn.cursor()

    c.execute(
        "INSERT INTO users VALUES (?, ?, ?, ?)",
        (name, 0, "", pickle.dumps(encoding))
    )

    conn.commit()

    conn.close()


def delete_user_from_db(name):

    conn = sqlite3.connect(db_path)

    c = conn.cursor()

    c.execute(
        "DELETE FROM users WHERE name = ?",
        (name,)
    )

    conn.commit()

    conn.close()


# ================= CIRCULAR TIMER =================
class CircularTimer(QWidget):

    def __init__(self):
        super().__init__()

        self.progress = 100
        self.time_text = "05:00"

        self.setMinimumSize(120, 120)

    def set_value(self, progress, text):

        self.progress = progress
        self.time_text = text

        self.update()

    def paintEvent(self, event):

        width = self.width()
        height = self.height()

        margin = 15

        rect = QRectF(
            margin,
            margin,
            width - margin * 2,
            height - margin * 2
        )

        painter = QPainter(self)

        painter.setRenderHint(
            QPainter.Antialiasing
        )

        # background circle
        pen = QPen(
            QColor(80, 80, 80),
            12
        )

        painter.setPen(pen)

        painter.drawEllipse(rect)

        # progress color
        if self.progress <= 20:
            color = QColor(255, 0, 0)
        else:
            color = QColor(212, 175, 55)

        pen = QPen(color, 12)

        painter.setPen(pen)

        span_angle = int(
            -360 * self.progress / 100 * 16
        )

        painter.drawArc(
            rect,
            90 * 16,
            span_angle
        )

        # text
        painter.setPen(QColor(255, 255, 255))

        font = QFont()

        font.setPointSize(20)

        font.setBold(True)

        painter.setFont(font)

        painter.drawText(
            rect,
            Qt.AlignCenter,
            self.time_text
        )


# ================= APP =================
class AttendanceApp(QMainWindow):

    def __init__(self):

        super().__init__()

        self.setWindowTitle(
            "Smart Attendance System"
        )

        self.setGeometry(
            100,
            100,
            1500,
            750
        )

        self.cap = None

        self.timer = QTimer()

        self.timer.timeout.connect(
            self.update_frame
        )

        self.users = load_users_from_db()

        # ================= ATTENDANCE =================
        self.checkpoints = 5

        self.attendance_records = {
            name: [False] * self.checkpoints
            for name in self.users
        }

        self.attendance_count = {
            name: 0
            for name in self.users
        }

        self.final_attendance = {
            name: False
            for name in self.users
        }

        self.current_checkpoint = 0

        self.last_checkpoint_time = datetime.now()

        self.total_duration = (
            self.checkpoints * 60
        )

        self.session_start_time = datetime.now()

        self.paused = False

        self.pause_time = None

        self.current_frame = None

        self.face_results = []

        self.running = False

        self.init_ui()

    # ================= UI =================
    def init_ui(self):

        main_layout = QHBoxLayout()

        # ================= LEFT =================
        left = QVBoxLayout()

        # VIDEO
        self.video_label = QLabel()

        self.video_label.setFixedSize(
            700,
            500
        )

        left.addWidget(self.video_label)

        # ================= TIMER =================
        self.circular_timer = CircularTimer()

        left.addWidget(
            self.circular_timer,
            alignment=Qt.AlignCenter
        )

        self.timer_label = QLabel(
            "Time Left: 05:00"
        )

        self.timer_label.setAlignment(
            Qt.AlignCenter
        )

        self.timer_label.setStyleSheet("""
            font-size:28px;
            font-weight:bold;
            color:#d4af37;
        """)

        left.addWidget(self.timer_label)

        # ================= PROGRESS =================
        self.progress_bar = QProgressBar()

        self.progress_bar.setMaximum(100)

        self.progress_bar.setValue(100)

        self.progress_bar.setTextVisible(True)

        self.progress_bar.setStyleSheet("""
            QProgressBar {
                border:2px solid white;
                border-radius:10px;
                text-align:center;
                height:25px;
                font-size:16px;
            }

            QProgressBar::chunk {
                background:#d4af37;
                border-radius:8px;
            }
        """)

        left.addWidget(self.progress_bar)

        # ================= BUTTONS =================
        self.start_btn = QPushButton("Start")

        self.start_btn.clicked.connect(
            self.start
        )

        left.addWidget(self.start_btn)

        self.pause_btn = QPushButton("Pause")

        self.pause_btn.clicked.connect(
            self.pause_system
        )

        left.addWidget(self.pause_btn)

        self.resume_btn = QPushButton("Resume")

        self.resume_btn.clicked.connect(
            self.resume_system
        )

        left.addWidget(self.resume_btn)

        self.reset_btn = QPushButton("Reset")

        self.reset_btn.clicked.connect(
            self.reset_attendance
        )

        left.addWidget(self.reset_btn)

        self.export_btn = QPushButton(
            "Export Excel"
        )

        self.export_btn.clicked.connect(
            self.export_excel
        )

        left.addWidget(self.export_btn)

        self.register_btn = QPushButton(
            "Add User"
        )

        self.register_btn.clicked.connect(
            self.register_user
        )

        left.addWidget(self.register_btn)

        self.delete_btn = QPushButton(
            "Delete User"
        )

        self.delete_btn.clicked.connect(
            self.delete_user
        )

        left.addWidget(self.delete_btn)

        # ================= TABLE =================
        self.table = QTableWidget()

        self.table.setColumnCount(8)

        self.table.setHorizontalHeaderLabels([
            "Name",
            "C1",
            "C2",
            "C3",
            "C4",
            "C5",
            "Count",
            "Final"
        ])

        self.refresh_table()

        main_layout.addLayout(left)

        main_layout.addWidget(self.table)

        container = QWidget()

        container.setLayout(main_layout)

        self.setCentralWidget(container)

        # ================= STYLE =================
        self.setStyleSheet("""
            QWidget {
                background:#2c003e;
                color:white;
            }

            QPushButton {
                background:#a020f0;
                padding:10px;
                border-radius:8px;
                font-size:16px;
            }

            QPushButton:hover {
                background:#d4af37;
                color:black;
            }

            QTableWidget {
                background:#3d0066;
                font-size:14px;
            }

            QHeaderView::section {
                background:#d4af37;
                color:black;
                font-size:14px;
            }
        """)

    # ================= TABLE =================
    def refresh_table(self):

        self.table.setRowCount(
            len(self.users)
        )

        for i, name in enumerate(self.users):

            self.table.setItem(
                i,
                0,
                QTableWidgetItem(name)
            )

            for j in range(self.checkpoints):

                self.table.setItem(
                    i,
                    j + 1,
                    QTableWidgetItem(
                        str(
                            self.attendance_records[name][j]
                        )
                    )
                )

            self.table.setItem(
                i,
                6,
                QTableWidgetItem(
                    str(
                        self.attendance_count[name]
                    )
                )
            )

            self.table.setItem(
                i,
                7,
                QTableWidgetItem(
                    str(
                        self.final_attendance[name]
                    )
                )
            )

    # ================= START =================
    def start(self):

        self.cap = cv2.VideoCapture(0)

        self.running = True

        self.paused = False

        self.current_checkpoint = 0

        self.session_start_time = datetime.now()

        self.last_checkpoint_time = datetime.now()

        threading.Thread(
            target=self.recognition_thread,
            daemon=True
        ).start()

        self.timer.start(30)

    # ================= PAUSE =================
    def pause_system(self):

        self.paused = True

        self.pause_time = datetime.now()

    # ================= RESUME =================
    def resume_system(self):

        if self.paused:

            paused_duration = (
                datetime.now() - self.pause_time
            )

            self.session_start_time += paused_duration

            self.last_checkpoint_time += paused_duration

            self.paused = False

    # ================= THREAD =================
    def recognition_thread(self):

        while self.running:

            if self.paused:
                continue

            if self.current_frame is None:
                continue

            small = cv2.resize(
                self.current_frame,
                (0, 0),
                fx=0.25,
                fy=0.25
            )

            rgb = cv2.cvtColor(
                small,
                cv2.COLOR_BGR2RGB
            )

            faces = face_recognition.face_locations(rgb)

            encodings = face_recognition.face_encodings(
                rgb,
                faces
            )

            results = []

            for encoding, (
                top,
                right,
                bottom,
                left
            ) in zip(encodings, faces):

                name = "Unknown"

                for u, enc in self.users.items():

                    match = face_recognition.compare_faces(
                        [enc],
                        encoding
                    )

                    if True in match:

                        name = u

                        if self.current_checkpoint < self.checkpoints:

                            if not self.attendance_records[u][self.current_checkpoint]:

                                self.attendance_records[u][self.current_checkpoint] = True

                                self.attendance_count[u] += 1

                                time_now = datetime.now().strftime(
                                    "%H-%M-%S"
                                )

                                file = f"{snapshots_dir}/{u}_{time_now}.jpg"

                                cv2.imwrite(
                                    file,
                                    self.current_frame
                                )

                        break

                results.append((
                    name,
                    top * 4,
                    right * 4,
                    bottom * 4,
                    left * 4
                ))

            self.face_results = results

    # ================= UPDATE =================
    def update_frame(self):

        if self.paused:
            return

        ret, frame = self.cap.read()

        if not ret:
            return

        self.current_frame = frame.copy()

        # ================= TIMER =================
        elapsed_total = (
            datetime.now() - self.session_start_time
        ).seconds

        remaining = (
            self.total_duration - elapsed_total
        )

        if remaining < 0:
            remaining = 0

        minutes = remaining // 60

        seconds = remaining % 60

        time_text = (
            f"{minutes:02}:{seconds:02}"
        )

        self.timer_label.setText(
            f"Time Left: {time_text}"
        )

        # ================= SOUND =================
        if remaining <= 10 and remaining > 0:
            winsound.Beep(1000, 200)

        # ================= RED WARNING =================
        if remaining <= 30:
            self.timer_label.setStyleSheet("""
                font-size:28px;
                font-weight:bold;
                color:red;
            """)

        # ================= PROGRESS =================
        progress = int(
            (remaining / self.total_duration) * 100
        )

        self.progress_bar.setValue(progress)

        self.circular_timer.set_value(
            progress,
            time_text
        )

        # ================= CHECKPOINT =================
        elapsed_checkpoint = (
            datetime.now() - self.last_checkpoint_time
        ).seconds

        if elapsed_checkpoint >= 60:

            self.current_checkpoint += 1

            self.last_checkpoint_time = datetime.now()

            for name in self.users:

                if self.attendance_count[name] >= 3:
                    self.final_attendance[name] = True
                else:
                    self.final_attendance[name] = False

            if self.current_checkpoint >= self.checkpoints:

                self.running = False

                QMessageBox.information(
                    self,
                    "Finished",
                    "Attendance Session Completed"
                )

        # ================= DRAW =================
        for name, top, right, bottom, left in self.face_results:

            color = (0, 255, 0)

            if name == "Unknown":
                color = (0, 0, 255)

            cv2.rectangle(
                frame,
                (left, top),
                (right, bottom),
                color,
                2
            )

            cv2.putText(
                frame,
                name,
                (left, top - 10),
                cv2.FONT_HERSHEY_SIMPLEX,
                0.9,
                color,
                2
            )

        # ================= TABLE =================
        for i, name in enumerate(self.users):

            for j in range(self.checkpoints):

                self.table.setItem(
                    i,
                    j + 1,
                    QTableWidgetItem(
                        str(
                            self.attendance_records[name][j]
                        )
                    )
                )

            self.table.setItem(
                i,
                6,
                QTableWidgetItem(
                    str(
                        self.attendance_count[name]
                    )
                )
            )

            self.table.setItem(
                i,
                7,
                QTableWidgetItem(
                    str(
                        self.final_attendance[name]
                    )
                )
            )

        # ================= VIDEO =================
        rgb = cv2.cvtColor(
            frame,
            cv2.COLOR_BGR2RGB
        )

        h, w, ch = rgb.shape

        img = QImage(
            rgb.data,
            w,
            h,
            ch * w,
            QImage.Format_RGB888
        )

        self.video_label.setPixmap(
            QPixmap.fromImage(img)
        )

    # ================= RESET =================
    def reset_attendance(self):

        self.attendance_records = {
            name: [False] * self.checkpoints
            for name in self.users
        }

        self.attendance_count = {
            name: 0
            for name in self.users
        }

        self.final_attendance = {
            name: False
            for name in self.users
        }

        self.current_checkpoint = 0

        self.session_start_time = datetime.now()

        self.refresh_table()

    # ================= EXPORT =================
    def export_excel(self):

        wb = Workbook()

        ws = wb.active

        ws.append([
            "Name",
            "C1",
            "C2",
            "C3",
            "C4",
            "C5",
            "Count",
            "Final"
        ])

        for name in self.users:

            row = [name]

            row.extend(
                self.attendance_records[name]
            )

            row.append(
                self.attendance_count[name]
            )

            row.append(
                self.final_attendance[name]
            )

            ws.append(row)

        file = "attendance.xlsx"

        wb.save(file)

        QMessageBox.information(
            self,
            "Done",
            f"Saved as {file}"
        )

    # ================= REGISTER =================
    def register_user(self):

        name, ok = QInputDialog.getText(
            self,
            "Name",
            "Enter name:"
        )

        if not ok or not name:
            return

        cap = cv2.VideoCapture(0)

        ret, frame = cap.read()

        cap.release()

        if not ret:
            return

        rgb = cv2.cvtColor(
            frame,
            cv2.COLOR_BGR2RGB
        )

        enc = face_recognition.face_encodings(rgb)

        if not enc:

            QMessageBox.warning(
                self,
                "Error",
                "No face detected"
            )

            return

        save_user_to_db(
            name,
            enc[0]
        )

        self.users = load_users_from_db()

        self.attendance_records[name] = [False] * self.checkpoints

        self.attendance_count[name] = 0

        self.final_attendance[name] = False

        self.refresh_table()

    # ================= DELETE =================
    def delete_user(self):

        name, ok = QInputDialog.getText(
            self,
            "Delete",
            "Enter name:"
        )

        if not ok:
            return

        delete_user_from_db(name)

        if name in self.users:

            del self.users[name]

            del self.attendance_records[name]

            del self.attendance_count[name]

            del self.final_attendance[name]

        self.refresh_table()

    # ================= CLOSE =================
    def closeEvent(self, e):

        self.running = False

        if self.cap:
            self.cap.release()

        e.accept()


# ================= RUN =================
if __name__ == "__main__":

    app = QApplication(sys.argv)

    win = AttendanceApp()

    win.show()

    sys.exit(app.exec_())