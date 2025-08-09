import cv2
import face_recognition
import os
import numpy as np
import pandas as pd
from datetime import datetime
import tkinter as tk
from tkinter import messagebox, ttk
from PIL import Image, ImageTk
import random
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email import encoders
from reportlab.lib.pagesizes import letter
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image as RLImage
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib import colors
from io import BytesIO
import customtkinter as ctk
import traceback
import sys
from tkinter import filedialog
import shutil
import re

# Set appearance mode and default color theme
ctk.set_appearance_mode("System")  # Modes: "System" (standard), "Dark", "Light"
ctk.set_default_color_theme("blue")  # Themes: "blue" (standard), "green", "dark-blue"

# Paths
path = "students_images"
attendance_file = "attendance.xlsx"
teachers_file = "teachers.csv"
student_subjects_file = "student_subjects.xlsx"
student_emails_file = "student_emails.csv"

# Email configuration
SMTP_SERVER = "smtp.gmail.com"
SMTP_PORT = 587
EMAIL_ADDRESS = "Kharooritaniya@gmail.com"
EMAIL_PASSWORD = "jnao jidm drio pnfc"

# Create necessary directories and files
if not os.path.exists(path):
    os.makedirs(path)

# Initialize Files with proper structure
def initialize_files():
    try:
        # Attendance file
        if not os.path.exists(attendance_file):
            pd.DataFrame(columns=["Name", "RegNumber", "Date", "Status", "Subject"]).to_excel(attendance_file, index=False)
        
        # Teachers file
        if not os.path.exists(teachers_file):
            pd.DataFrame(columns=["username", "password", "subject", "email"]).to_csv(teachers_file, index=False)
        else:
            try:
                teachers_df = pd.read_csv(teachers_file)
                if not all(col in teachers_df.columns for col in ["username", "password", "subject", "email"]):
                    if "email" not in teachers_df.columns:
                        teachers_df["email"] = ""
                    teachers_df.to_csv(teachers_file, index=False)
            except Exception as e:
                print(f"Error reading teachers file: {str(e)}")
                # Create backup of corrupted file
                if os.path.exists(teachers_file):
                    shutil.copy2(teachers_file, f"{teachers_file}.backup")
                pd.DataFrame(columns=["username", "password", "subject", "email"]).to_csv(teachers_file, index=False)
        
        # Student subjects file
        if not os.path.exists(student_subjects_file):
            pd.DataFrame(columns=["Name", "RegNumber", "Subject"]).to_excel(student_subjects_file, index=False)
        
        # Student emails file
        if not os.path.exists(student_emails_file):
            pd.DataFrame(columns=["RegNumber", "Email"]).to_csv(student_emails_file, index=False)
            
    except Exception as e:
        print(f"Error initializing files: {str(e)}")
        messagebox.showerror("Error", f"Failed to initialize files: {str(e)}")

initialize_files()

# Load Registered Students
student_names = []
student_encodings = []
student_reg_numbers = []

for file in os.listdir(path):
    img_path = os.path.join(path, file)
    img = face_recognition.load_image_file(img_path)
    encodings = face_recognition.face_encodings(img)

    if encodings:
        student_encodings.append(encodings[0])
        name, reg_number = os.path.splitext(file)[0].rsplit('_', 1)
        student_names.append(name)
        student_reg_numbers.append(reg_number)

# Initialize student-subject mapping
def setup_student_subjects():
    if os.path.exists(student_subjects_file):
        df = pd.read_excel(student_subjects_file)
        existing_students = df["Name"].tolist()
    else:
        existing_students = []
        df = pd.DataFrame(columns=["Name", "RegNumber", "Subject"])
    
    for name, reg_number in zip(student_names, student_reg_numbers):
        if name not in existing_students:
            if os.path.exists(teachers_file):
                teachers_df = pd.read_csv(teachers_file)
                available_subjects = teachers_df["subject"].unique().tolist()
            else:
                available_subjects = ["General"]
            
            new_row = pd.DataFrame([{"Name": name, "RegNumber": reg_number, "Subject": random.choice(available_subjects)}])
            df = pd.concat([df, new_row], ignore_index=True)
    
    df.to_excel(student_subjects_file, index=False)

setup_student_subjects()

# Email sending functions
def send_email(to_email, subject, body, attachment=None):
    try:
        msg = MIMEMultipart()
        msg['From'] = EMAIL_ADDRESS
        msg['To'] = to_email
        msg['Subject'] = subject
        
        msg.attach(MIMEText(body, 'plain'))
        
        if attachment:
            part = MIMEBase('application', 'octet-stream')
            part.set_payload(attachment.getvalue())
            encoders.encode_base64(part)
            part.add_header('Content-Disposition', f'attachment; filename="Attendance_Report.pdf"')
            msg.attach(part)
        
        with smtplib.SMTP(SMTP_SERVER, SMTP_PORT) as server:
            server.starttls()
            server.login(EMAIL_ADDRESS, EMAIL_PASSWORD)
            server.send_message(msg)
        return True
    except Exception as e:
        print(f"Failed to send email: {str(e)}")
        return False

def get_student_email(reg_number):
    if os.path.exists(student_emails_file):
        df = pd.read_csv(student_emails_file)
        email = df[df["RegNumber"] == reg_number]["Email"].values
        return email[0] if len(email) > 0 else None
    return None

def get_teacher_email(subject):
    if os.path.exists(teachers_file):
        df = pd.read_csv(teachers_file)
        email = df[df["subject"] == subject]["email"].values
        return email[0] if len(email) > 0 else None
    return None

# Teacher Authentication
def authenticate_teacher(username, password):
    if not os.path.exists(teachers_file):
        return None
    
    try:
        teachers_df = pd.read_csv(teachers_file)
        teacher = teachers_df[(teachers_df["username"] == username) & (teachers_df["password"] == password)]
        
        if not teacher.empty:
            return {
                "username": teacher.iloc[0]["username"],
                "password": teacher.iloc[0]["password"],
                "subject": teacher.iloc[0]["subject"],
                "email": teacher.iloc[0]["email"]
            }
        return None
    except Exception as e:
        messagebox.showerror("Error", f"Failed to read teacher data: {str(e)}")
        return None

def is_valid_email(email):
    """Validate email format using regex pattern."""
    pattern = r'^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$'
    return bool(re.match(pattern, email))

def register_teacher(username, password, subject, email):
    if not username or not password or not subject:
        return False
    
    if not is_valid_email(email):
        messagebox.showerror("Error", "Please enter a valid email address!")
        return False
    
    try:
        teachers_df = pd.read_csv(teachers_file) if os.path.exists(teachers_file) else pd.DataFrame(columns=["username", "password", "subject", "email"])
        
        if username in teachers_df["username"].values:
            messagebox.showerror("Error", "Username already exists!")
            return False
        
        if email in teachers_df["email"].values:
            messagebox.showerror("Error", "Email already registered!")
            return False
        
        new_teacher = pd.DataFrame([[username, password, subject, email]], columns=["username", "password", "subject", "email"])
        teachers_df = pd.concat([teachers_df, new_teacher], ignore_index=True)
        teachers_df.to_csv(teachers_file, index=False)
        return True
    except Exception as e:
        messagebox.showerror("Error", f"Failed to register teacher: {str(e)}")
        return False

class AnalyticsDashboard:
    def __init__(self, parent, subject):
        self.parent = parent
        self.subject = subject
        self.window = ctk.CTkToplevel(parent)
        self.window.title(f"{subject} Attendance Analytics")
        self.window.geometry("1000x800")
        
        # Make sure the window stays on top
        self.window.transient(parent)
        self.window.grab_set()
        self.window.lift()
        
        self.create_widgets()
    
    def create_widgets(self):
        # Create a main frame
        main_frame = ctk.CTkFrame(self.window)
        main_frame.pack(fill="both", expand=True, padx=20, pady=20)
        
        # Create notebook
        notebook = ttk.Notebook(main_frame)
        notebook.pack(fill="both", expand=True, padx=10, pady=10)
        
        # Tab 1: Overall Statistics
        stats_frame = ctk.CTkFrame(notebook)
        self.create_stats_tab(stats_frame)
        notebook.add(stats_frame, text="Summary")
        
        # Tab 2: Student Performance
        performance_frame = ctk.CTkFrame(notebook)
        self.create_performance_tab(performance_frame)
        notebook.add(performance_frame, text="Student Performance")
        
        # Tab 3: Date-wise Analysis
        date_frame = ctk.CTkFrame(notebook)
        self.create_date_tab(date_frame)
        notebook.add(date_frame, text="Date Analysis")

        # Tab 4: Attendance Sheet
        attendance_sheet_frame = ctk.CTkFrame(notebook)
        self.create_attendance_sheet_tab(attendance_sheet_frame)
        notebook.add(attendance_sheet_frame, text="Attendance Sheet")
    
    def get_subject_data(self):
        try:
            df = pd.read_excel(attendance_file)
            return df[df["Subject"] == self.subject]
        except Exception as e:
            messagebox.showerror("Error", f"Failed to load attendance data: {str(e)}")
            return pd.DataFrame()
    
    def create_stats_tab(self, frame):
        df = self.get_subject_data()
        
        if df.empty:
            ctk.CTkLabel(frame, text="No attendance data available", font=ctk.CTkFont(size=16)).pack(pady=20)
            return
        
        total_classes = df["Date"].nunique()
        attendance_rate = df[df["Status"] == "Present"].shape[0] / df.shape[0] * 100 if df.shape[0] > 0 else 0
        
        # Create a frame for stats
        stats_frame = ctk.CTkFrame(frame)
        stats_frame.pack(fill="x", padx=20, pady=20)
        
        ctk.CTkLabel(stats_frame, text=f"Subject: {self.subject}", 
                    font=ctk.CTkFont(size=20, weight="bold")).pack(pady=10)
        ctk.CTkLabel(stats_frame, text=f"Total Classes: {total_classes}",
                    font=ctk.CTkFont(size=16)).pack(pady=5)
        ctk.CTkLabel(stats_frame, text=f"Overall Attendance Rate: {attendance_rate:.1f}%",
                    font=ctk.CTkFont(size=16)).pack(pady=5)
        
        # Create monthly attendance chart
        if not df.empty:
            df['Date'] = pd.to_datetime(df['Date'])
            monthly_df = df.groupby([df['Date'].dt.to_period('M')])['Status'].value_counts(normalize=True).unstack()
            
            fig = plt.Figure(figsize=(8, 4), dpi=100)
            ax = fig.add_subplot(111)
            monthly_df["Present"].plot(kind='bar', ax=ax, color='green')
            ax.set_title("Monthly Attendance Rate")
            ax.set_xlabel("Month")
            ax.set_ylabel("Attendance Rate")
            plt.xticks(rotation=45)
            
            # Create a frame for the chart
            chart_frame = ctk.CTkFrame(frame)
            chart_frame.pack(fill="both", expand=True, padx=20, pady=20)
            
            canvas = FigureCanvasTkAgg(fig, chart_frame)
            canvas.draw()
            canvas.get_tk_widget().pack(fill="both", expand=True)
    
    def create_performance_tab(self, frame):
        df = self.get_subject_data()
        if df.empty:
            ctk.CTkLabel(frame, text="No attendance data available", font=ctk.CTkFont(size=16)).pack(pady=20)
            return
            
        try:
            student_df = pd.read_excel(student_subjects_file)
            
            total_classes = df['Date'].nunique()
            performance_df = df.groupby('Name')['Status'].apply(
                lambda x: (x == 'Present').sum() / total_classes * 100
            ).reset_index()
            performance_df.columns = ['Name', 'Attendance %']
            performance_df['Attendance %'] = performance_df['Attendance %'].round(1)
            
            performance_df = performance_df.merge(student_df[['Name', 'RegNumber']], on='Name')
            performance_df = performance_df.sort_values('Attendance %')
            
            # Create a frame for the chart
            chart_frame = ctk.CTkFrame(frame)
            chart_frame.pack(fill="both", expand=True, padx=20, pady=20)
            
            fig = plt.Figure(figsize=(10, 8), dpi=100)
            ax = fig.add_subplot(111)
            
            y_pos = range(len(performance_df))
            bars = ax.barh(y_pos, performance_df['Attendance %'], color='skyblue')
            ax.set_yticks(y_pos)
            ax.set_yticklabels(
                [f"{row['Name']} ({row['RegNumber']})" for _, row in performance_df.iterrows()]
            )
            ax.set_xlabel('Attendance Percentage')
            ax.set_title('Student Attendance Performance')
            
            for i, bar in enumerate(bars):
                width = bar.get_width()
                ax.text(width + 1, i, f'{width}%', va='center')
            
            canvas = FigureCanvasTkAgg(fig, chart_frame)
            canvas.draw()
            canvas.get_tk_widget().pack(fill='both', expand=True)
            
        except Exception as e:
            messagebox.showerror("Error", f"Failed to create performance chart: {str(e)}")
    
    def create_date_tab(self, frame):
        df = self.get_subject_data()
        if df.empty:
            ctk.CTkLabel(frame, text="No attendance data available", font=ctk.CTkFont(size=16)).pack(pady=20)
            return
            
        try:
            df['Date'] = pd.to_datetime(df['Date'])
            date_stats = df.groupby("Date")["Status"].value_counts().unstack()
            date_stats = date_stats.fillna(0)
            
            # Create a frame for the chart
            chart_frame = ctk.CTkFrame(frame)
            chart_frame.pack(fill="both", expand=True, padx=20, pady=20)
            
            fig = plt.Figure(figsize=(10, 6), dpi=100)
            ax = fig.add_subplot(111)
            date_stats.plot(kind='line', ax=ax, marker='o')
            ax.set_title("Daily Attendance")
            ax.set_xlabel("Date")
            ax.set_ylabel("Number of Students")
            ax.legend(["Absent", "Present"])
            plt.xticks(rotation=45)
            
            canvas = FigureCanvasTkAgg(fig, chart_frame)
            canvas.draw()
            canvas.get_tk_widget().pack(fill="both", expand=True)
            
        except Exception as e:
            messagebox.showerror("Error", f"Failed to create date analysis chart: {str(e)}")

    def create_attendance_sheet_tab(self, frame):
        # Filters
        filter_frame = ctk.CTkFrame(frame)
        filter_frame.pack(fill="x", padx=10, pady=10)

        ctk.CTkLabel(filter_frame, text="Filter by Date (YYYY-MM-DD):", font=ctk.CTkFont(size=14)).pack(side="left", padx=(0,10))
        self.date_filter_entry = ctk.CTkEntry(filter_frame, width=150)
        self.date_filter_entry.pack(side="left")

        filter_button = ctk.CTkButton(filter_frame, text="Apply Filter", command=self.filter_attendance_sheet)
        filter_button.pack(side="left", padx=10)

        refresh_button = ctk.CTkButton(filter_frame, text="Reset Filter", command=self.reset_attendance_sheet)
        refresh_button.pack(side="left", padx=10)

        # Treeview for attendance data
        columns = ("Name", "RegNumber", "Date", "Status")
        self.attendance_tree = ttk.Treeview(frame, columns=columns, show='headings')
        for col in columns:
            self.attendance_tree.heading(col, text=col)
            self.attendance_tree.column(col, anchor="center", width=100)
        self.attendance_tree.pack(fill="both", expand=True, padx=10, pady=10)

        # Initial load
        self.load_attendance_sheet()

    def load_attendance_sheet(self):
        try:
            df = self.get_subject_data()
            self.display_attendance_data(df)
        except Exception as e:
            messagebox.showerror("Load Error", f"Failed to load attendance sheet:\n{e}")

    def display_attendance_data(self, df):
        for item in self.attendance_tree.get_children():
            self.attendance_tree.delete(item)
        if df.empty:
            return

        for _, row in df.iterrows():
            self.attendance_tree.insert('', 'end', values=(row['Name'], row['RegNumber'], str(row['Date']), row['Status']))

    def filter_attendance_sheet(self):
        date_text = self.date_filter_entry.get().strip()
        if not date_text:
            messagebox.showinfo("Input Required", "Please enter a date to filter.")
            return
        try:
            target_date = pd.to_datetime(date_text).date()
        except:
            messagebox.showerror("Invalid Date", "Please enter a valid date in YYYY-MM-DD format.")
            return

        try:
            df = self.get_subject_data()
            df['Date'] = pd.to_datetime(df['Date']).dt.date
            filtered_df = df[df['Date'] == target_date]
            self.display_attendance_data(filtered_df)
        except Exception as e:
            messagebox.showerror("Filter Error", f"Failed to filter attendance sheet:\n{e}")

    def reset_attendance_sheet(self):
        self.date_filter_entry.delete(0, 'end')
        self.load_attendance_sheet()

def load_student_data():
    global student_names, student_encodings, student_reg_numbers
    student_names = []
    student_encodings = []
    student_reg_numbers = []

    for file in os.listdir(path):
        img_path = os.path.join(path, file)
        img = face_recognition.load_image_file(img_path)
        encodings = face_recognition.face_encodings(img)

        if encodings:
            student_encodings.append(encodings[0])
            name, reg_number = os.path.splitext(file)[0].rsplit('_', 1)
            student_names.append(name)
            student_reg_numbers.append(reg_number)

class AttendanceSystem:
    def __init__(self, root, teacher_info):
        self.root = root
        self.teacher_info = teacher_info
        self.subject = teacher_info["subject"]
        self.root.title(f"📸 Smart Attendance System - {self.subject}")
        self.root.geometry("1000x900")
        
        # Create main frame with padding
        self.main_frame = ctk.CTkFrame(self.root)
        self.main_frame.pack(fill="both", expand=True, padx=20, pady=20)
        
        # Load student data
        load_student_data()
        
        self.create_widgets()
        
    def create_widgets(self):
        # Header
        header_frame = ctk.CTkFrame(self.main_frame)
        header_frame.pack(fill="x", padx=10, pady=10)
        
        title_label = ctk.CTkLabel(
            header_frame,
            text=f"📸 {self.subject} Attendance System",
            font=ctk.CTkFont(size=24, weight="bold")
        )
        title_label.pack(pady=10)
        
        # Camera section
        camera_frame = ctk.CTkFrame(self.main_frame)
        camera_frame.pack(fill="x", padx=10, pady=10)
        
        self.photo_label = ctk.CTkLabel(
            camera_frame,
            text="📷 No Image",
            width=200,
            height=200,
            fg_color="gray20",
            corner_radius=10
        )
        self.photo_label.pack(pady=10)
        
        capture_button = ctk.CTkButton(
            camera_frame,
            text="Open Camera & Capture",
            command=self.open_camera,
            width=200,
            height=40,
            corner_radius=8
        )
        capture_button.pack(pady=10)
        
        # Registration section
        reg_frame = ctk.CTkFrame(self.main_frame)
        reg_frame.pack(fill="x", padx=10, pady=10)
        
        # Student details
        details_frame = ctk.CTkFrame(reg_frame)
        details_frame.pack(fill="x", padx=10, pady=10)
        
        # Name
        name_label = ctk.CTkLabel(details_frame, text="Student Name:")
        name_label.pack(pady=5)
        self.name_entry = ctk.CTkEntry(details_frame, width=300, height=35)
        self.name_entry.pack(pady=5)
        
        # Registration Number
        reg_label = ctk.CTkLabel(details_frame, text="Registration Number:")
        reg_label.pack(pady=5)
        self.reg_entry = ctk.CTkEntry(details_frame, width=300, height=35)
        self.reg_entry.pack(pady=5)
        
        # Email
        email_label = ctk.CTkLabel(details_frame, text="Student Email:")
        email_label.pack(pady=5)
        self.email_entry = ctk.CTkEntry(details_frame, width=300, height=35)
        self.email_entry.pack(pady=5)
        
        # Buttons
        button_frame = ctk.CTkFrame(reg_frame)
        button_frame.pack(fill="x", padx=10, pady=10)
        
        register_button = ctk.CTkButton(
            button_frame,
            text="Register Student",
            command=self.register_student,
            width=200,
            height=40,
            corner_radius=8
        )
        register_button.pack(side="left", padx=5, pady=10)
        
        attendance_button = ctk.CTkButton(
            button_frame,
            text="Take Attendance",
            command=self.take_attendance,
            width=200,
            height=40,
            corner_radius=8
        )
        attendance_button.pack(side="left", padx=5, pady=10)
        
        analytics_button = ctk.CTkButton(
            button_frame,
            text=f"View {self.subject} Analytics",
            command=self.show_analytics,
            width=200,
            height=40,
            corner_radius=8
        )
        analytics_button.pack(side="left", padx=5, pady=10)
        
        # Attendance display
        display_frame = ctk.CTkFrame(self.main_frame)
        display_frame.pack(fill="both", expand=True, padx=10, pady=10)
        
        self.text_box = ctk.CTkTextbox(
            display_frame,
            width=700,
            height=200,
            corner_radius=8
        )
        self.text_box.pack(pady=10, padx=10, fill="both", expand=True)
        
        # Logout button
        logout_button = ctk.CTkButton(
            self.main_frame,
            text="Logout",
            command=self.logout,
            width=200,
            height=40,
            corner_radius=8,
            fg_color="red",
            hover_color="darkred"
        )
        logout_button.pack(pady=10)
        
        # Show initial attendance
        self.show_attendance()
    
    def open_camera(self):
        try:
            cap = cv2.VideoCapture(0)
            if not cap.isOpened():
                messagebox.showerror("Error", "Cannot access webcam!")
                return

            while True:
                ret, frame = cap.read()
                if not ret:
                    messagebox.showerror("Error", "Failed to capture frame!")
                    break

                cv2.imshow("Webcam Preview - Press 'C' to Capture", frame)
                key = cv2.waitKey(1)
                if key == ord('c'):  # Press 'C' to capture
                    cv2.imwrite("temp_capture.jpg", frame)
                    break
                elif key == ord('q'):  # Press 'Q' to quit
                    break

            cap.release()
            cv2.destroyAllWindows()

            if os.path.exists("temp_capture.jpg"):
                # Display Captured Image
                img = Image.open("temp_capture.jpg")
                img = img.resize((200, 200))
                img = ImageTk.PhotoImage(img)
                self.photo_label.configure(image=img)
                self.photo_label.image = img
        except Exception as e:
            messagebox.showerror("Error", f"Camera error: {str(e)}")
    
    def register_student(self):
        try:
            name = self.name_entry.get().strip()
            reg_number = self.reg_entry.get().strip()
            email = self.email_entry.get().strip()
            
            if not all([name, reg_number, email]):
                messagebox.showerror("Error", "Please fill all fields!")
                return
            
            if not is_valid_email(email):
                messagebox.showerror("Error", "Please enter a valid email address!")
                return
            
            if not reg_number.isalnum():
                messagebox.showerror("Error", "Registration number must be alphanumeric!")
                return
            
            if not os.path.exists("temp_capture.jpg"):
                messagebox.showerror("Error", "Please capture an image first!")
                return
            
            # Check if registration number already exists
            student_df = pd.read_excel(student_subjects_file)
            if reg_number in student_df["RegNumber"].values:
                messagebox.showerror("Error", "Registration number already exists!")
                return
            
            # Check if email already exists
            if os.path.exists(student_emails_file):
                emails_df = pd.read_csv(student_emails_file)
                if email in emails_df["Email"].values:
                    messagebox.showerror("Error", "Email already registered!")
                    return
            
            # Save image
            img_path = os.path.join(path, f"{name}_{reg_number}.jpg")
            shutil.copy2("temp_capture.jpg", img_path)
            os.remove("temp_capture.jpg")
            
            # Verify face detection
            img = face_recognition.load_image_file(img_path)
            encodings = face_recognition.face_encodings(img)
            
            if encodings:
                student_encodings.append(encodings[0])
                student_names.append(name)
                student_reg_numbers.append(reg_number)
                
                # Update student subjects
                new_row = pd.DataFrame([{"Name": name, "RegNumber": reg_number, "Subject": self.subject}])
                student_df = pd.concat([student_df, new_row], ignore_index=True)
                student_df.to_excel(student_subjects_file, index=False)
                
                # Update student emails
                if os.path.exists(student_emails_file):
                    emails_df = pd.read_csv(student_emails_file)
                else:
                    emails_df = pd.DataFrame(columns=["RegNumber", "Email"])
                
                new_email_row = pd.DataFrame([{"RegNumber": reg_number, "Email": email}])
                emails_df = pd.concat([emails_df, new_email_row], ignore_index=True)
                emails_df.to_csv(student_emails_file, index=False)
                
                messagebox.showinfo("Success", f"Student registered successfully!\nName: {name}\nReg: {reg_number}\nEmail: {email}")
                
                # Clear entries
                self.name_entry.delete(0, "end")
                self.reg_entry.delete(0, "end")
                self.email_entry.delete(0, "end")
                self.photo_label.configure(image=None)
                self.photo_label.configure(text="📷 No Image")
            else:
                messagebox.showerror("Error", "No face detected in the image. Please try again.")
                os.remove(img_path)
        except Exception as e:
            messagebox.showerror("Error", f"Registration failed: {str(e)}")
    
    def take_attendance(self):
        try:
            if not student_encodings:
                messagebox.showerror("Error", "No registered students found!")
                return
                
            cap = cv2.VideoCapture(0)
            if not cap.isOpened():
                messagebox.showerror("Error", "Cannot access webcam!")
                return
                
            ret, frame = cap.read()
            cap.release()
            
            if not ret:
                messagebox.showerror("Error", "Failed to capture image!")
                return
            
            rgb_frame = cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)
            face_locations = face_recognition.face_locations(rgb_frame)
            face_encodings = face_recognition.face_encodings(rgb_frame, face_locations)
            
            if not face_encodings:
                messagebox.showerror("Error", "No faces detected in the image!")
                return
            
            df = pd.read_excel(attendance_file)
            today_date = datetime.now().strftime("%Y-%m-%d")
            subject_students = self.get_subject_students()
            
            attendance_dict = {row['Name']: {"RegNumber": row['RegNumber'], "Status": "Absent"} 
                             for _, row in subject_students.iterrows()}
            
            for face_encoding in face_encodings:
                matches = face_recognition.compare_faces(student_encodings, face_encoding)
                face_distances = face_recognition.face_distance(student_encodings, face_encoding)
                
                if True in matches:
                    best_match_index = np.argmin(face_distances)
                    name = student_names[best_match_index]
                    if name in attendance_dict:
                        attendance_dict[name]["Status"] = "Present"
            
            attendance_list = []
            
            for name, data in attendance_dict.items():
                if not ((df["Name"] == name) & (df["Date"] == today_date) & (df["Subject"] == self.subject)).any():
                    new_row = pd.DataFrame([{
                        "Name": name,
                        "RegNumber": data["RegNumber"],
                        "Date": today_date,
                        "Status": data["Status"],
                        "Subject": self.subject
                    }])
                    df = pd.concat([df, new_row], ignore_index=True)
                    attendance_list.append((name, data["RegNumber"], data["Status"]))
            
            df.to_excel(attendance_file, index=False)
            
            # Generate and send reports
            attendance_stats = df[df["Subject"] == self.subject].groupby(['Name', 'RegNumber'])['Status'].apply(
                lambda x: (x == 'Present').sum() / x.count() * 100
            ).reset_index()
            attendance_stats.columns = ['Name', 'RegNumber', 'Attendance %']
            attendance_stats['Attendance %'] = attendance_stats['Attendance %'].round(1)
            
            pdf_buffer = self.generate_pdf_report(attendance_list, attendance_stats, today_date)
            self.send_attendance_emails(attendance_list, attendance_stats, today_date, pdf_buffer)
            
            # Show success message
            present_count = sum(1 for _, _, status in attendance_list if status == 'Present')
            absent_count = len(attendance_list) - present_count
            message = f"Attendance taken successfully for {self.subject}!\n\n"
            message += f"Present: {present_count}\n"
            message += f"Absent: {absent_count}\n"
            message += f"Total: {len(attendance_list)}"
            messagebox.showinfo("Success", message)
            
            # Update display
            self.show_attendance()
            
        except Exception as e:
            messagebox.showerror("Error", f"Failed to take attendance: {str(e)}")
    
    def show_attendance(self):
        try:
            if not os.path.exists(attendance_file):
                self.text_box.delete("1.0", "end")
                self.text_box.insert("1.0", "No attendance records found.")
                return
                
            df = pd.read_excel(attendance_file)
            df = df[df["Subject"] == self.subject]
            
            if df.empty:
                self.text_box.delete("1.0", "end")
                self.text_box.insert("1.0", "No attendance records found for this subject.")
                return
            
            # Get today's attendance
            today_date = datetime.now().strftime("%Y-%m-%d")
            today_attendance = df[df['Date'] == today_date]
            
            display_text = "📊 Today's Attendance Report:\n\n"
            if not today_attendance.empty:
                present_count = len(today_attendance[today_attendance['Status'] == 'Present'])
                absent_count = len(today_attendance[today_attendance['Status'] == 'Absent'])
                display_text += f"📅 Date: {today_date}\n"
                display_text += f"✅ Present: {present_count}\n"
                display_text += f"❌ Absent: {absent_count}\n"
                display_text += f"📝 Total: {len(today_attendance)}\n\n"
            
            # Calculate overall attendance statistics
            total_classes = df['Date'].nunique()
            attendance_stats = df.groupby(['Name', 'RegNumber'])['Status'].apply(
                lambda x: (x == 'Present').sum() / total_classes * 100
            ).reset_index()
            attendance_stats.columns = ['Name', 'RegNumber', 'Attendance %']
            attendance_stats['Attendance %'] = attendance_stats['Attendance %'].round(1)
            
            display_text += "👥 Student Attendance Records:\n\n"
            for _, row in attendance_stats.iterrows():
                student_records = df[(df['Name'] == row['Name']) & (df['RegNumber'] == row['RegNumber'])]
                display_text += f"👤 {row['Name']} ({row['RegNumber']}) - Attendance: {row['Attendance %']}%\n"
                display_text += "📅 Recent Records:\n"
                recent_records = student_records.sort_values('Date', ascending=False).head(5)
                display_text += recent_records[['Date', 'Status']].to_string(index=False) + "\n\n"
            
            self.text_box.delete("1.0", "end")
            self.text_box.insert("1.0", display_text)
            
        except Exception as e:
            messagebox.showerror("Error", f"Failed to display attendance: {str(e)}")
            self.text_box.delete("1.0", "end")
            self.text_box.insert("1.0", "Error loading attendance records.")
    
    def show_analytics(self):
        try:
            AnalyticsDashboard(self.root, self.subject)
        except Exception as e:
            messagebox.showerror("Error", f"Failed to show analytics: {str(e)}")
    
    def get_subject_students(self):
        try:
            df = pd.read_excel(student_subjects_file)
            return df[df["Subject"] == self.subject]
        except Exception as e:
            messagebox.showerror("Error", f"Failed to get subject students: {str(e)}")
            return pd.DataFrame()
    
    def generate_pdf_report(self, attendance_list, attendance_stats, date):
        try:
            buffer = BytesIO()
            doc = SimpleDocTemplate(buffer, pagesize=letter)
            styles = getSampleStyleSheet()
            elements = []
            
            # Title
            title = Paragraph(f"Attendance Report - {self.subject}", styles['Title'])
            elements.append(title)
            elements.append(Spacer(1, 20))
            
            # Date
            date_text = Paragraph(f"Date: {date}", styles['Normal'])
            elements.append(date_text)
            elements.append(Spacer(1, 20))
            
            # Today's Attendance
            elements.append(Paragraph("Today's Attendance:", styles['Heading2']))
            data = [['Name', 'Registration Number', 'Status']]
            for name, reg_number, status in attendance_list:
                data.append([name, reg_number, status])
            
            table = Table(data)
            table.setStyle(TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), colors.grey),
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
                ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
                ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                ('FONTSIZE', (0, 0), (-1, 0), 14),
                ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
                ('BACKGROUND', (0, 1), (-1, -1), colors.beige),
                ('TEXTCOLOR', (0, 1), (-1, -1), colors.black),
                ('FONTNAME', (0, 1), (-1, -1), 'Helvetica'),
                ('FONTSIZE', (0, 1), (-1, -1), 12),
                ('GRID', (0, 0), (-1, -1), 1, colors.black)
            ]))
            elements.append(table)
            elements.append(Spacer(1, 20))
            
            # Overall Statistics
            elements.append(Paragraph("Overall Attendance Statistics:", styles['Heading2']))
            data = [['Name', 'Registration Number', 'Attendance %']]
            for _, row in attendance_stats.iterrows():
                data.append([row['Name'], row['RegNumber'], f"{row['Attendance %']}%"])
            
            table = Table(data)
            table.setStyle(TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), colors.grey),
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
                ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
                ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                 ('FONTSIZE', (0, 0), (-1, 0), 14),
                ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
                ('BACKGROUND', (0, 1), (-1, -1), colors.beige),
                ('TEXTCOLOR', (0, 1), (-1, -1), colors.black),
                ('FONTNAME', (0, 1), (-1, -1), 'Helvetica'),
                ('FONTSIZE', (0, 1), (-1, -1), 12),
                ('GRID', (0, 0), (-1, -1), 1, colors.black)
            ]))
            elements.append(table)
            
            doc.build(elements)
            buffer.seek(0)
            return buffer
        except Exception as e:
            messagebox.showerror("Error", f"Failed to generate PDF report: {str(e)}")
            return None
    
    def send_attendance_emails(self, attendance_list, attendance_stats, date, pdf_buffer):
        try:
            # Send to teacher
            teacher_email = get_teacher_email(self.subject)
            if teacher_email:
                subject = f"Attendance Report - {self.subject} - {date}"
                body = f"Please find attached the attendance report for {self.subject} on {date}.\n\n"
                body += "Today's Attendance Summary:\n"
                present_count = sum(1 for _, _, status in attendance_list if status == 'Present')
                absent_count = len(attendance_list) - present_count
                body += f"Present: {present_count}\n"
                body += f"Absent: {absent_count}\n"
                body += f"Total: {len(attendance_list)}\n\n"
                body += "Overall attendance statistics are included in the attached PDF."
                
                send_email(teacher_email, subject, body, pdf_buffer)
            
            # Send to students
            for name, reg_number, status in attendance_list:
                student_email = get_student_email(reg_number)
                if student_email:
                    subject = f"Your Attendance Status - {self.subject} - {date}"
                    body = f"Dear {name},\n\n"
                    body += f"Your attendance status for {self.subject} on {date} is: {status}\n\n"
                    body += "Your overall attendance statistics are included in the attached PDF."
                    
                    send_email(student_email, subject, body, pdf_buffer)
        except Exception as e:
            messagebox.showerror("Error", f"Failed to send attendance emails: {str(e)}")
    
    def logout(self):
        try:
            self.root.destroy()
            root = ctk.CTk()
            LoginWindow(root)
            root.mainloop()
        except Exception as e:
            messagebox.showerror("Error", f"Logout failed: {str(e)}")
            sys.exit(1)

class LoginWindow:
    def __init__(self, root):
        self.root = root
        self.root.title("Teacher Login")
        self.root.geometry("500x600")
        
        # Create main frame with padding
        self.main_frame = ctk.CTkFrame(self.root)
        self.main_frame.pack(fill="both", expand=True, padx=20, pady=20)
        
        self.create_widgets()
    
    def create_widgets(self):
        # Header
        header_frame = ctk.CTkFrame(self.main_frame)
        header_frame.pack(fill="x", padx=10, pady=20)
        
        title_label = ctk.CTkLabel(
            header_frame,
            text="Teacher Login",
            font=ctk.CTkFont(size=24, weight="bold")
        )
        title_label.pack(pady=10)
        
        # Login form
        form_frame = ctk.CTkFrame(self.main_frame)
        form_frame.pack(fill="x", padx=10, pady=10)
        
        # Username
        username_label = ctk.CTkLabel(form_frame, text="Username:")
        username_label.pack(pady=5)
        self.username_entry = ctk.CTkEntry(form_frame, width=300, height=35)
        self.username_entry.pack(pady=5)
        
        # Password
        password_label = ctk.CTkLabel(form_frame, text="Password:")
        password_label.pack(pady=5)
        self.password_entry = ctk.CTkEntry(form_frame, width=300, height=35, show="*")
        self.password_entry.pack(pady=5)
        
        # Buttons
        button_frame = ctk.CTkFrame(self.main_frame)
        button_frame.pack(fill="x", padx=10, pady=20)
        
        login_button = ctk.CTkButton(
            button_frame,
            text="Login",
            command=self.login,
            width=200,
            height=40,
            corner_radius=8
        )
        login_button.pack(pady=10)
        
        register_button = ctk.CTkButton(
            button_frame,
            text="Register New Teacher",
            command=self.show_register,
            width=200,
            height=40,
            corner_radius=8
        )
        register_button.pack(pady=10)
    
    def login(self):
        username = self.username_entry.get().strip()
        password = self.password_entry.get().strip()
        
        if not username or not password:
            messagebox.showerror("Error", "Please enter both username and password")
            return
        
        teacher_info = authenticate_teacher(username, password)
        if teacher_info and "subject" in teacher_info:
            self.root.destroy()
            main_window = ctk.CTk()
            AttendanceSystem(main_window, teacher_info)
            main_window.mainloop()
        else:
            messagebox.showerror("Error", "Invalid credentials or missing subject information")
    
    def show_register(self):
        # Get the current window position
        x = self.root.winfo_x()
        y = self.root.winfo_y()
        
        # Hide the login window
        self.root.withdraw()
        
        # Create registration window with same position and size
        register_window = ctk.CTkToplevel()
        register_window.title("Teacher Registration")
        register_window.geometry(f"450x650+{x}+{y}")  # Reduced size to 450x650
        
        # Make sure the window stays on top
        register_window.grab_set()  # Make it modal
        
        # Create main frame with padding
        main_frame = ctk.CTkFrame(register_window)
        main_frame.pack(fill="both", expand=True, padx=15, pady=15)
        
        # Header
        header_frame = ctk.CTkFrame(main_frame)
        header_frame.pack(fill="x", padx=5, pady=5)
        
        title_label = ctk.CTkLabel(
            header_frame,
            text="Register New Teacher",
            font=ctk.CTkFont(size=20, weight="bold")  # Reduced font size
        )
        title_label.pack(pady=5)
        
        # Registration form
        form_frame = ctk.CTkFrame(main_frame)
        form_frame.pack(fill="x", padx=5, pady=5)
        
        # Username
        username_label = ctk.CTkLabel(form_frame, text="Username:", font=ctk.CTkFont(size=12))
        username_label.pack(pady=2)
        username_entry = ctk.CTkEntry(form_frame, width=250, height=30)
        username_entry.pack(pady=2)
        
        # Password
        password_label = ctk.CTkLabel(form_frame, text="Password:", font=ctk.CTkFont(size=12))
        password_label.pack(pady=2)
        password_entry = ctk.CTkEntry(form_frame, width=250, height=30, show="*")
        password_entry.pack(pady=2)
        
        # Subject
        subject_label = ctk.CTkLabel(form_frame, text="Subject:", font=ctk.CTkFont(size=12))
        subject_label.pack(pady=2)
        subject_entry = ctk.CTkEntry(form_frame, width=250, height=30)
        subject_entry.pack(pady=2)
        
        # Email
        email_label = ctk.CTkLabel(form_frame, text="Email:", font=ctk.CTkFont(size=12))
        email_label.pack(pady=2)
        email_entry = ctk.CTkEntry(form_frame, width=250, height=30)
        email_entry.pack(pady=2)
        
        # Add email format hint
        email_hint = ctk.CTkLabel(
            form_frame,
            text="Email must be in format: example@domain.com",
            font=ctk.CTkFont(size=10),
            text_color="gray"
        )
        email_hint.pack(pady=2)
        
        def register():
            username = username_entry.get().strip()
            password = password_entry.get().strip()
            subject = subject_entry.get().strip()
            email = email_entry.get().strip()
            
            if not all([username, password, subject, email]):
                messagebox.showerror("Error", "Please fill all fields")
                return
            
            if not is_valid_email(email):
                messagebox.showerror("Error", "Please enter a valid email address!")
                return
            
            if register_teacher(username, password, subject, email):
                messagebox.showinfo("Success", "Teacher registered successfully!")
                register_window.destroy()
                self.root.deiconify()  # Show login window again
            else:
                messagebox.showerror("Error", "Registration failed. Please check your details.")
        
        # Create a frame for buttons at the bottom
        button_frame = ctk.CTkFrame(main_frame)
        button_frame.pack(side="bottom", fill="x", padx=5, pady=10)
        
        # Register button
        register_button = ctk.CTkButton(
            button_frame,
            text="Register",
            command=register,
            width=180,
            height=35,
            corner_radius=8,
            font=ctk.CTkFont(size=12)
        )
        register_button.pack(pady=5)

        # Back to Login button
        back_button = ctk.CTkButton(
            button_frame,
            text="Back to Login",
            command=lambda: [register_window.destroy(), self.root.deiconify()],
            width=180,
            height=35,
            corner_radius=8,
            fg_color="gray",
            hover_color="darkgray",
            font=ctk.CTkFont(size=12)
        )
        back_button.pack(pady=5)

if __name__ == "__main__":
    root = ctk.CTk()
    LoginWindow(root)
    root.mainloop()