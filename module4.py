import cv2
import mediapipe as mp
import numpy as np
from collections import deque
import time
from datetime import datetime, timedelta
import tkinter as tk
from tkinter import messagebox
import threading
import winsound
import sys
import json
import csv
import os
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
import seaborn as sns
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

class AutoDriverShiftManager:
    """
    Automatically determines the current shift based on real-time clock
    and assigns the corresponding driver details.

    Shift Rules (real-time trigger):
        Day   shift  →  06:00 – 14:00  →  Driver One   (Badge: DRV-001)
        Mid   shift  →  14:00 – 22:00  →  Driver Two   (Badge: DRV-002)
        Night shift  →  22:00 – 06:00  →  Driver Three (Badge: DRV-003)
    """

    SHIFT_TABLE = [
        (6,  14, "Day",   "Driver One",   "DRV-001"),
        (14, 22, "Mid",   "Driver Two",   "DRV-002"),
        (22,  6, "Night", "Driver Three", "DRV-003"),   
    ]

    def __init__(self):
        self.driver_name = ""
        self.badge_id    = ""
        self.shift_type  = ""
        self.shift_start_time = None
        self.shift_end_time   = None
        self.setup_complete   = False
        self._resolve()

    def _resolve(self):
        """Called once at startup – reads system clock and fills all fields."""
        hour = datetime.now().hour

        for start, end, shift, name, badge in self.SHIFT_TABLE:
            if self._hour_in_range(hour, start, end):
                self.shift_type  = shift
                self.driver_name = name
                self.badge_id    = badge
                self.shift_start_time = datetime.strptime(f"{start:02d}:00", "%H:%M").time()
                self.shift_end_time   = datetime.strptime(f"{end:02d}:00", "%H:%M").time()
                self.setup_complete   = True
                break

        if not self.setup_complete:
            self.shift_type       = "Day"
            self.driver_name      = "Driver One"
            self.badge_id         = "DRV-001"
            self.shift_start_time = datetime.strptime("06:00", "%H:%M").time()
            self.shift_end_time   = datetime.strptime("14:00", "%H:%M").time()
            self.setup_complete   = True

        print("\n" + "=" * 70)
        print("🚗 AUTO DRIVER / SHIFT ASSIGNMENT")
        print("=" * 70)
        print(f"  ⏰ Current Time   : {datetime.now().strftime('%H:%M:%S')}")
        print(f"  📋 Shift          : {self.shift_type}")
        print(f"  👤 Driver         : {self.driver_name}")
        print(f"  🆔 Badge ID       : {self.badge_id}")
        print("=" * 70 + "\n")

    @staticmethod
    def _hour_in_range(hour, start, end):
        if start < end:
            return start <= hour < end
        return hour >= start or hour < end



class ExcelDataSheetLogger:
    SHEET_NAME  = "Data"

    HEADERS = [
        "Timestamp", "Date", "Driver Name", "Badge ID", "Shift",
        "Fatigue Level", "Fatigue State", "DFRI Score", "PERCLOS (%)",
        "EAR", "MAR", "Blink Rate (30s)", "Total Blinks",
        "Yawn Freq (2min)", "Total Yawns", "Micro-Sleep Count",
        "Total Micro-Sleeps", "Head Pitch", "Head Yaw",
        "Alert Level", "Break Urgency", "Shift Duration (hrs)",
        "Lighting Condition", "Combined Risk"
    ]

    _hdr_font   = Font(name="Arial", size=10, bold=True, color="FFFFFF")
    _hdr_fill   = PatternFill("solid", fgColor="1E3A5F")
    _hdr_align  = Alignment(horizontal="center", vertical="center", wrap_text=True)
    _cell_font  = Font(name="Arial", size=9)
    _thin_border = Border(
        left=Side(style="thin", color="C0C0C0"),
        right=Side(style="thin", color="C0C0C0"),
        top=Side(style="thin", color="C0C0C0"),
        bottom=Side(style="thin", color="C0C0C0"),
    )

    def __init__(self, driver_name, badge_id, shift_type, session_dir=None):
        self.driver_name = driver_name
        self.badge_id    = badge_id
        self.shift_type  = shift_type
        if session_dir:
            self.EXCEL_PATH = os.path.join(session_dir, "fatigue_data.xlsx")
        else:
            self.EXCEL_PATH = "fatigue_data.xlsx"
        self._ensure_workbook()
        print(f"📊 Excel Logger ready → {self.EXCEL_PATH} / sheet '{self.SHEET_NAME}'")

    def _ensure_workbook(self):
        """Create workbook + header row if the file or sheet doesn't exist yet."""
        if os.path.exists(self.EXCEL_PATH):
            try:
                wb = load_workbook(self.EXCEL_PATH)
                if self.SHEET_NAME in wb.sheetnames:
                    wb.close()
                    return          
                ws = wb.create_sheet(self.SHEET_NAME)
            except Exception:
                wb = Workbook()
                ws = wb.active
                ws.title = self.SHEET_NAME
        else:
            wb = Workbook()
            ws = wb.active
            ws.title = self.SHEET_NAME

        for col_idx, header in enumerate(self.HEADERS, start=1):
            cell = ws.cell(row=1, column=col_idx, value=header)
            cell.font   = self._hdr_font
            cell.fill   = self._hdr_fill
            cell.alignment = self._hdr_align
            cell.border = self._thin_border

        col_widths = [20, 12, 16, 12, 10, 13, 28, 11, 12,
                      8,  8,  14, 13, 15, 12, 17, 18, 11, 10,
                      11, 14, 18, 18, 13]
        for i, w in enumerate(col_widths, start=1):
            ws.column_dimensions[chr(64 + i) if i <= 26 else "A"].width = w

        wb.save(self.EXCEL_PATH)
        wb.close()

    def log_row(self, metrics_dict):
        
        try:
            wb = load_workbook(self.EXCEL_PATH)
            ws = wb[self.SHEET_NAME]
            next_row = ws.max_row + 1

            now = datetime.now()

            row_values = [
                now.strftime("%H:%M:%S"),                                       # Timestamp
                now.strftime("%Y-%m-%d"),                                       # Date
                self.driver_name,                                               # Driver Name
                self.badge_id,                                                  # Badge ID
                self.shift_type,                                                # Shift
                _safe(metrics_dict.get("fatigue_level", 0)),                    # Fatigue Level
                str(metrics_dict.get("fatigue_state", "")),                     # Fatigue State
                _safe(metrics_dict.get("dfri_score", 0)),                       # DFRI Score
                _safe(metrics_dict.get("perclos", 0)),                          # PERCLOS
                _safe(metrics_dict.get("ear", 0)),                              # EAR
                _safe(metrics_dict.get("mar", 0)),                              # MAR
                _safe(metrics_dict.get("blink_rate", 0)),                       # Blink Rate
                _safe(metrics_dict.get("total_blinks", 0)),                     # Total Blinks
                _safe(metrics_dict.get("yawn_frequency", 0)),                   # Yawn Freq
                _safe(metrics_dict.get("total_yawns", 0)),                      # Total Yawns
                _safe(metrics_dict.get("micro_sleep_count", 0)),                # Micro-Sleep Count
                _safe(metrics_dict.get("total_micro_sleeps", 0)),               # Total Micro-Sleeps
                _safe(metrics_dict.get("head_pitch", 0)),                       # Head Pitch
                _safe(metrics_dict.get("head_yaw", 0)),                         # Head Yaw
                _safe(metrics_dict.get("alert_level", 0)),                      # Alert Level
                str(metrics_dict.get("break_urgency", "None")),                 # Break Urgency
                _safe(metrics_dict.get("shift_duration_hours", 0)),             # Shift Duration
                str(metrics_dict.get("lighting_condition", "")),                # Lighting
                _safe(metrics_dict.get("combined_risk", 1.0)),                  # Combined Risk
            ]

            for col_idx, value in enumerate(row_values, start=1):
                cell = ws.cell(row=next_row, column=col_idx, value=value)
                cell.font   = self._cell_font
                cell.border = self._thin_border

            wb.save(self.EXCEL_PATH)
            wb.close()

        except Exception as e:
            print(f"❌ Error logging to Excel: {e}")


def _safe(value):
    """Convert any numpy scalar to a plain Python float/int so openpyxl
    (and json.dump) never sees numpy types."""
    if hasattr(value, 'item'):          
        return value.item()
    return value



class DataLogger:
    """Handles all data logging, analytics, and reporting"""
    
    def __init__(self, driver_name, badge_id, shift_type):
        self.driver_name = driver_name
        self.badge_id = badge_id
        self.shift_type = shift_type
        self.session_id = datetime.now().strftime("%Y%m%d_%H%M%S")
        
        self.base_dir = "fatigue_detection_data"
        self.session_dir = os.path.join(self.base_dir, f"session_{self.session_id}")
        self.create_directories()
        
        self.metrics_log = []
        self.event_log = []
        self.alert_log = []
        
        self.metrics_csv = os.path.join(self.session_dir, "metrics.csv")
        self.events_json = os.path.join(self.session_dir, "events.json")
        self.alerts_json = os.path.join(self.session_dir, "alerts.json")
        self.summary_json = os.path.join(self.session_dir, "session_summary.json")
        
        self.initialize_csv()
        print(f"📊 Data Logger Initialized - Session: {self.session_id}")
        print(f"📁 Data Directory: {self.session_dir}")
    
    def create_directories(self):
        os.makedirs(self.base_dir, exist_ok=True)
        os.makedirs(self.session_dir, exist_ok=True)
        os.makedirs(os.path.join(self.session_dir, "visualizations"), exist_ok=True)
    
    def initialize_csv(self):
        headers = [
            'timestamp', 'datetime', 'session_time_seconds', 'ear', 'mar', 'perclos',
            'blink_rate', 'total_blinks', 'yawn_frequency', 'total_yawns',
            'micro_sleep_count', 'total_micro_sleeps', 'dfri_score', 'fatigue_level',
            'fatigue_state', 'droopiness', 'eye_bags', 'lower_lid_sag', 'wrinkles',
            'head_pitch', 'head_yaw', 'head_roll', 'gaze_magnitude', 'shift_duration_hours',
            'lighting_condition', 'circadian_risk', 'combined_risk', 'alert_level', 'break_urgency'
        ]
        with open(self.metrics_csv, 'w', newline='') as f:
            writer = csv.DictWriter(f, fieldnames=headers)
            writer.writeheader()
    
    def log_metrics(self, timestamp, session_time, metrics_dict):
        try:
            with open(self.metrics_csv, 'a', newline='') as f:
                writer = csv.DictWriter(f, fieldnames=metrics_dict.keys())
                writer.writerow(metrics_dict)
            self.metrics_log.append(metrics_dict)
        except Exception as e:
            print(f"❌ Error logging metrics: {e}")
    
    def log_event(self, event_type, details):
        event = {
            'timestamp': time.time(),
            'datetime': datetime.now().isoformat(),
            'event_type': event_type,
            'details': details
        }
        self.event_log.append(event)
        try:
            with open(self.events_json, 'w') as f:
                json.dump(self.event_log, f, indent=2)
        except Exception as e:
            print(f"❌ Error logging event: {e}")
    
    def log_alert(self, alert_level, alert_type, message, metrics):
        safe_metrics = {k: _safe(v) for k, v in metrics.items()}

        alert = {
            'timestamp': time.time(),
            'datetime': datetime.now().isoformat(),
            'alert_level': alert_level,
            'alert_type': alert_type,
            'message': message,
            'metrics_snapshot': safe_metrics
        }
        self.alert_log.append(alert)
        try:
            with open(self.alerts_json, 'w') as f:
                json.dump(self.alert_log, f, indent=2)
        except Exception as e:
            print(f"❌ Error logging alert: {e}")
    
    def generate_session_summary(self, stats):
        summary = {
            'session_info': {
                'session_id': self.session_id,
                'driver_name': self.driver_name,
                'badge_id': self.badge_id,
                'shift_type': self.shift_type,
                'start_time': datetime.fromtimestamp(stats.get('session_start_time', time.time())).isoformat(),
                'end_time': datetime.now().isoformat(),
                'duration_seconds': stats.get('session_duration', 0),
                'duration_minutes': stats.get('session_minutes', 0),
                'duration_hours': stats.get('session_duration', 0) / 3600
            },
            'fatigue_metrics': {
                'total_blinks': stats.get('total_blinks', 0),
                'total_yawns': stats.get('total_yawns', 0),
                'total_micro_sleeps': stats.get('total_micro_sleeps', 0),
                'blinks_per_minute': stats.get('blinks_per_min', 0),
                'yawns_per_minute': stats.get('yawns_per_min', 0),
                'micro_sleeps_per_minute': stats.get('micro_sleeps_per_min', 0),
                'avg_micro_sleep_duration': stats.get('avg_micro_sleep_duration', 0)
            },
            'dfri_analysis': {
                'average_dfri': stats.get('avg_dfri', 0),
                'peak_dfri': stats.get('peak_dfri', 0),
                'total_break_recommendations': stats.get('total_break_recs', 0)
            },
            'alert_statistics': {
                'total_alerts': len(self.alert_log),
                'level_1_alerts': sum(1 for a in self.alert_log if a['alert_level'] == 1),
                'level_2_alerts': sum(1 for a in self.alert_log if a['alert_level'] == 2),
                'level_3_alerts': sum(1 for a in self.alert_log if a['alert_level'] == 3)
            },
            'risk_assessment': self._calculate_risk_assessment(stats)
        }
        try:
            with open(self.summary_json, 'w') as f:
                json.dump(summary, f, indent=2)
            print(f"✅ Session summary saved: {self.summary_json}")
        except Exception as e:
            print(f"❌ Error saving summary: {e}")
        return summary
    
    def _calculate_risk_assessment(self, stats):
        risk_level = "LOW"
        if stats.get('total_micro_sleeps', 0) >= 3 or stats.get('peak_dfri', 0) >= 80:
            risk_level = "CRITICAL"
        elif stats.get('total_micro_sleeps', 0) >= 1 or stats.get('peak_dfri', 0) >= 60:
            risk_level = "SEVERE"
        elif stats.get('peak_dfri', 0) >= 40:
            risk_level = "HIGH"
        elif stats.get('yawns_per_min', 0) >= 0.5:
            risk_level = "MODERATE"
        return {
            'risk_level': risk_level,
            'micro_sleeps': stats.get('total_micro_sleeps', 0),
            'peak_dfri': stats.get('peak_dfri', 0),
            'total_alerts': len(self.alert_log)
        }

    def generate_fatigue_timeline(self):
        if len(self.metrics_log) < 10:
            print("⚠️ Insufficient data for timeline")
            return
        try:
            timestamps = [datetime.fromtimestamp(m['timestamp']) for m in self.metrics_log]
            dfri_scores = [m.get('dfri_score', 0) for m in self.metrics_log]
            perclos = [m.get('perclos', 0) for m in self.metrics_log]
            fatigue_levels = [m.get('fatigue_level', 0) for m in self.metrics_log]
            
            fig, (ax1, ax2, ax3) = plt.subplots(3, 1, figsize=(14, 12))
            fig.suptitle(f'Fatigue Timeline - {self.driver_name} ({self.shift_type} Shift)', 
                        fontsize=16, fontweight='bold')
            
            ax1.plot(timestamps, dfri_scores, color='#FF6B6B', linewidth=2, label='DFRI Score')
            ax1.fill_between(timestamps, dfri_scores, alpha=0.3, color='#FF6B6B')
            ax1.axhline(y=80, color='red', linestyle='--', label='Critical (80)')
            ax1.axhline(y=60, color='orange', linestyle='--', label='Severe (60)')
            ax1.axhline(y=40, color='yellow', linestyle='--', label='High (40)')
            ax1.set_ylabel('DFRI Score', fontsize=12, fontweight='bold')
            ax1.set_title('Driver Fatigue Risk Index (DFRI)', fontsize=14)
            ax1.legend(loc='upper right')
            ax1.grid(True, alpha=0.3)
            ax1.set_ylim(0, 100)
            
            ax2.plot(timestamps, perclos, color='#4ECDC4', linewidth=2, label='PERCLOS %')
            ax2.axhline(y=20, color='red', linestyle='--', label='Critical (20%)')
            ax2.axhline(y=15, color='orange', linestyle='--', label='Warning (15%)')
            ax2.set_ylabel('PERCLOS (%)', fontsize=12, fontweight='bold')
            ax2.set_title('Eye Closure Percentage (PERCLOS)', fontsize=14)
            ax2.legend(loc='upper right')
            ax2.grid(True, alpha=0.3)
            
            ax3.plot(timestamps, fatigue_levels, color='#95E1D3', linewidth=2, marker='o', markersize=3)
            ax3.set_ylabel('Fatigue Level', fontsize=12, fontweight='bold')
            ax3.set_xlabel('Time', fontsize=12, fontweight='bold')
            ax3.set_title('Detected Fatigue Level', fontsize=14)
            ax3.set_yticks([0, 1, 2, 3, 4])
            ax3.set_yticklabels(['Normal', 'Mild', 'Moderate', 'Severe', 'Critical'])
            ax3.grid(True, alpha=0.3)
            
            for ax in [ax1, ax2, ax3]:
                ax.xaxis.set_major_formatter(mdates.DateFormatter('%H:%M:%S'))
                plt.setp(ax.xaxis.get_majorticklabels(), rotation=45, ha='right')
            
            plt.tight_layout()
            timeline_path = os.path.join(self.session_dir, "visualizations", "fatigue_timeline.png")
            plt.savefig(timeline_path, dpi=150, bbox_inches='tight')
            print(f"📈 Timeline saved: {timeline_path}")
            plt.close()
        except Exception as e:
            print(f"❌ Error generating timeline: {e}")
    
    def generate_fatigue_heatmap(self):
        if len(self.metrics_log) < 20:
            print("⚠️ Insufficient data for heatmap")
            return
        try:
            bin_size = 300
            start_time = self.metrics_log[0]['timestamp']
            bins = {}
            for metric in self.metrics_log:
                bin_index = int((metric['timestamp'] - start_time) / bin_size)
                if bin_index not in bins:
                    bins[bin_index] = []
                bins[bin_index].append(metric['dfri_score'])
            
            bin_indices = sorted(bins.keys())
            avg_scores = [np.mean(bins[i]) for i in bin_indices]
            rows = (len(bin_indices) + 11) // 12
            heatmap_data = np.zeros((rows, 12))
            
            for i, score in enumerate(avg_scores):
                row = i // 12
                col = i % 12
                if row < rows:
                    heatmap_data[row, col] = score
            
            fig, ax = plt.subplots(figsize=(14, max(6, rows * 0.8)))
            sns.heatmap(heatmap_data, annot=True, fmt='.1f', cmap='RdYlGn_r',
                       cbar_kws={'label': 'DFRI Score'}, vmin=0, vmax=100, linewidths=0.5, ax=ax)
            ax.set_title(f'Fatigue Heatmap (5-min intervals) - {self.driver_name}', fontsize=16, fontweight='bold', pad=20)
            ax.set_xlabel('Time Interval (5-min blocks per hour)', fontsize=12, fontweight='bold')
            ax.set_ylabel('Hour Block', fontsize=12, fontweight='bold')
            ax.set_xticklabels([f'{i*5:02d}m' for i in range(12)])
            ax.set_yticklabels([f'Hour {i+1}' for i in range(rows)])
            
            plt.tight_layout()
            heatmap_path = os.path.join(self.session_dir, "visualizations", "fatigue_heatmap.png")
            plt.savefig(heatmap_path, dpi=150, bbox_inches='tight')
            print(f"🔥 Heatmap saved: {heatmap_path}")
            plt.close()
        except Exception as e:
            print(f"❌ Error generating heatmap: {e}")
    
    def generate_event_distribution(self):
        if len(self.event_log) < 5:
            print("⚠️ Insufficient events for distribution")
            return
        try:
            event_types = {}
            for event in self.event_log:
                event_type = event['event_type']
                event_types[event_type] = event_types.get(event_type, 0) + 1
            
            fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(14, 6))
            colors = ['#FF6B6B', '#4ECDC4', '#95E1D3', '#F38181']
            ax1.pie(event_types.values(), labels=event_types.keys(), autopct='%1.1f%%',
                   colors=colors, startangle=90, textprops={'fontsize': 12, 'fontweight': 'bold'})
            ax1.set_title('Event Distribution', fontsize=14, fontweight='bold')
            
            if len(self.alert_log) > 0:
                alert_levels = {'Level 1': 0, 'Level 2': 0, 'Level 3': 0}
                for alert in self.alert_log:
                    level = f"Level {alert['alert_level']}"
                    alert_levels[level] = alert_levels.get(level, 0) + 1
                bars = ax2.bar(alert_levels.keys(), alert_levels.values(), color=['#FFD93D', '#FF8C42', '#FF3838'])
                ax2.set_title('Alert Distribution by Level', fontsize=14, fontweight='bold')
                ax2.set_ylabel('Count', fontsize=12, fontweight='bold')
                ax2.grid(axis='y', alpha=0.3)
                for bar in bars:
                    height = bar.get_height()
                    ax2.text(bar.get_x() + bar.get_width()/2., height, f'{int(height)}', ha='center', va='bottom', fontweight='bold')
            else:
                ax2.text(0.5, 0.5, 'No Alerts Generated', ha='center', va='center', fontsize=14, transform=ax2.transAxes)
                ax2.set_title('Alert Distribution', fontsize=14, fontweight='bold')
            
            plt.suptitle(f'Event & Alert Analysis - {self.driver_name}', fontsize=16, fontweight='bold', y=1.02)
            plt.tight_layout()
            events_path = os.path.join(self.session_dir, "visualizations", "event_distribution.png")
            plt.savefig(events_path, dpi=150, bbox_inches='tight')
            print(f"📊 Event distribution saved: {events_path}")
            plt.close()
        except Exception as e:
            print(f"❌ Error generating event distribution: {e}")
    
    def show_post_drive_report(self, stats):
        def create_report_window():
            root = tk.Tk()
            root.title(f"Post-Drive Fatigue Report - {self.driver_name}")
            window_width, window_height = 900, 700
            screen_width = root.winfo_screenwidth()
            screen_height = root.winfo_screenheight()
            x = (screen_width - window_width) // 2
            y = (screen_height - window_height) // 2
            root.geometry(f"{window_width}x{window_height}+{x}+{y}")
            canvas = tk.Canvas(root, bg='#1E293B')
            scrollbar = tk.Scrollbar(root, orient="vertical", command=canvas.yview)
            scrollable_frame = tk.Frame(canvas, bg='#1E293B')
            scrollable_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
            canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
            canvas.configure(yscrollcommand=scrollbar.set)
            tk.Label(scrollable_frame, text="🚗 POST-DRIVE FATIGUE REPORT", font=("Arial", 24, "bold"),
                    bg='#1E293B', fg='#38BDF8').pack(pady=20)
            info_frame = tk.Frame(scrollable_frame, bg='#334155', relief=tk.RAISED, bd=2)
            info_frame.pack(pady=10, padx=20, fill=tk.BOTH)
            tk.Label(info_frame, text="SESSION INFORMATION", font=("Arial", 16, "bold"), bg='#334155', fg='#F1F5F9').pack(pady=10)
            info_text = f"Driver: {self.driver_name}\nBadge ID: {self.badge_id}\nShift Type: {self.shift_type}\nSession Duration: {stats['session_minutes']:.1f} min ({stats['session_duration']/3600:.2f} hrs)\nSession ID: {self.session_id}"
            tk.Label(info_frame, text=info_text, font=("Courier", 11), bg='#334155', fg='#E5E7E9', justify=tk.LEFT).pack(pady=5)
            metrics_frame = tk.Frame(scrollable_frame, bg='#334155', relief=tk.RAISED, bd=2)
            metrics_frame.pack(pady=10, padx=20, fill=tk.BOTH)
            tk.Label(metrics_frame, text="FATIGUE METRICS", font=("Arial", 16, "bold"), bg='#334155', fg='#FACC15').pack(pady=10)
            metrics_text = f"Total Blinks: {stats['total_blinks']} (Avg: {stats['blinks_per_min']:.1f}/min)\nTotal Yawns: {stats['total_yawns']} (Avg: {stats['yawns_per_min']:.2f}/min)\nTotal Micro-sleeps: {stats['total_micro_sleeps']} (Avg: {stats['micro_sleeps_per_min']:.3f}/min)\nAverage DFRI: {stats['avg_dfri']:.1f}/100 | Peak DFRI: {stats['peak_dfri']:.1f}/100\nBreak Recommendations: {stats['total_break_recs']}"
            tk.Label(metrics_frame, text=metrics_text, font=("Courier", 11), bg='#334155', fg='#E5E7E9', justify=tk.LEFT).pack(pady=5)
            alerts_frame = tk.Frame(scrollable_frame, bg='#334155', relief=tk.RAISED, bd=2)
            alerts_frame.pack(pady=10, padx=20, fill=tk.BOTH)
            tk.Label(alerts_frame, text="ALERT STATISTICS", font=("Arial", 16, "bold"), bg='#334155', fg='#EF4444').pack(pady=10)
            total_alerts = len(self.alert_log)
            level_1 = sum(1 for a in self.alert_log if a['alert_level'] == 1)
            level_2 = sum(1 for a in self.alert_log if a['alert_level'] == 2)
            level_3 = sum(1 for a in self.alert_log if a['alert_level'] == 3)
            alerts_text = f"Total Alerts: {total_alerts}\nLevel 1: {level_1} | Level 2: {level_2} | Level 3: {level_3}"
            tk.Label(alerts_frame, text=alerts_text, font=("Courier", 11), bg='#334155', fg='#E5E7E9', justify=tk.LEFT).pack(pady=5)
            risk_frame = tk.Frame(scrollable_frame, bg='#334155', relief=tk.RAISED, bd=2)
            risk_frame.pack(pady=10, padx=20, fill=tk.BOTH)
            tk.Label(risk_frame, text="RISK ASSESSMENT", font=("Arial", 16, "bold"), bg='#334155', fg='#FF6B6B').pack(pady=10)
            risk_level = "LOW"
            risk_color = "#22C55E"
            if stats['total_micro_sleeps'] >= 3 or stats['peak_dfri'] >= 80:
                risk_level, risk_color = "CRITICAL", "#EF4444"
            elif stats['total_micro_sleeps'] >= 1 or stats['peak_dfri'] >= 60:
                risk_level, risk_color = "SEVERE", "#FF4500"
            elif stats['peak_dfri'] >= 40:
                risk_level, risk_color = "HIGH", "#FF8C00"
            elif stats['yawns_per_min'] >= 0.5:
                risk_level, risk_color = "MODERATE", "#4682B4"
            tk.Label(risk_frame, text=f"Overall Risk Level: {risk_level}", font=("Arial", 14, "bold"), bg='#334155', fg=risk_color).pack(pady=10)
            recommendations = []
            if stats['total_micro_sleeps'] > 0:
                recommendations.append("⚠️ Micro-sleep events detected - Mandatory rest required")
            if stats['total_yawns'] >= 5:
                recommendations.append("⚠️ Frequent yawning - Consider longer breaks")
            if stats['blinks_per_min'] < 10:
                recommendations.append("⚠️ Low blink rate - Eye strain detected")
            if stats['peak_dfri'] >= 60:
                recommendations.append("⚠️ High fatigue risk detected")
            rec_text = "RECOMMENDATIONS:\n" + "\n".join(recommendations) if recommendations else "✅ No critical issues - Good session"
            tk.Label(risk_frame, text=rec_text, font=("Courier", 10), bg='#334155', fg='#FFD93D', justify=tk.LEFT, wraplength=800).pack(pady=10)
            files_frame = tk.Frame(scrollable_frame, bg='#334155', relief=tk.RAISED, bd=2)
            files_frame.pack(pady=10, padx=20, fill=tk.BOTH)
            tk.Label(files_frame, text="DATA FILES GENERATED", font=("Arial", 16, "bold"), bg='#334155', fg='#38BDF8').pack(pady=10)
            files_text = f"📁 {self.session_dir}\n📊 metrics.csv | 📋 events.json | 🚨 alerts.json\n📄 session_summary.json | 📈 visualizations/"
            tk.Label(files_frame, text=files_text, font=("Courier", 10), bg='#334155', fg='#E5E7E9', justify=tk.LEFT).pack(pady=5)
            button_frame = tk.Frame(scrollable_frame, bg='#1E293B')
            button_frame.pack(pady=20)
            def open_folder():
                try:
                    os.startfile(self.session_dir)
                except:
                    try:
                        os.system(f'open "{self.session_dir}"')
                    except:
                        os.system(f'xdg-open "{self.session_dir}"')
            tk.Button(button_frame, text="📂 Open Data Folder", font=("Arial", 12, "bold"), bg='#38BDF8', fg='white',
                     command=open_folder, width=20, height=2).pack(side=tk.LEFT, padx=10)
            tk.Button(button_frame, text="✅ Close Report", font=("Arial", 12, "bold"), bg='#22C55E', fg='white',
                     command=root.destroy, width=20, height=2).pack(side=tk.LEFT, padx=10)
            canvas.pack(side="left", fill="both", expand=True)
            scrollbar.pack(side="right", fill="y")
            root.mainloop()
        threading.Thread(target=create_report_window, daemon=True).start()

class AdvancedFatigueDetector:
    def __init__(self, driver_setup):
        self.mp_face_mesh = mp.solutions.face_mesh
        self.face_mesh = self.mp_face_mesh.FaceMesh(
            max_num_faces=1, refine_landmarks=True,
            min_detection_confidence=0.5, min_tracking_confidence=0.5
        )
        self.driver_setup = driver_setup
        
        self.data_logger = DataLogger(
            driver_setup.driver_name,
            driver_setup.badge_id,
            driver_setup.shift_type
        )

        self.excel_logger = ExcelDataSheetLogger(
            driver_setup.driver_name,
            driver_setup.badge_id,
            driver_setup.shift_type,
            session_dir=self.data_logger.session_dir
        )
        
        self.COLORS = {
            'critical': (68, 68, 239),
            'severe': (0, 69, 255),
            'warning': (21, 204, 250),
            'high': (0, 140, 255),
            'safe': (94, 197, 34),
            'info': (248, 189, 56),
            'moderate': (235, 206, 135),
            'primary_text': (231, 231, 229),
            'muted_text': (184, 163, 148),
            'panel_bg': (59, 41, 30),
            'critical_bg': (226, 226, 254),
            'safe_bg': (22, 46, 5),
            'safe_border': (52, 163, 22),
            'eye_landmarks': (238, 211, 34),
            'mouth_landmarks': (247, 85, 168)
        }
        
        self.LEFT_EYE_CONTOUR = [33, 160, 158, 133, 153, 144]
        self.RIGHT_EYE_CONTOUR = [362, 385, 387, 263, 373, 380]
        self.LEFT_EYE_UPPER = [159, 158, 157, 173, 133, 155, 154, 153, 145, 144, 163, 7]
        self.RIGHT_EYE_UPPER = [386, 385, 384, 398, 362, 382, 381, 380, 374, 373, 390, 249]
        self.LEFT_EYE_LOWER = [33, 7, 163, 144, 145, 153, 154, 155, 133, 173, 157, 158, 159, 160, 161, 246]
        self.RIGHT_EYE_LOWER = [263, 249, 390, 373, 374, 380, 381, 382, 362, 398, 384, 385, 386, 387, 388, 466]
        self.LEFT_EYE_REGION = [246, 161, 160, 159, 158, 157, 173, 133, 155, 154, 153, 145, 144, 163, 7, 33, 130, 226, 113, 225, 224, 223, 222, 221, 189]
        self.RIGHT_EYE_REGION = [466, 388, 387, 386, 385, 384, 398, 362, 382, 381, 380, 374, 373, 390, 249, 263, 359, 446, 342, 445, 444, 443, 442, 441, 413]
        self.LEFT_UNDER_EYE = [133, 173, 157, 158, 159, 160, 161, 246, 33]
        self.RIGHT_UNDER_EYE = [362, 398, 384, 385, 386, 387, 388, 466, 263]
        self.LEFT_IRIS = [468, 469, 470, 471, 472]
        self.RIGHT_IRIS = [473, 474, 475, 476, 477]
        self.NOSE_TIP = 1
        self.CHIN = 152
        self.FOREHEAD = 10
        self.LEFT_EYE_OUTER = 33
        self.RIGHT_EYE_OUTER = 263
        
        self.BASE_EAR_THRESHOLD = 0.22       
        self.BASE_MAR_THRESHOLD = 0.60
        self.BASE_PERCLOS_THRESHOLD = 0.20
        self.YAWN_CONSEC_FRAMES = 8            
        self.YAWN_MIN_DURATION = 0.5           
        self.YAWN_JAW_DROP_THRESHOLD = 0.030   
        self.YAWN_TEXTURE_THRESHOLD = 0.25
        self.YAWN_ASPECT_THRESHOLD = 0.30      
        self.MICRO_SLEEP_MIN_FRAMES = 90       
        self.MICRO_SLEEP_EAR_THRESHOLD = 0.18  
        self.ACTUAL_SLEEP_THRESHOLD_FRAMES = 450 
        
        self.ear_values = deque(maxlen=1800)
        self.mar_values = deque(maxlen=30)
        self.blink_timestamps = deque(maxlen=200)
        self.yawn_timestamps = deque(maxlen=50)
        self.droopiness_history = deque(maxlen=90)
        self.eye_bags_history = deque(maxlen=90)
        self.lower_lid_history = deque(maxlen=90)
        self.wrinkle_history = deque(maxlen=90)
        self.mouth_openness_history = deque(maxlen=90)
        self.jaw_drop_history = deque(maxlen=90)
        self.mouth_texture_history = deque(maxlen=90)
        self.gaze_history = deque(maxlen=90)
        self.gaze_deviations = deque(maxlen=100)
        self.head_pitch_history = deque(maxlen=900)
        self.head_yaw_history = deque(maxlen=900)
        self.head_roll_history = deque(maxlen=900)
        self.brightness_history = deque(maxlen=30)
        self.frame_times = deque(maxlen=30)
        
        self.yawn_start_time = None
        self.yawn_in_progress = False
        self.is_yawning = False
        self.yawn_frame_counter = 0
        self.total_yawns = 0
        self.yawn_candidate_frames = 0
        self.last_yawn_time = None
        
        self.total_blinks = 0
        self.frame_counter = 0
        self.eye_closed_start = None
        self.eyes_closed_start_time = None
        self.eyes_closed_frames = 0
        self.calibration_complete = False
        self.session_start_time = None
        self.baseline_ear = None
        self.baseline_mar = None
        self.baseline_upper_lid_position = None
        self.calibration_ear_values = []
        self.calibration_mar_values = []
        self.current_detected_state = "Normal"
        self.confirmed_state = "Normal"
        self.fatigue_level = 0
        self.state_start_time = None
        self.shift_start_timestamp = time.time()
        self.shift_duration_hours = 0
        self.current_time_of_day = "Unknown"
        self.lighting_condition = "Unknown"
        self.weather_estimate = "Unknown"
        self.lighting_risk_factor = 1.0
        
        self.micro_sleep_events = []
        self.all_micro_sleeps = []
        self.total_micro_sleeps = 0
        self.potential_micro_sleep_start = None
        self.potential_micro_sleep_frames = 0
        self.recovery_confirmed = False
        self.last_normal_state_time = None
        self.actual_sleep_detected = False
        self.micro_sleep_logged = False
        
        self.critical_alert_active = False
        self.furious_alert_active = False
        self.alert_dismissed = False
        self.alert_dismiss_time = None
        self.alert_window_shown = False
        self.current_alert_level = 0
        self.last_alert_time = None
        self.alert_cooldown = 60          
        self.alert_escalation_time = 15
        self.alert_acknowledged = False
        self.alert_response_time = None
        self.continuous_alarm_active = False
        self.alarm_thread = None
        self.pre_alert_ear = None
        self.pre_alert_head_position = None
        self.response_detected = False
        self.no_response_count = 0
        self.emergency_stop_advised = False
        
        self.metrics_summary = {}
        self.last_metrics_display = time.time()
        
        self.looking_down = False
        self.looking_down_duration = 0
        self.looking_down_start = None
        self.distraction_start = None
        self.distraction_duration = 0
        self.sunken_eyes_score = 0
        
        self.dfri_score = 0
        self.dfri_history = deque(maxlen=60)
        self.peak_dfri = 0
        self.dfri_sum = 0
        self.dfri_count = 0
        
        self.last_break_recommendation_time = None
        self.break_recommendation_cooldown = 300
        self.recommended_break_duration = 0
        self.break_urgency = "None"
        self.time_until_recommended_break = None
        self.total_break_recommendations = 0
        
        print("✅ Fatigue Detector Initialized with Data Logging")

    
    def play_voice_alert(self, alert_level):
        """Play voice alert using text-to-speech"""
        def speak():
            try:
                import pyttsx3
                engine = pyttsx3.init()
                engine.setProperty('rate', 150)
                engine.setProperty('volume', 1.0)
                
                if alert_level == 1:
                    engine.say("Please stay alert. Signs of fatigue detected.")
                elif alert_level == 2:
                    engine.say("Warning. You are showing signs of drowsiness. Please take a break soon.")
                elif alert_level == 3:
                    engine.say("Critical alert. Severe fatigue detected. Stop driving immediately and take a break. Pull over safely now.")
                
                engine.runAndWait()
            except:
                for _ in range(alert_level):
                    winsound.Beep(1000 + (alert_level * 500), 400)
                    time.sleep(0.2)
        
        voice_thread = threading.Thread(target=speak, daemon=True)
        voice_thread.start()
    
    def start_continuous_alarm(self):
        def alarm_loop():
            while self.continuous_alarm_active:
                try:
                    winsound.Beep(2500, 400)
                    time.sleep(0.1)
                    winsound.Beep(2000, 400)
                    time.sleep(0.1)
                except:
                    pass
        if not self.continuous_alarm_active:
            self.continuous_alarm_active = True
            self.alarm_thread = threading.Thread(target=alarm_loop, daemon=True)
            self.alarm_thread.start()
    
    def stop_continuous_alarm(self):
        self.continuous_alarm_active = False

    def show_small_alert_window(self, title, message, color):
        def create_window():
            root = tk.Tk()
            root.title(title)
            window_width = 400
            window_height = 250
            screen_width = root.winfo_screenwidth()
            screen_height = root.winfo_screenheight()
            x = (screen_width - window_width) // 2
            y = (screen_height - window_height) // 2
            root.geometry(f"{window_width}x{window_height}+{x}+{y}")
            root.configure(bg=color)
            root.attributes('-topmost', True)
            tk.Label(root, text="⚠️ " + title, font=("Arial", 16, "bold"), bg=color, fg="black").pack(pady=15)
            tk.Label(root, text=message, font=("Arial", 12), bg=color, fg="black", justify="center", wraplength=350).pack(pady=10)
            tk.Button(root, text="Dismiss", font=("Arial", 11), command=root.destroy, width=15).pack(pady=20)
            root.after(4000, root.destroy)   
            root.mainloop()
        threading.Thread(target=create_window, daemon=True).start()
    
    def show_big_alert_window(self, alert_level, title, message, color):
        def create_alert():
            root = tk.Tk()
            root.title(title)
            window_width = 800
            window_height = 500
            screen_width = root.winfo_screenwidth()
            screen_height = root.winfo_screenheight()
            x = (screen_width - window_width) // 2
            y = (screen_height - window_height) // 2
            root.geometry(f"{window_width}x{window_height}+{x}+{y}")
            root.configure(bg=color)
            root.attributes('-topmost', True)
            root.lift()
            root.focus_force()
            title_frame = tk.Frame(root, bg=color)
            title_frame.pack(pady=20)
            title_label = tk.Label(title_frame, text=title, font=("Arial", 36, "bold"), bg=color, fg="white")
            title_label.pack()
            message_frame = tk.Frame(root, bg=color)
            message_frame.pack(pady=20, padx=40)
            message_label = tk.Label(message_frame, text=message, font=("Arial", 20), bg=color, fg="white", justify="center", wraplength=700)
            message_label.pack()
            warning_frame = tk.Frame(root, bg=color)
            warning_frame.pack(pady=30)
            warning_label = tk.Label(warning_frame, text="⚠️ STOP DRIVING IMMEDIATELY ⚠️\n⚠️ PULL OVER SAFELY ⚠️\n⚠️ TAKE A BREAK ⚠️",
                                    font=("Arial", 18, "bold"), bg=color, fg="yellow", justify="center")
            warning_label.pack()
            def acknowledge():
                self.alert_acknowledged = True
                self.alert_response_time = time.time()
                self.alert_window_shown = False
                if alert_level < 3:
                    self.stop_continuous_alarm()
                root.destroy()
            button_frame = tk.Frame(root, bg=color)
            button_frame.pack(pady=20)
            ack_button = tk.Button(button_frame, text="I ACKNOWLEDGE - I WILL STOP", font=("Arial", 16, "bold"),
                                   bg="yellow", fg="black", command=acknowledge, width=30, height=2)
            ack_button.pack()
            if alert_level == 3:
                def flash():
                    current_color = root.cget('bg')
                    new_color = '#FF0000' if current_color == '#8B0000' else '#8B0000'
                    root.configure(bg=new_color)
                    title_frame.configure(bg=new_color)
                    message_frame.configure(bg=new_color)
                    warning_frame.configure(bg=new_color)
                    button_frame.configure(bg=new_color)
                    title_label.configure(bg=new_color)
                    message_label.configure(bg=new_color)
                    warning_label.configure(bg=new_color)
                    if self.alert_window_shown:
                        root.after(500, flash)
                flash()
            root.protocol("WM_DELETE_WINDOW", acknowledge)
            root.mainloop()
        if not self.alert_window_shown:
            self.alert_window_shown = True
            alert_thread = threading.Thread(target=create_alert, daemon=True)
            alert_thread.start()
    
    def check_driver_response(self, current_ear, current_pitch, current_yaw):
        if self.pre_alert_ear is None or self.pre_alert_head_position is None:
            return False
        ear_change = abs(current_ear - self.pre_alert_ear)
        pitch_change = abs(current_pitch - self.pre_alert_head_position[0])
        yaw_change = abs(current_yaw - self.pre_alert_head_position[1])
        if ear_change > 0.05 or pitch_change > 10 or yaw_change > 10:
            return True
        return False
    
    def trigger_alert(self, fatigue_level, microsleep_count, avg_ear, pitch, yaw):
        if not self.calibration_complete:
            return
            
        current_time = time.time()
        self.pre_alert_ear = avg_ear
        self.pre_alert_head_position = (pitch, yaw)
        
        if self.last_alert_time and (current_time - self.last_alert_time) < self.alert_cooldown:
            return
        
        required_level = 0
        total_ms = self.total_micro_sleeps
        recent_ms = microsleep_count

        if self.actual_sleep_detected or self.emergency_stop_advised:
            required_level = 3
        elif total_ms >= 3 or fatigue_level >= 4:
            required_level = 3

        elif total_ms >= 1 or (fatigue_level >= 3 and self.dfri_score >= 50):
            required_level = 2

        elif fatigue_level >= 2 and self.dfri_score >= 30:
            required_level = 1
        
        if required_level >= 1 and self.current_alert_level < 1:
            self.current_alert_level = 1
            self.last_alert_time = current_time
            self.show_small_alert_window("Fatigue Caution", "Signs of fatigue detected.\nPlease stay alert and focused.", "#FFD700")
            print("📢 LEVEL 1 ALERT: Visual warning displayed")
            self.data_logger.log_alert(1, 'visual_warning', 'Fatigue signs detected', 
                                      {'fatigue_level': fatigue_level, 'micro_sleeps': total_ms, 'avg_ear': avg_ear})
        
        if required_level >= 2 and self.current_alert_level < 2:
            self.current_alert_level = 2
            self.last_alert_time = current_time
            self.play_voice_alert(2)
            self.show_big_alert_window(2, "⚠️ WARNING: FATIGUE DETECTED",
                f"Fatigue Level: {fatigue_level}/4\nRecent Micro-sleeps: {recent_ms}\nTotal Micro-sleeps: {total_ms}\n\n"
                f"You are showing signs of drowsiness.\nPlease find a safe place to stop and take a break.", "#FF6600")
            print(f"📢 LEVEL 2 ALERT: Voice warning + Large window (Total MS: {total_ms})")
            self.data_logger.log_alert(2, 'audio_warning', f'Fatigue Level {fatigue_level}, {total_ms} micro-sleeps',
                                      {'fatigue_level': fatigue_level, 'micro_sleeps': total_ms, 'avg_ear': avg_ear})
        
        if required_level >= 3:
            if self.current_alert_level < 3:
                self.current_alert_level = 3
                self.last_alert_time = current_time
                self.start_continuous_alarm()
                self.play_voice_alert(3)
                self.show_big_alert_window(3, "🚨 CRITICAL: EXTREME FATIGUE",
                    f"CRITICAL FATIGUE DETECTED!\n\nRecent Micro-sleeps: {recent_ms}\nTotal Micro-sleeps: {total_ms}\n"
                    f"Fatigue Level: CRITICAL\n\nYOU MUST STOP DRIVING NOW!\nDriver safety is severely compromised!", "#8B0000")
                self.emergency_stop_advised = True
                print(f"📢 LEVEL 3 ALERT: CRITICAL - Continuous alarm + Voice + Emergency window (Total MS: {total_ms})")
                self.data_logger.log_alert(3, 'critical_alarm', f'CRITICAL FATIGUE - {total_ms} micro-sleeps',
                                          {'fatigue_level': fatigue_level, 'micro_sleeps': total_ms, 'avg_ear': avg_ear, 'emergency': True})
            if self.alert_response_time:
                time_since_response = current_time - self.alert_response_time
                if time_since_response > 20 and not self.alert_acknowledged:
                    self.no_response_count += 1
                    if self.no_response_count >= 2:
                        self.show_big_alert_window(3, "🚨 EMERGENCY: NO RESPONSE",
                            f"NO DRIVER RESPONSE DETECTED!\n\nAlert attempts: {self.no_response_count}\n"
                            f"Total Micro-sleeps: {total_ms}\n\nVEHICLE MUST BE STOPPED!\nPULL OVER IMMEDIATELY!", "#8B0000")
    
    def reset_alert_system(self):
        self.current_alert_level = 0
        self.stop_continuous_alarm()
        self.alert_acknowledged = False
        self.no_response_count = 0
        self.emergency_stop_advised = False
        self.pre_alert_ear = None
        self.pre_alert_head_position = None
        print("✅ Alert system reset - Driver recovered")
   
    def calculate_dfri_score(self, perclos, blink_rate, yawn_freq, avg_pitch, avg_yaw, 
                             shift_hours, microsleep_count, avg_droop):
        score = 0
        if perclos < 15:
            perclos_score = (perclos / 15) * 10
        elif perclos < 20:
            perclos_score = 10 + ((perclos - 15) / 5) * 10
        else:
            perclos_score = 20 + min((perclos - 20) / 10 * 5, 5)
        score += perclos_score
        
        if blink_rate < 5:
            blink_score = 15
        elif blink_rate < 10:
            blink_score = 10 + ((10 - blink_rate) / 5) * 5
        elif blink_rate <= 20:
            blink_score = 0
        else:
            blink_score = min((blink_rate - 20) / 10 * 10, 10)
        score += blink_score
        
        if yawn_freq == 0:
            yawn_score = 0
        elif yawn_freq <= 1:
            yawn_score = 5
        elif yawn_freq <= 3:
            yawn_score = 10
        elif yawn_freq <= 5:
            yawn_score = 15
        else:
            yawn_score = 20
        score += yawn_score
        
        head_droop_score = 0
        if abs(avg_pitch) > 15:
            head_droop_score = min((abs(avg_pitch) - 15) / 15 * 10, 10)
        if abs(avg_yaw) > 20:
            head_droop_score += min((abs(avg_yaw) - 20) / 20 * 5, 5)
        score += head_droop_score
        
        if shift_hours < 2:
            shift_score = 0
        elif shift_hours < 4:
            shift_score = (shift_hours - 2) / 2 * 5
        elif shift_hours < 6:
            shift_score = 5 + (shift_hours - 4) / 2 * 5
        elif shift_hours < 8:
            shift_score = 10 + (shift_hours - 6) / 2 * 3
        else:
            shift_score = 13 + min((shift_hours - 8) / 2 * 2, 2)
        score += shift_score
        
        microsleep_score = min(microsleep_count * 3, 10)
        score += microsleep_score
        droop_score = min(avg_droop * 10, 5)
        score += droop_score
        
        final_score = min(max(score, 0), 100)
        return round(final_score, 1)
    
    def generate_break_recommendation(self, dfri_score, shift_hours, microsleep_count, perclos, yawn_freq):
        current_time = time.time()
        if self.last_break_recommendation_time:
            time_since_last = current_time - self.last_break_recommendation_time
            if time_since_last < self.break_recommendation_cooldown:
                return None
        
        if dfri_score >= 80 or microsleep_count >= 3:
            self.break_urgency = "CRITICAL"
            recommendation = {
                'urgency': 'CRITICAL', 'message': '🚨 STOP DRIVING IMMEDIATELY',
                'time_until_break': 'NOW', 'break_duration': 30,
                'reason': 'Critical fatigue detected - unsafe to continue',
                'icon': '🚨', 'color': '#8B0000'
            }
        elif dfri_score >= 60 or microsleep_count >= 2:
            self.break_urgency = "SEVERE"
            recommendation = {
                'urgency': 'SEVERE', 'message': '⚠️ TAKE A BREAK IN THE NEXT 5 MINUTES',
                'time_until_break': '5 minutes', 'break_duration': 25,
                'reason': 'Severe fatigue - pull over as soon as safe',
                'icon': '🔴', 'color': '#FF4500'
            }
        elif dfri_score >= 40 or microsleep_count >= 1 or yawn_freq >= 3:
            self.break_urgency = "HIGH"
            recommendation = {
                'urgency': 'HIGH', 'message': '⚠️ TAKE A BREAK IN THE NEXT 15 MINUTES',
                'time_until_break': '15 minutes', 'break_duration': 20,
                'reason': 'Elevated fatigue signs detected',
                'icon': '🟠', 'color': '#FF8C00'
            }
        elif dfri_score >= 30 or shift_hours >= 4:
            self.break_urgency = "MODERATE"
            recommendation = {
                'urgency': 'MODERATE', 'message': '💡 CONSIDER A BREAK IN THE NEXT 30 MINUTES',
                'time_until_break': '30 minutes', 'break_duration': 15,
                'reason': 'Prolonged driving - preventive rest recommended',
                'icon': '🟡', 'color': '#4682B4'
            }
        elif shift_hours >= 2:
            self.break_urgency = "LOW"
            recommendation = {
                'urgency': 'LOW', 'message': 'ℹ️ Consider a short break within the hour',
                'time_until_break': '60 minutes', 'break_duration': 10,
                'reason': 'Routine break for optimal alertness',
                'icon': '🟢', 'color': '#228B22'
            }
        else:
            self.break_urgency = "None"
            return None
        
        self.last_break_recommendation_time = current_time
        self.total_break_recommendations += 1
        return recommendation
    
    def show_break_recommendation_window(self, recommendation):
        def create_window():
            root = tk.Tk()
            root.title(f"{recommendation['icon']} Break Recommendation")
            if recommendation['urgency'] in ['CRITICAL', 'SEVERE']:
                window_width, window_height = 700, 450
            else:
                window_width, window_height = 600, 400
            bg_color = recommendation['color']
            screen_width = root.winfo_screenwidth()
            screen_height = root.winfo_screenheight()
            x = (screen_width - window_width) // 2
            y = (screen_height - window_height) // 2
            root.geometry(f"{window_width}x{window_height}+{x}+{y}")
            root.configure(bg=bg_color)
            root.attributes('-topmost', True)
            title_label = tk.Label(root, text=recommendation['message'], font=("Arial", 24, "bold"),
                                  bg=bg_color, fg="white", wraplength=window_width - 40)
            title_label.pack(pady=20)
            details_text = (f"Recommended Break Duration: {recommendation['break_duration']} minutes\n\n"
                          f"Reason: {recommendation['reason']}\n\nCurrent Fatigue Score (DFRI): {self.dfri_score:.1f}/100")
            details_label = tk.Label(root, text=details_text, font=("Arial", 16), bg=bg_color, fg="white", justify="center")
            details_label.pack(pady=20)
            tips_frame = tk.Frame(root, bg=bg_color)
            tips_frame.pack(pady=20)
            tips_text = ("Rest Break Tips:\n• Park safely away from traffic\n• Step out and stretch\n"
                        "• Drink water or coffee\n• Walk around for a few minutes")
            tips_label = tk.Label(tips_frame, text=tips_text, font=("Arial", 12), bg=bg_color, fg="yellow", justify="left")
            tips_label.pack()
            def close_window():
                root.destroy()
            button_frame = tk.Frame(root, bg=bg_color)
            button_frame.pack(pady=20)
            close_button = tk.Button(button_frame, text="ACKNOWLEDGE", font=("Arial", 14, "bold"),
                                     bg="white", fg="black", command=close_window, width=20, height=2)
            close_button.pack()
            root.protocol("WM_DELETE_WINDOW", close_window)
            root.mainloop()
        window_thread = threading.Thread(target=create_window, daemon=True)
        window_thread.start()
    
    
    def calculate_shift_duration(self):
        elapsed = time.time() - self.shift_start_timestamp
        self.shift_duration_hours = elapsed / 3600
        return self.shift_duration_hours

    def get_circadian_risk_factor(self):
        hour = datetime.now().hour
        if 0 <= hour < 6:
            self.current_time_of_day = "Night (High Risk)"
            return 2.0
        elif 14 <= hour < 16:
            self.current_time_of_day = "Afternoon (Elevated)"
            return 1.5
        elif 18 <= hour < 24:
            self.current_time_of_day = "Evening"
            return 1.3
        else:
            self.current_time_of_day = "Normal"
            return 1.0

    def analyze_lighting_conditions(self, frame):
        gray = cv2.cvtColor(frame, cv2.COLOR_BGR2GRAY)
        brightness = np.mean(gray)
        self.brightness_history.append(brightness)
        avg_brightness = np.mean(self.brightness_history)
        if avg_brightness < 80:
            self.lighting_condition = "Dark"
            self.weather_estimate = "Night/Overcast"
            return 1.5
        elif avg_brightness < 160:
            self.lighting_condition = "Normal"
            self.weather_estimate = "Clear"
            return 1.0
        else:
            self.lighting_condition = "Bright"
            self.weather_estimate = "Sunny"
            return 1.0

    def extract_landmarks(self, landmarks, indices, w, h):
        coords = []
        for idx in indices:
            lm = landmarks[idx]
            coords.append([int(lm.x * w), int(lm.y * h)])
        return np.array(coords, dtype=np.float32)

    def calculate_precise_ear(self, eye_landmarks):
        v1 = np.linalg.norm(eye_landmarks[1] - eye_landmarks[5])
        v2 = np.linalg.norm(eye_landmarks[2] - eye_landmarks[4])
        h = np.linalg.norm(eye_landmarks[0] - eye_landmarks[3])
        return (v1 + v2) / (2.0 * h) if h > 0 else 0

    def analyze_eyelid_droopiness(self, upper_lid, lower_lid, baseline=None):
        upper_y = np.mean([p[1] for p in upper_lid])
        lower_y = np.mean([p[1] for p in lower_lid])
        eye_height = lower_y - upper_y
        if baseline is None:
            return 0, eye_height
        droopiness = max(0, (baseline - eye_height) / baseline)
        return droopiness, eye_height

    def analyze_lower_eyelid_sagging(self, lower_lid, baseline=None):
        lower_y = np.mean([p[1] for p in lower_lid])
        if baseline is None:
            return 0, lower_y
        sagging = max(0, (lower_y - baseline) / baseline)
        return sagging, lower_y

    def analyze_eye_bags(self, frame_gray, under_eye):
        try:
            points = np.array(under_eye, dtype=np.int32)
            x, y, w, h = cv2.boundingRect(points)
            x, y = max(0, x-5), max(0, y)
            w = min(frame_gray.shape[1] - x, w+10)
            h = min(frame_gray.shape[0] - y, h+10)
            region = frame_gray[y:y+h, x:x+w]
            if region.size == 0:
                return 0
            avg_intensity = np.mean(region)
            texture_var = np.var(region)
            darkness = max(0, (180 - avg_intensity) / 180)
            texture = min(1.0, texture_var / 1000.0)
            return darkness * 0.6 + texture * 0.4
        except:
            return 0

    def analyze_eye_wrinkles(self, frame_gray, eye_region):
        try:
            points = np.array(eye_region, dtype=np.int32)
            x, y, w, h = cv2.boundingRect(points)
            x, y = max(0, x-10), max(0, y-10)
            w = min(frame_gray.shape[1] - x, w+20)
            h = min(frame_gray.shape[0] - y, h+20)
            region = frame_gray[y:y+h, x:x+w]
            if region.size == 0:
                return 0
            edges = cv2.Canny(region, 30, 100)
            density = np.sum(edges > 0) / edges.size
            return min(1.0, density * 10)
        except:
            return 0

    
    def analyze_mouth_for_yawn(self, landmarks, frame_gray, w, h):
        def get_point(idx):
            return np.array([landmarks[idx].x * w, landmarks[idx].y * h])
        
        v1 = np.linalg.norm(get_point(13) - get_point(14))
        v2 = np.linalg.norm(get_point(82) - get_point(87))
        v3 = np.linalg.norm(get_point(312) - get_point(317))
        h_dist = np.linalg.norm(get_point(61) - get_point(291))
        
        avg_vertical = (v1 + v2 + v3) / 3.0
        mar = avg_vertical / h_dist if h_dist > 0 else 0
        jaw_drop = avg_vertical / h if h > 0 else 0
        
        mouth_points = self.extract_landmarks(landmarks, [61, 146, 91, 181, 84, 17, 314, 405, 321, 375, 291, 308], w, h)
        try:
            points = np.array(mouth_points, dtype=np.int32)
            x, y, mw, mh = cv2.boundingRect(points)
            x, y = max(0, x-5), max(0, y-5)
            mw = min(frame_gray.shape[1] - x, mw+10)
            mh = min(frame_gray.shape[0] - y, mh+10)
            mouth_region = frame_gray[y:y+mh, x:x+mw]
            if mouth_region.size > 0:
                avg_intensity = np.mean(mouth_region)
                texture_var = np.var(mouth_region)
                darkness = max(0, (150 - avg_intensity) / 150)
                texture = min(1.0, texture_var / 800.0)
                mouth_texture = darkness * 0.5 + texture * 0.5
            else:
                mouth_texture = 0
        except:
            mouth_texture = 0
        
        self.mar_values.append(mar)
        self.jaw_drop_history.append(jaw_drop)
        self.mouth_texture_history.append(mouth_texture)
        
        is_potential_yawn = (mar > self.YAWN_ASPECT_THRESHOLD and jaw_drop > self.YAWN_JAW_DROP_THRESHOLD)
        current_time = time.time()
        
        if is_potential_yawn:
            if not self.yawn_in_progress:
                self.yawn_start_time = current_time
                self.yawn_in_progress = True
                self.yawn_candidate_frames = 1
            else:
                self.yawn_candidate_frames += 1
            if self.yawn_candidate_frames >= self.YAWN_CONSEC_FRAMES:
                duration = current_time - self.yawn_start_time if self.yawn_start_time else 0
                if duration >= self.YAWN_MIN_DURATION:
                    if not self.is_yawning:
                        if self.last_yawn_time is None or (current_time - self.last_yawn_time) > 3.0:
                            self.is_yawning = True
                            self.total_yawns += 1
                            self.yawn_timestamps.append(current_time)
                            self.last_yawn_time = current_time
                            print(f"😮 YAWN DETECTED! #{self.total_yawns} - MAR:{mar:.2f} Jaw:{jaw_drop:.3f} Duration:{duration:.1f}s")
                            self.data_logger.log_event('yawn', {
                                'yawn_number': self.total_yawns,
                                'mar': float(mar),
                                'jaw_drop': float(jaw_drop),
                                'duration': duration
                            })
        else:
            self.yawn_in_progress = False
            self.is_yawning = False
            self.yawn_start_time = None
            self.yawn_candidate_frames = 0
        
        return mar, jaw_drop, mouth_texture
        
    def detect_micro_sleep(self, avg_ear, ms_threshold=None):
        current_time = time.time()
        if ms_threshold is None:
            if self.calibration_complete and self.baseline_ear:
                ms_threshold = self.baseline_ear * 0.65
            else:
                ms_threshold = self.MICRO_SLEEP_EAR_THRESHOLD

        if avg_ear < ms_threshold:
            if self.eyes_closed_start_time is None:
                self.eyes_closed_start_time = current_time
                self.eyes_closed_frames = 1
                self.micro_sleep_logged = False
            else:
                self.eyes_closed_frames += 1
                closure_duration = current_time - self.eyes_closed_start_time
                if self.eyes_closed_frames >= self.MICRO_SLEEP_MIN_FRAMES and not self.micro_sleep_logged:
                    self.micro_sleep_logged = True
                    self.total_micro_sleeps += 1
                    event = {
                        'time': current_time,
                        'duration': closure_duration,
                        'frames': self.eyes_closed_frames
                    }
                    self.micro_sleep_events.append(event)
                    self.all_micro_sleeps.append(event)
                    print(f"⚠️ MICRO-SLEEP #{self.total_micro_sleeps} DETECTED! Duration: {closure_duration:.1f}s ({self.eyes_closed_frames} frames)")
                    self.data_logger.log_event('micro_sleep', {
                        'micro_sleep_number': self.total_micro_sleeps,
                        'duration': closure_duration,
                        'frames': self.eyes_closed_frames
                    })
                if self.eyes_closed_frames >= self.ACTUAL_SLEEP_THRESHOLD_FRAMES:
                    if not self.actual_sleep_detected:
                        self.actual_sleep_detected = True
                        print(f"🚨 DRIVER SLEEPING! Eyes closed for {closure_duration:.1f}s")
        else:
            if self.eyes_closed_frames > 0:
                closure_duration = current_time - self.eyes_closed_start_time if self.eyes_closed_start_time else 0
                if closure_duration > 1.0:
                    print(f"ℹ️ Eyes reopened after {closure_duration:.1f}s")
            self.eyes_closed_start_time = None
            self.eyes_closed_frames = 0
            self.actual_sleep_detected = False
            if self.current_alert_level > 0:
                if self.check_driver_response(avg_ear, 0, 0):
                    self.response_detected = True
            if self.last_normal_state_time is None:
                self.last_normal_state_time = current_time
            else:
                normal_duration = current_time - self.last_normal_state_time
                if normal_duration >= 60 and len(self.micro_sleep_events) > 0:
                    cleared_count = len(self.micro_sleep_events)
                    self.micro_sleep_events.clear()
                    self.recovery_confirmed = True
                    self.reset_alert_system()
                    print(f"\n✅ RECOVERY: {cleared_count} recent micro-sleep events cleared (Total lifetime: {self.total_micro_sleeps})\n")

    def calculate_head_pose(self, landmarks, w, h):
        def to_pixel(lm):
            return np.array([lm.x * w, lm.y * h])
        nose = to_pixel(landmarks[self.NOSE_TIP])
        chin = to_pixel(landmarks[self.CHIN])
        forehead = to_pixel(landmarks[self.FOREHEAD])
        left_eye = to_pixel(landmarks[self.LEFT_EYE_OUTER])
        right_eye = to_pixel(landmarks[self.RIGHT_EYE_OUTER])
        face_height = chin[1] - forehead[1]
        nose_pos = (nose[1] - forehead[1]) / face_height if face_height > 0 else 0.5
        pitch = (nose_pos - 0.5) * 60
        eye_center = (left_eye + right_eye) / 2
        face_width = np.linalg.norm(left_eye - right_eye)
        nose_dev = (nose[0] - eye_center[0]) / face_width if face_width > 0 else 0
        yaw = nose_dev * 60
        eye_angle = np.arctan2(right_eye[1] - left_eye[1], right_eye[0] - left_eye[0])
        roll = np.degrees(eye_angle)
        return pitch, yaw, roll

    def detect_gaze(self, landmarks, w, h):
        try:
            left_eye_center = self.extract_landmarks(landmarks, [self.LEFT_EYE_OUTER], w, h)[0]
            left_iris = self.extract_landmarks(landmarks, [self.LEFT_IRIS[0]], w, h)[0]
            right_eye_center = self.extract_landmarks(landmarks, [self.RIGHT_EYE_OUTER], w, h)[0]
            right_iris = self.extract_landmarks(landmarks, [self.RIGHT_IRIS[0]], w, h)[0]
            left_dev = (left_iris - left_eye_center) / w
            right_dev = (right_iris - right_eye_center) / w
            avg_dev = (left_dev + right_dev) / 2
            magnitude = np.linalg.norm(avg_dev)
            return avg_dev, magnitude
        except:
            return np.array([0, 0]), 0

    def calibrate(self, avg_ear, avg_mar, upper_lid_height):
        if self.session_start_time is None:
            self.session_start_time = time.time()
        elapsed = time.time() - self.session_start_time
        if elapsed < 30:
            self.calibration_ear_values.append(avg_ear)
            self.calibration_mar_values.append(avg_mar)
            if self.baseline_upper_lid_position is None:
                self.baseline_upper_lid_position = upper_lid_height
            else:
                self.baseline_upper_lid_position = (self.baseline_upper_lid_position + upper_lid_height) / 2
            return False
        else:
            if not self.calibration_complete:
                self.baseline_ear = np.mean(self.calibration_ear_values) if self.calibration_ear_values else 0.25
                self.baseline_mar = np.mean(self.calibration_mar_values) if self.calibration_mar_values else 0.35
                self.calibration_complete = True
                self.state_start_time = time.time()
                print(f"\n{'='*60}\n✅ CALIBRATION COMPLETE\nBaseline EAR: {self.baseline_ear:.3f}\n{'='*60}\n")
            return True

    def calculate_perclos(self):
        if len(self.ear_values) < 30:
            return 0.0
        if self.calibration_complete and self.baseline_ear:
            threshold = self.baseline_ear * 0.75
        else:
            threshold = 0.18
        closed = sum(1 for ear in self.ear_values if ear < threshold)
        return (closed / len(self.ear_values)) * 100

    def calculate_session_statistics(self):
        if self.session_start_time is None:
            return None
        session_duration = time.time() - self.session_start_time
        session_minutes = session_duration / 60
        blinks_per_30s = (self.total_blinks / session_duration) * 30 if session_duration > 0 else 0
        blinks_per_min = (self.total_blinks / session_duration) * 60 if session_duration > 0 else 0
        yawns_per_30s = (self.total_yawns / session_duration) * 30 if session_duration > 0 else 0
        yawns_per_min = (self.total_yawns / session_duration) * 60 if session_duration > 0 else 0
        micro_sleeps_per_30s = (self.total_micro_sleeps / session_duration) * 30 if session_duration > 0 else 0
        micro_sleeps_per_min = (self.total_micro_sleeps / session_duration) * 60 if session_duration > 0 else 0
        avg_micro_sleep_duration = 0
        if self.all_micro_sleeps:
            avg_micro_sleep_duration = sum(ms['duration'] for ms in self.all_micro_sleeps) / len(self.all_micro_sleeps)
        avg_dfri = self.dfri_sum / self.dfri_count if self.dfri_count > 0 else 0
        return {
            'session_duration': session_duration, 'session_minutes': session_minutes,
            'total_blinks': self.total_blinks, 'total_yawns': self.total_yawns,
            'total_micro_sleeps': self.total_micro_sleeps,
            'blinks_per_30s': blinks_per_30s, 'blinks_per_min': blinks_per_min,
            'yawns_per_30s': yawns_per_30s, 'yawns_per_min': yawns_per_min,
            'micro_sleeps_per_30s': micro_sleeps_per_30s, 'micro_sleeps_per_min': micro_sleeps_per_min,
            'avg_micro_sleep_duration': avg_micro_sleep_duration,
            'avg_dfri': avg_dfri, 'peak_dfri': self.peak_dfri,
            'total_break_recs': self.total_break_recommendations
        }
   
    def display_session_summary(self):
        stats = self.calculate_session_statistics()
        if not stats:
            print("\n⚠️ No session data available")
            return
        print("\n" + "="*70)
        print("📊 SESSION SUMMARY")
        print("="*70)
        print(f"\n👤 Driver: {self.driver_setup.driver_name}")
        print(f"🆔 Badge ID: {self.driver_setup.badge_id}")
        print(f"⏰ Shift: {self.driver_setup.shift_type}")
        print(f"⏱️ Session Duration: {stats['session_minutes']:.1f} minutes ({stats['session_duration']/3600:.2f} hours)")
        print(f"\n{'='*70}")
        print("TOTAL COUNTS")
        print(f"{'='*70}")
        print(f"👁️ Total Blinks: {stats['total_blinks']}")
        print(f"😮 Total Yawns: {stats['total_yawns']}")
        print(f"😴 Total Micro-sleeps: {stats['total_micro_sleeps']}")
        print(f"🛑 Break Recommendations: {stats['total_break_recs']}")
        print(f"\n{'='*70}")
        print("AVERAGE RATES")
        print(f"{'='*70}")
        print(f"👁️ Blinks:")
        print(f"   - Per 30 seconds: {stats['blinks_per_30s']:.2f}")
        print(f"   - Per minute: {stats['blinks_per_min']:.2f}")
        print(f"\n😮 Yawns:")
        print(f"   - Per 30 seconds: {stats['yawns_per_30s']:.2f}")
        print(f"   - Per minute: {stats['yawns_per_min']:.2f}")
        print(f"\n😴 Micro-sleeps:")
        print(f"   - Per 30 seconds: {stats['micro_sleeps_per_30s']:.2f}")
        print(f"   - Per minute: {stats['micro_sleeps_per_min']:.2f}")
        if stats['avg_micro_sleep_duration'] > 0:
            print(f"   - Average duration: {stats['avg_micro_sleep_duration']:.1f} seconds")
        print(f"\n{'='*70}")
        print("RISK ASSESSMENT")
        print(f"{'='*70}")
        print(f"📉 Average DFRI Score: {stats['avg_dfri']:.1f}/100")
        print(f"📈 Peak DFRI Score: {stats['peak_dfri']:.1f}/100")
        risk_level = "LOW"
        risk_color = "🟢"
        if stats['total_micro_sleeps'] >= 3 or stats['peak_dfri'] >= 80:
            risk_level = "CRITICAL"
            risk_color = "🔴"
        elif stats['total_micro_sleeps'] >= 1 or stats['peak_dfri'] >= 60:
            risk_level = "SEVERE"
            risk_color = "🟠"
        elif stats['peak_dfri'] >= 40:
            risk_level = "HIGH"
            risk_color = "🟡"
        elif stats['yawns_per_min'] >= 0.5 or stats['blinks_per_min'] < 10:
            risk_level = "MODERATE"
            risk_color = "🔵"
        print(f"\n{risk_color} Overall Session Risk Level: {risk_level}")
        if stats['total_micro_sleeps'] > 0:
            print(f"\n⚠️ WARNING: {stats['total_micro_sleeps']} micro-sleep event(s) detected!")
            print("   Recommendation: Take a break immediately")
        elif stats['total_yawns'] >= 5:
            print(f"\n⚠️ CAUTION: Frequent yawning detected ({stats['total_yawns']} yawns)")
            print("   Recommendation: Consider taking a rest break")
        print(f"\n{'='*70}\n")
    
    
    def draw_visualizations(self, frame, left_eye_contour, right_eye_contour,
                          left_eye_upper, right_eye_upper, left_eye_lower, right_eye_lower,
                          left_eye_region, right_eye_region, left_under_eye, right_under_eye,
                          mouth_outline, avg_ear, mar, pitch, yaw, roll, gaze_vector, metrics):
        h, w = frame.shape[:2]
        
        cv2.polylines(frame, [left_eye_contour.astype(int)], True, self.COLORS['eye_landmarks'], 2)
        cv2.polylines(frame, [right_eye_contour.astype(int)], True, self.COLORS['eye_landmarks'], 2)
        cv2.polylines(frame, [left_eye_upper.astype(int)], False, self.COLORS['info'], 1)
        cv2.polylines(frame, [right_eye_upper.astype(int)], False, self.COLORS['info'], 1)
        cv2.polylines(frame, [mouth_outline.astype(int)], True, self.COLORS['mouth_landmarks'], 2)
        
        fps = 1.0 / np.mean(self.frame_times) if len(self.frame_times) > 0 else 0
        cv2.putText(frame, f"FPS:{fps:.0f}", (w - 85, 20), 
                   cv2.FONT_HERSHEY_SIMPLEX, 0.4, self.COLORS['info'], 1)
        
        self.draw_top_alert(frame, w)
        self.draw_driver_metrics(frame, avg_ear, mar, metrics)
        self.draw_head_pose(frame, w, pitch, yaw, roll)
        self.draw_gaze(frame, w, gaze_vector)
        self.draw_advanced_analysis(frame, metrics)
        self.draw_context_merged(frame, w, h, avg_ear, mar)

    def draw_top_alert(self, frame, w):
        banner_w = 650
        banner_x = (w - banner_w) // 2
        
        if self.fatigue_level >= 4:
            border_col = self.COLORS['critical']
            text_col = self.COLORS['critical_bg']
            bg_col = self.COLORS['panel_bg']
        elif self.fatigue_level >= 2:
            border_col = self.COLORS['warning']
            text_col = self.COLORS['warning']
            bg_col = self.COLORS['panel_bg']
        else:
            border_col = self.COLORS['safe']
            text_col = self.COLORS['safe']
            bg_col = self.COLORS['panel_bg']
        
        overlay = frame.copy()
        cv2.rectangle(overlay, (banner_x, 10), (banner_x + banner_w, 70), bg_col, -1)
        cv2.addWeighted(overlay, 0.7, frame, 0.3, 0, frame)
        cv2.rectangle(frame, (banner_x, 10), (banner_x + banner_w, 70), border_col, 2)
        
        status_text = self.confirmed_state
        font_scale = 0.5 if len(status_text) > 30 else 0.65
        cv2.putText(frame, status_text, (banner_x + 20, 45), 
                   cv2.FONT_HERSHEY_SIMPLEX, font_scale, text_col, 2)
        
        badge_x = banner_x + 10
        badge_y = 52
        cv2.rectangle(frame, (badge_x, badge_y), (badge_x + 100, badge_y + 15), 
                     self.COLORS['safe_bg'], -1)
        cv2.rectangle(frame, (badge_x, badge_y), (badge_x + 100, badge_y + 15), 
                     self.COLORS['safe_border'], 1)
        cv2.putText(frame, "Confirmed", (badge_x + 5, badge_y + 11), 
                   cv2.FONT_HERSHEY_SIMPLEX, 0.35, self.COLORS['safe'], 1)

    def draw_driver_metrics(self, frame, avg_ear, mar, metrics):
        overlay = frame.copy()
        cv2.rectangle(overlay, (10, 80), (350, 300), self.COLORS['panel_bg'], -1)
        cv2.addWeighted(overlay, 0.7, frame, 0.3, 0, frame)
        
        y = 100
        info_col = self.COLORS['info']
        
        if self.calibration_complete and metrics:
            shift_h = self.calculate_shift_duration()
            perclos = metrics.get('perclos', 0)
            blinks = metrics.get('blink_rate', 0)
            yawns = metrics.get('yawn_frequency', 0)
            microsleeps = metrics.get('micro_sleep_count', 0)
            dfri = metrics.get('dfri_score', 0)
            urgency = metrics.get('break_urgency', "None")
            
            def get_metric_color(value, warn_thresh, crit_thresh):
                if value >= crit_thresh:
                    return self.COLORS['critical']
                elif value >= warn_thresh:
                    return self.COLORS['warning']
                return self.COLORS['safe']
            
            if dfri >= 80: dfri_col = self.COLORS['critical']
            elif dfri >= 60: dfri_col = self.COLORS['severe']
            elif dfri >= 40: dfri_col = self.COLORS['high']
            elif dfri >= 20: dfri_col = self.COLORS['moderate']
            else: dfri_col = self.COLORS['safe']

            if urgency == "CRITICAL": urg_col = self.COLORS['critical']
            elif urgency == "SEVERE": urg_col = self.COLORS['severe']
            elif urgency == "HIGH": urg_col = self.COLORS['high']
            elif urgency == "MODERATE": urg_col = self.COLORS['info']
            else: urg_col = self.COLORS['safe']
            
            lines = [
                (f"Driver: {self.driver_setup.driver_name}", self.COLORS['primary_text']),
                (f"Shift: {self.driver_setup.shift_type} ({shift_h:.1f}h)", self.COLORS['muted_text']),
                (f"DFRI Score: {dfri:.1f}/100", dfri_col),
                (f"Break Urgency: {urgency}", urg_col),
                (f"PERCLOS: {perclos:.1f}%", get_metric_color(perclos, 15, 20)),
                (f"EAR: {avg_ear:.3f} (Base: {self.baseline_ear:.3f})", get_metric_color((self.baseline_ear - avg_ear)*100, 5, 10) if avg_ear < self.baseline_ear else self.COLORS['safe']),
                (f"Blinks(30s): {blinks}", get_metric_color(10-blinks, 7, 10) if blinks < 10 else self.COLORS['safe']),
                (f"Yawns(2min): {yawns} (Total: {self.total_yawns})", get_metric_color(yawns, 3, 5)),
                (f"Micro-sleeps: {microsleeps} (Total: {self.total_micro_sleeps})", get_metric_color(microsleeps, 2, 4)),
                (f"Risk: {metrics.get('combined_risk', 1.0):.2f}x", get_metric_color(metrics.get('combined_risk', 1.0), 1.5, 2.0))
            ]
        else:
            lines = [
                (f"Driver: {self.driver_setup.driver_name}", self.COLORS['primary_text']),
                ("Calibrating...", self.COLORS['warning']),
                ("Keep face visible", self.COLORS['muted_text']),
                ("Blink normally", self.COLORS['muted_text'])
            ]
        
        for i, (text, color) in enumerate(lines):
            cv2.putText(frame, text, (20, y + i*22), 
                       cv2.FONT_HERSHEY_SIMPLEX, 0.42, color, 1)

    def draw_head_pose(self, frame, w, pitch, yaw, roll):
        box_x, box_y = w - 200, 80
        cv2.rectangle(frame, (box_x, box_y), (box_x + 190, box_y + 100), self.COLORS['panel_bg'], -1)
        cv2.rectangle(frame, (box_x, box_y), (box_x + 190, box_y + 100), self.COLORS['primary_text'], 1)
        
        cv2.putText(frame, "HEAD POSE", (box_x + 50, box_y + 20), 
                   cv2.FONT_HERSHEY_SIMPLEX, 0.5, self.COLORS['primary_text'], 1)
        
        pitch_col = self.COLORS['critical'] if abs(pitch) > 20 else (self.COLORS['warning'] if abs(pitch) > 10 else self.COLORS['safe'])
        yaw_col = self.COLORS['critical'] if abs(yaw) > 30 else (self.COLORS['warning'] if abs(yaw) > 15 else self.COLORS['safe'])
        
        cv2.putText(frame, f"Pitch: {pitch:.1f}", (box_x + 10, box_y + 45), 
                   cv2.FONT_HERSHEY_SIMPLEX, 0.4, pitch_col, 1)
        cv2.putText(frame, f"Yaw: {yaw:.1f}", (box_x + 10, box_y + 65), 
                   cv2.FONT_HERSHEY_SIMPLEX, 0.4, yaw_col, 1)
        cv2.putText(frame, f"Roll: {roll:.1f}", (box_x + 10, box_y + 85), 
                   cv2.FONT_HERSHEY_SIMPLEX, 0.4, self.COLORS['muted_text'], 1)
        
        center_x, center_y = box_x + 150, box_y + 60
        radius = 25
        cv2.circle(frame, (center_x, center_y), radius, self.COLORS['muted_text'], 2)
        
        indicator_x = int(center_x + (yaw / 60) * radius)
        indicator_y = int(center_y + (pitch / 60) * radius)
        cv2.circle(frame, (indicator_x, indicator_y), 4, pitch_col, -1)

    def draw_gaze(self, frame, w, gaze_vector):
        box_x, box_y = w - 200, 190
        cv2.rectangle(frame, (box_x, box_y), (box_x + 190, box_y + 85), self.COLORS['panel_bg'], -1)
        cv2.rectangle(frame, (box_x, box_y), (box_x + 190, box_y + 85), self.COLORS['primary_text'], 1)
        
        cv2.putText(frame, "GAZE", (box_x + 70, box_y + 20), 
                   cv2.FONT_HERSHEY_SIMPLEX, 0.5, self.COLORS['primary_text'], 1)
        
        center_x, center_y = box_x + 95, box_y + 55
        radius = 25
        cv2.circle(frame, (center_x, center_y), radius, self.COLORS['muted_text'], 2)
        
        gaze_x = int(center_x + gaze_vector[0] * 500)
        gaze_y = int(center_y + gaze_vector[1] * 500)
        gaze_x = max(center_x - radius, min(center_x + radius, gaze_x))
        gaze_y = max(center_y - radius, min(center_y + radius, gaze_y))
        
        gaze_mag = np.linalg.norm(gaze_vector)
        gaze_col = self.COLORS['critical'] if gaze_mag > 0.18 else (self.COLORS['warning'] if gaze_mag > 0.10 else self.COLORS['safe'])
        cv2.circle(frame, (gaze_x, gaze_y), 4, gaze_col, -1)
        
        if self.distraction_duration > 0:
            cv2.putText(frame, f"Distracted: {self.distraction_duration:.1f}s", 
                       (box_x + 10, box_y + 40), 
                       cv2.FONT_HERSHEY_SIMPLEX, 0.35, self.COLORS['critical'], 1)

    def draw_advanced_analysis(self, frame, metrics):
        if not self.calibration_complete or not metrics:
            return
        
        h, w = frame.shape[:2]
        overlay = frame.copy()
        cv2.rectangle(overlay, (10, 310), (350, 460), self.COLORS['panel_bg'], -1)
        cv2.addWeighted(overlay, 0.7, frame, 0.3, 0, frame)
        
        cv2.putText(frame, "ADVANCED ANALYSIS", (20, 330), 
                   cv2.FONT_HERSHEY_SIMPLEX, 0.5, self.COLORS['warning'], 1)
        
        if metrics.get('recovery_status', False):
            cv2.putText(frame, "RECOVERED", (230, 330), 
                       cv2.FONT_HERSHEY_SIMPLEX, 0.4, self.COLORS['safe'], 1)
        
        y = 355
        
        droop = metrics.get('droopiness', 0)
        lower_sag = metrics.get('lower_lid_sag', 0)
        bags = metrics.get('eye_bags', 0)
        strain = metrics.get('wrinkles', 0)
        
        def analysis_color(val):
            if val >= 0.6:
                return self.COLORS['critical']
            elif val >= 0.3:
                return self.COLORS['warning']
            return self.COLORS['safe']
        
        cv2.putText(frame, f"Upper Droop: {droop*100:.0f}%", (20, y), 
                   cv2.FONT_HERSHEY_SIMPLEX, 0.4, analysis_color(droop), 1)
        cv2.putText(frame, f"Lower Sag: {lower_sag*100:.0f}%", (20, y + 22), 
                   cv2.FONT_HERSHEY_SIMPLEX, 0.4, analysis_color(lower_sag), 1)
        cv2.putText(frame, f"Eye Bags: {bags*100:.0f}%", (20, y + 44), 
                   cv2.FONT_HERSHEY_SIMPLEX, 0.4, analysis_color(bags), 1)
        cv2.putText(frame, f"Eye Strain: {strain*100:.0f}%", (20, y + 66), 
                   cv2.FONT_HERSHEY_SIMPLEX, 0.4, analysis_color(strain), 1)
        
        bar_y = y + 88
        bar_width = 320
        bar_height = 6
        
        metrics_bars = [
            (droop, analysis_color(droop)),
            (lower_sag, analysis_color(lower_sag)),
            (bags, analysis_color(bags)),
            (strain, analysis_color(strain))
        ]
        
        for i, (value, color) in enumerate(metrics_bars):
            y_pos = bar_y + i * 10
            cv2.rectangle(frame, (20, y_pos), (20 + bar_width, y_pos + bar_height), (50, 50, 50), -1)
            fill = int(min(value, 1.0) * bar_width)
            cv2.rectangle(frame, (20, y_pos), (20 + fill, y_pos + bar_height), color, -1)

    def draw_context_merged(self, frame, w, h, avg_ear, mar):
        panel_x = w - 420
        panel_y = h - 110
        panel_w = 410
        panel_h = 100
        
        overlay = frame.copy()
        cv2.rectangle(overlay, (panel_x, panel_y), (panel_x + panel_w, panel_y + panel_h), 
                     self.COLORS['panel_bg'], -1)
        cv2.addWeighted(overlay, 0.7, frame, 0.3, 0, frame)
        
        ctx_x = panel_x + 10
        y = panel_y + 20
        
        current_time = datetime.now().strftime("%H:%M:%S")
        current_date = datetime.now().strftime("%m/%d")
        
        cv2.putText(frame, f"Time: {current_time}", (ctx_x, y), 
                   cv2.FONT_HERSHEY_SIMPLEX, 0.38, self.COLORS['info'], 1)
        cv2.putText(frame, f"Date: {current_date}", (ctx_x, y + 18), 
                   cv2.FONT_HERSHEY_SIMPLEX, 0.35, self.COLORS['muted_text'], 1)
        cv2.putText(frame, f"Period: {self.current_time_of_day[:15]}", (ctx_x, y + 36), 
                   cv2.FONT_HERSHEY_SIMPLEX, 0.35, self.COLORS['warning'], 1)
        cv2.putText(frame, f"Light: {self.lighting_condition}", (ctx_x, y + 54), 
                   cv2.FONT_HERSHEY_SIMPLEX, 0.35, self.COLORS['info'], 1)
        cv2.putText(frame, f"Weather: {self.weather_estimate[:18]}", (ctx_x, y + 72), 
                   cv2.FONT_HERSHEY_SIMPLEX, 0.35, self.COLORS['info'], 1)
        
        bar_x = panel_x + 220
        bar_y = panel_y + 20
        bar_width = 170
        bar_height = 14
        
        cv2.putText(frame, f"EAR: {avg_ear:.2f}", (bar_x, bar_y - 3), 
                   cv2.FONT_HERSHEY_SIMPLEX, 0.35, self.COLORS['primary_text'], 1)
        cv2.rectangle(frame, (bar_x, bar_y), (bar_x + bar_width, bar_y + bar_height), (50, 50, 50), -1)
        
        ear_norm = min(avg_ear / 0.4, 1.0)
        ear_fill = int(ear_norm * bar_width)
        ear_col = self.COLORS['safe'] if avg_ear > 0.20 else (self.COLORS['warning'] if avg_ear > 0.18 else self.COLORS['critical'])
        cv2.rectangle(frame, (bar_x, bar_y), (bar_x + ear_fill, bar_y + bar_height), ear_col, -1)
        
        thresh_x = int((0.20 / 0.4) * bar_width)
        cv2.line(frame, (bar_x + thresh_x, bar_y - 2), (bar_x + thresh_x, bar_y + bar_height + 2), self.COLORS['warning'], 2)
        
        bar_y += 30
        cv2.putText(frame, f"MAR: {mar:.2f}", (bar_x, bar_y - 3), 
                   cv2.FONT_HERSHEY_SIMPLEX, 0.35, self.COLORS['primary_text'], 1)
        cv2.rectangle(frame, (bar_x, bar_y), (bar_x + bar_width, bar_y + bar_height), (50, 50, 50), -1)
        
        mar_norm = min(mar / 1.0, 1.0)
        mar_fill = int(mar_norm * bar_width)
        mar_col = self.COLORS['critical'] if mar > 0.75 else (self.COLORS['warning'] if mar > 0.60 else self.COLORS['safe'])
        cv2.rectangle(frame, (bar_x, bar_y), (bar_x + mar_fill, bar_y + bar_height), mar_col, -1)
        
        mar_thresh_x = int((0.75 / 1.0) * bar_width)
        cv2.line(frame, (bar_x + mar_thresh_x, bar_y - 2), (bar_x + mar_thresh_x, bar_y + bar_height + 2), self.COLORS['warning'], 2)
        
        if self.is_yawning:
            cv2.putText(frame, "YAWNING!", (bar_x, bar_y + 32), 
                       cv2.FONT_HERSHEY_SIMPLEX, 0.5, self.COLORS['critical'], 2)

    
    def process_frame(self, frame):
        frame_start = time.time()
        h, w, _ = frame.shape
    
        self.lighting_risk_factor = self.analyze_lighting_conditions(frame)
        
        frame_gray = cv2.cvtColor(frame, cv2.COLOR_BGR2GRAY)
        rgb_frame = cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)
        results = self.face_mesh.process(rgb_frame)
        
        if results.multi_face_landmarks:
            for face_landmarks in results.multi_face_landmarks:
                landmarks = face_landmarks.landmark
                
                left_eye_contour = self.extract_landmarks(landmarks, self.LEFT_EYE_CONTOUR, w, h)
                right_eye_contour = self.extract_landmarks(landmarks, self.RIGHT_EYE_CONTOUR, w, h)
                left_eye_upper = self.extract_landmarks(landmarks, self.LEFT_EYE_UPPER, w, h)
                left_eye_lower = self.extract_landmarks(landmarks, self.LEFT_EYE_LOWER, w, h)
                right_eye_upper = self.extract_landmarks(landmarks, self.RIGHT_EYE_UPPER, w, h)
                right_eye_lower = self.extract_landmarks(landmarks, self.RIGHT_EYE_LOWER, w, h)
                left_eye_region = self.extract_landmarks(landmarks, self.LEFT_EYE_REGION, w, h)
                right_eye_region = self.extract_landmarks(landmarks, self.RIGHT_EYE_REGION, w, h)
                left_under_eye = self.extract_landmarks(landmarks, self.LEFT_UNDER_EYE, w, h)
                right_under_eye = self.extract_landmarks(landmarks, self.RIGHT_UNDER_EYE, w, h)
                mouth_outline = self.extract_landmarks(landmarks, [61, 146, 91, 181, 84, 17, 314, 405, 321, 375, 291, 308], w, h)
                
                left_ear = self.calculate_precise_ear(left_eye_contour)
                right_ear = self.calculate_precise_ear(right_eye_contour)
                avg_ear = (left_ear + right_ear) / 2.0
                self.ear_values.append(avg_ear)
                
                left_droop, left_height = self.analyze_eyelid_droopiness(left_eye_upper, left_eye_lower, self.baseline_upper_lid_position)
                right_droop, right_height = self.analyze_eyelid_droopiness(right_eye_upper, right_eye_lower, self.baseline_upper_lid_position)
                avg_droopiness = (left_droop + right_droop) / 2.0
                self.droopiness_history.append(avg_droopiness)
                
                left_lower_sag, _ = self.analyze_lower_eyelid_sagging(left_eye_lower, self.baseline_upper_lid_position)
                right_lower_sag, _ = self.analyze_lower_eyelid_sagging(right_eye_lower, self.baseline_upper_lid_position)
                avg_lower_sag = (left_lower_sag + right_lower_sag) / 2.0
                self.lower_lid_history.append(avg_lower_sag)
                
                left_bags = self.analyze_eye_bags(frame_gray, left_under_eye)
                right_bags = self.analyze_eye_bags(frame_gray, right_under_eye)
                avg_bags = (left_bags + right_bags) / 2.0
                self.eye_bags_history.append(avg_bags)
                
                left_wrinkles = self.analyze_eye_wrinkles(frame_gray, left_eye_region)
                right_wrinkles = self.analyze_eye_wrinkles(frame_gray, right_eye_region)
                avg_wrinkles = (left_wrinkles + right_wrinkles) / 2.0
                self.wrinkle_history.append(avg_wrinkles)
                
                if self.calibration_complete and self.baseline_ear:
                    ear_threshold = self.baseline_ear * 0.75   
                    ms_ear_threshold = self.baseline_ear * 0.65  
                else:
                    ear_threshold = self.BASE_EAR_THRESHOLD
                    ms_ear_threshold = self.MICRO_SLEEP_EAR_THRESHOLD

                if avg_ear < ear_threshold:
                    self.frame_counter += 1
                    if self.eye_closed_start is None:
                        self.eye_closed_start = time.time()
                else:
                    if 2 <= self.frame_counter <= 6:
                        closure_duration = time.time() - self.eye_closed_start if self.eye_closed_start else 0
                        if 0.05 <= closure_duration <= 0.25:   
                            self.total_blinks += 1
                            self.blink_timestamps.append(time.time())
                            print(f"👁️ BLINK #{self.total_blinks} - Duration: {closure_duration:.2f}s")
                            self.data_logger.log_event('blink', {
                                'blink_number': self.total_blinks,
                                'duration': closure_duration,
                                'ear': avg_ear
                            })
                    self.frame_counter = 0
                    self.eye_closed_start = None
                
                self.detect_micro_sleep(avg_ear, ms_ear_threshold)
                mar, jaw_drop, mouth_texture = self.analyze_mouth_for_yawn(landmarks, frame_gray, w, h)
                pitch, yaw, roll = self.calculate_head_pose(landmarks, w, h)
                self.head_pitch_history.append(pitch)
                self.head_yaw_history.append(yaw)
                self.head_roll_history.append(roll)
                
                if pitch > 20:
                    if not self.looking_down:
                        self.looking_down = True
                        self.looking_down_start = time.time()
                    else:
                        self.looking_down_duration = time.time() - self.looking_down_start
                else:
                    self.looking_down = False
                    self.looking_down_duration = 0
                
                gaze_vector, gaze_magnitude = self.detect_gaze(landmarks, w, h)
                self.gaze_history.append(gaze_vector)
                self.gaze_deviations.append(gaze_magnitude)
                
                if gaze_magnitude > 0.18:
                    if self.distraction_start is None:
                        self.distraction_start = time.time()
                    else:
                        self.distraction_duration = time.time() - self.distraction_start
                else:
                    self.distraction_start = None
                    self.distraction_duration = 0
                
                perclos = 0
                blink_rate = 0
                yawn_freq = 0
                microsleep_count = len(self.micro_sleep_events)
                avg_droop = 0
                avg_bags = 0
                avg_sag = 0
                avg_wrinkles = 0
                avg_jaw = 0
                avg_pitch = 0
                avg_yaw = 0
                combined_risk = 1.0
                
                if not self.calibration_complete:
                    avg_upper_height = (left_height + right_height) / 2
                    self.calibrate(avg_ear, mar, avg_upper_height)
                    metrics = {}
                else:
                    perclos = self.calculate_perclos()
                    recent_blinks = [t for t in self.blink_timestamps if time.time() - t < 30]
                    blink_rate = len(recent_blinks)
                    recent_yawns = [t for t in self.yawn_timestamps if time.time() - t < 120]
                    yawn_freq = len(recent_yawns)
                    
                    avg_droop = np.mean(list(self.droopiness_history)[-30:]) if len(self.droopiness_history) >= 30 else 0
                    avg_bags = np.mean(list(self.eye_bags_history)[-30:]) if len(self.eye_bags_history) >= 30 else 0
                    avg_sag = np.mean(list(self.lower_lid_history)[-30:]) if len(self.lower_lid_history) >= 30 else 0
                    avg_wrinkles = np.mean(list(self.wrinkle_history)[-30:]) if len(self.wrinkle_history) >= 30 else 0
                    avg_jaw = np.mean(list(self.jaw_drop_history)[-30:]) if len(self.jaw_drop_history) >= 30 else 0
                    avg_pitch = np.mean(list(self.head_pitch_history)[-30:]) if len(self.head_pitch_history) >= 30 else 0
                    avg_yaw = np.mean(list(self.head_yaw_history)[-30:]) if len(self.head_yaw_history) >= 30 else 0
                    
                    shift_factor = 1.0 + (self.shift_duration_hours * 0.1)
                    circadian_factor = self.get_circadian_risk_factor()
                    combined_risk = shift_factor * circadian_factor * self.lighting_risk_factor
                    
                    self.dfri_score = self.calculate_dfri_score(
                        perclos, blink_rate, yawn_freq, avg_pitch, avg_yaw,
                        self.shift_duration_hours, len(self.micro_sleep_events), avg_droop
                    )
                    self.dfri_history.append(self.dfri_score)
                    self.peak_dfri = max(self.peak_dfri, self.dfri_score)
                    self.dfri_sum += self.dfri_score
                    self.dfri_count += 1
                    
                    break_rec = self.generate_break_recommendation(
                        self.dfri_score, self.shift_duration_hours, 
                        self.total_micro_sleeps, perclos, yawn_freq
                    )
                    
                    if break_rec and break_rec['urgency'] in ['HIGH', 'SEVERE', 'CRITICAL']:
                        self.show_break_recommendation_window(break_rec)
                        print(f"💡 BREAK RECOMMENDATION: {break_rec['message']}")
                    
                    metrics = {
                        'perclos': perclos, 'blink_rate': blink_rate, 'yawn_frequency': yawn_freq,
                        'micro_sleep_count': len(self.micro_sleep_events), 'droopiness': avg_droop,
                        'eye_bags': avg_bags, 'lower_lid_sag': avg_sag, 'wrinkles': avg_wrinkles,
                        'jaw_drop': avg_jaw, 'combined_risk': combined_risk,
                        'recovery_status': self.recovery_confirmed,
                        'dfri_score': self.dfri_score, 'break_urgency': self.break_urgency
                    }
                    
                    if self.frame_counter % 30 == 0:
                        metrics_dict = {
                            'timestamp': time.time(), 'datetime': datetime.now().isoformat(),
                            'session_time_seconds': time.time() - self.session_start_time,
                            'ear': avg_ear, 'mar': mar, 'perclos': perclos,
                            'blink_rate': blink_rate, 'total_blinks': self.total_blinks,
                            'yawn_frequency': yawn_freq, 'total_yawns': self.total_yawns,
                            'micro_sleep_count': len(self.micro_sleep_events),
                            'total_micro_sleeps': self.total_micro_sleeps,
                            'dfri_score': self.dfri_score, 'fatigue_level': self.fatigue_level,
                            'fatigue_state': self.confirmed_state, 'droopiness': avg_droop,
                            'eye_bags': avg_bags, 'lower_lid_sag': avg_sag, 'wrinkles': avg_wrinkles,
                            'head_pitch': avg_pitch, 'head_yaw': avg_yaw,
                            'head_roll': np.mean(list(self.head_roll_history)[-30:]) if len(self.head_roll_history) >= 30 else 0,
                            'gaze_magnitude': np.mean(list(self.gaze_deviations)[-30:]) if len(self.gaze_deviations) >= 30 else 0,
                            'shift_duration_hours': self.shift_duration_hours,
                            'lighting_condition': self.lighting_condition,
                            'circadian_risk': circadian_factor, 'combined_risk': combined_risk,
                            'alert_level': self.current_alert_level, 'break_urgency': self.break_urgency
                        }
                        self.data_logger.log_metrics(time.time(), time.time() - self.session_start_time, metrics_dict)
                        self.excel_logger.log_row(metrics_dict)
                
                self.fatigue_level = 0
                
                if self.actual_sleep_detected:
                    self.fatigue_level = 4
                    self.confirmed_state = "CRITICAL: Driver Sleeping"
                elif self.dfri_score >= 80:
                    self.fatigue_level = 4
                    self.confirmed_state = f"CRITICAL: Extreme Fatigue (DFRI {self.dfri_score:.0f})"
                elif microsleep_count >= 3:
                    self.fatigue_level = 4
                    self.confirmed_state = f"CRITICAL: {microsleep_count} Micro-Sleeps"
                elif perclos > 20:
                    self.fatigue_level = 3
                    self.confirmed_state = "Severe: High Eye Closure"
                elif microsleep_count >= 1:
                    self.fatigue_level = 3
                    self.confirmed_state = f"Severe: {microsleep_count} Micro-Sleep(s)"
                elif avg_droop > 0.25:
                    self.fatigue_level = 3
                    self.confirmed_state = "Severe: Droopy Eyelids"
                elif yawn_freq >= 4:
                    self.fatigue_level = 3
                    self.confirmed_state = "Severe: Frequent Yawning"
                elif avg_bags > 0.6:
                    self.fatigue_level = 2
                    self.confirmed_state = "Moderate: Eye Bags (Exhaustion)"
                elif yawn_freq >= 2:
                    self.fatigue_level = 2
                    self.confirmed_state = "Moderate: Yawning Detected"
                elif blink_rate < 3:
                    self.fatigue_level = 2
                    self.confirmed_state = "Moderate: Low Blink Rate"
                elif perclos > 10:
                    self.fatigue_level = 1
                    self.confirmed_state = "Mild: Elevated Eye Closure"
                else:
                    self.confirmed_state = "Normal"
                
                self.trigger_alert(self.fatigue_level, microsleep_count, avg_ear, pitch, yaw)
                self.metrics_summary = metrics
            
            self.draw_visualizations(frame, left_eye_contour, right_eye_contour,
                                left_eye_upper, right_eye_upper, left_eye_lower, right_eye_lower,
                                left_eye_region, right_eye_region, left_under_eye, right_under_eye,
                                mouth_outline, avg_ear, mar, pitch, yaw, roll, gaze_vector, metrics)
        else:
            cv2.putText(frame, "No face detected", (50, 50), 
                    cv2.FONT_HERSHEY_SIMPLEX, 1, self.COLORS['critical'], 2)

        frame_time = time.time() - frame_start
        self.frame_times.append(frame_time)
        return frame

    def run(self):
        print("\n🎥 Initializing camera...")
        cap = None
        for cam_idx in [0, 1, 2]:
            cap = cv2.VideoCapture(cam_idx)
            if cap.isOpened():
                ret, _ = cap.read()
                if ret:
                    print(f"✅ Camera {cam_idx} ready!")
                    break
                cap.release()
                cap = None
        
        if cap is None:
            print("\n❌ Cannot access webcam")
            return
        
        cap.set(cv2.CAP_PROP_FRAME_WIDTH, 960)
        cap.set(cv2.CAP_PROP_FRAME_HEIGHT, 540)
        cap.set(cv2.CAP_PROP_FPS, 30)
        
        print(f"\n{'='*70}")
        print("🚗 ADVANCED FATIGUE DETECTION - COMPLETE VERSION WITH DATA LOGGING")
        print(f"{'='*70}")
        print("\n🎮 CONTROLS:")
        print("   'q' - Quit and generate report")
        print("   'r' - Reset calibration")
        print("   's' - Quick stats")
        print("   'g' - Generate visualizations now")
        print("   'v' - View session data info")
        print(f"{'='*70}\n")
        
        try:
            while cap.isOpened():
                ret, frame = cap.read()
                if not ret:
                    break
                
                frame = cv2.flip(frame, 1)
                frame = self.process_frame(frame)
                
                cv2.imshow('Advanced Fatigue Detection', frame)
                
                key = cv2.waitKey(1) & 0xFF
                if key == ord('q'):
                    break
                elif key == ord('r'):
                    print("\n🔄 Recalibrating...")
                    self.session_start_time = None
                    self.calibration_complete = False
                    self.calibration_ear_values = []
                    self.calibration_mar_values = []
                    print("✅ Calibration reset (counters preserved)")
                elif key == ord('s'):
                    print(f"\n📊 QUICK STATS:")
                    print(f"   Current DFRI: {self.dfri_score:.1f}/100")
                    print(f"   Peak DFRI:    {self.peak_dfri:.1f}/100")
                    print(f"   Total Yawns:  {self.total_yawns}")
                    print(f"   Break Recs:   {self.total_break_recommendations}")
                    print(f"   State:        {self.confirmed_state}")
                elif key == ord('g'):
                    print("\n📈 Generating visualizations...")
                    self.data_logger.generate_fatigue_timeline()
                    self.data_logger.generate_fatigue_heatmap()
                    self.data_logger.generate_event_distribution()
                    print("✅ Visualizations generated!")
                elif key == ord('v'):
                    print(f"\n📁 Session data directory: {self.data_logger.session_dir}")
                    print(f"   Metrics logged: {len(self.data_logger.metrics_log)}")
                    print(f"   Events logged: {len(self.data_logger.event_log)}")
                    print(f"   Alerts logged: {len(self.data_logger.alert_log)}")
        
        except KeyboardInterrupt:
            print("\n⚠️ Interrupted")
        finally:
            self.stop_continuous_alarm()
            cap.release()
            cv2.destroyAllWindows()
            
            stats = self.calculate_session_statistics()
            if stats:
                stats['session_start_time'] = self.session_start_time
            
            self.display_session_summary()
            
            print("\n" + "="*70)
            print("📊 GENERATING POST-DRIVE ANALYTICS")
            print("="*70)
            
            print("\n📈 Creating fatigue timeline...")
            self.data_logger.generate_fatigue_timeline()
            
            print("🔥 Creating fatigue heatmap...")
            self.data_logger.generate_fatigue_heatmap()
            
            print("📊 Creating event distribution charts...")
            self.data_logger.generate_event_distribution()
            
            print("\n📄 Generating session summary...")
            self.data_logger.generate_session_summary(stats)
            
            print("\n" + "="*70)
            print("✅ ALL DATA SAVED SUCCESSFULLY")
            print("="*70)
            print(f"\n📁 Data Location: {self.data_logger.session_dir}")
            print(f"   - metrics.csv: Real-time metrics data")
            print(f"   - events.json: All events (blinks, yawns, micro-sleeps)")
            print(f"   - alerts.json: All alert events")
            print(f"   - session_summary.json: Complete session summary")
            print(f"   - fatigue_data.xlsx: Excel data sheet")
            print(f"   - visualizations/: Timeline, heatmap, and distribution charts")
            print(f"\n📊 Excel Data Sheet: {self.excel_logger.EXCEL_PATH}")
            
            if stats:
                print("\n📋 Opening post-drive report...")
                self.data_logger.show_post_drive_report(stats)
            
            print("\n" + "="*70)
            print("🚗 THANK YOU FOR USING THE FATIGUE DETECTION SYSTEM")
            print("="*70 + "\n")

if __name__ == "__main__":
    setup = AutoDriverShiftManager()
    detector = AdvancedFatigueDetector(setup)
    detector.run()