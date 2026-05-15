import sys
import tkinter as tk
from tkinter import messagebox
import serial
import serial.tools.list_ports
import threading
import queue
import time
import datetime
import pygsheets
import logging
import smtplib
import requests
import warnings
import traceback
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from email.mime.application import MIMEApplication

# Isključivanje Google upozorenja o verziji Pythona
warnings.filterwarnings("ignore", category=FutureWarning)

# --- KONFIGURACIJA ---
GOOGLE_SHEET_ID = '1E_msWRe9RkZG2BYtczraR11NYiPSh_xEPQsaU9fIBNc'
SERVICE_ACCOUNT_KEY_PATH = "kartice-za-radno-vrijeme-f863a19f0104.json"
ZAPOSLENICI_SHEET_NAME = 'Zaposlenici'

SERIAL_PORT = '/dev/ttyUSB0' 
SERIAL_BAUDRATE = 9600

EMAIL_SENDER_ADDRESS = 'dusic.m55@gmail.com'
EMAIL_SENDER_PASSWORD = 'upisati!!!'
EMAIL_RECIPIENT_ADDRESS = 'dusic.m55@gmail.com'
SMTP_SERVER = 'smtp.gmail.com'
SMTP_PORT = 587

HR_MJESECI = {
    1: "siječnja", 2: "veljače", 3: "ožujka", 4: "travnja",
    5: "svibnja", 6: "lipnja", 7: "srpnja", 8: "kolovoza",
    9: "rujna", 10: "listopada", 11: "studenoga", 12: "prosinca"
}

logging.basicConfig(filename='aplikacija_log.log', level=logging.DEBUG, format='%(asctime)s - %(message)s')

# --- LOGIKA ZA GOOGLE SHEETS ---
class GoogleSheetsManager:
    def __init__(self, sheet_id, key_path, zaposlenici_sheet_name):
        self.sheet_id = sheet_id
        self.key_path = key_path
        self.zaposlenici_sheet_name = zaposlenici_sheet_name
        self.gc = pygsheets.authorize(service_file=self.key_path)
        self.zaposlenici_data = {}
        self._load_zaposlenici()

    def _load_zaposlenici(self):
        try:
            sh = self.gc.open_by_key(self.sheet_id)
            wks = sh.worksheet_by_title(self.zaposlenici_sheet_name)
            records = wks.get_all_records()
            for r in records:
                uid = str(r.get('UID', '')).strip()
                if uid:
                    self.zaposlenici_data[uid] = {'Ime': r.get('Ime', ''), 'Prezime': r.get('Prezime', '')}
        except Exception as e:
            logging.error(f"Greška kod učitavanja zaposlenika: {e}")

    def get_zaposlenik_info(self, uid):
        return self.zaposlenici_data.get(str(uid).strip())

    def _get_daily_sheet(self, date_str):
        sh = self.gc.open_by_key(self.sheet_id)
        try:
            return sh.worksheet_by_title(date_str)
        except pygsheets.exceptions.WorksheetNotFound:
            wks = sh.add_worksheet(title=date_str, rows="100", cols="10")
            headers = ["IME", "PREZIME", "UIDkartice", "DATUM", "DOLAZAK", "IZLAZAK_M", "POVRATAK_M", "ODLAZAK", "STATUS"]
            wks.update_row(1, values=headers)
            return wks

    def update_record(self, user_info, date_str, action, status):
        try:
            wks = self._get_daily_sheet(date_str)
            now_time = datetime.datetime.now().strftime("%H:%M:%S")
            uid_str = str(user_info.get('UID', '')).strip()
            
            all_rows = wks.get_all_values(include_tailing_empty_rows=False)
            
            if action == "DOLAZAK":
                new_row = [str(user_info.get('Ime', '')), str(user_info.get('Prezime', '')), uid_str, date_str, now_time, "", "", "", status]
                wks.update_row(len(all_rows) + 1, values=new_row)
                return True

            found_idx = -1
            for i, row in enumerate(all_rows):
                if len(row) > 2 and str(row[2]).strip() == uid_str:
                    found_idx = i + 1
            
            if found_idx != -1:
                col_map = {"ODLAZAK NA MARENDU": 6, "POVRATAK S MARENDE": 7, "ODLAZAK": 8}
                if action in col_map:
                    wks.update_value((found_idx, col_map[action]), now_time)
                wks.update_value((found_idx, 9), status)
                return True
            return False
        except Exception as e:
            logging.error(f"Greška pri upisu: {e}")
            raise e

    def get_current_status(self, uid, date_str):
        try:
            wks = self._get_daily_sheet(date_str)
            records = wks.get_all_records()
            user_recs = [r for r in records if str(r.get('UIDkartice', '')).strip() == str(uid).strip()]
            if not user_recs: return 'OTISAO', False
            last_rec = user_recs[-1]
            marenda_isk = True if last_rec.get('IZLAZAK_M') else False
            return last_rec.get('STATUS', 'OTISAO'), marenda_isk
        except: return 'OTISAO', False

# --- RAD S IZVJEŠTAJIMA ---
class MonthlyReportScheduler:
    def __init__(self, gsm):
        self.gsm = gsm
        self.last_checked = datetime.datetime.now().day

    def check_and_send(self):
        now = datetime.datetime.now()
        tomorrow = now + datetime.timedelta(days=1)
        
        if tomorrow.day == 1 and now.hour >= 23 and now.day != self.last_checked:
            try:
                sh = self.gsm.gc.open_by_key(self.gsm.sheet_id)
                month_prefix = now.strftime("%Y-%m")
                svi_listovi = sh.worksheets()
                listovi_za_obradu = [w for w in svi_listovi if w.title.startswith(month_prefix)]
                
                if not listovi_za_obradu: return

                for wks in svi_listovi:
                    if not wks.title.startswith(month_prefix):
                        try: wks.hidden = True
                        except: pass

                token = self.gsm.gc.oauth.token
                url = f"https://docs.google.com/spreadsheets/d/{self.gsm.sheet_id}/export?format=pdf&size=A4&portrait=true&fitw=true"
                headers = {'Authorization': f'Bearer {token}'}
                response = requests.get(url, headers=headers)

                for wks in svi_listovi: wks.hidden = False

                if response.status_code == 200:
                    msg = MIMEMultipart()
                    msg['From'] = EMAIL_SENDER_ADDRESS
                    msg['To'] = EMAIL_RECIPIENT_ADDRESS
                    msg['Subject'] = f"MJESEČNI IZVJEŠTAJ - {now.strftime('%m/%Y')}"
                    msg.attach(MIMEText("Izvještaj u privitku.", 'plain'))
                    part = MIMEApplication(response.content, Name=f"Izvjestaj_{month_prefix}.pdf")
                    part['Content-Disposition'] = f'attachment; filename="Izvjestaj_{month_prefix}.pdf"'
                    msg.attach(part)
                    
                    server = smtplib.SMTP(SMTP_SERVER, SMTP_PORT)
                    server.starttls()
                    server.login(EMAIL_SENDER_ADDRESS, EMAIL_SENDER_PASSWORD)
                    server.sendmail(EMAIL_SENDER_ADDRESS, EMAIL_RECIPIENT_ADDRESS, msg.as_string())
                    server.quit()

                    for wks in listovi_za_obradu:
                        try: sh.del_worksheet(wks)
                        except: pass

                    self.last_checked = now.day
            except Exception as e:
                logging.error(f"Kritična greška u mjesečnom procesu: {e}")

# --- SERIJSKA KOMUNIKACIJA ---
class SerialThread(threading.Thread):
    def __init__(self, port, data_queue):
        super().__init__()
        self.port, self.data_queue, self.running = port, data_queue, True
    def run(self):
        ser = None
        while self.running:
            if not ser:
                try: ser = serial.Serial(self.port, 9600, timeout=1)
                except: time.sleep(2); continue
            try:
                if ser.in_waiting > 0:
                    line = ser.readline().decode('utf-8').strip()
                    if "UID:" in line: self.data_queue.put(line.split("UID:")[1].strip())
            except: ser = None
            time.sleep(0.1)
    def stop(self): self.running = False

# --- GLAVNA GUI APLIKACIJA ---
class RFIDApp(tk.Tk):
    def __init__(self, gsm):
        super().__init__()
        self.gsm = gsm
        self.title("Sustav Evidencije Radnog Vremena")
        
        # Forsiranje Full Screen-a i rješavanje Linux bugova
        self.update_idletasks()
        self.attributes('-fullscreen', True)
        self.bind("<Escape>", lambda e: self.on_closing()) 

        # Gumb X za zatvaranje (Gore desno)
        self.close_btn = tk.Button(self, text="X", font=("Helvetica", 14), bg="red", fg="white", 
                                  command=self.on_closing, borderwidth=0)
        self.close_btn.place(relx=1.0, rely=0.0, anchor=tk.NE, width=40, height=40)

        # Glavna labela poruke
        self.main_label = tk.Label(self, text="Prislonite karticu...", font=("Helvetica", 32))
        self.main_label.place(relwidth=1.0, rely=0.3, anchor=tk.CENTER, relx=0.5)

        # Datum i vrijeme (Donji desni kut, vrijeme iznad datuma)
        self.time_label = tk.Label(self, text="", font=("Helvetica", 16), justify=tk.RIGHT)
        self.time_label.place(relx=1.0, rely=1.0, anchor=tk.SE, x=-20, y=-20)
        self.update_clock()

        # Okvir s gumbima (Inicijalno skriven)
        self.btn_frame = tk.Frame(self)
        self.btns = {}
        config = [("DOLAZAK", 0, 0, "#4CAF50"), ("ODLAZAK NA MARENDU", 0, 1, "#FFC107"), 
                  ("POVRATAK S MARENDE", 1, 0, "#03A9F4"), ("ODLAZAK", 1, 1, "#F44336")]
        for txt, r, c, col in config:
            b = tk.Button(self.btn_frame, text=txt, font=("Helvetica", 16, "bold"), bg=col, fg="white", 
                          width=22, height=3, command=lambda t=txt: self.handle_action(t))
            b.grid(row=r, column=c, padx=10, pady=10)
            self.btns[txt] = b

        # Zelena strelica (Nacrtana po slici)
        self.canvas_arrow = tk.Canvas(self, width=150, height=200, highlightthickness=0)
        self.draw_green_arrow()
        self.canvas_arrow.place(relx=0.5, rely=0.8, anchor=tk.CENTER)

        self.rfid_queue = queue.Queue()
        self.st = SerialThread(SERIAL_PORT, self.rfid_queue)
        self.st.daemon = True
        self.st.start()
        
        self.report_sch = MonthlyReportScheduler(gsm)
        self.check_rfid()
        self.check_mail_timer()

    def draw_green_arrow(self):
        # Točke poligona za strelicu koja izgleda kao na skici
        points = [45, 0, 105, 0, 105, 120, 150, 120, 75, 200, 0, 120, 45, 120]
        self.canvas_arrow.create_polygon(points, fill="#42d642", outline="#38b538", width=2)

    def update_clock(self):
        n = datetime.datetime.now()
        hr_d = f"{n.day}. {HR_MJESECI[n.month]} {n.year}."
        # Format: VRIJEME \n DATUM
        self.time_label.config(text=f"{n.strftime('%H:%M:%S')}\n{hr_d}")
        self.after(1000, self.update_clock)

    def check_rfid(self):
        try:
            uid = self.rfid_queue.get_nowait()
            self.process_card(uid)
        except queue.Empty: pass
        self.after(100, self.check_rfid)

    def process_card(self, uid):
        self.user = self.gsm.get_zaposlenik_info(uid)
        if self.user:
            self.user['UID'] = uid
            self.curr_status, self.m_isk = self.gsm.get_current_status(uid, datetime.datetime.now().strftime("%Y-%m-%d"))
            self.show_btns()
        else:
            self.main_label.config(text="Nepoznata kartica!", fg="red")
            self.after(3000, self.reset_ui)

    def show_btns(self):
        self.main_label.config(text=f"Zdravo, {self.user['Ime']}!", fg="black")
        self.canvas_arrow.place_forget() 
        self.btn_frame.place(relx=0.5, rely=0.6, anchor=tk.CENTER)
        
        for b in self.btns.values(): b.config(state=tk.DISABLED)
        
        if self.curr_status == 'OTISAO': self.btns["DOLAZAK"].config(state=tk.NORMAL)
        elif self.curr_status == 'NA_POSLU':
            self.btns["ODLAZAK NA MARENDU"].config(state=tk.NORMAL)
            self.btns["ODLAZAK"].config(state=tk.NORMAL)
        elif self.curr_status == 'NA_MARENDI': self.btns["POVRATAK S MARENDE"].config(state=tk.NORMAL)
        
        self.tout = self.after(15000, self.reset_ui)

    def handle_action(self, action):
        if hasattr(self, 'tout'): self.after_cancel(self.tout)
        self.btn_frame.place_forget()
        m = {"DOLAZAK": "NA_POSLU", "ODLAZAK NA MARENDU": "NA_MARENDI", "POVRATAK S MARENDE": "NA_POSLU", "ODLAZAK": "OTISAO"}
        if action == "ODLAZAK NA MARENDU" and getattr(self, 'm_isk', False):
            self.main_label.config(text="Marenda već iskorištena!", fg="red")
        else:
            try:
                uspjeh = self.gsm.update_record(self.user, datetime.datetime.now().strftime("%Y-%m-%d"), action, m[action])
                if uspjeh: self.main_label.config(text="Uspješno zabilježeno!", fg="green")
                else: self.main_label.config(text="Zapis nije pronađen!", fg="red")
            except: self.main_label.config(text="Greška pri spremanju!", fg="red")
        self.after(3000, self.reset_ui)

    def reset_ui(self):
        self.main_label.config(text="Prislonite karticu...", fg="black")
        self.btn_frame.place_forget()
        self.canvas_arrow.place(relx=0.5, rely=0.8, anchor=tk.CENTER)

    def check_mail_timer(self):
        self.report_sch.check_and_send()
        self.after(10 * 60 * 1000, self.check_mail_timer)

    def on_closing(self):
        self.st.stop()
        self.destroy()
        sys.exit()

if __name__ == "__main__":
    try:
        gsm = GoogleSheetsManager(GOOGLE_SHEET_ID, SERVICE_ACCOUNT_KEY_PATH, ZAPOSLENICI_SHEET_NAME)
        app = RFIDApp(gsm)
        app.mainloop()
    except Exception as e:
        print(f"Greška: {e}")