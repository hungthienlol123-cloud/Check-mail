import customtkinter as ctk
from tkinter import messagebox
import imaplib
import email
from email.header import decode_header
import threading
import pandas as pd
from datetime import datetime
import os
import subprocess

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")

class EmailCheckerApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("🚀 Email Checker Pro - Tự động mở Excel")
        self.geometry("1300x850")
        self.mail = None

        self.create_widgets()

    def create_widgets(self):
        sidebar = ctk.CTkFrame(self, width=280, corner_radius=0, fg_color="#1f1f1f")
        sidebar.pack(side="left", fill="y")

        ctk.CTkLabel(sidebar, text="📧 EMAIL CHECKER PRO", font=ctk.CTkFont(size=22, weight="bold")).pack(pady=30)

        ctk.CTkLabel(sidebar, text="Gmail:").pack(anchor="w", padx=25, pady=(10,0))
        self.email_entry = ctk.CTkEntry(sidebar, placeholder_text="you@gmail.com", height=40)
        self.email_entry.pack(padx=25, pady=8, fill="x")

        ctk.CTkLabel(sidebar, text="App Password:").pack(anchor="w", padx=25, pady=(15,0))
        self.pass_entry = ctk.CTkEntry(sidebar, placeholder_text="foglyvnnwaaylzhh", show="*", height=40)
        self.pass_entry.pack(padx=25, pady=8, fill="x")

        self.connect_btn = ctk.CTkButton(sidebar, text="🔗 KẾT NỐI", height=45, font=ctk.CTkFont(size=16), command=self.connect_email)
        self.connect_btn.pack(padx=25, pady=25, fill="x")

        self.status_label = ctk.CTkLabel(sidebar, text="Chưa kết nối", text_color="gray")
        self.status_label.pack(pady=10)

        # Main area
        main = ctk.CTkFrame(self)
        main.pack(side="right", fill="both", expand=True, padx=15, pady=15)

        self.email_list = ctk.CTkScrollableFrame(main, width=450)
        self.email_list.pack(side="left", fill="y", padx=(0,10))

        ctk.CTkLabel(self.email_list, text="📥 Inbox (50 email mới nhất)", font=ctk.CTkFont(size=16, weight="bold")).pack(pady=10)

        self.viewer = ctk.CTkFrame(main)
        self.viewer.pack(side="right", fill="both", expand=True)

        self.subject_lbl = ctk.CTkLabel(self.viewer, text="Chọn email để xem chi tiết", font=ctk.CTkFont(size=18, weight="bold"))
        self.subject_lbl.pack(pady=15)

        self.info_lbl = ctk.CTkLabel(self.viewer, text="")
        self.info_lbl.pack(pady=5)

        self.body = ctk.CTkTextbox(self.viewer, wrap="word")
        self.body.pack(fill="both", expand=True, padx=15, pady=10)

    def connect_email(self):
        email_user = self.email_entry.get().strip()
        password = self.pass_entry.get().strip()

        if not email_user or not password:
            messagebox.showwarning("Lỗi", "Vui lòng nhập đầy đủ!")
            return

        self.connect_btn.configure(state="disabled", text="Đang kết nối...")

        def thread_connect():
            try:
                self.mail = imaplib.IMAP4_SSL("imap.gmail.com")
                self.mail.login(email_user, password)
                self.mail.select("INBOX")
                
                self.after(0, lambda: [
                    self.status_label.configure(text="✅ Kết nối thành công!", text_color="green"),
                    self.fetch_and_export_emails(email_user)
                ])
            except Exception as e:
                self.after(0, lambda: messagebox.showerror("Lỗi", f"Đăng nhập thất bại:\n{str(e)}"))
            finally:
                self.after(0, lambda: self.connect_btn.configure(state="normal", text="🔗 KẾT NỐI"))

        threading.Thread(target=thread_connect, daemon=True).start()

    def fetch_and_export_emails(self, email_user):
        emails_data = []
        try:
            _, data = self.mail.search(None, "ALL")
            ids = data[0].split()[-50:]

            for eid in reversed(ids):
                _, msg_data = self.mail.fetch(eid, "(RFC822)")
                msg = email.message_from_bytes(msg_data[0][1])

                subject = decode_header(msg["Subject"])[0][0]
                if isinstance(subject, bytes):
                    subject = subject.decode(errors="ignore")

                emails_data.append({
                    "Từ": msg["From"],
                    "Tiêu đề": subject,
                    "Ngày": msg["Date"],
                })

                # Hiển thị danh sách
                btn = ctk.CTkButton(self.email_list, text=f"📧 {subject[:55]}...", anchor="w", height=35,
                                  command=lambda e=eid: self.show_email(e))
                btn.pack(pady=3, padx=10, fill="x")

            # Xuất Excel
            if emails_data:
                df = pd.DataFrame(emails_data)
                filename = f"emails_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
                df.to_excel(filename, index=False)

                self.after(0, lambda: [
                    messagebox.showinfo("Thành công", f"Đã xuất {len(emails_data)} email ra file:\n{filename}"),
                    self.open_excel_file(filename)
                ])
        except Exception as e:
            self.after(0, lambda: messagebox.showerror("Lỗi", str(e)))

    def open_excel_file(self, filename):
        """Tự động mở file Excel"""
        try:
            if os.name == 'nt':  # Windows
                os.startfile(filename)
            else:
                subprocess.call(['open', filename])
        except:
            messagebox.showinfo("Mở file", f"File đã được tạo: {filename}\nBạn có thể mở thủ công.")

    def show_email(self, eid):
        try:
            _, msg_data = self.mail.fetch(eid, "(RFC822)")
            msg = email.message_from_bytes(msg_data[0][1])

            subject = decode_header(msg["Subject"])[0][0]
            if isinstance(subject, bytes): subject = subject.decode()

            self.subject_lbl.configure(text=subject)
            self.info_lbl.configure(text=f"Từ: {msg.get('From')}\nNgày: {msg.get('Date')}")

            self.body.delete("1.0", "end")
            if msg.is_multipart():
                for part in msg.walk():
                    if part.get_content_type() == "text/plain":
                        text = part.get_payload(decode=True).decode(errors="ignore")
                        self.body.insert("1.0", text)
                        break
            else:
                text = msg.get_payload(decode=True).decode(errors="ignore")
                self.body.insert("1.0", text)
        except:
            pass

if __name__ == "__main__":
    app = EmailCheckerApp()
    app.mainloop()