import tkinter as tk
from tkinter import filedialog, messagebox
import fitz
from docx import Document
import win32com.client
import threading

# ✔ Stable Windows Speech Engine
engine = win32com.client.Dispatch("SAPI.SpVoice")


class App:

    def __init__(self, root):

        self.root = root
        self.root.title("Smart Document Reader")
        self.root.geometry("950x700")
        self.root.configure(bg="#0f172a")

        self.text = ""
        self.sentences = []
        self.index = 0

        self.running = False
        self.paused = False

        # ---------- HEADER ----------
        header = tk.Frame(root, bg="#111827", height=60)
        header.pack(fill="x")

        tk.Label(
            header,
            text="📚 Smart Document Reader",
            bg="#111827",
            fg="white",
            font=("Segoe UI", 18, "bold")
        ).pack(pady=15)

        # ---------- BUTTONS ----------
        panel = tk.Frame(root, bg="#0f172a")
        panel.pack(pady=10)

        def btn(text, color, cmd):
            return tk.Button(
                panel,
                text=text,
                command=cmd,
                width=12,
                font=("Segoe UI", 10, "bold"),
                bg=color,
                fg="white",
                relief="flat",
                cursor="hand2"
            )

        btn("📂 Open", "#2563eb", self.open_file).grid(row=0, column=0, padx=5)
        btn("📝 Summary", "#f59e0b", self.make_summary).grid(row=0, column=1, padx=5)
        btn("▶ Start", "#22c55e", self.start).grid(row=0, column=2, padx=5)
        btn("⏸ Pause", "#eab308", self.pause).grid(row=0, column=3, padx=5)
        btn("▶ Resume", "#38bdf8", self.resume).grid(row=0, column=4, padx=5)
        btn("⏹ Stop", "#ef4444", self.stop).grid(row=0, column=5, padx=5)

        # ---------- SPEED ----------
        speed_frame = tk.Frame(root, bg="#0f172a")
        speed_frame.pack(pady=5)

        tk.Label(
            speed_frame,
            text="🎚 Speed Control",
            bg="#0f172a",
            fg="white",
            font=("Segoe UI", 11)
        ).pack()

        self.speed = tk.Scale(
            speed_frame,
            from_=50,
            to=300,
            orient="horizontal",
            bg="#0f172a",
            fg="white",
            troughcolor="#334155",
            length=300
        )
        self.speed.set(150)
        self.speed.pack()

        # ---------- TEXT BOX ----------
        self.box = tk.Text(
            root,
            wrap="word",
            font=("Segoe UI", 11),
            bg="#1e293b",
            fg="white",
            insertbackground="white"
        )
        self.box.pack(fill="both", expand=True, padx=15, pady=10)

        # ---------- STATUS ----------
        self.status = tk.Label(
            root,
            text="Ready",
            bg="#111827",
            fg="white",
            anchor="w",
            padx=10
        )
        self.status.pack(fill="x", side="bottom")

    # ---------------- FILE ----------------
    def open_file(self):

        file = filedialog.askopenfilename(
            filetypes=[("Files", "*.pdf *.txt *.docx")]
        )

        if not file:
            return

        if file.endswith(".pdf"):
            self.text = self.read_pdf(file)

        elif file.endswith(".txt"):
            with open(file, "r", encoding="utf-8") as f:
                self.text = f.read()

        elif file.endswith(".docx"):
            self.text = self.read_docx(file)

        self.box.delete("1.0", tk.END)
        self.box.insert(tk.END, self.text[:3000])

        self.status.config(text="File loaded")

    def read_pdf(self, file):
        pdf = fitz.open(file)
        txt = ""
        for p in pdf:
            txt += p.get_text()
        pdf.close()
        return txt

    def read_docx(self, file):
        doc = Document(file)
        return "\n".join(p.text for p in doc.paragraphs)

    # ---------------- SUMMARY ----------------
    def make_summary(self):

        self.sentences = [
            s.strip() for s in self.text.split(".")
            if len(s.strip()) > 20
        ][:8]

        self.index = 0

        self.box.delete("1.0", tk.END)
        self.box.insert(tk.END, ". ".join(self.sentences))

        self.status.config(text="Summary ready")

    # ---------------- START ----------------
    def start(self):

        if not self.sentences:
            messagebox.showerror("Error", "Make summary first")
            return

        self.running = True
        self.paused = False
        self.index = 0

        engine.Speak("", 2)

        threading.Thread(target=self.read_loop, daemon=True).start()

        self.status.config(text="Reading...")

    # ---------------- LOOP ----------------
    def read_loop(self):

        while self.index < len(self.sentences):

            if not self.running:
                return

            if self.paused:
                continue

            sentence = self.sentences[self.index]

            rate = self.speed.get()
            engine.Rate = int((rate - 150) / 10)

            engine.Speak(sentence)

            self.index += 1

        self.running = False
        self.status.config(text="Finished")

    # ---------------- PAUSE (FIXED) ----------------
    def pause(self):

        self.paused = True
        try:
            engine.Pause()
        except:
            pass

        self.status.config(text="Paused")

    # ---------------- RESUME (FIXED) ----------------
    def resume(self):

        if self.running:
            self.paused = False
            try:
                engine.Resume()
            except:
                pass

            self.status.config(text="Resumed")

    # ---------------- STOP ----------------
    def stop(self):

        self.running = False
        self.paused = False
        self.index = 0

        try:
            engine.Speak("", 2)
        except:
            pass

        self.status.config(text="Stopped")


root = tk.Tk()
App(root)
root.mainloop()