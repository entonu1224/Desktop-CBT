import tkinter as tk
from tkinter import messagebox, ttk
import json
import time
from openpyxl import Workbook, load_workbook
from datetime import datetime
import os

QUESTIONS_FILE = "questions.json"
RESULT_FILE = "results.xlsx"

# -------------------- DATA HANDLING --------------------
def load_questions():
    try:
        with open(QUESTIONS_FILE, "r") as f:
            return json.load(f)
    except:
        return []

def save_questions(questions):
    with open(QUESTIONS_FILE, "w") as f:
        json.dump(questions, f, indent=4)

def save_result_to_excel(name, score, total):
    if os.path.exists(RESULT_FILE):
        wb = load_workbook(RESULT_FILE)
        ws = wb.active
    else:
        wb = Workbook()
        ws = wb.active
        ws.append(["Full Name", "Score", "Total", "Percentage", "Date", "Time"])

    percentage = round((score / total) * 100, 2)
    now = datetime.now()

    ws.append([
        name,
        score,
        total,
        f"{percentage}%",
        now.strftime("%Y-%m-%d"),
        now.strftime("%H:%M:%S")
    ])

    wb.save(RESULT_FILE)

# -------------------- ADMIN PANEL --------------------
class AdminPanel:
    def __init__(self, root):
        self.root = root
        self.root.title("RMNS CBT ADMIN PANEL")
        self.root.geometry("650x550")

        tk.Label(root, text="RMNS CBT ADMIN PANEL", font=("Arial", 16, "bold")).pack(pady=10)

        frame = tk.Frame(root)
        frame.pack(pady=10)

        tk.Label(frame, text="Question").grid(row=0, column=0, sticky="w")
        self.q_entry = tk.Entry(frame, width=70)
        self.q_entry.grid(row=1, column=0, columnspan=2, pady=3)

        self.options = []
        for i in range(4):
            tk.Label(frame, text=f"Option {i+1}").grid(row=2+i, column=0, sticky="w")
            e = tk.Entry(frame, width=50)
            e.grid(row=2+i, column=1, pady=2)
            self.options.append(e)

        tk.Label(frame, text="Correct Option (1–4)").grid(row=6, column=0, sticky="w")
        self.correct = tk.Entry(frame, width=5)
        self.correct.grid(row=6, column=1, sticky="w")

        tk.Label(frame, text="Exam Time (minutes)").grid(row=7, column=0, sticky="w")
        self.time_entry = tk.Entry(frame, width=5)
        self.time_entry.grid(row=7, column=1, sticky="w")

        btn_frame = tk.Frame(root)
        btn_frame.pack(pady=15)

        tk.Button(btn_frame, text="Save Question", width=15, command=self.add_question).grid(row=0, column=0, padx=5)
        tk.Button(btn_frame, text="Save Time", width=15, command=self.save_time).grid(row=0, column=1, padx=5)
        tk.Button(btn_frame, text="Start CBT", width=15, command=self.start_cbt).grid(row=0, column=2, padx=5)
        tk.Button(btn_frame, text="View Results", width=15, command=self.view_results).grid(row=0, column=3, padx=5)

    def add_question(self):
        try:
            ans = int(self.correct.get()) - 1
            if ans not in range(4):
                raise ValueError
        except:
            messagebox.showerror("Error", "Correct option must be between 1 and 4")
            return

        q = self.q_entry.get()
        opts = [o.get() for o in self.options]

        self.questions = load_questions()
        self.questions.append({
            "question": q,
            "options": opts,
            "answer": ans
        })

        save_questions(self.questions)
        messagebox.showinfo("Saved", "Question saved successfully")

        self.q_entry.delete(0, tk.END)
        for o in self.options:
            o.delete(0, tk.END)
        self.correct.delete(0, tk.END)

    def save_time(self):
        with open("time.txt", "w") as f:
            f.write(self.time_entry.get())
        messagebox.showinfo("Saved", "Exam time saved")

    def start_cbt(self):
        self.root.destroy()
        root = tk.Tk()
        CBTApp(root)
        root.mainloop()

    def view_results(self):
        ResultsWindow(self.root)

# -------------------- RESULTS WINDOW --------------------
class ResultsWindow:
    def __init__(self, parent):
        self.win = tk.Toplevel(parent)
        self.win.title("CBT RESULTS")
        self.win.geometry("700x400")

        tk.Label(self.win, text="CBT RESULTS", font=("Arial", 14, "bold")).pack(pady=10)

        cols = ("Name", "Score", "Total", "Percentage", "Date", "Time")
        self.tree = ttk.Treeview(self.win, columns=cols, show="headings")

        for col in cols:
            self.tree.heading(col, text=col)
            self.tree.column(col, width=110)

        self.tree.pack(fill="both", expand=True)

        self.load_results()

    def load_results(self):
        if not os.path.exists(RESULT_FILE):
            return

        wb = load_workbook(RESULT_FILE)
        ws = wb.active

        for row in ws.iter_rows(min_row=2, values_only=True):
            self.tree.insert("", tk.END, values=row)

# -------------------- CBT APPLICATION --------------------
class CBTApp:
    def __init__(self, root):
        self.root = root
        self.root.title("RMNS CBT EXAM")
        self.root.geometry("600x450")

        self.questions = load_questions()
        self.index = 0
        self.score = 0
        self.selected = tk.IntVar()

        tk.Label(root, text="Enter Full Name", font=("Arial", 12)).pack(pady=10)
        self.name_entry = tk.Entry(root, width=40, font=("Arial", 11))
        self.name_entry.pack()

        tk.Button(root, text="Start Test", width=15, command=self.start_test).pack(pady=15)

    def start_test(self):
        self.name = self.name_entry.get()
        if not self.name:
            messagebox.showerror("Error", "Please enter your full name")
            return

        self.load_time()
        self.start_time = time.time()

        for widget in self.root.winfo_children():
            widget.destroy()

        self.timer_label = tk.Label(self.root, font=("Arial", 12, "bold"))
        self.timer_label.pack(pady=5)

        self.q_label = tk.Label(self.root, wraplength=500, font=("Arial", 11))
        self.q_label.pack(pady=15)

        self.radio_buttons = []
        for i in range(4):
            rb = tk.Radiobutton(self.root, variable=self.selected, value=i, font=("Arial", 10))
            rb.pack(anchor="w")
            self.radio_buttons.append(rb)

        tk.Button(self.root, text="Next", width=10, command=self.next_question).pack(pady=15)

        self.show_question()
        self.update_timer()

    def load_time(self):
        try:
            with open("time.txt", "r") as f:
                self.total_time = int(f.read()) * 60
        except:
            self.total_time = 300

    def update_timer(self):
        elapsed = int(time.time() - self.start_time)
        remaining = self.total_time - elapsed

        if remaining <= 0:
            self.finish_test()
            return

        mins, secs = divmod(remaining, 60)
        self.timer_label.config(text=f"Time Left: {mins:02d}:{secs:02d}")
        self.root.after(1000, self.update_timer)

    def show_question(self):
        q = self.questions[self.index]
        self.q_label.config(text=q["question"])
        self.selected.set(-1)

        for i, opt in enumerate(q["options"]):
            self.radio_buttons[i].config(text=opt)

    def next_question(self):
        if self.selected.get() == self.questions[self.index]["answer"]:
            self.score += 1

        self.index += 1
        if self.index >= len(self.questions):
            self.finish_test()
        else:
            self.show_question()

    def finish_test(self):
        save_result_to_excel(self.name, self.score, len(self.questions))

        messagebox.showinfo(
            "Result",
            f"Name: {self.name}\n"
            f"Score: {self.score}/{len(self.questions)}"
        )

        self.root.destroy()

# -------------------- MAIN --------------------
if __name__ == "__main__":
    root = tk.Tk()
    AdminPanel(root)
    root.mainloop()
