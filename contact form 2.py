
import tkinter as tk
from tkinter import messagebox
import os
import csv
from openpy import workbook, load_workbook

# Excel file setup
file_name = "contact_messages.xlsx"

# If the file doesn't exist, create it with headers
if not os.path.exists(file_name):
    wb = Workbook()
    ws = wb.active
    ws.title = "Messages"
    ws.append(["Name", "Email", "Subject", "Message"])
    wb.save(file_name)


def send_message():
    name = name_entry.get()
    email = email_entry.get()
    subject = subject_entry.get()
    message = message_text.get("1.0", tk.END).strip()

    if not name or not email or not subject or not message:
        messagebox.showwarning("Missing Info", "Please fill in all fields.")
        return

    # Load workbook and add data
    wb = load_workbook(file_name)
    ws = wb.active
    ws.append([name, email, subject, message])
    wb.save(file_name)

    messagebox.showinfo("Success", "Message saved to Excel!")

    # Clear fields
    name_entry.delete(0, tk.END)
    email_entry.delete(0, tk.END)
    subject_entry.delete(0, tk.END)
    message_text.delete("1.0", tk.END)


# GUI Setup
root = tk.Tk()
root.title("Contact Form")
root.geometry("400x550")
root.configure(bg="#e6f2ff")

# Title
tk.Label(root, text="Contact Us", font=("Helvetica", 20, "bold"), bg="#e6f2ff", fg="#004d99").pack(pady=20)

# Name
tk.Label(root, text="Name", bg="#e6f2ff", font=("Arial", 12)).pack()
name_entry = tk.Entry(root, width=40, font=("Arial", 12))
name_entry.pack(pady=5)

# Email
tk.Label(root, text="Email", bg="#e6f2ff", font=("Arial", 12)).pack()
email_entry = tk.Entry(root, width=40, font=("Arial", 12))
email_entry.pack(pady=5)

# Subject
tk.Label(root, text="Subject", bg="#e6f2ff", font=("Arial", 12)).pack()
subject_entry = tk.Entry(root, width=40, font=("Arial", 12))
subject_entry.pack(pady=5)

# Message
tk.Label(root, text="Message", bg="#e6f2ff", font=("Arial", 12)).pack()
message_text = tk.Text(root, height=7, width=40, font=("Arial", 12))
message_text.pack(pady=5)

# Submit Button
tk.Button(
    root, text="Send Message", command=send_message,
    bg="#007acc", fg="white", font=("Arial", 12, "bold"),
    width=20, relief="flat"
).pack(pady=20)

root.mainloop()