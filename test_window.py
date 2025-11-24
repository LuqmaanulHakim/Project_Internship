import tkinter as tk

root = tk.Tk()
root.title("Test Window")
root.geometry("400x300")

label = tk.Label(root, text="Can you see minimize/maximize/close buttons?")
label.pack(pady=20)

root.mainloop()