bnnimport tkinter as tk
from tkinter import messagebox
from tkinter.ttk import Progressbar
import threading

class EbayDataFetcherApp:
    def __init__(self, root):
        self.root = root
        root.title("eBay Data Fetcher")
        root.geometry("800x300")

        # フレームの設定
        self.frame = tk.Frame(root)
        self.frame.pack(expand=True, fill=tk.BOTH)

        # Seller Name
        tk.Label(self.frame, text="Seller Name:").grid(row=0, column=0, sticky="e")
        self.entry_seller_name = tk.Entry(self.frame, width=20)
        self.entry_seller_name.grid(row=0, column=1, sticky="w")

        # Watch Count
        tk.Label(self.frame, text="Watch Count:").grid(row=1, column=0, sticky="e")
        self.entry_watch_count = tk.Entry(self.frame, width=5)
        self.entry_watch_count.grid(row=1, column=1, sticky="w")

        # Sold Count
        tk.Label(self.frame, text="Sold Count:").grid(row=1, column=2, sticky="e")
        self.entry_sold_count = tk.Entry(self.frame, width=5)
        self.entry_sold_count.grid(row=1, column=3, sticky="w")

        # Submit Button
        submit_button = tk.Button(self.frame, text="Submit", command=self.on_submit)
        submit_button.grid(row=2, column=0, columnspan=4, pady=10, ipadx=10, ipady=5)

        # Progress Bar
        self.progress = Progressbar(self.frame, orient=tk.HORIZONTAL, length=100, mode='determinate')
        self.progress.grid(row=3, column=0, columnspan=4, pady=20)

    def on_submit(self):
        seller_name = self.entry_seller_name.get()
        watch_count = self.entry_watch_count.get()
        sold_count = self.entry_sold_count.get()

        if not seller_name or not watch_count.isdigit() or not sold_count.isdigit():
            messagebox.showerror("Invalid Input", "Please enter valid inputs.")
            return

        # スレッドを使用してUIのフリーズを防ぐ
        threading.Thread(target=self.run_script, args=(seller_name, int(watch_count), int(sold_count))).start()

    def run_script(self, seller_name, watch_count, sold_count):
        # ここでスクリプトのメインロジックを実行
        print(f"Running script with: {seller_name}, {watch_count}, {sold_count}")
        # 進捗バーの更新（ダミーの進捗）
        for i in range(100):
            self.progress['value'] = i
            self.root.update_idletasks()
            time.sleep(0.1)
        self.progress['value'] = 100

if __name__ == "__main__":
    root = tk.Tk()
    app = EbayDataFetcherApp(root)
    root.mainloop()
