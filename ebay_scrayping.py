import tkinter as tk
from tkinter import messagebox
from tkinter.ttk import Progressbar, Style, Button
import threading

import requests
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter
import pandas as pd
import time
import re
from bs4 import BeautifulSoup
from tqdm import tqdm
from datetime import datetime
import pytz


ebay_app_id = ""
clientSecret = ""


class EbayDataFetcherApp:
    def __init__(self, root):
        self.root = root
        root.title("eBay Data Fetcher")
        root.geometry("800x300")
        root.configure(bg='green')  # ウィンドウの背景色を設定

        # スタイルの設定
        style = Style()
        style.configure("TButton", font=('Arial', 12), background='gray')

        # フレームの設定
        self.frame = tk.Frame(root, bg='green')
        self.frame.place(relx=0.5, rely=0.5, anchor="center")

        # バリデータの設定
        vcmd = (root.register(self.validate_entry), '%P')

        # Seller Name
        tk.Label(self.frame, text="Seller Name:", bg='green').grid(row=0, column=0, sticky="e")
        self.entry_seller_name = tk.Entry(self.frame, width=20)
        self.entry_seller_name.grid(row=0, column=1, sticky="w")

        # Watch Count
        tk.Label(self.frame, text="Watch Count:", bg='green').grid(row=1, column=0, sticky="e")
        self.entry_watch_count = tk.Entry(self.frame, width=5, validate='key', validatecommand=vcmd)
        self.entry_watch_count.grid(row=1, column=1, sticky="w")

        # Sold Count
        tk.Label(self.frame, text="Sold Count:", bg='green').grid(row=1, column=2, sticky="e")
        self.entry_sold_count = tk.Entry(self.frame, width=5, validate='key', validatecommand=vcmd)
        self.entry_sold_count.grid(row=1, column=3, sticky="w")

        # Submit Button
        submit_button = Button(self.frame, text="Submit", command=self.on_submit, style="TButton")
        submit_button.grid(row=2, column=0, columnspan=4, pady=10, ipadx=10, ipady=5)

        # Progress Bar
        self.progress = Progressbar(self.frame, orient=tk.HORIZONTAL, length=100, mode='determinate')
        self.progress.grid(row=3, column=0, columnspan=4, pady=20)

    def validate_entry(self, input):
        # 数値または空の入力のみを許可
        return input.isdigit() and len(input) <= 2 or input == ""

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
        # ここにスクリプトの実行コードを追加

    def fetch_ebay_seller_items(self, ebay_endpoint, seller_name, watch_count):
        all_data = []
        page_number = 1
        total_pages = None 
        while total_pages is None or page_number <= total_pages:
        # while page_number <= total_pages:
            params = {
                'OPERATION-NAME': 'findItemsAdvanced',
                'SERVICE-VERSION': '1.0.0',
                'SECURITY-APPNAME': ebay_app_id,
                'RESPONSE-DATA-FORMAT': 'JSON',
                'REST-PAYLOAD': '',
                'itemFilter(0).name': 'Seller',
                'itemFilter(0).value': seller_name,
                'paginationInput.entriesPerPage': 200,
                'paginationInput.pageNumber': page_number
            }
            response = requests.get(ebay_endpoint, params=params)
            response.raise_for_status()  # エラーがあれば例外を発生させる
            json_response = response.json()

            try:
                if total_pages is None:
                    # JSON応答からページ数を取得
                    total_pages = int(json_response['findItemsAdvancedResponse'][0]['paginationOutput'][0]['totalPages'][0])
            except KeyError:
                print("KeyError: 'paginationOutput' not found in the response.")
                return [], False  # 空のリストと失敗のフラグを返す
            try:
                items = json_response['findItemsAdvancedResponse'][0]['searchResult'][0]['item']
                current_datetime = datetime.now(pytz.UTC)
                # print(len(items))
                for item in items:
                    page_dict =dict()
                    page_dict["item_id"] = item['itemId'][0]
                    page_dict["title"] = item['title'][0]
                    page_dict["current_price"] = item['sellingStatus'][0]['currentPrice'][0]['__value__']
                    page_dict["location"] = item['location'][0]
                    # page_dict["start_time"] = item['listingInfo'][0]['startTime'][0]
                    page_dict["view_item_url"] = item['viewItemURL'][0]
                    page_dict["best_offer_enabled"] = item['listingInfo'][0]['bestOfferEnabled'][0]
                    page_dict["condition"] = item["condition"][0]["conditionDisplayName"][0]
                    page_dict["handling_time"] =item["shippingInfo"][0]['handlingTime'][0]
                    page_dict["selling_state"] = item['sellingStatus'][0]['sellingState'][0]
                    page_dict["watch_count"] = item['listingInfo'][0].get('watchCount', 'N/A')
                    page_dict["url"] = item["viewItemURL"][0]
                    (category,) =  item["primaryCategory"][0]["categoryName"][0], #ジャンル
                    page_dict["category"] = category
                    try:
                        parsed_datetime = datetime.strptime(item['listingInfo'][0]['startTime'][0], "%Y-%m-%dT%H:%M:%S.%fZ")
                        # 年月日の部分を取得
                        formatted_date = parsed_datetime.strftime("%Y-%m-%d")
                        elapsed_time =current_datetime - parsed_datetime.replace(tzinfo=pytz.UTC)
                        elapsed_days = elapsed_time.days
                    except:
                        formatted_date =""
                        elapsed_days =""
                    page_dict["start_time"] = formatted_date
                    page_dict['elapsed_days'] = elapsed_days

                    if page_dict["watch_count"] != 'N/A' and int(page_dict["watch_count"][0])>=watch_count:
                        page_dict["watch"]= int(page_dict["watch_count"][0])
                        all_data.append(page_dict)
                    
            
                page_number += 1
                # print(' item["SellingStatus"]["QuantitySold"]', item["SellingStatus"]["QuantitySold"])
            except:
                print("No data found for page", page_number)
                break
        # watch count で降順にソート
        # all_data.sort(key=lambda x: int(x[-1]),reverse=True)
        print(len(all_data))
        sorted_all_data = sorted(all_data, key=lambda x: x['watch'], reverse=True)
        # return sorted_all_data[:10]
        return sorted_all_data , True


    def get_page(self, url):
        response = requests.get(url)
        if not response.ok:
            print("Sever responsed:",response.status_code)
        else:
            soup = BeautifulSoup(response.text,'lxml')
        return soup

    def get_detail_data(self, soup, data):
        try:
            currency , price = soup.find('div',class_ ='x-price-primary')\
                .find('span', class_='ux-textspans').text.split(' ')
        except:
            currency =''
            price= ''

        try:
            sold_text = soup.find('div',class_ ='d-quantity__availability')\
                .find_all('span')[2].text
            match = re.search(r'\d+', sold_text)
            if match:
                sold = int(match.group(0))
            else:
                sold =''
        except:
            sold =''
        data_dict = { 
            'item_id': data["item_id"],
            'title': data["title"],#title,
            'url':data["url"],
            'price': price,
            'location':data["location"],
            'start_time': data["start_time"],
            'elapsed days':data["elapsed_days"],
            'currency': currency,
            'condition':data["condition"], 
            'watch_count': data["watch"],
            'total_sold': sold,
            'selling_state':data["selling_state"],
            'best_offer_enabled': data["best_offer_enabled"],
            'handling_time':data["handling_time"],
            'ジャンル':data["category"],
        }
        return data_dict
    
    def run_script(self, seller_name, watch_count, sold_count):
        # ここでスクリプトのメインロジックを実行
        print(f"Running script with: {seller_name}, {watch_count}, {sold_count}")
        # 進捗バーの更新（ダミーの進捗）
        for i in range(100):
            self.progress['value'] = i
            self.root.update_idletasks()
            time.sleep(0.1)
        self.progress['value'] = 100
        # ここにスクリプトの実行コードを追加

    # def main(self, seller_name, watch_count):
        ebay_endpoint = 'https://svcs.ebay.com/services/search/FindingService/v1'
        all_data, success = self.fetch_ebay_seller_items(ebay_endpoint, seller_name, watch_count)
        if not success:
            print(f"{seller_name}のデータが存在しませんでした。Excel に保存せずに終了します。")
            return  # データの取得に失敗した場合はここで終了
    # 新しいエクセルワークブックを作成
        wb = Workbook()
        ws = wb.active
        ws.freeze_panes = 'E2'
        # カラム名を追加
        ws.column_dimensions['A'].width = 14
        ws.column_dimensions['B'].width= 70
        ws.column_dimensions['C'].width = 30
        ws.column_dimensions['F'].width = 10
        ws.column_dimensions['I'].width = 14
        ws.column_dimensions['O'].width = 24
        columns =[
            'Item ID', 
            'Title', 
            'URL',
            '販売価格',
            '通貨', 
            'Location',
            'Watch', 
            'Total Sold', 
            '販売開始', 
            '販売日数', 
            'Condition', 
            '販売状態',
            'offer',
            'handlingTime', 
            'ジャンル'
            ]

        ws.append(columns)
        for col_num, column_name in enumerate(columns, start=1):
            ws.cell(row=1, column=col_num, value=column_name)
        # クリーム色の背景色を設定
        cream_fill = PatternFill(start_color="FFFFCC", end_color="FFFFCC", fill_type="solid")
        # カラム名のセルに背景色を適用
        for col_num in range(1, len(columns) + 1):
            cell = ws.cell(row=1, column=col_num)
            cell.fill = cream_fill

        # tqdmを使用して進捗バーを表示
        for data in tqdm(all_data[:10], desc="Processing"):
            # print(data)
            products =self.get_detail_data(self.get_page(data['url']), data)
            row_data = [
                products['item_id'],
                products['title'],
                products['url'],
                products['price'],
                products['currency'],
                products['location'],
                products['watch_count'],
                products['total_sold'],
                products['start_time'],
                products['elapsed days'],
                products['condition'],
                products['selling_state'],
                products['best_offer_enabled'],
                products['handling_time'],
                products['ジャンル'],
            ]

            ws.append(row_data)
        # エクセルファイルを保存
        today = datetime.today().strftime("%Y-%m-%d")
        filename = f'{seller_name}_ebay_data_{today}.xlsx'
        wb.save(filename)
        print(f'Data saved to {filename}')


if __name__ == "__main__":
    root = tk.Tk()
    app = EbayDataFetcherApp(root)
    root.mainloop()