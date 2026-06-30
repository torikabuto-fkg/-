# -*- coding: utf-8 -*-
import os
import sys
import datetime
import pandas as pd
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build
from notion_client import Client

# --- 設定情報 ---
SCOPES = ['https://www.googleapis.com/auth/calendar.events']
NOTION_TOKEN = os.environ.get("NOTION_TOKEN", "YOUR_NOTION_INTEGRATION_TOKEN")
NOTION_DATABASE_ID = os.environ.get("NOTION_DATABASE_ID", "YOUR_NOTION_DATABASE_ID")

def get_google_calendar_service():
    creds = None
    if os.path.exists('token.json'):
        creds = Credentials.from_authorized_user_file('token.json', SCOPES)
    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            if not os.path.exists('credentials.json'):
                print("[エラー] 'credentials.json' が見つかりません。READMEを参照して配置してください。")
                return None
            flow = InstalledAppFlow.from_client_secrets_file('credentials.json', SCOPES)
            creds = flow.run_local_server(port=0)
        with open('token.json', 'w') as token:
            token.write(creds.to_json())
    return build('calendar', 'v3', credentials=creds)

def parse_excel_schedule(file_path):
    """Excelからユーザー情報、職務内容、および勤務スケジュールを動的に抽出"""
    try:
        xl = pd.ExcelFile(file_path)
        
        # 1. 職員情報・職務内容の動的取得
        user_name = "研究室メンバー"
        job_title = "データ収集・解析"
        
        upds_sheet = [name for name in xl.sheet_names if '支援室用_UPDS' in name]
        if upds_sheet:
            df_upds = pd.read_excel(file_path, sheet_name=upds_sheet[0])
            if not df_upds.empty:
                # カラム名の揺れに対応
                df_upds.columns = [str(c).strip() for c in df_upds.columns]
                if '漢字氏名' in df_upds.columns and pd.notna(df_upds['漢字氏名'].iloc[0]):
                    user_name = str(df_upds['漢字氏名'].iloc[0]).replace('\u3000', ' ').strip()
                elif '氏名表示' in df_upds.columns and pd.notna(df_upds['氏名表示'].iloc[0]):
                    user_name = str(df_upds['氏名表示'].iloc[0]).strip()
                    
                if '職務内容' in df_upds.columns and pd.notna(df_upds['職務内容'].iloc[0]):
                    job_title = str(df_upds['職務内容'].iloc[0]).strip()
        
        # 2. 勤務スケジュールの抽出
        sched_sheet = [name for name in xl.sheet_names if '支援室用_勤務スケジュール' in name]
        if not sched_sheet:
            print("[エラー] シート『支援室用_勤務スケジュール』が見つかりません。")
            return [], user_name, job_title

        df = pd.read_excel(file_path, sheet_name=sched_sheet[0])
        df.columns = [str(c).replace('\n', '').replace('\r', '').strip() for c in df.columns]
        
        shifts = []
        for _, row in df.iterrows():
            is_target = False
            if '取込み判定' in row and (str(row['取込み判定']).upper() == 'TRUE' or row['取込み判定'] == True):
                is_target = True
            elif pd.notna(row.get('定時開始')) and pd.notna(row.get('定時終了')):
                is_target = True
                
            if is_target:
                date_str = str(int(row['処理日YYYYMMDD']))
                start_str = str(int(row['定時開始'])).zfill(4)
                end_str = str(int(row['定時終了'])).zfill(4)
                
                date_obj = datetime.datetime.strptime(date_str, "%Y%m%d").date()
                start_time = datetime.datetime.strptime(start_str, "%H%M").time()
                end_time = datetime.datetime.strptime(end_str, "%H%M").time()
                
                start_dt = datetime.datetime.combine(date_obj, start_time)
                end_dt = datetime.datetime.combine(date_obj, end_time)
                
                shifts.append({
                    'start': start_dt,
                    'end': end_dt,
                    'date_str': date_obj.strftime("%Y-%m-%d")
                })
        return shifts, user_name, job_title
    except Exception as e:
        print(f"[エラー] ファイルの読み込み中に問題が発生しました: {e}")
        return [], "研究室メンバー", "データ収集・解析"

def register_to_google(shifts, user_name, job_title):
    """Googleカレンダーに勤務予定・開始前打刻・終了後打刻リマインドを一括登録"""
    service = get_google_calendar_service()
    if not service:
        return
    
    print(f"Googleカレンダーに登録を開始します（対象: {len(shifts)} 日分）...")
    for shift in shifts:
        # 時刻計算
        work_start = shift['start']
        work_end = shift['end']
        
        # ① 開始前打刻リマインド (14分前〜開始時刻まで)
        stamp_in_start = work_start - datetime.timedelta(minutes=14)
        stamp_in_end = work_start
        
        # ② 終了後打刻・業務内容申請リマインド (終了時刻〜15分後まで)
        stamp_out_start = work_end
        stamp_out_end = work_end + datetime.timedelta(minutes=15)
        
        # イベント定義リスト
        events_to_create = [
            {
                'summary': f"【勤務】{job_title}",
                'start': work_start,
                'end': work_end,
                'reminders': [{'method': 'popup', 'minutes': 30}] # 30分前通知
            },
            {
                'summary': f"【打刻】勤務開始手続き（14分前〜）",
                'start': stamp_in_start,
                'end': stamp_in_end,
                'reminders': [{'method': 'popup', 'minutes': 0}] # 開始丁度に通知
            },
            {
                'summary': f"【打刻・申請】勤務終了手続き・業務内容申請（〜15分後）",
                'start': stamp_out_start,
                'end': stamp_out_end,
                'reminders': [{'method': 'popup', 'minutes': 0}] # 終了丁度に通知
            }
        ]
        
        print(f"\n--- {shift['date_str']} の予定を登録中 ---")
        for ev in events_to_create:
            event_body = {
                'summary': ev['summary'],
                'description': f"雇用依頼書から自動同期された予定です。 (対象者: {user_name})",
                'start': {'dateTime': ev['start'].isoformat() + "+09:00", 'timeZone': 'Asia/Tokyo'},
                'end': {'dateTime': ev['end'].isoformat() + "+09:00", 'timeZone': 'Asia/Tokyo'},
                'reminders': {
                    'useDefault': False,
                    'overrides': ev['reminders']
                }
            }
            try:
                service.events().insert(calendarId='primary', body=event_body).execute()
                print(f"  [成功] {ev['summary']} ({ev['start'].strftime('%H:%M')}~{ev['end'].strftime('%H:%M')})")
            except Exception as e:
                print(f"  [失敗] {ev['summary']}: {e}")

def register_to_notion(shifts, user_name, job_title):
    """Notionデータベースに勤務予定・開始前打刻・終了後打刻リマインドを一括登録"""
    if NOTION_TOKEN == "YOUR_NOTION_INTEGRATION_TOKEN" or NOTION_DATABASE_ID == "YOUR_NOTION_DATABASE_ID":
        print("[エラー] NotionのトークンまたはデータベースIDが初期値のままです。")
        return
        
    notion = Client(auth=NOTION_TOKEN)
    print(f"Notionデータベースに登録を開始します（対象: {len(shifts)} 日分）...")
    
    for shift in shifts:
        work_start = shift['start']
        work_end = shift['end']
        
        stamp_in_start = work_start - datetime.timedelta(minutes=14)
        stamp_in_end = work_start
        
        stamp_out_start = work_end
        stamp_out_end = work_end + datetime.timedelta(minutes=15)
        
        pages_to_create = [
            {"title": f"【勤務】{job_title}", "start": work_start, "end": work_end},
            {"title": f"【打刻】勤務開始手続き（14分前〜）", "start": stamp_in_start, "end": stamp_in_end},
            {"title": f"【打刻・申請】勤務終了手続き・業務内容申請（〜15分後）", "start": stamp_out_start, "end": stamp_out_end}
        ]
        
        print(f"\n--- {shift['date_str']} の予定をNotionへ登録中 ---")
        for pg in pages_to_create:
            new_page = {
                "parent": {"database_id": NOTION_DATABASE_ID},
                "properties": {
                    "名前": {"title": [{"text": {"content": pg['title']}}]},
                    "日付": {
                        "date": {
                            "start": pg['start'].isoformat() + "+09:00",
                            "end": pg['end'].isoformat() + "+09:00"
                        }
                    },
                    "備考": {"rich_text": [{"text": {"content": f"対象者: {user_name}"}}]}
                }
            }
            try:
                notion.pages.create(**new_page)
                print(f"  [成功] {pg['title']} ({pg['start'].strftime('%H:%M')}~{pg['end'].strftime('%H:%M')})")
            except Exception as e:
                print(f"  [失敗] {pg['title']}: {e}")

def main():
    print("=== 雇用依頼書スケジュール同期ツール (打刻リマインド強化版) ===")
    
    files = [f for f in os.listdir('.') if f.endswith('.xlsx')]
    if not files:
        print("[エラー] カレントフォルダにExcelファイル (.xlsx) が見つかりません。")
        input("Enterキーを押して終了します...")
        return
        
    print("\n利用可能なファイル:")
    for i, f in enumerate(files):
        print(f"  [{i+1}] {f}")
        
    try:
        file_choice = int(input("読み込むファイルの番号を選択してください: ")) - 1
        target_file = files[file_choice]
    except (ValueError, IndexError):
        print("[エラー] 正しい番号を選択してください。")
        return

    print(f"\n'{target_file}' を解析中...")
    shifts, user_name, job_title = parse_excel_schedule(target_file)
    
    if not shifts:
        print("登録対象の勤務データが見つかりませんでした。")
        return
        
    print(f"\n対象者: {user_name}")
    print(f"職務内容: {job_title}")
    print(f"勤務日数: {len(shifts)} 日分 (計 {len(shifts) * 3} 件のイベントを作成します)")
    print("\n1: Googleカレンダーに登録 (打刻リマインダー付き)")
    print("2: Notionスケジュールに登録")
    
    choice = input("同期先を選択してください (1 or 2): ")
    print("")
    
    if choice == '1':
        register_to_google(shifts, user_name, job_title)
    elif choice == '2':
        register_to_notion(shifts, user_name, job_title)
    else:
        print("無効な選択です。処理を中止します。")
        
    print("\nすべての処理が終了しました。")
    input("Enterキーを押して終了します...")

if __name__ == '__main__':
    main()
