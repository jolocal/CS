import pyautogui
import uiautomation as auto
import time
import os
import psutil # 시스템 모니터링, 프로세스 관리, 리소스 사용량 추적 등을 위한 도구
import traceback
import win32com.client

#-------------------------------------------------------------------------------  
# Outlook 실행 여부 확인
#-------------------------------------------------------------------------------  
def is_outlook_running() -> bool:
    return "OUTLOOK.EXE" in (p.name().upper() for p in psutil.process_iter())

#-------------------------------------------------------------------------------  
# Outlook 종료
#-------------------------------------------------------------------------------  
def close_outlook():
    for proc in psutil.process_iter():
        if proc.name().upper() == "OUTLOOK.EXE":
            proc.terminate()
    
    # Outlook이 완전히 종료될 때까지 대기
    while is_outlook_running():
        time.sleep(1)

#-------------------------------------------------------------------------------  
# 계정 존재 여부 확인
#-------------------------------------------------------------------------------  
def check_account_exists(account_name: str) -> bool:
    try:
        outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
        accounts = outlook.Accounts
        for account in accounts:
            if account.SmtpAddress.lower() == account_name.lower():
                print(f"계정 {account_name}을(를) 찾았습니다.")
                print("Outlook에 연결된 계정 목록:")
                for account in accounts:
                    print(f"- {account.SmtpAddress}")
                return True
            
        print(f"계정 {account_name}을(를) 찾을 수 없습니다.")
        print("Outlook에 연결된 계정 목록:")
        for account in accounts:
            print(f"- {account.SmtpAddress}")
        return False
    
    except Exception as e:
        print(f"계정 확인 중 오류 발생: {str(e)}")
        return False

#-------------------------------------------------------------------------------  
# Outlook 프로세스 대기
#-------------------------------------------------------------------------------    
def wait_for_outlook_to_start() -> bool:
    print("Outlook 프로세스 대기 중...")
    timeout = 60
    start_time = time.time()
    while not is_outlook_running():
        if time.time() - start_time > timeout:
            print("Outlook 실행 타임아웃")
            return False
        time.sleep(1)
    
    print("Outlook 창 로딩 대기 중...")
    time.sleep(10)
    return True

#-------------------------------------------------------------------------------  
# 계정 트리 아이템 찾기
#-------------------------------------------------------------------------------        
def find_account_treeitem(control, account_name, depth=0, max_depth=15):
    if depth > max_depth:
        return None
    
    if (control.ControlType == auto.ControlType.TreeItemControl and 
        control.Name == account_name and 
        control.ClassName == "NetUIWBTreeDisplayNode"):        
        return control
    
    for child in control.GetChildren():
        result = find_account_treeitem(child, account_name, depth + 1, max_depth)
        if result:
            return result
    
    return None

#===============================================================================
# main: Outlook 오픈 및 동기화
#===============================================================================  
def open_outlook_and_navigate(account_name: str):
    try:
        if is_outlook_running():
            print("Outlook이 이미 실행 중입니다. 종료 후 다시 실행합니다.")
            close_outlook()
        
        print("Outlook 실행 중...")
        os.system("start outlook")
        
        if not wait_for_outlook_to_start():
            return

        print("Outlook 창 찾는 중...")
        outlook_window = auto.WindowControl(ClassName="rctrl_renwnd32")
        
        if not outlook_window.Exists(20, 1):  # 20초 동안 1초 간격으로 확인
            print("Outlook 창을 찾을 수 없습니다.")
            print("현재 열려있는 모든 창:")
            for window in auto.GetRootControl().GetChildren():
                print(f"- 이름: {window.Name}, 클래스: {window.ClassName}")
            return

        outlook_window.SetFocus()
        print("Outlook 창을 찾았습니다.")

        # 계정 존재 여부 확인
        if not check_account_exists(account_name):
            print(f"계정 {account_name}이 존재하지 않습니다.")
            return False
        
        sync_outlook(outlook_window, account_name)

    except Exception as e:
        print(f"오류 발생: {str(e)}")
        print(traceback.format_exc())

#-------------------------------------------------------------------------------  
# Outlook 동기화
#-------------------------------------------------------------------------------        
def sync_outlook(outlook_window: auto.WindowControl, account_name: str):
    try: 
        max_attempts = 5
        for attempt in range(1, max_attempts + 1):
            print(f"동기화 시도 {attempt}/{max_attempts}회")
            
            #-------------------------------------------------------------------------------
            # rpabot2 계정 찾기
            #-------------------------------------------------------------------------------
            account_treeitem = find_account_treeitem(outlook_window, account_name)
            if not account_treeitem:
                print(f"\n{account_name} 계정을 찾을 수 없습니다.")
                continue

            #-------------------------------------------------------------------------------
            # '받은 편지함' 클릭
            #-------------------------------------------------------------------------------
            inbox = account_treeitem.TreeItemControl(NameContains="받은 편지함")
            if not inbox.Exists():
                print("\n받은 편지함을 찾을 수 없습니다.")
                continue
            
            depth1name = inbox.Name
            print(f"현재 폴더: {depth1name}")
            
            if "받은 편지함" not in depth1name:
                print("현재 폴더가 받은 편지함이 아닙니다.")
                continue
            
            inbox.Click()
            time.sleep(0.5)
            
            #-------------------------------------------------------------------------------
            # 메시지 필터링 : 첨부 파일 기준 정렬
            #-------------------------------------------------------------------------------
            sort_filter_button = outlook_window.ButtonControl(Name="메시지 정렬, 배열 또는 필터링", ClassName="NetUISimpleButton")
            if not sort_filter_button.Exists():
                print("'메시지 정렬, 배열 또는 필터링' 버튼을 찾을 수 없습니다.")
                continue

            sort_filter_button.Click()
            time.sleep(0.5)
            
            # 첨부파일 옵션 찾기 및 클릭
            attachment_option = outlook_window.ListItemControl(Name="첨부 파일", ClassName="NetUIGalleryButton")
            if not attachment_option.Exists():
                print("'첨부 파일' 옵션을 찾을 수 없습니다.")
                continue
            
            attachment_option.Click()
            time.sleep(0.5)
            
            #-------------------------------------------------------------------------------
            # '모든 폴더 보내기/받기' 클릭
            #-------------------------------------------------------------------------------
            send_receive_button = outlook_window.ButtonControl(Name="모든 폴더 보내기/받기")
            if not send_receive_button or not send_receive_button.Exists(10, 1):
                print("'모든 폴더 보내기/받기' 버튼을 찾을 수 없습니다.")
                continue

            print("동기화 시작...")
            send_receive_button.Click()
            time.sleep(10)
            print(f"동기화 {attempt}회 완료.")

        print("모든 동기화 시도 완료")
        return True
    
    except Exception as e:
        print(f"오류 발생: {str(e)}")
        print(traceback.format_exc())

#-------------------------------------------------------------------------------  
# Parameter: M-ID, M-PW
#-------------------------------------------------------------------------------  
def main():
    account_name = "rpabot2@iccp-mgps.com"
    open_outlook_and_navigate(account_name)

if __name__ == "__main__":
    main()




