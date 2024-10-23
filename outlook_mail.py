import uiautomation as auto
import win32com.client
import traceback
import os
import time
import re

def sanitize_filename(filename):
    # 윈도우에서 허용되지 않는 문자 제거
    filename = re.sub(r'[\\/*?:"<>|]', "", filename)
    # 파일명 앞뒤의 공백과 마침표 제거
    filename = filename.strip(). rstrip('.')
    # 파일명이 비어있으면 기본값 사용
    return filename if filename else "Untitled"

def wait_for_new_window(timeout=10):
    start_time = time.time()
    while time.time() - start_time < timeout:
        new_window = auto.WindowControl(
            ClassName="rctrl_renwnd32",
            SubName="메시지 (HTML)"
        )
        if new_window.Exists():
            title_bar = new_window.TitleBarControl(
                ClassName="NetUIOfficeCaption"
            )
            if title_bar.Exists():
                print("새 메시지 창이 감지되었습니다.")
                return new_window
        time.sleep(0.5)
    print("새 메시지 창을 감지하지 못했습니다.")
    return None

def save_attachments(message, 다운로드폴더_경로):
    if message.Attachments.Count > 0:
        for attachment in message.Attachments:
            safe_filename = sanitize_filename(attachment.FileName)
            file_path = os.path.join(다운로드폴더_경로, safe_filename)
            attachment.SaveAsFile(file_path)
            print(f"첨부파일 저장됨: {file_path}")
        return True
    return False

def process_inbox(account_email: str, 요청자리스트, 메일_상태, 다운로드폴더_경로):
    try:
        outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
        outlook_window = auto.WindowControl(ClassName="rctrl_renwnd32")
        outlook_window.SetFocus()
        
        time.sleep(2)
        
        #-------------------------------------------------------------------------------
        # 계정 찾기 및 받은 편지함 가져오기
        #-------------------------------------------------------------------------------
        for account in outlook.Accounts:
            if account.SmtpAddress.lower() == account_email.lower():
                inbox = account.DeliveryStore.GetDefaultFolder(6)  # 6은 받은 편지함을 나타냄
                print(f"받은 편지함 경로: {inbox.FolderPath}")
                break
        else:
            print(f"계정 {account_email}을 찾을 수 없습니다.")
            return
        
        #-------------------------------------------------------------------------------
        # 'completion'폴더 가져오기 (없으면 생성)
        #-------------------------------------------------------------------------------
        completion_folder = None
        for folder in inbox.Folders:
            if folder.Name == 'completion':
                completion_folder = folder
                break
            
        if not completion_folder:
            completion_folder = inbox.Folders.Add('completion')
        
        #-------------------------------------------------------------------------------
        # 필터링: '모든 메일' 또는 '읽지 않은 메일' 가져오기
        #-------------------------------------------------------------------------------    
        all_messages = inbox.Items
        unread_message = all_messages.Restrict("[Unread]=true")
        
        print(f"{account_email} 계정의 '모든 메일' 수: {all_messages.Count}")
        print(f"{account_email} 계정의 '읽지 않은 메일' 수: {unread_message.Count}")
        
        if 메일_상태 == '읽지 않은 메일':
            messages = unread_message
            print(f"-------------------- 읽지 않은 메일만 처리 시작 --------------------")
        else:
            messages = all_messages
            print(f"-------------------- 모든 메일 처리 시작 --------------------")
        
        #-------------------------------------------------------------------------------
        # 메일 처리
        #-------------------------------------------------------------------------------
        processed_count = 0 # 처리된 메일 수
        unprocessed_count = 0 # 처리되지 않은 메일 수

        table_view = outlook_window.TableControl(Name="표 보기", ClassName="SuperGrid")
        if table_view.Exists():
            print("'표 보기' 테이블을 찾았습니다.")
            
            if messages.Count > 0:
                #-------------------------------------------------------------------------------
                # 첫 번째 메일 상세보기 클릭 및 정보 출력
                #-------------------------------------------------------------------------------    
                # 첫번째 메일 가져오기
                message = messages.GetLast()
                sender_email = message.SenderEmailAddress.lower()
                
                # UI에서 첫 번째 메일 항목 선택 (시각적 피드백을 위해)
                first_mail_item = table_view.DataItemControl(ClassName="LeafRow")
                if first_mail_item.Exists():
                    first_mail_item.DoubleClick()
                    new_window = wait_for_new_window()

                print(f"\n{'='*50}")
                print(f"첫 번째 메일 정보:")
                print(f"발신자 이메일: {sender_email}")
                print(f"제목: {message.Subject}")
                print(f"받은 날짜: {message.ReceivedTime}")
                print(f"본문 (일부): {message.Body[:100]}...")
                print(f"첨부파일 수: {message.Attachments.Count}")
                print(f"읽음 여부: {'읽지 않음' if message.UnRead else '읽음'}")
                print(f"중요도: {message.Importance}")
                print(f"카테고리: {message.Categories}")
                print(f"{'='*50}\n")
                
                #-------------------------------------------------------------------------------
                # 메일 처리 로직 : 발신자 분류
                #-------------------------------------------------------------------------------
                if sender_email in 요청자리스트:
                    processed_count += 1
                    
                    #-------------------------------------------------------------------------------    
                    # 첨부파일 유무 확인
                    #-------------------------------------------------------------------------------
                    if message.Attachments.Count > 0:
                        print("첨부파일이 있습니다. 저장을 시도합니다.")
                        
                        save_attachments_menu =outlook_window.MenuControl(Name="첨부 파일 모두 저장...", ClassName="NetUITWBtnMenuItem")
                        if save_attachments_menu.Exists():
                            save_attachments_menu.Click()
                            time.sleep(1)
                        else:
                            print("'첨부 파일 모두 저장...' 메뉴를 찾을 수 없습니다.")
                        
                        # 첨부 파일 옵션 클릭
                        save_attachments_option = outlook_window.ButtonControl(Name="확인", ClassName="Button")
                        if save_attachments_option.Exists():
                            save_attachments_option.Click()
                            time.sleep(1)
                        
                        # 다운로드 폴더 경로 입력
                        download_folder_path = os.path.join(다운로드폴더_경로)
                        if not os.path.exists(download_folder_path):
                            os.makedirs(download_folder_path)
                            
                        # 입력
                        download_folder_input = outlook_window.EditControl(Name="폴더 선택", ClassName="Edit")
                        if download_folder_input.Exists():
                            download_folder_input.SetText(download_folder_path)
                            time.sleep(1)
                        
                        # 저장 버튼
                        save_button = outlook_window.ButtonControl(Name="저장(S)", ClassName="Button")
                        if save_button.Exists():
                            save_button.Click()
                            time.sleep(1)
                            
                        
                    
                #     # 메일 더블 클릭하여 상세보기 창 열기
                #     mail_item = table_view.GetFirstChildControl()
                #     if mail_item.Exists():
                #         print("메일 상세보기 창 열기 성공")
                #         mail_item.DoubleClick()
                #     time.sleep(2)
                    
                #     #-------------------------------------------------------------------------------    
                #     # 첨부파일 유무 확인
                #     #-------------------------------------------------------------------------------
                #     if message.Attachments.Count > 0:
                #         #-------------------------------------------------------------------------------    
                #         # 첨부파일의 형식이 .msg 인지 확인
                #         #-------------------------------------------------------------------------------
                        
                #         if message.Attachments[0].FileName.endswith('.msg'):
                #             #-------------------------------------------------------------------------------    
                #             # 첨부파일 '다운로드 폴더'에 저장
                #             #-------------------------------------------------------------------------------
                            
                #             #-------------------------------------------------------------------------------    
                #             # 중복파일 다운로드 시 덮어쓰기 (모듈 분리 예정)
                #             #-------------------------------------------------------------------------------
                            
                #             #-------------------------------------------------------------------------------    
                #             # 처리된 메일 '처리완료'폴더로 이동 
                #             #-------------------------------------------------------------------------------    
                            
                #             #-------------------------------------------------------------------------------    
                #             # 작업종료
                #             #-------------------------------------------------------------------------------
                #             pass
                        
                #         else:
                #             #-------------------------------------------------------------------------------    
                #             # 반송메일 전송: 첨부파일의 형식이 .msg 가 아닌 경우 (모듈 분리 예정) 
                #             #-------------------------------------------------------------------------------
                #             # send_reject_mail(message)
                # #             pass
                #     else: 
                #         #-------------------------------------------------------------------------------    
                #         # 반송메일 전송: 첨부파일 없음 (모듈 분리 예정)
                #         #-------------------------------------------------------------------------------
                #         pass
                        
                else:
                    unprocessed_count += 1
                    print(f"요청자 리스트에 없는 발신자: {sender_email}")
            else:
                print("처리할 메일이 없습니다.")
        else:
            print("'표 보기' 테이블을 찾을 수 없습니다.")

        print(f">>> 총 확인한 메일 수: {messages.Count}")
        print(f">>> 요청자 리스트에 있는 발신자의 메일 수: {processed_count}")
        print(f">>> 요청자 리스트에 없는 발신자의 메일 수: {unprocessed_count}")
    
    except Exception as e:
        print(f"받은 편지함 처리 중 오류 발생: {str(e)}")
        print(f"오류 상세 정보: {traceback.format_exc()}")


#-------------------------------------------------------------------------------  
# Parameters: 요청자리스트, 메일 제목 설정, 반송 메일 제목 설정, 배분 메일 제목 설정, 메일 본문 설정, 반송 메일 본문 설정, 배분 메일 본문 설정, 오류 메일 제목 설정, 완료 메일 제목 설정
# 전제조건: 
# (1) outlook_open_sync 가 끝나고 실행됨으로 outlook이 활성화 되어 있어야 함.
# (2) 받은 편지함에 읽지 않은 메일만 처리 ? 모든 메일 처리
#-------------------------------------------------------------------------------    
def main(RPA계정, config, 메일_상태, 다운로드폴더_경로):
    
    요청자리스트 = [email.lower() for email in config["요청자리스트"].split(";")]
    
    # Outlook 창 찾기
    outlook_window = auto.WindowControl(ClassName="rctrl_renwnd32")
    if not outlook_window.Exists():
        print("Outlook 창을 찾을 수 없습니다.")
        return
    
    process_inbox(RPA계정, 요청자리스트, 메일_상태, 다운로드폴더_경로)
    
    
    
if __name__ == "__main__":
    RPA계정 = "rpabot2@iccp-mgps.com"
    config = {
        "요청자리스트": "kcsl@iccp-mgps.com;kcsla@iccp-mgps.com;kcsld@iccp-mgps.com;kcslc@iccp-mgps.com;kcslb@iccp-mgps.com;wj.park@batem.com"
    }
    메일_상태 = '모든 메일'
    다운로드폴더_경로 = r'C:\work\RPA\CS\d.Download Folder'
    
    main(RPA계정, config, 메일_상태, 다운로드폴더_경로)
