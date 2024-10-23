import time
import os
import pickle

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait
from selenium.common.exceptions import TimeoutException, WebDriverException, NoSuchElementException

from response_formatter import ResponseFormatter as RF
from logger_setup import setup_logger


def load_login_info(file_path):
    with open(file_path, 'r') as file:
        return [line.strip().split(',') for line in file]
    
def save_login_info(file_path, login_info):
    with open(file_path, 'w') as file:
        for info in login_info:
            file.write(','.join(info) + '\n')    

def login_process(driver, wait, uid, upw):
    try:
        # 사용자 이름 입력
        username = wait.until(EC.presence_of_element_located((By.ID, 'home-login')))
        username.clear()
        username.send_keys(uid)
        
        # 비밀번호 입력
        password = wait.until(EC.presence_of_element_located((By.ID, 'home-password')))
        password.clear()
        password.send_keys(upw)
        
        # 로그인 버튼 클릭
        login_button = wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, '.pull-right.btn.btn-lg.gris-bleu-copyright')))
        login_button.click()
        
        time.sleep(2)
        
        # 팝업창 확인
        if len(driver.window_handles) > 1:
            print(f"로그인 실패: {uid}")
            return False
        
        my_equasis_link = wait.until(EC.presence_of_element_located((By.ID, 'dropdownMenuMyEquasis')))
        
        if my_equasis_link:
            print(f"로그인 성공: {uid}")
            return True
        else: 
            print(f"로그인 실패:{uid}, 'My Equasis' 찾을 수 없음")
            return False
        
    except TimeoutException:
        print(f"로그인 실패: {uid}, 페이지 로드 시간 초과")
        return False
    
    except NoSuchElementException:
        print(f"로그인 실패: {uid}, 'My Equasis' 링크를 찾을 수 없음")
        return False
    
    except Exception as e:
        print(f"로그인 실패: {uid}, 오류: {e}")
        return False
    


def main(json_data, formatter, logger):
    login_file = r"C:\work\RPA\견적서메일의선주사구분및담당자배분\a.기준정보\EuasisLoginList.txt"
    EqList = load_login_info(login_file)
    
    max_retries = 3
    for attempt in range(max_retries) :
        driver = None
        try:
            driver = webdriver.Chrome()
            wait = WebDriverWait(driver, 10)
            
            driver.get('https://www.equasis.org/EquasisWeb/public/HomePage?fs=PublicStatistic')
            driver.maximize_window()
            
            for i, info in enumerate(EqList):
                uid, upw = info
                if login_process(driver, wait, uid, upw):
                    # 로그인 성공한 계정을 리스트의 맨 앞으로 이동
                    EqList.insert(0, EqList.pop(i))
                    save_login_info(login_file, EqList)
                    
                    # 브라우저 세션 저장
                    session_file = r"C:\work\RPA\견적서메일의선주사구분및담당자배분\browser_session.pkl"
                    pickle.dump(driver.get_cookies(), open(session_file, "wb"))
                    
                    formatter.add_contexts("로그인성공", "success", f"브라우저세션:{session_file}")
    
                    return driver, wait
            
            print('모든 계정으로 로그인 시도 실패')
            driver.quit()
            
            if attempt < max_retries - 1:
                print(f"재시도 중... (시도 {attempt + 2}/{max_retries})")
                time.sleep(5)
            else:
                print("최대 시도 횟수 초과. 프로그램을 종료합니다.")
        
        except WebDriverException as e:
            print(f'브라우저 오류 발생: {e}')
            if driver:
                driver.quit()
            if attempt < max_retries - 1:
                print(f"재시도 중... (시도 {attempt + 2}/{max_retries})")
                time.sleep(5)
            else:
                print("최대 시도 횟수 초과. 프로그램을 종료합니다.")
        
        except Exception as e:
            print(f"예상치 못한 오류 발생: {e}")
            if driver:
                driver.quit()
            print("프로그램을 종료합니다.")
            break

# if __name__ == "__main__":
#     main()
    
    
def main(json_data):
    formatter = RF()
    logger = setup_logger()
    
    process_result = main(json_data, formatter, logger)
    
    if not process_result:
        formatter.response['status'] = "failed"
    
    logger.info(f"최종 결과: {formatter.response['status']}")
    return formatter.to_json()