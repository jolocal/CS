import ast
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException, WebDriverException

# 로그인 정보 파일 경로
LOGIN_INFO_FILE = "C:\work\RPA\견적서메일의선주사구분및담당자배분\a.기준정보\EuasisLoginList.txt"

# 로그인 정보 불러오기 함수
def load_login_info():
    try:
        with open(LOIGIN_INFO_FILE, 'r', encoding='utf-8') as file:
            content = file.read()
            login_info = ast.literal_eval(content)
            print(login_info)
            return login_info
        
    except FileNotFoundError:
        print(f"로그인 정보 파일을 찾을 수 없습니다.")
        return []
    except SyntaxError:
        print(f"로그인 정보 파일의 형식이 올바르지 않습니다.")
        return []

# 로그인 시도 함수
def attempt_login(driver, username, password):
    try:
        # 로그인 페이지로 이동
        driver.get('https://www.equasis.org/EquasisWeb/authen/HomePage?fs=HomePage')
    
    except TimeoutException:
        print(f"{username} 로그인 실패: 시간 초과")
        return False
    except WebDriverException as e:
        print(f"{username} 로그인 중 오류 발생: {str(e)}")
        return False


def main():
    login_info = load_login_info()
    successful_logins = []
    
    driver = webdriver.Edge()
    
    try:
        for account in login_info:
            email, password = account
            
            if attempt_login(driver, email, password):
                print(f"{email} 로그인 성공")
                successful_logins.append(account)
            else:
                print(f"{email} 로그인 실패")
            
            # 브라우저 쿠키 미치 캐시 삭제
            driver.delete_all_cookies()
    except Exception as e:
        print(f"예기치 않은 오류 발생: {str(e)}")
    
    finally:
        driver.quit()
        
    # 성공한 로그인 정보로 리스트 재구성
    save_login_info(successful_logins)