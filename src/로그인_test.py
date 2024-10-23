import time
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

# 웹드라이버 자동 관리를 통해 크롬 드라이버 객체 생성
driver = webdriver.Chrome()
driver.get('https://www.equasis.org/EquasisWeb/public/HomePage?fs=PublicStatistic')

# 창 최대화
driver.maximize_window()

# 요소가 로드될 때까지 대기
wait = WebDriverWait(driver, 10)


for _ in range(3):
    
    # 사용자 이름 입력
    username = wait.until(EC.presence_of_element_located((By.ID, 'home-login')))
    username.send_keys('kcslb@iccp-mgps.com')

    time.sleep(1)

    # 비밀번호 입력
    password = wait.until(EC.presence_of_element_located((By.ID, 'home-password')))
    password.send_keys('C7715cat@')

    time.sleep(1)

    # 로그인 버튼 클릭
    login_button = wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, '.pull-right.btn.btn-lg.gris-bleu-copyright')))
    login_button.click()

    time.sleep(1)
    
    # 팝업 창 처리
    try:
        # 1. 새 창이 열릴 때까지 대기
        WebDriverWait(driver, 10).until(EC.number_of_windows_to_be(2))
        
        # 2. 모든 창 핸들 가져오기
        window_handles = driver.window_handles
        
        # 3. 새 창(팝업)으로 전환
        driver.switch_to.window(window_handles[-1]) #가장 최근에 열린 창(팝업)으로 전환 (-1 인덱스는 리스트의 마지막 요소)

        # 4. 
        
    # 로그인 후 페이지 로드 대기
    wait.until(EC.url_contains('https://www.equasis.org/EquasisWeb/authen/HomePage?fs=HomePage'))

    print("로그인 성공")

    time.sleep(100)

    # 드라이버 종료
    driver.quit() 