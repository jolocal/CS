import logging
import os
from logging.handlers import RotatingFileHandler

# 기본 로그 디렉토리 설정
DEFAULT_LOG_DIR = r"C:\work\RPA\견적서메일의선주사구분및담당자배분\운영파일\logs"

def setup_logger(log_dir=DEFAULT_LOG_DIR):
    # 로그 디렉토리가 없으면 생성
    if not os.path.exists(log_dir):
        os.makedirs(log_dir)

    # 로거 생성
    logger = logging.getLogger('rpa_logger')
    logger.setLevel(logging.DEBUG)

    # 포맷터 생성
    formatter = logging.Formatter('%(asctime)s - %(levelname)s - %(message)s', datefmt='%Y-%m-%d %H:%M:%S')

    # INFO 레벨 로그 핸들러
    info_handler = RotatingFileHandler(os.path.join(log_dir, 'info.log'), maxBytes=10*1024*1024, backupCount=5)
    info_handler.setLevel(logging.INFO)
    info_handler.setFormatter(formatter)

    # DEBUG 레벨 로그 핸들러
    debug_handler = RotatingFileHandler(os.path.join(log_dir, 'debug.log'), maxBytes=10*1024*1024, backupCount=5)
    debug_handler.setLevel(logging.DEBUG)
    debug_handler.setFormatter(formatter)

    # ERROR 레벨 로그 핸들러
    error_handler = RotatingFileHandler(os.path.join(log_dir, 'error.log'), maxBytes=10*1024*1024, backupCount=5)
    error_handler.setLevel(logging.ERROR)
    error_handler.setFormatter(formatter)

    # 핸들러를 로거에 추가
    logger.addHandler(info_handler)
    logger.addHandler(debug_handler)
    logger.addHandler(error_handler)

    return logger

# 기본 로거 인스턴스 생성
default_logger = setup_logger()
