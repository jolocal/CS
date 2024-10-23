import os
import extract_msg
import re
import json

from response_formatter import ResponseFormatter as RF
from logger_setup import setup_logger


def extract_imo_number(text):
    # 모든 IMO 번호 형식을 포함하는 패턴
    pattern = re.compile(r'IMO[\s\-]*(?:NO\.?|Number)?[:.\s\-]*\(?(\d{7})\)?', re.IGNORECASE)
    
    match = pattern.search(text)
    if match:
        return match.group(1)
    
    # IMO 키워드 없이 단독으로 사용된 7자리 숫자를 위한 보조 패턴
    fallback_pattern = re.compile(r'\b(\d{7})\b')
    fallback_match = fallback_pattern.search(text)
    if fallback_match:
        return fallback_match.group(1)
    
    return '[N/A]'

def correct_filename(filename):
    # 파일명에서 크기 정보와 .msg 확장자 제거
    correct_filename = re.sub(r'\s*\(\d+(?:\.\d+)?[KMG]B\)\.msg$', '', filename)
    return correct_filename

def process_emails(work_directory, formatter, logger):
    
    메일정보리스트 = []
    
    logger.info("메일 정보 추출 프로세스 시작")
    logger.debug(f"작업 디렉토리: {work_directory}")
    
    # msg 파일 목록 추출
    msg_files = [f for f in os.listdir(work_directory) if f.endswith('.msg')]
    
    # 파일 목록 존재 여부 확인
    if not msg_files:
        message = "처리할 .msg 파일이 없습니다."
        logger.warning(message)
        formatter.add_contexts("파일 확인", "failed", message)
        return False
    
    logger.info(f"{len(msg_files)}개의 .msg 파일을 찾았습니다.")

    # 각 파일에 대해 반복 실행
    for idx, msg_file in enumerate(msg_files, start=1):
        file_path = os.path.join(work_directory, msg_file)
        
        try:
            # 2) 메일 제목과 본문에서 IMO 번호 추출
            msg = extract_msg.Message(file_path)
            subject = msg.subject
            body = msg.body
            
            imo_number = extract_imo_number(subject)
            if imo_number == '[N/A]':
                imo_number = extract_imo_number(body)
                
            # 3) 메일 제목 보정
            cleaned_filename = correct_filename(msg_file)
            
            # 4) 메일 정보 리스트에 추가
            메일정보리스트.append({
                '제목': cleaned_filename,
                'IMO번호': imo_number,
                '파일명': msg_file
            })
            
        except Exception as e:
            logger.error(f"파일 처리 중 오류 발생: {msg_file}, 오류: {str(e)}")
            formatter.add_contexts(idx + 1, f"파일 처리: {msg_file}", "failed", f"오류 발생: {str(e)}")
    
    logger.info(f"파일 처리 완료, 메일 정보 리스트 작성 완료")
    formatter.add_contexts(f"파일 처리", "completed", f"메일 정보 리스트 작성 완료")
    
    # 파일 저장
    메일정보리스트파일 = r"C:\work\RPA\견적서메일의선주사구분및담당자배분\t.임시폴더\메일정보리스트.txt"
    
    try:
        with open(메일정보리스트파일, 'w', encoding='utf-8') as f:
            json.dump(메일정보리스트, f, ensure_ascii=False, indent=2)
        
        logger.info(f"메일 정보가 {메일정보리스트파일}에 저장되었습니다.")
        formatter.add_contexts("결과 저장", "completed", f"메일 정보가 {메일정보리스트파일}에 저장되었습니다.")
        
    except Exception as e:
        logger.error(f"메일정보리스트 파일 저장 중 오류 발생 : {str(e)}")
        formatter.add_contexts("결과 저장", "failed", f"파일 저장 중 오류 발생: {str(e)}")
    
    logger.info("메일 정보 추출 프로세스 종료")
    return True

# def main(작업폴더경로):
#     formatter = RF()
#     logger = setup_logger()
    
#     process_result = process_emails(작업폴더경로, formatter, logger)
    
#     if not process_result:
#         formatter.response['status'] = "failed"
    
#     logger.info(f"최종 결과: {formatter.response['status']}")
#     return formatter.to_json()

# 테스트용
if __name__ == "__main__":
    formatter = RF()
    logger = setup_logger()
    
    작업폴더경로 = input("작업 폴더 경로를 입력하세요.")
    process_result =  process_emails(작업폴더경로, formatter, logger        )
    
    if not process_result:
        formatter.response['status'] = "failed"
    
    logger.info(f"최종 결과: {formatter.response['status']}")
    print(formatter.to_json())
