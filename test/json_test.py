import json

def main(input=None):
    try:
        # EUC-KR로 디코딩 후 UTF-8로 인코딩
        if isinstance(input, bytes):
            input = input.decode('euc-kr').encode('utf-8').decode('utf-8')
            
        # 로깅
        with open('labview_input_log.txt', 'w', encoding='utf-8') as f:
            f.write(f"Input type: {type(input)} \n Value: {input}")
        
        # 결과 생성
        result = f"입력받은 값: {input} / \n Output: Output / 아웃풋 / 1234"
        
        return result
        # 결과를 JSON 형식으로 반환
        # return json.dumps({"result": result}, ensure_ascii=False)
    except Exception as e:
        return json.dumps({"error": f"{type(e).__name__}: {str(e)}"}, ensure_ascii=False)

# LabVIEW에서는 이 부분이 실행되지 않습니다
if __name__ == "__main__":
    print(main("테스트 입력"))