import json

def main(input=None):
    
    input_data = json.loads(input)
    
    with open('eq_login.txt', 'w', encoding='utf-8') as f:
        f.write(f" input type: {type(input)} \ninput value: {input}")

    uid = input_data["아이디"].split(";")
    upw = input_data["비밀번호"].split(";")
    
    # 아이디와 비밀번호 개수 매칭
    if len(uid) != len(upw):
        return json.dumps({
            "status" : "failed",
            "msg" : "아이디와 비밀번호의 개수가 일치하지 않습니다."
        }, ensure_ascii=False, indent=2)
    
    # 아이디와 비밀번호 개수 매칭
    credentials = list(zip(uid, upw))
    
    # 결과 딕셔너리 생성
    result = {
        "status": "success",
        "message": "아이디와 비밀번호를 성공적으로 처리했습니다.",
        "credentials": credentials
    }
    
    return json.dumps(result, ensure_ascii=False)
