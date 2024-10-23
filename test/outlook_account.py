import json

def main(input=None):
    
    with open('outlook_account.txt', 'w', encoding='utf-8') as f:
        f.write(f" input type: {type(input)} \ninput value: {input}")
    
    uid = input["M-ID"]
    upw = input["M-PW"]
    
    result = {
        "status" : "success",
        "msg" : "ID, PW 받기 성공",
        "received_id" : uid,
        "received_pw" : upw
    }
    
    return json.dumps(result, ensure_ascii=False, indent=2, sort_keys=True)

if __name__ == "__main__":
    main()