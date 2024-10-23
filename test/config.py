import pandas as pd
import openpyxl
import json

def main(input=None):
    기준정보path = r'C:\work\RPA\견적서메일의선주사구분및담당자배분\a.기준정보\기준정보.xlsx'
    # Excel 파일 읽기, 헤더 없음으로 설정하고 열 이름을 직접 지정
    df = pd.read_excel(기준정보path, engine='openpyxl')
    
    # key열과 value 열만 선택하고, NaN값 제거
    config_df = df[['key','value']].dropna()
    print(f">>>config_df: \n {config_df}")
    
    # df를 딕셔너리로 변환
    config_dict = dict(zip(config_df['key'], config_df['value']))
    print(f">>>config_dict: \n {config_dict}")
    
    #? 파이썬 딕셔너리를 출력하면 한글이 깨져보일 수 있음 (실제론 깨지지않음, Python의 문자열 표현방식)
    #? 딕셔너리를 JSON 문자열로 변환하여 한글이 깨지지 않도록 함
    return json.dumps(config_dict, ensure_ascii=False, indent=2, sort_keys=True)
    
if __name__ == "__main__":
    main()

# {
#   "M-ID": "rpabot2@iccp-mgps.com",
#   "M-PW": "kcgv231219@",
#   "기준폴더": "C:\\RPA\\견적서메일의선주사구분및담당자배분\\a.기준정보\\",
#   "작업폴더": "C:\\RPA\\견적서메일의선주사구분및담당자배분\\b.작업폴더\\",
#   "결과폴더": "C:\\RPA\\견적서메일의선주사구분및담당자배분\\c.결과폴더\\",
#   "다운폴더": "C:\\RPA\\견적서메일의선주사구분및담당자배분\\d.다운폴더\\",
#   "백업폴더": "C:\\RPA\\견적서메일의선주사구분및담당자배분\\e.백업폴더\\",
#   "오류폴더": "C:\\RPA\\견적서메일의선주사구분및담당자배분\\f.오류폴더\\",
#   "임시폴더": "C:\\RPA\\견적서메일의선주사구분및담당자배분\\t.임시폴더\\",
#   "아이디": "kcslb@iccp-mgps.com;dotory0412@gmail.com;kcas3@iccp-mgps.com;vnr3al@gmail.com;gatznara@gmail.com",
#   "비밀번호": "C7715cat@;C7715cat@;C7715cat@;Alsals1134!;zpdlTl0897@"
# }
    
    



