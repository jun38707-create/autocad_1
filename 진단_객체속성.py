import win32com.client
import pythoncom
import math

def diagnostic():
    print("CAD 객체 정밀 진단 시작...")
    try:
        acad = win32com.client.GetActiveObject("AutoCAD.Application")
        doc = acad.ActiveDocument
        
        # 1단계에서 확인된 핸들 사용
        handle = "6DC"
        print(f"대상 핸들: {handle}")
        
        try:
            obj = doc.HandleToObject(handle)
            print(f"객체 이름: {obj.ObjectName}")
            
            # 메서드 지원 여부 테스트
            print("메서드 테스트:")
            methods = ["GetPointAtDistance", "GetFirstDeriv", "GetParameterAtDistance"]
            for m in methods:
                try:
                    # 속성/메서드가 존재하는지 체크
                    has_attr = hasattr(obj, m)
                    print(f"- {m}: {'지원함' if has_attr else '지원 안 함 (또는 Late Binding 문제)'}")
                except:
                    print(f"- {m}: 체크 중 오류 발생")
            
            # 실제 호출 시도 (거리 1.0 지점)
            try:
                pt = obj.GetPointAtDistance(1.0)
                print(f"GetPointAtDistance(1.0) 호출 성공: {pt}")
            except Exception as e:
                print(f"GetPointAtDistance(1.0) 호출 실패: {e}")
                
        except Exception as e:
            print(f"객체 로드 실패: {e}")
            
    except Exception as e:
        print(f"CAD 연결 실패: {e}")

if __name__ == "__main__":
    diagnostic()
