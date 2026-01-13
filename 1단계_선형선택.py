import win32com.client
import pythoncom
import sys
import win32gui
import time

def select_alignment():
    print("AutoCAD에서 평면 중심선(Polyline)을 선택해 주세요.")
    
    try:
        # AutoCAD 애플리케이션 연결 (안정적 연결)
        try:
            acad = win32com.client.GetActiveObject("AutoCAD.Application")
        except:
            acad = win32com.client.Dispatch("AutoCAD.Application")

        doc = acad.ActiveDocument
        
        # [안정화] ModelSpace 접근 전 Document 유효성 체크
        try:
            model = doc.ModelSpace
        except Exception as e:
            time.sleep(1.0)
            doc = acad.ActiveDocument
            model = doc.ModelSpace
            
        utility = doc.Utility
        
        # AutoCAD 화면 활성화 (입력 씹힘 방지)
        try:
            hwnd = win32gui.FindWindow(None, acad.Caption)
            if hwnd:
                if win32gui.IsIconic(hwnd): win32gui.ShowWindow(hwnd, 9)
                win32gui.SetForegroundWindow(hwnd)
        except: pass
        
        # 화면 활성화 대기
        time.sleep(0.5)
        
        # 객체 선택 프롬프트
        print("\n[알림] AutoCAD 화면에서 평면 중심선(Polyline)을 클릭하세요.")
        try:
            # GetEntity는 (객체, 선택지점)을 반환함
            # [수정] 안정적인 입력을 위해 Utility 직접 호출 및 재시도 로직 제거 (단순 호출)
            return_val = utility.GetEntity(None, "\n평면 중심선(Polyline)을 클릭하세요: ")
            obj = return_val[0]
            
            # 객체 타입 확인
            obj_name = obj.ObjectName
            if "Polyline" in obj_name:
                print(f"\n[성공] 객체가 선택되었습니다.")
                print(f"- 객체 종류: {obj_name}")
                print(f"- 핸들 번호: {obj.Handle}")
                
                # 핸들을 반환하여 다음 단계에서 활용 가능하도록 함
                return obj.Handle
            else:
                print(f"\n[오류] 선택한 객체가 폴리라인이 아닙니다. (선택된 타입: {obj_name})")
                return None
                
        except Exception as e:
            print(f"\n[취소] 선택을 취소했거나 오류가 발생했습니다: {e}")
            return None
            
    except Exception as e:
        print(f"\n[오류] 시스템 오류가 발생했습니다: {e}")
        return None

if __name__ == "__main__":
    handle = select_alignment()
    if handle:
        print(f"\n선택 완료! 핸들 번호({handle})가 확인되었습니다.")
        # print("이제 이 창을 닫고 '선택 완료'라고 말씀해 주세요.") # 자동화 흐름상 주석 처리
    else:
        print("\n선택되지 않았습니다. 다시 실행해 주세요.")
