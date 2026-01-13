import win32com.client
import pythoncom
import win32gui
import time

def test_interaction():
    print("=== [진단] AutoCAD 제어 진단 시작 ===")
    
    try:
        # 1. Connect
        acad = win32com.client.Dispatch("AutoCAD.Application")
        doc = acad.ActiveDocument
        print(f"[성공] 연결됨: {acad.Caption}")
        print(f"       버전: {acad.Version}")
        
        # 2. Focus Test
        print("\n[진단 1] 윈도우 활성화 테스트")
        try:
            # HWND 찾기 (Caption 이용)
            hwnd = win32gui.FindWindow(None, acad.Caption)
            if hwnd:
                print(f"       창 핸들 발견: {hwnd}")
                # 최소화 상태면 복구
                if win32gui.IsIconic(hwnd):
                    win32gui.ShowWindow(hwnd, 9) # SW_RESTORE
                
                # 강제로 맨 앞으로 가져오기
                win32gui.SetForegroundWindow(hwnd)
                print("[성공] 캐드 창을 맨 앞으로 가져왔습니다.")
            else:
                print("[경고] 캐드 창 핸들을 찾을 수 없습니다.")
        except Exception as e:
            print(f"[실패] 윈도우 제어 실패: {e}")

        # 3. Simple Command Test
        print("\n[진단 2] 명령 전달 테스트 (원 그리기)")
        try:
            # (0,0)에 반지름 10인 원 그리기
            # VARIANT 타입 변환
            pt = win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, (0.0, 0.0, 0.0))
            circle = doc.ModelSpace.AddCircle(pt, 10.0)
            print("[성공] (0,0)에 원을 그렸습니다. 확인해보세요.")
        except Exception as e:
            print(f"[실패] 원 그리기 실패: {e}")
            
        # 4. Interactive Input Test
        print("\n[진단 3] 사용자 입력 테스트 (GetPoint)")
        print("       캐드 화면에서 아무 곳이나 클릭해주세요.")
        
        try:
            doc.Utility.Prompt("\n[진단] 화면을 클릭하여 반응을 확인하세요.\n")
            time.sleep(0.5)
            
            # None 대신 인자를 아예 생략하고 시도 (win32com 지원 여부 확인)
            # 또는 Point를 생략하는 방식 시도
            pt = doc.Utility.GetPoint("\n[진단] 클릭 좌표 확인: ")
            print(f"[성공] 입력받은 좌표: {pt}")
        except Exception as e:
            print(f"[실패 1차] GetPoint(Prompt) 실패: {e}")
            try:
                # 2차 시도: (0,0,0)을 기준점으로 주고 시도
                pt_base = win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, (0.0, 0.0, 0.0))
                pt = doc.Utility.GetPoint(pt_base, "\n(2차) 기준점(0,0)에서 클릭: ")
                print(f"[성공] 2차 시도 좌표: {pt}")
            except Exception as e2:
                print(f"[실패 2차] GetPoint(Point, Prompt) 실패: {e2}")

    except Exception as e:
        print(f"\n[치명적 오류] 진단 중지: {e}")

    print("\n=== 진단 종료 ===")
    input("종료하려면 엔터를 누르세요...")

if __name__ == "__main__":
    test_interaction()
