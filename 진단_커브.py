
import win32com.client
import comtypes.client
import sys

def test_curve():
    print("=== [진단] 곡선 함수(GetPointAtDist) 테스트 ===")
    
    try:
        # 1. Win32com Test
        print("\n[테스트 1] Win32com 연결...")
        acad_win32 = win32com.client.GetActiveObject("AutoCAD.Application")
        doc_win32 = acad_win32.ActiveDocument
        
        # User selection
        print("  > 평면 선형(Polyline)을 선택해 주세요 (Win32)...")
        try:
            selected = doc_win32.Utility.GetEntity(None, "\n선택: ")
            obj_win32 = selected[0]
            print(f"  > 선택된 객체: {obj_win32.ObjectName}")
            
            # 1. Check GetBulge (Fundamental for manual calc)
            print("  > GetBulge(0) 호출 시도...")
            try:
                b = obj_win32.GetBulge(0)
                print(f"  > [성공] Bulge(0): {b}")
            except Exception as e:
                print(f"  > [실패] GetBulge: {e}")

            # 2. Check Methods
            print(f"  > 메서드 리스트 확인 (일부): {[m for m in dir(obj_win32) if 'Bulge' in m or 'Dist' in m]}")

        except Exception as e:
            print(f"  > [선택 실패] {e}")

        # 2. Comtypes Test
        print("\n[테스트 2] Comtypes 연결...")
        try:
            acad_ct = comtypes.client.GetActiveObject("AutoCAD.Application")
            doc_ct = acad_ct.ActiveDocument
            
            # Using Handle from win32 object to get Comtypes object
            handle = obj_win32.Handle
            print(f"  > 핸들({handle})로 Comtypes 객체 로드...")
            obj_ct = doc_ct.HandleToObject(handle)
            
            # Try GetPointAtDist
            print("  > GetPointAtDist(10.0) 호출 시도...")
            try:
                # Comtypes explicit method usually needs pointer interface, 
                # but dynamic might work.
                pt = obj_ct.GetPointAtDist(10.0)
                print(f"  > [성공] 결과: {pt}")
            except Exception as e:
                print(f"  > [실패] {e}")
                
        except Exception as e:
            print(f"  > [Comtypes 연결 실패] {e}")

    except Exception as e:
        print(f"[치명적 오류] {e}")

if __name__ == "__main__":
    test_curve()
    input("\n종료하려면 엔터를 누르세요...")
