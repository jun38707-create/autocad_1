
import win32com.client
import pythoncom
import win32gui

def diagnose_center_line():
    print("=== [진단] 횡단면도 중심선(Center Line) 탐색 ===")
    print("오차의 원인을 찾기 위해, 횡단면도 속에 '수직 중심선'이 있는지 확인합니다.")
    
    try:
        acad = win32com.client.GetActiveObject("AutoCAD.Application")
        doc = acad.ActiveDocument
        
        # 창 활성화
        try:
            hwnd = win32gui.FindWindow(None, acad.Caption)
            if hwnd: win32gui.SetForegroundWindow(hwnd)
        except: pass

        print("\n[지시] 문제가 발생하는 횡단면도(예: 0+100)를 하나 골라주세요.")
        doc.Utility.Prompt("\n횡단면도 전체를 포함하는 박스를 그려주세요.")
        
        pt_base = win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, (0.0, 0.0, 0.0))
        p1 = doc.Utility.GetPoint(pt_base, "\n첫 번째 구석: ")
        p1_var = win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, p1)
        p2 = doc.Utility.GetCorner(p1_var, "\n두 번째 구석: ")
        
        min_x = min(p1[0], p2[0])
        max_x = max(p1[0], p2[0])
        min_y = min(p1[1], p2[1])
        max_y = max(p1[1], p2[1])
        
        print(f"탐색 영역: X({min_x:.1f}~{max_x:.1f}), Y({min_y:.1f}~{max_y:.1f})")
        
        model = doc.ModelSpace
        candidates = []
        
        print("객체 분석 중...")
        for i in range(model.Count):
            obj = model.Item(i)
            if obj.ObjectName == "AcDbLine":
                # 선분의 시작/끝점 확인
                # StartPoint/EndPoint는 튜플
                sp = obj.StartPoint
                ep = obj.EndPoint
                
                # 영역 안에 있는지
                mid_x = (sp[0] + ep[0]) / 2
                mid_y = (sp[1] + ep[1]) / 2
                
                if min_x <= mid_x <= max_x and min_y <= mid_y <= max_y:
                    # 수직선 체크 (X좌표가 거의 같음)
                    if abs(sp[0] - ep[0]) < 0.01:
                        height = abs(sp[1] - ep[1])
                        # 너무 짧은 선은 제외 (예: 1.0m 이상)
                        if height > 1.0:
                            candidates.append({
                                'handle': obj.Handle,
                                'x': sp[0],
                                'height': height
                            })

        print(f"\n[결과] 영역 내 수직선(Vertical Line) {len(candidates)}개 발견")
        
        if len(candidates) > 0:
            # X좌표 순으로 정렬
            candidates.sort(key=lambda c: c['x'])
            
            # 박스 중심과 가장 가까운 선 찾기
            box_center_x = (min_x + max_x) / 2
            best_line = min(candidates, key=lambda c: abs(c['x'] - box_center_x))
            
            for i, c in enumerate(candidates):
                mark = " (추천 ★)" if c == best_line else ""
                print(f"  {i+1}. X={c['x']:.2f}, 높이={c['height']:.2f}m{mark}")
                
            print("\n만약 위 '추천'된 선이 도면의 중심선(CL)이 맞다면,")
            print("이제부턴 '텍스트'가 아니라 이 '선'을 기준으로 삼으면 정확해집니다!")
        else:
            print("\n[실패] 수직 중심선을 찾지 못했습니다. (선이 끊겨 있거나 Polyline일 수 있음)")

    except Exception as e:
        print(f"[오류] {e}")

if __name__ == "__main__":
    diagnose_center_line()
    input("\n엔터 키를 누르면 종료합니다...")
