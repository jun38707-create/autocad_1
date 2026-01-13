import win32com.client
import pythoncom
import os
import json
import win32gui
import time

import bisect

def extract_cross_sections_auto():
    print("2단계: [자동] 스테이션 기반 객체 그룹화 및 데이터 추출을 시작합니다.")
    print(">> 대량 데이터 처리를 위한 최적화 모드로 동작합니다.")
    
    try:
        try:
            acad = win32com.client.GetActiveObject("AutoCAD.Application")
        except:
            acad = win32com.client.Dispatch("AutoCAD.Application")
            
        doc = acad.ActiveDocument
        
        # [안정화] ModelSpace 접근 전 Document 유효성 체크
        try:
            model = doc.ModelSpace
        except Exception as e:
            # 문서가 없거나 로딩 안됨 -> 잠시 대기 후 재시도
            time.sleep(1.0)
            doc = acad.ActiveDocument
            model = doc.ModelSpace
            
        # [중요] 캐드 창 활성화 (입력 씹힘 방지)
        try:
            hwnd = win32gui.FindWindow(None, acad.Caption)
            if hwnd:
                # 최소화 상태면 복구
                if win32gui.IsIconic(hwnd): win32gui.ShowWindow(hwnd, 9)
                win32gui.SetForegroundWindow(hwnd)
        except: pass

        # 모드 선택 (캐드 내부에서 입력받기)
        mode = "2" # 기본값 (문자열)
        doc.Utility.Prompt("\n[모드 선택] 1:자동(기본), 2:사용자지정(직접선택)")
        try:
            doc.Utility.InitializeUserInput(0, "1 2")
            val = doc.Utility.GetKeyword("\n모드 선택 [1/2] <2>: ")
            if val == "" or val == " ": mode = "2"
            else: mode = val
        except:
            mode = "2"

        doc.Utility.Prompt(f"\n>> 선택된 모드: {mode}번\n")
        
        # 기본 탐색 범위
        rel_L = 20.0
        rel_R = 20.0
        rel_B = 5.0
        rel_T = 40.0
        
        if mode == "2":
            doc.Utility.Prompt("\n[사용자 정의] 기준이 될 '횡단면도 하나'의 영역(박스)을 그려주세요.")
            try:
                # [안정화 2] 기준점 (0,0,0) 생성 (GetPoint 에러 방지)
                pt_base = win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, (0.0, 0.0, 0.0))
                
                # 첫 번째 점 클릭
                # (참고: 0,0에서 시작되는 고무줄 선이 보일 수 있으나 무시하고 클릭하세요)
                p1 = doc.Utility.GetPoint(pt_base, "\n첫 번째 구석(좌측 하단) 클릭: ")
                
                # [안정화 3] GetCorner를 위해 p1을 VARIANT로 변환 (필수)
                # p1은 튜플로 반환되므로 이를 다시 VARIANT로 감싸줘야 함
                p1_var = win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, p1)
                
                # 두 번째 점 클릭
                p2 = doc.Utility.GetCorner(p1_var, "\n두 번째 구석(우측 상단) 클릭: ")
                
                # 박스 범위 계산
                box_min_x = min(p1[0], p2[0])
                box_max_x = max(p1[0], p2[0])
                box_min_y = min(p1[1], p2[1])
                box_max_y = max(p1[1], p2[1])
                
                
                # [수정] 박스 안에 있는 '기준 텍스트' 찾기
                ref_text = None
                for i in range(model.Count):
                    obj = model.Item(i)
                    if "Text" in obj.ObjectName:
                        ins = obj.InsertionPoint
                        if box_min_x <= ins[0] <= box_max_x and box_min_y <= ins[1] <= box_max_y:
                            txt = obj.TextString
                            if "+" in txt or (len(txt) > 0 and txt[0].isdigit()):
                                ref_text = obj
                                break 
                
                # 기준 데이터 (높이, 오프셋)
                ref_line_height = 0.0
                ref_offset_x = 0.0
                ref_offset_y = 0.0 # Line MidY - Text Y
                use_ref_line = False

                if ref_text:
                    ins_text = ref_text.InsertionPoint
                    print(f"기준 텍스트 발견: {ref_text.TextString}")
                    
                    rel_L = ins_text[0] - box_min_x
                    rel_R = box_max_x - ins_text[0]
                    rel_B = ins_text[1] - box_min_y
                    rel_T = box_max_y - ins_text[1]
                    print(f"설정된 범위: L={rel_L:.2f}, R={rel_R:.2f}, B={rel_B:.2f}, T={rel_T:.2f}")

                    # [변경] 중심점 클릭 대신 "기준 수직선(Center Line)" 선택
                    doc.Utility.Prompt("\n[중요] 도면의 중심축이 되는 '수직선(Center Line)'을 클릭해 주세요.")
                    try:
                        time.sleep(0.5)
                        picked_obj = doc.Utility.GetEntity(None, "\n기준 수직선 선택: ")
                        ref_line = picked_obj[0]
                        
                        if ref_line.ObjectName == "AcDbLine":
                            sp = ref_line.StartPoint
                            ep = ref_line.EndPoint
                            
                            # 수직 체크
                            if abs(sp[0] - ep[0]) < 0.5:
                                ref_line_height = abs(sp[1] - ep[1])
                                line_mid_x = (sp[0] + ep[0]) / 2
                                line_mid_y = (sp[1] + ep[1]) / 2
                                
                                # 텍스트와의 관계 저장
                                ref_offset_x = line_mid_x - ins_text[0]
                                ref_offset_y = line_mid_y - ins_text[1]
                                use_ref_line = True
                                
                                print(f"기준선 설정 완료: 높이={ref_line_height:.2f}m, 오프셋 dX={ref_offset_x:.2f}")
                            else:
                                print("[경고] 선택한 선이 수직선이 아닙니다. 텍스트 기준을 사용합니다.")
                        else:
                            print("[경고] 선(Line) 객체가 아닙니다.")
                            
                    except Exception as e_pick:
                        print(f"[경고] 선 선택 취소/실패({e_pick}). 텍스트 기준을 사용합니다.")

                else:
                    print("[오류] 지정된 영역 안에 측점 텍스트가 없습니다.")
                    return False
                    
            except Exception as e:
                print(f"[오류] 영역 지정 취소 또는 실패: {e}")
                return False

        texts = []
        
        # [최적화 1] 객체를 매번 읽지 않고 캐싱 + 정렬 (Spatial Indexing)
        # 구조: (min_x, max_x, min_y, max_y, obj_handle, obj_type, obj)
        cached_lines = [] 
        
        # UI 입력 직후 대기
        time.sleep(1.0)

        print("도면 객체 분류 및 위치 정보 캐싱 중... (잠시만 기다려주세요)")
        try: cnt = model.Count
        except: cnt = 0
        
        start_time = time.time()
            
        for i in range(cnt):
            try:
                obj = model.Item(i)
                obj_name = obj.ObjectName
                
                if "Text" in obj_name:
                    texts.append(obj)
                
                # [최적화] Line과 Polyline만 캐싱 대상으로 삼음
                elif obj_name == "AcDbLine" or "Polyline" in obj_name or "Point" in obj_name or "Circle" in obj_name:
                    try:
                        # GetBoundingBox는 무거운 연산이므로 여기서 한 번만 수행
                        min_pt, max_pt = obj.GetBoundingBox()
                        
                        # (min_x, max_x, min_y, max_y, handle, name, obj_ptr)
                        # 정렬을 위해 min_x를 0번 인덱스로 둠
                        cached_lines.append((
                            min_pt[0], max_pt[0], 
                            min_pt[1], max_pt[1], 
                            obj.Handle, 
                            obj_name,
                            obj
                        ))
                    except:
                        continue
            except: continue
        
        # [최적화 2] bisect 사용을 위해 x좌표 기준으로 정렬
        cached_lines.sort(key=lambda x: x[0])
        
        elapsed_limit = time.time() - start_time
        print(f"-> 객체 인덱싱 완료: 텍스트 {len(texts)}개, 선형 {len(cached_lines)}개 (소요시간: {elapsed_limit:.2f}초)")
        
        cross_section_data = []
        
        print("횡단면 데이터 그룹화 처리 중...")
        
        # 최적화된 검색을 위한 키(min_x) 리스트 별도 추출
        keys_x = [original[0] for original in cached_lines]
        
        for idx, txt in enumerate(texts):
            # 진행상황 표시 (50개 단위)
            if idx > 0 and idx % 50 == 0:
                print(f"  > {idx}/{len(texts)} 처리 중...")

            content = txt.TextString
            if "+" in content or (len(content) > 1 and content[0].isdigit()):
                ins_pt = txt.InsertionPoint
                x, y = ins_pt[0], ins_pt[1]
                
                min_x = x - rel_L
                max_x = x + rel_R
                min_y = y - rel_B
                max_y = y + rel_T
                
                contained_handles = []
                best_line_x = None
                best_dist_err = 9999.0
                
                est_line_x = x + ref_offset_x

                # [최적화 3] bisect를 이용해 x 범위에 해당할 가능성이 있는 후보군만 추출
                # 검색 범위보다 오른쪽(min_x > max_x)에 있는 객체는 볼 필요 없음
                # 검색 범위: 객체의 min_x가 (target_max_x)보다 작아야 함 -> start_idx
                # 하지만, 객체의 max_x가 (target_min_x)보다 커야 겹침.
                # 단순화: min_x 기준으로 범위 [min_x - alpha, max_x] 정도를 가져와서 필터링
                
                # min_x가 '탐색범위의 최대 X'보다 작은 지점까지만 보면 됨 (그 뒤는 min_x 자체가 너무 커서 안 겹침)
                # cached_lines는 min_x로 정렬되어 있음.
                
                # 1. min_x가 탐색범위 max_x보다 큰 첫 번째 위치를 찾음 -> 그 전까지만 후보
                search_end_idx = bisect.bisect_right(keys_x, max_x)
                
                # 2. 시작 위치는? min_x가 비생상적으로 작은건 스킵하고 싶지만, 
                # 객체 길이가 길 수 있으므로 min_x가 아주 작아도 max_x가 여기에 걸칠 수 있음.
                # 따라서 시작값은 0부터 보는게 안전함 (지형선처럼 아주 긴 선이 있을 수 있음)
                # 단, 여기서는 횡단면 요소들이 '국소적'이라고 가정하면 어느정도 최적화 가능
                # 안전하게 0부터 search_end_idx까지만 슬라이싱 (그래도 전체 루프보단 훨씬 적음)
                
                # 만약 객체들이 대체로 작다면(박스 크기 이내), 
                # min_x가 (target_min_x - max_possible_obj_len) 보다 큰 것부터 봐도 됨.
                # 그러나 긴 선 때문에 0부터 봅니다. 대신 search_end_idx로 뒤쪽은 확실히 잘림.
                
                candidate_objs = cached_lines[:search_end_idx]
                
                # 만약 너무 많으면 뒤에서부터 역순으로 보거나 추가 최적화 가능하지만,
                # 보통 min_x 정렬만으로도 N/2 이상의 효과를 봄.
                # 추가: start_idx 최적화 -> min_x가 (min_x - 100) 보다 작은건 거의 없을거라 가정... 
                # 하지만 안전 제일.
                
                for c_obj in candidate_objs:
                    # c_obj: (min_x, max_x, min_y, max_y, handle, type, obj_ptr)
                    c_min_x, c_max_x, c_min_y, c_max_y = c_obj[0], c_obj[1], c_obj[2], c_obj[3]
                    
                    # X축 겹침 체크 (이미 min_x <= max_x는 보장됨)
                    if c_max_x < min_x: continue # 객체가 너무 왼쪽에 있음
                    
                    # Y축 겹침 체크
                    # (간단한 AABB 충돌 검사)
                    if c_max_y < min_y or c_min_y > max_y: continue
                    
                    # 중심점 포함 여부 정밀 체크
                    mid_x = (c_min_x + c_max_x) / 2
                    mid_y = (c_min_y + c_max_y) / 2
                    
                    if min_x <= mid_x <= max_x and min_y <= mid_y <= max_y:
                        obj_ptr = c_obj[6]
                        
                        # [필터링 1] 너무 큰 객체
                        obj_w = c_max_x - c_min_x
                        obj_h = c_max_y - c_min_y
                        box_w = (max_x - min_x)
                        box_h = (max_y - min_y)
                        
                        if obj_w > box_w * 1.5 or obj_h > box_h * 1.5:
                            continue

                        # [필터링 2] 테이블 수평선
                        if c_obj[5] == "AcDbLine":
                            # StartPoint, EndPoint를 매번 가져오는건 비용이 듦.
                            # 하지만 갯수가 줄었으므로 괜찮음.
                            try:
                                sp = obj_ptr.StartPoint
                                ep = obj_ptr.EndPoint
                                is_horizontal = abs(sp[1] - ep[1]) < 0.1
                                line_len = abs(sp[0] - ep[0])
                                if is_horizontal and line_len > (box_w * 0.8):
                                    continue
                            except: continue
                                
                        contained_handles.append(c_obj[4]) # Handle
                        
                        # 기준선 로직
                        if use_ref_line and c_obj[5] == "AcDbLine":
                            try:
                                sp = obj_ptr.StartPoint
                                ep = obj_ptr.EndPoint
                                if abs(sp[0] - ep[0]) < 0.1: # 수직선
                                    curr_h = abs(sp[1] - ep[1])
                                    if abs(curr_h - ref_line_height) < 0.5:
                                        dist_err = abs(sp[0] - est_line_x)
                                        if dist_err < best_dist_err:
                                            best_dist_err = dist_err
                                            best_line_x = sp[0]
                            except: continue

                if len(contained_handles) > 0:
                    final_x = x
                    final_y = y
                    
                    if use_ref_line and best_line_x is not None:
                         final_x = best_line_x
                         final_y = y + ref_offset_y
                    
                    cross_section_data.append({
                        "station": content,
                        "base_point": [final_x, final_y],
                        "object_handles": contained_handles
                    })
        
        print(f"\n[추출 결과] 총 {len(cross_section_data)}개의 횡단면도 세트가 확인되었습니다.")
        for item in cross_section_data:
            print(f"- {item['station']}: 객체 {len(item['object_handles'])}개 그룹화 완료")
            
        # 데이터를 파일로 저장
        save_path = os.path.join(os.getcwd(), "횡단면도_데이터.json")
        with open(save_path, "w", encoding="utf-8") as f:
            json.dump(cross_section_data, f, ensure_ascii=False, indent=4)
        
        print(f"\n데이터가 저장되었습니다: {save_path}")
        return len(cross_section_data) > 0
        
    except Exception as e:
        print(f"\n[오류] 자동 추출 중 문제가 발생했습니다: {e}")
        return False

if __name__ == "__main__":
    if extract_cross_sections_auto():
        print("\n2단계 완료! 이제 '추출 완료'라고 말씀해 주세요.")
    else:
        print("\n추출된 데이터가 없습니다. 탐색 범위를 조정해야 할 수 있습니다.")
