import win32com.client
import pythoncom
import os
import json
import math
import comtypes.client
import time

# 사용자 설정 변수 (필요시 여기서 수정)
USER_PH_LAYER_NAME = "중심점계획고마킹"  # 사용자가 지정한 계획고 중심점 레이어 이름

def auto_placement():
    print("3단계: [최종] 횡단면도 자동 배치를 시작합니다.")
    print(f"[설정] 계획고 중심 레이어 이름: '{USER_PH_LAYER_NAME}'")
    
    try:
        # 데이터 로드
        data_path = os.path.join(os.getcwd(), "횡단면도_데이터.json")
        if not os.path.exists(data_path):
            print("[오류] 2단계 데이터 파일이 없습니다.")
            return False
            
        with open(data_path, "r", encoding="utf-8") as f:
            sections = json.load(f)

        # [추가] 계획고 데이터 로드 및 옵션 확인
        ph_map = {} # { "0+100": 125.5, ... }
        use_ph = False
        
        ph_path = os.path.join(os.getcwd(), "계획고_데이터.json")
        if os.path.exists(ph_path):
            try:
                with open(ph_path, "r", encoding='utf-8') as f:
                    ph_list = json.load(f)
                    
                print(f"\n[옵션] '계획고 데이터'가 감지되었습니다. (총 {len(ph_list)}개)")
                ans = input(">> 계획고(PH)를 반영하여 높이를 보정하시겠습니까? (y/n): ").strip().lower()
                if ans == 'y':
                    use_ph = True
                    for item in ph_list:
                         k = item['station'].replace(" ", "")
                         ph_map[k] = item['ph']
                    print(">> 계획고 반영 모드로 동작합니다.")
                else:
                    print(">> 계획고를 반영하지 않고 바닥(Z=0)에 배치합니다.")
            except Exception as e:
                print(f"[경고] 계획고 데이터 읽기 실패: {e}")
                use_ph = False

        # comtypes를 사용한 안정적인 라이브러리 로딩
        try:
            acad_app = comtypes.client.GetActiveObject("AutoCAD.Application")
            doc = acad_app.ActiveDocument
        except:
            print("[오류] AutoCAD 연결 실패")
            return False
        
        # 1. 평면 선형 다시 선택
        print("\n[알림] 평면 선형(빨간색 폴리라인)을 다시 한번 클릭해 주세요.")
        try:
            # win32com으로 엔티티 선택
            import win32com.client
            acad_win = win32com.client.GetActiveObject("AutoCAD.Application")
            selected_ent = acad_win.ActiveDocument.Utility.GetEntity(None, "\n평면 선형을 선택하세요: ")[0]
            handle = selected_ent.Handle
            
            # comtypes로 정확한 인터페이스 로드
            alignment = doc.HandleToObject(handle)
        except Exception as e:
            print(f"[오류] 객체 선택 실패: {e}")
            return False
            
        if "Polyline" not in alignment.ObjectName:
            print(f"[오류] 선택된 객체({alignment.ObjectName})가 폴리라인이 아닙니다.")
            return False
            
        # 정확한 계산을 위해 win32com 객체 확보 (GetPointAtDist 사용)
        try:
            acad_win32 = win32com.client.GetActiveObject("AutoCAD.Application")
            doc_win32 = acad_win32.ActiveDocument
            alignment_win32 = doc_win32.HandleToObject(handle)
        except:
            print("[오류] Win32 객체 변환 실패")
            return False

        # 선형의 총 길이 확인
        try:
            total_length = float(alignment.Length)
            print(f"선형의 총 길이: {total_length:.4f}")
        except Exception as e:
            print(f"[오류] 선형 길이 측정 실패: {e}")
            return False

        print(f"\n총 {len(sections)}개의 횡단면도 배치를 시작합니다...")

        # [수정] WCS 좌표계산 함수 (Bulge 포함 w/ Math)
        def get_exact_point_and_tangent(alignment, target_dist):
            coords = list(alignment.Coordinates)
            
            curr_dist = 0.0
            num_verts = int(len(coords) / 2)
            
            for i in range(num_verts - 1):
                p1 = (coords[2*i], coords[2*i+1])
                p2 = (coords[2*i+2], coords[2*i+3])
                
                bulge = alignment.GetBulge(i)
                
                if abs(bulge) < 1e-6:
                    # 직선 구간
                    L = math.hypot(p2[0]-p1[0], p2[1]-p1[1])
                    if curr_dist + L >= target_dist:
                        remain = target_dist - curr_dist
                        ratio = remain / L if L > 0 else 0
                        
                        pt_x = p1[0] + (p2[0]-p1[0]) * ratio
                        pt_y = p1[1] + (p2[1]-p1[1]) * ratio
                        angle = math.atan2(p2[1]-p1[1], p2[0]-p1[0])
                        return (pt_x, pt_y, 0.0), angle
                    curr_dist += L
                else:
                    # 곡선(Arc) 구간
                    dx = p2[0] - p1[0]
                    dy = p2[1] - p1[1]
                    chord_len = math.hypot(dx, dy)
                    
                    theta = 4 * math.atan(bulge)
                    try:
                        radius = abs(chord_len / (2 * math.sin(theta/2)))
                    except: radius = 1.0 # prevent div0
                    arc_len = abs(radius * theta)
                    
                    if curr_dist + arc_len >= target_dist:
                        remain = target_dist - curr_dist
                        
                        # 중심점 계산
                        dist_to_line = (chord_len / 2) * ((1 - bulge**2) / (2 * bulge))
                        mid_x = (p1[0] + p2[0]) / 2
                        mid_y = (p1[1] + p2[1]) / 2
                        
                        cx = mid_x - dist_to_line * (dy / chord_len)
                        cy = mid_y + dist_to_line * (dx / chord_len)
                        
                        ang1 = math.atan2(p1[1] - cy, p1[0] - cx)
                        
                        # 각도 변화: Bulge 부호에 따라 방향 결정
                        sign = 1 if bulge > 0 else -1
                        angle_delta = (remain / radius) * sign
                        target_angle = ang1 + angle_delta
                        
                        pt_x = cx + radius * math.cos(target_angle)
                        pt_y = cy + radius * math.sin(target_angle)
                        
                        # 접선 각도: 반지름 각도 + 90도 (CCW 기준)
                        # Bulge > 0 (CCW) -> +90, Bulge < 0 (CW) -> -90
                        tangent_angle = target_angle + (math.pi/2 * sign)
                        
                        return (pt_x, pt_y, 0.0), tangent_angle
                        
                    curr_dist += arc_len

            last_p = (coords[-2], coords[-1])
            return (last_p[0], last_p[1], 0.0), 0.0

        # [재수정] 방향성 자동 체크 (Top is Start)
        coords = list(alignment.Coordinates)
        start_y = coords[1]
        if len(coords) >= 2: end_y = coords[-1]
        else: end_y = start_y
            
        print(f"\n[선형 분석] 시점 Y: {start_y:.2f}, 종점 Y: {end_y:.2f}")
        
        is_reverse = False
        if start_y < end_y:
            print(">> 감지됨: 선형이 '아래에서 위로(Bottom-to-Top)' 그려져 있습니다.")
            print(">> 사용자 요청(위가 시점)에 맞춰 '방향 뒤집기(Reverse)'를 적용합니다.")
            is_reverse = True
        else:
            print(">> 선형이 '위에서 아래로(Top-to-Bottom)' 정상 방향입니다.")
        
        # [안정화] COM 호출 재시도 함수
        def com_call(func, *args, retry=10):
             last_err = None
             for i in range(retry):
                 try:
                     return func(*args)
                 except Exception as e:
                     last_err = e
                     time.sleep(0.5 + (i * 0.2))
                     continue
             if last_err: raise last_err

        # [편의성] 텍스트 각도 보정
        def normalize_angle_readable(angle_rad):
            angle_rad = angle_rad % (2 * math.pi)
            deg = math.degrees(angle_rad)
            if 90 < deg < 270:
                angle_rad += math.pi
            return angle_rad

        # ---------------------------------------------------------
        # [Step 1] 중심선 100m 간격 마킹 (Marking)
        # ---------------------------------------------------------
        print("\n[시스템] Step 1: 중심선에 100m 간격 마킹을 시작합니다.")
        
        current_dist = 0.0
        while current_dist <= total_length:
            km = int(current_dist // 1000)
            m = int(current_dist % 1000)
            station_name = f"{km}+{m:03d}"
            
            try:
                # [방향 처리]
                calc_dist = current_dist
                if is_reverse:
                    calc_dist = total_length - current_dist
                
                target_pt_3d, tangent_angle = get_exact_point_and_tangent(alignment_win32, calc_dist)
                
                if is_reverse:
                    tangent_angle += math.pi # 방향 반전
                
                center_pt = win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, target_pt_3d)
                final_rotation = tangent_angle - (math.pi / 2)
                final_rotation = normalize_angle_readable(final_rotation)
                
                def create_marker():
                    t = doc_win32.ModelSpace.AddText(station_name, center_pt, 2.5)
                    t.Rotation = final_rotation
                    t.Color = 1 # Red
                    c = doc_win32.ModelSpace.AddCircle(center_pt, 1.0)
                    c.Color = 1
                    return t
                
                com_call(create_marker)
                
            except Exception as e_mark:
                pass
            
            current_dist += 100.0
            
        print("[시스템] 마킹 완료.")
        
        # ---------------------------------------------------------
        # [Step 2] 전체 횡단면도 배치 (Full Placement)
        # ---------------------------------------------------------
        print("\n[시스템] Step 2: 모든 횡단면도 배치를 시작합니다.")
        
        valid_sections = []
        for sec in sections:
            s_str = sec["station"]
            try:
                if "+" in s_str:
                    parts = s_str.split("+")
                    d_val = float(parts[0]) * 1000 + float(parts[1])
                else: d_val = float(s_str)
                sec["_sort_dist"] = d_val
                valid_sections.append(sec)
            except: continue
        
        valid_sections.sort(key=lambda x: x["_sort_dist"])
        
        placed_count = 0
        
        for sec in valid_sections:
            station_str = sec["station"]
            dist = sec["_sort_dist"]

            if dist > total_length: dist = total_length
            
            print(f">> 배치 중: {station_str} ({dist:.1f}m)")
            
            try:
                # 1. 위치 계산
                calc_dist = dist
                if is_reverse:
                    calc_dist = total_length - dist
                
                target_pt_3d, tangent_angle = get_exact_point_and_tangent(alignment_win32, calc_dist)
                
                if is_reverse:
                    tangent_angle += math.pi
                
                # 회전각 (기본) - 직각
                base_rotation = tangent_angle - (math.pi / 2)
                
                # Target Point (Z 보정 포함)
                target_z = 0.0
                if use_ph:
                    found_ph = None
                    if station_str in ph_map:
                        found_ph = ph_map[station_str]
                    else:
                        try:
                            if "+" in station_str:
                                p = station_str.split("+")
                                km = p[0]
                                m_part = float(p[1])
                                if abs(m_part - round(m_part)) < 0.01:
                                    key_candidate = f"{km}+{int(round(m_part)):03d}"
                                else:
                                    key_candidate = f"{km}+{m_part:.2f}"
                                if key_candidate in ph_map:
                                    found_ph = ph_map[key_candidate]
                        except: pass
                    
                    if found_ph is not None:
                         target_z = float(found_ph)

                target_pt = [target_pt_3d[0], target_pt_3d[1], target_z]
                target_pt_var = win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, (float(target_pt[0]), float(target_pt[1]), float(target_pt[2])))
                
                # 2. 객체 유효성 체크
                valid_objs = []
                local_min_y = 99999999.0
                
                for h_code in sec["object_handles"]:
                    try:
                        o = doc_win32.HandleToObject(h_code)
                        valid_objs.append(o)
                        min_b, max_b = com_call(o.GetBoundingBox)
                        if min_b[1] < local_min_y: local_min_y = min_b[1]
                    except: pass
                
                if not valid_objs:
                    print(f"  > [건너뜀] 유효한 CAD 객체를 찾을 수 없습니다 (핸들 만료 등): {station_str}")
                    continue
                    
                # 3. 단순 표기
                if len(valid_objs) <= 5:
                    readable_rot = normalize_angle_readable(base_rotation)
                    def create_simple_text():
                        t = doc_win32.ModelSpace.AddText(station_str, target_pt_var, 1.0)
                        t.Rotation = readable_rot
                        return t
                    com_call(create_simple_text)
                    continue

                # 4. Anchor Point
                org_base = sec["base_point"]
                anchor_y = local_min_y 
                anchor_x = float(org_base[0]) 
                
                if use_ph:
                    for o in valid_objs:
                        try:
                            lay_name = o.Layer.upper()
                            # [사용자 지정 레이어 확인]
                            if USER_PH_LAYER_NAME in lay_name or "PH" in lay_name or "CENTER" in lay_name or "계획고" in lay_name:
                                if "Point" in o.ObjectName:
                                    pos = o.Coordinates
                                    anchor_x = pos[0]
                                    anchor_y = pos[1]
                                    ph_center_found = True
                                    print(f"   [앵커 포함] '{lay_name}' 레이어 객체가 함께 배치됩니다.")
                                    break
                                elif "Circle" in o.ObjectName:
                                    pos = o.Center
                                    anchor_x = pos[0]
                                    anchor_y = pos[1]
                                    ph_center_found = True
                                    print(f"   [앵커 포함] '{lay_name}' 레이어 객체가 함께 배치됩니다.")
                                    break
                        except: pass
                
                anchor_pt = win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, (float(anchor_x), float(anchor_y), 0.0))
                
                # 5. 복사 및 이동/회전
                copied_objs = []
                for o in valid_objs:
                    try:
                        new_obj = com_call(o.Copy)
                        copied_objs.append(new_obj)
                    except: pass
                    
                axis_pt_x = target_pt[0] + math.cos(base_rotation) * 10.0
                axis_pt_y = target_pt[1] + math.sin(base_rotation) * 10.0
                axis_pt_var = win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, (float(axis_pt_x), float(axis_pt_y), target_z))
                
                def transform_object(obj_to_move):
                    # 이동
                    obj_to_move.Move(anchor_pt, target_pt_var)
                    # 2D 회전 (선형 정렬)
                    obj_to_move.Rotate(target_pt_var, base_rotation)
                    # 3D 회전 (세우기)
                    obj_to_move.Rotate3D(target_pt_var, axis_pt_var, math.pi / 2)

                for no in copied_objs:
                    try:
                        com_call(transform_object, no)
                    except Exception as e:
                        print(f"   [변환 오류] {e}")
                        pass
                    
                placed_count += 1
                
            except Exception as e_place:
                continue

        print(f"\n[성공] 총 {placed_count}개의 횡단면도가 배치되었습니다.")
        return True
        
    except Exception as e:
        print(f"\n[오류] 자동 배치 중 문제가 발생했습니다: {e}")
        return False

if __name__ == "__main__":
    auto_placement()
