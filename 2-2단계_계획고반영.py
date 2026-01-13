import win32com.client
import pythoncom
import re
import json
import os
import math

def extract_ph_data():
    """
    [고급 인식] 사용자가 선택한 캐드 표(Table) 형태의 텍스트들을 분석하여
    '계획고'와 '측점'의 관계를 추출합니다.
    - [개선] 기하학적 서명(Geometric Signature) 매칭 방식 사용
    - 헤더 쌍의 상대 좌표(Delta X, Delta Y)를 분석하여, 
      표가 여러 개로 쪼개져 있거나 위치가 조금씩 달라도 모든 데이터 쌍을 찾아냅니다.
    - 측점 연속성 보정 (3+000 -> 20 -> 3+020)
    """
    print("\n[시스템] AutoCAD 연결 중...")
    try:
        acad = win32com.client.Dispatch("AutoCAD.Application")
        doc = acad.ActiveDocument
        msp = doc.ModelSpace
        print(f"[연결 성공] 현재 도면: {doc.Name}")
    except Exception as e:
        print(f"[오류] AutoCAD 연결 실패: {e}")
        return

    print("\n[요청] '계획고'와 '측점' 헤더들이 포함되도록 데이터 영역을 넓게 드래그해 주세요.")
    
    try:
        sset = doc.SelectionSets.Add("PH_SELECTION_V4")
    except:
        sset = doc.SelectionSets.Item("PH_SELECTION_V4")
        sset.Delete()
        sset = doc.SelectionSets.Add("PH_SELECTION_V4")

    try:
        sset.SelectOnScreen()
    except Exception as e:
        print(f"[취소] 선택 오류: {e}")
        return

    if sset.Count == 0:
        print("[알림] 선택된 객체가 없습니다.")
        sset.Delete()
        return

    print(f"\n[분석] 총 {sset.Count}개 객체 정밀 분석 시작...")

    raw_texts = []
    for obj in sset:
        try:
            name = obj.ObjectName
            if "Text" in name or "MText" in name:
                txt = obj.TextString.strip()
                if not txt: continue
                # 좌표 및 높이
                ins = obj.InsertionPoint
                x, y = ins[0], ins[1]
                try: h = obj.Height
                except: h = 2.5
                
                raw_texts.append({"text": txt, "x": x, "y": y, "h": h, "obj": obj})
        except: pass
    sset.Delete()
    
    if not raw_texts:
        print("[실패] 텍스트가 없습니다.")
        return

    # 1. 모든 헤더 찾기
    keywords_ph = ["계획고", "P.H", "PH", "F.H", "FH", "DESIGN"]
    keywords_st = ["측점", "STA", "NO", "STATION", "NUMBER"]
    
    headers_ph = []
    headers_st = []
    
    print("\n[헤더 검색]")
    for item in raw_texts:
        t = item['text'].upper().replace(" ", "")
        
        # PH Check
        is_ph = False
        for kw in keywords_ph:
            if kw in t:
                headers_ph.append(item)
                print(f"  - 계획고 Header: '{item['text']}'")
                is_ph = True
                break
        
        if is_ph: continue

        # ST Check
        for kw in keywords_st:
            if kw in t:
                if kw == "NO":
                    if len(t) < 3: continue 
                headers_st.append(item)
                print(f"  - 측점 Header: '{item['text']}'")
                break

    if not headers_ph or not headers_st:
        print(f"[오류] 헤더를 찾지 못했습니다. (계획고:{len(headers_ph)}, 측점:{len(headers_st)})")
        return

    # 2. 기준 Delta 계산 (Geometric Signature)
    # 첫 번째 헤더 쌍을 기준으로 [측점]과 [계획고] 사이의 거리를 측정합니다.
    # 예: 측점 헤더가 (100, 100)이고 계획고 헤더가 (100, 130)이면, dy=+30.
    
    # 가장 가까운 쌍 찾기
    base_st = headers_st[0]
    base_ph = None
    min_dist = 99999999.0
    
    for h in headers_ph:
        d = math.sqrt((base_st['x']-h['x'])**2 + (base_st['y']-h['y'])**2)
        if d < min_dist:
            min_dist = d
            base_ph = h
            
    if not base_ph:
        print("[오류] 적절한 헤더 쌍을 찾을 수 없습니다.")
        return

    delta_x = base_st['x'] - base_ph['x']
    delta_y = base_st['y'] - base_ph['y']
    dist_base = math.sqrt(delta_x**2 + delta_y**2)
    
    print(f"  > 기준 간격(Delta): dX={delta_x:.2f}, dY={delta_y:.2f} (거리={dist_base:.2f})")
    print("    (이 간격과 유사한 배치를 가진 텍스트 쌍을 모두 찾습니다.)")

    # 3. 전체 텍스트에서 쌍 찾기 (Geometric Matching)
    avg_h = sum([x['h'] for x in raw_texts]) / len(raw_texts)
    tolerance = avg_h * 2.0  # 오차 허용 (텍스트 높이의 2배)
    
    ph_candidates = []
    st_candidates = []
    
    # 후보군 분류
    for item in raw_texts:
        if item in headers_ph or item in headers_st: continue
        t = item['text']
        
        # PH 후보: 숫자만 포함 (특수문자 제외)
        if re.search(r"^[-+]?\d*\.?\d+$", t.replace(",", "")):
             # 너무 큰 숫자는 제외? (일단 포함)
             ph_candidates.append(item)
             
        # ST 후보: 숫자, +, No 등 포함
        if re.search(r"[\d+]", t):
             st_candidates.append(item)

    print(f"  > 후보군: PH {len(ph_candidates)}개, ST {len(st_candidates)}개")

    matched_pairs = []
    used_ph_indices = set()
    
    # 매칭 루프
    for i, s in enumerate(st_candidates):
        best_p = None
        min_match_diff = tolerance
        best_p_idx = -1
        
        for j, p in enumerate(ph_candidates):
            if j in used_ph_indices: continue
            
            # 현재 쌍의 Delta
            cur_dx = s['x'] - p['x']
            cur_dy = s['y'] - p['y']
            
            # 기준 Delta와의 차이 확인
            # 벡터 거리 차이 (위치 오차)
            diff = math.sqrt((cur_dx - delta_x)**2 + (cur_dy - delta_y)**2)
            
            if diff < min_match_diff:
                min_match_diff = diff
                best_p = p
                best_p_idx = j
        
        if best_p:
            matched_pairs.append({"st_item": s, "ph_item": best_p})
            used_ph_indices.add(best_p_idx)

    # 4. 정렬 및 연속성 보정
    x_coords = [p['st_item']['x'] for p in matched_pairs]
    y_coords = [p['st_item']['y'] for p in matched_pairs]
    
    if not matched_pairs:
        print("[경고] 매칭된 데이터가 없습니다.")
        return

    x_span = max(x_coords) - min(x_coords)
    y_span = max(y_coords) - min(y_coords)
    
    # 정렬용 리스트
    sorted_pairs = []
    
    if x_span > y_span:
        # 가로로 긴 형태 (Horizontal)
        # 줄바꿈이 있을 수 있으므로 Y값으로 Grouping 후 X정렬
        # Y가 위에서 아래로(desc), X는 왼쪽에서 오른쪽(asc)
        matched_pairs.sort(key=lambda x: x['st_item']['y'], reverse=True)
        
        rows = []
        if matched_pairs:
            curr_row = [matched_pairs[0]]
            for k in range(1, len(matched_pairs)):
                curr = matched_pairs[k]
                prev = matched_pairs[k-1]
                # Y 차이가 크면 새 줄
                if abs(curr['st_item']['y'] - prev['st_item']['y']) > avg_h * 5.0:
                    rows.append(curr_row)
                    curr_row = []
                curr_row.append(curr)
            rows.append(curr_row)
            
        for r in rows:
            r.sort(key=lambda x: x['st_item']['x'])
            sorted_pairs.extend(r)
    else:
        # 세로로 긴 형태 (Vertical)
        # 컬럼 바꿈이 있을 수 있으므로 X값으로 Grouping 후 Y정렬
        # X는 왼쪽에서 오른쪽(asc), Y는 위에서 아래로(desc)
        matched_pairs.sort(key=lambda x: x['st_item']['x'])
        
        cols = []
        if matched_pairs:
            curr_col = [matched_pairs[0]]
            for k in range(1, len(matched_pairs)):
                curr = matched_pairs[k]
                prev = matched_pairs[k-1]
                if abs(curr['st_item']['x'] - prev['st_item']['x']) > avg_h * 10.0:
                    cols.append(curr_col)
                    curr_col = []
                curr_col.append(curr)
            cols.append(curr_col)
            
        for c in cols:
            c.sort(key=lambda x: x['st_item']['y'], reverse=True)
            sorted_pairs.extend(c)

    # 파싱 및 저장
    final_data = []
    current_km = 0
    
    for entry in sorted_pairs:
        st_txt = entry['st_item']['text'].replace(" ", "")
        ph_txt = entry['ph_item']['text'].replace(",", "")
        
        try:
            ph_val = float(re.findall(r"[-+]?\d*\.\d+|\d+", ph_txt)[0])
        except: continue
        
        temp_km = 0
        temp_m = 0
        has_km = False
        
        if "+" in st_txt:
            try:
                parts = st_txt.split("+")
                if len(parts) >= 2:
                    p0 = re.findall(r"\d+", parts[0])
                    p1 = re.findall(r"[\d\.]+", parts[1])
                    if p0: temp_km = int(p0[0])
                    if p1: temp_m = float(p1[0])
                    has_km = True
            except: pass
        else:
            try:
                nums = re.findall(r"[-+]?\d*\.\d+|\d+", st_txt.replace(",",""))
                if nums: temp_m = float(nums[0])
            except: pass
            
        if has_km:
            if temp_km >= current_km:
                current_km = temp_km
        
        final_val = current_km * 1000 + temp_m
        
        km = int(final_val // 1000)
        m = final_val % 1000
        if m == 0: s_str = f"{km}+000"
        elif m == int(m): s_str = f"{km}+{int(m):03d}"
        else: s_str = f"{km}+{m:.2f}"
        
        final_data.append({
            "station": s_str,
            "station_val": final_val,
            "ph": ph_val
        })
        
    print(f"\n[최종 결과] {len(final_data)}쌍 데이터 추출 성공!")
    
    if final_data:
        # 중복 제거 (좌표, 값 기준)
        seen = set()
        unique_list = []
        for x in final_data:
            if x['station_val'] not in seen:
                unique_list.append(x)
                seen.add(x['station_val'])
        
        unique_list.sort(key=lambda x: x['station_val'])
        
        out_path = os.path.join(os.getcwd(), "계획고_데이터.json")
        with open(out_path, "w", encoding='utf-8') as f:
            json.dump(unique_list, f, indent=4, ensure_ascii=False)
        print(f"[저장됨] {out_path}")
        
        print("\n[추출 데이터 미리보기]")
        print("-" * 40)
        print(f"{'Station':<15} | {'PH':<15}")
        print("-" * 40)
        for item in unique_list:
            print(f"{item['station']:<15} | {item['ph']:<15}")
        print("-" * 40)
    else:
        print("[경고] 추출된 데이터가 없습니다.")

if __name__ == "__main__":
    extract_ph_data()
