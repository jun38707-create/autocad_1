import win32com.client
import os
import json
import math

def analyze_points_and_stations():
    print("박사님 진단: 도면 내 측점 포인트 및 텍스트 매칭 분석을 시작합니다.")
    
    try:
        acad = win32com.client.GetActiveObject("AutoCAD.Application")
        doc = acad.ActiveDocument
        model = doc.ModelSpace
        
        points = []
        texts = []
        
        print("객체 수집 중...")
        for i in range(model.Count):
            obj = model.Item(i)
            if obj.ObjectName == "AcDbPoint":
                points.append(obj)
            elif "Text" in obj.ObjectName:
                texts.append(obj)
        
        print(f"발견된 포인트: {len(points)}개, 텍스트: {len(texts)}개")
        
        matched_results = []
        
        for p in points:
            p_coord = p.Coordinates
            min_dist = float('inf')
            closest_text = None
            
            # 각 포인트에서 가장 가까운 스테이션 텍스트 찾기 (반경 5m 이내)
            for t in texts:
                t_pt = t.InsertionPoint
                dist = math.sqrt((p_coord[0]-t_pt[0])**2 + (p_coord[1]-t_pt[1])**2)
                
                if dist < min_dist and dist < 10.0: # 10m 이내 최적 매칭
                    # 스테이션 형식인 경우만
                    if "+" in t.TextString or (len(t.TextString)>0 and t.TextString[0].isdigit()):
                        min_dist = dist
                        closest_text = t
            
            if closest_text:
                matched_results.append({
                    "station": closest_text.TextString,
                    "point_coord": [p_coord[0], p_coord[1], p_coord[2]],
                    "text_coord": [closest_text.InsertionPoint[0], closest_text.InsertionPoint[1], closest_text.InsertionPoint[2]]
                })
        
        print(f"\n[진단 결과] 총 {len(matched_results)}개의 측점 포인트가 스테이션과 매칭되었습니다.")
        for res in matched_results:
            print(f"- {res['station']}: 좌표 {res['point_coord']}")
            
        # 매칭 데이터를 별도로 저장하여 배치 시 활용 계획
        save_path = os.path.join(os.getcwd(), "측점_포인트_데이터.json")
        with open(save_path, "w", encoding="utf-8") as f:
            json.dump(matched_results, f, ensure_ascii=False, indent=4)
            
        return len(matched_results) > 0

    except Exception as e:
        print(f"진단 중 오류 발생: {e}")
        return False

if __name__ == "__main__":
    analyze_points_and_stations()
