import math
import array
from pyautocad import Autocad, APoint
import comtypes.client

class CADAligner:
    def __init__(self):
        self.acad = Autocad(create_if_not_exists=True)
        self.doc = self.acad.doc
        self.model = self.doc.ModelSpace
        print(f"Connected to: {self.doc.Name}")

    def get_selection(self, prompt):
        """사용자에게 객체 선택을 요청합니다."""
        print(prompt)
        try:
            # AutoCAD에서 직접 선택하는 기능은 스크립트 특성상 제한적일 수 있으므로
            # 현재 떠있는 도면에서 특정 레이어나 타입으로 가져오는 방식을 권장합니다.
            # 여기서는 편의상 전체 객체 중 Polyline을 찾는 로직 예시를 둡니다.
            pass
        except Exception as e:
            print(f"Selection error: {e}")
        return None

    def get_polyline_points(self, polyline):
        """폴리라인의 정점 좌표들을 추출합니다."""
        coords = polyline.Coordinates
        points = []
        for i in range(0, len(coords), 2):
            points.append((coords[i], coords[i+1]))
        return points

    def get_station_pos_and_angle(self, polyline, target_dist):
        """폴리라인 시작점으로부터 특정 거리(Station)에 있는 좌표와 접선 각도를 계산합니다."""
        # 이 기능은 AutoCAD의 GetPointAtDistance, GetFirstDeriv 등을 활용합니다.
        # COM 객체를 직접 사용하여 정확한 기하 계산을 수행합니다.
        try:
            point = polyline.GetPointAtDistance(target_dist)
            deriv = polyline.GetFirstDeriv(target_dist)
            
            # 접선 벡터로부터 각도 계산 (라디안)
            angle = math.atan2(deriv[1], deriv[0])
            # 횡단면도는 선형에 수직이어야 하므로 90도(pi/2) 회전 필요
            perp_angle = angle + math.pi / 2
            
            return point, perp_angle
        except Exception as e:
            print(f"Calculation error for distance {target_dist}: {e}")
            return None, None

    def extract_sections_from_grids(self):
        """도면 내의 사각형 격자를 찾아 내부 객체와 스테이션 정보를 매칭합니다."""
        sections = []
        # 1. 모든 사각형(LWPolyline 4정점 폐쇄) 추출
        # 2. 각 사각형 내부의 Text(스테이션 번호) 추출
        # 3. 사각형 내부의 모든 Line/Polyline 추출
        print("Extracting cross-sections from grids...")
        
        for obj in self.model:
            if obj.ObjectName == "AcDbPolyline" and obj.Closed and len(obj.Coordinates) == 8:
                # 사각형 경계 구하기
                coords = obj.Coordinates
                min_x = min(coords[0], coords[2], coords[4], coords[6])
                max_x = max(coords[0], coords[2], coords[4], coords[6])
                min_y = min(coords[1], coords[3], coords[5], coords[7])
                max_y = max(coords[1], coords[3], coords[5], coords[7])
                
                # 내부 객체 찾기 (단순 박스 필터)
                station_name = ""
                box_objects = []
                
                # 효율성을 위해 전체 순회 대신 선택 세트 필터링을 쓰는 것이 좋음 (여기서는 로직 위주)
                for inner in self.model:
                    if inner.ObjectID == obj.ObjectID: continue
                    
                    # 객체의 기준점 또는 범위 확인
                    # (단순화를 위해 각 객체의 범위를 체크하는 로직 생략, 실제 구현 시 BoundingBox 사용)
                    pass
                
                # 임시 데이터 구조
                # sections.append({'station': dist, 'objects': box_objects, 'base_point': (x,y)})
        
        return sections

    def align_sections(self, alignment_polyline, sections):
        """수집된 횡단면도들을 선형을 따라 배치합니다."""
        for sec in sections:
            dist = sec['station']
            objs = sec['objects']
            base = sec['base_point']
            
            target_pt, target_angle = self.get_station_pos_and_angle(alignment_polyline, dist)
            
            if target_pt:
                # 1. 객체 그룹 이동 (Base -> Target)
                # 2. 객체 그룹 회전 (Target_Pt 기준 Target_Angle 만큼)
                print(f"Placing station {dist} at {target_pt}")
                pass

if __name__ == "__main__":
    aligner = CADAligner()
    # 1. 사용자가 선형 폴리라인 선택 (수동 지정 또는 레이어 필터)
    # 2. 횡단면도 추출
    # 3. 배치 실행
    print("Alignment script initialized. Ready for execution.")
