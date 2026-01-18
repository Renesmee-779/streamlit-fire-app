import streamlit as st
import math

# 設置頁面配置
st.set_page_config(
    page_title="消防安全設備計算系統",
    page_icon="🚨",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ==================== 共用函數 ====================
def check_special_buildings(place, floor_selection, area=0, capacity=0):
    """檢查是否為特殊建築物類型"""
    # 特殊建築物類型列表
    high_rise_buildings = ["16樓以上", "無開口樓層", "16層以上", "無開口樓層"]
    
    # 地下建築物檢查
    if place == "地下建築物":
        return True, "地下建築物", "請委託中央主管機關許可之消防安全設備檢修專業機構辦理。"
    
    # 高層建築物檢查
    if floor_selection in high_rise_buildings:
        return True, "高層建築物", "請委託中央主管機關許可之消防安全設備檢修專業機構辦理。"
    
    # 一定規模以上建築物條件（簡化版）
    large_building_conditions = {
        "電影片映演場所": {"area": 0, "people": 0},
        "戲院": {"area": 0, "people": 0},
        "電影院": {"area": 0, "people": 0},
        "歌廳": {"area": 0, "people": 0},
        "舞廳": {"area": 0, "people": 0},
        "夜總會": {"area": 0, "people": 0},
        "俱樂部": {"area": 0, "people": 0},
        "醫院": {"area": 0, "people": 0},
        "療養院": {"area": 0, "people": 0},
        "觀光旅館": {"area": 0, "people": 0},
        "旅館": {"area": 0, "people": 0},
        "飯店": {"area": 500, "people": 0},
        "餐廳": {"area": 300, "people": 0},
        "咖啡廳": {"area": 300, "people": 0},
        "補習班": {"area": 200, "people": 0},
        "學校": {"area": 200, "people": 0},
        "百貨商場": {"area": 500, "people": 0},
        "超級市場": {"area": 500, "people": 0},
        "健身休閒中心": {"area": 500, "people": 0},
        "遊藝場所": {"area": 500, "people": 0},
        "倉庫": {"area": 500, "people": 30},
        "寄宿舍": {"area": 0, "people": 100},
        "幼兒園": {"area": 0, "people": 30},
        "高度危險工作場所": {"area": 500, "people": 30},
        "中度危險工作場所": {"area": 500, "people": 30},
        "低度危險工作場所": {"area": 500, "people": 30},
    }
    
    if place in large_building_conditions:
        condition = large_building_conditions[place]
        area_condition = condition["area"]
        people_condition = condition["people"]
        
        area_met = area_condition == 0 or area >= area_condition
        people_met = people_condition == 0 or capacity >= people_condition
        
        # 對於倉庫，需要面積和人數都達到要求
        if place == "倉庫":
            if area_met and people_met:
                return True, "一定規模以上建築物", "請委託消防設備師或消防設備士辦理。"
        else:
            if area_met and people_met:
                reason = f"面積{area}平方公尺{'≥' if area_condition > 0 else ''}{area_condition if area_condition > 0 else '無限制'}"
                if people_condition > 0:
                    reason += f"，收容人數{capacity}人≥{people_condition}"
                return True, "一定規模以上建築物", "請委託消防設備師或消防設備士辦理。"
    
    return False, "", ""

# ==================== 標示設備計算系統 ====================
class EmergencyLightingApp:
    def __init__(self):
        # 根據第12條重新分類場所
        self.places = self.load_places_from_excel_data()
        
        # 場所分類映射（根據第12條）
        self.place_category = {
            # 甲类场所
            "電影片映演場所": "甲類", "戲院": "甲類", "電影院": "甲類", "歌廳": "甲類",
            "舞廳": "甲類", "夜總會": "甲類", "俱樂部": "甲類", "理容院": "甲類",
            "觀光理髮": "甲類", "視聽理容": "甲類", "指壓按摩場所": "甲類",
            "錄影節目帶播映場所": "甲類", "MTV": "甲類", "視聽歌唱場所": "甲類",
            "KTV": "甲類", "酒家": "甲類", "酒吧": "甲類", "酒店": "甲類", "酒廊": "甲類",
            "保齡球館": "甲類", "撞球場": "甲類", "集會堂": "甲類",
            "健身休閒中心": "甲類", "室內螢幕式高爾夫練習場": "甲類",
            "遊藝場所": "甲類", "電子遊戲場": "甲類", "資訊休閒場所": "甲類",
            "觀光旅館": "甲類", "飯店": "甲類", "旅館": "甲類", "招待所(限有寢室客房者)": "甲類",
            "商場": "甲類", "市場": "甲類", "百貨商場": "甲類", "超級市場": "甲類",
            "零售市場": "甲類", "展覽場": "甲類", "餐廳": "甲類", "飲食店": "甲類",
            "咖啡廳": "甲類", "茶藝館": "甲類", "醫院": "甲類", "療養院": "甲類",
            "榮譽國民之家": "甲類", "長期照顧服務機構（限機構住宿式、社區式之建築物使用類組非屬H-2之日間照顧、團體家屋及小規模多機能）": "甲類",
            "老人福利機構（限長期照護型、養護型、失智照顧型之長期照顧機構、安養機構）": "甲類",
            "兒童及少年福利機構": "甲類", "護理機構（限一般護理之家、精神護理之家、產後護理機構）": "甲類",
            "身心障礙福利機構（限住宿式服務機構、日間式服務機構）": "甲類",
            "身心障礙者職業訓練機構": "甲類", "啟明、啟智、啟聰等特殊學校": "甲類",
            "三溫暖": "甲類", "公共浴室": "甲類",
            
            # 乙类场所
            "車站": "乙類", "飛機場大廈": "乙類", "候船室": "乙類", 
            "期貨經紀業": "乙類", "證券交易所": "乙類", "金融機構": "乙類",
            "學校": "乙類", "兒童課後照顧服務中心": "乙類", "補習班": "乙類",
            "訓練班(運動訓練班除外)": "乙類", "運動訓練班": "乙類", "K書中心": "乙類", "幼兒園": "乙類", 
            "圖書館": "乙類", "博物館": "乙類", "美術館": "乙類", 
            "陳列館": "乙類", "史蹟資料館": "乙類", "紀念館": "乙類",
            "寺廟": "乙類", "宗祠": "乙類", "教堂": "乙類",
            "存放骨灰(骸)之納骨堂(塔)": "乙類", "辦公室": "乙類", "靶場": "乙類",
            "診所": "乙類", "集合住宅": "乙類", "寄宿舍": "乙類", 
            "體育館": "乙類", "活動中心": "乙類", "室內溜冰場": "乙類", 
            "室內游泳池": "乙類", "電影攝影場": "乙類", "電視播送場": "乙類",
            "倉庫": "乙類", "傢俱展示販售場": "乙類", "精神復健機構": "乙類",
            
            # 丙类场所
            "電信機器室": "丙類", "汽車修護廠": "丙類", "飛機修理廠": "丙類", 
            "飛機庫": "丙類", "室內停車場": "丙類", "建築物附設之室內停車空間": "丙類",
            
            # 丁类场所
            "高度危險工作場所": "丁類", "中度危險工作場所": "丁類", "低度危險工作場所": "丁類",
        }
        
        # 根据第146条第二款的免设面积限制
        self.place_area_limit_146 = {
            # 第十二條第一款第一目至第三目 - 小於100平方公尺
            "電影片映演場所": 100, "戲院": 100, "電影院": 100, "歌廳": 100,
            "舞廳": 100, "夜總會": 100, "俱樂部": 100, "理容院": 100,
            "觀光理髮": 100, "視聽理容": 100, "指壓按摩場所": 100,
            "錄影節目帶播映場所": 100, "MTV": 100, "視聽歌唱場所": 100,
            "KTV": 100, "酒家": 100, "酒吧": 100, "酒店": 100, "酒廊": 100,
            
            # 第十二條第一款第四目、第五目、第七目、第二款第十目 - 小於200平方公尺
            "保齡球館": 200, "撞球場": 200, "集會堂": 200,
            "健身休閒中心": 200, "室內螢幕式高爾夫練習場": 200,
            "遊藝場所": 200, "電子遊戲場": 200, "資訊休閒場所": 200,
            "觀光旅館": 200, "飯店": 200, "旅館": 200, "招待所(限有寢室客房者)": 200,
            "商場": 200, "市場": 200, "百貨商場": 200, "超級市場": 200,
            "零售市場": 200, "展覽場": 200, "餐廳": 200, "飲食店": 200,
            "咖啡廳": 200, "茶藝館": 200, "三溫暖": 200, "公共浴室": 200,
            
            # 第十二條第一款第六目、第二款第一目至第九目、第十一目、第十二目、第三款、第四款 - 小於400平方公尺
            "醫院": 400, "療養院": 400, "榮譽國民之家": 400, 
            "長期照顧服務機構（限機構住宿式、社區式之建築物使用類組非屬H-2之日間照顧、團體家屋及小規模多機能）": 400,
            "老人福利機構（限長期照護型、養護型、失智照顧型之長期照顧機構、安養機構）": 400, 
            "兒童及少年福利機構": 400, 
            "護理機構（限一般護理之家、精神護理之家、產後護理機構）": 400, 
            "身心障礙福利機構（限住宿式服務機構、日間式服務機構）": 400,
            "身心障礙者職業訓練機構": 400, "啟明、啟智、啟聰等特殊學校": 400, "車站": 400, "飛機場大廈": 400,
            "候船室": 400, "期貨經紀業": 400, "證券交易所": 400, "金融機構": 400,
            "學校": 400, "兒童課後照顧服務中心": 400, "補習班": 400,
            "訓練班(運動訓練班除外)": 400, "運動訓練班": 400, "K書中心": 400, "幼兒園": 400, "圖書館": 400,
            "博物館": 400, "美術館": 400, "陳列館": 400, "史蹟資料館": 400,
            "紀念館": 400, "寺廟": 400, "宗祠": 400, "教堂": 400,
            "存放骨灰(骸)之納骨堂(塔)": 400, "辦公室": 400, "靶場": 400,
            "診所": 400, "集合住宅": 400, "寄宿舍": 400, "體育館": 400,
            "活動中心": 400, "室內溜冰場": 400, "室內游泳池": 400,
            "電影攝影場": 400, "電視播送場": 400, "倉庫": 400,
            "傢俱展示販售場": 400, "精神復健機構": 400, "電信機器室": 400,
            "汽車修護廠": 400, "飛機修理廠": 400, "飛機庫": 400,
            "室內停車場": 400, "建築物附設之室內停車空間": 400, "高度危險工作場所": 400,
            "中度危險工作場所": 400, "低度危險工作場所": 400,
        }
        
        # 需要观众席引导灯的场所
        self.audience_guide_lights = ["戲院", "電影院", "歌廳", "集會堂"]
        
        # 標準距離表（根據第146-2條）
        self.std_distances = {
            "出口標示燈": {
                "A級": {"未顯示避難方向符號": 60, "顯示避難方向符號": 40},
                "B級": {"未顯示避難方向符號": 30, "顯示避難方向符號": 20},
                "C級": {"未顯示避難方向符號": 15, "顯示避難方向符號": 15}
            },
            "避難方向指示燈": {
                "A級": 20,
                "B級": 15,
                "C級": 10
            },
            "避難指標": {
                "走廊通道": 7.5,
                "樓梯或坡道": 7.5
            }
        }
        
        # 第146-1條規格要求
        self.specs_146_1 = {
            "出口標示燈": {
                "A級": {"h_min": 0.4, "h_max": None, "luminance": 50},
                "B級": {"h_min": 0.2, "h_max": 0.4, "luminance": 10},
                "C級": {"h_min": 0.1, "h_max": 0.2, "luminance": 1.5}
            },
            "避難方向指示燈": {
                "A級": {"h_min": 0.4, "h_max": None, "luminance": 60},
                "B級": {"h_min": 0.2, "h_max": 0.4, "luminance": 13},
                "C級": {"h_min": 0.1, "h_max": 0.2, "luminance": 5}
            }
        }
        
        # 一定规模以上建筑物条件
        self.large_scale_conditions = self.load_large_scale_conditions()
    
    def load_places_from_excel_data(self):
        """从Excel数据加载场所列表"""
        places = [
            # 甲类场所
            "電影片映演場所", "戲院", "電影院", "歌廳", "舞廳", "夜總會", "俱樂部", 
            "理容院", "觀光理髮", "視聽理容", "指壓按摩場所", "錄影節目帶播映場所", 
            "MTV", "視聽歌唱場所", "KTV", "酒家", "酒吧", "酒店", "酒廊",
            "保齡球館", "撞球場", "集會堂", "健身休閒中心", 
            "室內螢幕式高爾夫練習場", "遊藝場所", "電子遊戲場", "資訊休閒場所",
            "觀光旅館", "飯店", "旅館", "招待所(限有寢室客房者)",
            "商場", "市場", "百貨商場", "超級市場", "零售市場", "展覽場",
            "餐廳", "飲食店", "咖啡廳", "茶藝館",
            "醫院", "療養院", "榮譽國民之家", 
            "長期照顧服務機構（限機構住宿式、社區式之建築物使用類組非屬H-2之日間照顧、團體家屋及小規模多機能）",
            "老人福利機構（限長期照護型、養護型、失智照顧型之長期照顧機構、安養機構）", 
            "兒童及少年福利機構", "護理機構（限一般護理之家、精神護理之家、產後護理機構）", 
            "身心障礙福利機構（限住宿式服務機構、日間式服務機構）", 
            "身心障礙者職業訓練機構", "啟明、啟智、啟聰等特殊學校", "三溫暖", "公共浴室",
            
            # 乙类场所
            "車站", "飛機場大廈", "候船室",
            "期貨經紀業", "證券交易所", "金融機構",
            "學校", "兒童課後照顧服務中心", "補習班", "訓練班(運動訓練班除外)", "運動訓練班", "K書中心", "幼兒園",
            "圖書館", "博物館", "美術館", "陳列館", "史蹟資料館", "紀念館",
            "寺廟", "宗祠", "教堂", "存放骨灰(骸)之納骨堂(塔)",
            "辦公室", "靶場", "診所",
            "集合住宅", "寄宿舍",
            "體育館", "活動中心", "室內溜冰場", "室內游泳池",
            "電影攝影場", "電視播送場", "倉庫", "傢俱展示販售場", "精神復健機構",
            
            # 丙类场所
            "電信機器室", "汽車修護廠", "飛機修理廠", "飛機庫",
            "室內停車場", "建築物附設之室內停車空間",
            
            # 丁类场所
            "高度危險工作場所", "中度危險工作場所", "低度危險工作場所",
            
            # 特殊场所
            "地下建築物",
        ]
        return places
    
    def load_large_scale_conditions(self):
        """加载一定规模以上建筑物条件"""
        conditions = {
            # 场所: (面积条件, 人数条件)
            "電影片映演場所": (0, 0),
            "戲院": (0, 0),
            "電影院": (0, 0),
            "歌廳": (0, 0),
            "舞廳": (0, 0),
            "夜總會": (0, 0),
            "俱樂部": (0, 0),
            "理容院": (0, 0),
            "觀光理髮": (0, 0),
            "視聽理容": (0, 0),
            "指壓按摩場所": (0, 0),
            "錄影節目帶播映場所": (0, 0),
            "MTV": (0, 0),
            "視聽歌唱場所": (0, 0),
            "KTV": (0, 0),
            "酒家": (0, 0),
            "酒吧": (0, 0),
            "PUB": (0, 0),
            "酒店": (0, 0),
            "酒廊": (0, 0),
            "保齡球館": (0, 0),
            "集會堂": (0, 0),
            "三溫暖": (0, 0),
            "觀光旅館": (0, 0),
            "旅館": (0, 0),
            "醫院": (0, 0),
            "療養院": (0, 0),
            "榮譽國民之家": (0, 0),
            "長期照顧服務機構（限機構住宿式、社區式之建築物使用類組非屬H-2之日間照顧、團體家屋及小規模多機能）": (0, 0),
            "老人福利機構（限長期照護型、養護型、失智照顧型之長期照顧機構、安養機構）": (0, 0),
            "護理機構（限一般護理之家、精神護理之家、產後護理機構）": (0, 0),
            "身心障礙福利機構（限住宿式服務機構、日間式服務機構）": (0, 0),
            "身心障礙者職業訓練機構": (0, 0),
            "精神復健機構": (0, 0),
            "捷運車站": (0, 0),
            "鐵路地下化車站": (0, 0),
            "鐵路高架車站（招呼站除外）": (0, 0),
            "高速鐵路車站": (0, 0),
            "觀光工廠": (0, 0),
            "撞球場": (500, 0),
            "健身休閒中心": (500, 0),
            "運動訓練班": (500, 0),
            "遊藝場所": (500, 0),
            "百貨商場": (500, 0),
            "超級市場": (500, 0),
            "圖書館": (500, 0),
            "博物館": (500, 0),
            "供香客住宿等類似場所": (500, 100),
            "學校": (200, 0),
            "餐廳": (300, 0),
            "咖啡廳": (300, 0),
            "補習班": (200, 0),
            "訓練班(運動訓練班除外)": (200, 0),
            "寄宿舍": (0, 100),
            "招待所（限有寢室客房者）": (0, 100),
            "幼兒園": (0, 30),
            "兒童及少年福利機構": (0, 30),
            "托嬰中心": (0, 30),
            "早期療育機構": (0, 30),
            "有收容未滿二歲兒童之安置及教養機構": (0, 30),
            "視障按摩場所": (0, 30),
            "倉庫": (500, 30),
            "高度危險工作場所": (500, 30),
            "中度危險工作場所": (500, 30),
            "低度危險工作場所": (500, 30),
            "車站": (0, 0),
        }
        return conditions
        
    def check_large_scale_building(self, selected_place, area, capacity):
        """检查是否为一定规模以上建筑物"""
        # 首先检查特定场所的条件
        if selected_place == "健身休閒中心" and area >= 500:
            return True
        elif selected_place == "運動訓練班" and area >= 500:
            return True
        elif selected_place == "長期照顧服務機構（限機構住宿式、社區式之建築物使用類組非屬H-2之日間照顧、團體家屋及小規模多機能）":
            return True
        elif selected_place == "老人福利機構（限長期照護型、養護型、失智照顧型之長期照顧機構、安養機構）":
            return True
        elif selected_place == "兒童及少年福利機構" and capacity >= 30:
            return True
        elif selected_place == "護理機構（限一般護理之家、精神護理之家、產後護理機構）":
            return True
        elif selected_place == "身心障礙福利機構（限住宿式服務機構、日間式服務機構）":
            return True
        elif selected_place == "身心障礙者職業訓練機構":
            return True
        elif selected_place == "精神復健機構":
            return True
        elif selected_place in ["寄宿舍", "招待所(限有寢室客房者)"] and capacity >= 100:
            return True
        
        # 然后检查一般条件
        if selected_place in self.large_scale_conditions:
            area_condition, capacity_condition = self.large_scale_conditions[selected_place]
            
            # 检查是否满足面积或人数条件
            area_ok = (area_condition == 0) or (area >= area_condition)
            capacity_ok = (capacity_condition == 0) or (capacity >= capacity_condition)
            
            if area_ok and capacity_ok:
                return True
        
        return False
    
    def get_exemption_distances(self, floor_type):
        """根據樓層類型獲取免設距離（第146條第一款）"""
        # 修改避難方向指示燈免設距離：避難層40公尺，其他樓層30公尺，地下層或無開口樓層不適用
        if floor_type == "避難層(1F)":
            return {"出口標示燈": 20, "避難方向指示燈": 40, "避難指標": 30}
        elif floor_type in ["2~10樓", "11~15樓"]:
            return {"出口標示燈": 10, "避難方向指示燈": 30, "避難指標": 30}
        elif floor_type == "地下層/B1(包含以下)":
            # 地下層：避難方向指示燈不免設
            return {"出口標示燈": 10, "避難方向指示燈": 0, "避難指標": 30}
        else:  # 16樓以上或無開口樓層
            # 無開口樓層：避難方向指示燈不免設
            return {"出口標示燈": 0, "避難方向指示燈": 0, "避難指標": 0}
    
    def check_146_exemption(self, selected_place, area, distance, floor_type, easy_observe, install_location):
        """檢查第146條免設條件"""
        exemption_result = {
            "exit_exempt": False,
            "dir_exempt": False,
            "refuge_exempt": False,
            "reason": ""
        }
        
        # 如果是無開口樓層或16樓以上，出口標示燈和避難指標不適用第146條第一款免設條件
        # 但避難方向指示燈仍需根據距離判斷
        if floor_type in ["無開口樓層", "16樓以上"]:
            exemption_result["reason"] += f"{floor_type}不適用第146條第一款第一項（出口標示燈）及第三項（避難指標）免設條件\n"
            # 但避難方向指示燈仍需判斷
        else:
            # 第一款：自居室任一點易於觀察識別主要出入口
            if easy_observe == "是":
                exemption_distances = self.get_exemption_distances(floor_type)
                
                # 修改为严格小于条件
                if distance < exemption_distances["出口標示燈"]:
                    exemption_result["exit_exempt"] = True
                    exemption_result["reason"] += f"符合第146條第一款第一項：步行距離{distance}m < {exemption_distances['出口標示燈']}m\n"
                else:
                    exemption_result["reason"] += f"不符合第146條第一款第一項：步行距離{distance}m ≥ {exemption_distances['出口標示燈']}m\n"
                
                # 避難方向指示燈免設條件判斷
                if distance < exemption_distances["避難方向指示燈"]:
                    exemption_result["dir_exempt"] = True
                    exemption_result["reason"] += f"符合第146條第一款第二項：步行距離{distance}m < {exemption_distances['避難方向指示燈']}m\n"
                else:
                    exemption_result["reason"] += f"不符合第146條第一款第二項：步行距離{distance}m ≥ {exemption_distances['避難方向指示燈']}m\n"
                
                if distance < exemption_distances["避難指標"]:
                    exemption_result["refuge_exempt"] = True
                    exemption_result["reason"] += f"符合第146條第一款第三項：步行距離{distance}m < {exemption_distances['避難指標']}m\n"
                else:
                    exemption_result["reason"] += f"不符合第146條第一款第三項：步行距離{distance}m ≥ {exemption_distances['避難指標']}m\n"
        
        # 第二款：居室使用且面積符合規定
        # 現在使用 install_location 來判斷是否為居室
        # 注意：修改為只有"居室內部"才適用第二款免設條件
        if install_location == "居室內部":
            area_limit = self.place_area_limit_146.get(selected_place, 400)
            
            # 修改为严格小于条件
            if area < area_limit:
                exemption_result["exit_exempt"] = True
                exemption_result["dir_exempt"] = True
                exemption_result["refuge_exempt"] = True
                exemption_result["reason"] += f"符合第146條第二款：居室面積{area}㎡ < {area_limit}㎡\n"
            else:
                exemption_result["reason"] += f"不符合第146條第二款：居室面積{area}㎡ ≥ {area_limit}㎡\n"
            
            # 集合住宅特殊處理
            if selected_place == "集合住宅":
                exemption_result["exit_exempt"] = True
                exemption_result["dir_exempt"] = True
                exemption_result["refuge_exempt"] = True
                exemption_result["reason"] += "符合第146條第二款第二項：供集合住宅使用之居室\n"
        
        return exemption_result
    
    def get_allowed_grades_for_place(self, selected_place, light_type, install_location):
        """根據場所類型獲取允許的燈具等級"""
        # 檢查是否為限制只能使用A級或B級的場所
        restricted_places = ["飛機場大廈", "候船室", "室內停車場", "建築物附設之室內停車空間"]
        
        # 檢查場所類別是否為甲類
        category = self.place_category.get(selected_place, "")
        is_category_a = (category == "甲類")
        
        # 檢查是否在限制名單中
        is_restricted_place = selected_place in restricted_places
        
        # 對於避難方向指示燈，如果裝設位置是樓梯或坡道，則允許使用C級
        if light_type == "避難方向指示燈" and install_location == "樓梯或坡道":
            # 樓梯或坡道的避難方向指示燈可以使用A、B、C級
            return ["A級", "B級", "C級"]
        
        # 對於出口標示燈及非設於樓梯或坡道之避難方向指示燈
        if is_category_a or is_restricted_place:
            # 只能使用A級或B級
            return ["A級", "B級"]
        else:
            # 可以使用A級、B級、C級
            return ["A級", "B級", "C級"]
    
    def get_recommended_grade(self, selected_place, light_type, distance, install_location, has_direction_symbol=False):
        """根據步行距離推薦最適合的燈具等級"""
        # 獲取允許的等級
        allowed_grades = self.get_allowed_grades_for_place(selected_place, light_type, install_location)
        
        # 根據需求修改邏輯：
        # 1. 如果ABC級都可以設置，選擇C級
        # 2. 如果AB級都可以設置，選擇B級
        # 3. 如果只有A級可以設置，選擇A級
        
        if len(allowed_grades) == 3:  # A、B、C級都可以
            # 檢查C級是否有效
            if light_type == "出口標示燈":
                direction_type = "顯示避難方向符號" if has_direction_symbol else "未顯示避難方向符號"
                c_effective_distance = self.std_distances[light_type]["C級"][direction_type]
                if c_effective_distance > 0:
                    return "C級"
            elif light_type == "避難方向指示燈":
                c_effective_distance = self.std_distances[light_type]["C級"]
                if c_effective_distance > 0:
                    return "C級"
            # 如果C級無效，嘗試B級
            if light_type == "出口標示燈":
                b_effective_distance = self.std_distances[light_type]["B級"][direction_type]
                if b_effective_distance > 0:
                    return "B級"
            elif light_type == "避難方向指示燈":
                b_effective_distance = self.std_distances[light_type]["B級"]
                if b_effective_distance > 0:
                    return "B級"
            # 最後嘗試A級
            return "A級"
            
        elif len(allowed_grades) == 2:  # A、B級可以
            # 對於只能使用A級或B級的場所，不自動選擇，而是讓使用者選擇
            # 這裡返回None，表示需要使用者自行選擇
            return None
            
        elif len(allowed_grades) == 1:  # 只有A級
            return "A級"
        
        return None
    
    def get_effective_distance(self, light_type, grade, has_direction_symbol=False):
        """獲取燈具的有效距離（直接從標準表）"""
        if light_type == "出口標示燈":
            direction_type = "顯示避難方向符號" if has_direction_symbol else "未顯示避難方向符號"
            return self.std_distances[light_type][grade][direction_type]
        elif light_type == "避難方向指示燈":
            return self.std_distances[light_type][grade]
        elif light_type == "避難指標":
            # 避難指標統一為7.5公尺
            return 7.5
        else:
            return 0
    
    def get_light_specs(self, light_type, grade):
        """獲取燈具的詳細規格"""
        if light_type in self.specs_146_1 and grade in self.specs_146_1[light_type]:
            specs = self.specs_146_1[light_type][grade]
            
            if light_type == "出口標示燈":
                light_name = "出口標示燈"
            elif light_type == "避難方向指示燈":
                light_name = "避難方向指示燈"
            else:
                light_name = "避難指標"
                
            # 不再返回標示面縱向尺度和標示面光度
            return {
                "名稱": light_name,
                "等級": grade
            }
        else:
            # 避難指標的規格
            return {
                "名稱": "避難指標",
                "等級": "不適用"
            }
    
    def calculate_required_lights(self, distance, effective_distance):
        """計算需要的燈具數量"""
        if effective_distance <= 0:
            return 0
        
        # 計算需要的燈具數量（向上取整）
        required_count = math.ceil(distance / effective_distance)
        return required_count
    
    def calculate_all_grades_analysis(self, selected_place, light_type, distance, install_location, has_direction_symbol=False):
        """計算所有允許等級的詳細分析"""
        results = {}
        
        # 獲取允許的等級
        allowed_grades = self.get_allowed_grades_for_place(selected_place, light_type, install_location)
        
        for grade in allowed_grades:
            # 獲取有效距離
            effective_distance = self.get_effective_distance(light_type, grade, has_direction_symbol)
            
            # 計算需要的數量（向上取整）
            required_count = self.calculate_required_lights(distance, effective_distance)
            
            # 計算間距
            spacing = distance / required_count if required_count > 0 else 0
            
            # 獲取規格
            specs = self.get_light_specs(light_type, grade)
            
            results[grade] = {
                "grade": grade,
                "effective_distance": effective_distance,
                "specs": specs,
                "required_count": required_count,
                "spacing": spacing,
                "can_set": effective_distance > 0
            }
        
        return results
    
    def calculate_required_setup(self, selected_place, light_type, distance, install_location, has_direction_symbol=False):
        """計算應設標示設備的詳細設置方案"""
        result = {
            "grade": None,
            "effective_distance": 0,
            "specs": None,
            "required_count": 0,
            "spacing": 0,
            "can_set": True,
            "reason": ""
        }
        
        # 獲取允許的等級
        allowed_grades = self.get_allowed_grades_for_place(selected_place, light_type, install_location)
        
        if not allowed_grades:
            result["can_set"] = False
            result["reason"] = f"步行距離{distance}公尺超過{light_type}最大防護距離，需要重新規劃避難路徑"
            return result
        
        # 對於只能使用A級或B級的場所，預設選擇B級（較經濟）
        if len(allowed_grades) == 2 and "B級" in allowed_grades:
            grade = "B級"
        elif allowed_grades:
            grade = allowed_grades[0]
        else:
            result["can_set"] = False
            result["reason"] = f"無法設置符合法規要求的{light_type}"
            return result
        
        # 獲取有效距離
        effective_distance = self.get_effective_distance(light_type, grade, has_direction_symbol)
        
        # 獲取規格
        specs = self.get_light_specs(light_type, grade)
        
        # 計算需要的數量（向上取整）
        required_count = self.calculate_required_lights(distance, effective_distance)
        
        # 計算間距
        spacing = distance / required_count if required_count > 0 else 0
        
        result.update({
            "grade": grade,
            "effective_distance": effective_distance,
            "specs": specs,
            "required_count": required_count,
            "spacing": spacing,
            "can_set": True
        })
        
        return result

def run_sign_system():
    """執行標示設備計算系統"""
    st.title("🚨 標示設備計算系統")
    st.markdown("---")
    
    # 創建應用實例
    app = EmergencyLightingApp()
    
    # 創建兩列佈局
    col1, col2 = st.columns([1, 1])
    
    with col1:
        st.subheader("📋 基本資料輸入")
        
        # 場所選擇
        selected_place = st.selectbox(
            "選擇場所:",
            options=app.places,
            index=0,
            help="請選擇場所類型"
        )
        
        # 顯示場所資訊
        if selected_place:
            category = app.place_category.get(selected_place, "未知類別")
            area_limit = app.place_area_limit_146.get(selected_place, 400)
            
            st.info(f"**場所類別**: {category}")
            st.info(f"**第146條免設面積限制**: 小於 {area_limit} 平方公尺")
            
            if selected_place in app.audience_guide_lights:
                st.warning("⚠️ 需要設置觀眾席引導燈")
        
        # 場所面積
        area = st.number_input(
            "場所面積(平方公尺):",
            min_value=0.0,
            value=0.0,
            step=1.0,
            help="請輸入場所面積"
        )
        
        # 檢查是否為一定規模以上建築物，如果是則強制要求輸入收容人數
        is_large_scale = app.check_large_scale_building(selected_place, area, 0)
        if is_large_scale:
            st.warning("⚠️ 此場所為一定規模以上建築物，請輸入收容人數")
        
        # 收容人數
        capacity = st.number_input(
            "收容人數(含員工):",
            min_value=0,
            value=0,
            step=1,
            help="請輸入收容人數",
            disabled=False
        )
        
        # 樓層類型
        floor_type = st.selectbox(
            "樓層類型:",
            options=["避難層(1F)", "2~10樓", "11~15樓", "16樓以上", "地下層/B1(包含以下)", "無開口樓層"],
            index=0,
            help="請選擇樓層類型"
        )
        
    with col2:
        st.subheader("📏 避難路徑設定")
        
        # 欲測試位置距離主要出入口之步行距離
        distance = st.number_input(
            "欲測試位置距離主要出入口之步行距離(公尺):",
            min_value=0.0,
            value=0.0,
            step=0.1,
            help="請輸入步行距離"
        )
        
        # 出口標示燈類型
        exit_type = st.selectbox(
            "出口標示燈類型:",
            options=["未顯示避難方向符號", "顯示避難方向符號"],
            index=0,
            help="請選擇出口標示燈類型"
        )
        
        # 居室观察识别选项
        easy_observe = st.radio(
            "是否自居室任一點易於觀察識別主要出入口:",
            options=["是", "否"],
            index=0,
            horizontal=True
        )
        
        # 裝設位置選項 - 修改為更明確的選項
        install_location = st.radio(
            "標示設備主要裝設區域:",
            options=["居室內部", "走廊、通道", "樓梯或坡道"],
            index=0,
            horizontal=True,
            help="選擇標示設備主要設置的區域"
        )
    
    st.markdown("---")
    
    # 按鈕區域
    col_btn1, col_btn2, col_btn3 = st.columns([1, 1, 1])
    
    with col_btn1:
        calculate_btn = st.button("🔢 開始計算", type="primary", use_container_width=True)
    
    with col_btn2:
        clear_btn = st.button("🔄 清除資料", use_container_width=True)
    
    st.markdown("---")
    
    # 計算結果顯示區域
    if calculate_btn:
        try:
            # 檢查是否為一定規模以上建築物，如果是且未輸入收容人數則顯示錯誤
            if is_large_scale and capacity == 0:
                st.error("⚠️ 此場所為一定規模以上建築物，請輸入收容人數後再進行計算")
                return
            
            # 檢查特殊建築物
            is_special, special_type, special_message = check_special_buildings(
                selected_place, floor_type, area, capacity
            )
            
            if is_special:
                st.error(f"⚠️ {special_type}")
                st.warning(special_message)
                return
            
            # 如果是16樓以上高層建築物或無開口樓層，直接顯示委託訊息
            if floor_type in ["16樓以上", "無開口樓層"]:
                if floor_type == "16樓以上":
                    st.error("⚠️ 高層建築物")
                elif floor_type == "無開口樓層":
                    st.error("⚠️ 無開口樓層")
                
                st.warning("請委託中央主管機關許可之消防安全設備檢修專業機構辦理。")
                return
            
            # 檢查是否為一定規模以上建築物
            is_large_scale = app.check_large_scale_building(selected_place, area, capacity)
            
            if is_large_scale:
                st.error("⚠️ 一定規模以上建築物")
                st.warning("請委託消防設備師或消防設備士辦理。")
                return
            
            # 顯示基本資料
            st.subheader("📊 基本資料")
            col_info1, col_info2, col_info3 = st.columns(3)
            
            with col_info1:
                st.metric("場所", selected_place)
                st.metric("類別", app.place_category.get(selected_place, "未知類別"))
            
            with col_info2:
                st.metric("場所面積", f"{area} ㎡")
                st.metric("收容人數", f"{capacity} 人")
            
            with col_info3:
                st.metric("樓層類型", floor_type)
                st.metric("步行距離", f"{distance} m")
            
            st.markdown("---")
            
            # 檢查第146條免設條件
            st.subheader("📝 第146條免設條件檢查")
            
            # 將顯示的區域類型轉換為檢查用的安裝位置類型
            check_install_location = "居室內部" if install_location == "居室內部" else "走廊、通道"
            
            exemption_result = app.check_146_exemption(selected_place, area, distance, floor_type, easy_observe, check_install_location)
            
            # 顯示免設條件檢查結果
            st.text(exemption_result["reason"])
            
            # 判斷是否需要設置各種設備
            # 根據新規定：走廊、通道以及樓梯坡道的出入口及防火門上方也要設置出口標示燈
            # 所以所有區域只要不符合免設條件，都需要出口標示燈
            need_exit_light = not exemption_result["exit_exempt"]
            need_dir_light = not exemption_result["dir_exempt"]
            need_refuge_sign = not exemption_result["refuge_exempt"]
            
            # 避難方向指示燈的設置條件 - 根據裝設位置調整
            if install_location == "居室內部":
                # 居室不設置避難方向指示燈
                need_dir_light = False
            elif install_location in ["走廊、通道", "樓梯或坡道"]:
                # 走廊、通道及樓梯坡道需要設置避難方向指示燈（除非符合免設條件）
                # 這裡已經根據免設條件判斷過了
                pass
            
            # 避難指標的設置條件
            if install_location == "居室內部":
                # 居室不設置避難指標
                need_refuge_sign = False
            
            if not need_exit_light and not need_dir_light and not need_refuge_sign:
                st.success("✅ 符合第146條免設條件，可免設標示設備")
                return
            
            st.error("❌ 不符合第146條免設條件，應設標示設備")
            
            # 計算詳細方案
            has_direction_symbol = (exit_type == "顯示避難方向符號")
            
            # 計算出口標示燈的所有允許等級分析
            exit_all_grades = app.calculate_all_grades_analysis(selected_place, "出口標示燈", distance, install_location, has_direction_symbol) if need_exit_light else {}
            
            # 計算避難方向指示燈的所有允許等級分析
            dir_all_grades = app.calculate_all_grades_analysis(selected_place, "避難方向指示燈", distance, install_location) if need_dir_light else {}
            
            # 計算避難指標
            refuge_count = 0
            refuge_spacing = 0
            if need_refuge_sign and install_location in ["走廊、通道", "樓梯或坡道"]:
                effective_distance = app.get_effective_distance("避難指標", "不適用")
                refuge_count = app.calculate_required_lights(distance, effective_distance)
                refuge_spacing = distance / refuge_count if refuge_count > 0 else 0
            
            # 獲取推薦設置方案
            exit_recommended = app.calculate_required_setup(selected_place, "出口標示燈", distance, install_location, has_direction_symbol) if need_exit_light else {"can_set": False}
            dir_recommended = app.calculate_required_setup(selected_place, "避難方向指示燈", distance, install_location) if need_dir_light else {"can_set": False}
            
            st.markdown("---")
            st.subheader("🔧 應設標示設備詳細計算")
            
            # 顯示步行距離分析
            st.markdown("#### 【步行距離分析】")
            st.info(f"步行距離: **{distance}** 公尺")
            
            # 出口標示燈詳細分析
            if need_exit_light:
                st.markdown("#### 【出口標示燈】")
                
                # 根據裝設位置顯示不同的設置說明
                if install_location == "居室內部":
                    st.info("**設置位置**: 設置於通往走廊或通道的出入口上方")
                elif install_location == "走廊、通道":
                    st.info("**設置位置**: 設置於走廊或通道的出入口及防火門上方")
                elif install_location == "樓梯或坡道":
                    st.info("**設置位置**: 設置於樓梯或坡道的出入口上方")
                
                if exit_all_grades:
                    # 檢查是否只能使用A級或B級
                    allowed_grades = list(exit_all_grades.keys())
                    
                    if len(allowed_grades) == 2 and "A級" in allowed_grades and "B級" in allowed_grades:
                        st.info("⚠️ **注意：出口標示燈只能使用A級或B級，請根據需求選擇一種設置**")
                        
                        # 分別顯示A級和B級的計算結果，使用展開面板區分
                        for grade in ["A級", "B級"]:
                            if grade in exit_all_grades:
                                grade_data = exit_all_grades[grade]
                                if grade_data["can_set"]:
                                    with st.expander(f"{grade}出口標示燈設置方案", expanded=True):
                                        st.markdown(f"##### {grade}出口標示燈詳細設置")
                                        col1, col2 = st.columns([1, 2])
                                        with col1:
                                            st.metric("設置等級", grade)
                                            st.metric("有效距離", f"{grade_data['effective_distance']:.1f} m")
                                            st.metric("需要數量", f"{grade_data['required_count']} 個")
                                        with col2:
                                            # 根據裝設位置顯示不同的設置說明
                                            if install_location == "居室內部":
                                                st.write("**設置要求**: 設置於通往走廊或通道的出入口上方")
                                            elif install_location == "走廊、通道":
                                                st.write("**設置要求**: 設置於走廊或通道的出入口及防火門上方")
                                            elif install_location == "樓梯或坡道":
                                                st.write("**設置要求**: 設置於樓梯或坡道的出入口上方")
                                            
                                            if grade_data['required_count'] > 0:
                                                st.write(f"**計算方式**: {distance}m ÷ {grade_data['effective_distance']:.1f}m = {distance/grade_data['effective_distance']:.3f} → 無條件進位為 {grade_data['required_count']} 個")
                                                st.write(f"**燈具間距**: 燈具與燈具之間的距離在 {grade_data['effective_distance']:.1f} 公尺以下")
                else:
                    # 顯示所有允許等級的結果，每個等級用展開面板區分
                    for grade, grade_data in exit_all_grades.items():
                        if grade_data["can_set"]:
                            with st.expander(f"{grade}出口標示燈設置方案", expanded=True):
                                st.markdown(f"##### {grade}出口標示燈詳細設置")
                                col_exit1, col_exit2 = st.columns([1, 2])
                                with col_exit1:
                                    st.metric("設置等級", grade)
                                    st.metric("有效距離", f"{grade_data['effective_distance']:.1f} m")
                                    st.metric("需要數量", f"{grade_data['required_count']} 個")
                                with col_exit2:
                                    # 根據裝設位置顯示不同的設置說明
                                    if install_location == "居室內部":
                                        st.write("**設置要求**: 設置於通往走廊或通道的出入口上方")
                                    elif install_location == "走廊、通道":
                                        st.write("**設置要求**: 設置於走廊或通道的出入口及防火門上方")
                                    elif install_location == "樓梯或坡道":
                                        st.write("**設置要求**: 設置於樓梯或坡道的出入口上方")
                                    
                                    if grade_data['required_count'] > 0:
                                        st.write(f"**計算方式**: {distance}m ÷ {grade_data['effective_distance']:.1f}m = {distance/grade_data['effective_distance']:.3f} → 無條件進位為 {grade_data['required_count']} 個")
                                        st.write(f"**燈具間距**: 燈具與燈具之間的距離在 {grade_data['effective_distance']:.1f} 公尺以下")
                        else:
                            st.warning(f"無法設置{grade}級出口標示燈（有效距離為0）")
                if not exit_all_grades:
                    st.error("無法設置符合法規要求的出口標示燈")
            
            # 避難方向指示燈詳細分析
            if need_dir_light:
                st.markdown("#### 【避難方向指示燈】")
                
                # 根據裝設位置顯示設置說明
                if install_location == "走廊、通道":
                    st.info("**設置位置**: 設置於走廊或通道的其他部分，引導避難方向")
                elif install_location == "樓梯或坡道":
                    st.info("**設置位置**: 設置於樓梯或坡道，引導避難方向")
                
                if dir_all_grades:
                    # 檢查是否只能使用A級或B級
                    allowed_grades = list(dir_all_grades.keys())
                    
                    # 對於非設於樓梯或坡道之避難方向指示燈
                    if install_location != "樓梯或坡道" and len(allowed_grades) == 2 and "A級" in allowed_grades and "B級" in allowed_grades:
                        st.info("⚠️ **注意：非設於樓梯或坡道之避難方向指示燈只能使用A級或B級，請根據需求選擇一種設置**")
                        
                        # 分別顯示A級和B級的計算結果，使用展開面板區分
                        for grade in ["A級", "B級"]:
                            if grade in dir_all_grades:
                                grade_data = dir_all_grades[grade]
                                if grade_data["can_set"]:
                                    with st.expander(f"{grade}避難方向指示燈設置方案", expanded=True):
                                        st.markdown(f"##### {grade}避難方向指示燈詳細設置")
                                        col1, col2 = st.columns([1, 2])
                                        with col1:
                                            st.metric("設置等級", grade)
                                            st.metric("有效距離", f"{grade_data['effective_distance']:.1f} m")
                                            st.metric("需要數量", f"{grade_data['required_count']} 個")
                                        with col2:
                                            st.write(f"**計算方式**: {distance}m ÷ {grade_data['effective_distance']:.1f}m = {distance/grade_data['effective_distance']:.3f} → 無條件進位為 {grade_data['required_count']} 個")
                                            st.write(f"**燈具間距**: 燈具與燈具之間的距離在 {grade_data['effective_distance']:.1f} 公尺以下")
                                            st.write(f"**設置原則**: 最少要設置{grade} {grade_data['required_count']}個，優先設於轉彎處。")
                                            if install_location == "樓梯或坡道":
                                                st.warning("※ 裝設於樓梯或坡道者，在樓梯級面或坡道表面之照度，應在1勒克司(lx)以上")
                                                st.warning("※ 需確保燈具照度：流明度/平方公尺 ≥ 1 (lm/m²)")
                            else:
                                st.warning(f"無法設置{grade}級避難方向指示燈")
                    # 對於設於樓梯或坡道之避難方向指示燈，將A級和B級分開顯示
                    elif install_location == "樓梯或坡道":
                        # 分別顯示A級、B級和C級，每個等級用展開面板區分
                        for grade in ["A級", "B級", "C級"]:
                            if grade in dir_all_grades:
                                grade_data = dir_all_grades[grade]
                                if grade_data["can_set"]:
                                    with st.expander(f"{grade}避難方向指示燈設置方案", expanded=True):
                                        st.markdown(f"##### {grade}避難方向指示燈詳細設置")
                                        col1, col2 = st.columns([1, 2])
                                        with col1:
                                            st.metric("設置等級", grade)
                                            st.metric("有效距離", f"{grade_data['effective_distance']:.1f} m")
                                            st.metric("需要數量", f"{grade_data['required_count']} 個")
                                        with col2:
                                            st.write(f"**計算方式**: {distance}m ÷ {grade_data['effective_distance']:.1f}m = {distance/grade_data['effective_distance']:.3f} → 無條件進位為 {grade_data['required_count']} 個")
                                            st.write(f"**燈具間距**: 燈具與燈具之間的距離在 {grade_data['effective_distance']:.1f} 公尺以下")
                                            st.write(f"**設置原則**: 最少要設置{grade} {grade_data['required_count']}個，優先設於轉彎處。")
                                            st.warning("※ 裝設於樓梯或坡道者，在樓梯級面或坡道表面之照度，應在1勒克司(lx)以上")
                                            st.warning("※ 需確保燈具照度：流明度/平方公尺 ≥ 1 (lm/m²)")
                                else:
                                    st.warning(f"無法設置{grade}級避難方向指示燈")
                    else:
                        # 顯示所有允許等級的結果，每個等級用展開面板區分
                        for grade, grade_data in dir_all_grades.items():
                            if grade_data["can_set"]:
                                with st.expander(f"{grade}避難方向指示燈設置方案", expanded=True):
                                    st.markdown(f"##### {grade}避難方向指示燈詳細設置")
                                    col_dir1, col_dir2 = st.columns([1, 2])
                                    with col_dir1:
                                        st.metric("設置等級", grade)
                                        st.metric("有效距離", f"{grade_data['effective_distance']:.1f} m")
                                        st.metric("需要數量", f"{grade_data['required_count']} 個")
                                    with col_dir2:
                                        st.write(f"**計算方式**: {distance}m ÷ {grade_data['effective_distance']:.1f}m = {distance/grade_data['effective_distance']:.3f} → 無條件進位為 {grade_data['required_count']} 個")
                                        st.write(f"**燈具間距**: 燈具與燈具之間的距離在 {grade_data['effective_distance']:.1f} 公尺以下")
                                        st.write(f"**設置原則**: 最少要設置{grade} {grade_data['required_count']}個，優先設於轉彎處。")
                                        
                                        # 如果裝設位置為樓梯或坡道，則需額外註明照度要求
                                        if install_location == "樓梯或坡道":
                                            st.warning("※ 裝設於樓梯或坡道者，在樓梯級面或坡道表面之照度，應在1勒克司(lx)以上")
                                            st.warning("※ 需確保燈具照度：流明度/平方公尺 ≥ 1 (lm/m²)")
                            else:
                                st.warning(f"無法設置{grade}級避難方向指示燈（有效距離為0）")
                else:
                    st.error("無法設置符合法規要求的避難方向指示燈")
            
            # 避難指標（根據第146條第三項）
            if need_refuge_sign:
                # 只有在不需要避難方向指示燈時才顯示避難指標
                if not need_dir_light:
                    st.markdown("#### 【避難指標】")
                    if install_location in ["走廊、通道", "樓梯或坡道"]:
                        col_ref1, col_ref2 = st.columns([1, 2])
                        with col_ref1:
                            st.metric("設置位置", install_location)
                            st.metric("需要數量", f"{refuge_count} 個")
                        with col_ref2:
                            st.write("**設置要求**: 每7.5公尺步行距離設置一個")
                            st.write(f"**計算方式**: {distance}m ÷ 7.5m = {distance/7.5:.3f} → 無條件進位為 {refuge_count} 個")
                            st.write("**燈具間距**: 燈具與燈具之間的距離在7.5公尺以下")
                            
                        # 添加要求的文字
                        with st.expander("避難指標設置規定"):
                            st.write("""
                            一、設於出入口時，裝設高度距樓地板面一點五公尺以下。
                            二、設於走廊或通道時，自走廊或通道任一點至指標之步行距離在七點五公尺以下。且優先設於走廊或通道之轉彎處。
                            三、周圍不得設有影響視線之裝潢及廣告招牌。
                            四、設於易見且採光良好處。
                            """)
                    else:
                        st.write("**設置要求**:")
                        st.write("  • 設置於樓梯或坡道處")
                        st.write("  • 應標示避難方向及樓層數字")
                        st.write("  • 每層樓梯或坡道至少設置一個")
                else:
                    # 當需要設置避難方向指示燈時，不顯示避難指標
                    pass
            
            # 觀眾席引導燈檢查
            if selected_place in app.audience_guide_lights:
                st.markdown("#### 【觀眾席引導燈】")
                st.warning("需要設置觀眾席引導燈")
                st.write("  • 設置於觀眾席通道")
                st.write("  • 引導觀眾前往避難出口")
                st.write("  • 光度應符合第146-1條規定")
            
            st.markdown("---")
            st.subheader("📋 總結建議")
            
            # 判斷是否有推薦方案
            has_recommendation = False
            if need_exit_light and exit_recommended.get("can_set", False):
                has_recommendation = True
            if need_dir_light and dir_recommended.get("can_set", False):
                has_recommendation = True
            
            if has_recommendation:
                st.success("✅ 可以設置符合法規要求的標示設備")
                
                col_sum1, col_sum2 = st.columns(2)
                with col_sum1:
                    if need_exit_light and exit_recommended.get("can_set", False):
                        # 檢查是否只能使用A級或B級
                        allowed_grades = app.get_allowed_grades_for_place(selected_place, "出口標示燈", install_location)
                        if len(allowed_grades) == 2 and "A級" in allowed_grades and "B級" in allowed_grades:
                            st.info("✅ 出口標示燈: A級或B級任選一種設置")
                        else:
                            st.info(f"✅ 出口標示燈: {exit_recommended.get('grade', 'N/A')}")
                    
                    if need_dir_light and dir_recommended.get("can_set", False):
                        # 檢查是否只能使用A級或B級
                        allowed_grades = app.get_allowed_grades_for_place(selected_place, "避難方向指示燈", install_location)
                        if install_location != "樓梯或坡道" and len(allowed_grades) == 2 and "A級" in allowed_grades and "B級" in allowed_grades:
                            st.info("✅ 避難方向指示燈: A級或B級任選一種設置")
                        else:
                            st.info(f"✅ 避難方向指示燈: {dir_recommended.get('grade', 'N/A')}，需要 {dir_recommended.get('required_count', 0)} 盞")
                    
                    # 只有在不需要避難方向指示燈時才顯示避難指標
                    if need_refuge_sign and install_location in ["走廊、通道", "樓梯或坡道"] and not need_dir_light:
                        st.info(f"✅ 避難指標: 需要 {refuge_count} 個")
                
                with col_sum2:
                    # 檢查是否只能使用A級或B級的場所，給出特別建議
                    exit_allowed_grades = app.get_allowed_grades_for_place(selected_place, "出口標示燈", install_location)
                    dir_allowed_grades = app.get_allowed_grades_for_place(selected_place, "避難方向指示燈", install_location)
                    
                    if need_exit_light and len(exit_allowed_grades) == 2 and "A級" in exit_allowed_grades and "B級" in exit_allowed_grades:
                        st.write("✅ 出口標示燈建議: A級或B級任選一種設置，A級亮度較高適用較大空間，B級較經濟")
                    
                    if need_dir_light and install_location != "樓梯或坡道" and len(dir_allowed_grades) == 2 and "A級" in dir_allowed_grades and "B級" in dir_allowed_grades:
                        st.write("✅ 避難方向指示燈建議: A級或B級任選一種設置，A級亮度較高適用較大空間，B級較經濟")
                    
                    st.write("✅ 請依據上述規格採購燈具")
                    st.write("✅ 安裝時請確認燈具規格符合第146-1條要求")
                    st.write("✅ 設置位置應確保無障礙物遮擋視線")
                    
                    # 如果裝設位置為樓梯或坡道，則需額外註明照度要求
                    if install_location == "樓梯或坡道" and need_dir_light:
                        st.write("✅ 避難方向指示燈裝設於樓梯或坡道者，需確保在樓梯級面或坡道表面之照度達1勒克司(lx)以上")
                        st.write("✅ 需確保燈具照度：流明度/平方公尺 ≥ 1 (lm/m²)")
            else:
                if (not need_exit_light and not need_dir_light) or install_location == "居室內部":
                    st.warning("✅ 部分設備符合免設條件")
                else:
                    st.error("❌ 無法設置符合法規要求的標示設備")
                    st.write("❌ 建議重新規劃避難路徑，縮短步行距離")
                    st.write("❌ 或考慮增設緊急出口")
            
            # 添加設置注意事項
            st.markdown("---")
            st.subheader("📌 設置注意事項")
            
            # 出口標示燈設置位置注意事項 - 根據新規定修改
            if need_exit_light:
                with st.expander("出口標示燈設置位置"):
                    if install_location == "居室內部":
                        st.write("設於下列出入口上方或其緊鄰之有效引導避難處:")
                        st.write("一、通往戶外之出入口；設有排煙室者，為該室之出入口。")
                        st.write("二、通往直通樓梯之出入口；設有排煙室者，為該室之出入口。")
                        st.write("三、通往前二款出入口，由室內往走廊或通道之出入口。")
                        st.write("四、通往第一款及第二款出入口，走廊或通道上所設跨防火區劃之防火門。")
                    elif install_location == "走廊、通道":
                        st.write("設於下列出入口上方或其緊鄰之有效引導避難處:")
                        st.write("一、通往戶外之出入口；設有排煙室者，為該室之出入口。")
                        st.write("二、通往直通樓梯之出入口；設有排煙室者，為該室之出入口。")
                        st.write("三、通往第一款及第二款出入口，由走廊或通道通往其他區域之出入口。")
                        st.write("四、走廊或通道上所設跨防火區劃之防火門。")
                        st.write("※ 走廊、通道也要設置出口標示燈，設置於出入口及防火門上方")
                    elif install_location == "樓梯或坡道":
                        st.write("設於下列出入口上方或其緊鄰之有效引導避難處:")
                        st.write("一、通往戶外之出入口；設有排煙室者，為該室之出入口。")
                        st.write("二、通往其他樓層之出入口。")
                        st.write("三、樓梯或坡道之起點與終點。")
                        st.write("※ 樓梯或坡道也要設置出口標示燈，設置於出入口上方")
            
            # 避難方向指示燈設置位置注意事項
            if need_dir_light:
                with st.expander("避難方向指示燈設置位置"):
                    st.write("一、設於走廊、通道及樓梯坡道等避難路徑上。")
                    st.write("二、優先設於轉彎處。")
                    st.write("三、設於出口標示燈之有效範圍內。")
                    st.write("四、設於前二款規定者外，把走廊或通道各部分包含在避難方向指示燈有效範圍內，必要之地點。")
                    st.write("五、標準距離：A級20公尺，B級15公尺，C級10公尺。")
            
        except ValueError as e:
            st.error("請輸入有效的數值")
        except Exception as e:
            st.error(f"計算過程中發生錯誤: {str(e)}")
    
    # 清除按鈕功能
    if clear_btn:
        st.rerun()

# ==================== 滅火器設置計算系統 ====================
class FireExtinguisherCalculator:
    def __init__(self):
        # 解析場所分類數據
        self.place_categories = {}
        self.parse_place_categories()
        
        # 解析滅火器設置規則
        self.rules = {}
        self.parse_rules()
        
        # 解析一定規模以上建築物條件
        self.large_building_conditions = {}
        self.parse_large_building_conditions()
        
        # 滅火器類型對應（移除水霧、泡沫、二氧化碳、惰性氣體）
        self.extinguisher_types = {
            "甲": "水、強化液、ABC乾粉",
            "乙": {
                "default": "水、強化液、ABC乾粉",
                "乙1": "水、強化液、ABC乾粉",  # 移除泡沫
                "乙2-12": "水、強化液、ABC乾粉"
            },
            "丙": {
                "丙1": "ABC乾粉",  # 移除二氧化碳、惰性氣體
                "丙2": "ABC乾粉",  # 移除泡沫
                "丙3": "ABC乾粉"   # 移除水霧、泡沫、二氧化碳、惰性氣體
            },
            "丁": "強化液、ABC乾粉",
            "戊": "水、強化液、ABC乾粉"
        }
        
        # 乾粉滅火器效能值對照表（新增9.8公斤）
        self.extinguisher_capacity = {
            "3.3公斤": {
                "name": "5型",
                "capacity": {
                    "無": 1,
                    "廚房/鍋爐房": 4,
                    "電氣設備使用之處所": 5
                }
            },
            "5.6公斤": {
                "name": "10型",
                "capacity": {
                    "無": 3,
                    "廚房/鍋爐房": 10,
                    "電氣設備使用之處所": 10
                }
            },
            "9.8公斤": {
                "name": "20型",
                "capacity": {
                    "無": 5,
                    "廚房/鍋爐房": 16,
                    "電氣設備使用之處所": 5  # C類火災，使用A類效能值
                }
            }
        }
    
    def parse_place_categories(self):
        # 從第12條檔案讀取場所分類，保持原始排序
        self.place_categories = {
            "甲": [],
            "乙": [],
            "丙": [],
            "丁": [],
            "戊": []
        }
        
        # 按照第12條檔案的順序添加場所
        self.place_order = [
            "電影片映演場所", "戲院", "電影院", "歌廳", "舞廳", "夜總會", "俱樂部", "理容院", 
            "觀光理髮", "視聽理容", "指壓按摩場所", "錄影節目帶播映場所", "MTV", "視聽歌唱場所", 
            "KTV", "酒家", "酒吧", "酒店", "酒廊", "保齡球館", "撞球場", "集會堂", 
            "健身休閒中心", "室內螢幕式高爾夫練習場", 
            "遊藝場所", "電子遊戲場", "資訊休閒場所", "觀光旅館", "飯店(非住宿)", "旅館", "招待所（限有寢室客房者）", 
            "商場", "市場", "百貨商場", "超級市場", "零售市場", "展覽場", "餐廳", "飲食店", "咖啡廳", 
            "茶藝館", "醫院", "療養院", "榮譽國民之家", 
            "長期照顧服務機構（限機構住宿式、社區式之建築物使用類組非屬H-2之日間照顧、團體家屋及小規模多機能）", 
            "老人福利機構（限長期照護型、養護型、失智照顧型之長期照顧機構、安養機構）", 
            "兒童及少年福利機構（限托嬰中心、早期療育機構、有收容未滿二歲兒童之安置及教養機構）", 
            "護理機構（限一般護理之家、精神護理之家、產後護理機構）", 
            "身心障礙福利機構（限供住宿養護、日間服務）",  # 修改：拆分為兩個
            "身心障礙福利機構（限供臨時及短期照顧者）",  # 新增
            "身心障礙者職業訓練機構",  # 修改：移除"(限提供住宿或使用特殊機具者)"
            "啟明、啟智、啟聰等特殊學校", "三溫暖", "公共浴室",
            # 乙類
            "車站", "飛機場大廈", "候船室", "期貨經紀業", "證券交易所", "金融機構", "學校",  # 修改：學校教室改為學校
            "兒童課後照顧服務中心", "補習班", "訓練班(運動訓練班除外)", "運動訓練班", "K書中心",  # 修改：拆分訓練班
            "甲六以外之兒童及少年福利機構（限安置及教養機構）", "精神復健機構",  # 修改：更改名稱
            "圖書館", "博物館", "美術館", "陳列館", "史蹟資料館", "紀念館", "寺廟", "宗祠", "教堂", 
            "存放骨灰（骸）之納骨堂（塔）", "辦公室", "靶場", "診所", 
            "長期照顧服務機構（限社區式之建築物使用類組屬H-2之日間照顧、團體家屋及小規模多機能）", 
            "兒童及少年心理輔導或家庭諮詢機構", "身心障礙者就業服務機構", 
            "老人文康機構", "甲6以外之老人福利機構及身心障礙福利機構", "集合住宅", "寄宿舍", 
            "體育館", "活動中心", "室內溜冰場", "室內游泳池", "電影攝影場", 
            "電視播送場", "倉庫", "傢俱展示販售場", "幼兒園",
            # 丙類
            "電信機器室", "汽車修護廠", "飛機修理廠", "飛機庫", "室內停車場", "建築物依法附設之室內停車空間",
            # 丁類
            "高度危險工作場所", "中度危險工作場所", "低度危險工作場所",
            # 新增住家
            "住家"
        ]
        
        # 按照順序分類場所
        for place in self.place_order:
            for category, places in self.place_categories.items():
                if place in self.get_places_by_category(category):
                    self.place_categories[category].append(place)
                    break
        
        # 創建反向映射：場所名稱 -> 類別
        self.place_to_category = {}
        for category, places in self.place_categories.items():
            for place in places:
                self.place_to_category[place] = category
    
    def get_places_by_category(self, category):
        """根據類別返回場所列表（用於初始化）"""
        if category == "甲":
            return ["電影片映演場所", "戲院", "電影院", "歌廳", "舞廳", "夜總會", "俱樂部", "理容院", 
                   "觀光理髮", "視聽理容", "指壓按摩場所", "錄影節目帶播映場所", "MTV", "視聽歌唱場所", 
                   "KTV", "酒家", "酒吧", "酒店", "酒廊", "保齡球館", "撞球場", "集會堂", 
                   "健身休閒中心", "室內螢幕式高爾夫練習場",  # 修改：更改名稱
                   "遊藝場所", "電子遊戲場", "資訊休閒場所", "觀光旅館", "飯店(非住宿)", "旅館", "招待所（限有寢室客房者）", 
                   "商場", "市場", "百貨商場", "超級市場", "零售市場", "展覽場", "餐廳", "飲食店", "咖啡廳", 
                   "茶藝館", "醫院", "療養院", "榮譽國民之家", 
                   "長期照顧服務機構（限機構住宿式、社區式之建築物使用類組非屬H-2之日間照顧、團體家屋及小規模多機能）", 
                   "老人福利機構（限長期照護型、養護型、失智照顧型之長期照顧機構、安養機構）", 
                   "兒童及少年福利機構（限托嬰中心、早期療育機構、有收容未滿二歲兒童之安置及教養機構）", 
                   "護理機構（限一般護理之家、精神護理之家、產後護理機構）", 
                   "身心障礙福利機構（限供住宿養護、日間服務）",  # 修改
                   "身心障礙福利機構（限供臨時及短期照顧者）",  # 新增
                   "身心障礙者職業訓練機構",  # 修改：移除"(限提供住宿或使用特殊機具者)"
                   "啟明、啟智、啟聰等特殊學校", "三溫暖", "公共浴室"]
        elif category == "乙":
            return ["車站", "飛機場大廈", "候船室", "期貨經紀業", "證券交易所", "金融機構", "學校",  # 修改：學校教室改為學校
                   "兒童課後照顧服務中心", "補習班", "訓練班(運動訓練班除外)", "運動訓練班", "K書中心",  # 修改：拆分訓練班
                   "甲六以外之兒童及少年福利機構（限安置及教養機構）", "精神復健機構",  # 修改：更改名稱
                   "圖書館", "博物館", "美術館", "陳列館", "史蹟資料館", "紀念館", "寺廟", "宗祠", "教堂", 
                   "存放骨灰（骸）之納骨堂（塔）", "辦公室", "靶場", "診所", 
                   "長期照顧服務機構（限社區式之建築物使用類組屬H-2之日間照顧、團體家屋及小規模多機能）", 
                   "兒童及少年心理輔導或家庭諮詢機構", "身心障礙者就業服務機構", 
                   "老人文康機構", "甲6以外之老人福利機構及身心障礙福利機構", "集合住宅", "寄宿舍", 
                   "體育館", "活動中心", "室內溜冰場", "室內游泳池", "電影攝影場", 
                   "電視播送場", "倉庫", "傢俱展示販售場", "幼兒園", "住家"]
        elif category == "丙":
            return ["電信機器室", "汽車修護廠", "飛機修理廠", "飛機庫", "室內停車場", "建築物依法附設之室內停車空間"]
        elif category == "丁":
            return ["高度危險工作場所", "中度危險工作場所", "低度危險工作場所"]
        elif category == "戊":
            return []  # 移除戊類選項
        return []
    
    def parse_rules(self):
        self.rules = {
            "required_places": [
                "甲類場所、地下建築物、幼兒園",
                "總樓地板面積在一百五十平方公尺以上之乙、丙、丁類場所",
                "設於地下層或無開口樓層，且樓地板面積在五十平方公尺以上之各類場所",
                "設有放映室或變壓器、配電盤及其他類似電氣設備之各類場所",
                "設有鍋爐房、廚房等大量使用火源之各類場所"
            ],
            "efficiency_rules": {
                "rule1": {"condition": "第十二條第一款及第五款", "area_per_value": 100},
                "rule2": {"condition": "第十二條第二款至第四款", "area_per_value": 200},
                "rule3": {"condition": "鍋爐房、廚房等大量使用火源之處所", "area_per_value": 25},
                "rule4": {"condition": "電影片映演場所放映室及電氣設備使用之處所", "area_per_value": 100}
            },
            "distance_rule": "設有滅火器之樓層，自樓面居室任一點至滅火器之步行距離在二十公尺以下"
        }
    
    def parse_large_building_conditions(self):
        """解析一定規模以上建築物條件"""
        self.large_building_conditions = {
            "電影片映演場所": {"area": 0, "people": 0},
            "戲院": {"area": 0, "people": 0},
            "電影院": {"area": 0, "people": 0},
            "歌廳": {"area": 0, "people": 0},
            "舞廳": {"area": 0, "people": 0},
            "夜總會": {"area": 0, "people": 0},
            "俱樂部": {"area": 0, "people": 0},
            "理容院": {"area": 0, "people": 0},
            "觀光理髮": {"area": 0, "people": 0},
            "視聽理容": {"area": 0, "people": 0},
            "指壓按摩場所": {"area": 0, "people": 0},
            "錄影節目帶播映場所": {"area": 0, "people": 0},
            "MTV": {"area": 0, "people": 0},
            "視聽歌唱場所": {"area": 0, "people": 0},
            "KTV": {"area": 0, "people": 0},
            "酒家": {"area": 0, "people": 0},
            "酒吧": {"area": 0, "people": 0},
            "PUB": {"area": 0, "people": 0},
            "酒店": {"area": 0, "people": 0},
            "酒廊": {"area": 0, "people": 0},
            "保齡球館": {"area": 0, "people": 0},
            "集會堂": {"area": 0, "people": 0},
            "三溫暖": {"area": 0, "people": 0},
            "觀光旅館": {"area": 0, "people": 0},
            "旅館": {"area": 0, "people": 0},
            "醫院": {"area": 0, "people": 0},
            "療養院": {"area": 0, "people": 0},
            "榮譽國民之家": {"area": 0, "people": 0},
            "長期照顧服務機構（限機構住宿式、社區式之建築物使用類組非屬H-2之日間照顧、團體家屋及小規模多機能）": {"area": 0, "people": 0},
            "老人福利機構（限長期照護型、養護型、失智照顧型之長期照顧機構、安養機構）": {"area": 0, "people": 0},
            "護理機構（限一般護理之家、精神護理之家、產後護理機構）": {"area": 0, "people": 0},
            "身心障礙福利機構（限供住宿養護、日間服務）": {"area": 0, "people": 0},
            "身心障礙者職業訓練機構": {"area": 0, "people": 0},  # 新增：身心障礙者職業訓練機構是一定規模以上建築物
            "精神復健機構": {"area": 0, "people": 0},  # 新增：精神復健機構是一定規模以上建築物
            "捷運車站": {"area": 0, "people": 0},
            "鐵路地下化車站": {"area": 0, "people": 0},
            "鐵路高架車站（招呼站除外）": {"area": 0, "people": 0},
            "高速鐵路車站": {"area": 0, "people": 0},
            "觀光工廠": {"area": 0, "people": 0},
            "撞球場": {"area": 500, "people": 0},
            "健身休閒中心": {"area": 500, "people": 0},  # 修改：更改為面積≥500平方公尺
            "運動訓練班": {"area": 500, "people": 0},  # 新增：運動訓練班，面積≥500平方公尺
            "遊藝場所": {"area": 500, "people": 0},
            "百貨商場": {"area": 500, "people": 0},
            "超級市場": {"area": 500, "people": 0},
            "圖書館": {"area": 500, "people": 0},
            "博物館": {"area": 500, "people": 0},
            "供香客住宿等類似場所": {"area": 500, "people": 100},
            "高度危險工作場所": {"area": 500, "people": 30},
            "中度危險工作場所": {"area": 500, "people": 30},
            "低度危險工作場所": {"area": 500, "people": 30},
            "餐廳": {"area": 300, "people": 0},
            "咖啡廳": {"area": 300, "people": 0},
            "補習班": {"area": 200, "people": 0},
            "訓練班(運動訓練班除外)": {"area": 200, "people": 0},
            "學校": {"area": 200, "people": 0},
            "寄宿舍": {"area": 0, "people": 100},
            "招待所（限有寢室客房者）": {"area": 0, "people": 100},
            "幼兒園": {"area": 0, "people": 30},
            "兒童及少年福利機構（限托嬰中心、早期療育機構、有收容未滿二歲兒童之安置及教養機構）": {"area": 0, "people": 30},
            "托嬰中心": {"area": 0, "people": 30},
            "早期療育機構": {"area": 0, "people": 30},
            "有收容未滿二歲兒童之安置及教養機構": {"area": 0, "people": 30},
            "視障按摩場所": {"area": 0, "people": 30},
            "車站": {"area": 0, "people": 0},
            "倉庫": {"area": 500, "people": 30},  # 新增：倉庫需要面積≥500且人數≥30
            "住家": {"area": 0, "people": 0}  # 新增住家，不需要特殊檢查
        }
        
        # 標記哪些場所需要詢問收容人數
        self.places_need_people = []
        for place, condition in self.large_building_conditions.items():
            if condition["people"] > 0:
                self.places_need_people.append(place)
    
    def get_extinguisher_type(self, place, category):
        """根據場所和類別返回適用的滅火器類型"""
        if category == "甲":
            return self.extinguisher_types["甲"]
        
        elif category == "乙":
            # 乙類第1目：車站、飛機場大廈、候船室
            if place in ["車站", "飛機場大廈", "候船室"]:
                return self.extinguisher_types["乙"]["乙1"]
            else:
                return self.extinguisher_types["乙"]["乙2-12"]
        
        elif category == "丙":
            if place == "電信機器室":
                return self.extinguisher_types["丙"]["丙1"]
            elif place in ["汽車修護廠", "飛機修理廠", "飛機庫"]:
                return self.extinguisher_types["丙"]["丙2"]
            elif place in ["室內停車場", "建築物依法附設之室內停車空間"]:
                return self.extinguisher_types["丙"]["丙3"]
            else:
                return "請參考相關法規確定具體滅火器類型"
        
        elif category == "丁":
            return self.extinguisher_types["丁"]
        
        elif category == "戊":
            return self.extinguisher_types["戊"]
        
        else:
            return "無法確定滅火器類型"
    
    def calculate_required_extinguishers(self, required_value, extinguisher_type, condition):
        """計算所需滅火器數量"""
        extinguisher_info = self.extinguisher_capacity[extinguisher_type]
        extinguisher_name = extinguisher_info["name"]
        extinguisher_capacity_value = extinguisher_info["capacity"][condition]
        
        # 如果條件是"電氣設備使用之處所"，直接設置一支
        if condition == "電氣設備使用之處所":
            return 1, extinguisher_name, extinguisher_capacity_value
        
        # 計算所需數量
        if required_value <= extinguisher_capacity_value:
            return 1, extinguisher_name, extinguisher_capacity_value
        else:
            # 計算需要幾支滅火器
            num_extinguishers = math.ceil(required_value / extinguisher_capacity_value)
            return num_extinguishers, extinguisher_name, extinguisher_capacity_value
    
    def calculate(self, place, area, people, extinguisher_weight, condition, floor_selection):
        try:
            # 處理樓層選擇
            is_high_rise = (floor_selection == "16層以上")
            is_basement = (floor_selection == "地下層")
            is_no_opening = (floor_selection == "無開口樓層")
            
            # 確定場所類別
            category = None
            for cat, places in self.place_categories.items():
                if place in places:
                    category = cat
                    break
            
            if not category:
                st.error("請選擇有效的場所類型")
                return
            
            # 第一步：檢查是否為特殊建築物類型
            special_building_type = None
            special_building_reason = ""
            
            # 如果是住家，跳過特殊建築物檢查
            if place == "住家":
                # 住家不需要檢查特殊建築物
                pass
            else:
                # 檢查高層建築物
                if is_high_rise:
                    special_building_type = "高層建築物"
                    special_building_reason = "樓層選擇為16層以上"
                
                # 檢查一定規模以上建築物
                elif place in self.large_building_conditions:
                    condition_info = self.large_building_conditions[place]
                    area_condition = condition_info["area"]
                    people_condition = condition_info["people"]
                    
                    area_met = area_condition == 0 or area >= area_condition
                    people_met = people_condition == 0 or people >= people_condition
                    
                    # 對於倉庫，需要面積和人數都達到要求
                    if place == "倉庫":
                        if area_met and people_met:
                            special_building_type = "一定規模以上建築物"
                            special_building_reason = f"面積{area}平方公尺≥{area_condition}且收容人數{people}人≥{people_condition}"
                    else:
                        if area_met and people_met:
                            special_building_type = "一定規模以上建築物"
                            special_building_reason = f"面積{area}平方公尺{'≥' if area_condition > 0 else ''}{area_condition if area_condition > 0 else '無限制'}"
                            if people_condition > 0:
                                special_building_reason += f"，收容人數{people}人≥{people_condition}"
            
            # 如果是特殊建築物類型，顯示提示並停止計算
            if special_building_type:
                result_html = f"""
                <div style="background-color: #ffebee; padding: 20px; border-radius: 10px; margin: 10px 0;">
                    <h3 style="color: #c62828;">{special_building_type}</h3>
                    <p><strong>場所:</strong> {place}</p>
                    <p><strong>條件:</strong> {special_building_reason}</p>
                """
                
                if special_building_type in ["高層建築物"]:
                    result_html += "<p><strong>處理方式:</strong> 委託中央主管機關許可之消防安全設備檢修專業機構辦理</p>"
                else:  # 一定規模以上建築物
                    result_html += "<p><strong>處理方式:</strong> 根據消防法第9條需要委託消防設備師或消防設備士辦理</p>"
                
                result_html += "</div>"
                
                st.markdown(result_html, unsafe_allow_html=True)
                return
            
            # 第二步：進行滅火器計算
            # 獲取適用的滅火器類型（現在只計算但不顯示）
            extinguisher_type = self.get_extinguisher_type(place, category)
            
            # 如果是住家，按照特定規則計算
            if place == "住家":
                # 住家直接需要滅火器，不檢查其他條件
                requires_extinguisher = True
                reasons = ["住家需要設置滅火器"]
                
                # 根據選擇的滅火器類型和條件計算
                if extinguisher_weight == "3.3公斤":  # 5型
                    if condition == "無" or condition == "廚房/鍋爐房":
                        num_extinguishers = 2
                        extinguisher_name = "5型"
                        extinguisher_capacity_value = self.extinguisher_capacity[extinguisher_weight]["capacity"][condition]
                elif extinguisher_weight == "5.6公斤":  # 10型
                    if condition == "無" or condition == "廚房/鍋爐房":
                        num_extinguishers = 1
                        extinguisher_name = "10型"
                        extinguisher_capacity_value = self.extinguisher_capacity[extinguisher_weight]["capacity"][condition]
                else:
                    # 9.8公斤（20型）不應該出現在選項中
                    st.error("住家不適用20型滅火器")
                    return
                
                # 顯示結果
                st.success("需要設置滅火器")
                
                with st.expander("詳細計算結果", expanded=True):
                    # 原因
                    st.write("**原因:**")
                    for reason in reasons:
                        st.write(f"- {reason}")
                    
                    st.write(f"**場所類別:** 住家")
                    
                    # 顯示滅火器信息
                    st.write(f"**選擇的滅火器:** {extinguisher_weight} ({extinguisher_name})")
                    st.write(f"**其他條件:** {condition}")
                    
                    if extinguisher_weight == "3.3公斤":
                        st.write(f"**所需滅火器數量:** {num_extinguishers}支")
                        st.info(f"**建議:** 設置{num_extinguishers}支{extinguisher_name}滅火器")
                    elif extinguisher_weight == "5.6公斤":
                        st.write(f"**所需滅火器數量:** {num_extinguishers}支")
                        st.info(f"**建議:** 設置{num_extinguishers}支{extinguisher_name}滅火器")
                    
                    st.warning(f"**注意:** {self.rules['distance_rule']}")
                
                return
            
            # 如果不是住家，按照原有邏輯計算
            # 判斷是否需要設置滅火器
            requires_extinguisher = False
            reasons = []
            
            # 規則1: 甲類場所、地下建築物、幼兒園
            if category == "甲" or place == "幼兒園":
                requires_extinguisher = True
                reasons.append("屬於甲類場所或幼兒園")
            
            # 規則2: 總樓地板面積在一百五十平方公尺以上之乙、丙、丁類場所
            if category in ["乙", "丙", "丁"] and area >= 150:
                requires_extinguisher = True
                reasons.append(f"乙/丙/丁類場所面積達{area}平方公尺，超過150平方公尺")
            
            # 規則3: 設於地下層或無開口樓層，且樓地板面積在五十平方公尺以上
            # 修改：只有在面積>=50時才需要設置
            if (is_basement or is_no_opening) and area >= 50:
                requires_extinguisher = True
                if is_basement:
                    reasons.append(f"地下層且面積{area}平方公尺≥50平方公尺")
                else:
                    reasons.append(f"無開口樓層且面積{area}平方公尺≥50平方公尺")
            
            # 規則4: 設有變壓器、配電盤及其他類似電氣設備之各類場所
            if condition == "電氣設備使用之處所":
                requires_extinguisher = True
                reasons.append("設有電氣設備")
            
            # 規則5: 設有鍋爐房、廚房等大量使用火源之各類場所
            if condition == "廚房/鍋爐房":
                requires_extinguisher = True
                reasons.append("設有廚房/鍋爐房")
            
            # 計算滅火效能值
            efficiency_value = 0
            efficiency_reasons = []
            calculated_efficiency = 0  # 根據面積計算的效能值
            
            if requires_extinguisher:
                # 根據條件計算效能值
                if condition == "無":
                    # 規則1: 供第十二條第一款及第五款使用之場所（甲類場所）
                    if category == "甲":
                        calculated_efficiency = math.ceil(area / 100)
                        efficiency_value = calculated_efficiency
                        efficiency_reasons.append(f"甲類場所: 每100平方公尺需1滅火效能值 → {calculated_efficiency}")
                    # 規則2: 供第十二條第二款至第四款使用之場所（乙、丙、丁類場所）
                    elif category in ["乙", "丙", "丁"]:
                        calculated_efficiency = math.ceil(area / 200)
                        efficiency_value = calculated_efficiency
                        efficiency_reasons.append(f"乙/丙/丁類場所: 每200平方公尺需1滅火效能值 → {calculated_efficiency}")
                
                elif condition == "廚房/鍋爐房":
                    # 鍋爐房、廚房等大量使用火源之處所，每25平方公尺需1滅火效能值
                    calculated_efficiency = math.ceil(area / 25)
                    efficiency_value = calculated_efficiency
                    efficiency_reasons.append(f"廚房/鍋爐房: 每25平方公尺需1滅火效能值 → {calculated_efficiency}")
                
                elif condition == "電氣設備使用之處所":
                    # 電氣設備使用之處所，每一百平方公尺（含未滿）另設一滅火器
                    # 這裡不計算效能值，直接設置滅火器
                    efficiency_reasons.append("電氣設備使用之處所: 每一百平方公尺（含未滿）設置一滅火器")
            
            # 計算所需滅火器數量
            num_extinguishers = 0
            extinguisher_name = ""
            extinguisher_capacity_value = 0
            
            if requires_extinguisher:
                if condition == "電氣設備使用之處所":
                    # 直接設置一支滅火器
                    num_extinguishers = 1
                    extinguisher_info = self.extinguisher_capacity[extinguisher_weight]
                    extinguisher_name = extinguisher_info["name"]
                    extinguisher_capacity_value = extinguisher_info["capacity"][condition]
                else:
                    # 計算所需滅火器數量
                    num_extinguishers, extinguisher_name, extinguisher_capacity_value = self.calculate_required_extinguishers(
                        efficiency_value, extinguisher_weight, condition
                    )
            
            # 顯示結果
            if requires_extinguisher:
                st.success("需要設置滅火器")
                
                with st.expander("詳細計算結果", expanded=True):
                    # 原因
                    st.write("**原因:**")
                    for reason in reasons:
                        st.write(f"- {reason}")
                    
                    st.write(f"**場所類別:** {category}類")
                    
                    if condition != "電氣設備使用之處所":
                        st.write(f"**計算的滅火效能值需求:** {efficiency_value}")
                        st.write("**計算依據:**")
                        for reason in efficiency_reasons:
                            st.write(f"- {reason}")
                    
                    # 顯示滅火器信息
                    st.write(f"**選擇的滅火器:** {extinguisher_weight} ({extinguisher_name})")
                    
                    if condition == "電氣設備使用之處所":
                        st.write(f"**單支滅火器效能值:** {extinguisher_capacity_value}")
                        st.write(f"**所需滅火器數量:** {num_extinguishers}支")
                        st.info("**備註:** 電氣設備使用之處所，每一百平方公尺（含未滿）設置一滅火器")
                    else:
                        st.write(f"**單支滅火器在'{condition}'條件下的效能值:** {extinguisher_capacity_value}")
                        st.write(f"**所需滅火器數量:** {num_extinguishers}支")
                        
                        if num_extinguishers == 1:
                            st.success(f"設置一支{extinguisher_name}滅火器即可滿足需求")
                        else:
                            st.info(f"需設置{num_extinguishers}支{extinguisher_name}滅火器")
                    
                    # 刪除了適用的滅火器類型顯示
                    
                    st.warning(f"**注意:** {self.rules['distance_rule']}")
            else:
                st.info("不需要設置滅火器")
                
        except ValueError:
            st.error("請輸入有效的數值")
        except Exception as e:
            st.error(f"計算過程中發生錯誤: {str(e)}")

def run_fire_extinguisher():
    """執行滅火器設置計算系統"""
    st.title("🔥 滅火器設置計算工具")
    st.markdown("---")
    
    # 初始化計算器
    calculator = FireExtinguisherCalculator()
    
    # 創建兩欄布局
    col1, col2 = st.columns([1, 1])
    
    with col1:
        st.subheader("場所資訊")
        
        # 場所選擇
        place = st.selectbox(
            "場所類型:",
            options=calculator.place_order,
            index=0,
            help="請選擇場所類型"
        )
        
        # 樓地板面積
        area = st.number_input(
            "樓地板面積 (平方公尺):",
            min_value=0.0,
            value=100.0,
            step=1.0,
            help="請輸入樓地板面積"
        )
        
        # 檢查是否為一定規模以上建築物，如果是則強制要求輸入收容人數
        is_large_scale = False
        if place in calculator.large_building_conditions:
            condition_info = calculator.large_building_conditions[place]
            area_condition = condition_info["area"]
            people_condition = condition_info["people"]
            
            area_met = area_condition == 0 or area >= area_condition
            people_met = people_condition == 0  # 先假設人數符合，後面再檢查
            
            if area_met and people_condition > 0:
                is_large_scale = True
        
        # 收容人數（可選填）
        if is_large_scale:
            st.warning("⚠️ 此場所為一定規模以上建築物，請輸入收容人數")
        
        people = st.number_input(
            "收容人數 (含員工):",
            min_value=0,
            value=0,
            step=1,
            help="請輸入收容人數（含員工）",
            disabled=False
        )
        
        # 樓層數選擇
        floor_options = ["1~15層", "16層以上", "地下層", "無開口樓層"]
        floor_selection = st.selectbox(
            "樓層數:",
            options=floor_options,
            index=0,
            help="請選擇樓層數"
        )
        
    with col2:
        st.subheader("滅火器與條件設定")
        
        # 乾粉滅火器重量選擇 - 如果是住家，不顯示20型
        st.write("**乾粉滅火器重量選擇:**")
        extinguisher_descriptions = {
            "3.3公斤": "5型",
            "5.6公斤": "10型", 
            "9.8公斤": "20型"
        }
        
        # 如果是住家，只顯示3.3公斤和5.6公斤
        if place == "住家":
            extinguisher_options = ["3.3公斤", "5.6公斤"]
        else:
            extinguisher_options = ["3.3公斤", "5.6公斤", "9.8公斤"]
        
        extinguisher_weight = st.radio(
            "選擇滅火器重量:",
            options=extinguisher_options,
            format_func=lambda x: f"{x} ({extinguisher_descriptions[x]})",
            index=0,
            horizontal=True
        )
        
        # 其他條件選擇 - 如果是住家，不顯示電氣設備使用之處所
        st.write("**其他條件 (只能選擇一項):**")
        
        if place == "住家":
            condition_options = ["無", "廚房/鍋爐房"]
        else:
            condition_options = ["無", "廚房/鍋爐房", "電氣設備使用之處所"]
        
        condition = st.radio(
            "選擇其他條件:",
            options=condition_options,
            index=0,
            horizontal=True
        )
    
    # 計算按鈕
    st.markdown("---")
    col_btn1, col_btn2 = st.columns([1, 5])
    
    with col_btn1:
        calculate_clicked = st.button("開始計算", type="primary", use_container_width=True)
    
    with col_btn2:
        if st.button("重置輸入", use_container_width=True):
            st.rerun()
    
    # 顯示計算結果
    if calculate_clicked:
        st.markdown("---")
        st.subheader("計算結果")
        
        # 檢查是否為一定規模以上建築物，如果是且未輸入收容人數則顯示錯誤
        if is_large_scale and people == 0:
            st.error("⚠️ 此場所為一定規模以上建築物，請輸入收容人數後再進行計算")
            return
        
        # 顯示輸入摘要
        with st.expander("輸入摘要", expanded=False):
            summary_col1, summary_col2 = st.columns(2)
            with summary_col1:
                st.write(f"**場所:** {place}")
                st.write(f"**面積:** {area} 平方公尺")
                st.write(f"**樓層:** {floor_selection}")
            
            with summary_col2:
                st.write(f"**收容人數:** {people} 人")
                st.write(f"**滅火器:** {extinguisher_weight}")
                st.write(f"**其他條件:** {condition}")
        
        # 執行計算
        calculator.calculate(place, area, people, extinguisher_weight, condition, floor_selection)

# ==================== 緊急照明設備系統 ====================
class EmergencyLightingSystem:
    def __init__(self):
        # 從Excel文件中提取的場所列表 (合併所有類別)
        # 已刪除以下兩個選項：
        # 1. "複合用途建築物中，有供甲類用途者"
        # 2. "供乙類或丙類或丁類用途之複合用途建築物"
        self.venues = [
            # 甲類場所
            "電影片映演場所", "戲院", "電影院", "歌廳", "舞廳", "夜總會", "俱樂部", "理容院", "觀光理髮", "視聽理容",
            "指壓按摩場所", "錄影節目帶播映場所", "MTV", "視聽歌唱場所", "KTV", "酒家", "酒吧", "酒店", "酒廊",
            "保齡球館", "撞球場", "集會堂", "健身休閒中心", "室內螢幕式高爾夫練習場", "遊藝場所", "電子遊戲場", "資訊休閒場所",
            "觀光旅館", "飯店", "旅館", "招待所（限有寢室客房者）", "商場", "市場", "百貨商場", "超級市場", "零售市場", "展覽場",
            "餐廳", "飲食店", "咖啡廳", "茶藝館", "醫院", "療養院", "榮譽國民之家", "長期照顧服務機構（限機構住宿式、社區式之建築物使用類組非屬H-2之日間照顧、團體家屋及小規模多機能）", "老人福利機構（限長期照護型、養護型、失智照顧型之長期照顧機構、安養機構）",
            "兒童及少年福利機構（限托嬰中心、早期療育機構、有收容未滿二歲兒童之安置及教養機構）", "護理機構（限一般護理之家、精神護理之家、產後護理機構）", "身心障礙福利機構（限住宿式服務機構、日間式服務機構）", "身心障礙福利機構（限臨時及短期照顧者）", "身心障礙者職業訓練機構", "啟明、啟智、啟聰等特殊學校",
            "三溫暖", "公共浴室",
            
            # 乙類場所
            "車站", "飛機場大廈", "候船室", "期貨經紀業", "證券交易所", "金融機構", "學校", "兒童課後照顧服務中心",
            "補習班", "訓練班(運動訓練班除外)", "運動訓練班", "K書中心", "兒童及少年福利機構", "身心障礙者職業訓練機構", "圖書館", "博物館", "美術館",
            "陳列館", "史蹟資料館", "紀念館", "寺廟", "宗祠", "教堂", "存放骨灰（骸）之納骨堂（塔）", "辦公室", "靶場",
            "診所", "長期照顧服務機構", "日間型精神復健機構", "兒童及少年心理輔導或家庭諮詢機構", "身心障礙者就業服務機構",
            "老人文康機構", "老人福利機構及身心障礙福利機構", "集合住宅", "寄宿舍", "住宿型精神復健機構", "體育館", "活動中心",
            "室內溜冰場", "室內游泳池", "電影攝影場", "電視播送場", "倉庫", "傢俱展示販售場", "幼兒園",
            
            # 丙類場所
            "電信機器室", "汽車修護廠", "飛機修理廠", "飛機庫", "室内停車場", "建築物依法附設之室内停車空間",
            
            # 丁類場所
            "高度危險工作場所", "中度危險工作場所", "低度危險工作場所",
            
            # 戊類場所 - 只保留地下建築物
            "地下建築物"
        ]
        
        # 修改後的區域性質選項（只保留前4個選項）
        self.area_types = [
            "1.室外的走廊通道", 
            "2.室內的走廊通道",
            "3.其他平時依賴人工照明區域", 
            "4.居室"
        ]
        
        # 燈具規格選項
        self.light_specs = {
            "PL13W (900lm)": 900,
            "PL27W (1700lm)": 1700,
            "自訂規格": 0
        }
        
        # 修改後的樓層選擇選項
        self.floor_options = [
            "1樓(避難層)",
            "2樓～15樓", 
            "16樓以上",
            "地下層(B1包含以下)",
            "無開口樓層"
        ]
        
        # 一定規模以上建築物條件
        self.large_building_conditions = {
            "電影片映演場所": {"area": 0, "people": 0},
            "戲院": {"area": 0, "people": 0},
            "電影院": {"area": 0, "people": 0},
            "歌廳": {"area": 0, "people": 0},
            "舞廳": {"area": 0, "people": 0},
            "夜總會": {"area": 0, "people": 0},
            "俱樂部": {"area": 0, "people": 0},
            "理容院": {"area": 0, "people": 0},
            "觀光理髮": {"area": 0, "people": 0},
            "視聽理容": {"area": 0, "people": 0},
            "指壓按摩場所": {"area": 0, "people": 0},
            "錄影節目帶播映場所": {"area": 0, "people": 0},
            "MTV": {"area": 0, "people": 0},
            "視聽歌唱場所": {"area": 0, "people": 0},
            "KTV": {"area": 0, "people": 0},
            "酒家": {"area": 0, "people": 0},
            "酒吧": {"area": 0, "people": 0},
            "PUB": {"area": 0, "people": 0},
            "酒店": {"area": 0, "people": 0},
            "酒廊": {"area": 0, "people": 0},
            "保齡球館": {"area": 0, "people": 0},
            "集會堂": {"area": 0, "people": 0},
            "三溫暖": {"area": 0, "people": 0},
            "觀光旅館": {"area": 0, "people": 0},
            "旅館": {"area": 0, "people": 0},
            "醫院": {"area": 0, "people": 0},
            "療養院": {"area": 0, "people": 0},
            "榮譽國民之家": {"area": 0, "people": 0},
            "長期照顧服務機構（限機構住宿式、社區式之建築物使用類組非屬H-2之日間照顧、團體家屋及小規模多機能）": {"area": 0, "people": 0},
            "老人福利機構（限長期照護型、養護型、失智照顧型之長期照顧機構、安養機構）": {"area": 0, "people": 0},
            "護理機構（限一般護理之家、精神護理之家、產後護理機構）": {"area": 0, "people": 0},
            "身心障礙福利機構（限住宿式服務機構、日間式服務機構）": {"area": 0, "people": 0},
            "身心障礙者職業訓練機構及精神復健機構": {"area": 0, "people": 0},
            "捷運車站": {"area": 0, "people": 0},
            "鐵路地下化車站": {"area": 0, "people": 0},
            "鐵路高架車站（招呼站除外）": {"area": 0, "people": 0},
            "高速鐵路車站": {"area": 0, "people": 0},
            "觀光工廠": {"area": 0, "people": 0},
            "撞球場": {"area": 500, "people": 0},
            "健身休閒中心": {"area": 500, "people": 0},
            "運動訓練班": {"area": 500, "people": 0},
            "運動訓練班及遊藝場所": {"area": 500, "people": 0},
            "遊藝場所": {"area": 500, "people": 0},
            "百貨商場": {"area": 500, "people": 0},
            "超級市場": {"area": 500, "people": 0},
            "圖書館": {"area": 500, "people": 0},
            "博物館": {"area": 500, "people": 0},
            "供香客住宿等類似場所": {"area": 500, "people": 100},
            "高度危險工作場所": {"area": 500, "people": 30},
            "中度危險工作場所": {"area": 500, "people": 30},
            "低度危險工作場所": {"area": 500, "people": 30},
            "餐廳": {"area": 300, "people": 0},
            "咖啡廳": {"area": 300, "people": 0},
            "補習班": {"area": 200, "people": 0},
            "訓練班(運動訓練班除外)": {"area": 200, "people": 0},
            "學校": {"area": 200, "people": 0},
            "寄宿舍": {"area": 0, "people": 100},
            "招待所（限有寢室客房者）": {"area": 0, "people": 100},
            "幼兒園": {"area": 0, "people": 30},
            "兒童及少年福利機構（限托嬰中心、早期療育機構、有收容未滿二歲兒童之安置及教養機構）": {"area": 0, "people": 30},
            "托嬰中心": {"area": 0, "people": 30},
            "早期療育機構": {"area": 0, "people": 30},
            "有收容未滿二歲兒童之安置及教養機構": {"area": 0, "people": 30},
            "視障按摩場所": {"area": 0, "people": 30},
            "倉庫": {"area": 500, "people": 30},
            "車站": {"area": 0, "people": 0}
        }
        
        # 初始化 session state
        if 'venue_name' not in st.session_state:
            st.session_state.venue_name = ""
        if 'floor_selection' not in st.session_state:
            st.session_state.floor_selection = self.floor_options[0]
        if 'shelter_distance' not in st.session_state:
            st.session_state.shelter_distance = ""
        if 'floor_area' not in st.session_state:
            st.session_state.floor_area = ""
        if 'daylight_percent' not in st.session_state:
            st.session_state.daylight_percent = ""
        if 'people_count' not in st.session_state:
            st.session_state.people_count = ""
        if 'area_selections' not in st.session_state:
            st.session_state.area_selections = {area: False for area in self.area_types}
        if 'area_values' not in st.session_state:
            st.session_state.area_values = {area: "" for area in self.area_types}
        if 'light_spec' not in st.session_state:
            st.session_state.light_spec = list(self.light_specs.keys())[0]
        if 'custom_lumen' not in st.session_state:
            st.session_state.custom_lumen = ""
        if 'result_text' not in st.session_state:
            st.session_state.result_text = ""
        
    def setup_ui(self):
        st.title("💡 緊急照明設備設置評估系統")
        
        # 創建兩個主要區域
        col1, col2 = st.columns([1, 1])
        
        with col1:
            st.subheader("基本資訊")
            
            # 場所選擇 (單一下拉式選單)
            venue_name = st.selectbox("場所名稱:", [""] + self.venues, index=0)
            st.session_state.venue_name = venue_name
            
            # 檢查是否為一定規模以上建築物，如果是則強制要求輸入收容人數
            is_large_scale = False
            if venue_name and venue_name in self.large_building_conditions:
                condition_info = self.large_building_conditions[venue_name]
                people_condition = condition_info["people"]
                
                if people_condition > 0:
                    is_large_scale = True
            
            # 樓層選擇
            floor_selection = st.selectbox("樓層選擇:", self.floor_options, index=0)
            st.session_state.floor_selection = floor_selection
            
            # 如果是避難層，顯示步行距離
            if floor_selection == "1樓(避難層)":
                shelter_distance = st.text_input("居室任一點至通往屋外出口之步行距離(公尺):", value=st.session_state.shelter_distance)
                st.session_state.shelter_distance = shelter_distance
            
            # 總樓地板面積
            floor_area = st.text_input("總樓地板面積(平方公尺):", value=st.session_state.floor_area)
            st.session_state.floor_area = floor_area
            
            # 有效採光面積百分比
            daylight_percent = st.text_input("有效採光面積百分比(%):", value=st.session_state.daylight_percent)
            st.session_state.daylight_percent = daylight_percent
            
            # 收容人數（含員工）
            if is_large_scale:
                st.warning("⚠️ 此場所為一定規模以上建築物，請輸入收容人數")
            
            people_count = st.text_input("收容人數(含員工):", value=st.session_state.people_count)
            st.session_state.people_count = people_count
            
        with col2:
            st.subheader("區域性質與面積")
            st.write("請選擇區域性質並輸入對應面積(可多選):")
            
            # 區域性質選擇
            for area in self.area_types:
                col_a, col_b = st.columns([2, 1])
                with col_a:
                    checked = st.checkbox(area, value=st.session_state.area_selections[area])
                    st.session_state.area_selections[area] = checked
                with col_b:
                    if checked:
                        area_value = st.text_input(f"{area} 面積(m²)", 
                                                  value=st.session_state.area_values[area],
                                                  key=f"area_{area}")
                        st.session_state.area_values[area] = area_value
        
        st.divider()
        
        st.subheader("緊急照明設備數量計算")
        
        # 燈具規格選擇
        col3, col4 = st.columns([1, 1])
        with col3:
            light_spec = st.selectbox("燈具規格(流明度lm):", 
                                     list(self.light_specs.keys()), 
                                     index=0)
            st.session_state.light_spec = light_spec
            
            if light_spec == "自訂規格":
                custom_lumen = st.text_input("自訂流明數(lm):", value=st.session_state.custom_lumen)
                st.session_state.custom_lumen = custom_lumen
        
        st.divider()
        
        # 按鈕
        col5, col6, col7 = st.columns([1, 1, 2])
        with col5:
            evaluate_btn = st.button("評估", type="primary", use_container_width=True)
        with col6:
            calculate_btn = st.button("計算設備數量", type="secondary", use_container_width=True)
        
        # 執行評估或計算
        if evaluate_btn:
            self.evaluate()
        
        if calculate_btn:
            self.calculate_lights()
        
        # 顯示結果
        if st.session_state.result_text:
            st.divider()
            st.subheader("評估與計算結果")
            st.text_area("結果:", st.session_state.result_text, height=400)
    
    def check_special_building(self):
        """檢查是否為特殊建築物類型"""
        venue_name = st.session_state.venue_name
        floor_selection = st.session_state.floor_selection
        
        # 檢查高層建築物
        if floor_selection == "16樓以上":
            return "高層建築物", "請委託中央主管機關許可之消防安全設備檢修專業機構辦理。"
        
        # 檢查一定規模以上建築物
        if venue_name in self.large_building_conditions:
            condition = self.large_building_conditions[venue_name]
            
            # 獲取輸入值
            try:
                floor_area_str = st.session_state.floor_area
                people_count_str = st.session_state.people_count
                
                if not floor_area_str or not people_count_str:
                    return None, None
                    
                area = float(floor_area_str)
                people = int(people_count_str)
            except (ValueError, TypeError):
                return None, None
            
            area_condition = condition["area"]
            people_condition = condition["people"]
            
            area_met = area_condition == 0 or area >= area_condition
            people_met = people_condition == 0 or people >= people_condition
            
            # 對於倉庫，需要面積和人數都達到要求
            if venue_name == "倉庫":
                if area_met and people_met:
                    return "一定規模以上建築物", "請委託消防設備師或消防設備士辦理。"
            else:
                if area_met and people_met:
                    return "一定規模以上建築物", "請委託消防設備師或消防設備士辦理。"
        
        return None, None
    
    def get_venue_category(self, venue_name):
        """根據場所名稱返回其類別"""
        # 甲類場所
        class_a = [
            "電影片映演場所", "戲院", "電影院", "歌廳", "舞廳", "夜總會", "俱樂部", "理容院", "觀光理髮", "視聽理容",
            "指壓按摩場所", "錄影節目帶播映場所", "MTV", "視聽歌唱場所", "KTV", "酒家", "酒吧", "酒店", "酒廊",
            "保齡球館", "撞球場", "集會堂", "健身休閒中心", "室內螢幕式高爾夫練習場", "遊藝場所", "電子遊戲場", "資訊休閒場所",
            "觀光旅館", "飯店", "旅館", "招待所（限有寢室客房者）", "商場", "市場", "百貨商場", "超級市場", "零售市場", "展覽場",
            "餐廳", "飲食店", "咖啡廳", "茶藝館", "醫院", "療養院", "榮譽國民之家", "長期照顧服務機構（限機構住宿式、社區式之建築物使用類組非屬H-2之日間照顧、團體家屋及小規模多機能）", "老人福利機構（限長期照護型、養護型、失智照顧型之長期照顧機構、安養機構）",
            "兒童及少年福利機構（限托嬰中心、早期療育機構、有收容未滿二歲兒童之安置及教養機構）", "護理機構（限一般護理之家、精神護理之家、產後護理機構）", "身心障礙福利機構（限住宿式服務機構、日間式服務機構）", "身心障礙福利機構（限臨時及短期照顧者）", "身心障礙者職業訓練機構", "啟明、啟智、啟聰等特殊學校",
            "三溫暖", "公共浴室"
        ]
        
        # 乙類場所
        class_b = [
            "車站", "飛機場大廈", "候船室", "期貨經紀業", "證券交易所", "金融機構", "學校", "兒童課後照顧服務中心",
            "補習班", "訓練班(運動訓練班除外)", "運動訓練班", "K書中心", "兒童及少年福利機構", "身心障礙者職業訓練機構", "圖書館", "博物館", "美術館",
            "陳列館", "史蹟資料館", "紀念館", "寺廟", "宗祠", "教堂", "存放骨灰（骸）之納骨堂（塔）", "辦公室", "靶場",
            "診所", "長期照顧服務機構", "日間型精神復健機構", "兒童及少年心理輔導或家庭諮詢機構", "身心障礙者就業服務機構",
            "老人文康機構", "老人福利機構及身心障礙福利機構", "集合住宅", "寄宿舍", "住宿型精神復健機構", "體育館", "活動中心",
            "室內溜冰場", "室內游泳池", "電影攝影場", "電視播送場", "倉庫", "傢俱展示販售場", "幼兒園"
        ]
        
        # 丙類場所
        class_c = [
            "電信機器室", "汽車修護廠", "飛機修理廠", "飛機庫", "室内停車場", "建築物依法附設之室内停車空間"
        ]
        
        # 丁類場所
        class_d = [
            "高度危險工作場所", "中度危險工作場所", "低度危險工作場所"
        ]
        
        # 戊類場所
        class_e = [
            "地下建築物"
        ]
        
        if venue_name in class_a:
            return "甲類"
        elif venue_name in class_b:
            return "乙類"
        elif venue_name in class_c:
            return "丙類"
        elif venue_name in class_d:
            return "丁類"
        elif venue_name in class_e:
            return "戊類"
        else:
            return "未知"
    
    def get_required_illuminance(self, venue_name, area_type):
        """根據場所和區域類型返回所需的照度(Lux)"""
        # 地下建築物的室內走廊通道需要10 Lux
        if venue_name == "地下建築物" and area_type == "2.室內的走廊通道":
            return 10
        # 其他所有情況都是2 Lux
        return 2
    
    def is_area_exempt_according_to_conditions(self, area_name, floor_selection, shelter_distance):
        """根據條件檢查區域是否免設"""
        # 室外之通道或走廊
        if area_name == "1.室外的走廊通道":
            return True, "室外之通道或走廊"
        
        # 樓層選擇避難層，由居室任一點至通往屋外出口之步行距離在三十公尺以下之居室
        if area_name == "4.居室" and floor_selection == "1樓(避難層)":
            if shelter_distance is not None and shelter_distance < 30:
                return True, "樓層選擇避難層，由居室任一點至通往屋外出口之步行距離在三十公尺以下之居室"
        
        return False, None
    
    def calculate_lights(self):
        """計算所需燈具數量（包含所有評估功能）"""
        try:
            # 清空結果區域
            result = ""
            
            # 檢查是否為一定規模以上建築物，如果是且未輸入收容人數則顯示錯誤
            venue_name = st.session_state.venue_name
            if venue_name and venue_name in self.large_building_conditions:
                condition_info = self.large_building_conditions[venue_name]
                people_condition = condition_info["people"]
                
                if people_condition > 0:
                    people_count_str = st.session_state.people_count
                    if not people_count_str or int(people_count_str) == 0:
                        result = "錯誤: 此場所為一定規模以上建築物，請輸入收容人數後再進行計算"
                        st.session_state.result_text = result
                        return
            
            # 檢查特殊建築物
            special_type, special_message = self.check_special_building()
            if special_type:
                result += f"{special_type}\n\n"
                result += special_message
                st.session_state.result_text = result
                return
            
            # 獲取輸入值
            venue_name = st.session_state.venue_name
            floor_area_str = st.session_state.floor_area
            daylight_percent_str = st.session_state.daylight_percent
            floor_selection = st.session_state.floor_selection
            
            if not venue_name or not floor_area_str or not daylight_percent_str or not floor_selection:
                result = "錯誤: 請填寫所有必填欄位"
                st.session_state.result_text = result
                return
            
            # 獲取數值
            try:
                floor_area = float(floor_area_str)
                daylight_percent = float(daylight_percent_str)
            except ValueError:
                result = "錯誤: 請輸入有效的數字"
                st.session_state.result_text = result
                return
            
            # 獲取選中的區域性質
            selected_areas = [(area, st.session_state.area_selections[area]) for area in self.area_types]
            
            # 檢查是否有選中區域
            if not any(var for area, var in selected_areas):
                result = "錯誤: 請至少選擇一個區域性質"
                st.session_state.result_text = result
                return
            
            # 獲取避難層步行距離
            shelter_distance = None
            if floor_selection == "1樓(避難層)":
                shelter_distance_str = st.session_state.shelter_distance
                if shelter_distance_str:
                    try:
                        shelter_distance = float(shelter_distance_str)
                    except ValueError:
                        shelter_distance = None
            
            # 獲取場所類別
            venue_category = self.get_venue_category(venue_name)
            
            # 顯示評估結果
            result = f"場所評估結果:\n\n"
            result += f"場所名稱: {venue_name}\n"
            result += f"場所類別: {venue_category}\n"
            result += f"樓層選擇: {floor_selection}\n"
            result += f"總樓地板面積: {floor_area} 平方公尺\n"
            result += f"有效採光面積百分比: {daylight_percent}%\n"
            
            # 檢查所有區域是否符合免設條件
            all_exempt = True
            exempt_conditions = []
            
            for area_name, is_selected in selected_areas:
                if is_selected:
                    is_exempt, reason = self.is_area_exempt_according_to_conditions(area_name, floor_selection, shelter_distance)
                    if is_exempt:
                        if reason not in exempt_conditions:
                            exempt_conditions.append(reason)
                    else:
                        all_exempt = False
            
            if exempt_conditions:
                result += "\n以下區域符合免設條件:\n"
                for condition in exempt_conditions:
                    result += f"- {condition}\n"
            
            if all_exempt:
                result += "\n所有選定區域均符合免設條件，可以免設緊急照明設備\n"
                result += "免設依據: 各類場所消防安全設備設置標準第179條"
                st.session_state.result_text = result
                return
            
            # 評估是否需要設置緊急照明
            needs_emergency_lighting = False
            
            # 檢查是否為地下建築物 (戊類)
            if venue_name == "地下建築物":
                needs_emergency_lighting = True
                result += "\n地下建築物需要設置緊急照明\n"
            
            # 檢查是否為無開口樓層
            elif floor_selection == "無開口樓層":
                needs_emergency_lighting = True
                result += "\n無開口樓層需要設置緊急照明\n"
            
            # 檢查有效採光面積百分比 - 小於5才需要設置
            elif daylight_percent < 5:
                needs_emergency_lighting = True
                result += f"\n有效採光面積{daylight_percent}% < 5%，需要設置緊急照明\n"
            
            # 檢查場所類別和面積
            elif venue_category == "甲類" and floor_area > 100:
                needs_emergency_lighting = True
                result += f"\n甲類場所面積{floor_area}平方公尺 > 100平方公尺，需要設置緊急照明\n"
            
            elif venue_category == "乙類" and floor_area > 200:
                needs_emergency_lighting = True
                result += f"\n乙類場所面積{floor_area}平方公尺 > 200平方公尺，需要設置緊急照明\n"
            
            elif venue_category == "丙類" and floor_area > 300:
                needs_emergency_lighting = True
                result += f"\n丙類場所面積{floor_area}平方公尺 > 300平方公尺，需要設置緊急照明\n"
            
            elif venue_category == "丁類" and floor_area > 500:
                needs_emergency_lighting = True
                result += f"\n丁類場所面積{floor_area}平方公尺 > 500平方公尺，需要設置緊急照明\n"
            
            elif venue_category == "戊類":
                needs_emergency_lighting = True
                result += "\n戊類場所需要設置緊急照明\n"
            
            else:
                result += "\n符合免設條件\n"
                st.session_state.result_text = result
                return
            
            # 顯示法規依據
            result += "\n設置依據: 各類場所消防安全設備設置標準第24條\n"
            result += "-" * 50 + "\n"
            
            # 如果不需要設置，直接顯示結果
            if not needs_emergency_lighting:
                result += "\n符合免設條件\n免設依據: 各類場所消防安全設備設置標準第179條"
                st.session_state.result_text = result
                return
            
            # 如果評估需要設置，繼續進行設備計算
            result += "\n\n開始計算所需燈具數量...\n"
            
            # 獲取燈具規格
            light_spec = st.session_state.light_spec
            
            if not light_spec:
                result += "錯誤: 請選擇燈具規格"
                st.session_state.result_text = result
                return
            
            # 獲取流明數
            if light_spec == "自訂規格":
                lumen_str = st.session_state.custom_lumen
                if not lumen_str:
                    result += "錯誤: 請輸入自訂流明數"
                    st.session_state.result_text = result
                    return
                try:
                    F = float(lumen_str)
                    if F <= 0:
                        result += "錯誤: 流明數必須大於0"
                        st.session_state.result_text = result
                        return
                except ValueError:
                    result += "錯誤: 請輸入有效的流明數"
                    st.session_state.result_text = result
                    return
            else:
                F = self.light_specs[light_spec]
            
            # 維護係數
            M = 0.85
            
            # 利用係數
            U = 0.6
            
            result += "\n照明計算參數:\n"
            result += f"燈具總流明數 (F): {F} lm\n"
            result += f"利用係數 (U): {U}\n"
            result += f"維護係數 (M): {M}\n"
            result += "-" * 50 + "\n"
            
            total_lights = 0
            calculation_details = []
            
            # 對每個選中的區域性質進行計算
            for area_name, is_selected in selected_areas:
                if is_selected:
                    # 獲取該區域的面積
                    area_str = st.session_state.area_values[area_name]
                    if not area_str:
                        calculation_details.append(f"{area_name}: 未輸入面積，跳過計算")
                        continue
                    
                    try:
                        A = float(area_str)
                        if A <= 0:
                            calculation_details.append(f"{area_name}: 面積必須大於0")
                            continue
                    except ValueError:
                        calculation_details.append(f"{area_name}: 請輸入有效的面積數字")
                        continue
                    
                    # 檢查是否為免設區域（根據條件）
                    is_exempt, reason = self.is_area_exempt_according_to_conditions(area_name, floor_selection, shelter_distance)
                    if is_exempt:
                        calculation_details.append(f"{area_name}: 面積{A} m²，符合免設條件（{reason}）")
                        continue
                    
                    # 獲取該區域所需的照度
                    E = self.get_required_illuminance(venue_name, area_name)
                    
                    # 計算所需燈具數量
                    N = (E * A) / (F * U * M)
                    
                    # 無條件進位到整數
                    N_rounded = math.ceil(N)
                    
                    # 累加到總數
                    total_lights += N_rounded
                    
                    # 記錄計算細節
                    detail = f"{area_name}: 面積{A} m²，需要{E} Lux，計算需{N:.2f}盞，建議設置{N_rounded}盞"
                    calculation_details.append(detail)
            
            # 顯示每個區域的計算結果
            for detail in calculation_details:
                result += detail + "\n"
            
            result += "-" * 50 + "\n"
            
            if total_lights > 0:
                result += f"總共建議設置燈具數量: {total_lights} 盞\n"
                result += "計算完成！\n"
            else:
                result += "所有選定區域均符合免設條件，可以免設緊急照明設備\n"
            
            st.session_state.result_text = result
            
        except Exception as e:
            st.session_state.result_text = f"計算錯誤: {str(e)}"
    
    def evaluate(self):
        """評估按鈕：僅檢查特殊建築物"""
        try:
            # 檢查特殊建築物
            special_type, special_message = self.check_special_building()
            if special_type:
                result = f"{special_type}\n\n"
                result += special_message
            else:
                result = "評估結果: 本場所可由本程式進行評估計算。\n"
                result += "請繼續填寫相關資料，然後點擊「計算設備數量」按鈕進行詳細評估與計算。"
            
            st.session_state.result_text = result
                
        except Exception as e:
            st.session_state.result_text = f"評估錯誤: {str(e)}"

def run_emergency_lighting():
    """執行緊急照明設備系統"""
    app = EmergencyLightingSystem()
    app.setup_ui()

# ==================== 主應用程式 ====================
def main():
    # 設置側邊欄
    with st.sidebar:
        st.title("🚨 消防安全設備計算系統")
        st.markdown("---")
        
        # 選擇要使用的工具
        # 檢查 session state 中是否有選擇
        if 'app_selection' not in st.session_state:
            st.session_state.app_selection = "🏠 主選單"
        
        app_selection = st.radio(
            "選擇計算工具:",
            options=[
                "🏠 主選單",
                "🚨 標示設備計算系統", 
                "🔥 滅火器設置計算工具",
                "💡 緊急照明設備系統"
            ],
            index=0,
            key="sidebar_selection"
        )
        
        # 更新 session state
        st.session_state.app_selection = app_selection
        
        st.markdown("---")
        st.markdown("### 📖 使用說明")
        st.markdown("""
        1. 選擇左側的計算工具
        2. 輸入相關場所資訊
        3. 點擊計算按鈕
        4. 查看計算結果與建議
        """)
        
        st.markdown("---")
        st.markdown("### ⚠️ 注意事項")
        st.markdown("""
        - 本工具僅供參考
        - 實際設置請依相關法規辦理
        - 特殊建築物需委託專業機構
        """)
    
    # 根據選擇顯示對應的應用
    if st.session_state.app_selection == "🏠 主選單":
        st.title("🏠 消防安全設備計算系統")
        st.markdown("---")
        
        col1, col2, col3 = st.columns(3)
        
        with col1:
            st.markdown("### 🚨 標示設備計算系統")
            st.markdown("""
            - 出口標示燈計算
            - 避難方向指示燈計算
            - 避難指標設置評估
            - 第146條免設條件檢查
            """)
            if st.button("前往標示設備計算", use_container_width=True):
                st.session_state.app_selection = "🚨 標示設備計算系統"
                st.rerun()
        
        with col2:
            st.markdown("### 🔥 滅火器設置計算工具")
            st.markdown("""
            - 滅火器效能值計算
            - 所需滅火器數量評估
            - 特殊場所條件檢查
            - 法規依據分析
            """)
            if st.button("前往滅火器計算", use_container_width=True):
                st.session_state.app_selection = "🔥 滅火器設置計算工具"
                st.rerun()
        
        with col3:
            st.markdown("### 💡 緊急照明設備系統")
            st.markdown("""
            - 緊急照明需求評估
            - 燈具數量計算
            - 照度要求分析
            - 免設條件檢查
            """)
            if st.button("前往緊急照明計算", use_container_width=True):
                st.session_state.app_selection = "💡 緊急照明設備系統"
                st.rerun()
        
        st.markdown("---")
        st.markdown("### 📊 系統特色")
        st.markdown("""
        - **一站式計算**：整合三大消防安全設備計算
        - **法規依據**：依據各類場所消防安全設備設置標準
        - **智能判斷**：自動判斷免設條件與特殊建築物
        - **詳細報告**：提供完整的計算過程與建議
        - **操作簡便**：直覺式介面，易於使用
        """)
    
    elif st.session_state.app_selection == "🚨 標示設備計算系統":
        run_sign_system()
    
    elif st.session_state.app_selection == "🔥 滅火器設置計算工具":
        run_fire_extinguisher()
    
    elif st.session_state.app_selection == "💡 緊急照明設備系統":
        run_emergency_lighting()

if __name__ == "__main__":
    main()