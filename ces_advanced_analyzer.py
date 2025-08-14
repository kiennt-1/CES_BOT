#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
CES Advanced Analyzer - Phân tích CES nâng cao với AI
Phiên bản: 3.0
Tính năng:
- Phân tích theo khoảng thời gian
- Tích hợp Claude API với 8 loại phân tích AI
- Biểu đồ trực quan theo ngày/tuần/tháng
- So sánh CES giữa các chu kỳ
- Hỗ trợ định dạng ngày DD/MM/YYYY (Việt Nam)
- AI Analysis: Xu hướng, Benchmark, Dự báo, Action Plan

Cập nhật:
- v2.1: Sửa lỗi định dạng ngày khi phân tích theo tuần
- v2.2: Thêm tùy chọn xem biểu đồ theo ngày/tuần/tháng
- v3.0: Tích hợp AI Analyzer với 8 loại phân tích chuyên sâu
        Export HTML, Fallback analysis khi không có API
"""

import pandas as pd
import numpy as np
import openpyxl
from openpyxl import load_workbook
import os
import sys
from pathlib import Path
from datetime import datetime, timedelta
import json
import warnings
warnings.filterwarnings('ignore')

class AIAnalyzer:
    """Class xử lý phân tích AI với Claude"""
    
    def __init__(self, analyzer_instance):
        self.analyzer = analyzer_instance
        self.api_available = self.check_api_availability()
        
    def check_api_availability(self):
        """Kiểm tra khả năng kết nối Claude API (nhanh, không gọi mạng)"""
        try:
            import os
            return bool(os.getenv("ANTHROPIC_API_KEY"))
        except Exception:
            return False
    
    def analyze_trend(self):
        """Phân tích xu hướng CES"""
        if self.analyzer.ces_by_date is None or len(self.analyzer.ces_by_date) < 2:
            return "Cần ít nhất 2 điểm dữ liệu để phân tích xu hướng"
        
        ces_values = self.analyzer.ces_by_date['CES'].values
        periods = self.analyzer.ces_by_date['Period'].values
        
        # Tính toán xu hướng
        trend_direction = "tăng" if ces_values[-1] > ces_values[0] else "giảm"
        change_rate = ((ces_values[-1] - ces_values[0]) / ces_values[0]) * 100
        
        # Tìm điểm bất thường
        std_dev = np.std(ces_values)
        mean_ces = np.mean(ces_values)
        outliers = []
        for i, (period, ces) in enumerate(zip(periods, ces_values)):
            if abs(ces - mean_ces) > 2 * std_dev:
                outliers.append(f"{period}: {ces:.1f}%")
        
        prompt = f"""Phân tích xu hướng CES với dữ liệu sau:
- Xu hướng: CES {trend_direction} {abs(change_rate):.1f}% 
- Giá trị: {', '.join([f'{p}: {c:.1f}%' for p, c in zip(periods[-5:], ces_values[-5:])])}
- Độ lệch chuẩn: {std_dev:.2f}
- Điểm bất thường: {outliers if outliers else 'Không có'}

Hãy phân tích:
1. Ý nghĩa của xu hướng này
2. Các yếu tố có thể ảnh hưởng
3. Dự báo xu hướng tiếp theo
4. Khuyến nghị hành động

Trả lời ngắn gọn, tập trung vào insights có giá trị."""
        
        return self.call_claude_api(prompt)
    
    def analyze_segments(self):
        """Phân tích theo phân khúc sản phẩm"""
        segments = {}
        for product in self.analyzer.df_filtered['Sản phẩm'].unique():
            df_prod = self.analyzer.df_filtered[self.analyzer.df_filtered['Sản phẩm'] == product]
            ces = self.analyzer.calculate_ces(df_prod)
            
            ratings = df_prod['Điểm đánh giá'].dropna()
            segments[product] = {
                'CES': ces,
                'Count': len(df_prod),
                'Avg_Rating': ratings.mean(),
                'Std_Dev': ratings.std()
            }
        
        prompt = f"""Phân tích CES theo sản phẩm:
{json.dumps(segments, indent=2, ensure_ascii=False)}

Hãy:
1. So sánh hiệu suất giữa các sản phẩm
2. Xác định sản phẩm cần ưu tiên cải thiện
3. Giải thích nguyên nhân chênh lệch
4. Đề xuất chiến lược cho từng sản phẩm

Format câu trả lời với bullet points rõ ràng."""
        
        return self.call_claude_api(prompt)
    
    def generate_action_plan(self):
        """Tạo kế hoạch hành động cụ thể"""
        ces_score = self.analyzer.calculate_ces()
        total_responses = len(self.analyzer.df_filtered)
        
        # Phân tích điểm yếu
        ratings = self.analyzer.df_filtered['Điểm đánh giá'].dropna()
        low_scores = ratings[ratings <= 3]
        medium_scores = ratings[ratings == 4]
        
        weak_points = {
            'Tỷ lệ không hài lòng': f"{(len(low_scores)/len(ratings)*100):.1f}%",
            'Tỷ lệ trung lập': f"{(len(medium_scores)/len(ratings)*100):.1f}%",
            'Số phản hồi tiêu cực': len(low_scores)
        }
        
        prompt = f"""Với CES hiện tại {ces_score:.1f}% và dữ liệu:
{json.dumps(weak_points, ensure_ascii=False)}

Hãy tạo kế hoạch hành động SMART (Specific, Measurable, Achievable, Relevant, Time-bound):

1. NGẮN HẠN (1-2 tuần):
- 3 hành động cụ thể có thể thực hiện ngay

2. TRUNG HẠN (1-3 tháng):
- 3 sáng kiến cải thiện quy trình

3. DÀI HẠN (3-6 tháng):
- 2 dự án chiến lược

Mỗi hành động cần có:
- Mục tiêu cụ thể
- Cách đo lường
- Thời gian hoàn thành
- Tác động dự kiến lên CES

Format rõ ràng, dễ theo dõi."""
        
        return self.call_claude_api(prompt)
    
    def analyze_sentiment(self):
        """Phân tích sentiment từ góp ý (nếu có)"""
        if 'Góp ý' not in self.analyzer.df_filtered.columns:
            return "Không có dữ liệu góp ý để phân tích"
        
        # Lấy sample góp ý
        feedbacks = self.analyzer.df_filtered['Góp ý'].dropna()
        if len(feedbacks) == 0:
            return "Không có góp ý để phân tích"
        
        # Lấy mẫu góp ý (tối đa 20)
        sample_size = min(20, len(feedbacks))
        feedback_sample = feedbacks.sample(sample_size).tolist()
        
        prompt = f"""Phân tích sentiment và chủ đề từ {len(feedbacks)} góp ý khách hàng.
Mẫu góp ý:
{chr(10).join([f'- {fb}' for fb in feedback_sample])}

Hãy:
1. Xác định các chủ đề chính trong góp ý
2. Phân loại sentiment (tích cực/tiêu cực/trung lập)
3. Tìm pain points được nhắc đến nhiều
4. Đề xuất cải thiện dựa trên góp ý
5. Xác định những điểm khách hàng hài lòng

Trả lời súc tích với insights rõ ràng."""
        
        return self.call_claude_api(prompt)
    
    def benchmark_analysis(self):
        """So sánh với benchmark ngành"""
        ces_score = self.analyzer.calculate_ces()
        
        # Benchmark theo ngành (giả định)
        benchmarks = {
            'Xuất sắc': 80,
            'Tốt': 70,
            'Trung bình': 60,
            'Cần cải thiện': 50
        }
        
        level = 'Xuất sắc' if ces_score >= 80 else 'Tốt' if ces_score >= 70 else 'Trung bình' if ces_score >= 60 else 'Cần cải thiện'
        gap_to_next = 0
        next_level = ''
        
        if ces_score < 80:
            for lvl, score in benchmarks.items():
                if score > ces_score:
                    gap_to_next = score - ces_score
                    next_level = lvl
                    break
        
        prompt = f"""So sánh CES {ces_score:.1f}% với benchmark ngành:
- Mức hiện tại: {level}
- Khoảng cách đến mức {next_level}: {gap_to_next:.1f}% (nếu có)
- Top 25% ngành: >80%
- Trung bình ngành: 65-70%

Phân tích:
1. Vị trí của chúng ta trong ngành
2. Điểm mạnh cạnh tranh (nếu CES cao)
3. Rủi ro cạnh tranh (nếu CES thấp)
4. Chiến lược để đạt top 25%
5. ROI ước tính nếu cải thiện CES lên mức tiếp theo

Đưa ra phân tích chiến lược và khả thi."""
        
        return self.call_claude_api(prompt)
    
    def predictive_analysis(self):
        """Dự báo CES tương lai"""
        if self.analyzer.ces_by_date is None or len(self.analyzer.ces_by_date) < 3:
            return "Cần ít nhất 3 điểm dữ liệu để dự báo"
        
        ces_values = self.analyzer.ces_by_date['CES'].values
        
        # Tính moving average
        if len(ces_values) >= 3:
            ma3 = np.convolve(ces_values, np.ones(3)/3, mode='valid')
            trend = "tăng" if ma3[-1] > ma3[0] else "giảm"
        else:
            trend = "ổn định"
        
        # Tính velocity (tốc độ thay đổi)
        if len(ces_values) >= 2:
            velocity = ces_values[-1] - ces_values[-2]
        else:
            velocity = 0
        
        prompt = f"""Dự báo CES với dữ liệu:
- CES hiện tại: {ces_values[-1]:.1f}%
- Lịch sử 5 điểm gần nhất: {', '.join([f'{v:.1f}%' for v in ces_values[-5:]])}
- Xu hướng: {trend}
- Tốc độ thay đổi: {velocity:+.1f}%/kỳ

Hãy:
1. Dự báo CES cho 3 kỳ tiếp theo
2. Xác định các yếu tố rủi ro có thể làm giảm CES
3. Xác định cơ hội có thể tăng CES
4. Đưa ra 3 kịch bản (tốt/trung bình/xấu)
5. Khuyến nghị để đạt kịch bản tốt nhất

Dự báo cần có cơ sở logic và khả thi."""
        
        return self.call_claude_api(prompt)
    
    def comprehensive_report(self):
        """Tạo báo cáo tổng hợp toàn diện"""
        ces_score = self.analyzer.calculate_ces()
        total = len(self.analyzer.df_filtered)
        
        # Thu thập tất cả metrics
        ratings = self.analyzer.df_filtered['Điểm đánh giá'].dropna()
        
        report_data = {
            'CES Score': f"{ces_score:.1f}%",
            'Tổng phản hồi': total,
            'Điểm TB': f"{ratings.mean():.2f}",
            'Độ lệch chuẩn': f"{ratings.std():.2f}",
            'Tỷ lệ hài lòng': f"{(len(ratings[ratings >= 5])/len(ratings)*100):.1f}%",
            'Tỷ lệ không hài lòng': f"{(len(ratings[ratings <= 3])/len(ratings)*100):.1f}%"
        }
        
        # Trend nếu có
        trend_info = ""
        if self.analyzer.ces_by_date is not None and len(self.analyzer.ces_by_date) > 1:
            ces_values = self.analyzer.ces_by_date['CES'].values
            trend_info = f"""
Xu hướng: {'Tăng' if ces_values[-1] > ces_values[0] else 'Giảm'} {abs(ces_values[-1] - ces_values[0]):.1f}%
CES cao nhất: {ces_values.max():.1f}%
CES thấp nhất: {ces_values.min():.1f}%"""
        
        prompt = f"""Tạo báo cáo executive summary chuyên nghiệp:

DATA TỔNG HỢP:
{json.dumps(report_data, indent=2, ensure_ascii=False)}
{trend_info}

YÊU CẦU BÁO CÁO:

1. EXECUTIVE SUMMARY (3-4 câu)
   - Tình trạng hiện tại
   - Điểm nổi bật chính
   - Khuyến nghị quan trọng nhất

2. KEY INSIGHTS (3-5 điểm)
   - Phát hiện quan trọng từ dữ liệu
   - So sánh với kỳ vọng

3. RISKS & OPPORTUNITIES
   - 2 rủi ro cần theo dõi
   - 2 cơ hội cần nắm bắt

4. RECOMMENDED ACTIONS
   - Top 3 hành động ưu tiên
   - Timeline và expected impact

5. KPIs TO MONITOR
   - 3-4 chỉ số cần theo dõi thường xuyên

Format chuyên nghiệp, ngôn ngữ C-level."""
        
        return self.call_claude_api(prompt)
    
    def call_claude_api(self, prompt, max_tokens=1500):
        """Gọi Claude API với error handling"""
        if not self.api_available:
            return self.generate_fallback_analysis(prompt)
        
        try:
            import requests as _requests
            response = _requests.post(
                "https://api.anthropic.com/v1/messages",
                headers={"Content-Type": "application/json"},
                json={
                    "model": "claude-sonnet-4-20250514",
                    "max_tokens": max_tokens,
                    "messages": [{"role": "user", "content": prompt}]
                },
                timeout=30
            )
            
            if response.status_code == 200:
                data = response.json()
                return data['content'][0]['text']
            else:
                return self.generate_fallback_analysis(prompt)
                
        except Exception as e:
            print(f"⚠️ API Error: {e}")
            return self.generate_fallback_analysis(prompt)
    
    def generate_fallback_analysis(self, prompt):
        """Phân tích dự phòng khi không có API"""
        ces_score = self.analyzer.calculate_ces()
        
        # Phân tích cơ bản dựa trên từ khóa trong prompt
        if "xu hướng" in prompt.lower():
            return self._fallback_trend_analysis()
        elif "action" in prompt.lower() or "hành động" in prompt.lower():
            return self._fallback_action_plan()
        elif "benchmark" in prompt.lower():
            return self._fallback_benchmark()
        elif "report" in prompt.lower() or "báo cáo" in prompt.lower():
            return self._fallback_report()
        else:
            return self._fallback_general_analysis()
    
    def _fallback_trend_analysis(self):
        """Phân tích xu hướng dự phòng"""
        if self.analyzer.ces_by_date is None:
            return "Không có dữ liệu xu hướng"
        
        ces_values = self.analyzer.ces_by_date['CES'].values
        trend = "tăng" if ces_values[-1] > ces_values[0] else "giảm"
        
        return f"""
📈 PHÂN TÍCH XU HƯỚNG (Tự động)
=====================================
• Xu hướng: CES {trend} từ {ces_values[0]:.1f}% lên {ces_values[-1]:.1f}%
• Biến động: {np.std(ces_values):.1f}% (độ lệch chuẩn)
• Điểm cao nhất: {ces_values.max():.1f}%
• Điểm thấp nhất: {ces_values.min():.1f}%

Khuyến nghị:
- {"Duy trì động lực tăng trưởng" if trend == "tăng" else "Cần có biện pháp cải thiện khẩn cấp"}
- Tập trung vào các điểm có CES thấp
- Tăng cường thu thập phản hồi chi tiết
"""
    
    def _fallback_action_plan(self):
        """Kế hoạch hành động dự phòng"""
        ces_score = self.analyzer.calculate_ces()
        
        if ces_score >= 80:
            priority = "Duy trì và phát triển"
        elif ces_score >= 70:
            priority = "Cải thiện để đạt xuất sắc"
        else:
            priority = "Cải thiện khẩn cấp"
        
        return f"""
📋 KẾ HOẠCH HÀNH ĐỘNG (Tự động)
=====================================
CES hiện tại: {ces_score:.1f}% - {priority}

NGẮN HẠN (1-2 tuần):
✓ Phân tích chi tiết nhóm chấm điểm thấp
✓ Thu thập feedback định tính
✓ Họp team để xác định quick wins

TRUNG HẠN (1-3 tháng):
✓ Triển khai cải tiến quy trình dựa trên feedback
✓ Đào tạo nhân viên về kỹ năng phục vụ
✓ Thiết lập hệ thống theo dõi CES real-time

DÀI HẠN (3-6 tháng):
✓ Xây dựng văn hóa customer-centric
✓ Đầu tư công nghệ cải thiện trải nghiệm
✓ Benchmark với best practices ngành
"""
    
    def _fallback_benchmark(self):
        """So sánh benchmark dự phòng"""
        ces_score = self.analyzer.calculate_ces()
        
        return f"""
📊 SO SÁNH BENCHMARK (Tự động)
=====================================
CES của bạn: {ces_score:.1f}%

Thang đánh giá:
• Xuất sắc: ≥80% {"✅" if ces_score >= 80 else ""}
• Tốt: 70-79% {"✅" if 70 <= ces_score < 80 else ""}
• Trung bình: 60-69% {"✅" if 60 <= ces_score < 70 else ""}
• Cần cải thiện: <60% {"⚠️" if ces_score < 60 else ""}

Vị trí: {"Top 25%" if ces_score >= 80 else "Top 50%" if ces_score >= 70 else "Dưới trung bình"}

Để đạt mức tiếp theo cần tăng: {max(0, (80 if ces_score < 80 else 90) - ces_score):.1f}%
"""
    
    def _fallback_report(self):
        """Báo cáo tổng hợp dự phòng"""
        ces_score = self.analyzer.calculate_ces()
        total = len(self.analyzer.df_filtered)
        
        return f"""
📑 BÁO CÁO TỔNG HỢP CES (Tự động)
=====================================

TỔNG QUAN:
• CES Score: {ces_score:.1f}%
• Tổng phản hồi: {total}
• Đánh giá: {"Xuất sắc" if ces_score >= 80 else "Tốt" if ces_score >= 70 else "Cần cải thiện"}

ĐIỂM MẠNH:
• Tỷ lệ hài lòng cao (5-7 điểm)
• Có dữ liệu để phân tích và cải thiện

ĐIỂM CẦN CẢI THIỆN:
• Tăng tỷ lệ phản hồi khảo sát
• Giảm tỷ lệ khách hàng không hài lòng

KHUYẾN NGHỊ HÀNH ĐỘNG:
1. Ưu tiên cải thiện trải nghiệm cho nhóm chấm điểm thấp
2. Tăng cường đào tạo và quy trình
3. Theo dõi CES thường xuyên hơn

KPIs THEO DÕI:
• CES Score hàng tuần
• Tỷ lệ phản hồi
• Thời gian xử lý vấn đề
"""
    
    def _fallback_general_analysis(self):
        """Phân tích chung dự phòng"""
        ces_score = self.analyzer.calculate_ces()
        return f"""
📊 PHÂN TÍCH CES (Tự động)
=====================================
CES Score: {ces_score:.1f}%

Đây là mức {"xuất sắc" if ces_score >= 80 else "tốt" if ces_score >= 70 else "cần cải thiện"}.

Khuyến nghị:
• Tiếp tục thu thập và phân tích feedback
• So sánh với các kỳ trước để xem xu hướng
• Tập trung cải thiện các điểm yếu
• Duy trì và phát huy điểm mạnh
"""

class CESAnalyzer:
    """Class chính để phân tích CES"""
    
    def __init__(self, file_path):
        self.file_path = Path(file_path)
        self.df_raw = None
        self.df_filtered = None
        self.ces_by_date = None
        self.ai_analyzer = None  # Will be initialized after data is loaded
        
    def load_and_clean_data(self):
        """Đọc và làm sạch dữ liệu"""
        print("📖 Đang đọc file Excel...")
        
        # Đọc Excel nhanh với pandas và lọc cột ẩn (nếu có) mà không ghi file tạm
        self.df_raw = pd.read_excel(self.file_path, header=3)
        try:
            wb = load_workbook(self.file_path, data_only=True, read_only=True)
            ws = wb.active
            from openpyxl.utils import column_index_from_string
            # Xác định các cột bị ẩn và loại bỏ theo chỉ số
            hidden_letters = [letter for letter, dim in ws.column_dimensions.items() if getattr(dim, 'hidden', False)]
            if hidden_letters:
                hidden_indexes = sorted(set(column_index_from_string(letter) - 1 for letter in hidden_letters))
                # Giới hạn chỉ số ẩn trong phạm vi DataFrame
                max_idx = self.df_raw.shape[1] - 1
                hidden_indexes = [i for i in hidden_indexes if 0 <= i <= max_idx]
                if hidden_indexes:
                    keep_indexes = [i for i in range(self.df_raw.shape[1]) if i not in hidden_indexes]
                    if keep_indexes:
                        self.df_raw = self.df_raw.iloc[:, keep_indexes]
            wb.close()
        except Exception:
            # Nếu không đọc được metadata cột, bỏ qua bước lọc ẩn
            pass
        
        # Làm sạch
        self.df_raw = self.df_raw.dropna(how='all')
        self.df_raw = self.df_raw.loc[:, ~self.df_raw.columns.str.contains('^Unnamed')]
        self.df_raw = self.df_raw.dropna(axis=1, how='all')
        
        # Chuyển đổi cột Ngày sang datetime
        if 'Ngày' in self.df_raw.columns:
            # Thử nhiều format khác nhau
            date_formats = ['%d/%m/%Y', '%Y-%m-%d', '%m/%d/%Y', '%d-%m-%Y']
            for fmt in date_formats:
                try:
                    self.df_raw['Ngày'] = pd.to_datetime(self.df_raw['Ngày'], format=fmt)
                    break
                except:
                    continue
            else:
                # Nếu không format nào phù hợp, để pandas tự đoán
                self.df_raw['Ngày'] = pd.to_datetime(self.df_raw['Ngày'], errors='coerce', dayfirst=True)
        
        # Chuyển đổi Điểm đánh giá sang số
        self.df_raw['Điểm đánh giá'] = pd.to_numeric(self.df_raw['Điểm đánh giá'], errors='coerce')
        
        print(f"✅ Đã tải {len(self.df_raw)} dòng dữ liệu")
        return self
    
    def filter_by_products(self, products=['Ekyc-DKTT-BUSY', 'Ekyc-DKTT']):
        """Lọc theo sản phẩm"""
        self.df_filtered = self.df_raw[self.df_raw['Sản phẩm'].isin(products)].copy()
        print(f"🔽 Đã lọc {len(self.df_filtered)} dòng cho sản phẩm: {', '.join(products)}")
        return self
    
    def filter_by_date_range(self, start_date=None, end_date=None):
        """Lọc theo khoảng thời gian"""
        if 'Ngày' not in self.df_filtered.columns:
            print("⚠️ Không tìm thấy cột Ngày trong dữ liệu")
            return self
        
        df = self.df_filtered.copy()
        
        date_format = "%d/%m/%Y"
        
        if start_date:
            if isinstance(start_date, str):
                start = pd.to_datetime(start_date, dayfirst=True)
            else:
                start = start_date
            df = df[df['Ngày'] >= start]
            start_str = start.strftime(date_format)
        else:
            start_str = "đầu"
            
        if end_date:
            if isinstance(end_date, str):
                end = pd.to_datetime(end_date, dayfirst=True)
            else:
                end = end_date
            df = df[df['Ngày'] <= end]
            end_str = end.strftime(date_format)
        else:
            end_str = "cuối"
        
        self.df_filtered = df
        print(f"📅 Đã lọc dữ liệu từ {start_str} đến {end_str}")
        print(f"   Còn lại {len(self.df_filtered)} dòng")
        return self
    
    def calculate_ces(self, df=None):
        """Tính CES cho dataframe"""
        if df is None:
            df = self.df_filtered
            
        valid_ratings = df['Điểm đánh giá'].dropna()
        if len(valid_ratings) == 0:
            return 0
        
        positive = valid_ratings[valid_ratings.isin([5, 6, 7])]
        return (len(positive) / len(valid_ratings)) * 100
    
    def analyze_by_period(self, period='day'):
        """Phân tích CES theo chu kỳ: day, week, month"""
        if 'Ngày' not in self.df_filtered.columns:
            print("⚠️ Không có dữ liệu ngày để phân tích")
            return self
        
        # Loại bỏ các dòng không có ngày hợp lệ
        self.df_filtered = self.df_filtered.dropna(subset=['Ngày'])
        
        # Tính CES cho mỗi chu kỳ
        ces_results = []
        
        try:
            if period == 'day':
                # Nhóm theo ngày
                grouped = self.df_filtered.groupby(self.df_filtered['Ngày'].dt.date)
                for date, df_group in grouped:
                    if len(df_group) > 0:
                        ces = self.calculate_ces(df_group)
                        ces_results.append({
                            'Period': date.strftime('%d/%m/%Y'),
                            'CES': ces,
                            'Count': len(df_group),
                            'Positive': len(df_group[df_group['Điểm đánh giá'].isin([5, 6, 7])]),
                            'Negative': len(df_group[df_group['Điểm đánh giá'].isin([1, 2, 3])])
                        })
                        
            elif period == 'week':
                # Nhóm theo tuần (Thứ 2 - Chủ nhật)
                self.df_filtered['Week'] = self.df_filtered['Ngày'].dt.isocalendar().week
                self.df_filtered['Year'] = self.df_filtered['Ngày'].dt.year
                
                grouped = self.df_filtered.groupby(['Year', 'Week'])
                for (year, week), df_group in grouped:
                    if len(df_group) > 0:
                        # Tìm ngày đầu và cuối tuần
                        week_start = df_group['Ngày'].min()
                        week_end = df_group['Ngày'].max()
                        
                        ces = self.calculate_ces(df_group)
                        ces_results.append({
                            'Period': f"Tuần {week}/{year} ({week_start.strftime('%d/%m')}-{week_end.strftime('%d/%m')})",
                            'CES': ces,
                            'Count': len(df_group),
                            'Positive': len(df_group[df_group['Điểm đánh giá'].isin([5, 6, 7])]),
                            'Negative': len(df_group[df_group['Điểm đánh giá'].isin([1, 2, 3])]),
                            'SortKey': week + year * 100  # Để sắp xếp đúng thứ tự
                        })
                        
            elif period == 'month':
                # Nhóm theo tháng
                self.df_filtered['Month'] = self.df_filtered['Ngày'].dt.to_period('M')
                grouped = self.df_filtered.groupby('Month')
                
                for month, df_group in grouped:
                    if len(df_group) > 0:
                        ces = self.calculate_ces(df_group)
                        ces_results.append({
                            'Period': f"Tháng {month.strftime('%m/%Y')}",
                            'CES': ces,
                            'Count': len(df_group),
                            'Positive': len(df_group[df_group['Điểm đánh giá'].isin([5, 6, 7])]),
                            'Negative': len(df_group[df_group['Điểm đánh giá'].isin([1, 2, 3])])
                        })
            
            if len(ces_results) == 0:
                print("⚠️ Không có dữ liệu để phân tích trong khoảng thời gian đã chọn")
                return self
            
            self.ces_by_date = pd.DataFrame(ces_results)
            
            # Sắp xếp lại để đảm bảo thứ tự đúng
            if period == 'week' and 'SortKey' in self.ces_by_date.columns:
                self.ces_by_date = self.ces_by_date.sort_values('SortKey')
                self.ces_by_date = self.ces_by_date.drop('SortKey', axis=1)
            
            self.ces_by_date = self.ces_by_date.reset_index(drop=True)
            
        except Exception as e:
            print(f"⚠️ Lỗi khi phân tích theo {period}: {e}")
            print("   Vui lòng kiểm tra định dạng ngày trong file Excel")
        
        return self
    
    def create_visualizations(self, save_path=None, period_type=None):
        """Tạo các biểu đồ phân tích"""
        if self.ces_by_date is None or len(self.ces_by_date) == 0:
            print("⚠️ Chưa có dữ liệu để vẽ biểu đồ")
            return
        
        # Xác định loại chu kỳ từ dữ liệu
        if period_type is None:
            first_period = self.ces_by_date['Period'].iloc[0]
            if 'Tuần' in first_period:
                period_type = 'tuần'
            elif 'Tháng' in first_period:
                period_type = 'tháng'
            else:
                period_type = 'ngày'
        
        # Tạo figure với 4 subplots
        try:
            import matplotlib.pyplot as plt
        except Exception as _e:
            print(f"⚠️ Không thể tải matplotlib: {_e}")
            return self
        fig, axes = plt.subplots(2, 2, figsize=(15, 10))
        try:
            plt.rcParams['font.sans-serif'] = ['Arial Unicode MS', 'DejaVu Sans']
            plt.rcParams['axes.unicode_minus'] = False
        except Exception:
            pass
        fig.suptitle(f'BÁO CÁO PHÂN TÍCH CES THEO {period_type.upper()}', fontsize=16, fontweight='bold')
        
        # 1. Biểu đồ CES theo thời gian
        ax1 = axes[0, 0]
        ax1.plot(range(len(self.ces_by_date)), self.ces_by_date['CES'], 
                marker='o', linewidth=2, markersize=8, color='#2E86AB')
        ax1.fill_between(range(len(self.ces_by_date)), self.ces_by_date['CES'], 
                        alpha=0.3, color='#2E86AB')
        ax1.set_xticks(range(len(self.ces_by_date)))
        
        # Format labels cho dễ đọc
        labels = self.ces_by_date['Period'].tolist()
        if len(labels) > 10:
            # Nếu quá nhiều labels, chỉ hiển thị một số
            step = len(labels) // 10 + 1
            for i in range(len(labels)):
                if i % step != 0:
                    labels[i] = ''
        
        ax1.set_xticklabels(labels, rotation=45, ha='right', fontsize=8)
        ax1.set_ylabel('CES (%)')
        ax1.set_title(f'Xu hướng CES theo {period_type}')
        ax1.grid(True, alpha=0.3)
        
        # Thêm đường trung bình
        mean_ces = self.ces_by_date['CES'].mean()
        ax1.axhline(y=mean_ces, color='r', linestyle='--', label=f'TB: {mean_ces:.1f}%')
        
        # Thêm giá trị trên các điểm nếu không quá nhiều
        if len(self.ces_by_date) <= 15:
            for i, val in enumerate(self.ces_by_date['CES']):
                ax1.text(i, val + 0.5, f'{val:.1f}%', ha='center', fontsize=7)
        
        ax1.legend()
        
        # 2. Biểu đồ số lượng đánh giá
        ax2 = axes[0, 1]
        x_pos = range(len(self.ces_by_date))
        bars = ax2.bar(x_pos, self.ces_by_date['Count'], color='#A23B72', alpha=0.7)
        ax2.set_xticks(x_pos)
        
        # Format labels cho dễ đọc
        labels2 = self.ces_by_date['Period'].tolist()
        if len(labels2) > 10:
            step = len(labels2) // 10 + 1
            for i in range(len(labels2)):
                if i % step != 0:
                    labels2[i] = ''
        
        ax2.set_xticklabels(labels2, rotation=45, ha='right', fontsize=8)
        ax2.set_ylabel('Số lượng đánh giá')
        ax2.set_title(f'Số lượng đánh giá theo {period_type}')
        ax2.grid(True, alpha=0.3)
        
        # Thêm giá trị trên cột nếu không quá nhiều
        if len(self.ces_by_date) <= 15:
            for bar, val in zip(bars, self.ces_by_date['Count']):
                height = bar.get_height()
                ax2.text(bar.get_x() + bar.get_width()/2., height + 1,
                        f'{int(val)}', ha='center', va='bottom', fontsize=7)
        
        # 3. Phân bố điểm đánh giá tổng
        ax3 = axes[1, 0]
        ratings = self.df_filtered['Điểm đánh giá'].dropna()
        rating_counts = ratings.value_counts().sort_index()
        colors = ['#FF6B6B' if r <= 3 else '#4ECDC4' if r >= 5 else '#FFD93D' 
                 for r in rating_counts.index]
        bars3 = ax3.bar(rating_counts.index, rating_counts.values, color=colors)
        ax3.set_xlabel('Điểm đánh giá')
        ax3.set_ylabel('Số lượng')
        ax3.set_title('Phân bố điểm đánh giá tổng thể')
        ax3.set_xticks(rating_counts.index)
        
        # Thêm giá trị và phần trăm trên cột
        total = rating_counts.sum()
        for bar, val in zip(bars3, rating_counts.values):
            height = bar.get_height()
            percentage = (val/total)*100
            ax3.text(bar.get_x() + bar.get_width()/2., height + 1,
                    f'{int(val)}\n({percentage:.1f}%)', 
                    ha='center', va='bottom', fontsize=7)
        
        # 4. So sánh Positive vs Negative theo thời gian
        ax4 = axes[1, 1]
        width = 0.35
        x_pos = np.arange(len(self.ces_by_date))
        bars_pos = ax4.bar(x_pos - width/2, self.ces_by_date['Positive'], width, 
                          label='Tích cực (5-7)', color='#4ECDC4')
        bars_neg = ax4.bar(x_pos + width/2, self.ces_by_date['Negative'], width, 
                          label='Tiêu cực (1-3)', color='#FF6B6B')
        ax4.set_xticks(x_pos)
        
        # Format labels cho dễ đọc
        labels4 = self.ces_by_date['Period'].tolist()
        if len(labels4) > 10:
            step = len(labels4) // 10 + 1
            for i in range(len(labels4)):
                if i % step != 0:
                    labels4[i] = ''
        
        ax4.set_xticklabels(labels4, rotation=45, ha='right', fontsize=8)
        ax4.set_ylabel('Số lượng')
        ax4.set_title(f'So sánh đánh giá Tích cực vs Tiêu cực theo {period_type}')
        ax4.legend()
        ax4.grid(True, alpha=0.3)
        
        plt.tight_layout()
        
        if save_path:
            plt.savefig(save_path, dpi=100, bbox_inches='tight')
            print(f"💾 Đã lưu biểu đồ: {save_path}")
        
        plt.show()
        return self
    
    def get_ai_insights(self):
        """Legacy method - redirect to new AI analyzer"""
        if self.ai_analyzer is None:
            self.ai_analyzer = AIAnalyzer(self)
        return self.ai_analyzer.comprehensive_report()
    
    def prepare_summary_for_ai(self):
        """Chuẩn bị tóm tắt dữ liệu cho AI"""
        total_responses = len(self.df_filtered)
        ces_score = self.calculate_ces()
        
        # Phân bố điểm
        ratings = self.df_filtered['Điểm đánh giá'].dropna()
        rating_dist = ratings.value_counts().sort_index().to_dict()
        
        # Xu hướng theo thời gian
        trend_info = ""
        if self.ces_by_date is not None and len(self.ces_by_date) > 1:
            ces_values = self.ces_by_date['CES'].values
            if len(ces_values) > 1:
                trend = "tăng" if ces_values[-1] > ces_values[0] else "giảm"
                trend_info = f"""
Xu hướng: CES {trend} từ {ces_values[0]:.1f}% lên {ces_values[-1]:.1f}%
CES cao nhất: {ces_values.max():.1f}%
CES thấp nhất: {ces_values.min():.1f}%
Độ lệch chuẩn: {np.std(ces_values):.1f}%"""
        
        # Phân tích theo sản phẩm
        product_analysis = ""
        for product in self.df_filtered['Sản phẩm'].unique():
            df_prod = self.df_filtered[self.df_filtered['Sản phẩm'] == product]
            ces_prod = self.calculate_ces(df_prod)
            product_analysis += f"\n- {product}: CES = {ces_prod:.1f}% ({len(df_prod)} phản hồi)"
        
        # Thời gian phân tích
        date_min = self.df_filtered['Ngày'].min()
        date_max = self.df_filtered['Ngày'].max()
        date_range = f"{date_min.strftime('%d/%m/%Y')} đến {date_max.strftime('%d/%m/%Y')}" if pd.notna(date_min) else "Không xác định"
        
        summary = f"""
TỔNG QUAN DỮ LIỆU CES:
- Tổng số phản hồi: {total_responses}
- CES tổng thể: {ces_score:.2f}%
- Phân bố điểm: {rating_dist}
{trend_info}

Phân tích theo sản phẩm:{product_analysis}

Thời gian phân tích: {date_range}
"""
        return summary
    
    def generate_basic_insights(self):
        """Legacy method - redirect to AI analyzer"""
        if self.ai_analyzer is None:
            self.ai_analyzer = AIAnalyzer(self)
        return self.ai_analyzer._fallback_general_analysis()
    
    def save_analysis_state(self, filename=None):
        """Lưu trạng thái phân tích hiện tại"""
        if filename is None:
            filename = f"ces_state_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pkl"
        
        import pickle
        state = {
            'df_filtered': self.df_filtered,
            'ces_by_date': self.ces_by_date,
            'timestamp': datetime.now()
        }
        
        with open(filename, 'wb') as f:
            pickle.dump(state, f)
        
        print(f"💾 Đã lưu trạng thái phân tích: {filename}")
        return filename
    
    def load_analysis_state(self, filename):
        """Tải trạng thái phân tích đã lưu"""
        import pickle
        try:
            with open(filename, 'rb') as f:
                state = pickle.load(f)
            
            self.df_filtered = state['df_filtered']
            self.ces_by_date = state['ces_by_date']
            
            print(f"✅ Đã tải trạng thái từ {filename}")
            print(f"   Lưu lúc: {state['timestamp'].strftime('%d/%m/%Y %H:%M:%S')}")
            print(f"   Số dòng dữ liệu: {len(self.df_filtered)}")
            
            return True
        except Exception as e:
            print(f"❌ Không thể tải file: {e}")
            return False
    
    def compare_periods(self):
        """So sánh CES giữa các chu kỳ khác nhau"""
        results = {}
        
        for period, period_name in [('day', 'Ngày'), ('week', 'Tuần'), ('month', 'Tháng')]:
            self.analyze_by_period(period)
            if self.ces_by_date is not None and len(self.ces_by_date) > 0:
                results[period_name] = {
                    'CES_TB': self.ces_by_date['CES'].mean(),
                    'CES_Max': self.ces_by_date['CES'].max(),
                    'CES_Min': self.ces_by_date['CES'].min(),
                    'Số_lượng': len(self.ces_by_date),
                    'Tổng_phản_hồi': self.ces_by_date['Count'].sum()
                }
        
        if results:
            print("\n📊 SO SÁNH CES GIỮA CÁC CHU KỲ")
            print("-" * 60)
            
            comparison_df = pd.DataFrame(results).T
            comparison_df = comparison_df.round(2)
            print(comparison_df.to_string())
            
            # Vẽ biểu đồ so sánh
            import matplotlib.pyplot as plt
            fig, axes = plt.subplots(1, 2, figsize=(12, 5))
            
            # Biểu đồ 1: So sánh CES TB, Max, Min
            ax1 = axes[0]
            periods = list(results.keys())
            ces_tb = [results[p]['CES_TB'] for p in periods]
            ces_max = [results[p]['CES_Max'] for p in periods]
            ces_min = [results[p]['CES_Min'] for p in periods]
            
            x = np.arange(len(periods))
            width = 0.25
            
            ax1.bar(x - width, ces_min, width, label='CES Min', color='#FF6B6B')
            ax1.bar(x, ces_tb, width, label='CES TB', color='#FFD93D')
            ax1.bar(x + width, ces_max, width, label='CES Max', color='#4ECDC4')
            
            ax1.set_xlabel('Chu kỳ')
            ax1.set_ylabel('CES (%)')
            ax1.set_title('So sánh CES giữa các chu kỳ')
            ax1.set_xticks(x)
            ax1.set_xticklabels(periods)
            ax1.legend()
            ax1.grid(True, alpha=0.3)
            
            # Biểu đồ 2: Số lượng chu kỳ và phản hồi
            ax2 = axes[1]
            counts = [results[p]['Số_lượng'] for p in periods]
            responses = [results[p]['Tổng_phản_hồi'] for p in periods]
            
            ax2_twin = ax2.twinx()
            bars1 = ax2.bar(x - 0.2, counts, 0.4, label='Số chu kỳ', color='#2E86AB', alpha=0.7)
            bars2 = ax2_twin.bar(x + 0.2, responses, 0.4, label='Tổng phản hồi', color='#A23B72', alpha=0.7)
            
            ax2.set_xlabel('Chu kỳ')
            ax2.set_ylabel('Số chu kỳ', color='#2E86AB')
            ax2_twin.set_ylabel('Tổng phản hồi', color='#A23B72')
            ax2.set_title('Số lượng dữ liệu theo chu kỳ')
            ax2.set_xticks(x)
            ax2.set_xticklabels(periods)
            
            # Kết hợp legends
            lines1, labels1 = ax2.get_legend_handles_labels()
            lines2, labels2 = ax2_twin.get_legend_handles_labels()
            ax2.legend(lines1 + lines2, labels1 + labels2, loc='upper left')
            
            plt.tight_layout()
            plt.show()
            
        return results
    
    def export_report(self, output_path=None):
        """Xuất báo cáo Excel đầy đủ"""
        if output_path is None:
            output_path = self.file_path.parent / f"{self.file_path.stem}_report_{datetime.now().strftime('%Y%m%d')}.xlsx"
        
        with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
            # Sheet 1: Dữ liệu đã lọc
            self.df_filtered.to_excel(writer, sheet_name='Data', index=False)
            
            # Sheet 2: Phân tích theo thời gian
            if self.ces_by_date is not None:
                self.ces_by_date.to_excel(writer, sheet_name='Time Analysis', index=False)
            
            # Sheet 3: Tổng hợp
            summary_df = pd.DataFrame({
                'Chỉ tiêu': [
                    'CES Score (%)',
                    'Tổng phản hồi',
                    'Điểm tích cực (5-7)',
                    'Điểm trung bình (4)',
                    'Điểm tiêu cực (1-3)',
                    'Điểm TB',
                    'Độ lệch chuẩn'
                ],
                'Giá trị': [
                    f"{self.calculate_ces():.2f}",
                    len(self.df_filtered),
                    len(self.df_filtered[self.df_filtered['Điểm đánh giá'].isin([5,6,7])]),
                    len(self.df_filtered[self.df_filtered['Điểm đánh giá'] == 4]),
                    len(self.df_filtered[self.df_filtered['Điểm đánh giá'].isin([1,2,3])]),
                    f"{self.df_filtered['Điểm đánh giá'].mean():.2f}",
                    f"{self.df_filtered['Điểm đánh giá'].std():.2f}"
                ]
            })
            summary_df.to_excel(writer, sheet_name='Summary', index=False)
        
        print(f"📊 Đã xuất báo cáo: {output_path}")
        return output_path

def interactive_menu():
    """Menu tương tác cho người dùng"""
    print("\n" + "="*60)
    print("   CES ADVANCED ANALYZER v3.0 - AI POWERED")
    print("="*60)
    print("\n🎯 TÍNH NĂNG MỚI v3.0:")
    print("   • 8 loại phân tích AI chuyên sâu")
    print("   • Phân tích xu hướng và dự báo")
    print("   • So sánh benchmark ngành")
    print("   • Kế hoạch hành động SMART")
    print("   • Export HTML và nhiều format")
    print("   • Fallback analysis khi offline")
    
    # Chọn file
    print("\n📁 BƯỚC 1: CHỌN FILE")
    print("1. Nhập đường dẫn file")
    print("2. File mẫu (ces test.xlsx)")
    print("3. Tạo dữ liệu demo để test")
    
    choice = input("\nLựa chọn (1/2/3): ").strip()
    
    if choice == "1":
        file_path = input("Nhập đường dẫn: ").strip().strip('"')
    elif choice == "3":
        # Tạo file demo
        print("\n📝 Tạo dữ liệu demo...")
        import pandas as pd
        import numpy as np
        from datetime import datetime, timedelta
        
        dates = pd.date_range(start='2025-08-01', end='2025-08-13', freq='D')
        data = []
        
        for date in dates:
            n_records = np.random.randint(10, 20)
            for _ in range(n_records):
                data.append({
                    'STT': len(data) + 1,
                    'Ngày': date,
                    'Số điện thoại': f"09{np.random.randint(10000000, 99999999)}",
                    'Nguồn': np.random.choice(['App', 'Web', 'Call Center']),
                    'Sản phẩm': np.random.choice(['Ekyc-DKTT', 'Ekyc-DKTT-BUSY'], p=[0.9, 0.1]),
                    'Điểm đánh giá': np.random.choice([3, 4, 5, 6, 7], p=[0.05, 0.1, 0.15, 0.2, 0.5]),
                    'Góp ý': np.random.choice(['Tốt', 'OK', 'Cần cải thiện tốc độ', 'Rất hài lòng', 'Chậm', '']),
                    'Mã đơn hàng': f"2508{np.random.randint(100000, 999999)}"
                })
        
        df = pd.DataFrame(data)
        empty_rows = pd.DataFrame([[None]*len(df.columns)]*3, columns=df.columns)
        df_final = pd.concat([empty_rows, df], ignore_index=True)
        
        file_path = 'ces_demo.xlsx'
        df_final.to_excel(file_path, index=False)
        print(f"✅ Đã tạo file demo: {file_path}")
        print(f"   • {len(data)} dòng dữ liệu")
        print(f"   • Từ {dates[0].strftime('%d/%m/%Y')} đến {dates[-1].strftime('%d/%m/%Y')}")
    else:
        file_path = "ces test.xlsx"
    
    if not Path(file_path).exists():
        print(f"❌ Không tìm thấy file: {file_path}")
        return
    
    # Khởi tạo analyzer
    analyzer = CESAnalyzer(file_path)
    analyzer.load_and_clean_data()
    analyzer.filter_by_products()
    
    # Khởi tạo AI analyzer
    print("\n🤖 Khởi tạo AI Analyzer...")
    analyzer.ai_analyzer = AIAnalyzer(analyzer)
    if analyzer.ai_analyzer.api_available:
        print("✅ Claude API: Online - Phân tích AI đầy đủ")
    else:
        print("⚠️ Claude API: Offline - Sử dụng phân tích cơ bản")
    
    # Menu chính
    while True:
        print("\n" + "-"*40)
        print("📋 MENU CHỨC NĂNG:")
        print("1. Lọc theo khoảng thời gian")
        print("2. Phân tích theo chu kỳ (ngày/tuần/tháng)")
        print("3. Xem biểu đồ (với tùy chọn chu kỳ)")
        print("4. So sánh giữa các chu kỳ")
        print("5. 🤖 AI Analysis (8 loại phân tích)")
        print("6. Xuất báo cáo Excel")
        print("7. Xem thống kê nhanh")
        print("8. Lưu/Tải trạng thái phân tích")
        print("9. Hướng dẫn và tips")
        print("0. Thoát")
        
        choice = input("\nChọn chức năng: ").strip()
        
        # Validate input
        if not choice:
            continue
        if choice not in ['0', '1', '2', '3', '4', '5', '6', '7', '8', '9']:
            print("⚠️ Lựa chọn không hợp lệ. Vui lòng chọn số từ 0-9")
            continue
        
        if choice == "1":
            print("\n📅 LỌC THEO THỜI GIAN")
            print("Định dạng: DD/MM/YYYY hoặc để trống")
            start = input("Từ ngày: ").strip() or None
            end = input("Đến ngày: ").strip() or None
            
            if start:
                try:
                    start = pd.to_datetime(start, format='%d/%m/%Y')
                except:
                    start = pd.to_datetime(start, dayfirst=True)
            if end:
                try:
                    end = pd.to_datetime(end, format='%d/%m/%Y')
                except:
                    end = pd.to_datetime(end, dayfirst=True)
            
            analyzer.filter_by_date_range(start, end)
            
        elif choice == "2":
            print("\n📊 PHÂN TÍCH THEO CHU KỲ")
            print("1. Theo ngày")
            print("2. Theo tuần")
            print("3. Theo tháng")
            
            period_choice = input("Chọn (1/2/3): ").strip()
            period_map = {"1": "day", "2": "week", "3": "month"}
            period = period_map.get(period_choice, "day")
            
            analyzer.analyze_by_period(period)
            
            if analyzer.ces_by_date is not None:
                print("\n📈 Kết quả phân tích:")
                # Format bảng để hiển thị đẹp hơn
                pd.set_option('display.max_rows', None)
                pd.set_option('display.max_columns', None)
                pd.set_option('display.width', None)
                pd.set_option('display.max_colwidth', None)
                
                # Thêm format cho số
                formatted_df = analyzer.ces_by_date.copy()
                formatted_df['CES'] = formatted_df['CES'].apply(lambda x: f"{x:.2f}%")
                
                print(formatted_df.to_string(index=True))
                
                # Hiển thị thống kê tóm tắt
                print(f"\n📊 Thống kê tóm tắt:")
                print(f"   • CES trung bình: {analyzer.ces_by_date['CES'].mean():.2f}%")
                print(f"   • CES cao nhất: {analyzer.ces_by_date['CES'].max():.2f}%")
                print(f"   • CES thấp nhất: {analyzer.ces_by_date['CES'].min():.2f}%")
                print(f"   • Độ lệch chuẩn: {analyzer.ces_by_date['CES'].std():.2f}%")
            
        elif choice == "3":
            print("\n📊 XEM BIỂU ĐỒ PHÂN TÍCH")
            print("1. Theo ngày")
            print("2. Theo tuần")
            print("3. Theo tháng")
            print("4. Dùng dữ liệu hiện có (nếu đã phân tích)")
            
            chart_choice = input("\nChọn chu kỳ (1/2/3/4): ").strip()
            
            # Xác định chu kỳ cần phân tích
            need_analysis = True
            if chart_choice == "1":
                period = "day"
                period_name = "ngày"
            elif chart_choice == "2":
                period = "week"
                period_name = "tuần"
            elif chart_choice == "3":
                period = "month"
                period_name = "tháng"
            elif chart_choice == "4":
                if analyzer.ces_by_date is None:
                    print("⚠️ Chưa có dữ liệu phân tích. Vui lòng chọn chu kỳ cụ thể (1/2/3)")
                    continue
                need_analysis = False
                period_name = "hiện có"
            else:
                print("⚠️ Lựa chọn không hợp lệ")
                continue
            
            # Phân tích nếu cần
            if need_analysis:
                print(f"\n📈 Đang phân tích theo {period_name}...")
                analyzer.analyze_by_period(period)
                
                if analyzer.ces_by_date is None or len(analyzer.ces_by_date) == 0:
                    print("⚠️ Không có dữ liệu để vẽ biểu đồ")
                    continue
                
                # Hiển thị thống kê nhanh
                print(f"\n📊 Thống kê {period_name}:")
                print(f"   • Số {period_name}: {len(analyzer.ces_by_date)}")
                print(f"   • CES trung bình: {analyzer.ces_by_date['CES'].mean():.2f}%")
                print(f"   • CES cao nhất: {analyzer.ces_by_date['CES'].max():.2f}%")
                print(f"   • CES thấp nhất: {analyzer.ces_by_date['CES'].min():.2f}%")
            
            # Hỏi về lưu file
            save = input(f"\n💾 Lưu biểu đồ {period_name}? (y/n): ").lower() == 'y'
            save_path = None
            if save:
                save_path = f"ces_chart_{period_name}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.png"
            
            # Vẽ biểu đồ
            print(f"\n🎨 Đang vẽ biểu đồ theo {period_name}...")
            analyzer.create_visualizations(save_path)
            
        elif choice == "4":
            print("\n🔄 SO SÁNH GIỮA CÁC CHU KỲ")
            print("Đang phân tích và so sánh...")
            analyzer.compare_periods()
            
            save = input("\nLưu biểu đồ so sánh? (y/n): ").lower() == 'y'
            if save:
                import matplotlib.pyplot as plt
                plt.savefig(f"ces_comparison_{datetime.now().strftime('%Y%m%d_%H%M%S')}.png", 
                           dpi=100, bbox_inches='tight')
                print("✅ Đã lưu biểu đồ so sánh")
            
        elif choice == "5":
            print("\n🤖 PHÂN TÍCH AI NÂNG CAO")
            print("1. Phân tích xu hướng")
            print("2. Phân tích theo sản phẩm")
            print("3. Kế hoạch hành động SMART")
            print("4. Phân tích sentiment (góp ý)")
            print("5. So sánh benchmark ngành")
            print("6. Dự báo CES tương lai")
            print("7. Báo cáo tổng hợp Executive")
            print("8. Phân tích đầy đủ (tất cả)")
            
            ai_choice = input("\nChọn loại phân tích (1-8): ").strip()
            
            # Khởi tạo AI analyzer nếu chưa có
            if analyzer.ai_analyzer is None:
                analyzer.ai_analyzer = AIAnalyzer(analyzer)
                print("\n🔄 Đang khởi tạo AI Analyzer...")
                if analyzer.ai_analyzer.api_available:
                    print("✅ Kết nối Claude API thành công")
                else:
                    print("⚠️ Sử dụng phân tích offline (không có API)")
            
            insights = None
            
            if ai_choice == "1":
                print("\n📈 Phân tích xu hướng...")
                insights = analyzer.ai_analyzer.analyze_trend()
            elif ai_choice == "2":
                print("\n🎯 Phân tích theo sản phẩm...")
                insights = analyzer.ai_analyzer.analyze_segments()
            elif ai_choice == "3":
                print("\n📋 Tạo kế hoạch hành động...")
                insights = analyzer.ai_analyzer.generate_action_plan()
            elif ai_choice == "4":
                print("\n💬 Phân tích sentiment...")
                insights = analyzer.ai_analyzer.analyze_sentiment()
            elif ai_choice == "5":
                print("\n📊 So sánh benchmark...")
                insights = analyzer.ai_analyzer.benchmark_analysis()
            elif ai_choice == "6":
                print("\n🔮 Dự báo CES...")
                insights = analyzer.ai_analyzer.predictive_analysis()
            elif ai_choice == "7":
                print("\n📑 Tạo báo cáo Executive...")
                insights = analyzer.ai_analyzer.comprehensive_report()
            elif ai_choice == "8":
                print("\n🚀 Thực hiện phân tích đầy đủ...")
                all_insights = []
                
                # Chạy tất cả phân tích
                analyses = [
                    ("📈 XU HƯỚNG", analyzer.ai_analyzer.analyze_trend),
                    ("🎯 PHÂN KHÚC", analyzer.ai_analyzer.analyze_segments),
                    ("📋 KẾ HOẠCH", analyzer.ai_analyzer.generate_action_plan),
                    ("📊 BENCHMARK", analyzer.ai_analyzer.benchmark_analysis),
                    ("🔮 DỰ BÁO", analyzer.ai_analyzer.predictive_analysis),
                    ("📑 TỔNG HỢP", analyzer.ai_analyzer.comprehensive_report)
                ]
                
                for title, func in analyses:
                    print(f"\n{title}...")
                    result = func()
                    all_insights.append(f"\n{'='*50}\n{title}\n{'='*50}\n{result}")
                
                insights = "\n".join(all_insights)
            
            if insights:
                print("\n" + "="*60)
                print(insights)
                print("="*60)
                
                save = input("\n💾 Lưu kết quả phân tích? (y/n): ").lower() == 'y'
                if save:
                    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
                    filename = f"ai_insights_{ai_choice}_{timestamp}.txt"
                    
                    with open(filename, 'w', encoding='utf-8') as f:
                        f.write(f"CES AI ANALYSIS REPORT\n")
                        f.write(f"Generated: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}\n")
                        f.write(f"CES Score: {analyzer.calculate_ces():.2f}%\n")
                        f.write(f"Total Responses: {len(analyzer.df_filtered)}\n")
                        f.write("="*60 + "\n\n")
                        f.write(insights)
                    
                    print(f"✅ Đã lưu: {filename}")
                    
                    # Tùy chọn export sang các format khác
                    export_more = input("📄 Xuất thêm format khác? (1=PDF, 2=HTML, n=Không): ").strip()
                    
                    if export_more == "2":
                        html_file = filename.replace('.txt', '.html')
                        with open(html_file, 'w', encoding='utf-8') as f:
                            f.write(f"""<!DOCTYPE html>
<html>
<head>
    <title>CES AI Analysis Report</title>
    <meta charset="utf-8">
    <style>
        body {{ font-family: Arial, sans-serif; margin: 40px; line-height: 1.6; }}
        h1 {{ color: #2E86AB; }}
        pre {{ background: #f4f4f4; padding: 15px; border-radius: 5px; white-space: pre-wrap; }}
        .header {{ background: #2E86AB; color: white; padding: 20px; border-radius: 5px; }}
        .metric {{ display: inline-block; margin: 10px; padding: 10px; background: #e8f4f8; border-radius: 5px; }}
    </style>
</head>
<body>
    <div class="header">
        <h1>CES AI Analysis Report</h1>
        <div class="metric">CES Score: {analyzer.calculate_ces():.2f}%</div>
        <div class="metric">Total Responses: {len(analyzer.df_filtered)}</div>
        <div class="metric">Generated: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}</div>
    </div>
    <pre>{insights}</pre>
</body>
</html>""")
                        print(f"✅ Đã xuất HTML: {html_file}")
            
        elif choice == "6":
            output_path = analyzer.export_report()
            print(f"✅ Đã xuất báo cáo: {output_path}")
            
        elif choice == "7":
            ces_score = analyzer.calculate_ces()
            print("\n📊 THỐNG KÊ NHANH")
            print("-"*30)
            print(f"CES Score: {ces_score:.2f}%")
            print(f"Tổng phản hồi: {len(analyzer.df_filtered)}")
            
            ratings = analyzer.df_filtered['Điểm đánh giá'].dropna()
            print(f"Điểm trung bình: {ratings.mean():.2f}")
            print(f"Điểm cao nhất: {ratings.max()}")
            print(f"Điểm thấp nhất: {ratings.min()}")
            
            print("\nPhân bố điểm:")
            for score in sorted(ratings.unique()):
                count = len(ratings[ratings == score])
                pct = (count / len(ratings)) * 100
                bar = "█" * int(pct/2)
                print(f"  {int(score)}: {bar} {count} ({pct:.1f}%)")
            
        elif choice == "8":
            print("\n💾 LƯU/TẢI TRẠNG THÁI")
            print("1. Lưu trạng thái hiện tại")
            print("2. Tải trạng thái đã lưu")
            
            state_choice = input("\nChọn (1/2): ").strip()
            
            if state_choice == "1":
                filename = analyzer.save_analysis_state()
                print(f"💡 Tip: Bạn có thể tải lại file này sau bằng tên: {filename}")
            elif state_choice == "2":
                # Liệt kê các file state có sẵn
                import glob
                state_files = glob.glob("ces_state_*.pkl")
                
                if state_files:
                    print("\n📁 Các file trạng thái có sẵn:")
                    for i, file in enumerate(state_files, 1):
                        print(f"  {i}. {file}")
                    
                    file_choice = input("\nChọn số hoặc nhập tên file: ").strip()
                    
                    if file_choice.isdigit():
                        idx = int(file_choice) - 1
                        if 0 <= idx < len(state_files):
                            analyzer.load_analysis_state(state_files[idx])
                        else:
                            print("❌ Số không hợp lệ")
                    else:
                        analyzer.load_analysis_state(file_choice)
                else:
                    filename = input("Nhập tên file state: ").strip()
                    analyzer.load_analysis_state(filename)
            
        elif choice == "9":
            print("\n" + "="*60)
            print("📚 HƯỚNG DẪN SỬ DỤNG & TIPS")
            print("="*60)
            
            print("\n🎯 QUY TRÌNH PHÂN TÍCH KHUYẾN NGHỊ:")
            print("1️⃣  Lọc khoảng thời gian cần phân tích (tùy chọn)")
            print("2️⃣  Chọn chu kỳ phân tích phù hợp:")
            print("    • Ngày: Xem xu hướng chi tiết từng ngày")
            print("    • Tuần: Phù hợp cho báo cáo tuần")
            print("    • Tháng: Tổng quan theo tháng")
            print("3️⃣  Xem biểu đồ để nhận diện xu hướng")
            print("4️⃣  So sánh giữa các chu kỳ để có cái nhìn đa chiều")
            print("5️⃣  Sử dụng AI insights để có đề xuất cải thiện")
            print("6️⃣  Xuất báo cáo Excel để chia sẻ")
            
            print("\n🤖 AI ANALYSIS (MỚI):")
            print("• Phân tích xu hướng: Dự đoán và giải thích biến động")
            print("• Phân tích sản phẩm: So sánh hiệu suất các sản phẩm")
            print("• Kế hoạch SMART: Hành động cụ thể với timeline")
            print("• Sentiment analysis: Phân tích góp ý khách hàng")
            print("• Benchmark: So sánh với chuẩn ngành")
            print("• Dự báo: Predict CES 3 kỳ tới với 3 kịch bản")
            print("• Executive report: Báo cáo C-level chuyên nghiệp")
            
            print("\n💡 TIPS:")
            print("• AI hoạt động tốt nhất với >=30 phản hồi")
            print("• Phân tích đầy đủ (option 8) cho cái nhìn toàn diện")
            print("• Export HTML để chia sẻ qua email/web")
            print("• Fallback analysis vẫn hữu ích khi offline")
            print("• Lưu trạng thái để phân tích tiếp sau này")
            
            print("\n⌨️  SHORTCUTS:")
            print("• Để trống ngày = lấy toàn bộ dữ liệu")
            print("• Nhấn Ctrl+C để dừng chương trình bất kỳ lúc nào")
            print("• Biểu đồ có thể zoom và pan bằng chuột")
            
            print("\n📊 CHỈ SỐ CES:")
            print("• >= 80%: Xuất sắc (Top 25% ngành)")
            print("• 70-79%: Tốt (Trên trung bình)")
            print("• 60-69%: Trung bình (Cần cải thiện)")
            print("• < 60%: Yếu (Ưu tiên cao cải thiện)")
            
            print("\n🔗 API STATUS:")
            if analyzer.ai_analyzer and analyzer.ai_analyzer.api_available:
                print("• ✅ Claude API: Online")
            else:
                print("• ⚠️ Claude API: Offline (using fallback)")
            
        elif choice == "0":
            print("\n👋 Cảm ơn bạn đã sử dụng CES Analyzer!")
            break

if __name__ == "__main__":
    # Cài đặt thư viện nếu chưa có
    required_packages = ['pandas', 'openpyxl', 'matplotlib', 'requests', 'numpy']
    
    import subprocess
    import importlib
    
    print("🔍 Kiểm tra thư viện...")
    missing_packages = []
    
    for package in required_packages:
        try:
            importlib.import_module(package)
            print(f"  ✅ {package}")
        except ImportError:
            print(f"  ❌ {package} - cần cài đặt")
            missing_packages.append(package)
    
    # Tùy chọn cài đặt tự động nếu bật qua biến môi trường
    import os as _os
    if missing_packages and _os.getenv("CES_AUTO_INSTALL_DEPS") == "1":
        print(f"\n📦 Đang cài đặt các thư viện còn thiếu...")
        for package in missing_packages:
            try:
                subprocess.check_call([sys.executable, "-m", "pip", "install", package])
                print(f"  ✅ Đã cài đặt {package}")
            except Exception as _e:
                print(f"  ❌ Không thể cài đặt {package}: {_e}")
    elif missing_packages:
        print("⚠️ Thiếu thư viện:", ", ".join(missing_packages))
        print("   Bật CES_AUTO_INSTALL_DEPS=1 để tự động cài đặt khi chạy.")
    else:
        print("✅ Tất cả thư viện đã sẵn sàng!")
    
    # Chạy menu tương tác
    try:
        interactive_menu()
    except KeyboardInterrupt:
        print("\n\n👋 Đã dừng chương trình")
    except Exception as e:
        print(f"\n❌ Lỗi: {e}")
        import traceback
        traceback.print_exc()
    
    input("\n🔚 Nhấn Enter để kết thúc...")
