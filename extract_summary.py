#!/usr/bin/env python3
# -*- coding: utf-8 -*-

from docx import Document
import json

def extract_document_content(docx_path):
    """Extract all text content from DOCX file"""
    doc = Document(docx_path)
    
    content = {
        "title": "",
        "chapters": [],
        "full_text": []
    }
    
    current_chapter = None
    
    for para in doc.paragraphs:
        text = para.text.strip()
        if not text:
            continue
            
        content["full_text"].append(text)
        
        # Detect chapters
        if "CHƯƠNG" in text.upper() or "LỜI MỞ ĐẦU" in text.upper() or "KẾT LUẬN" in text.upper():
            if current_chapter:
                content["chapters"].append(current_chapter)
            current_chapter = {
                "title": text,
                "content": []
            }
        elif current_chapter:
            current_chapter["content"].append(text)
    
    if current_chapter:
        content["chapters"].append(current_chapter)
    
    return content

def create_powerpoint_summary(content):
    """Create a 15-slide summary structure"""
    
    summary = {
        "slides": [
            {
                "slide_number": 1,
                "title": "HỆ THỐNG TRỢ LỰC LÁI ĐIỆN (EPS)",
                "subtitle": "Nghiên cứu trên xe Kia Morning 2014",
                "content": [
                    "Trường Đại học Phan Thiết",
                    "Khoa Kỹ thuật Công nghệ",
                    "Nhóm 5 - K14OTO"
                ]
            },
            {
                "slide_number": 2,
                "title": "TỔNG QUAN ĐỀ TÀI",
                "content": [
                    "Mục tiêu: Nghiên cứu hệ thống trợ lực lái điện EPS",
                    "Đối tượng: Xe Kia Morning 2014",
                    "Phương pháp: Nghiên cứu lý thuyết và thực hành",
                    "Ý nghĩa: Hiểu rõ công nghệ trợ lực lái hiện đại"
                ]
            },
            {
                "slide_number": 3,
                "title": "HỆ THỐNG LÁI Ô TÔ - TỔNG QUAN",
                "content": [
                    "Công dụng: Điều khiển hướng chuyển động của xe",
                    "Yêu cầu: An toàn, chính xác, nhẹ nhàng",
                    "Phân loại:",
                    "  - Lái cơ khí thông thường",
                    "  - Lái trợ lực thủy lực (HPS)",
                    "  - Lái trợ lực điện (EPS)"
                ]
            },
            {
                "slide_number": 4,
                "title": "HỆ THỐNG TRỢ LỰC LÁI ĐIỆN (EPS)",
                "content": [
                    "Định nghĩa: Electric Power Steering",
                    "Ưu điểm:",
                    "  - Tiết kiệm nhiên liệu (không dùng bơm thủy lực)",
                    "  - Trợ lực linh hoạt theo tốc độ",
                    "  - Thân thiện môi trường",
                    "  - Bảo dưỡng đơn giản hơn"
                ]
            },
            {
                "slide_number": 5,
                "title": "PHÂN LOẠI HỆ THỐNG EPS",
                "content": [
                    "1. C-EPS (Column EPS): Trợ lực tại cột lái",
                    "2. P-EPS (Pinion EPS): Trợ lực tại bánh răng",
                    "3. DP-EPS (Dual Pinion): Hai bánh răng",
                    "4. RP-EPS (Rack Parallel): Trợ lực song song thanh răng",
                    "",
                    "Kia Morning 2014 sử dụng: C-EPS"
                ]
            },
            {
                "slide_number": 6,
                "title": "CẤU TẠO HỆ THỐNG EPS",
                "content": [
                    "Các thành phần chính:",
                    "1. Động cơ điện DC (Motor)",
                    "2. Cảm biến mô-men xoắn (Torque Sensor)",
                    "3. Cảm biến tốc độ xe (Vehicle Speed Sensor)",
                    "4. Cảm biến tốc độ đánh lái (Steering Angle Sensor)",
                    "5. Bộ điều khiển ECU EPS",
                    "6. Cơ cấu lái cơ khí"
                ]
            },
            {
                "slide_number": 7,
                "title": "ĐỘNG CƠ ĐIỆN TRỢ LỰC",
                "content": [
                    "Loại: Động cơ DC không chổi than (Brushless DC)",
                    "Chức năng: Tạo lực trợ giúp đánh lái",
                    "Đặc điểm:",
                    "  - Công suất phù hợp với xe nhỏ",
                    "  - Điều khiển chính xác bằng PWM",
                    "  - Phản ứng nhanh",
                    "  - Tuổi thọ cao"
                ]
            },
            {
                "slide_number": 8,
                "title": "CẢM BIẾN MÔ-MEN XOẮN",
                "content": [
                    "Chức năng: Đo lực tác động lên vô lăng",
                    "Các loại:",
                    "  - Cảm biến từ trở (Magnetoresistive)",
                    "  - Cảm biến quang học (Optical)",
                    "  - Cảm biến điện từ (Electromagnetic)",
                    "",
                    "Tín hiệu đầu ra: Điện áp tương ứng mô-men xoắn"
                ]
            },
            {
                "slide_number": 9,
                "title": "BỘ ĐIỀU KHIỂN ECU EPS",
                "content": [
                    "Chức năng chính:",
                    "  - Nhận tín hiệu từ các cảm biến",
                    "  - Tính toán lực trợ cần thiết",
                    "  - Điều khiển động cơ điện",
                    "  - Chẩn đoán lỗi hệ thống",
                    "  - Giao tiếp với ECU động cơ qua CAN Bus"
                ]
            },
            {
                "slide_number": 10,
                "title": "NGUYÊN LÝ HOẠT ĐỘNG",
                "content": [
                    "1. Lái xe đánh lái → Cảm biến mô-men phát hiện",
                    "2. ECU nhận tín hiệu mô-men + tốc độ xe",
                    "3. ECU tính toán lực trợ tối ưu",
                    "4. ECU điều khiển động cơ điện",
                    "5. Động cơ tạo lực trợ giúp đánh lái",
                    "",
                    "Lực trợ giảm khi tốc độ tăng (an toàn)"
                ]
            },
            {
                "slide_number": 11,
                "title": "SƠ ĐỒ MẠCH ĐIỆN EPS",
                "content": [
                    "Nguồn điện: 12V từ ắc quy",
                    "Cầu chì bảo vệ: 80A",
                    "Rơ le điều khiển: IG relay",
                    "Kết nối:",
                    "  - CAN Bus với ECU động cơ",
                    "  - Tín hiệu tốc độ xe",
                    "  - Đèn cảnh báo trên táp-lô"
                ]
            },
            {
                "slide_number": 12,
                "title": "BẢO DƯỠNG HỆ THỐNG EPS",
                "content": [
                    "Kiểm tra định kỳ:",
                    "  - Độ rơ vô lăng (< 30mm)",
                    "  - Đầu thanh nối lái",
                    "  - Áp suất lốp",
                    "  - Góc đặt bánh xe (camber, caster, toe)",
                    "  - Mô-men xiết bu lông",
                    "  - Kiểm tra mã lỗi bằng máy chẩn đoán"
                ]
            },
            {
                "slide_number": 13,
                "title": "SỰ CỐ THƯỜNG GẶP",
                "content": [
                    "1. Tay lái nặng:",
                    "   - Lỗi cảm biến, động cơ, ECU",
                    "   - Áp suất lốp thấp",
                    "2. Độ trả lái kém: Góc đặt bánh xe sai",
                    "3. Vô lăng rơ: Đầu thanh nối lỏng",
                    "4. Tiếng kêu: Ổ bi cột lái hỏng",
                    "5. Đèn cảnh báo sáng: Lỗi hệ thống"
                ]
            },
            {
                "slide_number": 14,
                "title": "XU HƯỚNG PHÁT TRIỂN",
                "content": [
                    "Công nghệ hiện tại:",
                    "  - EPS thế hệ mới với AI",
                    "  - Tích hợp hệ thống ADAS",
                    "  - Lái tự động (Autonomous Driving)",
                    "  - Steer-by-Wire (lái điện tử hoàn toàn)",
                    "",
                    "Xu hướng: Thay thế hoàn toàn HPS"
                ]
            },
            {
                "slide_number": 15,
                "title": "KẾT LUẬN",
                "content": [
                    "Kết quả đạt được:",
                    "  - Hiểu rõ cấu tạo, nguyên lý EPS",
                    "  - Nắm vững quy trình bảo dưỡng",
                    "  - Chẩn đoán và xử lý sự cố",
                    "",
                    "Ý nghĩa: Nâng cao kiến thức công nghệ ô tô hiện đại",
                    "",
                    "Cảm ơn quý thầy cô và các bạn đã lắng nghe!"
                ]
            }
        ]
    }
    
    return summary

# Main execution
if __name__ == "__main__":
    docx_path = "/vercel/sandbox/uploads/NHÓM 5 BÀI CUỐI KỲ NGHIÊN CỨU HỆ THỐNG EPS TRÊN XE KIA MORNING 2014.docx"
    
    print("Đang trích xuất nội dung từ file DOCX...")
    content = extract_document_content(docx_path)
    
    print(f"Đã trích xuất {len(content['chapters'])} chương")
    print(f"Tổng số đoạn văn: {len(content['full_text'])}")
    
    print("\nĐang tạo bản tóm tắt 15 trang PowerPoint...")
    summary = create_powerpoint_summary(content)
    
    # Save to JSON
    output_path = "/vercel/sandbox/powerpoint_summary.json"
    with open(output_path, 'w', encoding='utf-8') as f:
        json.dump(summary, f, ensure_ascii=False, indent=2)
    
    print(f"\nĐã lưu bản tóm tắt vào: {output_path}")
    
    # Print summary
    print("\n" + "="*80)
    print("TÓM TẮT NỘI DUNG 15 TRANG POWERPOINT")
    print("="*80)
    
    for slide in summary["slides"]:
        print(f"\n--- SLIDE {slide['slide_number']}: {slide['title']} ---")
        if 'subtitle' in slide:
            print(f"Phụ đề: {slide['subtitle']}")
        print("\nNội dung:")
        for item in slide['content']:
            print(f"  {item}")
    
    print("\n" + "="*80)
    print("Hoàn thành!")
