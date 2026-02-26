# Goal System

Hệ thống đánh giá OKR và chấm điểm tự động sử dụng Base Goal API và Groq AI.

## Cấu trúc thư mục

- `goal_new.py`: Script chính để xử lý dữ liệu và tạo báo cáo Excel.
- `main.py`: Script để đồng bộ check-in từ Goal về Base Table và chấm điểm bằng AI.
- `excel_generator.py`: Module hỗ trợ tạo file Excel.
- `table_client.py`: Module client để tương tác với Base Table.
- `link_kr_wework.py`: Script hỗ trợ liên kết KR với WeWork (dựa trên file JSON).
- `debug_kr.py`: Script debug cho KR.
- `goal_data.csv`: File dữ liệu mapping hoặc cấu hình bổ sung.
- `kr_wework_links.json`: Dữ liệu liên kết KR - WeWork.
- `.env`: Chứa các biến môi trường và token truy cập (API Keys).

## Cài đặt

1.  Cài đặt Python (phiên bản 3.8+ khuyến nghị).
2.  Cài đặt các thư viện cần thiết:
    ```bash
    pip install -r requirements.txt
    ```

## Cấu hình

File `.env` chứa các thông tin quan trọng:

- `GOAL_ACCESS_TOKEN`: Token truy cập Base Goal.
- `ACCOUNT_ACCESS_TOKEN`: Token truy cập Base Account.
- `TABLE_ACCESS_TOKEN`: Token truy cập Base Table.
- `GROQ_API_KEY`: API Key cho Groq AI.

Đảm bảo file `.env` nằm cùng thư mục với các script khi chạy.

## Sử dụng

### 1. Tạo báo cáo Excel (`goal_new.py`)

Script này sẽ lấy dữ liệu từ Base Goal, tính toán điểm và tạo file Excel đánh giá.

```bash
python goal_new.py
```

(Có thể cần tham số bổ sung tùy vào cách script được viết, ví dụ `--cycle`)

### 2. Đồng bộ và Chấm điểm AI (`main.py`)

Script này đồng bộ check-in mới nhất về Base Table và sử dụng AI để chấm điểm nội dung.

```bash
python main.py --cycle "Q1/2026"
```

Thay `Q1/2026` bằng tên chu kỳ bạn muốn xử lý.

## Lưu ý

- Script sử dụng timezone `Asia/Ho_Chi_Minh`.
- Kết quả Excel sẽ được lưu tại thư mục chạy hoặc đường dẫn được cấu hình trong code.
