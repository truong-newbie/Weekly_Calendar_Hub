# Calendar-Coach — Lịch Tuần 2 Tầng (Macro Calendar + Eisenhower Q1–Q4, 0 đồng)

Bot Telegram độc lập + Google Sheet (`Weekly_Calendar_Hub`, dựng **4 tab đẹp bằng 1 nút bấm**) giúp giải quyết trọn vẹn 3 nỗi đau của lịch tuần:
1. **Không phải kéo-thả lặp lại mỗi tuần:** Gõ `clone` → nhân bản lịch tuần sau trong 3 giây, **xóa sạch `description` cũ 100%**, tự chống trùng.
2. **Hết cảnh ngồi vào khối `Đi làm` mà không biết làm gì trước:** Nhắn việc ngày theo **Ma trận Eisenhower (`hl`, `q1`, `q2`, `q3`, `q4`)** → bot tự chèn checklist gọn vào phần **Ghi chú (`description`) của khối lớn tương ứng** trên Google Calendar (giữ nguyên link họp gốc ngoài cặp marker!).
3. **Vỡ lịch giữa tuần không bỏ ngang:** Nhắn `doi 14h-16h` hoặc `san` → tự dời block bị đè vào khe trống gần nhất (hoặc thu về mức sàn **15 phút**), **cấm tuyệt đối** đụng lịch `Important` / `Classroom`, và ghi lại vào **`DriftLog`** để cuối tuần biết khung giờ nào hay vỡ nhất.

---

## Cài đặt trong 3 bước (~2 phút, không cần biết code)

### Bước 1 — Tạo Bot Telegram mới (30 giây)
1. Mở Telegram → tìm **`@BotFather`** → nhắn `/newbot` → đặt tên & username → copy **`CAL_BOT_TOKEN`**.
2. Bấm **Start** vào bot vừa tạo → nhắn **`hi`**. *(Không cần tự tìm Chat ID — code sẽ tự lấy giúp bạn!)*

### Bước 2 — Tạo Google Sheet & Dán đúng 1 file `Code.gs` (1 phút)
1. Tạo 1 **Google Trang tính trắng** mới (đặt tên vd: `Weekly_Calendar_Hub`) → vào **Tiện ích mở rộng → Apps Script**.
2. Mở file [Code.gs (tải bản Raw trực tiếp)](https://raw.githubusercontent.com/truong-newbie/Weekly_Calendar_Hub/main/apps-script/Code.gs) → **`Ctrl + A` → `Ctrl + C`** *(đừng bôi đen thủ công trên GitHub)* → dán đè vào **`Mã.gs`** → **`Ctrl + S`**.
3. Vào **Cài đặt dự án (bánh răng) → Thuộc tính của tập lệnh**, thêm **duy nhất 1 dòng**:
   - `CAL_BOT_TOKEN` = *(token bot từ `@BotFather`)*

### Bước 3 — Bấm **Chạy** đúng 1 lần (`setupAll`) (30 giây)
1. Quay lại **`< >` (Trình biên tập)** → hàm **`setupAll`** đã được chọn sẵn ở đầu file → bấm **Chạy** (cấp quyền 1 lần).
2. Tự động hoàn tất cả 4 việc: **dựng đủ 4 tab đẹp + biểu đồ**, **tự tìm & lưu `TELEGRAM_CHAT_ID`**, **bật Polling 1 phút/lần**, và **bật nhắc Shut-down `21:00`**!

---

## (Khuyên dùng) Bật Bảng Eisenhower 4 ô (Web App)
1. Trong Apps Script, bấm **Triển khai → Tùy chọn triển khai mới → Ứng dụng web**.
2. Chọn **Thực thi dưới dạng:** *Tôi* · **Ai có quyền truy cập:** *Chỉ mình tôi* → bấm **Triển khai**.
3. Lưu link Web App ra bookmark / màn hình chính: tối hôm trước gõ việc vào 4 ô **Q1–Q4** → bấm **🚀 Đẩy sang Calendar** (hoặc **🧹 Reset bảng**, **→ Sang mai** cho việc sót hôm nay!).

> **Tùy chọn nâng cấp:** Thêm **`LLM_API_KEY`** *(Gemini API key)* trong **Thuộc tính của tập lệnh** nếu muốn phân loại câu việc tự nhiên không cần tiền tố `q1..q4`.

---

## Bảng lệnh Telegram hàng ngày
| Lệnh | Tác dụng |
| :--- | :--- |
| `hl Hoàn thành báo cáo @đi làm` | Chốt **1 Highlight** hôm nay + đưa lên dòng đầu ghi chú khối `Đi làm` |
| `q1 Fix lỗi login @đi làm` | Việc **Quan trọng + Gấp** (cảnh báo mềm nếu Q1+Q2 > 4 việc) |
| `q2 Học JOIN SQL` | Việc **Quan trọng + Chưa gấp** (tự tìm khối lớn phù hợp trong ngày) |
| `q3 Trả lời mail` | Việc **Gấp + Không quan trọng** (gom batch cuối ca) |
| `q4 Lướt mạng` | Đưa vào **Danh sách KHÔNG làm** (không nhét lên Calendar) |
| `today` · `con` · `mai` | Xem việc hôm nay / **chỉ việc chưa xong** / **kế hoạch ngày mai** |
| `mai q1 Gửi slide @đi làm` | Lên việc trước cho **ngày mai** (ghim thẳng vào khối ngày mai) |
| `xong` / `xong 3` | Đánh dấu hoàn thành Highlight / dòng `#3` & cập nhật dấu `✅` trên Calendar |
| `clone` | Nhân bản lịch tuần sau (**`description = ""`**, chống trùng, bỏ qua `Important`/`Classroom`) |
| `doi 14h-16h` | Chữa lành lịch khi kẹt — tự dời block bị đè vào khe trống + ghi `DriftLog` |
| `san` / `san 15` | Thu block sắp tới về mức sàn **15 phút** chống đứt mạch |
| `be <lý do>` / `drift` | Ghi nhận vỡ lịch thủ công & xem báo cáo 7 ngày (khung giờ hay vỡ nhất) |

### Bước 5 — (Tùy chọn) Bật Bảng Eisenhower 4 ô trực quan (Web App)
1. Trong Apps Script, bấm **Triển khai → Tùy chọn triển khai mới → Ứng dụng web**.
2. Chọn: **Thực thi dưới dạng:** *Tôi* · **Ai có quyền truy cập:** *Chỉ mình tôi* → bấm **Triển khai**.
3. Lưu link Web App đó ra bookmark/màn hình chính: tối hôm trước mở ra gõ việc vào 4 ô **Q1–Q4** → bấm **🚀 Đẩy sang Calendar** (hoặc **🧹 Reset bảng**, **→ Sang mai** cho việc sót hôm nay!).

> **Phân vai thông báo chuẩn:** Giao báo thức đúng từng phút cho **Google Calendar gốc** (`10 phút trước`), còn Telegram chỉ lo tương tác & nhắc Shut-down `21:00`.

## License
[MIT](./LICENSE)
