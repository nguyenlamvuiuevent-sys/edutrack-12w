# EduTrack 12W — 12-Week Study Tracker

Ứng dụng web theo dõi kế hoạch học tập 12 tuần thiết kế theo phong cách **Eduplex Dashboard** (3 cột: Dark Sidebar `#141519`, Light Workspace `#F7F8FA`, điểm nhấn xanh lime `#BEF264`, font `Plus Jakarta Sans`), đồng bộ 2 chiều trực tiếp với **Google Sheets** qua Apps Script (`SyncAPI.gs`).

## Tính năng chính
- **Tổng quan (Dashboard):** 4 thẻ chỉ số nhanh, biểu đồ cột hoạt động 12 tuần (cột nổi bật màu lime + tooltip nổi màu tối), danh sách mục tiêu tuần tick trực tiếp, tiến độ 3 Goal cốt lõi kèm vòng tròn `%` và badge trạng thái pastel.
- **Hôm nay & Nhật ký:** Checklist thói quen nhỏ, dời việc sang ngày mai bằng 1 bấm, gắn link tài liệu, chấm trạng thái (`Hoàn Thành` / `Dời` / `Bỏ Lỡ`) và nhật ký cuối ngày.
- **Ma trận 12 tuần (Plan → Reality):** Đổi ngày bắt đầu (`B1`) tự nhảy cả 12 tuần, đẩy Plan tuần sang lịch ngày, thêm/xóa đầu việc, tự tính `% Thực thi` theo mục tiêu `≥ 85%`.
- **Lịch tháng & Mini Calendar:** Theo dõi số ngày kiên trì trong tháng, bấm vào bất kỳ ngày nào để mở ngăn kéo chỉnh sửa nhanh.
- **Tiện ích cột phải:** Đồng hồ học tập trung trong banner tối màu (preset `30p Parroto`, `25p Pomodoro`, `10p Thuyết trình`, `5p Quay video`), lịch mini highlight ngày đang chọn bằng vòng tròn lime và danh sách tác vụ nhanh.
- **Đồng bộ 2 chiều Google Sheets:** Tự động đọc/ghi về đúng ô trên Sheet qua [SyncAPI.gs](./SyncAPI.gs) mà không ảnh hưởng script `onEdit` hay công thức sẵn có.

## Triển khai lên Vercel (0 cấu hình)
1. Kết nối repository này trên [Vercel](https://vercel.com/new).
2. Framework Preset: **Other** (Static HTML), Output Directory: mặc định (`.`) → bấm **Deploy**.
3. Dán `SyncAPI.gs` vào *Google Sheet → Extensions → Apps Script*, Deploy làm Web App (`Execute as: Me`, `Who has access: Anyone`), sau đó dán URL Web App vào nút **Kết nối Sheet** trên web.
