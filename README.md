# FBO_CreateUser – Tạo thông tin người dùng FBO/FAW

Tool WinForms (C#, .NET Framework 4.5+) đọc danh sách user từ file Excel và hiển thị để chọn quyền ADMIN trước khi tạo user.

## Build ra file .exe
1. Chạy `build.bat` (double-click). Không cần Visual Studio – dùng `csc.exe` có sẵn trong Windows.
2. File `FBO_CreateUser.exe` được tạo ngay trong thư mục này, cạnh file Excel `Mau_Excel_Tao_User.xlsx` – tool tự đọc file Excel này khi mở.

## Sử dụng
1. Điền file Excel (mẫu: `Mau_Excel_Tao_User.xlsx`, dòng 1 của mỗi sheet là tiêu đề), lưu lại:
   - Sheet **Người dùng**: Tên đăng nhập, Họ tên, SĐT, Email, **Mã nhóm** (nhiều nhóm cách nhau dấu phẩy, có thể để trống).
   - Sheet **Nhóm**: Mã nhóm, Tên nhóm (mỗi nhóm khai báo 1 lần). Tool nhận sheet nào có tên chứa "Nhóm"/"Group".
2. Chạy `FBO_CreateUser.exe`.
3. Trên giao diện:
   - Ô Server tự liệt kê các SQL Server cài trên máy (nút ↻ để dò thêm trong mạng LAN). Chọn kiểu xác thực, tên đăng nhập / mật khẩu SQL → **Kiểm tra kết nối** (tải danh sách database vào 2 ô bên dưới).
   - Chọn/nhập **Database Sys** và **Database App**.
   - Danh sách user trong Excel tự hiện ở lưới (đủ các cột trong file + cột **ADMIN** có dấu tick).
     Tool tự lấy file lần trước, hoặc file `.xlsx` đầu tiên nằm cạnh file `.exe`; có thể **Chọn file...** / **Tải lại** sau khi sửa Excel.
   - Dòng lỗi (thiếu/trùng tên đăng nhập, quá độ dài...) được tô đỏ, lý do ở cột **Kết quả**.
4. Bấm **Tạo user**:
   - Mỗi user: nếu chưa có trong `userinfo` thì gọi `FastBusiness$System$CreateUser` + `UpdatePassword` (mật khẩu 12341234), giống `Script_Create_Users.sql`.
   - Sau đó (chạy trong 1 transaction, lỗi thì hoàn tác cả phần này):
     ```sql
     -- #USERS = toàn bộ user trong Excel + cờ ADMIN (tool tự đưa vào)
     -- User có tick ADMIN:
     UPDATE u SET admin = 1 FROM [Sys].dbo.userinfo  u JOIN #USERS a ON a.UserName = u.name WHERE a.IsAdmin = 1
     UPDATE u SET admin = 1 FROM [Sys].dbo.userinfo2 u JOIN #USERS a ON a.UserName = u.name WHERE a.IsAdmin = 1
     -- Mọi user: quyền trên tất cả đơn vị đang dùng
     INSERT INTO [App].dbo.sysunitrights (user_id, ma_dvcs, r_new, r_edit, r_del, r_access)
     SELECT b.id, d.ma_dvcs, 1, 1, 1, 1
     FROM #USERS a
     JOIN [Sys].dbo.userinfo b ON b.name = a.UserName
     CROSS JOIN [App].dbo.dmdvcs d
     WHERE d.status = '1'
       AND NOT EXISTS (SELECT 1 FROM [App].dbo.sysunitrights r WHERE r.user_id = b.id AND r.ma_dvcs = d.ma_dvcs)
     ```
   - `vsysunitrights`: nếu là **bảng** thì tool chép đúng theo `sysunitrights`
     (id, name, comment, user_yn, ma_dvcs, r_new, r_edit, r_del, r_access), xóa các dòng `ma_dvcs` NULL của các user này
     và sửa dòng có giá trị quyền sai. Nếu là **view** thì không cần làm gì.
   - Nhóm sử dụng (làm lại đúng các lệnh FBO chạy, theo trace):
     - Nhóm chưa có: tạo trong `userinfo2` (`user_yn = 0`, `user_lst` = các user có mã nhóm đó), `userinfo9`.
     - Nhóm đã có: thêm user còn thiếu vào `user_lst` (không xóa user cũ), gọi `FastBusiness$System$UpdateUserRights`,
       `SetAccessRight` (nếu có bảng accessrights), `UpdateVoucherLockedDate4Group`.
     - Với mỗi user mới vào nhóm: `fs_UpdateSysActionRights`, rồi tính lại `userinfo.r_*` = quyền riêng của user (userinfo2)
       nối với quyền của các nhóm chứa user đó.
   - Kết quả từng user / nhóm hiện ở cột **Kết quả** (tab Người dùng / Nhóm sử dụng).

Thông tin kết nối (trừ mật khẩu) được lưu vào `FBO_CreateUser.config` cạnh file `.exe`.

## Cấu trúc
- `src/Program.cs` – điểm khởi chạy
- `src/MainForm.cs` – giao diện, kết nối SQL Server, hiển thị lưới
- `src/UserCreator.cs` – tạo user, cập nhật ADMIN, phân quyền đơn vị
- `src/ExcelReader.cs` – đọc file .xlsx trực tiếp (không cần cài Office)
- `Script_Create_Users.sql` – script gốc, dùng cho bước tạo user tiếp theo
