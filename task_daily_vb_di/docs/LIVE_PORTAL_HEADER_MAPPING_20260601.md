# Live Portal Header Mapping - 2026-06-01

Nguon probe:
- `C:\Users\VAIAGENT\OneDrive\Documents\AIAGENT-PROJECT\VPDT Project\task_daily_vb_di\.tmp\live_header_probe\live_header_probe_20260601_102218.json`

Tai khoan probe:
- portal moi `https://qlvb.tphcm.gov.vn/qlvbdh/main`
- user `[redacted local credential]`

## Ket qua thuc te tu portal

### 1. Route / menu dang tra ve surface trung gian

Da probe cac route:
- `m2795 + 6yXl=vanban_di`
- `m2795 + 6yXl=vanban_di_choxuly`
- `m2795 + 6yXl=vanban_di_canhan`
- `m2796 + 6yXl=vanban_di_da_banhanh`
- `m2797 + 6yXl=VAN_BAN_DA_XU_LY`
- `m2282 + 6yXl=vanban_di*`
- `m2295 + 6yXl=VAN_BAN_DA_XU_LY`

Voi account hien tai, tat ca route VB Di deu khong vao duoc bang van ban di cuoi cung. Portal dang tra ve surface trung gian/rong.

### 2. Header thuc te dang lay duoc tu portal

#### 2.0. Ket qua scrape thuc te luc 10:24-10:26

Workbook live:
- `C:\Users\VAIAGENT\OneDrive\Documents\AIAGENT-PROJECT\VPDT Project\task_daily_vb_di\processed\VBDI_26\VBDI_20260601_1026.xlsx`

Header thuc te theo tung phase:
- Phase A / `Can Xu Ly`
  - `Họ tên cá nhân/đơn vị`
  - `Chọn`
- Phase B / `Can Phat Hanh`
  - `Tên cá nhân/đơn vị`
  - `Vai trò`
  - `Thứ tự`
  - `Hạn xử lý`
- Phase C / `Da Xu Ly`
  - `Tên cá nhân/đơn vị`
  - `Vai trò`
  - `Thứ tự`
  - `Hạn xử lý`

Tat ca 3 phase deu `0 rows` voi account hien tai.

#### 2.1. Bang selector chinh
- `Họ tên cá nhân/đơn vị`
- `Chọn`

Tinh trang:
- `table id = tbl_user_unit`
- `rowCount = 0`

#### 2.2. Bang danh ba/phu tro
- `Đơn vị`
- `Chức vụ`
- `Giới tính`
- `Ngày sinh`
- `Số điện thoại`
- `ĐT cố định`
- `Số nội bộ`
- `Email`

#### 2.3. Bang surface xu ly/ban hanh
- `Tên cá nhân/đơn vị`
- `Vai trò`
- `Thứ tự`
- `Hạn xử lý`

#### 2.4. Bang log van ban
- `TT`
- `Người gửi`
- `Thời gian`
- `Nội dung`
- `Nội dung`

#### 2.5. Bang log iGate
- `TT`
- `Người gửi`
- `Thời gian`
- `Dữ liệu đầu vào`
- `Thông tin kết quả xử lý`

#### 2.6. Bang log thay doi thong tin
- `STT`
- `Người cập nhật`
- `Thao tác`
- `Thời gian cập nhật`
- `Thông tin trước khi sửa`
- `Thông tin sau khi sửa`

### 3. Tín hiệu phu quan sat duoc

Trong DOM va trong scrape live co xuat hien surface:
- `Tên cá nhân/đơn vị`
- `Vai trò`
- `Thứ tự`
- `Hạn xử lý`

Day la header live that cua surface xu ly/ban hanh ma account hien tai truy cap duoc.

## Ket luan ky thuat

1. Header nghiep vu kieu:
   - `Số đi`
   - `Ngày ban hành`
   - `Ký hiệu`
   - `Trích yếu`
   - `Nơi nhận`
   - `Người ký`
   - `Hình thức`
   - `Tình trạng`

   hien **chua duoc portal tra ve tren live session nay**.

2. Vi vay, neu export Excel theo nhung header nghiep vu o tren trong lan chay nay thi do la header suy dien, khong phai header live.

3. Script da duoc dieu chinh de:
   - co che do probe live `--probe-live-headers`
   - retry login khi portal cham
   - khi portal khong tra ve bang nghiep vu that, workbook se uu tien header detect tu portal thay vi tu chen bo cot nghiep vu gia

## Huong tiep theo de scrape that

Can mot trong hai dieu kien:
- account co quyen/du lieu de vao duoc danh sach VB Di cuoi cung, hoac
- cung cap route/flow chinh xac sau surface `tbl_user_unit` de vao list that.

Khi co duoc 1 trong 2 dieu kien do, chi can probe lai 1 vong la se mapping duoc header nghiep vu live day du va scrape thang vao Excel that.
