import os
import json
import pandas as pd
import base64
import re
import uuid
from openpyxl import load_workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Font, Alignment, PatternFill

# 📁 ĐƯỜNG DẪN
current_dir = os.path.dirname(os.path.abspath(__file__))
img_dir = os.path.join(current_dir, "images")
os.makedirs(img_dir, exist_ok=True)

# 📦 DATA
data_main, data_10, data_11, data_12 = [], [], [], []

# ================== 🔥 MAPPING ==================
COLUMN_MAPPING = {
    # ===== Thông tin chung & Định danh =====
    "Phieudangkyid": "ID Phiếu Đăng Ký",
    "Maphieudangky": "Mã Phiếu Đăng Ký",
    "Sophieu": "Số Phiếu",
    "Hk1801": "Học Kỳ 18.01",
    "Hk18Xakk": "Học Kỳ 18 (Xác nhận Khu vực)",
    "Hk18XakkTu": "Học Kỳ 18 KV Từ",
    "Hk18XakkDen": "Học Kỳ 18 KV Đến",
    "Edugradecheck": "Kiểm tra Học Lực",
    "Collegecheck": "Kiểm tra Cao Đẳng",
    "Loaipdk": "Loại Phiếu Đăng Ký",
    "Tstdchuatn": "TS Chưa Tốt Nghiệp",
    "Tstddatn": "TS Đã Tốt Nghiệp",
    "Tsnv": "Thí Sinh Nguyện Vọng",
    "Sogdid": "Sở GD ID",
    "Macumthi": "Mã Cụm Thi",
    "Strmacumthi": "Chuỗi Mã Cụm Thi",
    "Tencumthi": "Tên Cụm Thi",
    "Madiemthi": "Mã Điểm Thi",
    "Tendiemthi": "Tên Điểm Thi",
    "Idcumthi": "ID Cụm Thi",
    "Iddiemthi": "ID Điểm Thi",
    "MaDinhdanh": "Mã Định Danh",
    "Maso": "Mã Số",
    "Tenso": "Tên Sổ",
    "Mahsdvc": "Mã HS DVC",

    # ===== Thông tin cá nhân =====
    "Hoten": "Họ Tên",
    "Ngaysinh": "Ngày Sinh",
    "Ngaysinhorigin": "Ngày Sinh Gốc",
    "Gioitinh": "Giới Tính",
    "Tengioitinh": "Tên Giới Tính",
    "Noisinhid": "ID Nơi Sinh",
    "Noisinh": "Nơi Sinh",
    "Noisinhkhac": "Nơi Sinh Khác",
    "Dantoc": "Dân Tộc",
    "Tendantoc": "Tên Dân Tộc",
    "Dantockhac": "Dân Tộc Khác",
    "Socmnd": "Số CMND/CCCD",
    "Hokhauthuongtru": "Hộ Khẩu Thường Trú",
    "Hokhauview": "Hiển Thị Hộ Khẩu",
    "Quoctich": "Quốc Tịch",
    "Tenquoctich": "Tên Quốc Tịch",
    "Dienthoai": "Điện Thoại",
    "Diachi": "Địa Chỉ",
    "Email": "Email",
    "Lop": "Lớp",
    "Diachiguiphieudangky": "Địa chỉ gửi phiếu đăng ký",

    # ===== Dữ liệu tệp tin & Ảnh =====
    "Imagedata": "Ảnh (Base64)",
    "Barcodedata": "Mã Vạch",
    "Dateview": "Ngày Hiển Thị",
    "Fileuploadhokhau": "File Hộ Khẩu",
    "Fileuploaddoituong": "File Đối Tượng",
    "Fileuploadngoaingu": "File Ngoại Ngữ",
    "Fileuploadkhuvuc": "File Khu Vực",
    "Fileuploaddxtn": "File Upload Diện xét TN",
    "Fileuploadmtvan": "File Upload Miễn thi Văn",
    "Fileuploadngoaingubs": "File Upload Ngoại ngữ bổ sung",

    # ===== Danh sách (Lists) =====
    "Lstsex": "Danh Sách Giới Tính",
    "Lstso": "Danh Sách Số",
    "Lstprovince": "Danh Sách Tỉnh",
    "Lstdistric": "Danh Sách Huyện",
    "Lstcommuse": "Danh Sách Xã",
    "Lstdantoc": "Danh Sách Dân Tộc",
    "Lstschool": "Danh Sách Trường",
    "Lstdoituonguutien": "DS Đối Tượng Ưu Tiên",
    "Lstkhuvuc": "DS Khu Vực",
    "Lstnamtotnghiep": "DS Năm Tốt Nghiệp",
    "Lstmonhocngoaingu": "DS Môn Ngoại Ngữ",
    "Lstsupject": "DS Môn Thi",
    "Lstsupjectreturn": "DS Môn Trả Về",
    "Lstsupjectconfirm": "DS Môn Xác Nhận",
    "Lstmonhocuutien": "DS Môn Ưu Tiên",
    "Lstmonthithpt": "DS Môn THPT",
    "Lstcumthi": "DS Cụm Thi",
    "Lstnguyenvongts": "DS Nguyện Vọng",
    "Lstchungchingoaingubs": "DS Chứng chỉ ngoại ngữ bổ sung",

    # ===== Điểm thi & Môn học =====
    "Monthiuutien": "Môn Thi Ưu Tiên",
    "Selectedsubjects": "Môn Đã Chọn",
    "Confirmsubject": "Xác Nhận Môn",
    "Monthithpt": "Môn Thi THPT",
    "Mamonnn": "Mã Môn Ngoại Ngữ",
    "Monhocngoainguthpt": "Môn học ngoại ngữ THPT",
    "Monhocngoaingudaihoc": "Môn học ngoại ngữ Đại học",
    "Monhocngoainguduthi": "Môn học ngoại ngữ Dự thi",
    "Diemblgdtxtoan": "Điểm Toán GDTX",
    "Diemblgdtxvan": "Điểm Văn GDTX",
    "Diemblgdtxlichsu": "Điểm Sử GDTX",
    "Diemblgdtxdialy": "Điểm Địa GDTX",
    "Diemblgdtxvatly": "Điểm Lý GDTX",
    "Diemblgdtxhoahoc": "Điểm Hóa GDTX",
    "Diemblgdtxsinhhoc": "Điểm Sinh GDTX",
    "Diemblgdtxngoaingu": "Điểm Ngoại Ngữ GDTX",
    "Diemblgdtxngdcd": "Điểm GDCD GDTX",
    "Diemblgdtxktpl": "Điểm Kinh Tế Pháp Luật",
    "Diemblgdtxtin": "Điểm Tin Học",
    "Diemblgdtxcncn": "Điểm Công Nghệ CN",
    "Diemblgdtxcnnn": "Điểm Công Nghệ NN",

    # ===== Địa chỉ & Trường học (Lớp 10, 11, 12) =====
    "Tinh": "Tỉnh",
    "Tinhid": "ID Tỉnh",
    "Huyen": "Huyện",
    "Huyenid": "ID Huyện",
    "Xa": "Xã",
    "Xaid": "ID Xã",
    "Eduprovince10": "Tỉnh Lớp 10",
    "Eduprovince11": "Tỉnh Lớp 11",
    "Eduprovince12": "Tỉnh Lớp 12",
    "Provinceid10": "ID Tỉnh Lớp 10",
    "Provinceid11": "ID Tỉnh Lớp 11",
    "Provinceid12": "ID Tỉnh Lớp 12",
    "Provinceid": "ID Tỉnh (Gốc)",
    "Schoolid10": "ID Trường Lớp 10",
    "Schoolid11": "ID Trường Lớp 11",
    "Schoolid12": "ID Trường Lớp 12",
    "Eduschool10": "Trường Lớp 10 (Mã)",
    "Eduschool11": "Trường Lớp 11 (Mã)",
    "Eduschool12": "Trường Lớp 12 (Mã)",
    "Eduprovincename10": "Tên Tỉnh Lớp 10",
    "Eduprovincename11": "Tên Tỉnh Lớp 11",
    "Eduprovincename12": "Tên Tỉnh Lớp 12",
    "Eduschoolname10": "Tên Trường Lớp 10",
    "Eduschoolname11": "Tên Trường Lớp 11",
    "Eduschoolname12": "Tên Trường Lớp 12",
    "Schoolview10": "Hiển thị trường Lớp 10",
    "Schoolview11": "Hiển thị trường Lớp 11",
    "Schoolview12": "Hiển thị trường Lớp 12",

    # ===== Tốt nghiệp & Xét tuyển =====
    "Totnghieptc": "Tốt Nghiệp TC",
    "Totnghiepcd": "Tốt Nghiệp CĐ",
    "Totnghiepdh": "Tốt Nghiệp ĐH",
    "Diemtblop12": "Điểm TB Lớp 12",
    "Lstdiemtb3Namhocba": "DS Điểm TB 3 Năm",
    "Namtotnghiep": "Năm Tốt Nghiệp",
    "Loaiduthi": "Loại Dự Thi",
    "Loaiduthithpt": "Loại Dự Thi THPT",
    "Loaiduthigdtx": "Loại Dự Thi GDTX",
    "Thisinhtudo": "Thí Sinh Tự Do",
    "Hocluc": "Học Lực",
    "Hanhkiem": "Hạnh Kiểm",
    "Kyhieudienxettn": "Ký Hiệu Xét TN",
    "Dienxettn": "Diện Xét TN",
    "LoaiXetTn": "Loại Xét Tốt Nghiệp",
    "Mienthitn": "Miễn Thi Tốt Nghiệp",
    "Mienthinn": "Miễn Thi Ngoại Ngữ",
    "Mienthivan": "Miễn Thi Văn",
    "Diemccmienthinn": "Điểm Miễn NN",
    "Tongdiemcong": "Tổng Điểm Cộng",
    "Namhtgdtx": "Năm học tại GDTX",
    "Nngdtx": "Ngoại ngữ GDTX",
    "Tinhocgdtx": "Tin học GDTX",
    "Checkdiemtb": "Kiểm tra điểm trung bình",
    "Xacnhanut": "Xác nhận ưu tiên",
    "DkNvTructuyen": "Đăng ký Nguyện vọng Trực tuyến",

    # ===== Giải thưởng & Ưu tiên =====
    "Chungchingoaingu": "Chứng Chỉ Ngoại Ngữ",
    "Chungchitinhoc": "Chứng Chỉ Tin Học",
    "Khuvuc": "Khu Vực",
    "Tenkhuvuc": "Tên Khu Vực",
    "DmKhuvucId": "ID Danh mục Khu vực",
    "Doituonguutien": "Đối Tượng Ưu Tiên",
    "Doituonguutienid": "ID Đối Tượng Ưu Tiên",
    "Tendoituonguutien": "Tên Đối Tượng Ưu Tiên",
    "DmDtutId": "ID Danh mục Đối tượng Ưu tiên",
    "Loainghe": "Loại Nghề",
    "Diemcongnghe": "Điểm Công Nghệ",
    "Loaihsgioiquocgia": "Loại HS Giỏi Quốc Gia",
    "Diemhsgioiqg": "Điểm HS Giỏi QG",
    "Loaigiaithuongquocgia": "Loại Giải Thưởng Quốc Gia",
    "Diemgiaithuongquocgia": "Điểm Giải Thưởng QG",

    # ===== Kiểm tra thời gian & Hệ thống =====
    "Checktgbaosaisot1": "Kiểm tra TG báo sai sót 1",
    "Checktgbaosaisot2": "Kiểm tra TG báo sai sót 2",
    "Checktgsuapdk": "Kiểm tra TG sửa PDK",
    "Checktgdkts": "Kiểm tra TG đăng ký TS",
    "Tgnhapxtn": "Thời gian nhập xét TN",
    "Trangthai": "Trạng Thái",
    "Ghichu": "Ghi Chú",
}

NORMALIZED_MAP = {k.lower(): v for k, v in COLUMN_MAPPING.items()}

def map_column(col):
    clean = col.split('.')[-1].replace("_", "").lower()
    return NORMALIZED_MAP.get(clean, col.replace(".", " ").replace("_", " ").title())

# ================== 📸 BASE64 ==================
def is_base64(s):
    if not isinstance(s, str) or len(s) < 100:
        return False
    return bool(re.match(r'^[A-Za-z0-9+/=\n\r]+$', s.split(',')[-1]))

def save_base64_image(base64_str, prefix="img"):
    try:
        if "," in base64_str:
            base64_str = base64_str.split(",")[1]
        img_data = base64.b64decode(base64_str)

        file_name = f"{prefix}_{uuid.uuid4().hex[:8]}.png"
        path = os.path.join(img_dir, file_name)

        with open(path, "wb") as f:
            f.write(img_data)

        return os.path.abspath(path)
    except:
        return None

# ================== 🔥 FLATTEN ==================
def flatten_json(data, parent_key=''):
    items = {}

    if isinstance(data, dict):
        for k, v in data.items():
            new_key = f"{parent_key}.{k}" if parent_key else k
            items.update(flatten_json(v, new_key))

    elif isinstance(data, list):
        items[parent_key] = json.dumps(data, ensure_ascii=False)

    else:
        if is_base64(data):
            data = save_base64_image(data, parent_key.replace(".", "_"))

        items[parent_key] = data

    return items

# ================== 📥 ĐỌC FILE THEO THỨ TỰ ==================
grouped_files = {}

for file in os.listdir(current_dir):
    if file.endswith(".json"):
        match = re.match(r"(\d+)_", file)
        if match:
            idx = int(match.group(1))
            grouped_files.setdefault(idx, []).append(file)

sorted_keys = sorted(grouped_files.keys())

for key in sorted_keys:
    files = grouped_files[key]

    print(f"📦 Đang xử lý nhóm {key}...")

    for file in files:
        try:
            with open(os.path.join(current_dir, file), "r", encoding="utf-8") as f:
                content = json.load(f)
                items = content if isinstance(content, list) else [content]

                for item in items:
                    flat = flatten_json(item)

                    if "_HocBa_Lop10" in file:
                        data_10.append(flat)
                    elif "_HocBa_Lop11" in file:
                        data_11.append(flat)
                    elif "_HocBa_Lop12" in file:
                        data_12.append(flat)
                    else:
                        data_main.append(flat)

        except Exception as e:
            print(f"❌ Lỗi file {file}: {e}")

# ================== 📊 DATAFRAME ==================
def make_df(data_list):
    if not data_list:
        return pd.DataFrame()

    df = pd.DataFrame(data_list)

    df.columns = [map_column(c) for c in df.columns]

    if "Họ Tên" in df.columns:
        cols = ["Họ Tên"] + [c for c in df.columns if c != "Họ Tên"]
        df = df[cols]

    return df

df_main = make_df(data_main)
df_10 = make_df(data_10)
df_11 = make_df(data_11)
df_12 = make_df(data_12)

# ================== 💾 GHI EXCEL ==================
output_file = os.path.join(current_dir, "KET_QUA_CUOI_CUNG.xlsx")

with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
    if not df_main.empty:
        df_main.to_excel(writer, sheet_name="ThongTinChung", index=False)
    if not df_10.empty:
        df_10.to_excel(writer, sheet_name="Lop10", index=False)
    if not df_11.empty:
        df_11.to_excel(writer, sheet_name="Lop11", index=False)
    if not df_12.empty:
        df_12.to_excel(writer, sheet_name="Lop12", index=False)

# ================== 🎨 STYLE + ẢNH ==================
wb = load_workbook(output_file)

for name in wb.sheetnames:
    ws = wb[name]

    # Header đẹp
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
        cell.alignment = Alignment(horizontal="center")

    # Chèn ảnh
    for r in range(2, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            val = str(ws.cell(r, c).value)

            if os.path.isabs(val) and os.path.exists(val):
                try:
                    img = XLImage(val)
                    img.width, img.height = 85, 85

                    ws.add_image(img, ws.cell(r, c).coordinate)
                    ws.row_dimensions[r].height = 70
                    ws.cell(r, c).value = ""
                except:
                    pass

    # Auto width
    for col in ws.columns:
        max_len = max(len(str(cell.value or "")) for cell in col)
        ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 40)

wb.save(output_file)

print("✅ DONE! File đã được sắp xếp đúng thứ tự 1 → 2 → 3 🎯")