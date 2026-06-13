import os
import shutil
import pandas as pd
import glob

# ===========================
# CẤU HÌNH ĐƯỜNG DẪN
# ===========================
ROOT_DIR = r"Y:\\"
DATA_DIR = r"C:\Users\457\Desktop\NGUYEN\HAI_ANTIGRAVITY\DATA"

def get_drawing_codes_from_excels(directory):
    """
    Đọc tất cả các file Excel trong thư mục và lấy mã bản vẽ từ cột C (chỉ số 2).
    """
    excel_map = {}
    # Lấy danh sách file excel, bỏ qua file tạm starting with ~$
    excel_files = [f for f in glob.glob(os.path.join(directory, "*.xlsx")) if not os.path.basename(f).startswith("~$")]
    
    for file_path in excel_files:
        filename = os.path.basename(file_path)
        print(f"--- Dang doc file Excel: {filename}")
        try:
            # Đọc cột C (index 2). Giả định có header hoặc 図番 nằm ở cột này.
            df = pd.read_excel(file_path, usecols=[2])
            
            # Lấy cột đầu tiên của dataframe (vì chỉ load 1 cột)
            # Chuyển đổi sang string, loại bỏ khoảng trắng và NaN
            codes = df.iloc[:, 0].dropna().astype(str).str.strip().unique().tolist()
            
            excel_map[filename] = codes
        except Exception as e:
            print(f"[!] Loi khi doc file {filename}: {e}")
            
    return excel_map

# ===========================
# CHƯƠNG TRÌNH CHÍNH
# ===========================
if __name__ == "__main__":
    # 1. Thu thập mã bản vẽ từ các file Excel
    excel_map = get_drawing_codes_from_excels(DATA_DIR)
    
    if not excel_map:
        print("[!] Khong tim thay file Excel hop le hoac khong co ma ban ve nao.")
        exit()
        
    # Gom tất cả các mã cần tìm để quét server 1 lần duy nhất
    all_target_codes = set()
    for codes in excel_map.values():
        all_target_codes.update(codes)
    
    print(f">> Tong cong co {len(all_target_codes)} ma ban ve duy nhat can tim tren server.")

    # 2. Quét toàn bộ server để tìm file .icd mới nhất cho mỗi mã
    print(f">> Dang quet Server {ROOT_DIR}. Qua trinh nay co the mat vai phut...")
    latest_files = {} # key: code, value: (full_path, mtime)

    # Duyệt cây thư mục trên server
    try:
        if not os.path.exists(ROOT_DIR):
            print(f"[!] Khong the truy cap server: {ROOT_DIR}")
        else:
            for root, dirs, files in os.walk(ROOT_DIR):
                for f in files:
                    if f.lower().endswith(".icd"):
                        # Kiểm tra xem tên file có bắt đầu bằng mã nào trong danh sách không
                        for code in all_target_codes:
                            if f.startswith(code):
                                full_path = os.path.join(root, f)
                                try:
                                    mtime = os.path.getmtime(full_path)
                                    # Nếu chưa có mã này hoặc file này mới hơn file đã lưu
                                    if code not in latest_files or mtime > latest_files[code][1]:
                                        latest_files[code] = (full_path, mtime)
                                except:
                                    continue
                                break # Đã khớp với 1 code, không cần kiểm tra code khác cho file này
    except Exception as e:
        print(f"[!] Loi khi truy cap Server: {e}")

    print(f">> Da tim thay {len(latest_files)} ma co file tuong ung tren server.")

    # 3. Tạo thư mục và copy file
    print("\n>> Bat dau phan loai va copy vao thu mục local...")
    
    for excel_name, codes in excel_map.items():
        # Tên thư mục đích là tên file Excel (bỏ đuôi .xlsx)
        folder_name = os.path.splitext(excel_name)[0]
        dest_folder = os.path.join(DATA_DIR, folder_name)
        
        # Tạo thư mục con trong DATA
        os.makedirs(dest_folder, exist_ok=True)
        
        print(f"\n[FOLDER] Xu ly: {folder_name}")
        count = 0
        for code in codes:
            if code in latest_files:
                src_path = latest_files[code][0]
                dst_path = os.path.join(dest_folder, os.path.basename(src_path))
                try:
                    # shutil.copy2 để giữ nguyên timestamp
                    shutil.copy2(src_path, dst_path)
                    print(f"  + {code} -> {os.path.basename(src_path)}")
                    count += 1
                except Exception as e:
                    print(f"  ! Loi khi copy {code}: {e}")
        
        print(f"== Hoan thanh {folder_name}: Chep duoc {count}/{len(codes)} file.")

    print("\n=== ✅ HOAN THANH - DU LIEU DA DUOC TO CHUC XONG ===")
