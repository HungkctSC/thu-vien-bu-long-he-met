"""
Thư viện và công cụ tạo bảng tính Excel khối lượng bu lông lục giác ngoài ren suốt
(DIN 933), đai ốc (DIN 934) và đệm phẳng (DIN 125) hệ mét từ M3 đến M48.
"""

import json
import math
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


DUONG_DAN_THU_VIEN = Path(__file__).parent / "du_lieu_bu_long.json"
DUONG_DAN_EXCEL = Path(__file__).parent / "bang_tinh_bu_long_m3_m48.xlsx"


def tinh_thong_so_ky_thuat(muc: dict, rho_g_cm3: float = 7.85) -> dict:
    """Tính khối lượng lý thuyết các thành phần theo kích thước tiêu chuẩn DIN."""
    d = muc["M"]
    p = muc["P"]
    s = muc["cle"]
    k = muc["k"]
    m_dai = muc["m_dai"]
    d1 = muc["d1_dem"]
    d2 = muc["d2_dem"]
    h_dem = muc["h_dem"]

    # Hệ số quy đổi mm3 sang kg: 1e-6 * rho_g_cm3
    he_so_kg = rho_g_cm3 * 1e-6

    # Đường kính hiệu dụng của thân ren (~ đường kính trung bình d2 = d - 0.6495*P)
    d_hieu_dung = d - 0.6495 * p
    dien_tich_than_mm2 = (math.pi / 4.0) * (d_hieu_dung ** 2)

    # Diện tích lục giác đều có cạnh đối diện s: A = (sqrt(3)/2) * s^2
    dien_tich_luc_giac_mm2 = (math.sqrt(3.0) / 2.0) * (s ** 2)

    # Đầu bu lông DIN 933 có vát mép 30 độ (~95% thể tích lăng trụ lục giác)
    kl_dau_kg = 0.95 * dien_tich_luc_giac_mm2 * k * he_so_kg
    kl_1mm_than_kg = dien_tich_than_mm2 * 1.0 * he_so_kg

    # Đai ốc DIN 934 vát mép 2 mặt (~90% thể tích lăng trụ lục giác trừ lỗ ren)
    kl_dai_oc_kg = 0.90 * (dien_tich_luc_giac_mm2 - dien_tich_than_mm2) * m_dai * he_so_kg

    # Đệm phẳng DIN 125 dạng vành khăn
    kl_dem_phang_kg = (math.pi / 4.0) * (d2 ** 2 - d1 ** 2) * h_dem * he_so_kg

    return {
        "M": d,
        "cle": s,
        "day_mu_k": k,
        "day_dai_m": m_dai,
        "kl_dau_kg": round(kl_dau_kg, 6),
        "kl_1mm_than_kg": round(kl_1mm_than_kg, 7),
        "kl_dai_oc_kg": round(kl_dai_oc_kg, 6),
        "kl_dem_phang_kg": round(kl_dem_phang_kg, 6),
    }


def tai_thu_vien(duong_dan: Path = DUONG_DAN_THU_VIEN) -> dict[int, dict]:
    """Đọc file JSON và trả về từ điển tra cứu theo cỡ ren M."""
    du_lieu = json.loads(duong_dan.read_text(encoding="utf-8"))
    rho = du_lieu.get("khoi_luong_rieng_g_cm3", 7.85)
    ket_qua: dict[int, dict] = {}
    for muc in du_lieu["danh_sach_size"]:
        ket_qua[muc["M"]] = tinh_thong_so_ky_thuat(muc, rho)
    return ket_qua


def tinh_khoi_luong_bo(
    m_size: int,
    chieu_dai_l: float | None = None,
    sl_dai: int = 0,
    sl_dem: int = 0,
    sl_bo: int = 1,
    thu_vien: dict[int, dict] | None = None,
    co_dau_bu_long: bool = True,
) -> tuple[float, float]:
    """
    Tính tổng khối lượng (kg) và cỡ Clê (mm).
    - Nếu chieu_dai_l là None hoặc <= 0 thì chỉ tính đai ốc và đệm.
    - Nếu co_dau_bu_long=False (bu lông móng) thì không cộng khối lượng đầu lục giác.
    """
    if thu_vien is None:
        thu_vien = tai_thu_vien()
    if m_size not in thu_vien:
        raise ValueError(f"Không tìm thấy cỡ ren M{m_size} trong thư viện (M3 -> M48).")

    ts = thu_vien[m_size]
    kl_bu_long = 0.0
    if chieu_dai_l is not None and chieu_dai_l > 0:
        kl_dau = ts["kl_dau_kg"] if co_dau_bu_long else 0.0
        kl_bu_long = kl_dau + chieu_dai_l * ts["kl_1mm_than_kg"]

    kl_mot_bo = kl_bu_long + sl_dai * ts["kl_dai_oc_kg"] + sl_dem * ts["kl_dem_phang_kg"]
    return round(kl_mot_bo * sl_bo, 4), ts["cle"]


def _tao_sheet_tinh_toan(
    ws,
    tieu_de_chinh: str,
    tieu_de_phu: str,
    du_lieu_mau: list[tuple[int, float, int, int, int]],
    so_dong_thu_vien: int,
    co_dau_bu_long: bool,
) -> None:
    """Khởi tạo định dạng và công thức cho một sheet tính bu lông hoặc bu lông móng."""
    vien_cham = Side(style="dotted", color="FF00FF")
    vien_lien = Side(style="thin", color="888888")
    khung_du_lieu = Border(left=vien_cham, right=vien_cham, top=vien_cham, bottom=vien_cham)
    khung_tieu_de = Border(left=vien_lien, right=vien_lien, top=vien_lien, bottom=vien_lien)

    mau_xanh_ngoc = PatternFill("solid", fgColor="00CCFF")
    mau_cam_nhat = PatternFill("solid", fgColor="FFCC99")
    mau_xanh_la_nhat = PatternFill("solid", fgColor="E2EFDA")
    mau_xanh_duong_nhat = PatternFill("solid", fgColor="9BC2E6")
    can_giua = Alignment(horizontal="center", vertical="center")

    ws.merge_cells("A1:I1")
    ws["A1"] = tieu_de_chinh
    ws["A1"].font = Font(name="Times New Roman", size=14, bold=True)
    ws["A1"].alignment = can_giua
    ws["A1"].fill = mau_xanh_ngoc

    ws.merge_cells("A2:I2")
    ws["A2"] = tieu_de_phu
    ws["A2"].font = Font(name="Times New Roman", size=11, italic=True)
    ws["A2"].alignment = can_giua
    ws["A2"].fill = mau_xanh_ngoc

    headers = ["M", "L", "SL đai/bộ", "SL đệm/bộ", "SL bộ", "KL (kg)", "Clê", "Dày mũ k (mm)", "Dày đai m (mm)"]
    for idx, tieu_de in enumerate(headers, start=1):
        cell = ws.cell(row=3, column=idx, value=tieu_de)
        cell.font = Font(name="Times New Roman", size=11, bold=True)
        cell.alignment = can_giua
        cell.fill = mau_cam_nhat
        cell.border = khung_tieu_de

    vung_tra = f"ThuVienDIN!$A$2:$H${so_dong_thu_vien}"

    for r in range(4, 54):
        mau_index = r - 4
        if mau_index < len(du_lieu_mau):
            m_val, l_val, dai_val, dem_val, bo_val = du_lieu_mau[mau_index]
            ws.cell(row=r, column=1, value=m_val)
            ws.cell(row=r, column=2, value=l_val)
            ws.cell(row=r, column=3, value=dai_val)
            ws.cell(row=r, column=4, value=dem_val)
            ws.cell(row=r, column=5, value=bo_val)

        bieu_thuc_dau = f"VLOOKUP(A{r},{vung_tra},3,FALSE)+" if co_dau_bu_long else ""
        cong_thuc_kl = (
            f'=IF(A{r}="","",('
            f'IF(OR(B{r}="",B{r}=0),0,{bieu_thuc_dau}B{r}*VLOOKUP(A{r},{vung_tra},4,FALSE))'
            f'+IF(C{r}="",0,C{r})*VLOOKUP(A{r},{vung_tra},5,FALSE)'
            f'+IF(D{r}="",0,D{r})*VLOOKUP(A{r},{vung_tra},6,FALSE)'
            f')*IF(E{r}="",1,E{r}))'
        )
        ws.cell(row=r, column=6, value=cong_thuc_kl)
        ws.cell(row=r, column=7, value=f'=IF(A{r}="","",VLOOKUP(A{r},{vung_tra},2,FALSE))')
        ws.cell(
            row=r,
            column=8,
            value=f'=IF(A{r}="","",VLOOKUP(A{r},{vung_tra},7,FALSE))' if co_dau_bu_long else f'=IF(A{r}="","","-")',
        )
        ws.cell(row=r, column=9, value=f'=IF(A{r}="","",VLOOKUP(A{r},{vung_tra},8,FALSE))')

        for c in range(1, 10):
            cell = ws.cell(row=r, column=c)
            cell.alignment = can_giua
            cell.border = khung_du_lieu
            if c == 6:
                cell.fill = mau_xanh_duong_nhat
                cell.font = Font(name="Times New Roman", size=11, bold=True)
                cell.number_format = "0.00"
            else:
                cell.fill = mau_xanh_la_nhat
                cell.font = Font(name="Times New Roman", size=11)

    for idx, w in enumerate([10, 10, 14, 15, 10, 13, 10, 16, 16], start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w


def tao_file_excel(duong_dan_xuat: Path = DUONG_DAN_EXCEL) -> None:
    """Tạo file Excel gồm sheet tính bu lông, sheet bu lông móng và thư viện DIN M3->M48."""
    thu_vien = tai_thu_vien()
    wb = Workbook()
    so_dong_thu_vien = len(thu_vien) + 1  # Hàng 2 -> 22

    # --- Sheet 1: TinhBuLong ---
    ws = wb.active
    ws.title = "TinhBuLong"
    _tao_sheet_tinh_toan(
        ws=ws,
        tieu_de_chinh="TÍNH BU LÔNG",
        tieu_de_phu="Nếu tính đai hoặc đệm thì không nhập L",
        du_lieu_mau=[
            (24, 80, 2, 2, 1),
            (30, 150, 2, 1, 1),
            (30, 120, 2, 0, 1),
        ],
        so_dong_thu_vien=so_dong_thu_vien,
        co_dau_bu_long=True,
    )

    # --- Sheet 2: TinhBuLongMong ---
    ws_mong = wb.create_sheet("TinhBuLongMong")
    _tao_sheet_tinh_toan(
        ws=ws_mong,
        tieu_de_chinh="TÍNH BU LÔNG MÓNG",
        tieu_de_phu="L là tổng chiều dài duỗi thẳng (không tính đầu bu lông); bỏ trống L nếu chỉ tính đai/đệm",
        du_lieu_mau=[
            (24, 800, 2, 2, 1),
            (30, 1000, 2, 1, 1),
        ],
        so_dong_thu_vien=so_dong_thu_vien,
        co_dau_bu_long=False,
    )

    # --- Sheet 3: ThuVienDIN ---
    vien_lien = Side(style="thin", color="888888")
    khung_tieu_de = Border(left=vien_lien, right=vien_lien, top=vien_lien, bottom=vien_lien)
    mau_cam_nhat = PatternFill("solid", fgColor="FFCC99")
    can_giua = Alignment(horizontal="center", vertical="center")

    ws_tv = wb.create_sheet("ThuVienDIN")
    headers_tv = [
        "M",
        "Clê (mm)",
        "KL đầu bu lông (kg)",
        "KL 1mm thân ren (kg/mm)",
        "KL 1 đai ốc (kg)",
        "KL 1 đệm phẳng (kg)",
        "Dày mũ k (mm)",
        "Dày đai ốc m (mm)",
    ]
    for idx, tieu_de in enumerate(headers_tv, start=1):
        cell = ws_tv.cell(row=1, column=idx, value=tieu_de)
        cell.font = Font(name="Times New Roman", size=11, bold=True)
        cell.alignment = can_giua
        cell.fill = mau_cam_nhat
        cell.border = khung_tieu_de

    for row_idx, m_size in enumerate(sorted(thu_vien.keys()), start=2):
        ts = thu_vien[m_size]
        gia_tri = [
            ts["M"],
            ts["cle"],
            ts["kl_dau_kg"],
            ts["kl_1mm_than_kg"],
            ts["kl_dai_oc_kg"],
            ts["kl_dem_phang_kg"],
            ts["day_mu_k"],
            ts["day_dai_m"],
        ]
        for col_idx, val in enumerate(gia_tri, start=1):
            cell = ws_tv.cell(row=row_idx, column=col_idx, value=val)
            cell.font = Font(name="Times New Roman", size=11)
            cell.alignment = can_giua
            cell.border = khung_tieu_de

    for idx, w in enumerate([8, 12, 22, 26, 18, 22, 16, 18], start=1):
        ws_tv.column_dimensions[get_column_letter(idx)].width = w

    wb.save(duong_dan_xuat)


if __name__ == "__main__":
    tv = tai_thu_vien()
    tao_file_excel()

    print(f"Đã nạp {len(tv)} cỡ ren (M{min(tv)} -> M{max(tv)}).")
    print("Kiểm tra đối chiếu với 3 dòng mẫu trong ảnh:")
    cac_mau = [
        (24, 80, 2, 2, 1, 0.62, 36),
        (30, 150, 2, 1, 1, 1.39, 46),
        (30, 120, 2, 0, 1, 1.18, 46),
    ]
    for m, l_val, dai, dem, bo, kl_anh, cle_anh in cac_mau:
        kl_tinh, cle_tinh = tinh_khoi_luong_bo(m, l_val, dai, dem, bo, tv)
        print(
            f"  M{m}x{l_val} (đai={dai}, đệm={dem}): "
            f"KL tính = {kl_tinh:.2f} kg (mẫu: {kl_anh:.2f} kg) | "
            f"Clê = {cle_tinh} (mẫu: {cle_anh})"
        )

    kl_chi_dai, _ = tinh_khoi_luong_bo(24, None, 2, 2, 1, tv)
    print(f"Kiểm tra bỏ trống L (M24, 2 đai + 2 đệm): {kl_chi_dai:.3f} kg")
    print(f"Đã tạo file Excel: {DUONG_DAN_EXCEL}")
