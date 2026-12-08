/**
 * Logic tính khối lượng bu lông lục giác ngoài ren suốt (DIN 933) và bu lông móng
 * từ M3 đến M48, hỗ trợ quy đổi vật liệu, lưu bảng kê localStorage và xuất CSV.
 */

const KHOA_LUU_TRU = "bang_ke_bu_long_he_met_v1";
const KHOI_LUONG_RIENG_CHUAN = 7.85;

// Thông số gốc đồng bộ với du_lieu_bu_long.json (đơn vị: mm)
const DANH_SACH_DIN = [
  { M: 3,  P: 0.50, cle: 5.5, k: 2.0,  m_dai: 2.4,  d1_dem: 3.2,  d2_dem: 7.0,  h_dem: 0.5 },
  { M: 4,  P: 0.70, cle: 7.0, k: 2.8,  m_dai: 3.2,  d1_dem: 4.3,  d2_dem: 9.0,  h_dem: 0.8 },
  { M: 5,  P: 0.80, cle: 8.0, k: 3.5,  m_dai: 4.0,  d1_dem: 5.3,  d2_dem: 10.0, h_dem: 1.0 },
  { M: 6,  P: 1.00, cle: 10,  k: 4.0,  m_dai: 5.0,  d1_dem: 6.4,  d2_dem: 12.0, h_dem: 1.6 },
  { M: 8,  P: 1.25, cle: 13,  k: 5.3,  m_dai: 6.5,  d1_dem: 8.4,  d2_dem: 16.0, h_dem: 1.6 },
  { M: 10, P: 1.50, cle: 17,  k: 6.4,  m_dai: 8.0,  d1_dem: 10.5, d2_dem: 20.0, h_dem: 2.0 },
  { M: 12, P: 1.75, cle: 19,  k: 7.5,  m_dai: 10.0, d1_dem: 13.0, d2_dem: 24.0, h_dem: 2.5 },
  { M: 14, P: 2.00, cle: 22,  k: 8.8,  m_dai: 11.0, d1_dem: 15.0, d2_dem: 28.0, h_dem: 2.5 },
  { M: 16, P: 2.00, cle: 24,  k: 10.0, m_dai: 13.0, d1_dem: 17.0, d2_dem: 30.0, h_dem: 3.0 },
  { M: 18, P: 2.50, cle: 27,  k: 11.5, m_dai: 15.0, d1_dem: 19.0, d2_dem: 34.0, h_dem: 3.0 },
  { M: 20, P: 2.50, cle: 30,  k: 12.5, m_dai: 16.0, d1_dem: 21.0, d2_dem: 37.0, h_dem: 3.0 },
  { M: 22, P: 2.50, cle: 32,  k: 14.0, m_dai: 18.0, d1_dem: 23.0, d2_dem: 39.0, h_dem: 3.0 },
  { M: 24, P: 3.00, cle: 36,  k: 15.0, m_dai: 19.0, d1_dem: 25.0, d2_dem: 44.0, h_dem: 4.0 },
  { M: 27, P: 3.00, cle: 41,  k: 17.0, m_dai: 22.0, d1_dem: 28.0, d2_dem: 50.0, h_dem: 4.0 },
  { M: 30, P: 3.50, cle: 46,  k: 18.7, m_dai: 24.0, d1_dem: 31.0, d2_dem: 56.0, h_dem: 4.0 },
  { M: 33, P: 3.50, cle: 50,  k: 21.0, m_dai: 26.0, d1_dem: 34.0, d2_dem: 60.0, h_dem: 5.0 },
  { M: 36, P: 4.00, cle: 55,  k: 22.5, m_dai: 29.0, d1_dem: 37.0, d2_dem: 66.0, h_dem: 5.0 },
  { M: 39, P: 4.00, cle: 60,  k: 25.0, m_dai: 31.0, d1_dem: 40.0, d2_dem: 72.0, h_dem: 6.0 },
  { M: 42, P: 4.50, cle: 65,  k: 26.0, m_dai: 34.0, d1_dem: 43.0, d2_dem: 78.0, h_dem: 7.0 },
  { M: 45, P: 4.50, cle: 70,  k: 28.0, m_dai: 36.0, d1_dem: 46.0, d2_dem: 85.0, h_dem: 7.0 },
  { M: 48, P: 5.00, cle: 75,  k: 30.0, m_dai: 38.0, d1_dem: 50.0, d2_dem: 92.0, h_dem: 8.0 },
];

const THU_VIEN_THEO_M = new Map();

for (const muc of DANH_SACH_DIN) {
  const heSoKg = KHOI_LUONG_RIENG_CHUAN * 1e-6;
  const dHieuDung = muc.M - 0.6495 * muc.P;
  const dienTichThan = (Math.PI / 4) * dHieuDung * dHieuDung;
  const dienTichLucGiac = (Math.sqrt(3) / 2) * muc.cle * muc.cle;

  THU_VIEN_THEO_M.set(muc.M, {
    M: muc.M,
    cle: muc.cle,
    dayMu: muc.k,
    dayDai: muc.m_dai,
    klDauKg: 0.95 * dienTichLucGiac * muc.k * heSoKg,
    kl1MmThanKg: dienTichThan * heSoKg,
    klDaiOcKg: 0.90 * (dienTichLucGiac - dienTichThan) * muc.m_dai * heSoKg,
    klDemPhangKg: (Math.PI / 4) * (muc.d2_dem ** 2 - muc.d1_dem ** 2) * muc.h_dem * heSoKg,
  });
}

let loaiHienTai = "bulong"; // "bulong" | "bulong_mong"
let bangKe = docBangKe();

// Phần tử DOM
const nhapSizeM = document.getElementById("nhapSizeM");
const danhSachSizeM = document.getElementById("danhSachSizeM");
const chonVatLieu = document.getElementById("chonVatLieu");
const nhapChieuDaiL = document.getElementById("nhapChieuDaiL");
const nhapSlDai = document.getElementById("nhapSlDai");
const nhapSlDem = document.getElementById("nhapSlDem");
const nhapSlBo = document.getElementById("nhapSlBo");
const nhanChieuDai = document.getElementById("nhanChieuDai");
const ghiChuCheDo = document.getElementById("ghiChuCheDo");
const ketQuaKl = document.getElementById("ketQuaKl");
const ketQuaCle = document.getElementById("ketQuaCle");
const ketQuaDayMu = document.getElementById("ketQuaDayMu");
const ketQuaDayDai = document.getElementById("ketQuaDayDai");
const chiTietThanhPhan = document.getElementById("chiTietThanhPhan");
const thanBangKe = document.getElementById("thanBangKe");
const tongKhoiLuongBangKe = document.getElementById("tongKhoiLuongBangKe");
const nutThemBangKe = document.getElementById("nutThemBangKe");

function khoiTaoDanhSachM() {
  for (const muc of DANH_SACH_DIN) {
    const tuyChon = document.createElement("option");
    tuyChon.value = String(muc.M);
    tuyChon.label = `M${muc.M}`;
    danhSachSizeM.appendChild(tuyChon);
  }
}

function phanTichSizeM(giaTri) {
  const chuoiSach = String(giaTri).trim().replace(/^m/i, "");
  if (chuoiSach === "") return null;
  const so = Number(chuoiSach);
  return THU_VIEN_THEO_M.has(so) ? so : null;
}

function docSoDuong(giaTri, macDinh = 0) {
  const so = Number(giaTri);
  if (!Number.isFinite(so) || so < 0) return macDinh;
  return so;
}

function tinhKhoiLuongHienTai() {
  const m = phanTichSizeM(nhapSizeM.value);
  if (m === null) {
    return null;
  }
  const ts = THU_VIEN_THEO_M.get(m);
  const tyTrong = docSoDuong(chonVatLieu.value, KHOI_LUONG_RIENG_CHUAN);
  const heSoVatLieu = tyTrong / KHOI_LUONG_RIENG_CHUAN;

  const chieuDai = nhapChieuDaiL.value.trim() === "" ? 0 : docSoDuong(nhapChieuDaiL.value, 0);
  const slDai = docSoDuong(nhapSlDai.value, 0);
  const slDem = docSoDuong(nhapSlDem.value, 0);
  const slBo = nhapSlBo.value.trim() === "" ? 1 : docSoDuong(nhapSlBo.value, 1);

  const coDau = loaiHienTai === "bulong";
  const klThanVaDau = chieuDai > 0
    ? ((coDau ? ts.klDauKg : 0) + chieuDai * ts.kl1MmThanKg) * heSoVatLieu
    : 0;
  const klDai = slDai * ts.klDaiOcKg * heSoVatLieu;
  const klDem = slDem * ts.klDemPhangKg * heSoVatLieu;

  const klMotBo = klThanVaDau + klDai + klDem;
  const tongKl = klMotBo * slBo;

  return {
    loai: loaiHienTai,
    tenLoai: coDau ? "Bu lông" : "Móng",
    m,
    chieuDai,
    slDai,
    slDem,
    slBo,
    klThanVaDau,
    klDai,
    klDem,
    tongKl,
    cle: ts.cle,
    dayMu: coDau ? ts.dayMu : null,
    dayDai: ts.dayDai,
  };
}

function capNhatHienThiTinhToan() {
  const kq = tinhKhoiLuongHienTai();
  if (!kq) {
    ketQuaKl.textContent = "--";
    ketQuaCle.textContent = "--";
    ketQuaDayMu.textContent = "--";
    ketQuaDayDai.textContent = "--";
    chiTietThanhPhan.textContent = "Nhập cỡ ren hợp lệ từ M3 đến M48 (VD: 6, 8, 10, 12, 16, 20, 24, 30...).";
    return;
  }
  ketQuaKl.textContent = `${kq.tongKl.toFixed(2)} kg`;
  ketQuaCle.textContent = String(kq.cle);
  ketQuaDayMu.textContent = kq.dayMu !== null ? String(kq.dayMu) : "-";
  ketQuaDayDai.textContent = String(kq.dayDai);
  chiTietThanhPhan.textContent =
    `1 bộ gồm: Thân${kq.loai === "bulong" ? "+đầu" : ""} ${kq.klThanVaDau.toFixed(3)} kg | ` +
    `Đai ốc ${kq.klDai.toFixed(3)} kg | Đệm ${kq.klDem.toFixed(3)} kg`;
}

function docBangKe() {
  try {
    const chuoi = localStorage.getItem(KHOA_LUU_TRU);
    return chuoi ? JSON.parse(chuoi) : [];
  } catch {
    return [];
  }
}

function luuBangKe() {
  try {
    localStorage.setItem(KHOA_LUU_TRU, JSON.stringify(bangKe));
  } catch {
    // Bỏ qua nếu trình duyệt chặn localStorage ở chế độ riêng tư
  }
}

function veBangKe() {
  if (bangKe.length === 0) {
    thanBangKe.innerHTML =
      '<tr><td colspan="11" class="dong-trong">Chưa có hạng mục nào. Hãy bấm "+ Thêm vào bảng kê".</td></tr>';
    tongKhoiLuongBangKe.textContent = "0.00 kg";
    return;
  }

  let tongKg = 0;
  thanBangKe.innerHTML = bangKe
    .map((dong, idx) => {
      tongKg += dong.tongKl;
      const dayMuHienThi = dong.dayMu !== null && dong.dayMu !== undefined ? dong.dayMu : "-";
      const dayDaiHienThi = dong.dayDai !== null && dong.dayDai !== undefined ? dong.dayDai : "-";
      return `
        <tr>
          <td>${dong.tenLoai}</td>
          <td>M${dong.m}</td>
          <td>${dong.chieuDai > 0 ? dong.chieuDai : "-"}</td>
          <td>${dong.slDai}</td>
          <td>${dong.slDem}</td>
          <td>${dong.slBo}</td>
          <td class="cot-kl">${dong.tongKl.toFixed(2)}</td>
          <td>${dong.cle}</td>
          <td>${dayMuHienThi}</td>
          <td>${dayDaiHienThi}</td>
          <td><button type="button" class="nut-xoa-dong" data-index="${idx}" title="Xóa dòng">&times;</button></td>
        </tr>
      `;
    })
    .join("");

  tongKhoiLuongBangKe.textContent = `${tongKg.toFixed(2)} kg`;
}

function xuatFileCsv() {
  if (bangKe.length === 0) {
    alert("Bảng kê đang trống, hãy thêm ít nhất 1 dòng trước khi xuất.");
    return;
  }

  const dongTieuDe = [
    "Loại",
    "M",
    "L (mm)",
    "SL đai/bộ",
    "SL đệm/bộ",
    "SL bộ",
    "KL (kg)",
    "Clê (mm)",
    "Dày mũ k (mm)",
    "Dày đai m (mm)",
  ];
  const cacDong = [dongTieuDe.join(",")];
  let tongKg = 0;

  for (const dong of bangKe) {
    tongKg += dong.tongKl;
    const dayMuCsv = dong.dayMu !== null && dong.dayMu !== undefined ? dong.dayMu : "-";
    const dayDaiCsv = dong.dayDai !== null && dong.dayDai !== undefined ? dong.dayDai : "-";
    cacDong.push([
      `"${dong.tenLoai}"`,
      `M${dong.m}`,
      dong.chieuDai > 0 ? dong.chieuDai : "",
      dong.slDai,
      dong.slDem,
      dong.slBo,
      dong.tongKl.toFixed(2),
      dong.cle,
      dayMuCsv,
      dayDaiCsv,
    ].join(","));
  }
  cacDong.push(`"Tổng cộng",,,,,,${tongKg.toFixed(2)},,,`);

  // Thêm UTF-8 BOM để Excel trên Windows hiển thị chuẩn tiếng Việt có dấu
  const noiDung = "\uFEFF" + cacDong.join("\r\n");
  const blob = new Blob([noiDung], { type: "text/csv;charset=utf-8;" });
  const url = URL.createObjectURL(blob);

  const theA = document.createElement("a");
  theA.href = url;
  theA.download = "bang_ke_bu_long.csv";
  document.body.appendChild(theA);
  theA.click();
  document.body.removeChild(theA);
  URL.revokeObjectURL(url);
}

// Gắn sự kiện chuyển tab Bu lông / Bu lông móng
document.querySelectorAll(".nut-tab").forEach((nut) => {
  nut.addEventListener("click", () => {
    document.querySelectorAll(".nut-tab").forEach((b) => {
      b.classList.remove("dang-chon");
      b.setAttribute("aria-selected", "false");
    });
    nut.classList.add("dang-chon");
    nut.setAttribute("aria-selected", "true");

    loaiHienTai = nut.dataset.loai;
    if (loaiHienTai === "bulong_mong") {
      nhanChieuDai.textContent = "Tổng chiều dài duỗi thẳng L (mm)";
      nhapChieuDaiL.placeholder = "VD: 800 (bỏ trống nếu chỉ tính đai/đệm)";
      ghiChuCheDo.innerHTML =
        "Chế độ <strong>Bu lông móng</strong>: không tính khối lượng đầu lục giác. Để trống <strong>L</strong> nếu chỉ tính đai/đệm.";
    } else {
      nhanChieuDai.textContent = "Chiều dài L (mm)";
      nhapChieuDaiL.placeholder = "VD: 80 (bỏ trống nếu chỉ tính đai/đệm)";
      ghiChuCheDo.innerHTML =
        "Nếu chỉ tính đai ốc hoặc đệm phẳng thì để trống ô <strong>L</strong>.";
    }
    capNhatHienThiTinhToan();
  });
});

[nhapSizeM, chonVatLieu, nhapChieuDaiL, nhapSlDai, nhapSlDem, nhapSlBo].forEach((el) => {
  el.addEventListener("input", capNhatHienThiTinhToan);
  el.addEventListener("change", capNhatHienThiTinhToan);
});

// Nhảy ô nhanh khi bấm Enter: Cỡ ren -> Chiều dài -> SL đai -> SL đệm -> SL bộ -> Thêm vào bảng kê
const THU_TU_NHAY_O = [
  nhapSizeM,
  nhapChieuDaiL,
  nhapSlDai,
  nhapSlDem,
  nhapSlBo,
  nutThemBangKe,
];

THU_TU_NHAY_O.slice(0, -1).forEach((oHienTai, viTri) => {
  oHienTai.addEventListener("keydown", (suKien) => {
    if (suKien.key !== "Enter") return;
    suKien.preventDefault();
    const oTiepTheo = THU_TU_NHAY_O[viTri + 1];
    oTiepTheo.focus();
    if (typeof oTiepTheo.select === "function") {
      oTiepTheo.select();
    }
  });
});

nutThemBangKe.addEventListener("click", () => {
  const kq = tinhKhoiLuongHienTai();
  if (!kq) {
    nhapSizeM.focus();
    nhapSizeM.select();
    return;
  }
  bangKe.push({
    tenLoai: kq.tenLoai,
    m: kq.m,
    chieuDai: kq.chieuDai,
    slDai: kq.slDai,
    slDem: kq.slDem,
    slBo: kq.slBo,
    tongKl: kq.tongKl,
    cle: kq.cle,
    dayMu: kq.dayMu,
    dayDai: kq.dayDai,
  });
  luuBangKe();
  veBangKe();

  // Quay lại ô Cỡ ren để nhập tiếp ngay
  nhapSizeM.focus();
  nhapSizeM.select();
});

thanBangKe.addEventListener("click", (suKien) => {
  const nutXoa = suKien.target.closest(".nut-xoa-dong");
  if (!nutXoa) return;
  const idx = Number(nutXoa.dataset.index);
  bangKe.splice(idx, 1);
  luuBangKe();
  veBangKe();
});

document.getElementById("nutXoaTatCa").addEventListener("click", () => {
  if (bangKe.length === 0) return;
  bangKe = [];
  luuBangKe();
  veBangKe();
});

document.getElementById("nutXuatCsv").addEventListener("click", xuatFileCsv);

// Khởi chạy ban đầu
khoiTaoDanhSachM();
capNhatHienThiTinhToan();
veBangKe();
