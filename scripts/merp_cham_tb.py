"""Tải "Báo cáo tracking kết quả chụp trưng bày" (MERP Tuấn Việt) và lưu lên SharePoint.

Khoảng ngày: từ ngày 1 của tháng đến hôm nay (giờ VN). Chi nhánh = tất cả, Nhân viên bán hàng = tất cả.
File: /C5-Insight/16_dsr_cham_tb/tb_dsr_mmyy.xlsx (ghi đè mỗi ngày).
Ngày 1 hằng tháng chạy thêm tháng trước trọn tháng, để file tháng trước có đủ dữ liệu sau 19h ngày cuối tháng.
"""
import calendar
import os
import sys
import time
from datetime import date, datetime, timedelta

import requests
from playwright.sync_api import sync_playwright

BASE = "https://tuanviet.com.vn:68"
REPORT_URL = f"{BASE}/Pages/DataQuery.aspx?RPT=RPT_DISPLAY_DETAILS"
GRAPH_API = "https://graph.microsoft.com/v1.0"

MERP_USER = os.environ["MERP_USER"].strip()
MERP_PASSWORD = os.environ["MERP_PASSWORD"].strip()
SHAREPOINT_DOMAIN = os.environ.get("SHAREPOINT_DOMAIN", "88p264.sharepoint.com")
OUT_FOLDER = os.environ.get("OUT_FOLDER", "/C5-Insight/16_dsr_cham_tb")
# Để trống = tự tính. Dạng yyyy-mm-dd để chạy lại một khoảng tùy chọn (file đặt tên theo tháng của "Đến ngày").
FROM_DATE = os.environ.get("FROM_DATE", "").strip()
TO_DATE = os.environ.get("TO_DATE", "").strip()

POPUP = "ASPxPopupControl1_ASPxCallbackPanel1"
SELECT_ALL = f"#{POPUP}_GridPopupData_DXSelAllBtn0"
# Nút DevExpress: ô <input> thật bị ẩn, phải bấm vào khung <div> bao ngoài
OK_BTN = f"#{POPUP}_Submit_CD"
LOGIN_BTN = 'xpath=//input[@name="btnLogin"]/ancestor::div[contains(@class,"dxbButton")][1]'


def vn_today():
    now = datetime.utcnow() + timedelta(hours=7)
    # Luồng pivot xong trễ qua nửa đêm thì vẫn tính là ngày hôm trước
    return (now - timedelta(days=1)).date() if now.hour < 3 else now.date()


def ranges_to_fetch():
    if FROM_DATE and TO_DATE:
        return [(date.fromisoformat(FROM_DATE), date.fromisoformat(TO_DATE))]
    today = vn_today()
    out = [(today.replace(day=1), today)]
    if today.day == 1:
        last_prev = today - timedelta(days=1)
        out.insert(0, (last_prev.replace(day=1), last_prev))
    return out


def graph_drive():
    res = requests.post(
        f"https://login.microsoftonline.com/{os.environ['TENANT_ID']}/oauth2/v2.0/token",
        data={
            "grant_type": "client_credentials",
            "client_id": os.environ["CLIENT_ID"],
            "client_secret": os.environ["CLIENT_SECRET"],
            "scope": "https://graph.microsoft.com/.default",
        },
        timeout=60,
    )
    token = res.json().get("access_token")
    if not token:
        sys.exit(f"❌ Không lấy được token Graph: {res.text[:300]}")
    headers = {"Authorization": f"Bearer {token}"}
    site = requests.get(f"{GRAPH_API}/sites/{SHAREPOINT_DOMAIN}", headers=headers, timeout=60).json()
    drive = requests.get(f"{GRAPH_API}/sites/{site['id']}/drive", headers=headers, timeout=60).json()
    return drive["id"], headers


def pick_all(page, textbox_id, js_name, label):
    """Bấm ô lọc, tích chọn tất cả trong bảng chọn, bấm Ok. Trả về số mục đã chọn."""
    page.evaluate("openNav()")
    page.click(f"#{textbox_id}")
    page.wait_for_selector(SELECT_ALL, state="visible", timeout=60000)
    # Chờ bảng chọn nạp xong danh sách
    page.wait_for_function(
        f"() => !GridPopupData.InCallback() && document.querySelectorAll('#{POPUP}_GridPopupData tr[id*=DXDataRow]').length > 0",
        timeout=60000,
    )
    time.sleep(1)
    page.click(SELECT_ALL)
    time.sleep(1)
    page.click(OK_BTN)
    page.wait_for_function(f"() => !!{js_name}.GetValue()", timeout=60000)
    value = page.evaluate(f"{js_name}.GetValue()")
    n = len([v for v in value.split(",") if v])
    print(f"✅ {label}: đã chọn {n} mục")
    return n


def export(page, d_from, d_to):
    """Đặt ngày, bấm Xuất file (nhanh), lấy file .xlsx mà trang định tải về."""
    url = page.evaluate(
        """async ([a, b]) => {
            window.__dl = null;
            if (!window.__hooked) {
                pnlCallback.EndCallback.RemoveHandler(pnlCallback_EndCallback);
                pnlCallback.EndCallback.AddHandler(function (s, e) {
                    if (s.cpResultAction === "downloadExportFast") { window.__dl = s.cpResultData; s.cpResultAction = ""; }
                    else pnlCallback_EndCallback(s, e);
                });
                window.__hooked = true;
            }
            dteCap00.SetDate(new Date(a[0], a[1] - 1, a[2]));
            dteCap01.SetDate(new Date(b[0], b[1] - 1, b[2]));
            OnExportFast_Click();
            const t0 = Date.now();
            while (!window.__dl && Date.now() - t0 < 600000) await new Promise(r => setTimeout(r, 1000));
            return window.__dl;
        }""",
        [[d_from.year, d_from.month, d_from.day], [d_to.year, d_to.month, d_to.day]],
    )
    if not url:
        raise RuntimeError("Hết 10 phút mà MERP chưa trả file")
    res = page.request.get(BASE + url, timeout=300000)
    if not res.ok:
        raise RuntimeError(f"Tải {url} lỗi {res.status}")
    return res.body()


def main():
    drive_id, headers = graph_drive()
    failed = False
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        page = browser.new_page()
        page.set_default_timeout(120000)

        page.goto(f"{BASE}/login")
        page.fill("#txtUserID_I", MERP_USER)
        page.fill("#txtPassword_I", MERP_PASSWORD)
        page.click(LOGIN_BTN)
        page.wait_for_load_state("networkidle")
        if "/login" in page.url.lower():
            sys.exit("❌ Đăng nhập MERP không được, kiểm tra secret MERP_USER / MERP_PASSWORD")
        print("🔐 Đã đăng nhập MERP")

        page.goto(REPORT_URL)
        page.wait_for_function("() => typeof OnExportFast_Click === 'function' && typeof txtCap0 !== 'undefined'")
        time.sleep(2)
        pick_all(page, "pnlContent_txtCap0_I", "txtCap0", "Chi nhánh")
        pick_all(page, "pnlContent_txtCap1_I", "txtCap1", "Nhân viên bán hàng")

        for d_from, d_to in ranges_to_fetch():
            name = f"tb_dsr_{d_to.strftime('%m%y')}.xlsx"
            print(f"📅 {d_from:%d/%m/%Y} → {d_to:%d/%m/%Y} → {name}")
            try:
                content = export(page, d_from, d_to)
            except Exception as e:
                print(f"❌ Xuất file lỗi: {e}")
                failed = True
                continue
            # File chỉ có dòng tiêu đề nặng ~3 KB: không ghi đè file cũ bằng file rỗng
            if len(content) < 5000:
                print(f"⚠️ File chỉ {len(content)} byte (không có dữ liệu), không tải lên để giữ file cũ")
                failed = True
                continue
            up = requests.put(
                f"{GRAPH_API}/drives/{drive_id}/root:{OUT_FOLDER}/{name}:/content?@microsoft.graph.conflictBehavior=replace",
                headers=headers, data=content, timeout=300,
            )
            if up.ok:
                print(f"✅ {name} ({len(content) // 1024} KB) → SharePoint {OUT_FOLDER}")
            else:
                print(f"❌ Tải lên SharePoint lỗi: {up.status_code} {up.text[:300]}")
                failed = True
        browser.close()
    if failed:
        sys.exit(1)


if __name__ == "__main__":
    main()
