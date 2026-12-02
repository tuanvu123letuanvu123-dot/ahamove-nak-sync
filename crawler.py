import os
import sys
import json
import time
import datetime
import re
import shutil
import threading
from concurrent.futures import ThreadPoolExecutor
import requests
import pandas as pd

# Tải trước nhiều trang cùng lúc cho mỗi trạng thái
PREFETCH = int(os.environ.get('PREFETCH_PAGES', '6'))
POOL = ThreadPoolExecutor(max_workers=PREFETCH)

# Regex loại bỏ ký tự điều khiển không hợp lệ trong Excel XML
ILLEGAL_CHARACTERS_RE = re.compile(r'[\000-\010]|[\013-\014]|[\016-\037]')

def clean_for_excel(val):
    if isinstance(val, str):
        return ILLEGAL_CHARACTERS_RE.sub('', val)
    return val

# Bảng map 18 trạng thái từ code hệ thống sang tên hiển thị Tiếng Việt trên giao diện
STATUS_DICT = {
    "VERIFYING": "Chờ xác nhận",
    "PICKUP_FAILED": "Lấy hàng thất bại",
    "TRANSPORTING": "Đang về kho",
    "TRANSITING": "Đang luân chuyển",
    "WAITING_FOR_RO": "Đơn chờ tối ưu",
    "NEED_RETURN_TO_PARTNER_EOD": "Trả hàng vào cuối ngày",
    "WH_PENDING": "Xử lý sau",
    "IDLE": "Chờ xử lý theo giờ",
    "ASSIGNING": "Đang tìm",
    "ACCEPTED": "Đã nhận",
    "IN PROCESS": "Đang thực hiện",
    "FAILED": "Giao hàng thất bại",
    "RETURN_PICKING": "Đã tạo chuyển trả hàng",
    "RETURNING": "Đang trả hàng",
    "RETURN_FAILED": "Trả hàng thất bại",
    "RETURNED_TO_PARTNER": "Đã trả hàng thành công",
    "COMPLETED": "Giao thành công",
    "NEED_RETURN_TO_PARTNER_ASAP": "Đã huỷ"
}

FETCH_ERRORS = []
_TOKEN_LOCK = threading.Lock()


def load_config():
    config_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'config.json')
    if not os.path.exists(config_path):
        # Chạy trên GitHub Actions: không có config.json, lấy thông tin từ biến môi trường (GitHub Secrets)
        print("ℹ️ Không có config.json -> dùng biến môi trường (AHAMOVE_LOGIN, SHEET_WEBHOOK)")
        return {}
    with open(config_path, 'r', encoding='utf-8') as f:
        return json.load(f)


def _refresh_info(config):
    """Lấy thông tin gia hạn token từ env AHAMOVE_REFRESH hoặc từ config.json."""
    raw = os.environ.get('AHAMOVE_REFRESH', '').strip()
    if raw:
        info = json.loads(raw)
        if isinstance(info, dict) and isinstance(info.get('data'), dict):
            info = info['data']
    else:
        info = {
            'refresh_token': config.get('refresh_token', ''),
            'mobile': config.get('mobile', ''),
            'imei': config.get('imei', ''),
            'type': config.get('type', 'web'),
        }

    rt = info.get('refresh_token') or info.get('refreshToken')
    mob = info.get('mobile') or info.get('cid') or info.get('phone')
    if not rt or not mob:
        return None
    return {
        'refresh_token': str(rt),
        'mobile': str(mob),
        'imei': str(info.get('imei', '')),
        'type': info.get('type', 'web')
    }


def refresh_access_token(config, base_url='https://api.ahamove.com'):
    """Tự lấy access token mới (hạn ~5 phút) từ refresh_token."""
    info = _refresh_info(config)
    if not info:
        return None
    r = requests.post(
        f"{base_url}/api/v3/public/user/token/refresh",
        json=info,
        timeout=30,
        headers={'Accept': 'application/json', 'Referer': 'https://app.ahamove.com/'}
    )
    if r.status_code != 200:
        raise RuntimeError(
            f"Gia hạn token thất bại: HTTP {r.status_code} {r.text[:150]} "
            "-> cần cập nhật lại refresh_token mới"
        )
    data = r.json()
    data = data.get('data', data) if isinstance(data, dict) else {}
    tok = data.get('token')
    if not tok:
        raise RuntimeError("API gia hạn không trả về token")
    print("🔑 Đã tự gia hạn access token AhaMove")
    return tok


def _login_info(config):
    raw = os.environ.get('AHAMOVE_LOGIN', '').strip()
    if raw:
        info = json.loads(raw)
    else:
        info = {
            'mobile': config.get('mobile', ''),
            'passcode': config.get('passcode', ''),
            'imei': config.get('imei', ''),
        }
    if not isinstance(info, dict) or not info.get('mobile') or not info.get('passcode'):
        return None
    return info


def _err(r):
    try:
        j = r.json()
        return (f"{j.get('code', '')} {j.get('title', '') or j.get('description', '')}")[:160]
    except Exception:
        return r.text[:160]


def login_with_passcode(config, base_url='https://api.ahamove.com'):
    """Tự đăng nhập bằng SĐT + passcode trên thiết bị đã đăng nhập."""
    info = _login_info(config)
    if not info:
        return None
    mobile, code = str(info['mobile']).strip(), str(info['passcode']).strip()
    imei = str(info.get('imei') or '')
    hdr = {
        'Accept': 'application/json',
        'Content-Type': 'application/json',
        'Referer': 'https://app.ahamove.com/',
        'Origin': 'https://app.ahamove.com'
    }
    r = requests.post(
        f"{base_url}/v4/auth/methods",
        json={'mobile': mobile, 'client_type': 'user', 'device_type': 'web', 'imei': imei},
        headers=hdr,
        timeout=30
    )
    methods = (r.json() or {}).get('login_methods', []) if r.status_code == 200 else []
    print(f"🔐 Đăng nhập bước 1: HTTP {r.status_code}, cách đăng nhập: {methods or _err(r)}")
    if 'passcode' not in methods:
        raise RuntimeError("Thiết bị này không được đăng nhập bằng passcode (chỉ có OTP)")
    ver = {
        'mobile': mobile, 'client_type': 'user', 'device_type': 'web',
        'imei': imei, 'code': code, 'login_method': 'passcode', 'push': 'web', 'fcm': True
    }
    r2 = requests.post(f"{base_url}/v4/auth/verify", json=ver, headers=hdr, timeout=30)
    if r2.status_code != 200:
        raise RuntimeError(f"Đăng nhập thất bại: HTTP {r2.status_code} {_err(r2)}")
    d = r2.json()
    d = d.get('data', d) if isinstance(d, dict) else {}
    tok = d.get('token')
    if not tok:
        raise RuntimeError("Đăng nhập không trả về token")
    print("🔑 Đã tự đăng nhập AhaMove bằng passcode")
    return tok


def get_fresh_token(config, base_url='https://api.ahamove.com'):
    """Ưu tiên đăng nhập bằng passcode; nếu không có mới dùng refresh_token."""
    if _login_info(config):
        try:
            return login_with_passcode(config, base_url)
        except Exception as e:
            if not _refresh_info(config):
                raise
            print(f"⚠️ {e} → thử gia hạn bằng refresh_token")
    return refresh_access_token(config, base_url)


def get_with_retry(url, headers, config, base_url, tries=3):
    """Gọi API AhaMove, tự gia hạn token nếu 401 và thử lại tối đa 3 lần."""
    last = None
    refreshed = False
    for i in range(tries):
        try:
            r = requests.get(url, headers=headers, timeout=30)
            if r.status_code == 401 and (_login_info(config) or _refresh_info(config)):
                used = r.request.headers.get('Authorization')
                with _TOKEN_LOCK:
                    if headers.get('Authorization') == used:
                        headers['Authorization'] = f"Bearer {get_fresh_token(config, base_url)}"
                refreshed = True
                r = requests.get(url, headers=headers, timeout=30)
            if r.status_code == 200 or (r.status_code in (401, 403) and i == tries - 1):
                return r
            last = f"HTTP {r.status_code}: {r.text[:100]}"
        except Exception as e:
            last = str(e)
        print(f"    [~] Thử lại lần {i + 1}/{tries} ({last})")
        time.sleep(3 * (i + 1))
    raise RuntimeError(last)


def format_timestamp(ts):
    if not ts:
        return ""
    try:
        return datetime.datetime.fromtimestamp(float(ts)).strftime('%d/%m/%Y %H:%M:%S')
    except Exception:
        return str(ts)


def parse_status_logs(point):
    """Lấy các mốc thời gian từ lịch sử trạng thái (status_logs) của kiện hàng."""
    logs = sorted(
        (lg for lg in (point.get('status_logs') or []) if lg.get('time')),
        key=lambda x: float(x.get('time') or 0)
    )
    out = {
        'pu_done': None, 'pu_first': None, 'pu_first_code': '',
        'dl_first': None, 'dl_first_result': '', 'dl_first_code': '', 'cancel_by': ''
    }
    first_pf = None
    for lg in logs:
        st, t = lg.get('status'), lg.get('time')
        if st == 'PICKUP_FAILED' and first_pf is None and out['pu_done'] is None:
            first_pf = lg
        elif st == 'TRANSPORTING' and out['pu_done'] is None:
            out['pu_done'] = t
        elif st in ('FAILED', 'COMPLETED') and out['pu_done'] is not None and out['dl_first'] is None:
            out['dl_first'] = t
            out['dl_first_result'] = st
            out['dl_first_code'] = lg.get('fail_code', '') if st == 'FAILED' else ''
        elif st == 'NEED_RETURN_TO_PARTNER_ASAP' and lg.get('cancelled_by'):
            out['cancel_by'] = str(lg.get('cancelled_by'))

    if first_pf is not None and (out['pu_done'] is None or float(first_pf['time']) <= float(out['pu_done'])):
        out['pu_first'] = first_pf['time']
        out['pu_first_code'] = first_pf.get('fail_code', '')
    else:
        out['pu_first'] = out['pu_done']

    if out['dl_first_result'] == 'FAILED' and not out['dl_first_code'] and (point.get('fail_delivery_count') or 0) == 1:
        out['dl_first_code'] = point.get('fail_code', '')
    return out


def extract_package_row(point, pickup_info, status_key, status_vn):
    """Chuyển đổi 1 kiện hàng từ JSON sang dict phẳng cho bảng dữ liệu."""
    sender_name = pickup_info.get('name', '')
    sender_phone = pickup_info.get('mobile', '')
    pickup_address = pickup_info.get('address', '')
    pickup_fail_comment = pickup_info.get('pickup_fail_comment', '')
    pickup_proof = pickup_info.get('pop_fail_info', '')

    items_desc = [
        f"{item.get('name', '')} (SL: {item.get('num', 1)}, Giá: {item.get('price', 0):,})"
        for item in point.get('items', [])
    ]
    items_str = "; ".join(items_desc)

    firstmile = point.get('firstmile_phase') or {}
    lastmile = point.get('lastmile_phase') or {}
    wh_info = point.get('wh_info') or {}

    _create_ts = point.get('create_time') or point.get('request_time')
    _date_str = ""
    if _create_ts:
        try:
            _date_str = datetime.datetime.fromtimestamp(float(_create_ts)).strftime('%d/%m/%Y')
        except Exception:
            pass

    _pod = point.get('proof_of_delivery') or {}
    _lg = parse_status_logs(point)

    return {
        "Mã kiện hàng":             point.get('tracking_number') or point.get('_id', ''),
        "Ngày":                      _date_str,
        "Trạng thái":                status_vn,
        "Mã trạng thái":             status_key,
        "Người gửi":                 sender_name,
        "SĐT người gửi":             sender_phone,
        "Địa chỉ lấy hàng":          pickup_address,
        "Người nhận":                point.get('name', ''),
        "SĐT người nhận":            point.get('mobile', ''),
        "Email người nhận":          point.get('email', ''),
        "Địa chỉ giao hàng":         point.get('address', ''),
        "Tiền thu hộ (COD)":         point.get('cod', 0),
        "Giá trị hàng":              point.get('item_value', 0),
        "Ghi chú đơn":               point.get('remarks', ''),
        "Kho phụ trách":             wh_info.get('wh_name', ''),
        "Mã kho":                    wh_info.get('wh_code', ''),
        "Địa chỉ kho":               wh_info.get('wh_address', ''),
        "3PL Vendor (Lấy hàng)":     firstmile.get('vendor_id', ''),
        "3PL Vendor (Giao hàng)":    lastmile.get('vendor_id', ''),
        "Đơn vị giao (Lastmile)":    lastmile.get('delivery_provider', ''),
        "Phí Firstmile":             firstmile.get('total_fee', ''),
        "Mã phân loại tuyến":        point.get('sorting_code', ''),
        "Loại dịch vụ":              pickup_info.get('shipping_type', ''),
        "Seller ID":                 pickup_info.get('seller_id', ''),
        "Seller Code":               pickup_info.get('seller_short_code', ''),
        "Số lần lấy thất bại":       point.get('fail_pickup_attempts', 0),
        "Mã lỗi lấy thất bại":       pickup_info.get('pickup_fail_code', ''),
        "Lý do thất bại / huỷ":      point.get('cancel_comment') or point.get('fail_comment') or pickup_fail_comment,
        "Số lần giao thất bại":      point.get('fail_delivery_count', 0),
        "Thời gian tạo đơn":         format_timestamp(_create_ts),
        "Thời gian lấy hàng":        format_timestamp(pickup_info.get('pickup_time')),
        "Thời gian lấy thất bại":    format_timestamp(pickup_info.get('pickup_fail_time')),
        "Thời gian hoàn thành":      format_timestamp(point.get('complete_time')),
        "Thời gian huỷ":             format_timestamp(point.get('cancel_time')),
        "Thời gian pickup done":     format_timestamp(_lg['pu_done']),
        "Thời gian lấy lần đầu":     format_timestamp(_lg['pu_first']),
        "Mã lỗi lấy lần đầu":        _lg['pu_first_code'],
        "Thời gian giao lần đầu":    format_timestamp(_lg['dl_first']),
        "Kết quả giao lần đầu":      _lg['dl_first_result'],
        "Mã lỗi giao lần đầu":       _lg['dl_first_code'],
        "Mã lỗi giao":               point.get('fail_code', ''),
        "Huỷ bởi":                   _lg['cancel_by'],
        "Partner":                   point.get('partner', ''),
        "Chế độ vận hành":           point.get('operation_mode', ''),
        "Cân nặng (gram)":           point.get('weight', 0),
        "Cân nặng tính phí (gram)":  point.get('billable_weight', 0),
        "Kích thước (DxRxC)":        f"{point.get('length', 0)}x{point.get('width', 0)}x{point.get('height', 0)}",
        "Chi tiết sản phẩm":         items_str,
        "Link ảnh giao hàng (POD)":  "; ".join((_pod.get('photo') or [])[:3]),
        "Link ảnh hàng hoá (POD)":   "; ".join((_pod.get('goods') or [])[:3]),
        "Link ảnh bằng chứng lấy":   point.get('pop_info') or pickup_proof,
        "ID đơn hệ thống":           point.get('_id', '')
    }


def fetch_chunk_for_status(base_url, headers, config, status_key, from_time, to_time, pickup_vendor_filter, page_limit=100, delay=0.2):
    """Quét toàn bộ trang của 1 trạng thái trong 1 khung thời gian nhỏ và lọc đúng 3PL pickup vendor."""
    matched_packages = []
    scanned_count = 0
    page = 0

    def _url(p):
        return (
            f"{base_url}/web/api/v2/warehouse/packages"
            f"?type=1N&status={requests.utils.quote(status_key)}"
            f"&limit={page_limit}&offset={p}"
            f"&from_time={from_time}&to_time={to_time}"
        )

    prefetched = {}

    def _get_page(p):
        if p not in prefetched:
            for q in range(p, p + PREFETCH):
                prefetched[q] = POOL.submit(get_with_retry, _url(q), headers, config, base_url)
        return prefetched.pop(p).result()

    while True:
        try:
            resp = _get_page(page)
            if resp.status_code != 200:
                print(f"    [!] Lỗi HTTP {resp.status_code} ({status_key} trang {page}): {resp.text[:100]}")
                FETCH_ERRORS.append(f"{status_key} trang {page}: HTTP {resp.status_code}")
                break

            groups = resp.json().get('data', [])
            if not groups:
                break

            batch_packages_count = 0
            for group in groups:
                path = group.get('path', [])
                if not path:
                    continue

                pickup_info = path[0]
                for idx, point in enumerate(path):
                    if idx == 0 and 'tracking_number' not in point:
                        continue

                    batch_packages_count += 1
                    scanned_count += 1

                    # Chỉ giữ đơn có 3PL Pickup (firstmile_phase.vendor_id) khớp bộ lọc (vd: nak)
                    firstmile_vendor = ((point.get('firstmile_phase') or {}).get('vendor_id') or '').strip().lower()
                    if pickup_vendor_filter and firstmile_vendor != pickup_vendor_filter:
                        continue

                    pkg_row = extract_package_row(point, pickup_info, status_key, STATUS_DICT.get(status_key, status_key))
                    matched_packages.append(pkg_row)

            if batch_packages_count == 0:
                break

            page += 1
            if batch_packages_count < page_limit:
                break

            if page % PREFETCH == 0:
                time.sleep(delay)

        except Exception as e:
            print(f"    [!] Ngoại lệ khi tải {status_key} trang {page}: {e}")
            FETCH_ERRORS.append(f"{status_key} trang {page}: {e}")
            break

    return matched_packages, scanned_count


def build_time_chunks(from_time, to_time, chunk_days):
    """Chia khoảng thời gian lớn (vd 30 ngày) thành từng đoạn nhỏ để API phân trang ổn định."""
    chunk_sec = max(1, int(chunk_days)) * 86400
    chunks = []
    cur = from_time
    while cur < to_time:
        nxt = min(cur + chunk_sec, to_time)
        chunks.append((cur, nxt))
        cur = nxt
    return chunks


def push_to_google_sheet(webhook_url, df, batch_size=4000):
    if not webhook_url:
        return
    print(f"🌐 Đang đồng bộ {len(df)} dòng dữ liệu lên Google Sheets...")
    columns = list(df.columns)
    all_rows = df.fillna('').values.tolist()
    total_rows = len(all_rows)

    for start_idx in range(0, total_rows, batch_size):
        chunk = all_rows[start_idx:start_idx + batch_size]
        is_first_chunk = (start_idx == 0)
        payload = {
            "is_first": is_first_chunk,
            "headers": columns if is_first_chunk else [],
            "rows": chunk,
            "start_row": start_idx + 2
        }
        ok, last = False, None
        for attempt in range(3):
            try:
                r = requests.post(webhook_url, json=payload, allow_redirects=True, timeout=120)
                body = r.text[:200]
                if r.status_code == 200 and '"status":"ok"' in body.replace(' ', ''):
                    ok = True
                    break
                last = f"HTTP {r.status_code}: {body}"
            except Exception as e:
                last = str(e)
            print(f"    [~] Gửi lại đợt từ dòng {start_idx + 1} (lần {attempt + 1}/3): {last}")
            time.sleep(5 * (attempt + 1))
        if not ok:
            raise RuntimeError(f"Không gửi được dữ liệu lên Google Sheet tại dòng {start_idx + 1}: {last}")
        print(f"    ✓ Đã gửi dòng {start_idx + 1} -> {min(start_idx + batch_size, total_rows)} / {total_rows}")
    print("✅ Hoàn tất đồng bộ lên Google Sheets!")


def run_crawler():
    start_time = time.time()
    FETCH_ERRORS.clear()  # reset lỗi của lần chạy trước (quan trọng khi chạy theo lịch)
    config = load_config()

    base_url = config.get('base_url', 'https://api.ahamove.com')
    token = get_fresh_token(config, base_url) or os.environ.get('AHAMOVE_TOKEN') or config.get('token')
    if not token:
        raise RuntimeError("Thiếu token hoặc refresh_token trong config.json / biến môi trường")

    lookback_days = config.get('lookback_days', 33)
    chunk_days = config.get('chunk_days', 3)
    pickup_vendor_filter = (config.get('pickup_vendor_filter') or 'nak').strip().lower()
    page_limit = config.get('page_limit', 100)
    delay = config.get('delay_between_requests', 0.2)

    base_dir = os.path.dirname(os.path.abspath(__file__))
    output_cfg = config.get('output_dir', './data')
    output_dir = output_cfg if os.path.isabs(output_cfg) else os.path.join(base_dir, output_cfg)
    os.makedirs(output_dir, exist_ok=True)

    headers = {
        'Authorization': f"Bearer {token}",
        'Referer': 'https://app.ahamove.com/',
        'User-Agent': 'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/157.0.0.0 Safari/537.36',
        'Accept': 'application/json, text/plain, */*'
    }

    to_time = int(time.time())
    from_time = to_time - (lookback_days * 86400)
    chunks = build_time_chunks(from_time, to_time, chunk_days)

    now_str = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
    time_label = datetime.datetime.now().strftime('%d/%m/%Y %H:%M:%S')

    print("=" * 60)
    print(f"🚀 CRAWL AHAMOVE WAREHOUSE ({lookback_days} NGÀY - 3PL PICKUP: {pickup_vendor_filter.upper()})")
    print(f"🕒 Thời điểm chạy: {time_label}")
    print(f"📅 Khung giờ: {format_timestamp(from_time)} -> {format_timestamp(to_time)} ({len(chunks)} đợt x {chunk_days} ngày)")
    print("=" * 60)

    all_data_by_status = {}
    flat_rows = []
    seen_keys = set()
    total_scanned = 0

    for status_key, status_vn in STATUS_DICT.items():
        print(f"--> Đang quét tab: [{status_vn}] (code: {status_key})...")
        status_rows = []
        status_scanned = 0

        for idx, (c_from, c_to) in enumerate(chunks, 1):
            pkgs, scanned = fetch_chunk_for_status(
                base_url=base_url,
                headers=headers,
                config=config,
                status_key=status_key,
                from_time=c_from,
                to_time=c_to,
                pickup_vendor_filter=pickup_vendor_filter,
                page_limit=page_limit,
                delay=delay
            )
            status_scanned += scanned
            for row in pkgs:
                dedup_key = (row.get("ID đơn hệ thống"), row.get("Mã kiện hàng"), status_key)
                if dedup_key not in seen_keys:
                    seen_keys.add(dedup_key)
                    status_rows.append(row)

        total_scanned += status_scanned
        if status_rows:
            all_data_by_status[status_key] = status_rows
            flat_rows.extend(status_rows)
        print(f"    => Xong [{status_vn}]: Khớp {pickup_vendor_filter.upper()} = {len(status_rows)} đơn (đã quét {status_scanned} đơn).")

    print("-" * 60)
    print(f"📊 TỔNG KẾT: Đã quét {total_scanned} đơn, lọc được {len(flat_rows)} đơn có 3PL Pickup = {pickup_vendor_filter.upper()}.")

    if not flat_rows:
        print(f"[!] Không có đơn hàng nào có 3PL Pickup = {pickup_vendor_filter.upper()} trong {lookback_days} ngày qua.")
        return

    if FETCH_ERRORS:
        # Dữ liệu thiếu -> không đụng Google Sheet, giữ dữ liệu cũ
        raise RuntimeError(f"Có {len(FETCH_ERRORS)} lỗi khi tải dữ liệu: {FETCH_ERRORS[:5]}")

    df_all = pd.DataFrame(flat_rows).map(clean_for_excel)
    webhook = os.environ.get('SHEET_WEBHOOK') or config.get('google_sheet_webhook')
    if not webhook:
        raise RuntimeError("Thiếu google_sheet_webhook trong config.json -> không đẩy được lên Google Sheet")
    if webhook:
        push_to_google_sheet(webhook, df_all)

    elapsed = round(time.time() - start_time, 1)
    print(f"✅ Hoàn thành toàn bộ quy trình trong {elapsed} giây!")
    print("=" * 60)


# ===================== LỊCH CHẠY LOCAL =====================
# 2 tiếng/lần từ 8h15 đến 0h15 (giờ VN): 8:15, 10:15, ..., 22:15, 0:15
RUN_HOURS = [0, 8, 10, 12, 14, 16, 18, 20, 22]
RUN_MINUTE = 15
VN_OFFSET = datetime.timezone(datetime.timedelta(hours=7))


def next_run_time(now):
    for d in (0, 1):
        day = now.date() + datetime.timedelta(days=d)
        for h in RUN_HOURS:
            t = datetime.datetime(day.year, day.month, day.day, h, RUN_MINUTE, tzinfo=VN_OFFSET)
            if t > now:
                return t


LAST_RUN_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), '.last_run')


def prev_run_time(now):
    """Mốc lịch gần nhất đã qua (<= now)."""
    best = None
    for d in (-1, 0):
        day = now.date() + datetime.timedelta(days=d)
        for h in RUN_HOURS:
            t = datetime.datetime(day.year, day.month, day.day, h, RUN_MINUTE, tzinfo=VN_OFFSET)
            if t <= now and (best is None or t > best):
                best = t
    return best


def _read_last_run():
    try:
        with open(LAST_RUN_FILE, encoding='utf-8') as f:
            return float(f.read().strip())
    except Exception:
        return 0.0


RETRY_MINUTES = 10   # lỗi (mất mạng...) -> thử lại sau 10 phút
RETRY_TIMES = 3


def _run_once(label):
    """Chạy 1 lượt; lỗi thì thử lại sau RETRY_MINUTES phút (tối đa RETRY_TIMES lần, không lấn sang mốc sau)."""
    for attempt in range(RETRY_TIMES + 1):
        try:
            run_crawler()
            with open(LAST_RUN_FILE, 'w', encoding='utf-8') as f:
                f.write(str(time.time()))   # chỉ ghi khi chạy THÀNH CÔNG
            return True
        except Exception as e:
            print(f"❌ LỖI lần chạy {label} (lần {attempt + 1}): {str(e)[:300]}", flush=True)
        nxt = next_run_time(datetime.datetime.now(VN_OFFSET))
        if attempt == RETRY_TIMES or (nxt - datetime.datetime.now(VN_OFFSET)).total_seconds() < (RETRY_MINUTES + 15) * 60:
            break
        print(f"🔁 Thử lại sau {RETRY_MINUTES} phút...", flush=True)
        time.sleep(RETRY_MINUTES * 60)
    return False


def run_scheduler():
    print(f"🕒 Chế độ lịch: {', '.join(f'{h:02d}:{RUN_MINUTE:02d}' for h in RUN_HOURS)} (giờ VN)", flush=True)
    # Chạy bù: nếu máy tắt/khởi động lại làm lỡ mốc gần nhất thì chạy ngay
    prev = prev_run_time(datetime.datetime.now(VN_OFFSET))
    if prev and _read_last_run() < prev.timestamp():
        print(f"⚠️ Đã lỡ mốc {prev:%d/%m %H:%M} -> chạy bù ngay", flush=True)
        _run_once(f"bù {prev:%H:%M}")
    while True:
        nxt = next_run_time(datetime.datetime.now(VN_OFFSET))
        print(f"⏳ Lần chạy tiếp theo: {nxt:%d/%m %H:%M}", flush=True)
        # ngủ từng phút và so với giờ thật -> Mac sleep/wake không làm lệch lịch
        while datetime.datetime.now(VN_OFFSET) < nxt:
            time.sleep(min(60, max(1, (nxt - datetime.datetime.now(VN_OFFSET)).total_seconds())))
        _run_once(f"{nxt:%H:%M}")


if __name__ == "__main__":
    if "--schedule" in sys.argv:
        run_scheduler()
    else:
        try:
            run_crawler()
            with open(LAST_RUN_FILE, 'w', encoding='utf-8') as f:
                f.write(str(time.time()))   # chạy tay thành công cũng tính là đã chạy -> lịch không chạy bù trùng
        except Exception as e:
            print(f"❌ LỖI: {e}")
            sys.exit(1)
