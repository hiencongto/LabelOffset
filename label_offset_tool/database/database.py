import socket

try:
    import win32com.client
    HAS_WIN32 = True
except ImportError:
    HAS_WIN32 = False


def get_local_ips() -> list:
    """Lấy danh sách IPv4 của máy hiện tại (loại trừ 127.0.0.1)."""
    ips = []
    try:
        hostname = socket.gethostname()
        for info in socket.getaddrinfo(hostname, None, socket.AF_INET):
            ip = info[4][0]
            if ip and not ip.startswith("127.") and ip not in ips:
                ips.append(ip)
    except Exception:
        pass
    try:
        with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as s:
            s.connect(("10.20.10.10", 1433))
            ip = s.getsockname()[0]
            if ip and not ip.startswith("127.") and ip not in ips:
                ips.insert(0, ip)
    except Exception:
        pass
    return ips


def detect_active_label_from_db(db_cfg: dict) -> dict:
    """
    Truy vấn DB MES (YN_Airbag) theo IP máy hiện tại để xác định
    mã tem (ITEM_NO.btw) mà hệ thống AB vừa in / đang sử dụng.
    Trả về dict thông tin hoặc {} nếu không xác định được / lỗi kết nối.
    """
    if not HAS_WIN32 or not db_cfg or not db_cfg.get("enabled", True):
        return {}

    server = str(db_cfg.get("server", "")).strip()
    database = str(db_cfg.get("database", "")).strip()
    username = str(db_cfg.get("username", "")).strip()
    password = str(db_cfg.get("password", ""))
    timeout = int(db_cfg.get("timeout_sec", 3) or 3)
    if not server or not database or not username:
        return {}

    manual_ip = str(db_cfg.get("machine_ip", "")).strip()
    ips = [manual_ip] if manual_ip else get_local_ips()
    valid_ips = [ip for ip in ips if all(c in "0123456789." for c in ip) and ip]
    if not valid_ips:
        return {}

    ip_list_sql = ", ".join(f"'{ip}'" for ip in valid_ips)
    sql = f"""
    SELECT TOP 1
        LTRIM(RTRIM(ISNULL(w.p_line, ''))) AS p_line,
        LTRIM(RTRIM(ISNULL(w.IP, ''))) AS ip,
        CASE
            WHEN p.create_date IS NOT NULL AND p.create_date >= w.create_date
                THEN LTRIM(RTRIM(ISNULL(p.product_name, '')))
            ELSE LTRIM(RTRIM(ISNULL(w.product_name, '')))
        END AS product_name,
        CASE
            WHEN p.create_date IS NOT NULL AND p.create_date >= w.create_date
                THEN LTRIM(RTRIM(ISNULL(p.p_qad_no, '')))
            ELSE LTRIM(RTRIM(ISNULL(w.p_qad_no, '')))
        END AS p_qad_no,
        CASE
            WHEN p.create_date IS NOT NULL AND p.create_date >= w.create_date
                THEN LTRIM(RTRIM(ISNULL(cs.ITEM_NO, '')))
            ELSE LTRIM(RTRIM(ISNULL(NULLIF(cs.ITEM_NO, ''), ISNULL(w.item_code, ''))))
        END AS item_no,
        CONVERT(VARCHAR(19),
            CASE
                WHEN p.create_date IS NOT NULL AND p.create_date >= w.create_date THEN p.create_date
                ELSE w.create_date
            END, 120
        ) AS create_date
    FROM AB_worklog w WITH (NOLOCK)
    OUTER APPLY (
        SELECT TOP 1 l.p_qad_no, l.product_name, l.create_date
        FROM print_barcode_log l WITH (NOLOCK)
        WHERE l.p_line = w.p_line
        ORDER BY l.create_date DESC
    ) p
    OUTER APPLY (
        SELECT TOP 1 h.ITEM_NO
        FROM HMT_SEW_CS h WITH (NOLOCK)
        WHERE h.FLAG = 1
          AND (
              (p.create_date IS NOT NULL AND p.create_date >= w.create_date
               AND (h.QAD_NO = LTRIM(RTRIM(p.p_qad_no)) OR h.PRODUCT_NAME = LTRIM(RTRIM(p.product_name))))
              OR ((p.create_date IS NULL OR p.create_date < w.create_date)
                  AND (h.ITEM_NO = LTRIM(RTRIM(w.item_code)) OR h.QAD_NO = LTRIM(RTRIM(w.p_qad_no))))
          )
        ORDER BY CASE WHEN h.P_LINE_NO = w.p_line THEN 0 ELSE 1 END, h.CRE_DA DESC
    ) cs
    WHERE w.IP IN ({ip_list_sql}) AND w.flag <> 2
    ORDER BY w.create_date DESC
    """

    conn = None
    rs = None
    try:
        conn_str = (
            f"Provider=SQLOLEDB.1;Data Source={server};Initial Catalog={database};"
            f"User ID={username};Password={password};"
            f"Connect Timeout={timeout};"
        )
        conn = win32com.client.Dispatch("ADODB.Connection")
        conn.ConnectionTimeout = timeout
        conn.CommandTimeout = timeout
        conn.Open(conn_str)
        rs, _ = conn.Execute(sql)
        if rs is None or rs.EOF:
            return {"_no_record": True, "ips": valid_ips}
        item_no = str(rs.Fields("item_no").Value or "").strip()
        product_name = str(rs.Fields("product_name").Value or "").strip()
        p_qad_no = str(rs.Fields("p_qad_no").Value or "").strip()
        p_line = str(rs.Fields("p_line").Value or "").strip()
        ip = str(rs.Fields("ip").Value or "").strip()
        create_date = str(rs.Fields("create_date").Value or "").strip()
        return {
            "item_no": item_no,
            "btw_name": f"{item_no}.btw" if item_no else "",
            "product_name": product_name,
            "p_qad_no": p_qad_no,
            "p_line": p_line,
            "ip": ip,
            "create_date": create_date,
        }
    except Exception as exc:
        return {"_error": str(exc), "ips": valid_ips}
    finally:
        if rs is not None:
            try:
                rs.Close()
            except Exception:
                pass
        if conn is not None:
            try:
                conn.Close()
            except Exception:
                pass