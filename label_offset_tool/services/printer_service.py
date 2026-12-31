try:
    import win32print
    import win32con
    HAS_WIN32PRINT = True
except ImportError:
    HAS_WIN32PRINT = False


class PrinterDarknessService:
    """Đọc/ghi độ đậm nhạt (Darkness) trên Driver máy in Windows (Citizen CL-E730)."""

    def __init__(self, printer_name: str = "", devmode_offset=None):
        self.printer_name = (printer_name or "").strip()
        self.devmode_offset = (
            int(devmode_offset) if devmode_offset is not None else None
        )

    def resolve_printer_name(self) -> str:
        if self.printer_name:
            return self.printer_name
        if not HAS_WIN32PRINT:
            return ""
        try:
            flags = win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS
            printers = [p[2] for p in win32print.EnumPrinters(flags)]
            for name in printers:
                low = name.lower()
                if "citizen" in low or "cl-e730" in low or "cle730" in low:
                    return name
        except Exception:
            pass
        try:
            return win32print.GetDefaultPrinter()
        except Exception:
            return ""

    def read_driver_darkness(self):
        """Trả về giá trị darkness (int) từ Driver DEVMODE, hoặc None nếu chưa cấu hình/không đọc được."""
        if not HAS_WIN32PRINT or self.devmode_offset is None:
            return None
        name = self.resolve_printer_name()
        if not name:
            return None
        h_printer = None
        try:
            h_printer = win32print.OpenPrinter(name)
            info = win32print.GetPrinter(h_printer, 2)
            dm = info.get("pDevMode")
            if dm is None or not dm.DriverData:
                return None
            data = dm.DriverData
            if 0 <= self.devmode_offset < len(data):
                return int(data[self.devmode_offset])
            return None
        except Exception:
            return None
        finally:
            if h_printer is not None:
                try:
                    win32print.ClosePrinter(h_printer)
                except Exception:
                    pass

    def write_driver_darkness(self, value: int) -> bool:
        """Ghi giá trị darkness (int) vào Driver DEVMODE của máy in Windows."""
        if not HAS_WIN32PRINT or self.devmode_offset is None:
            return False
        name = self.resolve_printer_name()
        if not name:
            return False
        h_printer = None
        try:
            try:
                h_printer = win32print.OpenPrinter(
                    name, {"DesiredAccess": win32print.PRINTER_ALL_ACCESS}
                )
            except Exception:
                h_printer = win32print.OpenPrinter(name)

            info = win32print.GetPrinter(h_printer, 2)
            dm = info.get("pDevMode")
            if dm is None or not dm.DriverData:
                return False
            buf = bytearray(dm.DriverData)
            if not (0 <= self.devmode_offset < len(buf)):
                return False
            buf[self.devmode_offset] = max(0, min(255, int(value)))
            dm.DriverData = bytes(buf)
            win32print.DocumentProperties(
                0,
                h_printer,
                name,
                dm,
                dm,
                win32con.DM_IN_BUFFER | win32con.DM_OUT_BUFFER,
            )
            win32print.SetPrinter(h_printer, 2, info, 0)
            return True
        finally:
            if h_printer is not None:
                try:
                    win32print.ClosePrinter(h_printer)
                except Exception:
                    pass

    def calibrate_driver_darkness(self, hwnd: int = 0):
        """
        Mở Printing Preferences để người dùng đổi Darkness đi 1 mức rồi bấm OK,
        từ đó tự dò vị trí byte lưu Darkness trong DriverData.
        Trả về (offset, new_value) hoặc None nếu hủy / không phát hiện thay đổi.
        """
        if not HAS_WIN32PRINT:
            raise RuntimeError("Chưa cài thư viện pywin32 (win32print).")
        name = self.resolve_printer_name()
        if not name:
            raise RuntimeError("Không tìm thấy máy in Windows phù hợp.")

        h_printer = None
        try:
            h_printer = win32print.OpenPrinter(name)
            info = win32print.GetPrinter(h_printer, 2)
            dm = info.get("pDevMode")
            if dm is None or not dm.DriverData:
                raise RuntimeError(f"Driver máy in '{name}' không có dữ liệu DEVMODE.")

            before = bytes(dm.DriverData)
            res = win32print.DocumentProperties(
                hwnd,
                h_printer,
                name,
                dm,
                dm,
                win32con.DM_IN_PROMPT | win32con.DM_IN_BUFFER | win32con.DM_OUT_BUFFER,
            )
            if res != win32con.IDOK:
                return None

            after = bytes(dm.DriverData)
            if len(before) != len(after):
                return None

            candidates = []
            for i in range(len(before)):
                if before[i] != after[i] and after[i] <= 30 and before[i] <= 30:
                    candidates.append((i, after[i]))

            if not candidates:
                return None

            # Ưu tiên byte có mức thay đổi hợp lý (thường thay đổi 1..20)
            best_idx, best_val = candidates[0]
            self.devmode_offset = best_idx

            # Lưu lại DEVMODE mới xuống máy in luôn nếu có quyền
            try:
                h_write = win32print.OpenPrinter(
                    name, {"DesiredAccess": win32print.PRINTER_ALL_ACCESS}
                )
                info_w = win32print.GetPrinter(h_write, 2)
                info_w["pDevMode"] = dm
                win32print.SetPrinter(h_write, 2, info_w, 0)
                win32print.ClosePrinter(h_write)
            except Exception:
                pass

            return best_idx, best_val
        finally:
            if h_printer is not None:
                try:
                    win32print.ClosePrinter(h_printer)
                except Exception:
                    pass
