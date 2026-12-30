import os

try:
    import pythoncom
    import win32com.client
    HAS_WIN32 = True
except ImportError:
    HAS_WIN32 = False

try:
    from PIL import Image, ImageTk
    HAS_PIL = True
except ImportError:
    HAS_PIL = False


class BarTenderService:
    """Wrapper COM ẩn để dịch chuyển toàn bộ đối tượng trên phôi .btw gốc."""

    def __init__(self, progids: list, units_mm: int, printer_name: str = ""):
        self.progids = progids
        self.units_mm = units_mm
        self.printer_name = printer_name

    def _create_app(self):
        if not HAS_WIN32:
            raise RuntimeError(
                "Chưa cài thư viện pywin32. Chạy lệnh: pip install -r requirements.txt"
            )
        last_err = None
        for progid in self.progids:
            try:
                bt_app = win32com.client.Dispatch(progid)
                bt_app.Visible = False
                return bt_app
            except Exception as exc:
                last_err = exc
        raise RuntimeError(
            f"Không thể khởi tạo BarTender COM ({', '.join(self.progids)}).\nChi tiết: {last_err}"
        )

    def _apply_offset(self, bt_format, dx_mm: float, dy_mm: float) -> int:
        if abs(dx_mm) < 1e-9 and abs(dy_mm) < 1e-9:
            return 0

        try:
            bt_format.MeasurementUnits = self.units_mm
        except Exception:
            pass

        try:
            objs = bt_format.Objects
        except Exception as exc:
            # BarTender < 9.3 (vd: BarTender 7) không có Format.Objects -> báo lỗi <unknown>.Objects
            if "Objects" in str(exc) or isinstance(exc, AttributeError):
                return self._apply_offset_via_pagesetup(bt_format, dx_mm, dy_mm)
            raise

        count = int(objs.Count)
        moved = 0

        # BarTender COM collection dùng index 1..Count
        for i in range(1, count + 1):
            obj = objs.Item(i)
            try:
                obj.X = float(obj.X) + dx_mm
                obj.Y = float(obj.Y) + dy_mm
                moved += 1
            except Exception:
                continue
        return moved

    def _get_pagesetup_dim(self, ps, prop_name: str) -> float:
        """Đọc thuộc tính kích thước/lề trên PageSetup (hỗ trợ cả BarTender 7 dùng tham số units và bản mới)."""
        val = getattr(ps, prop_name)
        if callable(val):
            try:
                return float(val(self.units_mm))
            except Exception:
                did = ps._oleobj_.GetIDsOfNames(prop_name)
                return float(
                    ps._oleobj_.Invoke(
                        did, 0, pythoncom.DISPATCH_PROPERTYGET, 1, self.units_mm
                    )
                )
        return float(val)

    def _set_pagesetup_dim(self, ps, prop_name: str, value: float) -> None:
        """Ghi thuộc tính kích thước/lề trên PageSetup (hỗ trợ cả BarTender 7 dùng tham số units và bản mới)."""
        cur = getattr(ps, prop_name)
        if callable(cur):
            did = ps._oleobj_.GetIDsOfNames(prop_name)
            ps._oleobj_.Invoke(
                did, 0, pythoncom.DISPATCH_PROPERTYPUT, 0, self.units_mm, float(value)
            )
        else:
            setattr(ps, prop_name, float(value))

    def _apply_offset_via_pagesetup(self, bt_format, dx_mm: float, dy_mm: float) -> int:
        """
        Fallback cho BarTender cũ (< 9.3, như BarTender 7) không có Format.Objects:
        dịch chuyển toàn bộ tem thông qua lề PageSetup (MarginLeft / MarginTop).
        """
        try:
            ps = bt_format.PageSetup
        except Exception as exc:
            raise RuntimeError(
                "Phiên bản BarTender đang cài không hỗ trợ Format.Objects hoặc PageSetup.\n"
                f"Chi tiết: {exc}"
            ) from exc

        try:
            ps.Units = self.units_mm
        except Exception:
            pass

        ml = self._get_pagesetup_dim(ps, "MarginLeft")
        mt = self._get_pagesetup_dim(ps, "MarginTop")
        mr = self._get_pagesetup_dim(ps, "MarginRight")
        mb = self._get_pagesetup_dim(ps, "MarginBottom")

        new_ml = round(ml + dx_mm, 3)
        new_mt = round(mt + dy_mm, 3)

        if new_ml < 0 or new_mt < 0:
            raise RuntimeError(
                "Phiên bản BarTender trên máy (BarTender < 9.3) không hỗ trợ thuộc tính "
                "Format.Objects để dịch từng đối tượng, nên chỉ có thể dịch qua lề PageSetup (>= 0 mm).\n\n"
                f"Lề hiện tại: MarginLeft = {ml:.2f} mm, MarginTop = {mt:.2f} mm.\n"
                f"Không thể đặt lề âm: MarginLeft = {new_ml:.2f} mm, MarginTop = {new_mt:.2f} mm.\n\n"
                "Giải pháp: Nâng cấp BarTender lên bản 9.3+ (hoặc 10.x), hoặc chỉnh offset âm "
                "trong Printer Driver / phôi gốc."
            )

        new_mr = max(0.0, round(mr - dx_mm, 3))
        new_mb = max(0.0, round(mb - dy_mm, 3))

        self._set_pagesetup_dim(ps, "MarginLeft", new_ml)
        self._set_pagesetup_dim(ps, "MarginTop", new_mt)
        try:
            self._set_pagesetup_dim(ps, "MarginRight", new_mr)
            self._set_pagesetup_dim(ps, "MarginBottom", new_mb)
        except Exception:
            pass

        try:
            if not bool(ps.Valid):
                raise RuntimeError(
                    "Không thể dịch chuyển lề tem (PageSetup.Valid = False). "
                    "Độ lệch vượt quá khổ giấy hoặc bị khóa kích thước tem trong BarTender 7."
                )
        except AttributeError:
            pass

        return 1

    def _apply_sample_values(self, bt_format, sample_values: dict) -> None:
        for key, val in sample_values.items():
            try:
                bt_format.SetNamedSubStringValue(key, str(val))
            except Exception:
                continue

    def _save_as(self, bt_format, dest_path: str) -> None:
        os.makedirs(os.path.dirname(dest_path), exist_ok=True)
        bt_format.SaveAs(dest_path, True)

    def generate_offset_file(self, master_path: str, dest_path: str, dx_mm: float, dy_mm: float) -> int:
        bt_app = None
        bt_format = None
        try:
            bt_app = self._create_app()
            bt_format = bt_app.Formats.Open(master_path, False, "")
            moved = self._apply_offset(bt_format, dx_mm, dy_mm)
            self._save_as(bt_format, dest_path)
            return moved
        finally:
            if bt_format is not None:
                try:
                    bt_format.Close(1)
                except Exception:
                    pass
            if bt_app is not None:
                try:
                    bt_app.Quit(1)
                except Exception:
                    pass

    def test_print(
        self,
        master_path: str,
        temp_path: str,
        dx_mm: float,
        dy_mm: float,
        sample_values: dict,
    ) -> int:
        bt_app = None
        bt_format = None
        try:
            bt_app = self._create_app()
            bt_format = bt_app.Formats.Open(master_path, False, "")
            moved = self._apply_offset(bt_format, dx_mm, dy_mm)
            if self.printer_name:
                try:
                    bt_format.PrintSetup.PrinterName = self.printer_name
                except Exception:
                    try:
                        bt_format.Printer = self.printer_name
                    except Exception:
                        pass
            self._apply_sample_values(bt_format, sample_values)
            self._save_as(bt_format, temp_path)
            bt_format.PrintOut(False, False)
            return moved
        finally:
            if bt_format is not None:
                try:
                    bt_format.Close(1)
                except Exception:
                    pass
            if bt_app is not None:
                try:
                    bt_app.Quit(1)
                except Exception:
                    pass

    def export_preview(
        self, master_path: str, img_path: str, sample_values: dict
    ) -> tuple:
        """
        Xuất ảnh xem trước từ phôi gốc bằng BarTender COM.
        Trả về (img_path, label_width_mm, label_height_mm).
        """
        bt_app = None
        bt_format = None
        os.makedirs(os.path.dirname(img_path), exist_ok=True)
        try:
            bt_app = self._create_app()
            bt_format = bt_app.Formats.Open(master_path, False, "")
            try:
                bt_format.MeasurementUnits = self.units_mm
            except Exception:
                pass
            self._apply_sample_values(bt_format, sample_values)

            # Lấy kích thước tem (mm) nếu BarTender cung cấp
            w_mm, h_mm = 100.0, 50.0
            try:
                ps = bt_format.PageSetup
                w_mm = self._get_pagesetup_dim(ps, "LabelWidth") or 100.0
                h_mm = self._get_pagesetup_dim(ps, "LabelHeight") or 50.0
            except Exception:
                pass

            # ExportToFile(FileName, ImageType, Colors, Resolution, SaveOptions)
            # Colors: 24 = 24-bit color (fallback 1 = mono)
            # Resolution: 0 = screen DPI
            # SaveOptions: 1 = btDoNotSaveChanges
            exported = False
            last_err = None
            for colors in (24, 1):
                try:
                    bt_format.ExportToFile(img_path, "PNG", colors, 0, 1)
                    exported = True
                    break
                except Exception as exc:
                    last_err = exc
            if not exported:
                # Fallback sang BMP nếu BarTender cũ không hỗ trợ PNG
                bmp_path = os.path.splitext(img_path)[0] + ".bmp"
                bt_format.ExportToFile(bmp_path, "BMP", 24, 0, 1)
                return bmp_path, w_mm, h_mm
            return img_path, w_mm, h_mm
        finally:
            if bt_format is not None:
                try:
                    bt_format.Close(1)
                except Exception:
                    pass
            if bt_app is not None:
                try:
                    bt_app.Quit(1)
                except Exception:
                    pass