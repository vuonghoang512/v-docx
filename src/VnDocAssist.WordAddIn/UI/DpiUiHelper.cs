using System;
using System.Diagnostics;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using VnDocAssist.Core.Standards;
using Word = Microsoft.Office.Interop.Word;

namespace VnDocAssist.WordAddIn.UI
{
    /// <summary>
    /// Bộ hỗ trợ hiển thị thích ứng (High-DPI 125%–250% &amp; màn hình nhỏ) cho toàn bộ hộp thoại và bảng công cụ V-docx trong Microsoft Word.
    /// Khắc phục triệt để tình trạng cắt chữ, chồng lấn nút, tràn viền màn hình trên laptop màn hình nhỏ hoặc độ phân giải cao (Full HD/2K/4K).
    /// </summary>
    internal static class DpiUiHelper
    {
        private const uint MONITOR_DEFAULTTONEAREST = 2;
        private const int MDT_EFFECTIVE_DPI = 0;

        [StructLayout(LayoutKind.Sequential)]
        private struct POINT
        {
            public int X;
            public int Y;
        }

        [DllImport("user32.dll")]
        private static extern uint GetDpiForWindow(IntPtr hwnd);

        [DllImport("user32.dll")]
        private static extern IntPtr GetActiveWindow();

        [DllImport("user32.dll")]
        private static extern IntPtr MonitorFromPoint(POINT pt, uint dwFlags);

        [DllImport("shcore.dll")]
        private static extern int GetDpiForMonitor(IntPtr hmonitor, int dpiType, out uint dpiX, out uint dpiY);

        private sealed class HwndOwnerWindow : IWin32Window
        {
            public IntPtr Handle { get; }
            public HwndOwnerWindow(IntPtr handle) => Handle = handle;
        }

        /// <summary>
        /// Lấy handle cửa sổ Microsoft Word đang hoạt động để hộp thoại luôn mở đúng màn hình của Word.
        /// </summary>
        public static IntPtr GetActiveWordHwnd(Word.Application app = null)
        {
            try
            {
                if (app?.ActiveWindow != null)
                {
                    int hwnd = app.ActiveWindow.Hwnd;
                    if (hwnd != 0)
                    {
                        return new IntPtr(hwnd);
                    }
                }
            }
            catch
            {
                // Bỏ qua nếu Office chưa có cửa sổ hoạt động
            }

            try
            {
                IntPtr active = GetActiveWindow();
                if (active != IntPtr.Zero)
                {
                    return active;
                }
            }
            catch
            {
                // Dự phòng Process MainWindowHandle
            }

            try
            {
                return Process.GetCurrentProcess().MainWindowHandle;
            }
            catch
            {
                return IntPtr.Zero;
            }
        }

        /// <summary>
        /// Trả về đối tượng IWin32Window đại diện cửa sổ Word đang mở (để ShowDialog căn đúng màn hình và luôn nằm trên Word).
        /// </summary>
        public static IWin32Window GetWordOwnerWindow(Word.Application app = null)
        {
            IntPtr hwnd = GetActiveWordHwnd(app);
            return hwnd != IntPtr.Zero ? new HwndOwnerWindow(hwnd) : null;
        }

        /// <summary>
        /// Lấy hệ số tỷ lệ DPI thực tế (1.0 = 100%, 1.25 = 125%, 1.5 = 150%, 1.75 = 175%, 2.0 = 200%...)
        /// tại màn hình đang chứa cửa sổ Word/Control (tương thích Per-Monitor DPI v2 của Office và cả Windows cũ).
        /// </summary>
        public static float GetEffectiveDpiScale(Control control = null, IntPtr? referenceHwnd = null)
        {
            // 1) Ưu tiên GetDpiForWindow trên Windows 10 1607+ / Windows 11
            IntPtr hwnd = referenceHwnd ?? IntPtr.Zero;
            if (hwnd == IntPtr.Zero && control != null && control.IsHandleCreated)
            {
                hwnd = control.Handle;
            }
            if (hwnd == IntPtr.Zero)
            {
                hwnd = GetActiveWordHwnd();
            }

            if (hwnd != IntPtr.Zero)
            {
                try
                {
                    uint dpi = GetDpiForWindow(hwnd);
                    if (dpi >= 96)
                    {
                        return ResponsiveLayoutCalculator.ClampDpiScale(dpi / 96f);
                    }
                }
                catch
                {
                    // Hệ điều hành chưa có GetDpiForWindow
                }
            }

            // 2) Thử GetDpiForMonitor theo vị trí con trỏ chuột (Windows 8.1+)
            try
            {
                Point cursor = Cursor.Position;
                IntPtr hMon = MonitorFromPoint(new POINT { X = cursor.X, Y = cursor.Y }, MONITOR_DEFAULTTONEAREST);
                if (hMon != IntPtr.Zero && GetDpiForMonitor(hMon, MDT_EFFECTIVE_DPI, out uint dpiX, out _) == 0 && dpiX >= 96)
                {
                    return ResponsiveLayoutCalculator.ClampDpiScale(dpiX / 96f);
                }
            }
            catch
            {
                // Hệ điều hành cũ chưa có shcore.dll
            }

            // 3) Thử DeviceDpi của WinForms (.NET 4.7/4.8)
            if (control != null)
            {
                try
                {
                    if (control.DeviceDpi >= 96)
                    {
                        return ResponsiveLayoutCalculator.ClampDpiScale(control.DeviceDpi / 96f);
                    }
                }
                catch
                {
                    // Dự phòng Graphics
                }
            }

            // 4) Dự phòng Graphics hệ thống
            try
            {
                using (Graphics g = Graphics.FromHwnd(IntPtr.Zero))
                {
                    return ResponsiveLayoutCalculator.ClampDpiScale(g.DpiX / 96f);
                }
            }
            catch
            {
                return 1.0f;
            }
        }

        /// <summary>
        /// Lấy vùng làm việc khả dụng (WorkingArea, đã trừ thanh Taskbar) của màn hình đang hiển thị Word hoặc con trỏ chuột.
        /// </summary>
        public static Rectangle GetActiveWorkingArea(Control control = null, IntPtr? referenceHwnd = null)
        {
            try
            {
                if (referenceHwnd.HasValue && referenceHwnd.Value != IntPtr.Zero)
                {
                    return Screen.FromHandle(referenceHwnd.Value).WorkingArea;
                }

                if (control != null && control.IsHandleCreated)
                {
                    return Screen.FromControl(control).WorkingArea;
                }

                IntPtr wordHwnd = GetActiveWordHwnd();
                if (wordHwnd != IntPtr.Zero)
                {
                    return Screen.FromHandle(wordHwnd).WorkingArea;
                }

                return Screen.FromPoint(Cursor.Position).WorkingArea;
            }
            catch
            {
                return Screen.PrimaryScreen?.WorkingArea ?? new Rectangle(0, 0, 1280, 720);
            }
        }

        public static int S(int base96Px, float scale) => ResponsiveLayoutCalculator.ScalePx(base96Px, scale);

        public static Padding ScalePadding(int all96, float scale)
        {
            int v = S(all96, scale);
            return new Padding(v);
        }

        public static Padding ScalePadding(int left96, int top96, int right96, int bottom96, float scale)
        {
            return new Padding(S(left96, scale), S(top96, scale), S(right96, scale), S(bottom96, scale));
        }

        /// <summary>
        /// Chuẩn hóa hộp thoại thích ứng DPI &amp; màn hình nhỏ:
        /// - Tắt double-scaling WinForms (vì toàn bộ layout tự co giãn theo DPI + TableLayoutPanel).
        /// - Cho phép kéo giãn/phóng to để người dùng trên màn hình nhỏ luôn thao tác thoải mái.
        /// - Giới hạn kích thước cửa sổ nằm gọn trong WorkingArea (≤ 92% rộng, ≤ 90% cao) và căn giữa đúng màn hình đang làm việc.
        /// </summary>
        public static void ApplyResponsiveDialog(
            Form form,
            int idealWidth96,
            int idealHeight96,
            int minWidth96,
            int minHeight96,
            float dpiScale,
            bool resizable = true)
        {
            if (form == null) return;

            form.AutoScaleMode = AutoScaleMode.None;
            form.FormBorderStyle = resizable ? FormBorderStyle.Sizable : FormBorderStyle.FixedDialog;
            form.MaximizeBox = resizable;
            form.MinimizeBox = false;
            form.ShowInTaskbar = false;
            form.StartPosition = FormStartPosition.Manual;

            void ApplyBounds(float currentScale, Rectangle workArea)
            {
                ResponsiveWindowBounds bounds = ResponsiveLayoutCalculator.ComputeDialogBounds(
                    idealWidth96,
                    idealHeight96,
                    minWidth96,
                    minHeight96,
                    currentScale,
                    workArea.Left,
                    workArea.Top,
                    workArea.Width,
                    workArea.Height);

                form.MinimumSize = new Size(bounds.MinWidth, bounds.MinHeight);
                form.Size = new Size(bounds.Width, bounds.Height);
                form.Location = new Point(bounds.Left, bounds.Top);
            }

            Rectangle initialWork = GetActiveWorkingArea(form);
            ApplyBounds(dpiScale, initialWork);

            form.Load += (s, e) =>
            {
                Rectangle loadWork = GetActiveWorkingArea(form);
                float loadScale = GetEffectiveDpiScale(form);
                ApplyBounds(loadScale, loadWork);
            };

            form.DpiChanged += (s, e) =>
            {
                try
                {
                    Rectangle monWork = Screen.FromControl(form).WorkingArea;
                    float newScale = ResponsiveLayoutCalculator.ClampDpiScale(e.DeviceDpiNew / 96f);
                    ResponsiveWindowBounds bounds = ResponsiveLayoutCalculator.ComputeDialogBounds(
                        idealWidth96,
                        idealHeight96,
                        minWidth96,
                        minHeight96,
                        newScale,
                        monWork.Left,
                        monWork.Top,
                        monWork.Width,
                        monWork.Height);
                    form.MinimumSize = new Size(bounds.MinWidth, bounds.MinHeight);
                    if (form.Width > bounds.Width || form.Height > bounds.Height)
                    {
                        form.Size = new Size(Math.Min(form.Width, bounds.Width), Math.Min(form.Height, bounds.Height));
                    }
                }
                catch
                {
                    // Bỏ qua an toàn nếu hệ thống đang chuyển đổi màn hình
                }
            };
        }

        /// <summary>
        /// Tính bề rộng chuẩn cho bảng tác vụ bên phải (CustomTaskPane) theo DPI &amp; chiều rộng màn hình hiện tại.
        /// </summary>
        public static int GetPreferredTaskPaneWidth(Control paneControl, Word.Application app = null)
        {
            IntPtr wordHwnd = GetActiveWordHwnd(app);
            float scale = GetEffectiveDpiScale(paneControl, wordHwnd);
            Rectangle work = GetActiveWorkingArea(paneControl, wordHwnd);
            return ResponsiveLayoutCalculator.ComputeTaskPaneWidth(420, 340, scale, work.Width);
        }

        /// <summary>
        /// Cấu hình nút bấm tự co giãn theo độ dài chữ và DPI, đảm bảo không bao giờ cắt chữ trên màn hình 125%–250%.
        /// </summary>
        public static Button StyleButton(
            Button btn,
            float scale,
            int minWidth96 = 82,
            int minHeight96 = 30,
            int padH96 = 10,
            int padV96 = 3)
        {
            btn.AutoSize = true;
            btn.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            btn.MinimumSize = new Size(S(minWidth96, scale), S(minHeight96, scale));
            btn.Padding = ScalePadding(padH96, padV96, padH96, padV96, scale);
            return btn;
        }

        /// <summary>
        /// Tự động cập nhật MaximumSize cho nhãn nhiều dòng theo chiều rộng khung chứa để chữ tự xuống dòng gọn, không bị cắt.
        /// </summary>
        public static void BindWrappingWidth(Control textControl, Control widthHost, int horizontalReservePx)
        {
            if (textControl == null || widthHost == null) return;

            void UpdateWidth()
            {
                int avail = widthHost.ClientSize.Width - horizontalReservePx;
                if (avail > 80)
                {
                    textControl.MaximumSize = new Size(avail, 0);
                }
            }

            widthHost.SizeChanged += (s, e) => UpdateWidth();
            widthHost.Layout += (s, e) => UpdateWidth();
            UpdateWidth();
        }

        /// <summary>
        /// Gắn cơ chế tự chia tỷ lệ cột ListView mỗi khi đổi kích thước hoặc mở ở độ phân giải khác nhau.
        /// </summary>
        public static void AttachProportionalColumns(ListView listView, double[] weights, int[] minWidths96, float dpiScale)
        {
            if (listView == null || weights == null || weights.Length == 0) return;

            int[] scaledMin = new int[weights.Length];
            for (int i = 0; i < weights.Length; i++)
            {
                int baseMin = (minWidths96 != null && i < minWidths96.Length) ? minWidths96[i] : 56;
                scaledMin[i] = S(baseMin, dpiScale);
            }

            int scrollbarMargin = SystemInformation.VerticalScrollBarWidth + S(8, dpiScale);

            void ResizeColumns()
            {
                if (listView.Columns.Count != weights.Length || listView.ClientSize.Width <= 40)
                {
                    return;
                }

                int[] widths = ResponsiveLayoutCalculator.ComputeProportionalColumnWidths(
                    listView.ClientSize.Width,
                    scrollbarMargin,
                    weights,
                    scaledMin);

                listView.BeginUpdate();
                try
                {
                    for (int i = 0; i < widths.Length; i++)
                    {
                        listView.Columns[i].Width = widths[i];
                    }
                }
                finally
                {
                    listView.EndUpdate();
                }
            }

            listView.SizeChanged += (s, e) => ResizeColumns();
            listView.HandleCreated += (s, e) => ResizeColumns();
        }

        /// <summary>
        /// Tính chiều cao dòng phù hợp cho ListBox dựa trên font chữ thực tế tại DPI hiện tại (không bị cắt chân chữ tiếng Việt).
        /// </summary>
        public static int ComputeListItemHeight(Font font, float dpiScale, int extraPad96 = 8)
        {
            try
            {
                Size measured = TextRenderer.MeasureText("ÁgỘỷ", font ?? SystemFonts.MessageBoxFont);
                return Math.Max(S(22, dpiScale), measured.Height + S(extraPad96, dpiScale));
            }
            catch
            {
                return S(24, dpiScale);
            }
        }
    }
}
