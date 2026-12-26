using System;

namespace VnDocAssist.Core.Standards
{
    /// <summary>
    /// Kết quả tính toán kích thước và vị trí cửa sổ thích ứng theo độ phân giải và tỷ lệ phóng đại DPI của màn hình.
    /// </summary>
    public sealed class ResponsiveWindowBounds
    {
        public int Left { get; set; }
        public int Top { get; set; }
        public int Width { get; set; }
        public int Height { get; set; }
        public int MinWidth { get; set; }
        public int MinHeight { get; set; }
    }

    /// <summary>
    /// Bộ tính toán bố cục thích ứng cho màn hình độ phân giải cao (High-DPI 125%–250%) và màn hình kích thước nhỏ (1280x720, 1366x768, laptop 13-14 inch).
    /// Tách riêng logic toán học trong tầng Core để kiểm thử tự động trên mọi tổ hợp màn hình &amp; DPI.
    /// </summary>
    public static class ResponsiveLayoutCalculator
    {
        public const float MinDpiScale = 1.0f;
        public const float MaxDpiScale = 3.0f;

        /// <summary>
        /// Giới hạn hệ số DPI trong khoảng an toàn [1.0, 3.0] (tương ứng 96 DPI đến 288 DPI).
        /// </summary>
        public static float ClampDpiScale(float rawScale)
        {
            if (float.IsNaN(rawScale) || float.IsInfinity(rawScale) || rawScale <= 0f)
            {
                return MinDpiScale;
            }

            if (rawScale < MinDpiScale) return MinDpiScale;
            if (rawScale > MaxDpiScale) return MaxDpiScale;
            return rawScale;
        }

        /// <summary>
        /// Quy đổi kích thước chuẩn 96 DPI sang kích thước thực tế theo tỷ lệ phóng đại màn hình.
        /// </summary>
        public static int ScalePx(int base96Px, float dpiScale)
        {
            float s = ClampDpiScale(dpiScale);
            return (int)Math.Round(base96Px * s, MidpointRounding.AwayFromZero);
        }

        /// <summary>
        /// Tính kích thước, kích thước tối thiểu và tọa độ căn giữa của một hộp thoại sao cho:
        /// - Phóng to đồng bộ theo tỷ lệ DPI (chữ và nút không bị cắt hay chồng lấn).
        /// - Luôn nằm gọn trong vùng làm việc thực tế (WorkingArea) của màn hình (tối đa 92% rộng x 90% cao).
        /// - Nút lưu/đóng ở đáy hộp thoại không bao giờ bị đẩy khuất khỏi màn hình nhỏ.
        /// </summary>
        public static ResponsiveWindowBounds ComputeDialogBounds(
            int idealWidth96,
            int idealHeight96,
            int minWidth96,
            int minHeight96,
            float dpiScale,
            int workLeft,
            int workTop,
            int workWidth,
            int workHeight)
        {
            float scale = ClampDpiScale(dpiScale);

            int safeWorkWidth = Math.Max(360, workWidth);
            int safeWorkHeight = Math.Max(280, workHeight);

            int maxAllowedWidth = Math.Max(320, (int)Math.Floor(safeWorkWidth * 0.92));
            int maxAllowedHeight = Math.Max(260, (int)Math.Floor(safeWorkHeight * 0.90));

            int scaledIdealWidth = ScalePx(Math.Max(300, idealWidth96), scale);
            int scaledIdealHeight = ScalePx(Math.Max(240, idealHeight96), scale);

            int width = Math.Min(scaledIdealWidth, maxAllowedWidth);
            int height = Math.Min(scaledIdealHeight, maxAllowedHeight);

            int scaledMinWidth = ScalePx(Math.Max(280, Math.Min(minWidth96, idealWidth96)), scale);
            int scaledMinHeight = ScalePx(Math.Max(220, Math.Min(minHeight96, idealHeight96)), scale);

            int minWidth = Math.Min(scaledMinWidth, width);
            int minHeight = Math.Min(scaledMinHeight, height);

            int left = workLeft + Math.Max(0, (safeWorkWidth - width) / 2);
            int top = workTop + Math.Max(0, (safeWorkHeight - height) / 2);

            return new ResponsiveWindowBounds
            {
                Left = left,
                Top = top,
                Width = width,
                Height = height,
                MinWidth = minWidth,
                MinHeight = minHeight
            };
        }

        /// <summary>
        /// Tính bề rộng hợp lý cho bảng công cụ bên phải (CustomTaskPane) theo DPI và chiều rộng màn hình:
        /// đủ rộng khi DPI 150%-200% để không mất nút, nhưng không chiếm quá 36% màn hình nhỏ.
        /// </summary>
        public static int ComputeTaskPaneWidth(
            int idealWidth96,
            int minWidth96,
            float dpiScale,
            int workWidth)
        {
            float scale = ClampDpiScale(dpiScale);
            int safeWorkWidth = Math.Max(640, workWidth);

            int scaledIdeal = ScalePx(Math.Max(320, idealWidth96), scale);
            int scaledMin = ScalePx(Math.Max(280, minWidth96), scale);

            // Không chiếm quá 36% chiều rộng vùng làm việc trên màn hình nhỏ (vẫn đảm bảo đủ vùng gõ Word)
            int maxByScreen = Math.Max(300, (int)Math.Floor(safeWorkWidth * 0.36));
            int clamped = Math.Min(scaledIdeal, maxByScreen);
            int effectiveMin = Math.Min(scaledMin, maxByScreen);

            return Math.Max(effectiveMin, clamped);
        }

        /// <summary>
        /// Phân bổ chiều rộng các cột của ListView theo tỷ lệ phần trăm, có tính trừ thanh cuộn dọc và độ rộng tối thiểu.
        /// </summary>
        public static int[] ComputeProportionalColumnWidths(
            int clientWidth,
            int scrollbarAllowance,
            double[] weights,
            int[] minWidths)
        {
            if (weights == null || weights.Length == 0)
            {
                return Array.Empty<int>();
            }

            int count = weights.Length;
            int[] result = new int[count];
            int usable = Math.Max(120, clientWidth - Math.Max(0, scrollbarAllowance));

            double totalWeight = 0;
            for (int i = 0; i < count; i++)
            {
                totalWeight += Math.Max(0.01, weights[i]);
            }

            int assigned = 0;
            for (int i = 0; i < count; i++)
            {
                int minW = (minWidths != null && i < minWidths.Length) ? Math.Max(36, minWidths[i]) : 48;
                if (i == count - 1)
                {
                    int remaining = usable - assigned;
                    result[i] = Math.Max(minW, remaining);
                }
                else
                {
                    int w = (int)Math.Floor(usable * (Math.Max(0.01, weights[i]) / totalWeight));
                    result[i] = Math.Max(minW, w);
                    assigned += result[i];
                }
            }

            return result;
        }
    }
}
