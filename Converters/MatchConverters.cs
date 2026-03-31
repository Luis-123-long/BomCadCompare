using System;
using System.Globalization;
using System.Windows.Data;
using System.Windows.Media;

namespace BomCadCompare.Converters
{
    /// <summary>将 bool? 转换为背景色: true=绿色, false=红色, null=透明</summary>
    public class MatchToBrushConverter : IValueConverter
    {
        public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
        {
            if (value is bool b)
                return b ? new SolidColorBrush(Color.FromArgb(60, 0, 200, 0)) : new SolidColorBrush(Color.FromArgb(60, 255, 50, 50));
            return Brushes.Transparent;
        }

        public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture)
            => throw new NotImplementedException();
    }

    /// <summary>将 bool? 转换为前景色</summary>
    public class MatchToForegroundConverter : IValueConverter
    {
        public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
        {
            if (value is bool b)
                return b ? new SolidColorBrush(Color.FromRgb(0, 140, 0)) : new SolidColorBrush(Color.FromRgb(220, 30, 30));
            return new SolidColorBrush(Color.FromRgb(180, 150, 0));
        }

        public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture)
            => throw new NotImplementedException();
    }

    /// <summary>PSA 用: bool HasS → 背景色 (true=绿, false=红)</summary>
    public class HasSToBrushConverter : IValueConverter
    {
        public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
        {
            if (value is bool b)
                return b ? new SolidColorBrush(Color.FromArgb(60, 0, 200, 0)) : new SolidColorBrush(Color.FromArgb(80, 255, 50, 50));
            return Brushes.Transparent;
        }

        public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture)
            => throw new NotImplementedException();
    }

    /// <summary>PSA 用: bool HasS → 前景色</summary>
    public class HasSToForegroundConverter : IValueConverter
    {
        public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
        {
            if (value is bool b)
                return b ? new SolidColorBrush(Color.FromRgb(0, 180, 0)) : new SolidColorBrush(Color.FromRgb(255, 60, 60));
            return new SolidColorBrush(Color.FromRgb(200, 200, 200));
        }

        public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture)
            => throw new NotImplementedException();
    }
}
