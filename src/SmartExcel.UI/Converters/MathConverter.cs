using System;
using System.Globalization;
using System.Windows.Data;

namespace SmartExcel.UI.Converters
{
    public class MathConverter : IValueConverter
    {
        public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
        {
            if (value is int i && double.TryParse(parameter?.ToString(), out double p))
            {
                return i * p;
            }
            return 0;
        }

        public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture)
        {
            throw new NotImplementedException();
        }
    }
}
