using System.Globalization;
using System.Windows;
using System.Windows.Data;

namespace DocConverter.App;

public sealed class InverseBoolConverter : IValueConverter
{
    public object Convert(object? v, Type t, object? p, CultureInfo c) => v is bool b && !b;
    public object ConvertBack(object? v, Type t, object? p, CultureInfo c) => v is bool b && !b;
}

public sealed class InverseBoolToVisConverter : IValueConverter
{
    public object Convert(object? v, Type t, object? p, CultureInfo c) => v is true ? Visibility.Collapsed : Visibility.Visible;
    public object ConvertBack(object? v, Type t, object? p, CultureInfo c) => throw new NotSupportedException();
}

/// <summary>values[0] = resource key, values[1] = current language (only used to trigger refresh).</summary>
public sealed class LocKeyConverter : IMultiValueConverter
{
    public object Convert(object[] values, Type t, object? p, CultureInfo c) =>
        values.Length > 0 && values[0] is string key ? Loc.T(key) : "";
    public object[] ConvertBack(object v, Type[] t, object? p, CultureInfo c) => throw new NotSupportedException();
}

public sealed class CountToVisConverter : IValueConverter
{
    // parameter "0": visible when count == 0 ; otherwise visible when count > 0
    public object Convert(object? v, Type t, object? p, CultureInfo c)
    {
        var n = v is int i ? i : 0;
        return (p as string == "0" ? n == 0 : n > 0) ? Visibility.Visible : Visibility.Collapsed;
    }
    public object ConvertBack(object? v, Type t, object? p, CultureInfo c) => throw new NotSupportedException();
}
