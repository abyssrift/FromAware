using System.Globalization;
using System.Text;

namespace FromAware.Core
{

public static class TextSafety
{
    public static bool IsSafe(string value, int maxLength = 256)
    {
        if (string.IsNullOrWhiteSpace(value) || value.Length > maxLength) return false;
        foreach (var c in value.Normalize(NormalizationForm.FormC))
        {
            var cat = CharUnicodeInfo.GetUnicodeCategory(c);
            if (cat == UnicodeCategory.Format || cat == UnicodeCategory.Control) return false;
        }
        return true;
    }
    public static string CleanName(string value, int maxLength = 256)
    {
        if (!IsSafe(value, maxLength)) return string.Empty;
        return value.Trim().Normalize(NormalizationForm.FormC);
    }
}
}
