using System;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;

namespace FromAware.Core
{

public static class AccountIdentity
{
    private static readonly Regex Smtp = new Regex("^[^@\\s]+@[^@\\s]+$", RegexOptions.CultureInvariant | RegexOptions.Compiled);
    public static bool TryNormalizeSmtp(string value, out string smtp)
    {
        smtp = string.Empty;
        if (string.IsNullOrWhiteSpace(value)) return false;
        if (value.Length > 320 || value.Any(ch => char.IsControl(ch) ||
                char.IsSurrogate(ch) || char.GetUnicodeCategory(ch) == System.Globalization.UnicodeCategory.Format)) return false;
        var candidate = value.Trim().Normalize(NormalizationForm.FormC).ToLowerInvariant();
        if (candidate.Length > 254 || candidate.Any(char.IsControl) || candidate.IndexOfAny(new[] {';', ',', '<', '>', '[', ']', '(', ')', '{', '}', '|', '\\', '"', '\''}) >= 0 || !Smtp.IsMatch(candidate)) return false;
        smtp = candidate; return true;
    }
    public static bool TryCreate(string smtpValue, string storeId, out string smtp, out string key)
    {
        key = string.Empty;
        if (!TryNormalizeSmtp(smtpValue, out smtp) || string.IsNullOrWhiteSpace(storeId)) return false;
        var id = storeId.Trim(); if (id.Length == 0) return false;
        using (var sha = SHA256.Create()) key = BitConverter.ToString(sha.ComputeHash(Encoding.UTF8.GetBytes(smtp + "\0" + id))).Replace("-", "").ToLowerInvariant();
        return true;
    }
}
}
