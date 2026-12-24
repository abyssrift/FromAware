using System;
using FromAware.Helper;

internal static class HelperTests
{
    static void Check(bool value, string name) { if (!value) throw new Exception(name); }
    public static int Main()
    {
        Check(PrototypeContext.Normalize("person@example.invalid") == "person@example.invalid", "bare SMTP");
        Check(PrototypeContext.Normalize("Person Name <person@example.invalid>") == "person@example.invalid", "display wrapper");
        Check(PrototypeContext.Normalize("person@example.invalid; other@example.invalid") == "", "delimiter");
        Check(PrototypeContext.Normalize("name@example.invalid <person@example.invalid>") == "", "extra display @");
        Check(PrototypeContext.Normalize("Person <person@example.invalid> trailing") == "", "trailing text");
        Check(PrototypeContext.Normalize("on behalf of person@example.invalid") == "", "on behalf");
        Console.WriteLine("Helper safety tests passed.");
        return 0;
    }
}
