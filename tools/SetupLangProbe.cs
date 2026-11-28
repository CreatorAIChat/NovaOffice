using System;
using NovaOfficeSetup;

internal static class SetupLangProbe
{
    private static int _fail;

    private static void Main()
    {
        Console.WriteLine("DETECTED=" + SetupLang.Detect() + " CURRENT=" + SetupLang.Code);
        foreach (string code in SetupLang.Codes)
        {
            try
            {
                SetupLang.Set(code);
                string title = SetupLang.T("appTitle");
                string install = SetupLang.T("install");
                string done = SetupLang.T("doneTitle");
                bool ok = !string.IsNullOrEmpty(title) && title != "appTitle" &&
                          !string.IsNullOrEmpty(install) && !string.IsNullOrEmpty(done);
                Console.WriteLine((ok ? "PASS " : "FAIL ") + code + " :: " + title + " / " + install + " / " + done);
                if (!ok) _fail++;
            }
            catch (Exception ex)
            {
                Console.WriteLine("FAIL " + code + " :: " + ex.GetType().Name + " " + ex.Message);
                _fail++;
            }
        }
        Console.WriteLine("FAILCOUNT=" + _fail);
    }
}
