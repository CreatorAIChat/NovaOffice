using System;
using System.IO;
using System.Reflection;

internal static class SetupVerify
{
    [STAThread]
    private static void Main(string[] args)
    {
        string setup = args.Length > 0 ? args[0] : @"E:\NovaOffice\dist\NOVA_OFFICE_Setup.exe";
        string output = args.Length > 1 ? args[1] : @"E:\NovaOffice\docs\setup-verify.txt";
        var asm = Assembly.LoadFrom(setup);
        var type = asm.GetType("NovaOfficeSetup.Installer", true);
        var method = type.GetMethod("VerifyPayload", BindingFlags.Public | BindingFlags.Static);
        string report = (string)method.Invoke(null, new object[] { output });
        Console.WriteLine(report);
    }
}
