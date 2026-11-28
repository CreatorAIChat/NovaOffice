using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.Reflection;
using System.Threading;
using System.Windows.Forms;

internal static class SetupShot2
{
    [STAThread]
    private static void Main(string[] args)
    {
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);

        string setup = args.Length > 0 ? args[0] : "E:\\NovaOffice\\dist\\NOVA_OFFICE_Setup.exe";
        string lang = args.Length > 1 ? args[1] : "zh-CN";
        string path = args.Length > 2 ? args[2] : "E:\\NovaOffice\\docs\\screenshot-setup.png";

        var asm = Assembly.LoadFrom(setup);
        var langType = asm.GetType("NovaOfficeSetup.SetupLang", true);
        if (!lang.Equals("auto", StringComparison.OrdinalIgnoreCase))
            langType.GetMethod("Set", BindingFlags.Public | BindingFlags.Static).Invoke(null, new object[] { lang });
        lang = (string)langType.GetProperty("Code", BindingFlags.Public | BindingFlags.Static).GetValue(null, null);

        var formType = asm.GetType("NovaOfficeSetup.SetupForm", true);
        var form = (Form)Activator.CreateInstance(formType, true);
        form.StartPosition = FormStartPosition.Manual;
        form.Location = new Point(-3000, 0);
        form.ShowInTaskbar = false;
        form.Show();
        Pump(600);

        using (var bmp = new Bitmap(form.Width, form.Height))
        {
            form.DrawToBitmap(bmp, new Rectangle(0, 0, bmp.Width, bmp.Height));
            bmp.Save(path, ImageFormat.Png);
        }
        form.Close();
        Pump(100);
        Console.WriteLine("SETUP_SHOT=" + form.Width + "x" + form.Height + " LANG=" + lang);
    }

    private static void Pump(int ms)
    {
        int end = Environment.TickCount + ms;
        while (Environment.TickCount < end)
        {
            Application.DoEvents();
            Thread.Sleep(15);
        }
    }
}
