using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.Threading;
using System.Windows.Forms;

namespace NovaOfficeSetup
{
    internal static class SetupShot
    {
        [STAThread]
        private static void Main()
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            var form = new SetupForm();
            form.StartPosition = FormStartPosition.Manual;
            form.Location = new Point(0, 0);
            form.Show();
            Pump(500);

            var bmp = new Bitmap(form.Width, form.Height);
            form.DrawToBitmap(bmp, new Rectangle(0, 0, form.Width, form.Height));
            bmp.Save(@"E:\NovaOffice\docs\screenshot-setup.png", ImageFormat.Png);
            bmp.Dispose();

            form.Close();
            Pump(100);
            Console.WriteLine("SETUP_SHOT=" + form.Width + "x" + form.Height);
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
}
