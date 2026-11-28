using System;
using NovaOffice.Core;

namespace LangProbe
{
    internal static class Program
    {
        private static int Main()
        {
            string original = Lang.Code;
            int fail = 0;
            try
            {
                Console.WriteLine("COUNT=" + Lang.Available.Count);
                if (Lang.Available.Count != 11) fail++;
                if (!Lang.Set("es-ES")) fail++;
                if (Lang.S("开始") != "Empezar") fail++;
                if (Lang.S("关于") != "Acerca de") fail++;
                if (Lang.S("未翻译") != "未翻译") fail++;
            }
            finally
            {
                try { Lang.Set(original); } catch { }
            }
            Console.WriteLine("FAILCOUNT=" + fail);
            return fail;
        }
    }
}
