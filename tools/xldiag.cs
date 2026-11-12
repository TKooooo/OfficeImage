using System;
using System.Drawing;
using System.IO;
using System.Reflection;

/// <summary>
/// 诊断单个 xlsx 里的图片：看加载项在这个文件上到底走了哪条取图路径，
/// 拿到的原图多大，预览窗最终会开多大。
/// 用法: xldiag.exe ImageZoomAddin.dll 文件.xlsx
/// </summary>
internal static class XlDiag
{
    private static Type _connect;
    private static object _conn;

    private static void Main(string[] args)
    {
        string dll = args[0];
        string xlsx = Path.GetFullPath(args[1]);

        Assembly asm = Assembly.LoadFrom(dll);
        _connect = asm.GetType("ImageZoomAddin.Connect");
        _conn = Activator.CreateInstance(_connect);

        dynamic app = Activator.CreateInstance(Type.GetTypeFromProgID("Excel.Application"));
        app.Visible = false;
        app.DisplayAlerts = false;
        dynamic wb = app.Workbooks.Open(xlsx, 0, true);      // ReadOnly=true，不动用户文件
        Console.WriteLine("excel " + app.Version + "  opened " + Path.GetFileName(xlsx));

        dynamic sheet = wb.Worksheets(1);
        Console.WriteLine("sheet.Name = " + sheet.Name + "   Shapes.Count = " + sheet.Shapes.Count);

        dynamic shp = sheet.Shapes.Item(1);
        Console.WriteLine("shape.Name = '" + shp.Name + "'   Id = " + shp.Id + "   Type = " + shp.Type +
                          " (13=msoPicture 11=msoLinkedPicture 1=msoAutoShape)");
        Console.WriteLine("shape 位置 " + F(shp.Left) + "," + F(shp.Top) + "  尺寸 " +
                          F(shp.Width) + " x " + F(shp.Height) + " pt");

        SetField("_app", app);
        SetField("_host", "Excel");

        // 逐张图片过一遍：ID 匹配的意义就在于"多图时取到对的那张"
        int total = Convert.ToInt32(sheet.Shapes.Count);
        for (int i = 1; i <= total; i++)
        {
            dynamic one = sheet.Shapes.Item(i);
            one.Select();
            Console.WriteLine();
            Console.WriteLine("---- 第 " + i + "/" + total + " 张: name='" + one.Name + "' id=" + one.Id + " ----");
            object h = Invoke("DetectPicture");
            if (h == null) { Console.WriteLine("   DetectPicture = null"); continue; }
            object p = Invoke("Extract", h);
            if (p == null) { Console.WriteLine("   Extract = null"); continue; }
            byte[] b = (byte[])p.GetType().GetField("Bytes").GetValue(p);
            string src = Convert.ToString(p.GetType().GetField("Source").GetValue(p));
            MethodInfo dec = _connect.GetMethod("Decode", BindingFlags.NonPublic | BindingFlags.Static);
            Image im = (Image)dec.Invoke(null, new object[] { b });
            Console.WriteLine("   来源=" + src + "  " + b.Length + " bytes  ->  " + im.Width + " x " + im.Height + " px");
            im.Dispose();
        }

        sheet.Shapes.Item(1).Select();
        dynamic shp2 = sheet.Shapes.Item(1);

        object hit = Invoke("DetectPicture");
        if (hit == null) { Console.WriteLine("!! DetectPicture = null（按钮都不会出现）"); return; }
        Console.WriteLine("hit: Name='" + Fld(hit, "Name") + "'  Sheet='" + Fld(hit, "SheetName") +
                          "'  Key=" + Fld(hit, "Key") + "  ShapeImage=" + Fld(hit, "IsShapeImage"));
        Console.WriteLine("hit.ScreenRect = " + Fld(hit, "ScreenRect"));

        // ---- 1. 完整取图链路
        object payload = Invoke("Extract", hit);
        if (payload == null) { Console.WriteLine("!! Extract = null"); }
        else
        {
            byte[] bytes = (byte[])payload.GetType().GetField("Bytes").GetValue(payload);
            string source = Convert.ToString(payload.GetType().GetField("Source").GetValue(payload));
            Console.WriteLine("Extract: 来源 = " + source + "   字节数 = " + (bytes == null ? 0 : bytes.Length));

            if (bytes != null && bytes.Length > 0)
            {
                MethodInfo dec = _connect.GetMethod("Decode", BindingFlags.NonPublic | BindingFlags.Static);
                Image bmp = (Image)dec.Invoke(null, new object[] { bytes });
                if (bmp == null) Console.WriteLine("!! Decode = null");
                else
                {
                    Console.WriteLine("Decode : " + bmp.Width + " x " + bmp.Height + " px   " +
                                      bmp.PixelFormat);
                    Console.WriteLine("=> 预览窗会开 " + bmp.Width + " x " + bmp.Height + " px");
                    bmp.Dispose();
                }
            }
        }

        // ---- 2. 单独测包内取图，排除 SaveCopyAs 之类的外部因素
        string temp = Path.Combine(Path.GetTempPath(), "izdiag_" + Guid.NewGuid().ToString("N") + ".xlsx");
        wb.SaveCopyAs(temp);
        Type ooxml = asm.GetType("ImageZoomAddin.Ooxml");
        MethodInfo fx = null;
        foreach (MethodInfo mi in ooxml.GetMethods(BindingFlags.Public | BindingFlags.Static))
            if (mi.Name == "FromExcelPackage" && mi.GetParameters().Length == 3) fx = mi;
        byte[] direct = (byte[])fx.Invoke(null, new object[]
        {
            temp,
            Convert.ToString(shp2.Name),
            Convert.ToString(sheet.Name)
        });
        Console.WriteLine("FromExcelPackage(shape='图片 2', sheet='Sheet1') -> " +
                          (direct == null ? "未命中" : direct.Length + " bytes"));
        if (direct != null && direct.Length > 0)
            File.WriteAllBytes("izdiag_extracted.bin", direct);
        try { File.Delete(temp); } catch { }

        wb.Close(false);
        app.Quit();
        Console.WriteLine("done");
    }

    private static string F(object v) { return Convert.ToDouble(v).ToString("0.00"); }
    private static string Fld(object o, string name)
    {
        FieldInfo f = o.GetType().GetField(name);
        return f == null ? "(no field)" : Convert.ToString(f.GetValue(o));
    }
    private static object Invoke(string name, params object[] args)
    {
        MethodInfo m = _connect.GetMethod(name, BindingFlags.NonPublic | BindingFlags.Instance);
        if (m == null) { Console.WriteLine("METHOD MISSING: " + name); return null; }
        try { return m.Invoke(_conn, m.GetParameters().Length == 0 ? new object[0] : args); }
        catch (TargetInvocationException ex)
        {
            Console.WriteLine("[" + name + "] THREW: " + ex.InnerException.GetType().Name +
                              " :: " + ex.InnerException.Message);
            return null;
        }
    }
    private static void SetField(string name, object v)
    {
        FieldInfo fi = _connect.GetField(name, BindingFlags.NonPublic | BindingFlags.Instance);
        if (fi == null) { Console.WriteLine("FIELD MISSING: " + name); return; }
        fi.SetValue(_conn, v);
    }
}
