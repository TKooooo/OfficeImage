using System;
using System.IO;
using System.Reflection;

/// <summary>
/// 专门看 Word 的「浮动（环绕）图片」：它没有 InlineShape 那条 OOXML 通路，
/// 现在应该是掉到剪贴板兜底、只能拿到渲染位图。
/// 顺便验证 shape.Anchor.Range.WordOpenXML 里到底有没有这张图的原始字节。
/// </summary>
internal static class WordFloat
{
    private static Type _connect;
    private static object _conn;

    private static void Main(string[] args)
    {
        string dll = args[0];
        string dir = args[1];
        Directory.CreateDirectory(dir);
        string a = Path.Combine(dir, "big.png");
        MakePng(a, 300, 200);

        Assembly asm = Assembly.LoadFrom(dll);
        _connect = asm.GetType("ImageZoomAddin.Connect");
        _conn = Activator.CreateInstance(_connect);

        dynamic app = Activator.CreateInstance(Type.GetTypeFromProgID("Word.Application"));
        app.Visible = false;
        app.DisplayAlerts = 0;
        dynamic doc = app.Documents.Add();
        string path = a.Replace((char)47, (char)92);
        dynamic shp = doc.Shapes.AddPicture(path, false, true, 80f, 80f, 60f, 40f);
        shp.WrapFormat.Type = 3;   // 四周型环绕
        string path2 = Path.Combine(dir, "tall.png").Replace((char)47, (char)92);
        MakePng2(path2, 120, 400);
        dynamic shp2 = doc.Shapes.AddPicture(path2, false, true, 400f, 80f, 40f, 133f);
        shp2.WrapFormat.Type = 3;
        string idProbe;
        try { idProbe = "ID=" + shp.ID; } catch (Exception e) { idProbe = "无 ID 属性(" + e.GetType().Name + ")"; }
        Console.WriteLine("word 浮动图: Shapes=" + doc.Shapes.Count + " InlineShapes=" + doc.InlineShapes.Count +
                          " Name='" + shp.Name + "'  " + idProbe);

        // 1) 看一看 anchor 范围的 OOXML 里有没有图片数据
        try
        {
            dynamic r = doc.Range(shp.Anchor.Start, shp.Anchor.End);
            string xml = Convert.ToString(r.WordOpenXML);
            File.WriteAllText(Path.Combine(dir, "float_para.xml"), xml);
            Console.WriteLine("段落 Range.WordOpenXML = " + xml.Length + " chars, binaryData=" +
                              (xml.IndexOf("binaryData") >= 0) + ", imagePart=" +
                              (xml.IndexOf("contentType=\"image/") >= 0));
        }
        catch (Exception e) { Console.WriteLine("段落 Range 失败: " + e.Message); }

        try
        {
            string xml = Convert.ToString(doc.Content.WordOpenXML);
            File.WriteAllText(Path.Combine(dir, "float_content.xml"), xml);
            Console.WriteLine("doc.Content.WordOpenXML = " + xml.Length + " chars, binaryData=" +
                              (xml.IndexOf("binaryData") >= 0) + ", imagePart=" +
                              (xml.IndexOf("contentType=\"image/") >= 0));
        }
        catch (Exception e) { Console.WriteLine("doc.Content 失败: " + e.Message); }

        // 2) 走插件的完整链路
        SetField("_app", app);
        SetField("_host", "Word");

        for (int i = 1; i <= Convert.ToInt32(doc.Shapes.Count); i++)
        {
            dynamic one = doc.Shapes.Item(i);
            one.Select();
            Console.WriteLine();
            Console.WriteLine("---- 浮动图 " + i + ": name='" + one.Name + "' id=" + one.ID +
                              " 尺寸比=" + (Convert.ToDouble(one.Width) / Convert.ToDouble(one.Height)).ToString("0.000") + " ----");
            object hh = Invoke("DetectPicture");
            if (hh == null) { Console.WriteLine("   DetectPicture = null"); continue; }
            Report(hh);
        }
        object hit = null;
        doc.Close(0);
        app.Quit();
    }


    private static void Report(object hit)
    {
        object p = Invoke("Extract", hit);
        if (p == null) { Console.WriteLine("   Extract = null"); return; }
        byte[] bytes = (byte[])p.GetType().GetField("Bytes").GetValue(p);
        string src = Convert.ToString(p.GetType().GetField("Source").GetValue(p));
        MethodInfo dec = _connect.GetMethod("Decode", BindingFlags.NonPublic | BindingFlags.Static);
        System.Drawing.Image im = (System.Drawing.Image)dec.Invoke(null, new object[] { bytes });
        Console.WriteLine("   来源=" + src + "  " + bytes.Length + " bytes -> " + im.Width + " x " + im.Height +
                          " px  图比=" + ((double)im.Width / im.Height).ToString("0.000"));
        im.Dispose();
    }

    private static void MakePng2(string path, int w, int h)
    {
        if (File.Exists(path)) return;
        using (System.Drawing.Bitmap bmp = new System.Drawing.Bitmap(w, h))
        {
            using (System.Drawing.Graphics g = System.Drawing.Graphics.FromImage(bmp)) g.Clear(System.Drawing.Color.FromArgb(30, 160, 80));
            bmp.Save(path, System.Drawing.Imaging.ImageFormat.Png);
        }
    }

    private static void MakePng(string path, int w, int h)
    {
        if (File.Exists(path)) return;
        using (System.Drawing.Bitmap bmp = new System.Drawing.Bitmap(w, h))
        {
            using (System.Drawing.Graphics g = System.Drawing.Graphics.FromImage(bmp)) g.Clear(System.Drawing.Color.FromArgb(220, 40, 40));
            bmp.Save(path, System.Drawing.Imaging.ImageFormat.Png);
        }
    }

    private static object Invoke(string name, params object[] args)
    {
        MethodInfo m = _connect.GetMethod(name, BindingFlags.NonPublic | BindingFlags.Instance);
        if (m == null) { Console.WriteLine("METHOD MISSING: " + name); return null; }
        try { return m.Invoke(_conn, m.GetParameters().Length == 0 ? new object[0] : args); }
        catch (TargetInvocationException ex)
        {
            Console.WriteLine("[" + name + "] THREW: " + ex.InnerException.Message);
            return null;
        }
    }

    private static void SetField(string name, object v)
    {
        FieldInfo fi = _connect.GetField(name, BindingFlags.NonPublic | BindingFlags.Instance);
        if (fi != null) fi.SetValue(_conn, v);
    }
}
