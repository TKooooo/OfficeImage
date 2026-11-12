using System;
using System.Drawing;
using System.IO;
using System.Reflection;

/// <summary>
/// Word / PowerPoint 的取图路径诊断：同一个文档里放两张尺寸不同的图，
/// 逐个选中调用插件的 DetectPicture + Extract，看拿到的是不是"对的那张"原图。
/// 用法: imgdiag.exe ImageZoomAddin.dll word|ppt 输出目录
/// </summary>
internal static class ImgDiag
{
    private static Type _connect;
    private static object _conn;
    private static string _dir;

    private static void Main(string[] args)
    {
        string dll = args[0];
        string host = args[1];
        _dir = args[2];
        Directory.CreateDirectory(_dir);

        string a = Path.Combine(_dir, "a_red_300x200.png");
        string b = Path.Combine(_dir, "b_green_120x400.png");
        MakePng(a, 300, 200, 220, 40, 40);
        MakePng(b, 120, 400, 30, 160, 80);

        Assembly asm = Assembly.LoadFrom(dll);
        _connect = asm.GetType("ImageZoomAddin.Connect");
        _conn = Activator.CreateInstance(_connect);

        if (host == "word") RunWord(a, b);
        else RunPpt(a, b);
    }

    private static void RunWord(string a, string b)
    {
        dynamic app = Activator.CreateInstance(Type.GetTypeFromProgID("Word.Application"));
        app.Visible = false;
        app.DisplayAlerts = 0;
        dynamic doc = app.Documents.Add();
        dynamic p1 = doc.InlineShapes.AddPicture(a);
        doc.Content.InsertParagraphAfter();
        dynamic p2 = doc.InlineShapes.AddPicture(b);
        Console.WriteLine("word " + app.Version + "  内嵌图 " + doc.InlineShapes.Count + " 张" +
                          "  浮动图 " + doc.Shapes.Count + " 张");

        SetField("_app", app);
        SetField("_host", "Word");

        for (int i = 1; i <= Convert.ToInt32(doc.InlineShapes.Count); i++)
        {
            dynamic pic = doc.InlineShapes.Item(i);
            pic.Select();
            Console.WriteLine();
            Console.WriteLine("---- 第 " + i + " 张 ----");
            object h = Invoke("DetectPicture");
            if (h == null) { Console.WriteLine("   DetectPicture = null"); continue; }
            Check(h, Convert.ToDouble(pic.Width) / Convert.ToDouble(pic.Height));
        }

        string outDoc = Path.Combine(_dir, "wordtest.docx");
        doc.SaveAs2(outDoc, 16);
        doc.Close(0);
        app.Quit();
        Console.WriteLine("saved " + outDoc);
    }

    private static void RunPpt(string a, string b)
    {
        dynamic app = Activator.CreateInstance(Type.GetTypeFromProgID("PowerPoint.Application"));
        app.Visible = true;
        dynamic prs = app.Presentations.Add();
        dynamic slide = prs.Slides.Add(1, 12);
        slide.Shapes.AddPicture(a.Replace((char)47, (char)92), 0, -1, 60, 60, 200, 133);
        slide.Shapes.AddPicture(b.Replace((char)47, (char)92), 0, -1, 320, 60, 80, 267);
        Console.WriteLine("ppt " + app.Version + "  形状 " + slide.Shapes.Count + " 个");

        SetField("_app", app);
        SetField("_host", "PowerPoint");

        for (int i = 1; i <= Convert.ToInt32(slide.Shapes.Count); i++)
        {
            dynamic s = slide.Shapes.Item(i);
            s.Select();
            Console.WriteLine();
            Console.WriteLine("---- 第 " + i + " 个形状 (id=" + s.Id + ") ----");
            object h = Invoke("DetectPicture");
            if (h == null) { Console.WriteLine("   DetectPicture = null"); continue; }
            Check(h, Convert.ToDouble(s.Width) / Convert.ToDouble(s.Height));
        }

        string outPpt = Path.Combine(_dir, "ppttest.pptx");
        prs.SaveAs(outPpt);
        prs.Close();
        app.Quit();
        Console.WriteLine("saved " + outPpt);
    }

    private static void Check(object h, double shapeRatio)
    {
        MethodInfo ex = _connect.GetMethod("Extract", BindingFlags.NonPublic | BindingFlags.Instance);
        object p = null;
        try { p = ex.Invoke(_conn, new object[] { h }); }
        catch (TargetInvocationException e) { Console.WriteLine("   Extract THREW: " + e.InnerException.Message); return; }
        if (p == null) { Console.WriteLine("   Extract = null"); return; }

        byte[] bytes = (byte[])p.GetType().GetField("Bytes").GetValue(p);
        string src = Convert.ToString(p.GetType().GetField("Source").GetValue(p));
        MethodInfo dec = _connect.GetMethod("Decode", BindingFlags.NonPublic | BindingFlags.Static);
        Image im = (Image)dec.Invoke(null, new object[] { bytes });
        double imgRatio = (double)im.Width / im.Height;
        double diff = Math.Abs(imgRatio - shapeRatio);
        string verdict = diff < 0.02 ? "  <= 与形状宽高比一致（正确）" : "  <= !! 宽高比对不上（取错了图）";
        Console.WriteLine("   来源=" + src + "  " + bytes.Length + " bytes -> " + im.Width + " x " + im.Height +
                          " px  形状比=" + shapeRatio.ToString("0.000") + " 图比=" + imgRatio.ToString("0.000") + verdict);
        im.Dispose();
    }

    private static void MakePng(string path, int w, int h, int r, int g, int bl)
    {
        if (File.Exists(path)) return;
        using (Bitmap bmp = new Bitmap(w, h))
        {
            using (Graphics gr = Graphics.FromImage(bmp)) gr.Clear(Color.FromArgb(r, g, bl));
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
