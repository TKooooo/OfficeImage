using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;

/// <summary>把 Word 里每个内嵌图的 Range.WordOpenXML 存成文件，看它到底返回了什么。</summary>
internal static class WordXml
{
    private static void Main(string[] args)
    {
        string dir = args[0];
        Directory.CreateDirectory(dir);
        string a = Path.Combine(dir, "a.png");
        string b = Path.Combine(dir, "b.png");
        MakePng(a, 300, 200, 220, 40, 40);
        MakePng(b, 120, 400, 30, 160, 80);

        dynamic app = Activator.CreateInstance(Type.GetTypeFromProgID("Word.Application"));
        app.Visible = false;
        app.DisplayAlerts = 0;
        dynamic doc = app.Documents.Add();
        doc.InlineShapes.AddPicture(a);
        doc.Content.InsertParagraphAfter();
        doc.InlineShapes.AddPicture(b);
        Console.WriteLine("inline = " + doc.InlineShapes.Count);

        for (int i = 1; i <= Convert.ToInt32(doc.InlineShapes.Count); i++)
        {
            dynamic pic = doc.InlineShapes.Item(i);
            pic.Select();
            string xml = Convert.ToString(pic.Range.WordOpenXML);
            string path = Path.Combine(dir, "inline" + i + ".xml");
            File.WriteAllText(path, xml, Encoding.UTF8);
            Console.WriteLine("inline " + i + ": " + xml.Length + " chars -> " + path);
        }

        doc.Close(0);
        app.Quit();
    }

    private static void MakePng(string path, int w, int h, int r, int g, int bl)
    {
        if (File.Exists(path)) return;
        using (System.Drawing.Bitmap bmp = new System.Drawing.Bitmap(w, h))
        {
            using (System.Drawing.Graphics gr = System.Drawing.Graphics.FromImage(bmp)) gr.Clear(System.Drawing.Color.FromArgb(r, g, bl));
            bmp.Save(path, System.Drawing.Imaging.ImageFormat.Png);
        }
    }
}
