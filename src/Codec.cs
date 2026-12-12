using System;
using System.IO;
using System.Collections.Generic;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Runtime.InteropServices;
using System.Linq;

namespace SlideTIFF {
 [ComVisible(false)]
 public static class Codec {
  public static int[] Pages(string text, int current, int total) {
   string s = text.Trim().Replace('，', ',');
   if (s == "0" && current > 0 && current <= total) return new[] { current };
   if (s.Equals("all",StringComparison.OrdinalIgnoreCase)) return Enumerable.Range(1,total).ToArray();
   var pages = new List<int>();
   var seen = new HashSet<int>();
   foreach(string segment in s.Split(',')) {
    string[] parts = segment.Split('-');
    int start, end;
    if (parts.Length > 2 || !int.TryParse(parts[0],out start) ||
        !int.TryParse(parts[parts.Length-1],out end) || start < 1 || end < start || end > total)
     throw new ArgumentException("页码范围无效。请输入 0、all 或 1-3,5，最大页码为 "+total+"。");
    for(int i=start;i<=end;i++) if(seen.Add(i)) pages.Add(i);
   }
   return pages.ToArray();
  }

  // -1 preserves the complete raster. Only exact white or fully transparent borders are eligible.
  static Int32Rect Bounds(BitmapSource src, int margin, out bool opaque) {
   int w=src.PixelWidth, h=src.PixelHeight, l=w, t=h, r=-1, b=-1;
   opaque=true;
   int stride=checked(w*4);
   byte[] rows=new byte[checked(stride*32)];
   for(int y=0;y<h;y+=32) {
    int count=Math.Min(h-y,32);
    src.CopyPixels(new Int32Rect(0,y,w,count),rows,stride,0);
    for(int j=0;j<count;j++) {
     for(int x=0,k=j*stride;x<w;x++,k+=4) {
      if(rows[k+3]!=255) opaque=false;
      if(margin<0 || rows[k+3]==0 ||
         (rows[k]==255 && rows[k+1]==255 && rows[k+2]==255 && rows[k+3]==255)) continue;
      if(x<l) l=x; if(x>r) r=x;
      if(y+j<t) t=y+j; if(y+j>b) b=y+j;
     }
    }
   }
   if(r<0) return new Int32Rect(0,0,w,h);
   l=Math.Max(0,l-margin);t=Math.Max(0,t-margin);
   r=Math.Min(w-1,r+margin);b=Math.Min(h-1,b+margin);
   return new Int32Rect(l,t,r-l+1,b-t+1);
  }

  static BitmapFrame Frame(BitmapFrame f,int margin,double dpi,double inches) {
   var fmt=f.Format;
   if(fmt!=PixelFormats.Rgb24 && fmt!=PixelFormats.Bgr24 && fmt!=PixelFormats.Bgra32 &&
      fmt!=PixelFormats.Bgr32 && fmt!=PixelFormats.Indexed8)
    throw new NotSupportedException("仅支持 8 位/通道的 RGB、RGBA 或索引色图片。其他位深或色彩模式请保留原图。");
   BitmapSource bgra=fmt==PixelFormats.Bgra32 ? (BitmapSource)f :
      new FormatConvertedBitmap(f,PixelFormats.Bgra32,null,0);
   bool opaque;
   var rect=Bounds(bgra,margin,out opaque);
   var encfmt=opaque ? PixelFormats.Rgb24 : PixelFormats.Bgra32;
   BitmapSource raster=opaque ? (BitmapSource)new FormatConvertedBitmap(bgra,encfmt,null,0) : bgra;
   int stride=checked(rect.Width*(opaque?3:4));
   byte[] bytes=new byte[checked(stride*rect.Height)];
   raster.CopyPixels(rect,bytes,stride,0);
   double x=dpi>0?dpi:f.DpiX, y=dpi>0?dpi:f.DpiY;
   if(inches>0) x=y=Math.Ceiling(rect.Width/inches);
   var output=BitmapSource.Create(rect.Width,rect.Height,x,y,encfmt,null,bytes,stride);
   return BitmapFrame.Create(output,null,null,f.ColorContexts);
  }

  static void Write(string original, string tmp, int margin, double dpi, double inches) {
   using(var input=File.OpenRead(original)) {
    var dec=BitmapDecoder.Create(input,BitmapCreateOptions.PreservePixelFormat |
     BitmapCreateOptions.IgnoreColorProfile,BitmapCacheOption.OnLoad);
    if(!(dec is TiffBitmapDecoder || dec is PngBitmapDecoder) || dec.Frames.Count!=1)
     throw new NotSupportedException("请选择单页 TIFF 或 PNG。");
    var f=dec.Frames[0];
    if(f.Metadata is BitmapMetadata && dec is TiffBitmapDecoder) {
     object orientation=((BitmapMetadata)f.Metadata).GetQuery("/ifd/{ushort=274}");
     if(orientation!=null && Convert.ToInt32(orientation)!=1)
      throw new NotSupportedException("该 TIFF 带有旋转方向标记，请先确认方向。");
    }
    var encoder=new TiffBitmapEncoder {Compression=TiffCompressOption.Zip};
    encoder.Frames.Add(Frame(f,margin,dpi,inches));
    using(var output=new FileStream(tmp,FileMode.CreateNew,FileAccess.Write,FileShare.None)) encoder.Save(output);
   }
  }

  public static string Save(string source,string target,int margin,double dpi,double inches) {
   string folder=Path.GetDirectoryName(Path.GetFullPath(target));
   string tmp=Path.Combine(folder,"."+Guid.NewGuid().ToString("N")+".tmp");
   try {
    Write(source,tmp,margin,dpi,inches);
    string dest=target;
    for(int i=2;File.Exists(dest);i++)
     dest=Path.Combine(folder,Path.GetFileNameWithoutExtension(target)+" ("+i+")"+Path.GetExtension(target));
    File.Move(tmp,dest);
    return dest;
   } finally { if(File.Exists(tmp)) File.Delete(tmp); }
  }
 }
}
