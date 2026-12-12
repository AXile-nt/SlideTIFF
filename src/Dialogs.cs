using System;
using System.IO;
using System.Drawing;
using System.Windows.Forms;
using System.Collections.Generic;
using System.Threading.Tasks;
using PPT=Microsoft.Office.Interop.PowerPoint;

namespace SlideTIFF {
 internal class ToolWindow:Form {
  protected ToolWindow(string title,int h) {
   AutoScaleMode=AutoScaleMode.Dpi;
   AutoScaleDimensions=new SizeF(96,96);
   Font=new Font("Microsoft YaHei UI",9F);
   Text=title;FormBorderStyle=FormBorderStyle.FixedDialog;
   ShowInTaskbar=false;MinimizeBox=MaximizeBox=false;
   StartPosition=FormStartPosition.CenterParent;
   ClientSize=new Size(490,h);BackColor=Color.White;
  }
  protected T Place<T>(T item,int x,int y,int width,int height) where T:Control {
   item.SetBounds(x,y,width,height);
   Controls.Add(item);return item;
  }
  protected Label Caption(string text,int y) {
   return Place(new Label {Text=text,TextAlign=ContentAlignment.MiddleLeft,AutoEllipsis=true},20,y,450,25);
  }
  protected Button Primary(string text,int y){
   return Place(new Button{Text=text,BackColor=Color.FromArgb(17,98,120),ForeColor=Color.White,
    FlatStyle=FlatStyle.Flat},342,y,126,34);
  }
 }
 internal sealed class Options:ToolWindow {
  readonly PPT.Presentation doc;
  readonly int current;
  readonly TextBox pages;
  readonly NumericUpDown dpi,padding;
  readonly ComboBox print;
  readonly CheckBox crop;
  readonly Label info;
  public readonly List<Job> Jobs=new List<Job>();
  public Options(PPT.Presentation presentation,int page):base("SlideTIFF · 无损导出 TIFF",333) {
   doc=presentation;current=page;
   Caption("导出页码",20).Width=98;
   pages=Place(new TextBox{Text="0"},126,21,130,28);
   Place(new Label{Text="0 = 当前第 "+page+" 页，all = 全部",TextAlign=ContentAlignment.MiddleLeft},268,20,215,25);
   Caption("也可输入 1-3,5 等页码组合。共 "+doc.Slides.Count+" 页。",49).ForeColor=Color.DimGray;
   Caption("渲染分辨率",88).Width=98;
   dpi=Place(new NumericUpDown{Minimum=1,Maximum=2400,Value=300,Increment=50},126,88,90,28);
   Place(new Label{Text="DPI",TextAlign=ContentAlignment.MiddleLeft},226,88,45,25);
   info=Caption("",119); info.ForeColor=Color.DimGray;
   dpi.ValueChanged+=delegate{Preview();};Preview();
   Caption("打印尺寸",158).Width=98;
   print=Place(new ComboBox{DropDownStyle=ComboBoxStyle.DropDownList},126,158,340,28);
   print.Items.AddRange(new object[]{"按实际渲染分辨率保存","双栏宽 7 英寸（仅调整 DPI 标记）","单栏 / TOC 宽 3.25 英寸（仅调整 DPI 标记）"});
   print.SelectedIndex=0;
   crop=Place(new CheckBox{Text="裁剪白边",Checked=true},20,201,100,26);
   padding=Place(new NumericUpDown{Maximum=2000,Value=10},126,201,90,26);
   Place(new Label{Text="px  保留边距",TextAlign=ContentAlignment.MiddleLeft},226,201,145,26);
   crop.CheckedChanged+=delegate{padding.Enabled=crop.Checked;};
   Caption("ZIP 无损压缩  ·  不重采样  ·  重名文件自动加序号",242).ForeColor=Color.DimGray;
   var cancel=Place(new Button{Text="取消",DialogResult=DialogResult.Cancel},232,279,96,34);
   CancelButton=cancel;
   var go=Primary("选择保存位置",279);AcceptButton=go;
   go.Click+=delegate{try{Choose();}catch(Exception ex){MessageBox.Show(this,ex.Message,Text);}};
  }
  int Pixels(float pts){return Math.Max(1,checked((int)Math.Round(pts*(double)dpi.Value/72)));}
  void Preview(){
   int w=Pixels(doc.PageSetup.SlideWidth),h=Pixels(doc.PageSetup.SlideHeight);
   info.Text=String.Format("整页约 {0:N0} × {1:N0} 像素。",w,h)+((long)w*h>100000000?"大画布可能触发 PowerPoint 导出尺寸限制。":"");
  }
  void Choose(){
   int w=Pixels(doc.PageSetup.SlideWidth),h=Pixels(doc.PageSetup.SlideHeight);
   if((long)w*h>int.MaxValue/4) throw new ArgumentException("此尺寸超过位图内存上限，请降低 DPI 或缩小画布。");
   int[] range=Codec.Pages(pages.Text,current,doc.Slides.Count);
   string stem=Path.GetFileNameWithoutExtension(doc.Name);
   string initial=Directory.Exists(doc.Path)?doc.Path:Environment.GetFolderPath(Environment.SpecialFolder.MyPictures);
   string output;
   if(range.Length==1){
    using(var dlg=new SaveFileDialog{InitialDirectory=initial,Title="另存为无损 TIFF（同名文件自动编号）",Filter="TIFF 图片|*.tif;*.tiff",
      DefaultExt="tif",AddExtension=true,RestoreDirectory=true,OverwritePrompt=false,FileName=stem+"-第"+range[0]+"页-无损.tif"}){
     if(dlg.ShowDialog(this)!=DialogResult.OK)return;
     output=dlg.FileName;
     string ext=Path.GetExtension(output).ToLowerInvariant();
     if(ext!=".tif" && ext!=".tiff")output+=".tif";
    }
   } else {
    using(var dlg=new FolderBrowserDialog{SelectedPath=initial,Description="选择无损 TIFF 的输出文件夹"}){
     if(dlg.ShowDialog(this)!=DialogResult.OK)return;
     output=dlg.SelectedPath;
    }
   }
   Jobs.Clear();
   foreach(int i in range)Jobs.Add(new Job{ Slide=doc.Slides[i], Width=w,Height=h, Dpi=(double)dpi.Value,
    Inches=print.SelectedIndex==1?7:print.SelectedIndex==2?3.25:0,Margin=crop.Checked?(int)padding.Value:-1,
    Target=range.Length==1?output:Path.Combine(output,stem+"-第"+i+"页-无损.tif")});
   DialogResult=DialogResult.OK;
  }
 }
 internal sealed class Progress:ToolWindow {
  readonly List<Job> jobs;
  readonly Label status;
  readonly ProgressBar bar;
  readonly TextBox details;
  readonly Button close;
  bool stop,done;
  public Progress(List<Job> batch):base("SlideTIFF · TIFF 无损压缩",270) {
   jobs=batch;
   status=Caption("正在准备…",13);
   bar=Place(new ProgressBar{Maximum=batch.Count},20,50,448,13);
   details=Place(new TextBox{ReadOnly=true,Multiline=true,ScrollBars=ScrollBars.Vertical,BackColor=Color.White},20,80,448,123);
   close=Primary("停止后续任务",217);
   close.Click+=delegate{if(done)Close();else CancelRemaining();};
   FormClosing+=delegate(object s,FormClosingEventArgs e){if(!done){CancelRemaining();e.Cancel=true;}};
   Shown+=Begin;
  }
  void CancelRemaining(){stop=true;close.Enabled=false;status.Text="正在完成当前图片…";}
  static string Compress(Job job,string path) {
   double dpi=job.Dpi;
   if(job.Input==null){
    using(var image=Image.FromFile(path)){
     if(image.Width!=job.Width || image.Height!=job.Height)
      dpi*=Math.Min((double)image.Width/job.Width,(double)image.Height/job.Height);
    }
   }
   string dest=Codec.Save(path,job.Target,job.Margin,dpi,job.Inches);
   var file=new FileInfo(dest);
   string summary=String.Format("{0:N2} MB",file.Length/1000000.0);
   if(job.Input!=null)summary=String.Format("{0:N2} MB → ",new FileInfo(path).Length/1000000.0)+summary;
   else if(Math.Abs(dpi-job.Dpi)>1)summary+="  （PowerPoint 实际渲染约 "+Math.Round(dpi)+" DPI）";
   return summary+Environment.NewLine+dest;
  }
  async void Begin(object sender,EventArgs args){
   int ok=0;
   try{
    foreach(Job job in jobs){
     if(stop)break;
     string path=null;
     try{
      status.Text="正在处理 "+(bar.Value+1)+" / "+jobs.Count+"   "+Path.GetFileName(job.Target);
      path=job.Prepare();
      string summary=await Task.Run(()=>Compress(job,path));
      details.AppendText(summary+Environment.NewLine);ok++;
     }catch(Exception ex){details.AppendText(Path.GetFileName(job.Target)+"  未保存："+ex.Message+Environment.NewLine);}
     finally{
      if(job.Input==null && path!=null) {
       try{File.Delete(path);}catch(Exception ex){details.AppendText("清理临时 PNG 失败："+ex.Message+Environment.NewLine);}
      }
     }
     bar.Value++;
    }
   }finally{
    done=true;close.Enabled=true;close.Text="关闭";AcceptButton=close;
    status.Text=String.Format("已保存 {0} 张，失败 {1} 张，未处理 {2} 张。",ok,bar.Value-ok,jobs.Count-bar.Value);
   }
  }
 }
}
