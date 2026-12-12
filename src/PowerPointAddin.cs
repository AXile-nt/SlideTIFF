using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using System.Collections.Generic;
using System.Reflection;
using Extensibility;
using Office=Microsoft.Office.Core;
using PPT=Microsoft.Office.Interop.PowerPoint;

[assembly: ComVisible(false)]
[assembly: AssemblyVersion("1.0.0.0")]
[assembly: AssemblyTitle("SlideTIFF · PowerPoint 无损出图")]
namespace SlideTIFF {
 [ComVisible(true), Guid("FF13C8D3-2985-4C6F-9218-4067C5BEC310"), InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
 public interface IActions {
  [DispId(201)] void ExportTiff(Office.IRibbonControl control);
  [DispId(202)] void CompressFiles(Office.IRibbonControl control);
 }
 [ComVisible(true),Guid("71A99119-6CAE-472B-8AB7-DE44293A8A7B"),ProgId("SlideTIFF.PowerPoint"),
  ClassInterface(ClassInterfaceType.None),ComDefaultInterface(typeof(IActions))]
 public sealed class PowerPointAddin : IDTExtensibility2,Office.IRibbonExtensibility,IActions {
  private PPT.Application app;
  private bool busy;
  private const string Title="SlideTIFF";
  public void OnConnection(object application,ext_ConnectMode mode,object instance,ref Array custom) {
   app=(PPT.Application)application;
  }
  public void OnDisconnection(ext_DisconnectMode mode,ref Array custom) { app=null; }
  public void OnAddInsUpdate(ref Array custom){}
  public void OnStartupComplete(ref Array custom){}
  public void OnBeginShutdown(ref Array custom){}
  public string GetCustomUI(string ribbonID) {
   return @"<customUI xmlns='http://schemas.microsoft.com/office/2006/01/customui'>
    <ribbon><tabs><tab idMso='TabHome'><group id='SlideTIFFGroup' label='SlideTIFF'>
    <button id='SlideTIFFExport' label='无损导出 TIFF' imageMso='FileSaveAs' onAction='ExportTiff'
      screentip='从当前演示文稿导出 TIFF' supertip='选择分辨率和页码，可裁剪白边。用 ZIP 无损压缩保存，不覆盖已有文件。'/>
    <button id='SlideTIFFCompress' label='压缩已有图片' imageMso='FileOpen' onAction='CompressFiles'
      screentip='将已有 TIFF 或 PNG 另存为无损 TIFF' supertip='支持多选。保留像素、分辨率和透明背景，自动另存到原图所在文件夹。'/>
    </group></tab></tabs></ribbon></customUI>";
  }
  private sealed class ParentWindow:IWin32Window {
   public IntPtr Handle {get; private set;}
   public ParentWindow(int hwnd){ Handle=new IntPtr(hwnd); }
  }
  void Run(Action<IWin32Window> start) {
   if (busy) return;
   busy=true;
   try {start(new ParentWindow(app.HWND));}
   catch(Exception ex){MessageBox.Show(ex.Message,Title,MessageBoxButtons.OK,MessageBoxIcon.Warning);}
   finally {busy=false;}
  }
  public void CompressFiles(Office.IRibbonControl control) {
   Run(delegate(IWin32Window parent) {
    using(var dlg=new OpenFileDialog {Title="选择 TIFF 或 PNG（可多选，原文件保持不变）",Multiselect=true,
     Filter="图片 (*.tif;*.tiff;*.png)|*.tif;*.tiff;*.png",RestoreDirectory=true}){
     if(dlg.ShowDialog(parent)!=DialogResult.OK)return;
     var batch=new List<Job>();
     foreach(string file in dlg.FileNames)
      batch.Add(new Job {Input=file,Target=Path.Combine(Path.GetDirectoryName(file),Path.GetFileNameWithoutExtension(file)+"-无损.tif")});
     using(var progress=new Progress(batch))progress.ShowDialog(parent);
    }
   });
  }
  public void ExportTiff(Office.IRibbonControl control) {
   Run(delegate(IWin32Window parent) {
    if(app.Presentations.Count==0 || app.Windows.Count==0)throw new InvalidOperationException("请先打开一个演示文稿。");
    var doc=app.ActivePresentation;
    int current=0;
    try {current=((PPT.Slide)app.ActiveWindow.View.Slide).SlideIndex;}
    catch(COMException){current=0;}
    if(current<1 && app.ActiveWindow.Selection.Type==PPT.PpSelectionType.ppSelectionSlides)
     current=app.ActiveWindow.Selection.SlideRange[1].SlideIndex;
    if(current<1) throw new InvalidOperationException("请切换到普通视图并选中要导出的幻灯片。");
    using(var options=new Options(doc,current)){
     if(options.ShowDialog(parent)!=DialogResult.OK)return;
     var jobs=options.Jobs;
     using(var progress=new Progress(jobs))progress.ShowDialog(parent);
    }
   });
  }
 }
 internal sealed class Job {
  public string Input,Target;
  public int Margin=-1,Width,Height;
  public double Dpi,Inches;
  public PPT.Slide Slide;
  public string Prepare(){
   if(Slide==null)return Input;
   string png=Path.Combine(Path.GetTempPath(),"SlideTIFF-"+Guid.NewGuid().ToString("N")+".png");
   try {Slide.Export(png,"PNG",Width,Height);return png;}
   catch{if(File.Exists(png))File.Delete(png);throw;}
  }
 }
}
