# SlideTIFF · PowerPoint 无损出图

把 PowerPoint 里的科研组图直接导出为 **ZIP 无损压缩的 TIFF**，也可以批量压缩已有的 TIFF 和 PNG。图片在本机处理，原文件保持不变。

**[下载 Windows x64 安装程序](https://github.com/AXile-nt/SlideTIFF/releases/latest/download/SlideTIFF-Setup.exe)** · [版本说明与校验值](https://github.com/AXile-nt/SlideTIFF/releases/latest) · [反馈问题](https://github.com/AXile-nt/SlideTIFF/issues)

## 开始使用

1. 准备 64 位 Windows 和 64 位桌面版 PowerPoint。需要 .NET Framework 4.8 和 Office 主互操作程序集（PIA）。无需安装其他导图插件。
2. 保存文稿并关闭 PowerPoint。运行 `SlideTIFF-Setup.exe`，确认安装到当前用户。安装包未做代码签名，可先核对发行页的 SHA-256。
3. 重新打开 PowerPoint，在 **开始 → SlideTIFF** 中选择操作。

| 按钮 | 用途 |
| --- | --- |
| **无损导出 TIFF** | 输入 `0` 导出当前页，`all` 导出全部，或输入 `1-3,5`。可设置渲染 DPI、裁剪白边和保留边距。 |
| **压缩已有图片** | 多选单页 TIFF 或 PNG，在原图旁生成 `-无损.tif` 副本。保留像素尺寸和分辨率，重名时自动编号。 |

**卸载**时关闭 PowerPoint，再运行同一个安装程序并确认卸载。

## 准备投稿图片

例如，裁边后的图片宽 4200 像素，选择 7 英寸双栏宽度后，文件标记为 600 DPI。打印宽度预设只调整分辨率标记，保留原有像素。另提供 3.25 英寸选项。请按期刊实际栏宽和字号要求检查成图。

- 无损压缩保留渲染得到的像素。PowerPoint 可能限制超大画布的输出尺寸。要保留整页，请取消勾选“裁剪白边”。
- 支持常见 8 位/通道 RGB、RGBA 和 8 位索引色单页图片。保留透明像素，去除全不透明图像的冗余透明通道。不保证保留图层或全部元数据。
- 输出是可直接打开的 `.tif` 文件。压缩效果取决于图像内容，已经压缩的 PNG 转为 TIFF 可能更大。

## English

SlideTIFF is a Windows PowerPoint add-in for exporting scientific figures as lossless, ZIP-compressed TIFF files. Export selected slides or batch-convert existing TIFF and PNG images locally. Print-width presets adjust DPI metadata without resampling.

Close 64-bit desktop PowerPoint, run the [installer](https://github.com/AXile-nt/SlideTIFF/releases/latest/download/SlideTIFF-Setup.exe), then open **Home → SlideTIFF**. The interface is in Chinese. The first button exports slides and the second converts existing images. Run the installer again to uninstall.

## 从源码构建

在装有上述依赖的电脑上，使用 64 位 Windows PowerShell 5.1 在仓库根目录运行以下命令。构建产物位于 `dist`。安装测试使用隔离的临时注册表项。

```powershell
.\Build.ps1
.\tests\CheckRibbon.ps1
.\tests\Verify.ps1
.\tests\VerifySetup.ps1
.\tests\InstallCycle.ps1
```

## 致谢

本项目的使用场景受到 [ExportSlidesWithDPI_PPT](https://github.com/groele/ExportSlidesWithDPI_PPT) 启发。SlideTIFF 独立实现，不包含该插件的二进制文件。
