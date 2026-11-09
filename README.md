# PPT 压缩工具 · PPT Compressor

Windows 桌面 PPT 压缩工具，当前源码版本 **v2.0.4**。采用 PySide6 玻璃风格界面，保留原压缩核心。

## 下载安装

**[下载 Windows 安装包 v2.0.4](https://github.com/ounsweetenedtoffeeo-code/ppt-compressor/releases/download/v2.0.4/PPT-Compressor-v2.0.4-Setup.exe)** · [查看所有版本](https://github.com/ounsweetenedtoffeeo-code/ppt-compressor/releases)

下载后双击 EXE，按提示安装；无需另装 Python。也可从右侧 **Releases** 进入，在 **Assets** 中选择 `PPT-Compressor-v2.0.4-Setup.exe`。`Source code` 压缩包是源码，不是安装程序。仓库为私有，下载时需要登录有访问权限的 GitHub 账号。

## 本次更新

- 修复覆盖确认、错误和任务提示弹窗黑底文字不清的问题。
- 统一浅色弹窗和中文按钮；覆盖确认默认取消，保留原有压缩功能。

## 功能

- 源文件压缩：支持 PPTX，提供严格无损、高清、极限和超级极限档位。
- 可选压缩内嵌视频；失败或压缩无收益时保留原视频。
- 将 PPT / PPTX / PPTM 转为图片 PPT，再按需要压缩。
- 拖放导入、自定义输出位置、处理进度和结果目录定位。

完整操作与各档位区别见 [使用说明](使用说明.txt)。源文件压缩无需 PowerPoint；图片 PPT 转换需要本机 Microsoft PowerPoint。

## 从源码运行

推荐 Windows 10 / 11 x64、Python 3.12。进入仓库目录后运行：

```powershell
py -3.12 -m venv .venv
.venv\Scripts\python.exe -m pip install -r requirements.txt
.venv\Scripts\python.exe ppt_compressor_app.py
```

视频编码器由 `imageio-ffmpeg` 依赖提供。不同压缩档位对图片细节的影响见使用说明。

## 构建 EXE 和安装程序

双击 `build.cmd`，或运行：

```powershell
.venv\Scripts\python.exe -m pip install pyinstaller==6.22.3
.venv\Scripts\python.exe -m PyInstaller --noconfirm --clean PPT_Compressor_Glass.spec
```

配置会生成单文件 EXE 和 `dist/PPT-Compressor-Glass-Fast/` 快速启动目录。安装 Inno Setup 6 后运行 `build_installer.cmd`，生成带桌面快捷方式和卸载入口的安装包。如编译器不在默认位置，可设置环境变量 `ISCC` 为 `ISCC.exe` 路径。

构建产物、依赖二进制、缓存和测试文件不纳入 Git。

## 主要文件

| 文件 | 用途 |
| --- | --- |
| `ppt_compressor_app.py` | 玻璃界面、任务管理与进度展示 |
| `ppt_image_compressor.py` | PPTX、图片和视频压缩核心 |
| `glass_theme.py`、`number_controls.py` | 主题、图标与数值控件 |
| `assets/` | SVG、PNG、ICO 图标原稿 |
| `PPT_Compressor_Glass.spec`、`安装包.iss` | 应用与安装包构建配置 |
| `licenses/` | 第三方许可证与来源说明 |

## 第三方声明

保留已有源码与 [第三方组件声明](licenses/THIRD_PARTY_NOTICES.txt)；各组件适用各自许可证。本次上传未为原项目另行指定许可证。

## 后续更新到 GitHub

在本仓库目录修改源码后运行：

```powershell
git add .
git commit -m "说明本次修改"
git push
```

本仓库使用 `main` 分支。首次在其他电脑开发时，先登录 GitHub 并克隆私有仓库。
