#ifndef BundleDir
  #define BundleDir "dist\PPT-Compressor-Glass-Fast"
#endif
#ifndef ReleaseDir
  #define ReleaseDir "dist"
#endif
#ifndef AppGuid
  #define AppGuid "{{A3863874-1649-4CBC-93C7-52830B667D49}"
#endif
#ifndef ShortcutName
  #define ShortcutName "PPT压缩工具"
#endif

[Setup]
AppId={#AppGuid}
AppName=PPT 压缩工具
AppVersion=2.0.4
VersionInfoVersion=2.0.4.0
VersionInfoProductVersion=2.0.4.0
VersionInfoDescription=PPT 压缩工具安装程序
AppPublisher=PPT Compressor
DefaultDirName={localappdata}\Programs\PPTCompressor
DefaultGroupName={#ShortcutName}
DisableDirPage=no
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
MinVersion=10.0
OutputDir={#ReleaseDir}
OutputBaseFilename=PPT压缩工具-v2.0.4-安装版
SetupIconFile=assets\compressor.ico
UninstallDisplayIcon={app}\PPT-Compressor.exe
UninstallDisplayName=PPT 压缩工具
Compression=lzma2/fast
SolidCompression=yes
WizardStyle=modern
WizardSizePercent=110
CloseApplications=yes
RestartApplications=no
InfoBeforeFile=使用说明.txt

[Languages]
Name: "chinesesimp"; MessagesFile: "ChineseSimplified.isl"

[Tasks]
Name: "desktopicon"; Description: "创建桌面快捷方式"; GroupDescription: "快捷方式："

[Files]
Source: "{#BundleDir}\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "使用说明.txt"; DestDir: "{app}"; Flags: ignoreversion
Source: "assets\compressor.ico"; DestDir: "{app}"; DestName: "PPT压缩工具.ico"; Flags: ignoreversion
Source: "assets\compressor.png"; DestDir: "{app}"; DestName: "软件图标.png"; Flags: ignoreversion
Source: "licenses\*"; DestDir: "{app}\licenses"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "*.py"; DestDir: "{app}\源码"; Flags: ignoreversion
Source: "*.spec"; DestDir: "{app}\源码"; Flags: ignoreversion
Source: "*.cmd"; DestDir: "{app}\源码"; Flags: ignoreversion
Source: "requirements.txt"; DestDir: "{app}\源码"; Flags: ignoreversion
Source: "version_info.txt"; DestDir: "{app}\源码"; Flags: ignoreversion
Source: "安装包.iss"; DestDir: "{app}\源码"; Flags: ignoreversion
Source: "ChineseSimplified.isl"; DestDir: "{app}\源码"; Flags: ignoreversion
Source: "使用说明.txt"; DestDir: "{app}\源码"; Flags: ignoreversion
Source: "assets\*"; DestDir: "{app}\源码\assets"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "licenses\*"; DestDir: "{app}\源码\licenses"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{autoprograms}\{#ShortcutName}\{#ShortcutName}"; Filename: "{app}\PPT-Compressor.exe"; WorkingDir: "{app}"
Name: "{autodesktop}\{#ShortcutName}"; Filename: "{app}\PPT-Compressor.exe"; WorkingDir: "{app}"; Tasks: desktopicon

[Run]
Filename: "{app}\PPT-Compressor.exe"; Description: "启动 PPT 压缩工具"; Flags: nowait postinstall skipifsilent
