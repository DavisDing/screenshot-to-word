#ifndef BuildVersion
  #define BuildVersion "dev"
#endif

[Setup]
AppId=DavisDing.ScreenshotToWord
AppName=Screenshot To Word
AppVersion={#BuildVersion}
DefaultDirName={localappdata}\Programs\DesktopTestTool
DisableDirPage=yes
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
SetupArchitecture=x64
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
SetupIconFile=setup.ico
UninstallDisplayIcon={app}\DesktopTestTool.exe
OutputDir=..\dist
OutputBaseFilename=DesktopTestTool-windows-setup
Compression=lzma2
SolidCompression=yes

[Files]
Source: "..\package\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs

[Icons]
Name: "{userprograms}\Screenshot To Word"; Filename: "{app}\DesktopTestTool.exe"; WorkingDir: "{app}"
