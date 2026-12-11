; Windows installer for Own Your Underwriting (Inno Setup 6). Built in CI by .github/workflows/windows.yml:
;   iscc /DAppVersion=0.3.0 packaging\windows\installer.iss
; after packaging\windows\build.py has made dist\OwnYourUnderwriting\.
;
; Installs for the current user only (no admin rights, no IT ticket) into %LOCALAPPDATA%\Programs, adds a
; Start menu shortcut and, if ticked, a desktop one. Nothing runs in the background and nothing starts with
; Windows: the app runs only while its window is open. Uninstall from Settings > Apps.

#ifndef AppVersion
  #define AppVersion "0.0.0"
#endif

[Setup]
AppId={{6C1B9E52-3D0A-4F7E-9C1D-0A7E5B2F4C31}
AppName=Own Your Underwriting
AppVersion={#AppVersion}
AppPublisher=Own Your Underwriting
AppPublisherURL=https://github.com/mlevine93/own-your-underwriting
DefaultDirName={localappdata}\Programs\Own Your Underwriting
DefaultGroupName=Own Your Underwriting
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog
OutputDir=..\..\dist
OutputBaseFilename=OwnYourUnderwriting-Setup-{#AppVersion}
SetupIconFile=oyu.ico
UninstallDisplayIcon={app}\OwnYourUnderwriting.exe
LicenseFile=..\..\LICENSE
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible

[Tasks]
Name: "desktopicon"; Description: "Put a shortcut on the desktop"; GroupDescription: "Shortcuts:"

[Files]
Source: "..\..\dist\OwnYourUnderwriting\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "..\..\samples\larkspur-flats-rent-roll.xlsx"; DestDir: "{app}\Sample files"; Flags: ignoreversion
Source: "..\..\samples\larkspur-flats-t12.xlsx"; DestDir: "{app}\Sample files"; Flags: ignoreversion

[Icons]
Name: "{group}\Own Your Underwriting"; Filename: "{app}\OwnYourUnderwriting.exe"; WorkingDir: "{app}"
Name: "{group}\Sample files"; Filename: "{app}\Sample files"
Name: "{group}\Uninstall Own Your Underwriting"; Filename: "{uninstallexe}"
Name: "{autodesktop}\Own Your Underwriting"; Filename: "{app}\OwnYourUnderwriting.exe"; WorkingDir: "{app}"; Tasks: desktopicon

[Run]
Filename: "{app}\OwnYourUnderwriting.exe"; Description: "Open Own Your Underwriting now"; Flags: nowait postinstall skipifsilent
