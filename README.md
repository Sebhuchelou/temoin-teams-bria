# Temoin Teams et Bria

Windows companion for a nice!nano USB status indicator. Version 8.0.13 handles Teams and Bria calls, strips the out-of-office suffix from combined Teams presence, and copies the executable to the Windows Desktop when launched from the root of the VOYANT drive.

Build on Windows with the .NET Framework compiler using `./build.ps1`. The executable is generated as `dist/Voyant.exe`.

## Privacy and removal

The app reads Teams presence logs locally and queries the Bria API through CounterPath's endpoint to obtain call state. It sends status commands to the USB button over serial. The optional Windows startup shortcut can be removed with the in-app startup toggle. To remove the app, quit it, disable its optional startup shortcut and delete the Desktop copy.

MIT license. This repository contains the Windows companion sources only.
