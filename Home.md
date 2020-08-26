26.08.2020 release on Github

//  v.1.17 24.08.2020 GETICOINDEX() instead of BT_DirectoryInfo()
//  v.1.16 23.08.2020 BT_DirectoryInfo() without Thread.
//  v.1.15 17.08.2020 XLSX -> Export -> DBF
//  v.1.14 15.08.2020 Inactive Windows Transparancy / Setup / new FIELD
//  v.1.13 13.08.2020 FMREGDB.PRG 3th. Parameter wrong (  CURDIR() )
//  v.1.12 05.08.2020 HbFTP : Error new Site or when connect from Detail
//  v.1.11 01.08.2020 ADO write XLSx with INSERT INTO Excel Date
//
//  v.1.10 31.07.2020 ADO write XLSx with RecordSet
//  v.1.09 27.07.2020 HbFTP : AppFolder() -> cPath+"Sites.DBF"
//  v.1.08 25.07.2020 DBF Browse : Append / Delete -> Statusbar
//                    Thumbs full Screen
//  v.1.07 10.07.2020 include HbFTP (incl 64 Bit)
//  v.1.06 07.07.2020 cleanup HB_FUNC for 64 Bit
//  v.1.05 01.07.2020 FreeImage -> Thumbs -> Pop-Up Menu -> rotate
//
//  v.1.04 20.06.2020 try using FreeImage.DLL without Import LIB
//  v.1.03 10.06.2020 fix WatchDirLeft() / WatchDirRight() empty Path
//  v.1.02 03.06.2020 HbFilter more validation
//  v.1.01 02.06.2020 HbFilter
//
//  v.1.00 29.05.2020 INIT PROC before MAIN
//  v.0.99 27.05.2020 Export : DBF, XLSx, SDF
//  v.0.98 26.05.2020 PickList()
//  v.0.97 24.05.2020 working DirWatch ... FILE_NOTIFY_CHANGE_FILE_NAME -> FILE_NOTIFY_CHANGE_NAME
//  v.0.96 21.05.2020 Problem with (many) DirWatch and TAB > 1 - aWatchThread
//  v.0.95 17.05.2020 search in ZIP
//  v.0.94 15.05.2020 NetConnect()
//  v.0.93 10.05.2020 without FreeImage.DLL
//  v.0.92 08.05.2020 Thumbs using FREE_Save() 2 x faster than BT function
//  v.0.91 07.05.2020 Thumbs using FreeImage.DLL
//  v.0.90 06.05.2020 Thumbs using MouseWheel
//  v.0.89 04.05.2020 try FreeImage.DLL
//
//  v.0.88 25.04.2020 fixed Thumbs STRZERO(n,3) -> STRZERO(n,5), sort Name
//  v.0.87 21.04.2020 ALT-F5 ZIP ( COMPRESS )
//  v.0.86 18.04.2020 VK_MULTIPLY : reverse selection
//  v.0.85 17.04.2020 ALT-F7 search in File
//  v.0.84 15.04.2020 Splash Intro
//  v.0.83 16.04.2020 DirWatch ( wapi_WaitForSingleObject )
//
//  v.0.82 14.04.2020 COPYHERE() or MOVEHERE() limited to Device only
//  v.0.81 14.04.2020 Progressbar (in Titlebar) while loading Thumbs
//  v.0.80 13.04.2020 Thumbs-Select-Grid
//  v.0.79 12.04.2020 Thumbs-Progressbar-Thread
//  v.0.78 11.04.2020 Phone2.PRG, THUMBS.PRG
//
//  v.0.77 29.03.2020 IPHONE GetDevicePath()
//  v.0.76 27.03.2020 Slideshow() , SetLV_View()
//  v.0.75 25.03.2020 ON MOUSEMOVE / ON MOUSEDRAG on wrong Parent
//  v.0.74 22.03.2020 BT_DirectoryInfo() with Thread. Add MenuItem : Attribut
//  v.0.73 21.03.2020 BT_DirectoryInfo() working
//  v.0.72 21.03.2020 ALT-F7 TextBox Path + Mask
//  v.0.71 20.03.2020 ALT-F7 "normal" recursiv
//  v.0.70 17.03.2020 FindAndCloseProcress(), ChangeFAttr()
//  v.0.69 17.03.2020 OSK.EXE
//  v.0.68 13.03.2020 run with Parameter
//  v.0.67 11.03.2020 RunByExtsion() with *.LNK
//            multi Tab OK ?
//  v.0.66 01.03.2020 ItemMark ala HMG
//
//  v.0.65 29.02.2020
//  v.0.64 28.02.2020 more Icons
//  v.0.63 28.02.2020 Grid with Image
//  v.0.62 28.02.2020 Codepage
//  v.0.61 26.02.2020 Close Tab 2 of 3 and add TAB 3 OK
//  v.0.60 26.02.2020 HBINPUT.PRG
//  v.0.59 25.02.2020 Fx-Key using Stack, F9 History (aBack_* Array)
//  v.0.58 25.02.2020 BROWSE -> GRID
//  v.0.57 24.02.2020 OEM Problem ... Byte 30 nicht 850 ?
//  v.0.56 24.02.2020 multi Browser F6 / F7 / F9 und F1 Info
//  v.0.55 23.02.2020 multi Browser WITHOUT Thread
//  v.0.54 23.02.2020 Sumatra PDF ohne SET_COMPILE_HMG_UNICODE
//  v.0.53 22.02.2020 Sumatra PDF
//  v.0.52 22.02.2020 multi Browser with Thread und Macro
//  v.0.51 22.02.2020 all transfer frim MAIN to FMGrid.PRG
//  v.0.50 21.02.2020 SP_xFont()
//  v.0.49 20.02.2020 "DELETE" right side fixed
//  v.0.48 20.02.2020 Context Menu add sort, tree
//  v.0.47 20.02.2020 CMDBox working
//  v.0.46 20.02.2020 FMSETUP : COLRESIZE
//  v.0.45 19.02.2020 PathInfo, CMDBox, GridGotFocus, RootUpDirPath()
//  v.0.44 19.02.2020 BUG aStart "unmark"
//  v.0.43 19.02.2020 hbmk.hbm : -w3 -es2
//  v.0.42a
//  v.0.42 18.02.2020 Release
//  v.0.41 17.02.2020 Verbs SHOW_FILEPROPERTIES()
//  v.0.40 15.02.2020 FMREGDB.PRG
//  v.0.39 15.02.2020 DoReSizeMain() auf 214 mit Grid_XX Name
//  v.0.38 14.02.2020 Tab-Grid-Control.Release
//  v.0.37 13.02.2020 Context Menu mit "MY_BMP" Resourcen !
//  v.0.36 12.02.2020 ErrorSys ADD o:Args / UpDirPath() und RootUpDirPath()
//  v.0.35 11.02.2020 Setup Fehler Color1 ( war ein Array )
//  v.0.34 11.02.2020 Everyhing
//  v.0.33 10.02.2020 USB_Detect() funktioniert
//  v.0.32 03.02.2020 SET INDEX TO &cIndex ADDITIVE
//   search DoGridKey1/2
//  v.0.31 02.02.2020 Scope
//  v.0.30 02.02.2020 Index SEEK
//  v.0.29 02.02.2020 Viewer TXT, RTF, Image
//  v.0.28 02.02.2020 SP_Color aktiv
//  v.0.27 01.02.2020 FMSETUP.PRG mot GetColor() "Dialog"
//
//  v.0.26 31.01.2020 FMCOLOR.PRG / SP_Color Function aber noch nicht aktive
//  v.0.25 31.01.2020 DBF Browse EditDetail()
//  v.0.24 30.01.2020 Re-Size with "ChangeFontSize" / LISTVIEW_SETCOLUMNWIDTH()
//  v.0.23 30.01.2020 always VIRTUAL
//  v.0.22 30.01.2020 CRTL-U change left / right GRID
//   F3-F4 BROWSE
//   FMSETUP / SP_ Function
//  v.0.21 29.01.2020 FMTOOL.PRG : F2 Sysfolder , F12 MSC / CPL Folder
//  v.0.20 28.01.2020 AUSWAHL()
//  v.0.19 28.01.2020 CheckOtherSide()
//  v.0.18 28.01.2020 CompareDir()
//  v.0.17 27.01.2020 multi TAB with Problem TAB > 1
//  v.0.14 26.01.2020 Use_Virtual
//  v.0.13 26.01.2020 TAB multi l„uft ... aber > 1 x TAB ...
//  v.0.11 25.01.2020 Header-Sort; AddTab ...
//  v.0.10 23.01.2020 Alpha 1 Release F5 F7 F8 - DragDrop
