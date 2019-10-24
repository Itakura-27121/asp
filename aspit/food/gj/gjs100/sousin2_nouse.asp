<% 
Option Explicit


''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
' Drive.DriveType から返る定数
''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
Const DriveTypeRemovable = 1
Const DriveTypeFixed = 2
Const DriveTypeNetwork = 3
Const DriveTypeCDROM = 4
Const DriveTypeRAMDisk = 5

''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
' File.Attributes から返る定数
''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
Const FileAttrNormal = 0
Const FileAttrReadOnly = 1
Const FileAttrHidden = 2
Const FileAttrSystem = 4
Const FileAttrVolume = 8
Const FileAttrDirectory = 16
Const FileAttrArchive = 32
Const FileAttrAlias = 64
Const FileAttrCompressed = 128

''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
' ファイルを開くための定数
''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
Const OpenFileForReading = 1
Const OpenFileForWriting = 2
Const OpenFileForAppending = 8


'************************************************************************
'*  ファイル名　  : sousin1.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 送信（Ｗｅｂサーバ）画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/02/26 Ver 001 版数を001とする  by 白石
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	


%>
<!--#INCLUDE FILE="../../common/include.asp"-->


<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="/aspit/food/common/ss_gj.css">
<SCRIPT Language="JavaScript">
<!--
	history.forward();		//ブラウザの戻るボタンを無効化
-->
</SCRIPT>
</head>
<body>
<%
	call main

Function BuildTestDirectory(FSO,apstrDrive,apstrDirectory,apstrFileNm)

   Dim TestFolder
   Dim SubFolders
   Dim SubFolder
   Dim TextStream

	On Error Resume Next
	
	BuildTestDirectory = False

	'指定ドライブの存在チェック
	If Not FSO.DriveExists(apstrDrive) Then
		Response.Write "サーバーに指定ドライブが用意されていません" & Chr(13)
		Response.Write "システム管理者にご連絡下さい。"
		Exit Function
	End If

	IF ERR.NUMBER <> 0 THEN
		print(ERR.DESCRIPTION)
		EXIT FUNCTION
	END IF



	'指定フォルダの存在チェック(存在
	If NOT FSO.FolderExists(apstrDirectory) Then
		FSO.CreateFolder(apstrDirectory)	'指定ディレクトリの作成
	End If

	IF ERR.NUMBER <> 0 THEN
		print(ERR.DESCRIPTION)
		EXIT FUNCTION
	END IF
	
	BuildTestDirectory = True	

End Function

Sub Main
	Dim FSO				'FileSystemObject
	Dim ReadDirectory	'読み込みファイル格納ディレクトリ
	Dim ReadFileNm		'読み込みファイル名
	Dim RowCount		'読み込みファイル行数
	Dim DatCount		'読み込みファイルデータ件数
	Dim TextStream		'読み込みファイル情報
	Dim TextData		'読み込みファイル取得情報
	Dim File			'ファイルオブジェクト

	Dim MoveDrive		'移動先ドライブ名
	Dim MoveDirectory	'移動先ディレクトリ名
	Dim Amari			'剰余
	Dim	UserID			'ユーザーＩＤ
	Dim SiireCD			'仕入コード
	Dim nDate	        '日時[YYYY/MM/DD HH:MM:SS]	
	DIM wMes			'
	Dim TempName		'出力ファイル名(syokuzai + 日時[YYYYMMDDHH24MISS] .dat)	

	

	On Error Resume Next
	
	UserId = Request("UserID")		'ユーザＩＤ 引継情報
	SiireCD = Request("SiireCD")	'仕入ＣＤ   引継情報
	nDate = cfSetDatetime()
	DatCount = 0
	TempName = "syukka" 
	TempName = TempName & left(nDate,4) & Mid(nDate,6,2) & Mid(nDate,9,2) & Mid(nDate,12,2) & Mid(nDate,15,2) & right(nDate,2)
	TempName = TempName & ".dat"

	
	'格納ドライブ名
	MoveDrive = left(Request("outdir"),1)
	'格納ディレクトリ名
	MoveDirectory = Request("outdir")
	'受信ファイル名の取得
	ReadFileNm = Request.Form("FileName") & Request.Form("FileExtention")
	'FileSystemObjectの作成	
	Set FSO = CreateObject("Scripting.FileSystemObject")

	IF ERR.NUMBER <> 0 THEN
		print(ERR.DESCRIPTION)
		call OutLog(UserId,SiireCD,nDate,DatCount,ERR.NUMBER,ERR.DESCRIPTION)
	
		EXIT SUB
	END IF

	'読み込みファイルがあるディレクトリの指定
	ReadDirectory = Server.MapPath(Request("TargetURL")) 
	
	'読み込みファイルの情報取得
	Set File = FSO.GetFile(ReadDirectory & "\" & ReadFileNm)

	IF ERR.NUMBER <> 0 THEN
		print(ReadFileNm)
		call OutLog(UserId,SiireCD,nDate,DatCount,ERR.NUMBER,ERR.DESCRIPTION)
		EXIT SUB
	END IF

	'ファイルOPEN
	Set TextStream = File.OpenAsTextStream(OpenFileForReading)

	IF ERR.NUMBER <> 0 THEN
		print(ERR.DESCRIPTION)
		call OutLog(UserId,SiireCD,nDate,DatCount,ERR.NUMBER,ERR.DESCRIPTION)
		EXIT SUB
	END IF
	
	'行数の初期化
	RowCount = 0
	'最終行まで読み込む
	Do While Not TextStream.AtEndOfStream
		RowCount = RowCount + 1				'行数のカウントアップ
		TextData = TextStream.ReadLine & NewLine	'次の行へ進む
	Loop
	DatCount = RowCount \ 3
	Amari	 = RowCount mod 3
	if Amari <> 0 then
	DatCount = DatCount + 1
	end if 
	
	
	'ファイルCLOSE
	TextStream.Close

	'コピー先フォルダが存在しない時フォルダを作成する
	If Not BuildTestDirectory(FSO,MoveDrive,MoveDirectory,ReadFileNm) Then
		call OutLog(UserId,SiireCD,nDate,DatCount,ERR.NUMBER,ERR.DESCRIPTION)
		Exit Sub
	End If

	'指定フォルダへファイルをMOVE
	FSO.MoveFile ReadDirectory & "\" & ReadFileNm,MoveDirectory & "\" & TempName

	IF ERR.NUMBER <> 0 THEN
		print(ERR.DESCRIPTION)
		call OutLog(UserId,SiireCD,nDate,DatCount,ERR.NUMBER,ERR.DESCRIPTION)
		EXIT SUB
	END IF	
	
   '一時フォルダを削除する
   FSO.DeleteFolder(ReadDirectory)

	IF ERR.NUMBER <> 0 THEN
		print(ERR.DESCRIPTION)
		call OutLog(UserId,SiireCD,nDate,DatCount,ERR.NUMBER,ERR.DESCRIPTION)
		EXIT SUB
	END IF
	wMes = "正常に送信されました。"
	call OutLog(UserId,SiireCD,nDate,DatCount,ERR.NUMBER,wMes)
	print ("正常に送信されました。")
End Sub

SUB Print(x)
%>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center" height="middle">
	<strong><font color="red"><% Response.Write x %></font></strong>
	</td></tr></table>
	</body></html>
<%
END SUB
Function OutLog(pUserId,pSiireCD,pDate,pCount,pErr,pMes)
	Dim apintRecCont
	
	On Error Resume Next
	OutLog = true
	'データベース接続
	Set objConn = CreateObject("ADODB.Connection")
	objConn.Provider = "SQLOLEDB"		
	objConn.ConnectionString = DB_CONNECTSTRING_MSSQL
	objConn.Open 
	Set objRS=server.CreateObject ("ADODB.Recordset")
'	call cfConnectDatabase

'************* 変更 -S- Hayashida **************

	xStr = " INSERT INTO L_ﾃﾞｰﾀ送受信 (" & _
		   " 仕入先CD" & _
		   ",ﾕｰｻﾞID" & _
		   ",処理区分" & _
		   ",処理時間" & _
		   ",処理ｽﾃｰﾀｽ" & _
		   ",処理MSG" & _
		   ",ﾚｺｰﾄﾞ件数" & _
		   ") VALUES (" & _
		   "" & pSiireCD & _
		   ",'" & pUserId & "'" & _
		   ",2" & _
		   ",'" & pDate & "'" & _
		   "," & pErr & _
		   ",'" & pMes & "'" & _
		   "," & pCount & ")"

'	xStr = "select 仕入先CD,ﾕｰｻﾞID,処理区分,処理時間,処理ｽﾃｰﾀｽ,処理MSG,ﾚｺｰﾄﾞ件数 from L_ﾃﾞｰﾀ送受信 "
'	objRS.Open xStr,objConn,3,3

'	objRS.AddNew 
'	objRS("仕入先CD") = pSiireCD
'	objRS("ﾕｰｻﾞID") = pUserId
'	objRS("処理区分") = 2
'	objRS("処理時間") = pDate
'	objRS("処理ｽﾃｰﾀｽ") = pErr
'	objRS("処理MSG") = pMes
'	objRS("ﾚｺｰﾄﾞ件数") = pCount
'	objRS.Update

	objConn.execute xStr,apintRecCont

	If ERR.NUMBER = 0 Then
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	Else
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	End If

'************* 変更 -E- Hayashida **************

	'データベース接続解除
	call cfCloseDatabase
END Function
%>

