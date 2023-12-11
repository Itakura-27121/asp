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
'*                : Rev 16.10.13 No.16_044 SFTPでのデータ連携 by 力久
'*                : Rev 21.10.20 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No6 by 吉村
'*                : Rev 22.7.22 V2A9-344 ASPIT管理画面のEdge・Chromeブラウザ対応・No27 by 川上
'*                : Rev.23.12.4  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 松本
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
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
<body>
<br>
<%
	'セッションチェック
	if cfSessionChk then 	
		'DB接続
		if (cfConnectDatabase()) then
			call Main()
			'DB切断
			call cfCloseDatabase
		end if
	end if
%>
</body>
</html>

<%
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
	DIM FileNm			'ダウンロード対象ファイル名
	DIM SyoriNo			'処理Ｎｏ
	DIM DlFileNm		'ダウンロードファイル名
	Dim WshNetwork		'ネットワークドライブオブジェクト
	Dim xTimeFlg		'ネットワークドライブ作成成功フラグ
	Dim xTime			'時間カウント変数
	Dim xCnt			'トライ回数カウント変数
	Dim xSec			'ネットワークドライブ接続トライ間隔(秒)
	Dim xTryCnt			'ネットワークドライブ接続トライ回数
	Dim agstrDriveName
	Dim xSql
	Dim agstrCreateDate
	
	Dim aglngRecCnt		'更新件数

    Dim xServerPathDrive 'サーバーパスのドライブ
    Dim xDrivePass       'ﾄﾞﾗｲﾌﾞﾊﾟｽ(MNT_ﾌｧｲﾙ出力先管理)

    Dim xFileFormat     'ファイル形式

	
	On Error Resume Next
	
	'ネットワークドライブの作成
	Set FSO = CreateObject("Scripting.FileSystemObject")
	Set WshNetwork = CreateObject("WScript.Network")
	xTimeFlg = false
	xCnt = 0
	xTime = Now	
	xSec = 10
	xTryCnt = 3
	'読み込みファイルがあるディレクトリの指定

	ReadDirectory = Request("TargetDir")
    xDrivePass = Request("DrivePass")
    xFileFormat = Request("fileFormat")

    'ドライブ取得
    xServerPathDrive = Left(Trim(ReadDirectory), 2)

	do
		err.clear
		if cdate(xTime) =< cdate(now) then
			xTime = dateadd("s",xSec,Now)			'xSec秒おきにトライ
			If GetUnusedDrive(LOAD_DRIVE, agstrDriveName) = True Then
				'共有ドライブ作成
				WshNetwork.MapNetworkDrive agstrDriveName,xDrivePass,,LOAD_USER,LOAD_PASSWORD
				if err=0 then
				'作成成功
					xTimeFlg = true
				end if
				err.clear
				xTimeFlg = true
			else
				if cint(xCnt) = cint(xTryCnt) then		'計xTryCnt回しても駄目な時はエラー
					Set FSO = Nothing
					Set WshNetwork = Nothing
					call asNullHTML_SvDir(1)	
					exit Sub
				end if
				xCnt = xCnt + 1
			end if
		end if
	loop while xTimeFlg = false
	agstrCreateDate = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	
	xSql = "INSERT INTO WN_ﾈｯﾄﾜｰｸﾄﾞﾗｲﾌﾞ管理 ("
	xSql = xSql & " SESSIONID,作成日時,ﾄﾞﾗｲﾌﾞ,ｻｰﾊﾞｰ名,接続日時,ﾕｰｻﾞID,ProgramID) VALUES ("
	xSql = xSql & "'" & Session.SessionID & "','" & agstrCreateDate & "'"
	xSql = xSql & ",'" & left(agstrDriveName,1) & "','" & WshNetwork.ComputerName & "','" & agstrCreateDate & "'"
	xSql = xSql & ",'" & Session("LogonID") & "','gjs090_2')"
	objConn.execute xSql
	'Response.write err.Description
	
	UserId = Session("LogonID")		'ユーザＩＤ 引継情報
	SiireCD = Session("wk_ComCD")	'仕入ＣＤ   引継情報
	nDate = cfSetDatetime()
	DatCount = 0

	select case Request("hidFileNo")
	case 0
		FileNm = "jyutyu1." & xFileFormat
		SyoriNo = 10
	case 1
		FileNm = "jyutyu1." & xFileFormat
		SyoriNo = 11
	case 2
		FileNm = "jyutyu2." & xFileFormat
		SyoriNo = 12
	case 3
		FileNm = "jyutyu3." & xFileFormat
		SyoriNo = 13
	case 4
		FileNm = "jyutyu4." & xFileFormat
		SyoriNo = 14
	end select
	
	ReadDirectory=replace(ReadDirectory,xServerPathDrive,agstrDriveName)
'response.write ReadDirectory	
	'最新受注データを指定した際は、世代変更
	if Request("hidFileNo") = 0 then
		'ファイル４を削除
		FSO.deleteFile ReadDirectory & "jyutyu4." & xFileFormat
		'ファイル３をファイル４へ複写
		FSO.copyFile ReadDirectory & "jyutyu3." & xFileFormat,ReadDirectory & "jyutyu4." & xFileFormat 
		'ファイル３を削除
		FSO.deleteFile ReadDirectory & "jyutyu3." & xFileFormat
		'ファイル２をファイル３へ複写
		FSO.copyFile ReadDirectory & "jyutyu2." & xFileFormat,ReadDirectory & "jyutyu3." & xFileFormat 
		'ファイル２を削除
		FSO.deleteFile ReadDirectory & "jyutyu2." & xFileFormat
		'ファイル１をファイル２へ複写
		FSO.copyFile ReadDirectory & "jyutyu1." & xFileFormat,ReadDirectory & "jyutyu2." & xFileFormat 
		'ファイル１を削除
		FSO.deleteFile ReadDirectory & "jyutyu1." & xFileFormat
		'ファイル０をファイル１へ複写
		FSO.copyFile ReadDirectory & "jyutyu." & xFileFormat,ReadDirectory & "jyutyu1." & xFileFormat 
		ERR.NUMBER = 0
		ERR.DESCRIPTION = ""
		'ファイル０を削除
		FSO.deleteFile ReadDirectory & "jyutyu." & xFileFormat
		IF ERR.NUMBER <> 0 THEN
			print(ERR.DESCRIPTION)
			call OutLog(UserId,SiireCD,nDate,DatCount,ERR.NUMBER,ERR.DESCRIPTION,SyoriNo)
			'共有ドライブを削除
			WshNetwork.RemoveNetworkDrive agstrDriveName,True,True
			Set WshNetwork = Nothing
			xSql = "UPDATE WN_ﾈｯﾄﾜｰｸﾄﾞﾗｲﾌﾞ管理 SET"
			xSql = xSql & " 切断日時='" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "'"
			xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
			xSql = xSql & " AND 作成日時='" & agstrCreateDate & "'"
			objConn.execute xSql
			EXIT SUB
		END IF
	END IF
	'読み込みファイルの情報取得
	Set File = FSO.GetFile(ReadDirectory & FileNm)

	IF ERR.NUMBER <> 0 THEN
		print(ERR.DESCRIPTION)
		call OutLog(UserId,SiireCD,nDate,DatCount,ERR.NUMBER,ERR.DESCRIPTION,SyoriNo)
		'共有ドライブを削除
		WshNetwork.RemoveNetworkDrive agstrDriveName,True,True
		Set WshNetwork = Nothing
		xSql = "UPDATE WN_ﾈｯﾄﾜｰｸﾄﾞﾗｲﾌﾞ管理 SET"
		xSql = xSql & " 切断日時='" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "'"
		xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
		xSql = xSql & " AND 作成日時='" & agstrCreateDate & "'"
		objConn.execute xSql
		EXIT SUB
	END IF
	'ファイルOPEN
	Set TextStream = File.OpenAsTextStream(OpenFileForReading)

	IF ERR.NUMBER <> 0 THEN
		print(ERR.DESCRIPTION)
		call OutLog(UserId,SiireCD,nDate,DatCount,ERR.NUMBER,ERR.DESCRIPTION,SyoriNo)
		'共有ドライブを削除
		WshNetwork.RemoveNetworkDrive agstrDriveName,True,True
		Set WshNetwork = Nothing
		xSql = "UPDATE WN_ﾈｯﾄﾜｰｸﾄﾞﾗｲﾌﾞ管理 SET"
		xSql = xSql & " 切断日時='" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "'"
		xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
		xSql = xSql & " AND 作成日時='" & agstrCreateDate & "'"
		objConn.execute xSql
		EXIT SUB
	END IF
	'行数の初期化
	RowCount = 0
	'最終行まで読み込む
	Do While Not TextStream.AtEndOfStream
		RowCount = RowCount + 1				'行数のカウントアップ
		TextData = TextStream.ReadLine 		'次の行へ進む
	Loop
	'ファイルCLOSE
	TextStream.Close

	DatCount = RowCount \ 3
	Amari	 = RowCount mod 3
	if Amari <> 0 then
		DatCount = DatCount + 1
	end if 
	wMes = "正常に送信されました"
	call OutLog(UserId,SiireCD,nDate,DatCount,ERR.NUMBER,wMes,SyoriNo)
	'ここよりダウンロード処理
	'ダウンロードファイル名の設定 （現在は、jyutyuに固定）
	DlFileNm = "jyutyu." & xFileFormat
    Response.Expires = 0
    Response.Buffer = TRUE
    Response.Clear
	Response.AddHeader "Content-disposition", "attachment; filename=" & DlFileNm
	Response.AddHeader "Content-Type", "text/http; charset=iso-8859-1"
	Response.ContentType = "application/x-download"
	'ファイルOPEN
	Set TextStream = File.OpenAsTextStream(OpenFileForReading)

	IF ERR.NUMBER <> 0 THEN
		print(ERR.DESCRIPTION)
		call OutLog(UserId,SiireCD,nDate,DatCount,ERR.NUMBER,ERR.DESCRIPTION,SyoriNo)
		'共有ドライブを削除
		WshNetwork.RemoveNetworkDrive agstrDriveName,True,True
		Set WshNetwork = Nothing
		xSql = "UPDATE WN_ﾈｯﾄﾜｰｸﾄﾞﾗｲﾌﾞ管理 SET"
		xSql = xSql & " 切断日時='" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "'"
		xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
		xSql = xSql & " AND 作成日時='" & agstrCreateDate & "'"
		objConn.execute xSql
		EXIT SUB
	END IF

	'ファイルの全内容を読み込む
	TextData = TextStream.ReadAll 
	Response.Write TextData
	
	'ファイルCLOSE
	TextStream.Close
	
	set FSO = Nothing
	set File = Nothing
	set TextStream = Nothing
	'共有ドライブを削除
	WshNetwork.RemoveNetworkDrive agstrDriveName,True,True
	Set WshNetwork = Nothing
	xSql = "UPDATE WN_ﾈｯﾄﾜｰｸﾄﾞﾗｲﾌﾞ管理 SET"
	xSql = xSql & " 切断日時='" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "'"
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時='" & agstrCreateDate & "'"
	objConn.execute xSql
	
	Response.End

End Sub

SUB Print(x)
%>
	<center>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center"><td NOWRAP align="center">
	<center><font color="red"><strong><% Response.Write x %></strong></font>
	<p>
	</center>
<%
END SUB
Function OutLog(pUserId,pSiireCD,pDate,pCount,pErr,pMes,pSyoriNo)
Dim aglngRecCnt

	On Error Resume Next
	OutLog = true

'************* 変更 -S- Hayashida **************

'	xStr = "select 仕入先CD,ﾕｰｻﾞID,処理区分,処理時間,処理ｽﾃｰﾀｽ,処理MSG,ﾚｺｰﾄﾞ件数 from L_ﾃﾞｰﾀ送受信 "
'	objRS.Open xStr,objConn,3,3

'	objRS.AddNew 
'	objRS("仕入先CD") = pSiireCD
'	objRS("ﾕｰｻﾞID") = pUserId
'	objRS("処理区分") = pSyoriNo
'	objRS("処理時間") = pDate
'	objRS("処理ｽﾃｰﾀｽ") = pErr
'	objRS("処理MSG") = pMes
'	objRS("ﾚｺｰﾄﾞ件数") = pCount
'	objRS.Update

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
		   "," & pSyoriNo & _
		   ",'" & pDate & "'" & _
		   "," & pErr & _
		   ",'" & pMes & "'" & _
		   "," & pCount & ")"

			objConn.execute xStr,aglngRecCnt

			If ERR.NUMBER = 0 Then
				'ｴﾗｰﾛｸﾞ
				Call csInsLog(0,xStr,aglngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			Else
				'ｴﾗｰﾛｸﾞ
				Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			End If

END Function
%>
<SCRIPT Language="JavaScript">
<!--
	history.forward();		//ブラウザの戻るボタンを無効化
-->
</SCRIPT>
<%
Sub asNullHTML_SvDir(apstrMsg)
'************************************************************************
'*  関数名　　: asNullHTML_SvDir
'*  版数　　　: 001
'*  機能概要　: サーバ格納先フォルダ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/01 Ver 001 版数を001とする  by 白石
'************************************************************************

	'HTML作成
	%>
	<script language="JavaScript">
	<!--
	function SvDir_NONE_HTML()
	{
		parent.location.href="errdisp.asp?apstrMsg=<%=apstrMsg%>"
	}
	-->
	</script>
	<body onload="SvDir_NONE_HTML();">
	</body>
	</html>
	<%
end sub
%>

<%
Function GetUnusedDrive(xChoseDrive,xResultDrive)
'************************************************************************
'*  関数名　　: Function GetUnusedDrive() 
'*  版数　　　: 001
'*  機能概要　: 空きドライブを取得
'*  引数　　　: xChoseDrive 初回検索時指定ドライブ("X:")
'*  　　　　　: xResultDrive 検索結果ドライブ("X:")
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　: xChoseDriveは空文字でも可
'*  更新履歴　:
'************************************************************************
Dim FS               'FileSystemObject
Dim i
Dim xDrive(20)

    GetUnusedDrive = False
    xResultDrive = ""
    Set FS = CreateObject("Scripting.FileSystemObject")
    
    If xChoseDrive <> "" And Len(xChoseDrive) = 2 Then
    '指定ドライブを検索
        If Not FS.DriveExists(xChoseDrive) Then
            xResultDrive = xChoseDrive
            Set FS = Nothing
            GetUnusedDrive = True
            Exit Function
        End If
    End If
    
    xDrive(0) = "O:"
    xDrive(1) = "P:"
    xDrive(2) = "Q:"
    xDrive(3) = "R:"
    xDrive(4) = "S:"
    xDrive(5) = "T:"
    xDrive(6) = "U:"
    xDrive(7) = "V:"
    xDrive(8) = "W:"
    xDrive(9) = "X:"
    xDrive(10) = "Y:"
    xDrive(11) = "Z:"
    xDrive(12) = "F:"
    xDrive(13) = "G:"
    xDrive(14) = "H:"
    xDrive(15) = "I:"
    xDrive(16) = "J:"
    xDrive(17) = "K:"
    xDrive(18) = "L:"
    xDrive(19) = "M:"
    xDrive(20) = "N:"

    For i = 0 To UBound(xDrive, 1)
        If Not FS.DriveExists(xDrive(i)) Then
            xResultDrive = xDrive(i)
            Set FS = Nothing
            GetUnusedDrive = True
            err.clear
            Exit Function
        End If
    Next
    Set FS = Nothing
End Function
%>