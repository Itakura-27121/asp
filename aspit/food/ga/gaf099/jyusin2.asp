<% 
Option Explicit
'************************************************************************
'*  ファイル名　  : sousin1.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 送信（Ｗｅｂサーバ）画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/08/10 Ver 1.0.0 版数を001とする  by 志藤
'*  　　　　　　　: 2004/12/02 Ver 4.12.2 システム管理者はDL世代管理しない  by toho大森
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	

%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<%
Dim WshNetwork
Dim agstrDriveName
Dim agstrCreateDate

	'セッションチェック
	if cfSessionChk then 	
		'DB接続
		if (cfConnectDatabase()) then
			call Main()
			'DB切断
			call cfCloseDatabase
		end if
	end if

Sub Main
	Dim ReadDirectory	'読み込みファイル格納ディレクトリ
	DIM FileNm			'ダウンロード対象ファイル名
	dim objBASP
	dim Buffer
	Dim FSO				'FileSystemObject
	Dim WshNetwork		'ネットワークドライブオブジェクト
	Dim xTimeFlg		'ネットワークドライブ作成成功フラグ
	Dim xTime			'時間カウント変数
	Dim xCnt			'トライ回数カウント変数
	Dim xSec			'ネットワークドライブ接続トライ間隔(秒)
	Dim xTryCnt			'ネットワークドライブ接続トライ回数
	Dim xSql
	
	On Error Resume Next
	
	'読み込みファイルがあるディレクトリの指定
	ReadDirectory = Request("TargetDir")
	
	select case cint(Request("hidFileNo"))
	case 0
		FileNm = "Master.cab"
	case 1
		FileNm = "Aspit.cab"
	case 2
		FileNm = "Master_bak.cab"
	case 3
		FileNm = "Aspit_bak.cab"
	end select

	'ネットワークドライブの作成
	xTimeFlg = false
	xCnt = 0
	xTime = Now	
	xSec = 10
	xTryCnt = 3
	do
		err.clear
		if cdate(xTime) =< cdate(now) then
			xTime = dateadd("s",xSec,Now)			'xSec秒おきにトライ
			If GetUnusedDrive(LOAD_DRIVE, agstrDriveName) = True Then
				'共有ドライブ作成
				Set WshNetwork = CreateObject("WScript.Network")
				WshNetwork.MapNetworkDrive agstrDriveName,LOAD_NETWORKPATH,,LOAD_USER,LOAD_PASSWORD
				if err=0 then
				'作成成功
					xTimeFlg = true
				end if
			else
				if cint(xCnt) = cint(xTryCnt) then		'計xTryCnt回しても駄目な時はエラー
					call asErrorHTML(3)	
					exit Sub
				end if
				xCnt = xCnt + 1
			end if
		end if
	loop while xTimeFlg = false

	ReadDirectory=replace(ReadDirectory,"m:",agstrDriveName)
	agstrCreateDate = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	
	xSql = "INSERT INTO WN_ﾈｯﾄﾜｰｸﾄﾞﾗｲﾌﾞ管理 ("
	xSql = xSql & " SESSIONID,作成日時,ﾄﾞﾗｲﾌﾞ,ｻｰﾊﾞｰ名,接続日時,ﾕｰｻﾞID,ProgramID) VALUES ("
	xSql = xSql & "'" & Session.SessionID & "','" & agstrCreateDate & "'"
	xSql = xSql & ",'" & left(agstrDriveName,1) & "','" & WshNetwork.ComputerName & "','" & agstrCreateDate & "'"
	xSql = xSql & ",'" & Session("LogonID") & "','gaf090_2')"
	objConn.execute xSql
	
	Set objBASP = Server.CreateObject("BASP21")
	Buffer = objBASP.BinaryRead(ReadDirectory & FileNm)
	
	Response.Buffer = TRUE
	Response.Clear
	If InStr(Request.ServerVariables("HTTP_USER_AGENT"), " MSIE 5.5;") > 0 Then
	'IE 5.5 の場合の回避策
		Response.ContentType = "application/octet-stream-dummy"
	Else
	'その他のブラウザ
		Response.ContentType = "application/octet-stream"
	End If
	Response.AddHeader "content-disposition", "inline;filename="& FileNm
	'Response.Addheader "content-transfer-encoding" , "base64"
	Response.BinaryWrite Buffer

	Set objBASP = Nothing
	Response.Flush 
	IF ERR.NUMBER <> 0 THEN
		WshNetwork.RemoveNetworkDrive agstrDriveName,True,True
		Set WshNetwork = Nothing
		xSql = "UPDATE WN_ﾈｯﾄﾜｰｸﾄﾞﾗｲﾌﾞ管理 SET"
		xSql = xSql & " 切断日時='" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "'"
		xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
		xSql = xSql & " AND 作成日時='" & agstrCreateDate & "'"
		objConn.execute xSql
		call ErrMsg
		EXIT SUB
	END IF
	
	'システム管理者の場合、世代管理しない
	if Session("ComType") <> 1 then
		'最新をダウンロードしたときのみファイルの世代管理
		Set FSO = CreateObject("Scripting.FileSystemObject")
		if FileNm = "Master.cab" then
			FSO.deleteFile ReadDirectory & "Master_bak.cab"
			FSO.copyFile ReadDirectory & "Master.cab",ReadDirectory & "Master_bak.cab" 
			FSO.deleteFile ReadDirectory & "Master.cab"
			err.clear
		end if
		if FileNm = "Aspit.cab" then
			FSO.deleteFile ReadDirectory & "Aspit_bak.cab"
			FSO.copyFile ReadDirectory & "Aspit.cab",ReadDirectory & "Aspit_bak.cab" 
			FSO.deleteFile ReadDirectory & "Aspit.cab"
			err.clear
		end if
		Set FSO = Nothing
	end if
	
	'共有ドライブを削除
	WshNetwork.RemoveNetworkDrive agstrDriveName,True,True
	Set WshNetwork = Nothing
	xSql = "UPDATE WN_ﾈｯﾄﾜｰｸﾄﾞﾗｲﾌﾞ管理 SET"
	xSql = xSql & " 切断日時='" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "'"
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時='" & agstrCreateDate & "'"
	objConn.execute xSql


End Sub

SUB ErrMsg()
%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
	<SCRIPT Language="JavaScript">
	<!--
		history.forward();		//ブラウザの戻るボタンを無効化
	-->
	</SCRIPT></head>
	<body>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
	<td nowrap align="center">
	<center>
	<font color="red"><strong>ダウンロード処理でエラーが起こりました</strong></font>
	</center>
	</td></tr></table>
	</body></html>
<%
END SUB
%>

<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/25 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = apintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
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