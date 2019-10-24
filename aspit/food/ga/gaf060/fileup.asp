<%@ Language=VBScript %>
<% Option Explicit %>
<% Response.Buffer = True 
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : upload.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ﾌｧｲﾙのｱｯﾌﾟﾛｰﾄﾞ(ﾕﾆｼｽCOM使用版)
'*  備考　　　　　: common/upload.aspより移植
'*  更新履歴　　　: 2006/04/13 Rev 6.4.13 新規作成(移植) by 山村
'************************************************************************
Dim apstrErrMsg
Dim apcurError
Dim strFileNm

	'セッションチェック
	if cfSessionChk then 	
		'データベース接続
		if (cfConnectDatabase) then
			call Main
			'データベース接続解除
			call cfCloseDatabase
		end if
	end if

Sub Main()
'************************************************************************
'*  ファイル名　  : Main
'*  版数　　　　　: 001
'*  機能概要　　　: ﾒｲﾝ処理
'*  備考　　　　　: 
'*  更新履歴　　　: 2006/04/13 Rev 6.4.13 新規作成(移植) by 山村
'************************************************************************
Dim xMsg
Dim xOnload

on error resume next
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
<script language="JavaScript">
<!--
	history.forward();		//ブラウザの戻るボタンを無効化
//-->
</SCRIPT>
</head>
<%
	'ファイルのアップロード
	if afUpload then
		Call csSetCookie
		xOnload="csSetCookie('', '" & format(Now,"yyyymmdd") & format(now,"hhnnss") & "');"
		xMsg="正常に送信されました<br><br>注)&nbsp;売上･勤怠データの反映にはサーバーの混雑状況により多少時間がかかる場合があります<br>帳票等でデータが反映されていない場合はしばらくしてから再度確認してください"
	else
		xOnload=""
		xMsg="送信に失敗しました"
	end if
%>
<body onload="<%=xOnload%>">

	<table border="0" cellspacing="0" cellpadding="0" align="center" width="100%" height="100%">
	<tr height="40px">
		<td nowrap width="175px" valign="top">
		<!--タイトル画像-->
		<img SRC="images/gaf060_u.gif" WIDTH="200" HEIGHT="40"></td></tr>
	<tr><td align="center" valign="center">
		<font color="red"><strong><%=xMsg%></strong></font></td></tr>
	</table>
	
</body>
</html>
<%
End sub
%>


<%
function afUpload()
'************************************************************************
'*  関数名　　: function afUpload()
'*  版数　　　: 001
'*  機能概要　: ファイルのアップロード(ユニシスCOM使用版)(gaf060専用)
'*  引数　　　: 無し
'*  戻り値　　: True:成功  False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/07/31 Ver 001 版数を001とする  by 志藤
'*  更新履歴　: 2006/04/14 Ver 002 upload.aspより抜き出し  by 山村
'*  更新履歴　: 2010/01/14 Ver 10.1.14 BASPに変更 by M.Iiduka
'************************************************************************
Dim objNTFile
Dim strFile
Dim strTemp
Dim objfs
Dim afFolderNm
Dim strFromPath1
Dim strToPath1
Dim xPath
Dim afcopyFlg
Dim wshShell		'オブジェクト
Dim apstrCommand	'VBに渡す引数 企業CD(8),店舗CD(4)
Dim afFileDateNm
Dim xSql
Dim xTemp
Dim xExeFlg
Dim bary
Dim rc

	afUpload = false
	
	on error resume next
	
	afFolderNm = cfSetDatetime()
	afFileDateNm = left(afFolderNm,4) & Mid(afFolderNm,6,2) & Mid(afFolderNm,9,2) & Mid(afFolderNm,12,2) & Mid(afFolderNm,15,2) & right(afFolderNm,2)

	apstrCommand = RIGHT("00000000" & cstr(session("wk_comcd")),8)  
	apstrCommand = apstrCommand & RIGHT("0000" & cstr(session("wk_brccd")),4) & afFileDateNm & Session("ComType") & ASPIT_TYPE

	if err <> 0 then
		exit function
	end if

	
	xSql = "SELECT 企業CD FROM Z_随時更新対象企業 WHERE 企業CD = " & ccur(Session("wk_ComCd"))
	Select case cfGetSearchData(xSql,xTemp,false)
	case SQL_SUCCESS
		'GAP070の実行
		xExeFlg=true
	case else
		xExeFlg=false
	end select

	'****************
	' ﾌｧｲﾙのｱｯﾌﾟﾛｰﾄﾞ
	'****************	

	Set objfs = Server.CreateObject("Scripting.FileSystemObject")

	if xExeFlg=true then
		apstrCommand=Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\aplocal" & apstrCommand
	else
		apstrCommand=Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\local" & apstrCommand
	end if
	
    if objfs.FolderExists(apstrCommand) = false Then
        objfs.CreateFolder(apstrCommand)
    end if
    
	bary=Request.BinaryRead(Request.TotalBytes)
	Set objNTFile = Server.CreateObject("BASP21")
	strFile=objNTFile.FormFileName(bary,"uploadFile1")
    
	afcopyFlg=false
	
	If strFile <> "" Then
		strTemp = Mid(strFile, InstrRev(strFile, "\"))
		If strTemp = strFile Then
			strFile = strTemp
		Else
			strFile = Mid(strFile, InstrRev(strFile, "\") + 1)
		End If
		if err <> 0 then
			afcopyFlg = false
		else
			rc =objNTFile.FormSaveAs(bary,"uploadFile1", apstrCommand & "\" & strFile)
			afcopyFlg = true
		end if 
	end if  
	
	if afcopyFlg=true then
		strFromPath1=apstrCommand & "\" & strFile
		strToPath1=apstrCommand & "\" & "LocalMaster" & afFileDateNm & ".cab"
	    objfs.CopyFile strFromPath1,strToPath1
		' ﾌｧｲﾙの削除
		objfs.DeleteFile strFromPath1
	end if
	
	set objNTFile = nothing
	set objfs = nothing

	if xExeFlg=true then
		Set wshShell = Server.CreateObject("WScript.Shell")
	
		'動作環境判断用		2002/01/07	miyagi
		wshShell.Run SERVER_EXEPATH & "GAP070.exe " & apstrCommand  
		
		Set wshShell=Nothing
	end if
	
	apcurError=err
	apstrErrMsg=Replace(err.Description,"'","")
	
	call OutLog(afFileDateNm)
	
		
	if err <> 0 then
		exit function
	end if

	afUpload = true

end function
%>


<%
Function OutLog(FilePath)
'************************************************************************
'*  関数名　　: Function OutLog() 
'*  版数　　　: 001
'*  機能概要　: L_ﾃﾞｰﾀ送受信にログを排出
'*  引数　　　: FilePath:対象ファイルのパス
'*  戻り値　　: True:成功  False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/06/28 Ver 001 版数を001とする  by 志藤
'*  更新履歴　: 2006/04/14 Ver 002 upload.aspより抜き出し  by 山村
'************************************************************************
Dim xStr

On error resume next

	OutLog = false

	xStr = " INSERT INTO L_ﾃﾞｰﾀ送受信 (" & _
		   " 仕入先CD" & _
		   ",ﾕｰｻﾞID" & _
		   ",処理区分" & _
		   ",処理時間" & _
		   ",処理ｽﾃｰﾀｽ" & _
		   ",処理MSG" & _
		   ",ﾚｺｰﾄﾞ件数" & _
		   ") VALUES (" & _
		   "" & Session("WK_ComCD") & _
		   ",'" & Session("LogonID") & "'" & _
		   ",9" & _
		   ",'" & cfSetDatetime() & "'" & _
		   "," & apcurError & _
		   ",'" & apstrErrMsg & "'" & _
		   ",0)"

	objConn.execute xStr
	
	if err <> 0 then
		exit function
	end if
	
	OutLog = true
	
end Function
%>

