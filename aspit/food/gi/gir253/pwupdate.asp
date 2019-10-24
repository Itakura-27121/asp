<%@ Language=VBScript %>
<% Option Explicit %><%
'************************************************************************
'*  ファイル名　  : pwupdate.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2010/04/16 Ver 001 版数を001とする  by 田中
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>パスワード更新</title>
<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">
	<script language="javascript">
	<!--
	//ブラウザの戻るボタンを無効化
		history.forward();
		
	-->
	</script>
</HEAD>

<%
Dim agintError
Dim aglngKigyoCd
Dim agNewPasswd
Dim agUserID
Dim agPasswdTbl()
Dim agPasswdCnt

call asMain

sub asMain
'************************************************************************
'*  関数名　　: asMain() 
'*  版数　　　: 001
'*  機能概要　: パスワード更新処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/10/31 Rev 7.10.31 新規作成  by 弥富 
'************************************************************************

agNewPasswd = request("txtPwNew")
aglngKigyoCd = Session("wk_ComCD")
agUserID = Session("LogonID")

	'ﾃﾞｰﾀﾍﾞｰｽ接続
	if not cfConnectDatabase() then 
		exit sub
	end If
	objConn.BeginTrans

call asUpdPw

end sub

sub asUpdPw()
'************************************************************************
'*  関数名　　: asUpdPw() 
'*  版数　　　: 001
'*  機能概要　: パスワード変更処理
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/08/31 Rev 7.8.31 新規作成  by 大庭 
'************************************************************************
Dim xSql
Dim xSysDate
Dim xCnt
Dim xPwNow
Dim kousinFlg

on error resume next

	kousinFlg =0
	xSysDate = cfSetDatetime

'現ﾊﾟｽﾜｰﾄﾞをM_ﾕｰｻﾞより取得
'M_ﾕｰｻﾞ権限よりﾃﾞｰﾀ取得
	xSql = ""
	xSql = "SELECT 企業CD, ﾕｰｻﾞID, ﾊﾟｽﾜｰﾄﾞ期限, ﾊﾟｽﾜｰﾄﾞ期限警告, ﾊﾟｽﾜｰﾄﾞ, 更新日付"
	xSql = xSql & " FROM M_ﾕｰｻﾞ権限"
	xSql = xSql & " WHERE M_ﾕｰｻﾞ権限.企業CD = " & Session("WK_ComCd")
	xSql = xSql & " AND M_ﾕｰｻﾞ権限.ﾕｰｻﾞID = '" &  Session("LogonID") & "'"
	xSql = xSql & " AND M_ﾕｰｻﾞ権限.ﾊﾟｽﾜｰﾄﾞ区分 =1 "
	
	select case  cfMkArraySearchData(xSql,agPasswdCnt,agPasswdTbl,false)
	case SQL_DATA_NONE 'データ無し
		kousinFlg =1
	case SQL_NG		   '異常終了
		call csOutputLogTxt(err.number, "asUpdPw(subwin_pw.asp):" & err.Description & "【SQL】" & xSql, "Error","menu")
		call asDisplayMsg(99)
		exit sub
	end select

	if kousinFlg =1 Then
		'M_ﾕｰｻﾞ権限にデータ無し→データ追加
		xSql = ""
		xSql = "INSERT INTO M_ﾕｰｻﾞ権限 ("
		xSql = xSql & " 企業CD, ﾕｰｻﾞID, 権限区分, ﾊﾟｽﾜｰﾄﾞ区分,ﾊﾟｽﾜｰﾄﾞ, 更新日付) VALUES ( "
		xSql = xSql &   Session("WK_ComCd") & ",'" & Session("LogonID") & "',"
		xSql = xSql & " 0, 1,'" & agNewPasswd & "' , '" & xSysDate & "')"
	else
		'M_ﾕｰｻﾞ権限更新
		xSql = ""
		xSql = "UPDATE M_ﾕｰｻﾞ権限 SET "
		xSql = xSql & " ﾊﾟｽﾜｰﾄﾞ ='" & agNewPasswd & "',"
		xSql = xSql & " 更新日付 ='" & xSysDate & "'"
		xSql = xSql & " WHERE 企業CD = " & Session("WK_ComCd") 
		xSql = xSql & " AND ﾕｰｻﾞID = '" &  trim(Session("LogonID")) & "'"
		xSql = xSql & " AND ﾊﾟｽﾜｰﾄﾞ区分 =1"
	end if
	objConn.execute xSql,xCnt
	if ERR.NUMBER = 0 then
		if xCnt <> 0 then
			call csInsLog(0,xSql,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
	else
		'ｴﾗｰﾛｸﾞ
		call csInsLog(0,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "asUpdPw(subwin_pw.asp):" & err.Description & "【SQL】" & xSql, "Error","menu")
		'データベース接続解除
		call cfCloseDatabase
		call asDisplayMsg(99)
		exit sub
	end if
	
	'ｺﾐｯﾄ
	objConn.CommitTrans	
	'データベース接続解除
	call cfCloseDatabase
	'完了HTML
	call asPreview()

end sub
%>

<%Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/11/14 Rev 7.11.14 新規作成  by 弥富
'************************************************************************
Dim apstrMsg	'ﾒｯｾｰｼﾞ

	select case apintMsgCd
	case 0
		apstrMsg = "パスワードを変更しました"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
	'	case 1
'		apstrMsg = "現パスワードが間違っています。再度変更を行ってください。"
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="ss_menu.css">
</head>
<body bgcolor=PaleGoldenrod >
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="70%" width="100%">
	<tr align="center" height="50%" valign="bottom">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=apstrMsg%></strong></font></center>
		</td>
	</tr>
		<tr align="center">
		<td NOWRAP align="center">
			<input type="button" name="btnClose" value="閉じる" onclick="top.window.close();" style="width:100px;">	
		</td>
	</tr>
	</table>
<form name="frmBack" action=subwin_pw.asp method="post" target="_self">	
	<input type="hidden" name="hidPhase">
</form>	
</body>
	
</html>
<% 
End sub
%>

-->
</script>
