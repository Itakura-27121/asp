<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : meisai_title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2005/06/17 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//更新データチェック
function afChkKakunin()
{
	//ﾀｲﾄﾙ名ブランクチェック
	<% csIsBlank "document.frmKakunin.hidTitle","ﾀｲﾄﾙ略称" %>
	//SQLチェック
	<% csChkSQL "document.frmKakunin.hidTitle1" %>
	<% csChkSQL "document.frmKakunin.hidTitle2" %>	
	//ﾀｲﾄﾙ名文字数チェック
	<% csChkLength "document.frmKakunin.hidTitle",30 %>	
	//ﾀｲﾄﾙ名文字数チェック
	<% csChkLength "document.frmKakunin.hidTitle1",60 %>	
	//ﾀｲﾄﾙ名文字数チェック
	<% csChkLength "document.frmKakunin.hidTitle2",60 %>	
	return true;
}
//新規登録＆複写登録データチェック
function afChkShinki()
{
	//ﾀｲﾄﾙCDブランクチェック
	<% csIsBlank "document.frmKakunin.hidTitleCd","ﾀｲﾄﾙｺｰﾄﾞ" %>
	//ﾀｲﾄﾙCDを全角から半角へ変換
	<% csToHankaku "document.frmKakunin.hidTitleCd" %>
	//ﾀｲﾄﾙCD数値チェック
	<% csIsCode "document.frmKakunin.hidTitleCd" %>
	//ブランクチェック,
	if (afChkKakunin()==false){return false};
	return true;
}
//-->
</script>
<%

Dim aglngTitleCd		'ﾀｲﾄﾙCD
Dim agstrTitleNm		'ﾀｲﾄﾙ略称
Dim agstrTitleNm1		'ﾀｲﾄﾙ1
Dim agstrTitleNm2		'ﾀｲﾄﾙ2
Dim agstrData()			'結果データ
Dim agintPhase			'ﾌｪｰｽﾞ
Dim aglngKigyoCd		'企業コード

	
	'メイン
	call asMain
	'データベース接続解除
	call cfCloseDatabase

	
sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub

	'データベース接続
	call cfConnectDatabase
	
	aglngKigyoCd = Session("wk_ComCD")		'企業CD
	'ﾌｨｰﾙﾄﾞ設定
	aglngTitleCd = Request("hidTitleCd")	'ﾀｲﾄﾙCD
	agstrTitleNm = Request("hidTitle")		'ﾀｲﾄﾙ略称
	agstrTitleNm1 = Request("hidTitle1")	'ﾀｲﾄﾙ名1
	agstrTitleNm2 = Request("hidTitle2")	'ﾀｲﾄﾙ名2
	
	'ﾌｪｰｽﾞ設定
	agintPhase = Request("hidPhase")
	
	select Case agintPhase
	Case 0
	'明細表示
		if Not(afGetMeisai) then exit sub
		call asMeisaiHTML()
	Case 1
	'更新キャンセル時表示
		call asMeisaiHTML
	Case 2,3,4
	'新規登録
		call asNewHTML
	Case 7
	'データ削除終了
		call asDelHTML
	Case 8
	'データ登録終了
		call asTourokuHTML
	Case 9
	'データ更新終了
		if Not(afGetMeisai) then exit sub
		call asKoushinHTML
	End select
End sub
%>



<%
function afGetMeisai()
'************************************************************************
'*  関数名　　: afGetMeisai() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/09 Ver 001 版数を001とする  by 山村
'*          　: 2007/06/15 Ver 7.6.14 エラーログ出力追加  by 飯塚
'************************************************************************
Dim xSql
Dim xCnt

	afGetMeisai=false
	
	xSql = "SELECT ﾀｲﾄﾙ略称,ﾀｲﾄﾙ1,ﾀｲﾄﾙ2 FROM M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ"
	xSql = xSql & " WHERE 企業CD=" & aglngKigyoCd
	xSql = xSql & " AND ﾀｲﾄﾙCD=" & aglngTitleCd
	
	select case cfMkArraySearchData(xSql,xCnt,agstrData,false)
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetMeisai(meisai_title.asp):" & err.Description & "【SQL】" & xSql, "Error","gmr270")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(1)
		exit function
	case SQL_SUCCESS
	end select
	
	afGetMeisai=true
	
end function
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/06/17 Ver 001 版数を001とする  by 山村
'************************************************************************

	if cint(agintPhase)=0 then
		agstrTitleNm = agstrData(0,0)	'ﾀｲﾄﾙ略称
		agstrTitleNm1 = agstrData(1,0)	'ﾀｲﾄﾙ名1
		agstrTitleNm2 = agstrData(2,0)	'ﾀｲﾄﾙ名2
	end if
%>
<body OnLoad="frmKakunin.hidTitle.focus();">

	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center">
		<form action="kakunin_title.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase">
			<table width="500px" ALIGN="center" border="1" cellspacing="1" cellpadding="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr height="23px">
				<td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾀｲﾄﾙｺｰﾄﾞ</font></td>
				<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<%=aglngTitleCd%>
					<input name="hidTitleCd" type="hidden" value="<%=aglngTitleCd%>"></td></tr> 
<%	call asCommonHTML()	%>
			</table>
			<p>
			<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
			<tr>
				<td>
					<input type="button" value="更新" name="btnUpd" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;
							 if (afChkKakunin()){frmKakunin.hidPhase.value=9;frmKakunin.submit();}" id="button1" name="button1"></td>
				<td>
					<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></td>
				<td>
					<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=7; frmKakunin.submit();" id="button2" name="button2"></td>
				<td align="center">
					<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.action='meisai_title.asp';frmKakunin.hidPhase.value=4;frmKakunin.submit();" id="button2" name="btnCopyAdd"></td>
			</table>
			</form></td></tr>
	</table>
</body>
</html>

<%
end sub
%>

<%
Sub asNewHTML()
'************************************************************************
'*  関数名　　: asNewHTML() 
'*  版数　　　: 001
'*  機能概要　: 新規・複写登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/06/17 Ver 001 版数を001とする  by 山村
'************************************************************************
'HTML作成
%>
<body OnLoad="frmKakunin.hidTitleCd.focus();">

	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center">
		<form action="kakunin_title.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase">
			<table width="500px" ALIGN="center" border="1" cellspacing="1" cellpadding="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr height="23px">
				<td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾀｲﾄﾙｺｰﾄﾞ</font></td>
				<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
					<input name="hidTitleCd" style="text-align:right" style="HEIGHT: 22px; WIDTH: 50px" maxlength="4" value="<%=aglngTitleCd%>">
					<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr> 
<%	call asCommonHTML()	%>
			</table>
			<p>
			<table align="center" border="0" cellpadding="0" cellspacing="2" width="340px">
			  <td nowrap align="center">
				<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px"  id="button1" name="btnTouroku"
				 onclick="frmKakunin.hidPhase.value=8;if (afChkShinki()){frmKakunin.submit();}"></td>
			  <td nowrap align="center"><input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resInput"></td>
			</table>
			</form></td></tr>
		</table>		
</body>
</html>

<%
End sub
%>

<%
Sub asCommonHTML()
'************************************************************************
'*  関数名　　: asCommonHTML() 
'*  版数　　　: 001
'*  機能概要　: 新規・複写登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/06/17 Ver 001 版数を001とする  by 山村
'************************************************************************
'HTML作成
%>
			<tr height="23px">
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾀｲﾄﾙ略称</font></td>
				<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
					<input name="hidTitle" style="HEIGHT: 22px; WIDTH: 260px" value="<%=agstrTitleNm%>" maxlength="30">
					<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>                                         
			<tr height="23px">
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾀｲﾄﾙ1</font></td>
				<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
					<input name="hidTitle1" style="HEIGHT: 22px; WIDTH:410px" value="<%=agstrTitleNm1%>" maxlength="60"></td></tr>                                         
			<tr height="23px">
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾀｲﾄﾙ2</font></td>
				<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
					<input name="hidTitle2" style="HEIGHT: 22px; WIDTH:410px" value="<%=agstrTitleNm2%>" maxlength="60"></td></tr>                                         
<%
End sub
%>

<%
Sub asKoushinHTML()
'************************************************************************
'*  関数名　　: Sub asKoushinHTML() 
'*  版数　　　: 001
'*  機能概要　: データ更新時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/06/17 Ver 001 版数を001とする  by 山村
'*          　: 2007/06/15 Ver 7.6.14 エラーログ出力追加  by 飯塚
'************************************************************************
Dim xSql

	xSql = "UPDATE M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ SET "
	xSql = xSql & " ﾀｲﾄﾙ略称 = '" & agstrTitleNm & "'"
	xSql = xSql & ",ﾀｲﾄﾙ1 = '" & agstrTitleNm1 & "'"
	xSql = xSql & ",ﾀｲﾄﾙ2 = '" & agstrTitleNm2 & "'"
	xSql = xSql & ",ﾕｰｻﾞID = '" & Session("LogonID")  & "'"
	xSql = xSql & ",更新日付 = '" & cfSetDatetime()  & "'"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql & " AND ﾀｲﾄﾙCD = " & aglngTitleCd 

	On Error Resume Next
	objConn.execute xSql

	'HTML作成
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		Call csOutputLogTxt(err.number, "asKoushinHTML(meisai_title.asp):" & err.Description & "【SQL】" & xSql, "Error","gmr270")
		CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
	else
		CALL csInsLog(1,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(6)
	end if
	
End sub
%>



<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: データ削除時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/06/17 Ver 001 版数を001とする  by 山村
'*          　: 2007/06/15 Ver 7.6.14 エラーログ出力追加  by 飯塚
'************************************************************************
Dim xSql

On error resume next

	xSql = " DELETE FROM M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql & "   AND ﾀｲﾄﾙCD = " & aglngTitleCd 
	
	On Error Resume Next
	objConn.execute xSql
	
	if err<>0 then
		Call csOutputLogTxt(err.number, "asDelHTML(meisai_title.asp):" & err.Description & "【SQL】" & xSql, "Error","gmr270")
		CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(99)
	else
		CALL csInsLog(1,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(5)
	end if

End sub
%>

<%
Sub asTourokuHTML()
'************************************************************************
'*  関数名　　: Sub asTourokuHTML() 
'*  版数　　　: 001
'*  機能概要　: データ登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/06/17 Ver 001 版数を001とする  by 山村
'*          　: 2007/06/15 Ver 7.6.14 エラーログ出力追加  by 飯塚
'************************************************************************
Dim xSql
Dim xCnt
Dim xTemp()

on error resume next

	xSql = "SELECT ﾀｲﾄﾙ略称,ﾀｲﾄﾙ1,ﾀｲﾄﾙ2 FROM M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ"
	xSql = xSql & " WHERE 企業CD=" & aglngKigyoCd
	xSql = xSql & " AND ﾀｲﾄﾙCD=" & aglngTitleCd
	
	select case cfMkArraySearchData(xSql,xCnt,xTemp,false)
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "asTourokuHTML(meisai_title.asp):" & err.Description & "【SQL】" & xSql, "Error","gmr270")
		call asDisplayMsg(99)
		exit sub
	case SQL_SUCCESS
	'検索データ無し
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
		<center><font color="red"><strong>ﾀｲﾄﾙｺｰﾄﾞ「<% = aglngTitleCd %>」は登録済みです</strong></font>
		<p>
	<form action="meisai_title.asp" method="post" target="fraMeisai" id=form1 name=form1>
		<input type="hidden" name="hidPhase" value="3">
		<input type="hidden" name="hidTitleCd" value="<% = aglngTitleCd %>">
		<input type="hidden" name="hidTitle" value="<% = agstrTitleNm %>">
		<input type="hidden" name="hidTitle1" value="<% = agstrTitleNm1 %>">
		<input type="hidden" name="hidTitle2" value="<% = agstrTitleNm2 %>">
		<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></form></center></td></tr>
	</table>
</body>
</html>
<%
		exit sub
	case else
	end select

	xSql = " INSERT INTO M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ ("
	xSql = xSql & "企業CD,ﾀｲﾄﾙCD,ﾀｲﾄﾙ略称,ﾀｲﾄﾙ1,ﾀｲﾄﾙ2,ﾕｰｻﾞID,更新日付"
	xSql = xSql & ") VALUES ("
	xSql = xSql & aglngKigyoCd 
	xSql = xSql & "," & aglngTitleCd 
	xSql = xSql & ",'" & agstrTitleNm & "'"
	xSql = xSql & ",'" & agstrTitleNm1 & "'"
	xSql = xSql & ",'" & agstrTitleNm2 & "'"
	xSql = xSql & ",'" & Session("LogonID") & "'"
	xSql = xSql & ",'" & cfSetDateTime() & "')"

	objConn.execute xSql

	'HTML作成
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		Call csOutputLogTxt(err.number, "asTourokuHTML(meisai_title.asp):" & err.Description & "【SQL】" & xSql, "Error","gmr270")
		CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
	else
		CALL csInsLog(1,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(4)
	end if
	
End sub
%>


<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/06/17 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "タイトルコード「" & aglngTitleCd & "」は、ユーザにより<BR>すでにデータが削除されています"
	case 4
		apstrMsg = "登録が終了しました"
	case 5
		apstrMsg = "削除が終了しました"
	case 6
		apstrMsg = "更新が終了しました"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>
	
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=apstrMsg%></strong></font>
			</center></td></tr>
	</table>
</body>
	
</html>

<% 
End sub
%>




