<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : kakunin.asp
'*  版数　　　　　: 001
'*  機能概要　　　: M_店舗ﾒﾆｭｰ部門のデータ更新を確認
'*  備考　　　　　:
'*  更新履歴　　　: 2004/07/28 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>

<%

Dim apstrButtonNm		'フォームボタン名(value)
Dim aglngKigyoCd		'企業CD(FCザー)
Dim apintPhase
Dim apstrMsg
	
	'メイン
	call Main
	
Sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	aglngKigyoCd = Request("selKigyoCd")	'企業CD(FCザー)
	
	Select case Request("hidPhase")
	case 7
	'削除
		apstrMsg="以下の内容を削除しますか？"
		apintPhase=1
		apstrButtonNm = "削除"
	case 8
	'新規登録
		'データチェック
		if not afTourokuChk then exit sub
		apstrMsg="以下の内容を登録しますか？"
		apintPhase=3
		apstrButtonNm = "登録"
	case 9
	'更新
		'データチェック
		if not afKoushinChk then exit sub
		apstrMsg="以下の内容で更新しますか？"
		apintPhase=1
		apstrButtonNm = "更新"
	End select

	call asEditHTML

End sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML
'*  版数　　　: 001
'*  機能概要　: 確認画面のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/07/28 Ver 001 版数を001とする  by 山村
'************************************************************************

'HTML作成
%>
<body>

	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
			<p><center><font color="red"><%=apstrMsg%></font></center>
			<input type="hidden" name="hidPhase" value="<%=apintPhase%>">
		<table align="center" border="1" cellpadding="2" cellSpacing="1" width="380px" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr height="25px">
				<td width="110px" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">企業名称(R)</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = Request("selKigyoNm") %>
					<input type="hidden" name="selKigyoCd" value="<%= Request("selKigyoCd") %>">
					<input type="hidden" name="selKigyoNm" value="<% = Request("selKigyoNm") %>"></td></tr>
			<tr height="25px">
				<td bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">店舗コード</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = Request("selTenpoCd") %>
					<input type="hidden" name="selTenpoCd" value="<% = Request("selTenpoCd") %>"></td></tr>
			<tr height="25px">
				<td bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">店舗名称</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = Request("hidTenpoNm") %>
					<input type="hidden" name="hidTenpoNm" value="<% = Request("hidTenpoNm") %>"></td></tr>
			<tr height="25px">
				<td bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">ﾒﾆｭｰ部門ｺｰﾄﾞ</font></td>
				<td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = Request("txtBumonCd") %>
					<input type="hidden" name="txtBumonCd" value="<% = Request("txtBumonCd") %>"></td></tr>
			<tr height="25px">
				<td bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">ﾒﾆｭｰ部門名称</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = Request("hidBumonNm") %>
					<input type="hidden" name="hidBumonNm" value="<% = Request("hidBumonNm") %>"></td></tr>
			<tr height="25px">
				<td bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = Request("hidGroupNm") %>
					<input type="hidden" name="selGroupCd" value="<% = Request("selGroupCd") %>"></td></tr>
		</table>
		<p>
		<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px"><tr>
			<td NOWRAP align="center">
				<input type="button" value="<% = apstrButtonNm %>" style="HEIGHT: 25px; WIDTH: 110px"
				 onclick="frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;frmKoushin.submit();" id="button1" name="btnKakunin"></td>
			<td NOWRAP align="center">
				<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="button2" name="subReturn"></td></tr>
		</table>
		
		</form></td></tr>
	</table>
	
</body>
</html>

<%
End sub
%>

<%
function afTourokuChk()
'************************************************************************
'*  関数名　　: afTourokuChk
'*  版数　　　: 001
'*  機能概要　: データ登録時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2004/07/28 Ver 001 版数を001とする  by 山村
'************************************************************************

on error resume next

	afTourokuChk = false
	
	if cfConnectDatabase=false then
		call asErrorHTML
		exit function
	end if
	
	'データ重複チェック
	xStr ="SELECT ﾒﾆｭｰ部門CD FROM M_店舗ﾒﾆｭｰ部門" 
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd 
	xStr = xStr & " AND 店舗CD = " & Request("selTenpoCd") 
	xStr = xStr & " AND ﾒﾆｭｰ部門CD = " & Request("txtBumonCd")
	objRS.Open xStr,objConn

	if err<>0 then
		call asErrorHTML
		call cfCloseDatabase
		exit function
	end if

	if objRS.EOF=false then
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
					<center><font color="red"><strong>ﾒﾆｭｰ部門ｺｰﾄﾞ「<% = Request("txtBumonCd") %>」はすでに登録済みです</strong></font>
			<p>
				<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="frmMeisai">
					<input type="hidden" name="hidPhase" value="3">
					<input type="hidden" name="selKigyoCd" value="<% = Request("selKigyoCd") %>">
					<input type="hidden" name="selTenpoCd" value="<% = Request("selTenpoCd") %>">
					<input type="hidden" name="txtBumonCd" value="<% = Request("txtBumonCd") %>">
					<input type="hidden" name="hidBumonNm" value="<% = Request("hidBumonNm") %>">
					<input type="hidden" name="selGroupCd" value="<% = Request("selGroupCd") %>">
					<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1">
				</form>
				</center>
			</td></tr></table>
		</body>
		</html>
		<%
		'データベース接続解除
		call cfCloseDatabase
		exit function
	end if
	'データベース接続解除
	call cfCloseDatabase

	afTourokuChk = true
	
end function
%>

<%
function afKoushinChk()
'************************************************************************
'*  関数名　　: afKoushinChk
'*  版数　　　: 001
'*  機能概要　: データ更新時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2004/07/28 Ver 001 版数を001とする  by 山村
'************************************************************************

on error resume next

	afKoushinChk = false
	
	if cfConnectDatabase=false then
		call asErrorHTML
		exit function
	end if
	
	'データ削除チェック
	xStr ="SELECT ﾒﾆｭｰ部門CD FROM M_店舗ﾒﾆｭｰ部門" 
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd 
	xStr = xStr & " AND 店舗CD = " & Request("selTenpoCd")
	xStr = xStr & " AND ﾒﾆｭｰ部門CD = " & Request("txtBumonCd")
	objRS.Open xStr,objConn

	if err<>0 then
		call asErrorHTML
		'データベース接続解除
		call cfCloseDatabase
		exit function
	end if

	if objRS.EOF then
%>
	<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center"><td NOWRAP align="center">
		<center><font color="red"><strong>ﾒﾆｭｰ部門ｺｰﾄﾞ「<% = Request("txtBumonCd") %>」は、ユーザにより<br>
		すでにデータが削除されてます</strong></font>
		</center>
		</td></tr></table>
	</body>
	</html>
<%
		'データベース接続解除
		call cfCloseDatabase
		exit function
	end if
	
	'データベース接続解除
	call cfCloseDatabase
	
	afKoushinChk = true
	
end function
%>


<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/07/28 Ver 001 版数を001とする  by 山村
'************************************************************************

'HTML作成
%>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center"><td NOWRAP align="center">
	<center>
	<strong><font color="red">データベースエラー<br>(管理者に問い合わせてください)</font></strong>
	</center>
	</td></tr></table>
</body>
</html>
<%
end sub
%>