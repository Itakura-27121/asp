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
'*  機能概要　　　: M_売上レジ管理のデータ更新を確認
'*  備考　　　　　:
'*  更新履歴　　　: 2001/07/11 Ver 001 版数を001とする  by 山村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</SCRIPT>

<%
	Dim agstrButtonNm		'フォームボタン名(value)
	'ﾌｨｰﾙﾄﾞ用変数
	Dim agintTenpoCd		'店舗CD
	Dim agintRejiCd			'ﾚｼﾞCD
	Dim agstrTenpoNm		'店舗名称
	Dim agstrRejiNm			'ﾚｼﾞ名称
	Dim agintKindCd			'ﾚｼﾞ種類CD
	Dim agstrKindNm			'ﾚｼﾞ種類名称
	Dim agintOrderKbn		'ｵｰﾀﾞﾘﾝｸﾞ区分
	Dim agstrOrderNm		'ｵｰﾀﾞﾘﾝｸﾞ区分名称
	Dim agstrRejiPath		'ﾚｼﾞﾊﾟｽ
	Dim agstrSvPath			'ｻｰﾊﾞｰﾊﾟｽ
	
	Dim aglngKigyoCd		'企業CD
	
	'メイン
	call Main
	
Sub Main()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	aglngKigyoCd = Session("wk_ComCD")		'企業コード

	'ﾌｨｰﾙﾄﾞ用変数
	agintTenpoCd = Request("selTenpoCd")	'店舗CD
	agintRejiCd = Request("txtRejiCd")		'ﾚｼﾞCD
	agstrTenpoNm = Request("hidTenpoNm")	'店舗名称
	agstrRejiNm = Request("hidRejiNm")		'ﾚｼﾞ名称
	agintKindCd = Request("selKindCd")		'ﾚｼﾞ種類CD
	agstrKindNm = Request("hidKindNm")		'ﾚｼﾞ種類名称
	agintOrderKbn = Request("selOrdKbn")	'ｵｰﾀﾞﾘﾝｸﾞ区分
	agstrOrderNm = Request("hidOrdKbnNm")	'ｵｰﾀﾞﾘﾝｸﾞ区分
	agstrRejiPath = Request("txtRejiPath")	'ﾚｼﾞﾊﾟｽ
	agstrSvPath = Request("txtSvPath")		'ｻｰﾊﾞｰﾊﾟｽ
	
	Select case Request("hidPhase")
	case 7
	'削除
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
					<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
					<p><center><font color="red">以下の内容を削除しますか？</font></center>
					<input type="hidden" name="hidPhase" value="1">
		<%
		agstrButtonNm = "削除"
	case 8
	'新規登録
		'データチェック
		if not afTourokuChk then exit sub
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center"><td NOWRAP align="center">
				<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<p><center><font color="red">以下の内容を登録しますか？</font></center>
				<input type="hidden" name="hidPhase" value="3">
		<%
		agstrButtonNm = "登録"
	case 9
	'更新
		'データチェック
		if not afKoushinChk then exit sub
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center"><td NOWRAP align="center">
				<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<p><center><font color="red">以下の内容で更新しますか？</font></center>
				<input type="hidden" name="hidPhase" value="1">
		<%
		agstrButtonNm = "更新"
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
'*  更新履歴　: 2001/07/11 Ver 001 版数を001とする  by 山村
'************************************************************************

	Dim agblnResultFlg      '検索結果フラグ

	'HTML作成
%>
	<table align="center" border="1" cellpadding="0" cellSpacing="0" width="500px" HEIGHT="26px" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td width="135px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗コード</font></td>
			<td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = agintTenpoCd %>
				<input type="hidden" name="selTenpoCd" value="<% = agintTenpoCd %>"></td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗名称</font></td>
			<td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = agstrTenpoNm %>
				<input type="hidden" name="hidTenpoNm" value="<% = agstrTenpoNm %>"></td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">レジコード</font></td>
			<td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = agintRejiCd %>
				<input type="hidden" name="txtRejiCd" value="<% = agintRejiCd %>"></td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">レジ名称</font></td>
			<td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = agstrRejiNm %>
				<input type="hidden" name="hidRejiNm" value="<% = agstrRejiNm %>"></td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">レジ種類</font></td>
			<td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = agstrKindNm %>
			<input type="hidden" name="selKindCd" value="<% = agintKindCd %>"></td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">オーダリング区分</font></td>
			<td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = agstrOrderNm %>
			<input type="hidden" name="selOrdKbn" value="<% = agintOrderKbn %>"></td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">レジパス</font></td>
			<td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = agstrRejiPath %>
			<input type="hidden" name="txtRejiPath" value="<% = agstrRejiPath %>"></td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">売上データサーバーパス</font></td>
			<td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = agstrSvPath %>
			<input type="hidden" name="txtSvPath" value="<% = agstrSvPath %>"></td></tr>
	</table>
	<p>
	<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px">
		<td NOWRAP align="center">
			<input type="button" value="<% = agstrButtonNm %>" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;frmKoushin.submit();" id="button1" name="btnKakunin"></td>
		<td NOWRAP align="center">
			<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="button2" name="subReturn"></td>
	</table>
	</form>
	</td></tr></table>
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
'*  更新履歴　: 2001/07/11 Ver 001 版数を001とする  by 山村
'************************************************************************

on error resume next

	afTourokuChk = true
	
	if cfConnectDatabase=false then
		call asErrorHTML
		exit function
	end if
	
	'データ重複チェック
	xStr ="SELECT ﾚｼﾞCD FROM M_売上ﾚｼﾞ管理" 
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & agintTenpoCd  & " AND ﾚｼﾞCD = " & agintRejiCd
	objRS.Open xStr,objConn

	if err<>0 then
		call asErrorHTML
		exit function
	end if

	if objRS.EOF=false then
		afTourokuChk = false
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
					<center><font color="red"><strong>レジｺｰﾄﾞ「<% = agintRejiCd %>」はすでに登録済みです</strong></font>
			<p>
				<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="frmMeisai">
					<input type="hidden" name="hidPhase" value="3">
					<input type="hidden" name="selTenpoCd" value="<% = agintTenpoCd %>">
					<input type="hidden" name="txtRejiCd" value="<% = agintRejiCd %>">
					<input type="hidden" name="hidRejiNm" value="<% = agstrRejiNm %>">
					<input type="hidden" name="selKindCd" value="<% = agintKindCd %>">
					<input type="hidden" name="selOrdKbn" value="<% = agintOrderKbn %>">
					<input type="hidden" name="txtRejiPath" value="<% = agstrRejiPath %>">
					<input type="hidden" name="txtSvPath" value="<% = agstrSvPath %>">
					<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1">
				</form>
				</center>
			</td></tr></table>
		</body>
		</html>
		<%
	end if
	'データベース接続解除
	call cfCloseDatabase
	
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
'*  更新履歴　: 2001/07/11 Ver 001 版数を001とする  by 山村
'************************************************************************

on error resume next

	afKoushinChk = true
	
	if cfConnectDatabase=false then
		call asErrorHTML
		exit function
	end if
	
	'データ削除チェック
	xStr ="SELECT ﾚｼﾞCD FROM M_売上ﾚｼﾞ管理" 
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & agintTenpoCd & " AND ﾚｼﾞCD = " & agintRejiCd
	objRS.Open xStr,objConn

	if err<>0 then
		call asErrorHTML
		exit function
	end if

	if objRS.EOF then
		afKoushinChk = false
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center"><td NOWRAP align="center">
		<center><font color="red"><strong>レジコード「<% = agintRejiCd %>」は、ユーザにより<br>
		すでにデータが削除されてます</strong></font>
		</center>
		</td></tr></table>
		</body>
		</html>
		<%
	end if
	'データベース接続解除
	call cfCloseDatabase
	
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
'*  更新履歴　: 2001/07/11 Ver 001 版数を001とする  by 山村
'************************************************************************

	'HTML作成
	%>
	<body>
		<center>
		<strong><font color="red">データベースエラー<br>(管理者に問い合わせてください)</font></strong>
		</CENTER>
	</body>
	</html>
	<%
end sub
%>