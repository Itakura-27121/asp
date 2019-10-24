<%@ Language=VBScript %><% Option Explicit %>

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
'*  機能概要　　　: 仕入先配送パターンのデータ更新を確認
'*  備考　　　　　:
'*  更新履歴　	 : 2005/07/04 Ver 001 版数を001とする  by 安倍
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
//-->
</script>
<%
	Dim agstrButtonname		'フォームボタン名(value)
	Dim agintPhase

	'メイン
	call asMain
	
Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	Select case Request("hidPhase")
	case 7
	'削除
		agstrButtonname = "削除"
		agintPhase=1
		call asEdithtml
	case 8
	'登録
		'データチェック
		if not afTourokuChk then exit sub
		agstrButtonname = "登録"
		agintPhase=3
		call asEdithtml
	case 9
	'更新
		'データチェック
		if not afKoushinChk then exit sub
		agstrButtonname = "更新"
		agintPhase=1
		call asEdithtml
	End select
End sub
%>

<%
Sub asEdithtml()
'************************************************************************
'*  関数名　　: Sub asEdithtml() 
'*  版数　　　: 001
'*  機能概要　: データ確認時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/07/06 Ver 001 版数を001とする  by 安倍
'************************************************************************

	'HTML作成
	%>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
		<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
		<p><center><font color="red">以下の内容を<%=agstrButtonname%>しますか？</font></center>
			<input type="hidden" name="hidPhase" value="<%=agintPhase%>">
			
			<table WIDTH="500px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<!-- 企業名称表示ラベル -->
			<tr height="26px">
			    <td width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">企業名</font>
				</td>
			    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = Request("hidKigyouNm") %>
					<input type="hidden" name="hidKigyouNm" value="<% = Request("hidKigyouNm") %>">
					<input type="hidden" name="hidKigyouCd" value="<% = Request("hidKigyouCd") %>">
				</td>
			</tr>
			</tr>
			<tr height="26px">
			    <td width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">コード</font></td>
			    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = Request("hidDeliverCd") %>
					<input type="hidden" name="hidDeliverCd" value="<% = Request("hidDeliverCd") %>"></td></tr>
			<tr height="26px">
			    <td width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">配送ﾊﾟﾀｰﾝ名称</font></td>
			    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = Request("hidDeliverNm") %>
					<input type="hidden" name="hidDeliverNm" value="<% = Request("hidDeliverNm") %>"></td></tr>
			</table>
			<p>
			<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
			<tr><td align="center">
				<input type="button" value="<% = agstrButtonname %>" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;frmKoushin.submit();" id="button1" name="button1"></td>
				<td align="center">
					<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="button2" name="button2"></td>
			</table></form></td></tr>
	</table>
</body>
</html>
<%
End sub
%>

<%
function afTourokuChk()
'************************************************************************
'*  関数名　　: Sub afTourokuChk() 
'*  版数　　　: 001
'*  機能概要　: データ登録時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2005/07/05 Ver 001 版数を001とする  by 安倍
'************************************************************************
Dim xSql
Dim xCnt
Dim xTemp()

	afTourokuChk = true

	xSql = "SELECT 配送ﾊﾟﾀｰﾝ名称 FROM M_仕入先配送ﾊﾟﾀｰﾝ "
	xSql = xSql & " WHERE 企業CD = " & Request("hidKigyouCd")
	xSql = xSql & " AND 仕入先CD = " & Session("Wk_ComCD")
	xSql = xSql & " AND 配送ﾊﾟﾀｰﾝCD = " & Request("hidDeliverCd")
	
	select case cfMkArraySearchData(xSql,xCnt,xTemp,true)
	case SQL_DATA_NONE
		'エラー
	case else
%>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
		<center><font color="red"><strong>コード「<% = Request("hidDeliverCd") %>」は登録済みです</strong></font>
		<p>
	<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="form1">
		<input type="hidden" name="hidPhase" value="3">
		<input type="hidden" name="hidDeliverCd" value="<% = Request("hidDeliverCd")  %>">
		<input type="hidden" name="hidDeliverNm" value="<% = Request("hidDeliverNm")  %>">
		<input type="hidden" name="hidKigyouCd" value="<% = Request("hidKigyouCd") %>">
		<input type="hidden" name="hidKigyouNm" value="<% = Request("hidKigyouNm") %>">
		<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></form></center></td></tr>
	</table>
</body>
</html>
<%
		afTourokuChk = false

	end select

end function
%>

<%
function afKoushinChk()
'************************************************************************
'*  関数名　　: Sub afKoushinChk() 
'*  版数　　　: 001
'*  機能概要　: データ更新時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2005/07/05 Ver 001 版数を001とする  by 安倍
'************************************************************************
Dim xSql
Dim xCnt
Dim xTmep()

	afKoushinChk=true
	
	xSql = "SELECT 配送ﾊﾟﾀｰﾝ名称 FROM M_仕入先配送ﾊﾟﾀｰﾝ "
	xSql = xSql & " WHERE 企業CD = " & Request("hidKigyouCd")
	xSql = xSql & " AND 仕入先CD = " & Session("Wk_ComCD")
	xSql = xSql & " AND 配送ﾊﾟﾀｰﾝCD = " & Request("hidDeliverCd")
	
	select case cfMkArraySearchData(xSql,xCnt,xTmep,true)
	case SQL_SUCCESS
	case else
		afKoushinChk = false
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center>
					<font color="red"><strong>コード「<% = Request("hidDeliverCd") %>」は、ユーザにより<br>
				すでにデータが削除されています</strong></font>	</center></td></tr>
			</table>
			</body>
		</html>
		<%
	end select
	
end function
%>

