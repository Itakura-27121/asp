<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : kensaku.asp
'*  版数            : 001
'*  機能概要        : 検索画面を表示
'*  備考            :
'*  更新履歴        : 2006/08/30 Ver 6.8.30 新規作成  by T.Yoshimura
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
<link rel="StyleSheet" type="text/css" href="<% = GO_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<%
call csSetCookie
call csGetCookie

Const TABLE_WIDTH = "420px"
	
	call asMain()
	
Sub asMain
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/08/30 Ver 6.8.30 新規作成  by T.Yoshimura
'************************************************************************
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	call asMakeHTML
	
End Sub


Sub asMakeHTML
'************************************************************************
'*  関数名      : Sub asMakeHTML()
'*  版数        : 001
'*  機能概要    : HTML作成処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/08/30 Ver 6.8.30 新規作成  by T.Yoshimura
'************************************************************************
Dim apSystemDate	' システム日時"YYYY/MM/DD HH:MM:SS"
Dim apstrYear		' 対象年（システム日時-1ヶ月）
Dim apstrMonth		' 対象月（システム日時-1ヶ月）
Dim xIdx			' 一時INDEX
	apSystemDate = Now()
	apstrYear = Year(DateAdd("m", -1, apSystemDate))
	apstrMonth = Month(DateAdd("m", -1, apSystemDate))
%>

<script Language="JavaScript">
<!--
// 初期ロード時の処理
function afOnloadFunction()
{
	var apHyoujiKensu = csGetCookie("DefaultKensu");
	if (apHyoujiKensu==""){
		apHyoujiKensu=15;
	}
	frmKensaku.selHyoujiKensuList.value = apHyoujiKensu;
}

// 入力リセットの処理
function resetFunction() {
	frmKensaku.reset();
	var apHyoujiKensu = csGetCookie("DefaultKensu");
	if (apHyoujiKensu==""){
		apHyoujiKensu=15;
	}
	frmKensaku.selHyoujiKensuList.value = apHyoujiKensu;
}
// 検索時の検索条件チェック
function afCheckCondition()
{
	//全角から半角へ変更
	<% csToHankaku "frmKensaku.txtKigyoCdFrom" %>
	<% csToHankaku "frmKensaku.txtKigyoCdTo" %>
	//数値チェック(txtKigyoCdFrom),(txtKigyoCdFrom)
	<% csIsNumeric "frmKensaku.txtKigyoCdFrom" %>
	<% csIsNumeric "frmKensaku.txtKigyoCdTo" %>
	//大小比較チェック
	<% csNumcompare "frmKensaku.txtKigyoCdFrom","frmKensaku.txtKigyoCdTo" %>
	//名称検索SQLチェック
	<% csChkSQL "document.frmKensaku.txtKigyoNm" %>
	// 表示件数のCookie格納
	var apHyoujiKensu = frmKensaku.selHyoujiKensuList.value;
	csSetCookie("DefaultKensu",apHyoujiKensu);
	return true;
}
-->
</script>
<body onload="afOnloadFunction()">
	<form action="meisai.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">
	<table ALIGN="center" WIDTH="<% = TABLE_WIDTH %>" BORDER="1" CELLSPACING="1" CELLPADDING="2"
	 BORDERCOLOR="<% = GO_TABLE_BORDERCOLOR %>"
	 BORDERCOLORDARK="<% = GO_TABLE_BORDERCOLORDARK %>"
	 BORDERCOLORLIGHT="<% = GO_TABLE_BORDERCOLORLIGHT %>">
	<colgroup WIDTH="90px" BGCOLOR="<% = GO_TABLE_TITLE %>"></colgroup>
	<colgroup WIDTH="220px" BGCOLOR="<% = GO_TABLE_FIELD %>"></colgroup>
	<colgroup BGCOLOR="<% = GO_TABLE_FIELD %>"></colgroup>
	<tr HEIGHT="24px">
		<td NOWRAP>
			<font color="white">表示件数</font>
		</td>
		<td NOWRAP>
			<select size="1" name="selHyoujiKensuList" style="WIDTH:45px">
<%
	for xIdx=5 to 25 step 5
		if xIdx=15 then
%>				<option value="<%=xIdx%>" selected><%=xIdx%></option>
<%
		else
%>				<option value="<%=xIdx%>"><%=xIdx%></option>
<%
		end if
	next
%>			</select>件
		</td>
		<td NOWRAP>
			<input type="button" value="入力リセット" style="WIDTH: 100%" name="btnReset" onclick="resetFunction();">
		</td>
	</tr>
	<tr HEIGHT="24px">
		<td NOWRAP>
			<font color="white">請求年月</font>
		</td>
		<td NOWRAP colspan="2">
			<select size="1" name="selYear" style="WIDTH: 55px">
<%
	for xIdx=Year(apSystemDate)-2 to Year(apSystemDate)
		if xIdx = CInt(apstrYear) then
%>				<option value="<%=right("0000" & xIdx,4)%>" selected><%=xIdx%></option>
<%
		else
%>				<option value="<%=right("0000" & xIdx,4)%>"><%=xIdx%></option>
<%
		end if
	next
%>			</select>年
			<select size="1" name="selMonth" style="WIDTH: 40px">
<%
	for xIdx=1 to 12
		if xIdx = CInt(apstrMonth) then
%>				<option value="<%=right("00" & xIdx,2)%>" selected><%=xIdx%></option>
<%
		else
%>				<option value="<%=right("00" & xIdx,2)%>"><%=xIdx%></option>
<%
		end if
	next
%>			</select>月
		</td>
	</tr>
	<tr HEIGHT="24px">
		<td NOWRAP>
			<font color="white">企業ｺｰﾄﾞ</font>
		</td>
		<td NOWRAP colspan="2">
			<input type="text" name="txtKigyoCdFrom" maxlength="8" style="WIDTH: 75px; text-ALIGN:right">
			～
			<input type="text" name="txtKigyoCdTo" maxlength="8" style="WIDTH: 75px; text-ALIGN:right">
		</td>
	</tr>
	<tr HEIGHT="24px">
		<td NOWRAP>
			<font color="white">企業名称</font>
		</td>
		<td NOWRAP colspan="2">
			＊<input type="text" name="txtKigyoNm" style="WIDTH: 145px">＊
		</td>
	</tr>
	<tr HEIGHT="24px">
		<td NOWRAP>
			<font color="white">処理</font>
		</td>
		<td NOWRAP colspan="2">
			<input type="radio" name="rdoSyori" value="0" checked>未
			<input type="radio" name="rdoSyori" value="1">済
			<input type="radio" name="rdoSyori" value="2">全て
		</td>
	</tr>
	</table>
	<input type="hidden" name="hidPhase" value="0">
	</form>
</body>
</html>
<%
end sub
%>

