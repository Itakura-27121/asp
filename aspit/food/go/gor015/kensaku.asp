<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : kensaku.asp
'*  版数            : 001
'*  機能概要        : 検索画面を表示
'*  備考            :
'*  更新履歴        : 2023/06/27 Ver 23.6.27 V2A9-72 FC請求の適格請求書対応（s-1017） by 阿部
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
'*  更新履歴    : 2023/06/27 Ver 23.6.27 V2A9-72 FC請求の適格請求書対応（s-1017） by 阿部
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
'*  更新履歴    : 2023/06/27 Ver 23.6.27 V2A9-72 FC請求の適格請求書対応（s-1017） by 阿部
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
// 初期化処理
function afInitialize()
{
	//表示件数
	var apHyoujiKensu = csGetCookie("DefaultKensu");
	if (apHyoujiKensu==""){
		apHyoujiKensu=15;
	}
	frmKensaku.selHyoujiKensuList.value = apHyoujiKensu;
}

// 入力リセットの処理
function resetFunction() {
	frmKensaku.reset();
	afInitialize();
}

// 発行/再発行時の検索条件チェック
function afCheckCondition()
{
	// 請求年月の大小チェック
	var dateFrom = new Date(frmKensaku.selYearFrom.value, frmKensaku.selMonthFrom.value - 1,1);
	var dateTo = new Date(frmKensaku.selYearTo.value, frmKensaku.selMonthTo.value - 1,1);
	if (dateFrom > dateTo) {
		alert('日付の範囲指定が誤っています');
		frmKensaku.selYearFrom.focus();
		return false;
	}
	//全角から半角へ変更
	<% csToHankaku "frmKensaku.txtKigyoCdFrom" %>
	<% csToHankaku "frmKensaku.txtKigyoCdTo" %>
	<% csToHankaku "frmKensaku.txtSeikyuCdFrom" %>
	<% csToHankaku "frmKensaku.txtSeikyuCdTo" %>
	//数値チェック(txtKigyoCdFrom),(txtKigyoCdFrom),(txtSeikyuCdFrom),(txtSeikyuCdTo)
	<% csIsNumeric "frmKensaku.txtKigyoCdFrom" %>
	<% csIsNumeric "frmKensaku.txtKigyoCdTo" %>
	<% csIsNumeric "frmKensaku.txtSeikyuCdFrom" %>
	<% csIsNumeric "frmKensaku.txtSeikyuCdTo" %>
	//大小比較チェック
	<% csNumcompare "frmKensaku.txtKigyoCdFrom","frmKensaku.txtKigyoCdTo" %>
	<% csNumcompare "frmKensaku.txtSeikyuCdFrom","frmKensaku.txtSeikyuCdTo" %>
	//名称検索SQLチェック
	<% csChkSQL "document.frmKensaku.txtKigyoNm" %>
	//Cookie格納（表示件数）
	var apHyoujiKensu = frmKensaku.selHyoujiKensuList.value;
	csSetCookie("DefaultKensu",apHyoujiKensu);

	return true;
}

// プレビューウィンドウオブジェクト
var subWin;
// プレビューウィンドウをポップアップで開く
function afOpenSubWin(xHakkoKbn, xHidDateTime)
{
	afCloseSubWin();
	var url;
	var name;
	var style;
	
	url = 'crw.asp?hidPage=' + csGetCookie('hidPage');
	url = url + '&hidDate=' + csGetCookie('hidDate');
	url = url + '&hidTime=' + csGetCookie('hidTime');
	url = url + '&hidDateTime=' + xHidDateTime;
	url = url + '&hidHakkoKbn=' + xHakkoKbn;
	
	name = 'RptFrame';
	
	style = 'width=900,height=650';
	style = style + ',toolbar=no,menubar=no,';
	style = style + ',status=no,location=no,resizable=yes';
	style = style + ',left=0,top=0';
		
	subWin = window.open(url, name, style);
}
// プレビューウィンドウを閉じる
function afCloseSubWin()
{
	if (subWin!=null) {
		if (!subWin.closed) {
			subWin.close();
		}
		subWin = null;
	}
}
//曜日名取得
function csGetDayname(){
<% csGetDayname "frmKensaku.selPreviewYear","frmKensaku.selPreviewMonth","frmKensaku.selPreviewDay","WeekName" %>
}
-->
</script>
<body onload="afInitialize();csGetDayname();" onunload="afCloseSubWin()">
	<form action="meisai.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">
	<table ALIGN="center" WIDTH="<% = TABLE_WIDTH %>" BORDER="1" CELLSPACING="1" CELLPADDING="2"
	 BORDERCOLOR="<% = GO_TABLE_BORDERCOLOR %>"
	 BORDERCOLORDARK="<% = GO_TABLE_BORDERCOLORDARK %>"
	 BORDERCOLORLIGHT="<% = GO_TABLE_BORDERCOLORLIGHT %>">
	<colgroup WIDTH="110px" BGCOLOR="<% = GO_TABLE_TITLE %>"></colgroup>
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
			<select size="1" name="selYearFrom" style="WIDTH: 55px">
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
			<select size="1" name="selMonthFrom" style="WIDTH: 40px">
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
%>			</select>月～
			<select size="1" name="selYearTo" style="WIDTH: 55px">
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
			<select size="1" name="selMonthTo" style="WIDTH: 40px">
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
			<font color="white">請求書番号</font>
		</td>
		<td NOWRAP colspan="2">
			<input type="text" name="txtSeikyuCdFrom" maxlength="6" style="WIDTH: 75px; text-ALIGN:right">
			～
			<input type="text" name="txtSeikyuCdTo" maxlength="6" style="WIDTH: 75px; text-ALIGN:right">
		</td>
	</tr>
	<tr HEIGHT="24px">
		<td NOWRAP>
			<font color="white">発行日</font>
		</td>
		<td NOWRAP colspan="2">
			<select size="1" name="selPreviewYear" style="WIDTH: 55px" onchange="csGetDayname();">
<%
	for xIdx=Year(apSystemDate)-2 to Year(apSystemDate)
		if xIdx = Year(apSystemDate) then
%>				<option value="<%=right("0000" & xIdx,4)%>" selected><%=xIdx%></option>
<%
		else
%>				<option value="<%=right("0000" & xIdx,4)%>"><%=xIdx%></option>
<%
		end if
	next
%>			</select>年
			<select size="1" name="selPreviewMonth" style="WIDTH: 40px" onchange="csGetDayname();">
<%
	for xIdx=1 to 12
		if xIdx = Month(apSystemDate) then
%>				<option value="<%=right("00" & xIdx,2)%>" selected><%=xIdx%></option>
<%
		else
%>				<option value="<%=right("00" & xIdx,2)%>"><%=xIdx%></option>
<%
		end if
	next
%>			</select>月
			<select size="1" name="selPreviewDay" style="WIDTH: 40px" onchange="csGetDayname();">
<%
	for xIdx=1 to 31
		if xIdx = Day(apSystemDate) then
%>				<option value="<%=right("00" & xIdx,2)%>" selected><%=xIdx%></option>
<%
		else
%>				<option value="<%=right("00" & xIdx,2)%>"><%=xIdx%></option>
<%
		end if
	next
%>			</select>日&nbsp;<font id=WeekName></font>
		</td>
	</tr>
	</table>
	<input type="hidden" name="hidPhase">
	</form>
</body>
</html>
<%
end sub
%>

