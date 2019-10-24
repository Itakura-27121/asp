<%@ Language=VBScript %>
<% Option Explicit 
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: テーブルマスタの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2001/12/20 Ver 001 版数を001とする  by 志藤
'************************************************************************
dim agstrKigyoCd
dim agstrHyojiTbl()
dim xTemp
dim agstrTenpoCd
dim agstrYoyakuDate
dim agstrYoyakuNum

call Main()

Sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	agstrKigyoCd = Session("wk_ComCD")
	agstrTenpoCd = Request("selTenpoList")
	agstrYoyakuDate = Request("hidYoyakuDate")
	agstrYoyakuNum = Request("txtYoyakuNum")
	if cstr(agstrTenpoCd) = "" then
		agstrTenpoCd = "NONE"
	end if
	
	if afGetData()=false then exit sub
	
	call MakeHTML()
	
End Sub

Function afGetData
'************************************************************************
'*  関数名　　: afGetData
'*  版数　　　: 001
'*  機能概要　: 表示データを取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功, False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/12/20 Ver 001 版数を001とする  by 志藤
'************************************************************************
	
	afGetData = false
	
	xStr = "SELECT 店舗CD,店舗名称 FROM M_店舗 "
	xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " AND 店舗区分 = 0 "
	xStr = xStr & "ORDER BY 店舗CD"
	select case cfMkArraySearchData(xStr,xTemp,agstrHyojiTbl,true)
	case SQL_SUCCESS

	case SQL_DATA_NONE
		call asGoToErrorHTML(1)
		exit function
	case SQL_NG
	'エラー
		call asGoToErrorHTML(99)
		exit function
	end select

	afGetData = true
End Function
%>

<%
Sub MakeHTML()
'************************************************************************
'*  関数名　　: MakeHTML
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/20 Ver 001 版数を001とする  by 志藤
'************************************************************************
dim i
dim xNow
dim xTenpoCd
	
	if cstr(agstrTenpoCd) = "NONE" then
	'初回時
		xTenpoCd = Session("wk_BrcCd")
		xNow = cfSetDateTime()
	end if
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">
</head>
<script Language="JavaScript">
<!--
//ブラウザの戻るﾎﾞﾀﾝの無効化
history.forward(); 
//曜日名取得
function csGetDaynameFrom(){
<% csGetDayname "frmKensaku.selYearFrom","frmKensaku.selMonthFrom","frmKensaku.selDayFrom","WeekNameFrom" %>
}
function csGetDaynameTo(){
<% csGetDayname "frmKensaku.selYearTo","frmKensaku.selMonthTo","frmKensaku.selDayTo","WeekNameTo" %>
}
function ChkKensaku(){
	if(eval(frmKensaku.selYearFrom.value)+eval(frmKensaku.selMonthFrom.value)+eval(frmKensaku.selDayFrom.value) != 0){
		if (csFuncChkDate(frmKensaku.selYearFrom,frmKensaku.selMonthFrom,frmKensaku.selDayFrom)==false){return false;}}
	if(eval(frmKensaku.selYearTo.value)+eval(frmKensaku.selMonthTo.value)+eval(frmKensaku.selDayTo.value) != 0){
		if (csFuncChkDate(frmKensaku.selYearTo,frmKensaku.selMonthTo,frmKensaku.selDayTo)==false){return false;}}
	if(eval(frmKensaku.selYearFrom.value)+eval(frmKensaku.selMonthFrom.value)+eval(frmKensaku.selDayFrom.value) != 0 && eval(frmKensaku.selYearTo.value)+eval(frmKensaku.selMonthTo.value)+eval(frmKensaku.selDayTo.value) != 0){
		if (csFuncDatecompare(frmKensaku.selYearFrom,frmKensaku.selMonthFrom,frmKensaku.selDayFrom,frmKensaku.selYearTo,frmKensaku.selMonthTo,frmKensaku.selDayTo)==false){return false;}}
	if (csFuncToHankaku(frmKensaku.txtYoyakuNumFrom)==false){return false;}
	if (csFuncIsCode(frmKensaku.txtYoyakuNumFrom)==false){return false;}
	if (csFuncToHankaku(frmKensaku.txtYoyakuNumTo)==false){return false;}
	if (csFuncIsCode(frmKensaku.txtYoyakuNumTo)==false){return false;}
	if(frmKensaku.txtYoyakuNumFrom.value!='' && frmKensaku.txtYoyakuNumTo.value!=''){
		if (csFuncNumcompare(frmKensaku.txtYoyakuNumFrom,frmKensaku.txtYoyakuNumTo)==false){return false;}}
	if (csFuncChkSQL(frmKensaku.txtName)==false){return false;}
	if (csFuncChkSQL(frmKensaku.txtTel)==false){return false;}
	frmKensaku.hidYoyakuDateFrom.value = frmKensaku.selYearFrom.value + "/" + frmKensaku.selMonthFrom.value + "/" + frmKensaku.selDayFrom.value;
	frmKensaku.hidYoyakuDateTo.value = frmKensaku.selYearTo.value + "/" + frmKensaku.selMonthTo.value + "/" + frmKensaku.selDayTo.value;
	frmKensaku.submit();
}
<% call csFuncNumcompare%>
<% call csFuncDatecompare%>
<% call csFuncChkDate%>
<% call csFuncChkSQL%>
<% call csFuncToHankaku%>
<% call csFuncIsCode%>
//-->
</script>
<body Onload="csGetDaynameFrom();csGetDaynameTo();frmKensaku.selTenpoList.focus();">
<form action="meisai.asp" method="post" name="frmKensaku" target="fraMeisai" onsubmit="return false">
<input type="hidden" name="hidYoyakuDateFrom">
<input type="hidden" name="hidYoyakuDateTo">
<table WIDTH="280px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
<tr HEIGHT="20px">
	<td noWrap width="60px" bgcolor="<% = GI_TABLE_TITLE %>">
	<font color="white">店舗名称</font></td>
	<td noWrap width="20px" bgcolor="<% = GI_TABLE_FIELD %>">
	<select id="TenpoList" name="selTenpoList">
		<option value="0" selected>選択なし</option>
	<%for i=0 to ubound(agstrHyojiTbl,2)%>
			<option value="<% = agstrHyojiTbl(0,i) %>"><% = agstrHyojiTbl(1,i) %></option>
	<%next%>
	</select></td></tr>
<tr HEIGHT="42px">
	<td noWrap bgcolor="<% = GI_TABLE_TITLE %>">
	<font color="white">予約日付</font></td>
	<td noWrap bgcolor="<% = GI_TABLE_FIELD %>">
	<%call asDropbox_Date(left(xNow,4),mid(xNow,6,2),mid(xNow,9,2),"selYearFrom","selMonthFrom","selDayFrom","WeekNameFrom","csGetDaynameFrom")%>
	～<br>
	<%call asDropbox_Date(left(xNow,4),mid(xNow,6,2),mid(xNow,9,2),"selYearTo","selMonthTo","selDayTo","WeekNameTo","csGetDaynameTo")%>
	</td></tr>
<tr HEIGHT="20px">
	<td noWrap bgcolor="<% = GI_TABLE_TITLE %>">
	<font color="white">予約番号</font></td>
	<td noWrap bgcolor="<% = GI_TABLE_FIELD %>">
	<input name="txtYoyakuNumFrom" style="HEIGHT: 20px; WIDTH:70px; text-align:right" maxlength="8">　～　
	<input name="txtYoyakuNumTo" style="HEIGHT: 20px; WIDTH:70px; text-align:right" maxlength="8">
	</td></tr>
<tr HEIGHT="20px">
	<td noWrap bgcolor="<% = GI_TABLE_TITLE %>">
	<font color="white">氏名</font></td>
	<td noWrap bgcolor="<% = GI_TABLE_FIELD %>">
	＊<input name="txtName" style="HEIGHT: 20px; WIDTH:135px; text-align:left" maxlength="20">＊
	</td></tr>
<tr HEIGHT="20px">
	<td noWrap bgcolor="<% = GI_TABLE_TITLE %>">
	<font color="white">電話番号</font></td>
	<td noWrap bgcolor="<% = GI_TABLE_FIELD %>">
	＊<input name="txtTel" style="HEIGHT: 20px; WIDTH:90px; text-align:left" maxlength="11">＊
	</td></tr>
</table>
</form></body></html>
<%
End Sub
%>

<%
Sub asDropbox_Date(xDef_Y,xDef_M,xDef_D,sel_Y,sel_M,sel_D,CtrYoubi,JavaFuncNm)
'************************************************************************
'*  関数名　　: asDropbox_Date() 
'*  版数　　　: 001
'*  機能概要　: ドロップボックス作成(日付 9999年99月99日(曜日名))
'*  引数　　　: xDef_Y:デフォルト年, xDef_M:デフォルト月, xDef_D:デフォルト日
'*  引数　　　: sel_Y:年コントロール名, sel_M:月コントロール名, sel_D:日コントロール名, 
'*  引数　　　: CtrYoubi:曜日コントロール名, JavaFuncNm:曜日名取得JAVA関数名
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/17 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************
Dim xIndex
Dim xNow
	xNow = cfSetDateTime()
	
%>	
<select name="<%=sel_Y%>" onchange="<%=JavaFuncNm%>();"
onfocus="frmKensaku.<%=sel_Y%>.focus();">
<option value="0000"></option><%
if xDef_Y = "" then
	xDef_Y = left(xNow,4)
end if
for xIndex= cint(left(xNow,4)) - 1 to cint(left(xNow,4)) + 1 '年の幅を設定
	if cstr(xIndex) = cstr(xDef_Y) then%>
		<option value="<% = xIndex %>" selected><% = xIndex %></option>
	<%else%>
		<option value="<% = xIndex %>"><% = xIndex %></option>
	<%end if
next%>
</select>年
<select name="<%=sel_M%>" style="WIDTH: 40px" onchange="<%=JavaFuncNm%>();">
<option value="00"></option><%
if xDef_M = "" then
	xDef_M = mid(xNow,6,2)
end if
for xIndex=1 to 12
	if cint(xIndex) = cint(xDef_M) then%>
		<option value="<% = right("0" & xIndex,2) %>" selected><% = xIndex %></option>
	<%else%>
		<option value="<% = right("0" & xIndex,2) %>"><% = xIndex %></option>
	<%end if
next%>
</select>月
<select name="<%=sel_D%>" style="WIDTH: 40px" onchange="<%=JavaFuncNm%>();">
<option value="00"></option><%
if xDef_D = "" then
	xDef_D = mid(xNow,9,2)
end if
for xIndex=1 to 31
	if cint(xIndex) = cint(xDef_D) then%>
		<option value="<% = right("0" & xIndex,2) %>" selected><% = xIndex %></option>
	<%else%>
		<option value="<% = right("0" & xIndex,2) %>"><% = xIndex %></option>
	<%end if
next%>
</select>日<font id="<%=CtrYoubi%>"></font>
<%
End sub
%>

<%
Sub asGoToErrorHTML()
'************************************************************************
'*  関数名　　: Sub asGoToErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/20 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>