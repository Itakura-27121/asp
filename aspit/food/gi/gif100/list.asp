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
'*  機能概要　　　: 検索画面を作成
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
	else
	'他画面からの戻り時
		xTenpoCd = agstrTenpoCd
		xNow = agstrYoyakuDate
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
function csGetDayname(){
<% csGetDayname "frmKensaku.selYear","frmKensaku.selMonth","frmKensaku.selDay","WeekName" %>
}
function ChkKensaku(){
	if (csFuncChkDate(frmKensaku.selYear,frmKensaku.selMonth,frmKensaku.selDay)==false){return false;}
	<% csToHankaku "document.frmKensaku.txtYoyakuNum" %>
	<% csIsCode "document.frmKensaku.txtYoyakuNum" %>
	document.frmKensaku.hidPhase.value = '';
	frmKensaku.hidYoyakuDate.value = frmKensaku.selYear.value + "/" + frmKensaku.selMonth.value + "/" + frmKensaku.selDay.value;
	frmKensaku.submit();
}
function ShinkiTouroku(){
	if (csFuncChkDate(frmKensaku.selYear,frmKensaku.selMonth,frmKensaku.selDay)==false){return false;}
	document.frmKensaku.hidPhase.value = 1;
	document.frmKensaku.txtYoyakuNum.value = '';
	frmKensaku.hidYoyakuDate.value = frmKensaku.selYear.value + "/" + frmKensaku.selMonth.value + "/" + frmKensaku.selDay.value;
	frmKensaku.submit();
}
<% call csFuncChkDate%>
//-->
</script>
<%if cstr(agstrTenpoCd) = "NONE" then
'初回時%>
	<body Onload="csGetDayname();frmKensaku.selTenpoList.focus();">
<%else
'他画面からの戻り時%>
	<body Onload="csGetDayname();ChkKensaku();">
<%end if%>
<form action="syosai.asp" method="post" name="frmKensaku" target="fraSyosai" onsubmit="return false">
<input type="hidden" name="hidYoyakuDate">
<input type="hidden" name="hidPhase">
<input type="hidden" name="gif090" value="<%=Request("gif090")%>">
<table WIDTH="280px" HEIGHT="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
<tr HEIGHT="26px">
	<td noWrap width="60px" bgcolor="<% = GI_TABLE_TITLE %>">
	<font color="white">店舗名称</font></td>
	<td noWrap bgcolor="<% = GI_TABLE_FIELD %>">
	<select id="TenpoList" name="selTenpoList">
	<%for i=0 to ubound(agstrHyojiTbl,2)
		if cstr(xTenpoCd) = cstr(agstrHyojiTbl(0,i)) then%>
			<option value="<% = agstrHyojiTbl(0,i) %>" selected><% = agstrHyojiTbl(1,i) %></option>
		<%else%>
			<option value="<% = agstrHyojiTbl(0,i) %>"><% = agstrHyojiTbl(1,i) %></option>
		<%end if
	next%>
	</select></td></tr>
<tr HEIGHT="26px">
	<td noWrap bgcolor="<% = GI_TABLE_TITLE %>">
	<font color="white">実績日付</font></td>
	<td noWrap bgcolor="<% = GI_TABLE_FIELD %>">
	<%call asDropbox_Date(left(xNow,4),mid(xNow,6,2),mid(xNow,9,2),"selYear","selMonth","selDay","WeekName","csGetDayname")%>
	</td></tr>
<tr HEIGHT="26px">
	<td noWrap bgcolor="<% = GI_TABLE_TITLE %>">
	<font color="white">実績番号</font></td>
	<td noWrap bgcolor="<% = GI_TABLE_FIELD %>">
	<input name="txtYoyakuNum" style="HEIGHT: 22px; WIDTH:70px; text-align:right" maxlength="8"
	value="<% = agstrYoyakuNum %>">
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
onfocus="frmKensaku.<%=sel_Y%>.focus();"><%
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
<select name="<%=sel_M%>" style="WIDTH: 40px" onchange="<%=JavaFuncNm%>();"><%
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
<select name="<%=sel_D%>" style="WIDTH: 40px" onchange="<%=JavaFuncNm%>();"><%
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