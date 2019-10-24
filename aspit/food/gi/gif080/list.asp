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

call Main()

Sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	agstrKigyoCd = Session("wk_ComCD")
	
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
	xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " AND 店舗CD = " & Request("selTenpoList")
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
dim xYoyakuDate

	xYoyakuDate = Request("hidYoyakuDate")
	xTemp = weekdayname(weekday(xYoyakuDate),true)
	xYoyakuDate = left(xYoyakuDate,4) & "年" & mid(xYoyakuDate,6,2) & "月" & right(xYoyakuDate,2) & "日"
	xYoyakuDate = xYoyakuDate & "(" & xTemp & ")"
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
//-->
</script>
<body>
<table WIDTH="280px" HEIGHT="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="3" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
<tr HEIGHT="26px">
	<td noWrap width="60px" bgcolor="<% = GI_TABLE_TITLE %>">
	<font color="white">店舗名称</font></td>
	<td noWrap bgcolor="<% = GI_TABLE_FIELD %>"><% = agstrHyojiTbl(1,0) %></td></tr>
<tr HEIGHT="26px">
	<td noWrap bgcolor="<% = GI_TABLE_TITLE %>">
	<%if Request("gif100") = "1" then
	'予約実績入力からの起動時%>
		<font color="white">実績日付</font></td>
	<%else%>
		<font color="white">予約日付</font></td>
	<%end if%>
	<td noWrap bgcolor="<% = GI_TABLE_FIELD %>"><% = xYoyakuDate %></td></tr>
<tr HEIGHT="26px">
	<td noWrap bgcolor="<% = GI_TABLE_TITLE %>">
	<%if Request("gif100") = "1" then
	'予約実績入力からの起動時%>
		<font color="white">実績番号</font></td>
	<%else%>
		<font color="white">予約番号</font></td>
	<%end if%>	
	<td noWrap bgcolor="<% = GI_TABLE_FIELD %>"><% = Request("txtYoyakuNum") %></td></tr>
</table>
</form></body></html>
<%
End Sub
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