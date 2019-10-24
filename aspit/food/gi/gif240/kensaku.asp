<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<% 
'************************************************************************
'*  ファイル名　　: kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: デシル分析照会の検索画面を作成
'*  備考　　　　　:
'*  更新履歴　	 : 2002/01/11 Ver 001 版数を001とする  by 宮城
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">

<script Language="JavaScript">
<!--
	//ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
	history.forward();
-->
</script>
</head>

<%
Dim aglngKigyoCd
Dim agstrDate
Dim agintTenpoCD
Dim agintRank
Dim agintSort
Dim agstrKei
Dim agstrTenpoNM
Dim agstrSortNM
Dim agintError
Dim agstrSQL

	call asMain()
%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/07 Ver 001 版数を001とする  by 宮城
'************************************************************************
	
	aglngKigyoCd = Session("wk_ComCD") 
	agstrDate = request("hidDate")
	agintTenpoCD = request("hidTenpo")
	agintSort = request("hidSort")
	select case agintSort
	case 0 
		agstrSortNM = "金額"
	case 1
		agstrSortNM = "客数"
	case 2
		agstrSortNM = "回数"
	end select
	agintRank = request("hidRank")
	agstrKei = request("hidMax")
	
	'店舗名取得
	if agintTenpoCD <> "NOSELECT" then
		if afTenpoNM() = false then 
			call asErrorHTML
			exit sub
		end if
	else
		agstrTenpoNM = "選択無し"
	end if
	'HTML作成
	call asMakeHTML

End Sub

function afTenpoNM()
'************************************************************************
'*  関数名　　: function afTenpoNM() 
'*  版数　　　: 001
'*  機能概要　: 店舗名取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/07 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apKbn
	
	afTenpoNM = false
	
	agstrsql = "select 店舗区分 from M_店舗 where 企業CD = " & aglngKigyocd 
	agstrsql = agstrsql & " AND 店舗CD = " & agintTenpoCD
	Select Case cfGetSearchData(agstrsql,apKbn,true)
	case SQL_NG
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afTenpoNM(kensaku.asp):" & err.Description & "【SQL】" & agstrsql, "Error","gif240")
		exit function
	case SQL_DATA_NONE
		agintError = 1
		exit function
	end select
	
	if apKbn = "1" then
		agstrTenpoNM ="選択無し"
	else
		agstrsql = "select 店舗名称 from M_店舗 where 企業CD = " & aglngKigyocd 
		agstrsql = agstrsql & " AND 店舗CD = " & agintTenpoCD
		Select Case cfGetSearchData(agstrsql,agstrTenpoNM,true)
		case SQL_NG
			agintError = SQL_NG
			call csOutputLogTxt(err.number, "afTenpoNM(kensaku.asp):" & err.Description & "【SQL】" & agstrsql, "Error","gif240")
			exit function
		case SQL_DATA_NONE
			agintError = 1
			exit function
		end select
	end if
	afTenpoNM = true
	
end function

Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/07 Ver 001 版数を001とする  by 宮城
'************************************************************************
dim apintIdx
dim apintyyyy
dim apintmm
dim apintd
dim apdate
%>
	<!--HTML本文開始-->
	<body onload="">
	<form action="meisai.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">
	<table ALIGN="center"><tr height="10px"><td></td></tr></table>
	<!--検索条件ヘッダ-->
	<table ALIGN="center" WIDTH="325px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
    <tr>
		<td  WIDTH="65px" bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
			<font color="white">ランク</font>
		</td>
		<td  WIDTH="240px" bgcolor="<% = GI_TABLE_FIELD %>"><%=agstrSortNM%>　　<%=agintRank%>:　<%=agstrKei%></td>
	</tr>
	<tr>
		<td  bgcolor="<% = GI_TABLE_TITLE %>" nowrap height="23px">
			<font color="white">最新来店店舗</font>
		</td>
		<td bgcolor="<% = GI_TABLE_FIELD %>" colspan="2">
			<%=agstrTenpoNM%>
		</td>
	</tr>
	<tr>
		<td  bgcolor="<% = GI_TABLE_TITLE %>" nowrap height="23px">
			<font color="white">分析範囲</font>
		</td>
		<td bgcolor="<% = GI_TABLE_FIELD %>" colspan="2">
			<%=agstrDate%>
		</td>
	</tr>
	</table>
	<input type="hidden" name="hidDate" value="<%=request("hidDate")%>">	
	</form>
	</body>
	</html>
<%
End Sub

Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/22 Ver 001 版数を001とする  by 宮城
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