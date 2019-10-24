<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : last.asp
'*  版数　　　　　: 1.0.0 
'*  機能概要　　　: 従業員最終CDの表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/11/28 Ver 1.0.0 版数を001とする  by 山村
'*          　　　: 2005/03/31 Ver 1.0.1 asErrorHTML呼び出し時にエラーが出るので修正
'*                : 2007/11/30 Rev 7.11.29 シフトパターンでのシフト時間選択機能追加
'*                                         ログ出力追加 by 安倍
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<title>最終コード</title>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>
</head>

<%

	Dim agstrTblData()		'検索結果データ	
	Dim aglngTotalData		'検索データ総数
	Dim agstrResultFlg      '検索結果フラグ

	Dim agintKbn			'店舗区分
	Dim aglngTenpoMax
	Dim aglngAllTenpoMax
	Dim aglngMax
	Dim aglngAllMax
	Dim aglngKigyoCd
	Dim aglngTenpoCd
	Dim agstrTenpoNm
	
	'メイン
		call asMain

Sub asMain()
Dim xTemp
Dim xTempData()
Dim apintIndx

	'セッションチェック
	if not cfSessionChk then exit sub
	
	aglngKigyoCd = Session("wk_ComCD")
	select case Request("selTenpoList")
	case ""
		aglngTenpoCd = Session("wk_BrcCD")
	case "NOSELECT","NOSELECT2"
		aglngTenpoCd = ""
	case else
		aglngTenpoCd = Request("selTenpoList")
	end select

	xStr = "SELECT 店舗区分 FROM M_店舗 WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & Session("WK_BrcCD")
	select case cfMkArraySearchData(xStr,xTemp,xTempData,true)
	case SQL_SUCCESS
		agintKbn = xTempData(0,0)
	case SQL_DATA_NONE
		call asDelHTML
		exit sub
	case SQL_NG
		call asErrorHTML("データベースエラー<br>管理者に問い合わせてください")
		exit sub
	end select
		
	'SQL文
	aglngAllTenpoMax = "(SELECT MAX(社員CD) FROM M_社員 WHERE 社員区分<>0 and M_社員.企業CD = " & aglngKigyoCd & ")"
	aglngAllMax = "(SELECT MAX(社員CD) FROM M_社員 WHERE 社員区分=0 and M_社員.企業CD = " & aglngKigyoCd & ")"
	
	if Request("selTenpoList")="NOSELECT" or Request("selTenpoList")="NOSELECT2" then
		aglngTenpoMax = "''"
		aglngMax = "''"
	else
		aglngTenpoMax = "(SELECT MAX(社員CD) FROM M_社員 WHERE 社員区分<>0 and M_社員.企業CD = " & aglngKigyoCd & " and (M_社員.店舗CD = " & aglngTenpoCd & " OR M_社員.新店舗CD = " & aglngTenpoCd & "))"
		aglngMax = "(SELECT MAX(社員CD) FROM M_社員 WHERE 社員区分=0 and M_社員.企業CD = " & aglngKigyoCd & " and (M_社員.店舗CD = " & aglngTenpoCd & " OR M_社員.新店舗CD = " & aglngTenpoCd & "))"
	end if
	
	if Request("selTenpoList") = "" or Request("selTenpoList") = "NOSELECT" or Request("selTenpoList") = "NOSELECT2" then
		xStr = "Select M_店舗.企業CD,'選択無し', " 
	else
		xStr = "Select M_店舗.店舗CD,M_店舗.店舗名称, " 
	end if

	xStr = xStr & aglngAllMax & "," & aglngAllTenpoMax & "," & aglngMax & "," & aglngTenpoMax 
	
	xStr = xStr & " from M_社員 LEFT JOIN M_店舗 " & _
		   "ON M_社員.企業CD = M_店舗.企業CD  " & _
		   "where  M_社員.企業CD = " & aglngKigyoCd
	
	if aglngTenpoCd<>"" then
		xStr = xStr & " and M_店舗.店舗CD = " & aglngTenpoCd
	end if
	
	if aglngTenpoCd="" then
		xStr = xStr & " GROUP BY M_店舗.企業CD "
	else
		xStr = xStr & " GROUP BY M_店舗.企業CD,M_店舗.店舗CD,M_店舗.店舗名称 "
	end if
	'検索データの取得
	select case cfMkArraySearchData(xStr,xTemp,xTempData,True)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML("データは登録されていません")
		exit sub
	case SQL_NG
	'DBエラー時処理
		Call csOutputLogTxt(Err.Number, "asMain(last.asp):" & Err.Description & ":" & xStr, "Error", "gmf610")
		call asErrorHTML("データベースエラー<br>管理者に問い合わせてください")
		exit sub
	case else
		agstrTenpoNm = xTempData(1,0)
		aglngAllMax = xTempData(2,0)
		aglngAllTenpoMax = xTempData(3,0)
		aglngMax = xTempData(4,0)
		aglngTenpoMax = xTempData(5,0)
		call asEditHTML
	end select
	
end sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/28 Ver001 版数を001とする  by 山村
'************************************************************************
%>
<BODY>
	<table width="160px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="22px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
		<td width="70px"><font color="white">選択店舗</font></td>
		<td align="right" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<%= aglngTenpoCd %></td></tr>
	<tr height="22px" align="center">
		<td align="left" colspan="2" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = agstrTenpoNm %></td></tr>
	<tr height="22px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
		<td width="70px"><font color="white">従業員</font></td>
		<td width="90px"><font color="white">最終コード</font></td></tr>
	<tr height="22px" align="center">
		<td align="left" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">社員</font></td>
		<td align="right" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = aglngAllMax %></td></tr>
	<tr height="22px" align="center">
		<td align="left" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗社員</font></td>
		<td align="right" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = aglngMax %></td></tr>
	<tr height="22px" align="center">
		<td align="left" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ＰＡ</font></td>
		<td align="right" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = aglngAllTenpoMax %></td></tr>
	<tr height="22px" align="center">
		<td align="left" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗ＰＡ</font></td>
		<td align="right" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = aglngTenpoMax %></td></tr>
	</TABLE>
</BODY>
</HTML>
<%
end sub
%>

<%
Sub asErrorHTML(apErrorMsg)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラー表示HTML文作成
'*  引数　　　: apErrorMsg:エラーメッセージ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/28 Ver001 版数を001とする  by 山村
'************************************************************************
%>
<BODY>
	<table width="100%" height="100%" ALIGN="center" CELLSPACING="0" CELLPADDING="0" >
	<tr><td  ALIGN="center" VALIGN="center" CELLSPACING="0" CELLPADDING="0" >
		<table width="100%" height="100%">
		<tr>
			<td ALIGN="center"><font color="red"><%=apErrorMsg%></font></td></tr>
		</TABLE>
	</td></tr></TABLE>
</BODY>
</HTML>
<%
end sub
%>

