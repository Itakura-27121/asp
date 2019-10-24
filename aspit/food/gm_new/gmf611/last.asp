<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : last.asp
'*  版数　　　　　: 1.0.0 
'*  機能概要　　　: 従業員最終CDの表示
'*  備考　　　　　:
'*  更新履歴    　: 2005/03/31 Ver 1.0.0 gmf610をFC対応用に改造して作成  by 後藤
'*                : 2007/11/30 Rev 7.11.29 ログ出力追加 by 安倍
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

	Dim aglngTotalData		'検索データ総数
	Dim agstrResultFlg      '検索結果フラグ

	Dim agintKbn			'店舗区分
	Dim aglngTenpoMaxShain
	Dim aglngKigyoMaxShain
	Dim aglngAllMaxShain
	Dim aglngTenpoMaxPA
	Dim aglngKigyoMaxPA
	Dim aglngAllMaxPA
	Dim aglngKigyoCd
	Dim aglngTenpoCd
	Dim agstrTenpoNm
	Dim agstrKigyoNm
	
	'メイン
		call asMain

Sub asMain()
Dim xTemp
Dim xTempData()
Dim apintIndx
Dim xStrTemp

	'セッションチェック
	if not cfSessionChk then exit sub
	
	select case Request("selKigyoList")
	case "0"
		aglngKigyoCd = ""
	case else
		aglngKigyoCd = Request("selKigyoList")
	end select

	select case Request("selTenpoList")
	case ""
		aglngTenpoCd = Session("wk_BrcCD")
	case "-00000000001","-00000000002"
		aglngTenpoCd = ""
	case else
		aglngTenpoCd = int(right(Request("selTenpoList"),4))
	end select

	xStr = "SELECT 店舗区分 FROM M_店舗 WHERE 企業CD = " & Session("wk_ComCD") & " AND 店舗CD = " & Session("WK_BrcCD")
	select case cfMkArraySearchData(xStr,xTemp,xTempData,true)
	case SQL_SUCCESS
		agintKbn = xTempData(0,0)
	case SQL_DATA_NONE
		call asDelHTML
		exit sub
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "asMain(last.asp):" & Err.Description & ":" & xStr, "Error", "gmf611")
		call asErrorHTML("データベースエラー<br>管理者に問い合わせてください")
		exit sub
	end select

	'選択した企業CD,店舗CD,企業略称,店舗名称取得
	'SQL文
	if aglngKigyoCd="" then
		xStr = "SELECT '' AS 企業CD,'選択なし' AS 企業略称,"
	else
		xStr = "SELECT M_企業.企業CD,M_企業.企業略称,"
	end If

	if Request("selTenpoList")="-00000000001" or Request("selTenpoList")="-00000000002" then
		xStr = xStr & "'' AS 店舗CD,'選択なし' AS 店舗名称 "
	else
		xStr = xStr & "M_店舗.店舗CD,M_店舗.店舗名称 "
	end if	

	xTemp = ""

	if aglngKigyoCd <> "" then
		xTemp = "WHERE M_企業.企業CD = " & aglngKigyoCd & " "
	end if

	if aglngTenpoCd <> "" then
		if xTemp <> "" then
			xTemp = xTemp & "AND "
		else
			xTemp = "WHERE "
		end if
		xTemp = xTemp & "M_店舗.店舗CD = " & aglngTenpoCd & " AND M_店舗.FCｵｰﾅｰ企業CD= " & Session("wk_ComCD") & " "
	end if

	if xTemp <> "" then
		xStr = xStr & "from M_企業 LEFT JOIN M_店舗 ON M_企業.企業CD = M_店舗.企業CD " & xTemp
	end if

	select case cfMkArraySearchData(xStr,xTemp,xTempData,True)

	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML("データは登録されていません")
		exit sub
	case SQL_NG
	'DBエラー時処理
		Call csOutputLogTxt(Err.Number, "asMain(last.asp):" & Err.Description & ":" & xStr, "Error", "gmf611")
		call asErrorHTML("データベースエラー<br>管理者に問い合わせてください")
		exit sub
	case else
		agstrKigyoNm = xTempData(1,0)
		agstrTenpoNm = xTempData(3,0)
	end select


	'FC企業指定の最終番号取得
	xStrTemp = "(SELECT * FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & Session("wk_ComCD") & ") M_店舗,M_企業 " & _
               "WHERE M_店舗.店舗CD=M_社員.店舗CD AND M_店舗.企業CD=M_社員.企業CD AND M_店舗.企業CD=M_企業.企業CD "
	
	xStr = "SELECT MAX(M_社員.社員CD),(SELECT MAX(M_社員.社員CD) FROM M_社員," & xStrTemp & "AND  M_社員.社員区分<>0) " & _
	       "FROM M_社員,"& xStrTemp & "AND  M_社員.社員区分=0"
	
	'検索データの取得
	select case cfMkArraySearchData(xStr,xTemp,xTempData,True)
	
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML("データは登録されていません")
		exit sub
	case SQL_NG
	'DBエラー時処理
		Call csOutputLogTxt(Err.Number, "asMain(last.asp):" & Err.Description & ":" & xStr, "Error", "gmf611")
		call asErrorHTML("データベースエラー<br>管理者に問い合わせてください")
		exit sub
	case else
		aglngAllMaxShain = xTempData(0,0)
		aglngAllMaxPA = xTempData(1,0)
	end select

	'企業指定の最終番号取得
	if aglngKigyoCd <> "" then
		xStr = "SELECT MAX(M_社員.社員CD),(SELECT MAX(M_社員.社員CD) FROM M_社員," & xStrTemp & "AND  M_社員.社員区分<>0 " & _
	           "AND M_社員.企業CD=" & aglngKigyoCd & ") FROM M_社員,"& xStrTemp & "AND  M_社員.社員区分=0 AND M_社員.企業CD=" & aglngKigyoCd 

		'検索データの取得
		select case cfMkArraySearchData(xStr,xTemp,xTempData,True)
	
		case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			call asErrorHTML("データは登録されていません")
			exit sub
		case SQL_NG
		'DBエラー時処理
			Call csOutputLogTxt(Err.Number, "asMain(last.asp):" & Err.Description & ":" & xStr, "Error", "gmf611")
			call asErrorHTML("データベースエラー<br>管理者に問い合わせてください")
			exit sub
		case else
			aglngKigyoMaxShain = xTempData(0,0)
			aglngKigyoMaxPA = xTempData(1,0)
		end select
	end if

	'店舗指定の最終番号取得
	if aglngTenpoCd <> "" then
		'企業が選択されている場合
		if aglngKigyoCd <> "" Then
			xTemp = "AND M_社員.企業CD=" & aglngKigyoCd & " AND ( M_社員.店舗CD=" & aglngTenpoCd & " OR M_社員.新店舗CD=" & aglngTenpoCd & ")"
		else
			xTemp = "AND ( M_社員.店舗CD=" & aglngTenpoCd & " OR M_社員.新店舗CD=" & aglngTenpoCd & ")"
			
		end if
	
		xStr = "SELECT MAX(M_社員.社員CD),(SELECT MAX(M_社員.社員CD) FROM M_社員," & xStrTemp & "AND  M_社員.社員区分<>0 " & _
	           xTemp & ") FROM M_社員,"& xStrTemp & "AND  M_社員.社員区分=0 " & xTemp 
	
		'検索データの取得
		select case cfMkArraySearchData(xStr,xTemp,xTempData,True)
	
		case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			call asErrorHTML("データは登録されていません")
			exit sub
		case SQL_NG
		'DBエラー時処理
			Call csOutputLogTxt(Err.Number, "asMain(last.asp):" & Err.Description & ":" & xStr, "Error", "gmf611")
			call asErrorHTML("データベースエラー<br>管理者に問い合わせてください")
			exit sub
		case else
			aglngTenpoMaxShain = xTempData(0,0)
			aglngTenpoMaxPA = xTempData(1,0)
		end select
	end if

	call asEditHTML

	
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
'*  更新履歴　: 2005/03/31 Ver 1.0.0 gmf610をFC対応用に改造して作成  by 後藤
'************************************************************************
%>
<BODY>
	<table width="160px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="22px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
		<td width="70px"><font color="white">選択企業</font></td>
		<td align="right" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<%= aglngKigyoCd %></td></tr>
	<tr height="22px" align="center">
		<td align="left" colspan="2" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = agstrKigyoNm %></td></tr>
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
		<td align="right" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = aglngAllMaxShain %></td></tr>
	<tr height="22px" align="center">
		<td align="left" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">企業社員</font></td>
		<td align="right" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = aglngKigyoMaxShain %></td></tr>
	<tr height="22px" align="center">
		<td align="left" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗社員</font></td>
		<td align="right" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = aglngTenpoMaxShain %></td></tr>
	<tr height="22px" align="center">
		<td align="left" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ＰＡ</font></td>
		<td align="right" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = aglngAllMaxPA %></td></tr>
	<tr height="22px" align="center">
		<td align="left" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">企業ＰＡ</font></td>
		<td align="right" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = aglngKigyoMaxPA %></td></tr>
	<tr height="22px" align="center">
		<td align="left" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗ＰＡ</font></td>
		<td align="right" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = aglngTenpoMaxPA %></td></tr>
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
'*  更新履歴　: 2005/03/31 Ver 1.0.0 gmf610をFC対応用に改造して作成  by 後藤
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

