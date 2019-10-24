<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索条件を表示
'*  備考　　　　　:
'*  更新履歴		 : 2005/03/31 Rev 5.3.31 新規作成　By 山村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_StyleSheet %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

//-->
</script>
</head>

<%
'変数宣言
Dim aplngKigyoCd				'所属企業コード
Dim aplngTenpoCd				'所属店舗コード
Dim apintTenpoKbn				'店舗区分
Dim apstrGyomuTbl()				'選択可能業務

	if cfSessionChk then 
		'データベース接続
		if cfConnectDatabase then
			call asMain()
			call cfCloseDatabase
		else
			call asErrorHTML(99)
		end if
	end if
%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/09/29 Ver 001 版数を001とする  by 山村
'************************************************************************

	aplngKigyoCd   = Session("wk_ComCD")		
	aplngTenpoCd   = Session("wk_BrcCD")
	
	'企業,店舗データ取得
	if Not (afGetData()) then
		exit sub
	end if
	
	'HTML作成
	call asMakeHTML
	
End Sub
%>

<%
function afGetData()
'************************************************************************
'*  関数名　　: function afGetData() 
'*  版数　　　: 001
'*  機能概要　: 検索条件のデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/09/29 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql
Dim xTemp

	afGetData = false

	xSql = "SELECT 店舗区分 FROM M_店舗"
	xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd
	xSql = xSql & "   AND 店舗CD=" & aplngTenpoCd

	select case cfGetSearchData(xSql,apintTenpoKbn,false)
	case SQL_DATA_NONE
		call asErrorHTML(2)
		exit function
	case SQL_NG
		call asErrorHTML(99)
		exit function
	end select
	
	'M_MDBﾀﾞｳﾝﾛｰﾄﾞ業務より情報を取得
	xSql = "SELECT M_MDBﾀﾞｳﾝﾛｰﾄﾞ業務.業務ID,M_MDBﾀﾞｳﾝﾛｰﾄﾞ業務.業務名称,M_MDBﾀﾞｳﾝﾛｰﾄﾞ業務.業務説明"
	xSql = xSql & " FROM M_MDBﾀﾞｳﾝﾛｰﾄﾞ業務選択"
	xSql = xSql & " INNER JOIN M_MDBﾀﾞｳﾝﾛｰﾄﾞ業務"
	xSql = xSql & "   ON M_MDBﾀﾞｳﾝﾛｰﾄﾞ業務選択.業務ID=M_MDBﾀﾞｳﾝﾛｰﾄﾞ業務.業務ID"
	xSql = xSql & " WHERE M_MDBﾀﾞｳﾝﾛｰﾄﾞ業務選択.企業CD=" & aplngKigyoCd 
	select case cint(apintTenpoKbn)
	case 0
		xSql = xSql & " AND M_MDBﾀﾞｳﾝﾛｰﾄﾞ業務.配送区分<>1"
	case 2
		xSql = xSql & " AND M_MDBﾀﾞｳﾝﾛｰﾄﾞ業務.配送区分=1"
	end select
	
	select case cfMkArraySearchData(xSql,xTemp,apstrGyomuTbl,false)
	case SQL_DATA_NONE
		call asErrorHTML(1)
		exit function
	case SQL_NG
		call asErrorHTML(99)
		exit function
	end select
	
	afGetData = true
		
End function
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/09/29 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xRow
Dim xCheck

%>
<!--HTML本文開始-->
<body>

	<form action="search.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraDL">
	<!--検索条件-->
	<table ALIGN="center" width="480px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="20px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="40px" align="center">
			<font color="white">選択</font></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap width="140px">
			<font color="white">業務</font></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap width="300px">
			<font color="white">業務内容</font></td></tr>
<%
	xCheck="checked"
	for xRow=0 to ubound(apstrGyomuTbl,2)
%>
	<tr height="22px">
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="center">
			<input type="radio" name="rdoSentaku" value="<%=apstrGyomuTbl(0,xRow)%>" <%=xCheck%>></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" align="left"><%=apstrGyomuTbl(1,xRow)%></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" align="left"><%=apstrGyomuTbl(2,xRow)%></td></tr>
<%
		xCheck=""
	next
%>
	</table>
	<br>
	<center>
		<input type="hidden" name="hidTenKbn" value="<%=apintTenpoKbn%>">
		<input type="button" name="btnSubmit" value="項目選択≫" style="width:100px" onclick="frmKensaku.submit();">
	</center>
	</form>
	
</body>

</html>
<%


End Sub
%>

<%
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML(pErr) 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: pErr :エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/03/31 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg  'エラーメッセージ

	'エラー分別
	select case cint(pErr)
	case 1
		xMsg = "ダウンロードできる業務がありません"
	case else
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	
%>
<body>
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><% = xMsg %><strong></font>
	</td></tr>
	</table>
	
	</center>

</body>
</html>
	
<%
end sub
%>

