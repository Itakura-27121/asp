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
'*  ファイル名　  : list_title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ﾀｲﾄﾙ画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2005/06/17 Ver 001 版数を001とする  by 山村
'*  更新履歴　    : 2007/06/15 Ver 7.6.14 エラーログ出力追加  by 飯塚
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//検索範囲From＆Toのチェック
function afChkFromTo()
{	
	//全角から半角へ変更(From)
	<% csToHankaku "document.frmSearch.txtFrom" %>
	//数値チェック(From)
	<% csIsCode "document.frmSearch.txtFrom" %>
	//全角から半角へ変更(To)
	<% csToHankaku "document.frmSearch.txtTo" %>
	//数値チェック(To)
	<% csIsCode "document.frmSearch.txtTo" %>
	//大小比較チェック
	<% csNumcompare "document.frmSearch.txtFrom","document.frmSearch.txtTo" %>
	//名称検索SQLチェック
	<% csChkSQL "document.frmSearch.txtKana" %>
	return true;
}

//明細表示用
function afDataSend(xTitleCd)
{
	frmMeisai.hidTitleCd.value = xTitleCd;
}
//表示件数セット
function asSetCookie(apintKensu)
{
	parent.fraCommand.document.frmKensaku.selHyoujiKensuList.value=apintKensu;
	csSetCookie("DefaultKensu",apintKensu);
}
//-->
</script>
</head>

<%

	call csSetCookie

	Dim agstrTblData()			'ﾀｲﾄﾙ検索結果データ	
	Dim aglngRcdNum				'レコードナンバー
	Dim aglngTotalData			'検索データ総数
	Dim agstrResultFlg			'検索結果フラグ
	Dim aglngFrom				'検索範囲From
	Dim aglngTo					'検索範囲To
	Dim agintHyoujiKensu		'検索データ表示件数
	Dim agstrKensakuNm			'検索条件名称
	
	'メイン
	call asMain

Sub asMain()
Dim xIdx

	'セッションチェック
	if not cfSessionChk then exit sub
	'表示件数
	agintHyoujiKensu = Request("selHyoujiKensuList")
		
	'初期検索画面表示
	if Request("hidKensakuHoukou") = "" then
	
	'HTML文作成
%>
<body onload="document.frmSearch.selHyoujiKensuList.focus();">
	
	<center>
	<form action="list_title.asp" method="post" name="frmSearch" target="fraList" onsubmit="return false">
	<input type="hidden" name="hidKensakuHoukou" value="0">
	<input type="hidden" name="hidRcdNumber" value="0">
	<table width="230px" border="1" cellspacing="1" cellpadding="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="23px">
		<td nowrap width="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">表示件数</font></td>
		<td nowrap width="165px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" name="selHyoujiKensuList" style="WIDTH:45px">
<%	
		for xIdx=5 to 25 step 5
			if xIdx=cint(agintHyoujiKensu) then	%>
				<option value="<%=xIdx%>" selected><%=xIdx%></option>
<%			else%>
				<option value="<%=xIdx%>"><%=xIdx%></option>
<%			end if
		next
%>
			</select>件</td>	</tr>
	<tr height="23px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">コード</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 65px" maxlength="4" style="text-align:right">
			～
			<input type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 65px" maxlength="4" style="text-align:right"></td></tr>
	<tr height="23px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">名称</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			＊<input type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 120px">＊</td></tr>
	</table>
	
		<p>
		<input type="button" value="検索" style="HEIGHT: 24px; WIDTH: 70px" onclick=" if (afChkFromTo()){asSetCookie(frmSearch.selHyoujiKensuList.value);frmSearch.submit();}" id="button1" name="btnSearch">
		<input type="reset" value="クリア" style="HEIGHT: 24px; WIDTH: 70px" id="reset1" name="resClear">
	</form>
	</center>
	
</body>
</html>
<%
		exit sub
	end if
	
	'初期検索範囲設定
	
	'ﾀｲﾄﾙ検索
	if Request("txtFrom")="" then
		aglngFrom = 0
	else
		aglngFrom = Request("txtFrom")
	end if
	if Request("txtTo")="" then
		aglngTo = 9999
	else
		aglngTo = Request("txtTo")
	end if
	if Request("txtKana")="" then
		agstrKensakuNm = ""
	else
		agstrKensakuNm = Request("txtKana")
	end if
	
	'Where条件分作成
	xWhere = " WHERE ﾀｲﾄﾙCD >= " & aglngFrom & " AND ﾀｲﾄﾙCD <= " & aglngTo
	xWhere = xWhere & " AND (ﾀｲﾄﾙ1 like '%" & agstrKensakuNm & "%'" 
	xWhere = xWhere & "  OR ﾀｲﾄﾙ2 like '%" & agstrKensakuNm & "%'" 
	xWhere = xWhere & "  OR ﾀｲﾄﾙ略称 like '%" & agstrKensakuNm & "%')" 
	
	xStr = "SELECT ﾀｲﾄﾙCD,ﾀｲﾄﾙ略称 " 
	xStr = xStr & " FROM M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ "
	xStr = xStr & xWhere & " AND 企業CD = " & Session("wk_ComCD") 
	xStr = xStr & " ORDER BY ﾀｲﾄﾙCD"
	
	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")
	
	'検索データの取得
	agstrResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(agintHyoujiKensu),aglngRcdNum,aglngTotalData,agstrTblData,True)
	
	select case agstrResultFlg
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "asMain(list_title.asp):" & err.Description & "【SQL】" & xStr, "Error","gmr270")
		call asDispHTML(agstrResultFlg)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDispHTML(agstrResultFlg)
	case else
	'HTML文作成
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
'*  更新履歴　: 2000/02/01 Ver 001 版数を001とする  by 東嶋
'************************************************************************
Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用
%>
<body>
	<% 
	'ページ判定処理
	select case agstrResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
	case BUTTON_BACK
	'最後のページのときの処理
		apblnNextBtn="disabled"
		apblnBackBtn=""
	case BUTTON_BOTH
	'途中のページのときの処理
		apblnNextBtn=""
		apblnBackBtn=""
	case BUTTON_NEXT
	'最初のページのときの処理
		apblnNextBtn=""
		apblnBackBtn="disabled"
	end select
	
	if agstrResultFlg <> BUTTON_NONE then
		%>
		<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr>
				<td NOWRAP align="center" height="27px" valign="top">
					<input type="button" value="前のデータ" id="button1" name="button1" <%=apblnBackBtn%> onclick="frmBeforedata.submit();"></td>
				<td NOWRAP align="center" height="27px" valign="top">
					<input type="button" value="次のデータ" id="button1" name="button1" <%=apblnNextBtn%> onclick="frmNextdata.submit();"></td></tr>
		</table>
		<%
	end if
	
	'結果表示	
	call asKekkaTbl
		%>
	<!--戻るボタン用フォーム-->
	<form action="list_title.asp" method="post" name="frmBeforedata" target="fraList">
		<input type="hidden" name="hidKensakuHoukou" value="2">
		<input type="hidden" name="hidRcdNumber" value="<% = aglngRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>">
		<input type="hidden" name="txtFrom" value="<% = aglngFrom %>">
		<input type="hidden" name="txtTo" value="<% = aglngTo %>">
		<input type="hidden" name="txtKana" value="<% = agstrKensakuNm %>"></form>
	<!--次ボタン用フォーム-->
	<form action="list_title.asp" method="post" name="frmNextdata" target="fraList">
		<form action="list_title.asp" method="post" name="frmNextdata" target="fraList">
		<input type="hidden" name="hidKensakuHoukou" value="1">
		<input type="hidden" name="hidRcdNumber" value="<% = aglngRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>">
		<input type="hidden" name="txtFrom" value="<% = aglngFrom %>">
		<input type="hidden" name="txtTo" value="<% = aglngTo %>">
		<input type="hidden" name="txtKana" value="<% = agstrKensakuNm %>"></form>
</body>
</html>	
<%
end sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: Sub asKekkaTbl() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/06/17 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx

	'HTML文作成
	%>
	<table width="230px" height="20px" align="center" border="1" cellspacing="1" cellpadding="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr align="center">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>">
		<font color="white">件数：</font>
		<font color="white"><strong><% = aglngTotalData %></strong></font>
		<font color="white">
		件（<% = aglngRcdNum/CInt(agintHyoujiKensu)+1%> / <% = (aglngTotalData+CInt(agintHyoujiKensu)-1)\CInt(agintHyoujiKensu) %>ページ）
		</font>
		</td>
	</tr>
	</table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table width="230px" align="center" border="1" cellspacing="1" cellpadding="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="20px">
		<td width="50px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">コード</font></td>
		<td width="180px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">ﾀｲﾄﾙ略称</font></td></tr>
<%
	for xIdx=0 to ubound(agstrTblData,2)
%>
	<tr height="20px" bgcolor="<% = MASTER_TABLE_FIELD %>">
	<!--ﾀｲﾄﾙCD-->
		<td align="right">
			<a href="javascript:afDataSend(<% = agstrTblData(0,xIdx) %>);frmMeisai.submit();"><% = agstrTblData(0,xIdx) %></a></td>
	<!--ﾀｲﾄﾙ略称-->
		<td align="left">
			<a href="javascript:afDataSend(<% = agstrTblData(0,xIdx) %>);frmMeisai.submit();"><% = agstrTblData(1,xIdx) %></a></td></tr>
<%
	next
%>
		<form action="meisai_title.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase" value="0">
			<input type="hidden" name="hidTitleCd"></form>
	</table>
	<%
end sub
%>

<%
Sub asDispHTML(pErr)
'************************************************************************
'*  関数名　　: asDispHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/06/17 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg

	select case ccur(pErr)
	case SQL_DATA_NONE
		xMsg="検索データはありませんでした"
	case SQL_DATA_DEL
		xMsg="ユーザによりデータが削除されています<br>	検索をやり直してください"
	case else
		xMsg="データベースエラー(管理者に問い合わせてください)"
	end select	
	'HTML作成
%>
<body>

	<center>
	<strong><font color="red"><%=xMsg%></font></strong>
	<p>
	<form action="list_title.asp" method="post" name="frmMeisai" target="fraList">
		<input type="submit" value="検索画面に戻る" id="button1" name="subBack">
	</form>
	</center>
	
</body>
</html>
<%
end sub
%>

	