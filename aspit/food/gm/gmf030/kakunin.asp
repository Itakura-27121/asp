<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kakunin.asp
'*  版数　　　　　: 002
'*  機能概要　　　: M_組織下位のデータ更新を確認
'*  備考　　　　　:
'*  更新履歴　　　: 2000/12/18 Ver 001 版数を001とする  by 中本
'*				 : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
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
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
</head>
<%
	Dim agstrButtonNM		'フォームボタン名(value)

	'メイン
	call Main
	
Sub Main()
	'セッションチェック
	if not cfSessionChk then exit sub
	Select case Request("hidPhase")
	case 7
	'削除
		'データチェック
		if not afDelChk then exit sub
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center"><td NOWRAP align="center">
		<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
		<p><center><font color="red" size="4">以下の内容を削除しますか？</font></center>
		<input type="hidden" name="hidPhase" value="1">
		<%
		agstrButtonNM = "削除"
		call asEditHTML
	case 8
	'新規登録
		'データチェック
		if not afTourokuChk then exit sub
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center"><td NOWRAP align="center">
		<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
		<p><center><font color="red" size="4">以下の内容を登録しますか？</font></center>
		<input type="hidden" name="hidPhase" value="3">
		<%
		agstrButtonNM = "登録"
		call asEditHTML_Add
	case 9
	'更新
		'データチェック
		if not afKoushinChk then exit sub
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center"><td NOWRAP align="center">
		<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
		<p><center><font color="red" size="4">以下の内容で更新しますか？</font></center>
		<input type="hidden" name="hidPhase" value="1">
		<%
		agstrButtonNM = "更新"
		call asEditHTML
	End select
End sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 確認画面のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/18 Ver 001 版数を001とする  by 中本
'************************************************************************

	'HTML作成
%>
	<table align="center" border="1" cellpadding="0" cellSpacing="0" width="345px" HEIGHT="26px" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	  <tr>
	    <td width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">組織上位コード</font></td>
	    <td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidSoshikiJouiCd") %></label>
	    <input type="hidden" name="hidSoshikiJouiCd" value="<% = Request("hidSoshikiJouiCd") %>"></td></tr>
	  <tr>
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">組織上位名称</font></td>
	    <td noWrap width="245px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidSoshikiJouiNm") %></label>
	    <input type="hidden" name="hidSoshikiJouiNm" value="<% = Request("hidSoshikiJouiNm") %>"></td></tr>
	  <tr>
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">組織下位コード</font></td>
	    <td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidSoshikiKaiCd") %></label>
	    <input type="hidden" name="hidSoshikiKaiCd" value="<% = Request("hidSoshikiKaiCd") %>"></td></tr>
	  <tr>
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">組織下位名称</font></td>
	    <td noWrap width="245px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtSoshikiKaiNm") %></label>
	    <input type="hidden" name="hidSoshikiKaiNm" value="<% = Request("txtSoshikiKaiNm") %>"></td></tr>
	</table>
	<p>
	<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px">
	  <td NOWRAP align="center">
		<input type="button" value="<% = agstrButtonNM %>" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;frmKoushin.submit();" id="button1" name="button1"></td>
	  <td NOWRAP align="center">
		<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="button2" name="subBack"></td>
	</table>
	</form>
	</td></tr></table>
	</body>
	</html>
<%
End sub
%>

<%
Sub asEditHTML_Add()
'************************************************************************
'*  関数名　　: Sub asEditHTML_TOUROKU() 
'*  版数　　　: 001
'*  機能概要　: 確認画面のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/18 Ver 001 版数を001とする  by 中本
'************************************************************************

	Dim apstrJouiKensakuNm	'検索条件上位名称
	dim apintResultFlg		'検索結果フラグ

	'指定した組織上位CDより名称を取得 
	xStr = "select 組織上位名称 from M_組織上位 "
	xStr = xStr & "where 企業CD = " & Session("WK_ComCD") & " and 組織上位CD = " & Request("selJouiCdList")
	
	apintResultFlg = cfGetSearchData(xStr,apstrJouiKensakuNm,true)

	if apintResultFlg <> SQL_SUCCESS then
		apstrJouiKensakuNm = ""
	end if		

	'HTML作成
%>

	<table align="center" border="1" cellpadding="0" cellSpacing="0" width="345px" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	  <tr>
	    <td width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">組織上位コード</font></td>
	    <td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("selJouiCdList") %></label>
	    <input type="hidden" name="hidSoshikiJouiCd" value="<% = Request("selJouiCdList") %>"></td></tr>
	  <tr>
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">組織上位名称</font></td>
	    <td noWrap width="245px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = apstrJouiKensakuNm %></label>
	    <input type="hidden" name="hidSoshikiJouiNm" value="<% = apstrJouiKensakuNm %>"></td></tr>
	  <tr>
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">組織下位コード</font></td>
	    <td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtSoshikiKaiCd") %></label>
	    <input type="hidden" name="hidSoshikiKaiCd" value="<% = Request("txtSoshikiKaiCd") %>"></td></tr>
	  <tr>
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">組織下位名称</font></td>
	    <td noWrap width="245px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtSoshikiKaiNm") %></label>
	    <input type="hidden" name="hidSoshikiKaiNm" value="<% = Request("txtSoshikiKaiNm") %>"></td></tr>
	</table>
	<p>
	<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px">
	  <td NOWRAP align="center">
		<input type="button" value="<% = agstrButtonNM %>" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;frmKoushin.submit();" id="button1" name="button1"></td>
	  <td NOWRAP align="center">
		<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="button2" name="subBack"></td>
	</table>
	</form>
	</td></tr></table>
	</body>
	</html>
<%
End sub
%>

<%
function afTourokuChk()
'************************************************************************
'*  関数名　　: Sub afTourokuChk() 
'*  版数　　　: 001
'*  機能概要　: データ登録時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2000/12/18 Ver 001 版数を001とする  by 中本
'************************************************************************

	afTourokuChk = true
	
	call cfConnectDatabase
	
	'データ重複チェック
	xStr ="select 組織下位CD from M_組織下位" 
	xStr = xStr & " where 企業CD = " & Session("WK_ComCD") & " and 組織上位CD = " & Request("selJouiCdList")  & " and 組織下位CD = " & Request("txtSoshikiKaiCd")
	objRS.Open xStr,objConn
	if objRS.EOF=false then
		afTourokuChk = false
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center"><td NOWRAP align="center">
		<center><font color="red" size="4"><strong>組織下位コード「<% = Request("txtSoshikiKaiCd") %>」はすでに登録済みです</strong></font>
		<p>
		<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="frmJuhuku">
		<input type="hidden" name="hidPhase" value="3">
		<input type="hidden" name="hidSoshikiJouiCd" value="<% = Request("selJouiCdList") %>">
		<input type="hidden" name="hidSoshikiKaiCd" value="<% = Request("txtSoshikiKaiCd") %>">
		<input type="hidden" name="hidSoshikiKaiNm" value="<% = Request("txtSoshikiKaiNm") %>">
		<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="subBack">
		</form>
		</center>
		</td></tr></table>
		</body>
		</html>
		<%
	end if
	objRS.Close
	Set objRS = Nothing
	objConn.Close
	Set objConn = Nothing
end function
%>

<%
function afKoushinChk()
'************************************************************************
'*  関数名　　: Sub afKoushinChk() 
'*  版数　　　: 001
'*  機能概要　: データ更新時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 志藤
'************************************************************************

	afKoushinChk = true
	
	call cfConnectDatabase
	
	'データ削除チェック
	xStr ="select 組織下位CD from M_組織下位" 
	xStr = xStr & " where 企業CD = " & Session("WK_ComCD") & " and 組織上位CD = " & Request("hidSoshikiJouiCd") & " and 組織下位CD = " & Request("hidSoshikiKaiCd")
	objRS.Open xStr,objConn
	if objRS.EOF then
		afKoushinChk = false
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center"><td NOWRAP align="center">
		<center><font color="red" size="4"><strong>組織下位コード「<% = Request("hidSoshikiKaiCd") %>」は、ユーザにより<br>
		すでにデータが削除されてます</strong></font>
		</center>
		</td></tr></table>
		</body>
		</html>
		<%
	end if
	objRS.Close
	Set objRS = Nothing
	objConn.Close
	Set objConn = Nothing
end function
%>

<%
function afDelChk()
'************************************************************************
'*  関数名　　: Sub afDelChk() 
'*  版数　　　: 001
'*  機能概要　: データ削除時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2000/12/18 Ver 001 版数を001とする  by 中本
'************************************************************************

	afDelChk = true
	
	call cfConnectDatabase
	
	'データ削除チェック
	
	xStr ="select 組織下位CD from M_組織下位"
	xStr = xStr & " where 企業CD = " & Session("WK_ComCD") & " and 組織上位CD = " & Request("hidSoshikiJouiCd")  & " and 組織下位CD = " & Request("hidSoshikiKaiCd")
	
	objRS.Open xStr,objConn
	if objRS.EOF then
		afDelChk = false
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center"><td NOWRAP align="center">
		<center><font color="red" size="4"><strong>組織下位コード「<% = Request("hidSoshikiKaiCd") %>」は、ユーザにより<br>
		すでにデータが削除されてます</strong></font>
		</center>
		</td></tr></table>
		</body>
		</html>
		<%
	end if
	objRS.Close
	Set objRS = Nothing
	objConn.Close
	Set objConn = Nothing
end function
%>