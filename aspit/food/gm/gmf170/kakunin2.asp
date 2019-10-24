<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名　  : kakunin.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 大分類マスタのデータ更新を確認
'*  備考　　　　　:
'*  更新履歴　　　: 2001/01/10 Ver 001 版数を001とする  by 山本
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
</head>
<%
	Dim agstrButtonname		'フォームボタン名(value)
    Dim aglngKigyoCd
    
    aglngKigyoCd=Session("wk_ComCD")
    
	'メイン
	call asMain
	
Sub asMain()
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
		agstrButtonname = "削除"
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
		agstrButtonname = "登録"
		call asEditHTML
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
		agstrButtonname = "更新"
		call asEditHTML
	End select
End sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub EditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データのHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山本
'************************************************************************
	dim apstrSQL
	dim apstrKamokuNm	
	'データベース接続
	call cfConnectDatabase
	
	if request("selKamoku") <> "" then
		apstrSQL="select 科目名称 from M_科目" & _
		         " Where 科目CD=" & request("selKamoku") & _
		         " AND 企業CD=" & aglngKigyoCd  
			  
		objRS.Open apstrSQL,objConn,3  
		apstrKamokuNm=objRS("科目名称")  
		call cfCloseDatabase
	else
	    apstrKamokuNm=""
	end if
	
	'HTML作成
	%>
	<table WIDTH="340px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	  <tr>
	    <td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">大分類CD</font></td>
	    <td noWrap height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtDaibunruiCd") %></label>
	    <input type="hidden" name="hidDaibunruiCd" value="<% = Request("txtDaibunruiCd") %>"></td></tr>
	  <tr>
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">大分類名称</font></td>
	    <td noWrap width="260px" height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtDaibunruiNm") %></label>
	    <input type="hidden" name="hidDaibunruiNm" value="<% = Request("txtDaibunruiNm") %>"></td></tr>
	  <tr>
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">科目CD</font></td>
	    <td noWrap width="260px" height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("selKamoku") %></label>
	    <input type="hidden" name="hidKamokuCd" value="<% = Request("selKamoku") %>"></td></tr>
	  <tr>
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">科目名称</font></td>
	    <td noWrap width="260px" height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = apstrKamokuNm %></label>
	    <input type="hidden" name="hidKamokuNm" value="<% = apstrKamokuNm %>"></td></tr>
	</table>
	<p>
	<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
	  <td align="center">
		<input type="button" value="<% = agstrButtonname %>" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;frmKoushin.submit();" id="button1" name="button1"></td>
	  <td align="center">
		<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="button2" name="button2"></td>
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
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山本
'************************************************************************

	afTourokuChk = true
	
	call cfConnectDatabase
	
	'データ重複チェック
	xStr ="select 大分類CD from M_大分類" 
	xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 大分類CD = " & Request("txtDaibunruiCd")
	objRS.Open xStr,objConn
	if objRS.EOF=false then
		afTourokuChk = false
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center"><td NOWRAP align="center">
		<center><font color="red" size="4"><strong>大分類CD「<% = Request("txtDaibunruiCd") %>」はすでに登録済みです</strong></font>
		<p>
		<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="form1">
		<input type="hidden" name="hidPhase" value="3">
		<input type="hidden" name="hidDaibunruiCd" value="<% = Request("txtDaibunruiCd") %>">
		<input type="hidden" name="hidDaibunruiNm" value="<% = Request("txtDaibunruiNm") %>">
		<input type="hidden" name="hidKamokuCd" value="<% = Request("selKamoku") %>">
		<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1">
		</form>
		</center>
		</td></tr></table>
		</body>
		</html>
		<%
	end if
	call cfCloseDatabase
end function
%>

<%
function afKoushinChk()
'************************************************************************
'*  関数名　　: Sub KoushinChk() 
'*  版数　　　: 001
'*  機能概要　: データ更新時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山本
'************************************************************************

	afKoushinChk = true
	
	call cfConnectDatabase
	
	'データ削除チェック
	xStr ="select 大分類CD from M_大分類" 
	xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 大分類CD = " & Request("txtDaibunruiCd")
	objRS.Open xStr,objConn
	if objRS.EOF then
		afKoushinChk = false
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center"><td NOWRAP align="center">
		<center><font color="red" size="4"><strong>大分類CD「<% = Request("txtDaibunruiCd") %>」は、ユーザにより<br>
		すでにデータが削除されています</strong></font>
		</center>
		</td></tr></table>
		</body>
		</html>
		<%
	end if
	call cfCloseDatabase
end function
%>

<%
function afDelChk()
'************************************************************************
'*  関数名　　: Sub DelChk() 
'*  版数　　　: 001
'*  機能概要　: データ削除時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山本
'************************************************************************

	afDelChk = true
	
	call cfConnectDatabase
	
	'データ削除チェック
	xStr ="select 大分類CD from M_大分類" 
	xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 大分類CD = " & Request("txtDaibunruiCd")
	objRS.Open xStr,objConn
	if objRS.EOF then
		afDelChk = false
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center"><td NOWRAP align="center">
		<center><font color="red" size="4"><strong>大分類CD「<% = Request("txtDaibunruiCd") %>」は、ユーザにより<br>
		すでにデータが削除されています</strong></font>
		</center>
		</td></tr></table>
		</body>
		</html>
		<%
	end if
	call cfCloseDatabase
end function
%>