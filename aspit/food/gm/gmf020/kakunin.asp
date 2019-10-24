<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kakunin.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 組織上位マスタのデータ更新を確認
'*  備考　　　　　:
'*  更新履歴　　　: 2001/01/10 Ver 001 版数を001とする  by 田中
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</HEAD>
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<%
	Dim agstrButtonNM		'フォームボタン名(value)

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
		<BODY>
		<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
		<TR align=center><TD NOWRAP align=center>
		<FORM action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
		<P><CENTER><FONT color=red size=4>以下の内容を削除しますか？</FONT></CENTER>
		<INPUT type="hidden" name="hidPhase" value="1">
		<%
		agstrButtonNM = "削除"
		call asEditHTML
	case 8
	'新規登録
		'データチェック
		if not afTourokuChk then exit sub
		%>
		<BODY>
		<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
		<TR align=center><TD NOWRAP align=center>
		<FORM action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
		<P><CENTER><FONT color=red size=4>以下の内容を登録しますか？</FONT></CENTER>
		<INPUT type="hidden" name="hidPhase" value="3">
		<%
		agstrButtonNM = "登録"
		call asEditHTML
	case 9
	'更新
		'データチェック
		if not afKoushinChk then exit sub
		%>
		<BODY>
		<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
		<TR align=center><TD NOWRAP align=center>
		<FORM action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
		<P><CENTER><FONT color=red size=4>以下の内容で更新しますか？</FONT></CENTER>
		<INPUT type="hidden" name="hidPhase" value="1">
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
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 田中
'************************************************************************

	'HTML作成
	%>
	<table WIDTH="345px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	  <TR>
	    <TD width="100px" bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>組織上位コード</FONT></TD>
	    <TD noWrap height=27px bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = Request("txtSoshikiJyouiCd") %></LABEL>
	    <INPUT type="hidden" name=hidSoshikiJyouiCd value="<% = Request("txtSoshikiJyouiCd") %>"></TD></TR>
	  <TR>
	    <TD bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>組織上位名称</FONT></TD>
	    <TD noWrap width="245px" height=27px bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = Request("txtSoshikiJyouiNm") %></LABEL>
	    <INPUT type="hidden" name=hidSoshikiJyouiNm value="<% = Request("txtSoshikiJyouiNm") %>"></TD></TR>
	</TABLE>
	<P>
	<TABLE align=center border=0 cellPadding=0 cellSpacing=2 width="340px">
	  <TD align=center>
		<INPUT type="button" value="<% = agstrButtonNM %>" style="HEIGHT: 25px; WIDTH: 110px"
		onclick= "frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;frmKoushin.submit();" id=button1 name=button1></TD>
	  <TD align=center>
		<INPUT type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id=button2 name=button2></TD>
	</TABLE>
	</FORM>
	</TD></TR></TABLE>
	</BODY>
	</HTML>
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
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 田中
'************************************************************************

	afTourokuChk = true
	
	call cfConnectDatabase
	
	'データ重複チェック
	xStr ="select 組織上位CD from M_組織上位" 
	xStr = xStr & " where 企業CD = " & Session("WK_ComCD") & " and 組織上位CD = " & Request("txtSoshikiJyouiCd")
	
	objRS.Open xStr,objConn
	
	if objRS.EOF = false then
		afTourokuChk = false
		%>
		<BODY>
		<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%><TR align=center><TD NOWRAP align=center>
		<CENTER><FONT color=red size=4><STRONG>組織上位コード「<% = Request("txtSoshikiJyouiCd") %>」はすでに登録済みです</STRONG></FONT>
		<P>
		<FORM action="meisai.asp" method="post" target="fraMeisai" id="form1" name="frmJuhuku">
		<INPUT type="hidden" name="hidPhase" value="3">
		<INPUT type="hidden" name=hidSoshikiJyouiCd value="<% = Request("txtSoshikiJyouiCd") %>">
		<INPUT type="hidden" name=hidSoshikiJyouiNm value="<% = Request("txtSoshikiJyouiNm") %>">
		<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="subBack">
		</FORM>
		</CENTER>
		</TD></TR></TABLE>
		</BODY>
		</HTML>
		<%
	end if
	
	call cfCloseDatabase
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
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 田中
'************************************************************************

	afKoushinChk = true
	
	call cfConnectDatabase
	
	'データ削除チェック
	xStr ="select 組織上位CD from M_組織上位" 
	xStr = xStr & " where 企業CD = " & Session("WK_ComCD") & " and 組織上位CD = " & Request("txtSoshikiJyouiCd")
	
	objRS.Open xStr,objConn
	
	if objRS.EOF then
		afKoushinChk = false
		%>
		<BODY>
		<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%><TR align=center><TD NOWRAP align=center>
		<CENTER><FONT color=red size=4><STRONG>組織上位コード「<% = Request("txtSoshikiJyouiCd") %>」は、ユーザにより<BR>
		すでにデータが削除されています</STRONG></FONT>
		</CENTER>
		</TD></TR></TABLE>
		</BODY>
		</HTML>
		<%
	end if
	
	call cfCloseDatabase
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
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 田中
'************************************************************************

	afDelChk = true
	
	call cfConnectDatabase
	
	'データ削除チェック
	xStr ="select 組織上位CD from M_組織上位" 
	xStr = xStr & " where 企業CD = " & Session("WK_ComCD") & " and 組織上位CD = " & Request("txtSoshikiJyouiCd")
	
	objRS.Open xStr,objConn
	
	if objRS.EOF then
		afDelChk = false
		%>
		<BODY>
		<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%><TR align=center><TD NOWRAP align=center>
		<CENTER><FONT color=red size=4><STRONG>組織上位コード「<% = Request("txtSoshikiJyouiCd") %>」は、ユーザにより<BR>
		すでにデータが削除されています</STRONG></FONT>
		</CENTER>
		</TD></TR></TABLE>
		</BODY>
		</HTML>
		<%
	end if
	
	call cfCloseDatabase
end function
%>