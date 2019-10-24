<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kakunin.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 銀行マスタのデータ更新を確認
'*  備考　　　　　:
'*  更新履歴　	 : 2001/02/02 Ver 001 版数を001とする  by 田中
'*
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
//-->
</script>
<%
	Dim agstrButtonname		'フォームボタン名(value)

	'メイン
	call asMain
	
Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	Select case Request("hidPhase")
	case 7
	'削除
		%>
		<BODY>
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
			<TR align=center>
				<TD NOWRAP align=center>
				<FORM action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<P><CENTER><FONT color=red size=4>以下の内容を削除しますか？</FONT></CENTER>
					<INPUT type="hidden" name="hidPhase" value="1">
		<%
		agstrButtonname = "削除"
		call asEdithtml
	case 8
	'登録
		'データチェック
		if not afTourokuChk then exit sub
		%>
		<BODY>
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
			<TR align=center>
				<TD NOWRAP align=center>
				<FORM action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<P><CENTER><FONT color=red size=4>以下の内容を登録しますか？</FONT></CENTER>
					<INPUT type="hidden" name="hidPhase" value="3">
		<%
		agstrButtonname = "登録"
		call asEdithtml
	case 9
	'更新
		'データチェック
		if not afKoushinChk then exit sub
		%>
		<BODY>
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
			<TR align=center>
				<TD NOWRAP align=center>
				<FORM action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<P><CENTER><FONT color=red size=4>以下の内容で更新しますか？</FONT></CENTER>
					<INPUT type="hidden" name="hidPhase" value="1">
		<%
		agstrButtonname = "更新"
		call asEdithtml
	End select
End sub
%>

<%
Sub asEdithtml()
'************************************************************************
'*  関数名　　: Sub asEdithtml() 
'*  版数　　　: 001
'*  機能概要　: データ確認時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 東嶋
'************************************************************************

	'HTML作成
	%>
	<table WIDTH="385px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	 bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<tr>
		<td width="80px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>銀行コード</font></td>
		<td nowrap height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidGinkoCd") %></label>  
			<input type="hidden" name=hidGinkoCd value="<% = Request("hidGinkoCd") %>"></td></tr>
	<tr>
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>銀行名称</font></td>    
	    <td nowrap height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidGinkoNm") %></label>  
			<input type="hidden" name="hidGinkoNm" value="<% = Request("hidGinkoNm") %>"></td></tr>
	<tr>
	    <td bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>支店コード</font></td>
	    <td nowrap width="305px" height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidGinkoshitenCd") %></label>
			<input type="hidden" name=hidGinkoshitenCd value="<% = Request("hidGinkoshitenCd") %>"></td></tr>
	<tr>
	    <td bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>支店名称</font></td>
	    <td nowrap width="305px" height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidGinkoshitenNm") %></label>
			<input type="hidden" name=hidGinkoshitenNm value="<% = Request("hidGinkoshitenNm") %>"></td></tr>    	    		       
	</TABLE>
	<P>
	<TABLE align=center border=0 cellPadding=0 cellSpacing=2 width="340px">
	<tr>
		<TD align=center>
			<INPUT type="button" value="<% = agstrButtonname %>" style="HEIGHT: 25px; WIDTH: 110px"
			 onclick= "frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;frmKoushin.submit();" id=button1 name=button1></TD>
		<TD align=center>
			<INPUT type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id=button2 name=button2></TD>
	</TABLE></FORM></TD></TR>
	</TABLE>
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
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 東嶋
'************************************************************************

	afTourokuChk = true
	
	'データベース接続
	call cfConnectDatabase
	
	'データ重複チェック
	xStr ="Select 銀行CD,銀行支店CD from M_銀行支店"
	xStr = xStr & " where 銀行CD = " & Request("hidGinkoCd") & " and 銀行支店CD = " & Request("hidGinkoshitenCd")
	objRS.Open xStr,objConn
	if objRS.EOF=false then
		afTourokuChk = false
		%>
		<BODY>
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%><TR align=center><TD NOWRAP align=center>
			<CENTER><FONT color=red size=4><STRONG>銀行支店コード「<% = Request("hidGinkoshitenCd") %>」はすでに登録済みです</STRONG></FONT>
			<P>
			<FORM action="meisai.asp" method="post" target="fraMeisai" id=form1 name=form1>
				<input type="hidden" name="hidPhase" value="3">
				<input type="hidden" name="hidGinkoCd" value="<% = Request("hidGinkoCd") %>">
				<input type="hidden" name="hidGinkoshitenCd" value="<% = Request("hidGinkoshitenCd") %>">
				<input type="hidden" name="hidGinkoshitenNm" value="<% = Request("hidGinkoshitenNm") %>">
				<INPUT type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id=reset1 name=reset1></FORM></CENTER></TD></TR>
			</TABLE>
		</BODY>
		</HTML>
		<%
	end if
	'データベース接続解除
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
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 東嶋
'************************************************************************

	afKoushinChk = true

	'データベース接続
	call cfConnectDatabase
	
	'データ削除チェック
	xStr ="Select 銀行CD,銀行支店CD from M_銀行支店"
	xStr = xStr & " where 銀行CD = " & Request("hidGinkoCd") & " and 銀行支店CD = " & Request("hidGinkoshitenCd")
	objRS.Open xStr,objConn
	if objRS.EOF then
		afKoushinChk = false
		%>
		<BODY>
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
			<TR align=center>
				<TD NOWRAP align=center>
				<CENTER>
					<FONT color=red size=4><STRONG>銀行支店コード「<% = Request("hidGinkoshitenCd") %>」は、ユーザにより<BR>
				すでにデータが削除されています</STRONG></FONT>	</CENTER></TD></TR>
			</TABLE>
			</BODY>
		</HTML>
		<%
	end if
	
	'データベース接続解除
	call cfCloseDatabase
end function
%>

