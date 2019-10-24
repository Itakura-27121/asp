<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kakunin.asp
'*  版数　　　　　: 2.0.0
'*  機能概要　　　: 部署マスタのデータ更新を確認
'*  備考　　　　　:
'*  更新履歴　　　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
'*  　　　　　　　: 2001/09/27 Ver 1.1.0 項目追加  by 林田
'*  　　　　　　　: 2002/01/15 Ver 2.0.0 項目追加  by にしむら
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
	Dim agstrJyoiNM			'部署上位名称

	'メイン
	call asMain
	
Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
'Ins Hayashida -S- 2001/09/27
	'部署上位コードを表示
	if Request("hidBusyoJyoiCd")="0" then
		agstrJyoiNM="ホール"
	else
		agstrJyoiNM="キッチン"
	end if
'Ins Hayashida -E- 2001/09/27

	Select case Request("hidPhase")
	case 7
	'削除
		%>
		<BODY>
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
			<TR align=center>
				<TD NOWRAP align=center>
				<FORM action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<P><CENTER><FONT color=red >以下の内容を削除しますか？</FONT></CENTER>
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
				<P><CENTER><FONT color=red >以下の内容を登録しますか？</FONT></CENTER>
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
				<P><CENTER><FONT color=red >以下の内容で更新しますか？</FONT></CENTER>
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
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************

	'HTML作成
	%>
	<table WIDTH="405px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	 bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>

	<!-- Ins Hayashida 2001/09/27 S -->
	<TR>
	    <TD width=100px bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>部署上位コード</FONT></TD>
	    <TD noWrap height=27px bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = agstrJyoiNM %></LABEL>
			<INPUT type="hidden" name=hidBusyoJyoiCd value="<% = Request("hidBusyoJyoiCd") %>"></TD></TR>
	<!-- Ins Hayashida 2001/09/27 E -->

	<TR>
	    <TD width=100px bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>部署コード</FONT></TD>
	    <TD noWrap height=27px bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = Request("hidBusyoCd") %></LABEL>
			<INPUT type="hidden" name=hidBusyoCd value="<% = Request("hidBusyoCd") %>"></TD></TR>
	<TR>
	    <TD bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>部署名称</FONT></TD>
	    <TD noWrap width=305px height=27px bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = Request("hidBusyoNm") %></LABEL>
			<INPUT type="hidden" name=hidBusyoNm value="<% = Request("hidBusyoNm") %>"></TD></TR>
	<TR>
	    <TD bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>標準生産性</FONT></TD>
	    <TD noWrap width=305px height=27px bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = Request("hidSeisansei") %></LABEL>
			<INPUT type="hidden" name=hidSeisansei value="<% = Request("hidSeisansei") %>"></TD></TR>
	<TR>
	    <TD bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>標準接客数</FONT></TD>
	    <TD noWrap width=305px height=27px bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = Request("hidSekkyakusu") %></LABEL>
			<INPUT type="hidden" name=hidSekkyakusu value="<% = Request("hidSekkyakusu") %>"></TD></TR>
	
	<!-- Ins-sta Rev 2.0.0 by にしむら -->
	<TR>
	    <TD width=100px bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>調整時間</FONT></TD>
	    <TD noWrap height=27px bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = Request("hidMentTimehh") %>時間
	    <% if Request("hidMentTimemm") = 0 then %>
			00分</LABEL>
		<% else %>
			<% =Request("hidMentTimemm") %>分</LABEL>
		<% end if %>
			<INPUT type="hidden" name=hidMentTimehh value="<% = Request("hidMentTimehh") %>">
			<INPUT type="hidden" name=hidMentTimemm value="<% = Request("hidMentTimemm") %>"></TD></TR>
	<TR>
	    <TD width=100px bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>調整方向</FONT></TD>
		<% if Request("hidMentDirect") = "0" then %>
		<TD noWrap height=27px bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL>前</LABEL>
		<% else %>
		<TD noWrap height=27px bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL>後</LABEL>
		<% end if %>
		<INPUT type="hidden" name=hidMentDirect value="<% = Request("hidMentDirect") %>"></TD></TR>
	<!-- Ins-end Rev 2.0.0 -->
	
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
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************

	afTourokuChk = true
	
	'データベース接続
	call cfConnectDatabase
	
	'データ重複チェック
	xStr = "Select 部署CD from M_部署 where 部署CD = " & Request("hidBusyoCd")
	xStr = xStr & " and 企業CD = " & Session("wk_ComCD")
	objRS.Open xStr,objConn
	if objRS.EOF=false then
		afTourokuChk = false
		%>
		<BODY>
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%><TR align=center><TD NOWRAP align=center>
			<CENTER><FONT color=red ><STRONG>部署コード「<% = Request("hidBusyoCd") %>」はすでに登録済みです</STRONG></FONT>
			<P>
			<FORM action="meisai.asp" method="post" target="fraMeisai" id=form1 name=form1>
				<INPUT type="hidden" name="hidPhase" value="3">
				<INPUT type="hidden" name=hidBusyoCd value="<% = Request("hidBusyoCd") %>">
				<INPUT type="hidden" name=hidBusyoNm value="<% = Request("hidBusyoNm") %>">
	<!-- Ins Hayashida 2001/09/27 S -->
				<input type="hidden" name="hidSeisansei" value="<% = Request("hidSeisansei") %>">
				<input type="hidden" name="hidSekkyakusu" value="<% = Request("hidSekkyakusu") %>">
				<input type="hidden" name="hidBusyoJyoiCd" value="<% = Request("hidBusyoJyoiCd") %>">
	<!-- Ins Hayashida 2001/09/27 E -->
	<!-- Ins-sta Rev 2.0.0 by にしむら -->
				<input type="hidden" name="hidMentTimehh" value="<% = Request("hidMentTimehh") %>">
				<input type="hidden" name="hidMentTimemm" value="<% = Request("hidMentTimemm") %>">
				<input type="hidden" name="hidMentDirect" value="<% = Request("hidMentDirect") %>">
	<!-- Ins-end Rev 2.0.0 -->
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
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************

	afKoushinChk = true

	'データベース接続
	call cfConnectDatabase
	
	'データ削除チェック
	xStr = "Select 部署CD from M_部署 where 部署CD = " & Request("hidBusyoCd")
	xStr = xStr & " and 企業CD = " & Session("wk_ComCD")
	objRS.Open xStr,objConn
	if objRS.EOF then
		afKoushinChk = false
		%>
		<BODY>
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
			<TR align=center>
				<TD NOWRAP align=center>
				<CENTER>
					<FONT color=red ><STRONG>部署コード「<% = Request("hidBusyoCd") %>」は、ユーザにより<BR>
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

