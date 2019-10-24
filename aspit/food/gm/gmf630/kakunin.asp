<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kakunin.asp
'*  版数　　　　　: 1.0.0
'*  機能概要　　　: 得意先マスタのデータ更新を確認
'*  備考　　　　　:
'*  更新履歴　　　: 2001/09/26 Ver 1.0.0 版数を001とする  by 志藤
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
'*  更新履歴　: 2001/09/26 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************
Dim apstrTemp_hid
Dim apstrTemp_hyoji

	'HTML作成
	%>
	<table WIDTH="385px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	 bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<TR>
	    <TD width=80px bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>得意先コード</FONT></TD>
	    <TD width=305px noWrap height=27px bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<% = Request("hidTokuisakiCd") %>
			<INPUT type="hidden" name=hidTokuisakiCd value="<% = Request("hidTokuisakiCd") %>"></TD></TR>
	<TR>
	    <TD bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>得意先名称</FONT></TD>
	    <TD noWrap height=27px bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<% = Request("hidTokuisakiNm") %>
			<INPUT type="hidden" name=hidTokuisakiNm value="<% = Request("hidTokuisakiNm") %>"></TD></TR>
	<TR>
	    <TD bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>部署名</FONT></TD>
	    <TD noWrap height=27px bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<% = Request("hidBusyoNm") %>
			<INPUT type="hidden" name=hidBusyoNm value="<% = Request("hidBusyoNm") %>"></TD></TR>
	<TR>
	    <TD bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>氏名</FONT></TD>
	    <TD noWrap height=27px bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<% = Request("hidNm") %>
			<INPUT type="hidden" name=hidNm value="<% = Request("hidNm") %>"></TD></TR>
	<TR>
	    <TD bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>郵便番号</FONT></TD>
	    <TD noWrap height=27px bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<% = Request("hidYubin") %>
			<INPUT type="hidden" name=hidYubin value="<% = Request("hidYubin") %>"></TD></TR>
	<TR>
	    <TD bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>住所1</FONT></TD>
	    <TD noWrap height=27px bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<% = Request("hidAddress1") %>
			<INPUT type="hidden" name=hidAddress1 value="<% = Request("hidAddress1") %>"></TD></TR>
	<TR>
	    <TD bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>住所2</FONT></TD>
	    <TD noWrap height=27px bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<% = Request("hidAddress2") %>
			<INPUT type="hidden" name=hidAddress2 value="<% = Request("hidAddress2") %>"></TD></TR>
	<TR>
	    <TD bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>電話番号</FONT></TD>
	    <TD noWrap height=27px bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<% = Request("hidTel") %>
			<INPUT type="hidden" name=hidTel value="<% = Request("hidTel") %>"></TD></TR>
	<TR>
	    <TD bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>FAX番号</FONT></TD>
	    <TD noWrap height=27px bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<% = Request("hidFax") %>
			<INPUT type="hidden" name=hidFax value="<% = Request("hidFax") %>"></TD></TR>
	<TR>
	    <TD bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>ﾒｰﾙｱﾄﾞﾚｽ</FONT></TD>
	    <TD noWrap height=27px bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<% = Request("hidMailAdd") %>
			<INPUT type="hidden" name=hidMailAdd value="<% = Request("hidMailAdd") %>"></TD></TR>
	<%
	if Request("hidShimebi") = "" then
		apstrTemp_hid = 1
		apstrTemp_hyoji = 1
	else
		apstrTemp_hid = Request("hidShimebi")
		apstrTemp_hyoji = Request("hidShimebi")
		if apstrTemp_hyoji = "0" then
			apstrTemp_hyoji = "随時"
		end if
		if apstrTemp_hyoji = "99" then
			apstrTemp_hyoji = "月末"
		end if
	end if
	%>
	<TR>
	    <TD bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>締日</FONT></TD>
	    <TD noWrap height=27px bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<% = apstrTemp_hyoji %>
			<INPUT type="hidden" name=hidShimebi value="<% = apstrTemp_hid %>"></TD></TR>
	<%
	if Request("hidSite") = "" then
		apstrTemp_hid = 0
		apstrTemp_hyoji = "当月"
	else
		apstrTemp_hid = Request("hidSite")
		select case apstrTemp_hid
		case "0"
			apstrTemp_hyoji = "当月"
		case "1"
			apstrTemp_hyoji = "翌月"
		case "2"
			apstrTemp_hyoji = "翌々月"
		case else
			apstrTemp_hyoji = Request("hidSite") & "ヵ月後"
		end select
	end if
	%>
	<TR>
	    <TD bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>ｻｲﾄ</FONT></TD>
	    <TD noWrap height=27px bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<% = apstrTemp_hyoji %>
			<INPUT type="hidden" name=hidSite value="<% = apstrTemp_hid %>"></TD></TR>
	<%
	if Request("hidNyukinbi") = "" then
		apstrTemp_hid = 1
		apstrTemp_hyoji = 1
	else
		apstrTemp_hid = Request("hidNyukinbi")
		apstrTemp_hyoji = Request("hidNyukinbi")
		if apstrTemp_hyoji = "99" then
			apstrTemp_hyoji = "月末"
		end if
	end if
	%>
	<TR>
	    <TD bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>入金日</FONT></TD>
	    <TD noWrap height=27px bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<% = apstrTemp_hyoji %>
			<INPUT type="hidden" name=hidNyukinbi value="<% = apstrTemp_hid %>"></TD></TR>
	<%
	if Request("hidNyukinhou") = "" then
		apstrTemp_hid = 0
		apstrTemp_hyoji = "振込"
	else
		apstrTemp_hid = Request("hidNyukinhou")
		select case apstrTemp_hid
		case "0"
			apstrTemp_hyoji = "振込"
		case "1"
			apstrTemp_hyoji = "現金"
		case "2"
			apstrTemp_hyoji = "小切手"
		case "3"
			apstrTemp_hyoji = "手形"
		case "4"
			apstrTemp_hyoji = "相殺"
		end select
	end if
	%>
	<TR>
	    <TD bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>入金方法</FONT></TD>
	    <TD noWrap height=27px bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<% = apstrTemp_hyoji %>
			<INPUT type="hidden" name=hidNyukinhou value="<% = apstrTemp_hid %>"></TD></TR>
	</TABLE>
	<P>
	<TABLE align=center border=0 cellPadding=0 cellSpacing=2 width="340px">
	<tr>
		<TD align=center>
			<INPUT type="button" value="<% = agstrButtonname %>" style="HEIGHT: 25px; WIDTH: 110px"
			 onclick= "frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;frmKoushin.submit();"></TD>
		<TD align=center>
			<INPUT type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px"></TD>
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
'*  更新履歴　: 2001/09/26 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************

	afTourokuChk = true
	
	'データベース接続
	call cfConnectDatabase
	
	'データ重複チェック
	xStr = "Select 得意先CD from M_得意先 where 得意先CD = " & Request("hidTokuisakiCd")
	xStr = xStr & " and 企業CD = " & Session("wk_ComCD")
	objRS.Open xStr,objConn
	if objRS.EOF=false then
		afTourokuChk = false
		%>
		<BODY>
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%><TR align=center><TD NOWRAP align=center>
			<CENTER><FONT color=red ><STRONG>得意先コード「<% = Request("hidTokuisakiCd") %>」はすでに登録済みです</STRONG></FONT>
			<P>
			<FORM action="meisai.asp" method="post" target="fraMeisai" id=form1 name=form1>
				<INPUT type="hidden" name="hidPhase" value="3">
				<INPUT type="hidden" name=hidTokuisakiCd value="<% = Request("hidTokuisakiCd") %>">
				<INPUT type="hidden" name=hidTokuisakiNm value="<% = Request("hidTokuisakiNm") %>">
				<input type="hidden" name="hidBusyoNm" value="<% = Request("hidBusyoNm") %>">
				<input type="hidden" name="hidNm" value="<% = Request("hidNm") %>">
				<input type="hidden" name="hidYubin" value="<% = Request("hidYubin") %>">
				<input type="hidden" name="hidAddress1" value="<% = Request("hidAddress1") %>">
				<input type="hidden" name="hidAddress2" value="<% = Request("hidAddress2") %>">
				<input type="hidden" name="hidTel" value="<% = Request("hidTel") %>">
				<input type="hidden" name="hidFax" value="<% = Request("hidFax") %>">
				<input type="hidden" name="hidMailAdd" value="<% = Request("hidMailAdd") %>">
				<input type="hidden" name="hidShimebi" value="<% = Request("hidShimebi") %>">
				<input type="hidden" name="hidSite" value="<% = Request("hidSite") %>">
				<input type="hidden" name="hidNyukinbi" value="<% = Request("hidNyukinbi") %>">
				<input type="hidden" name="hidNyukinhou" value="<% = Request("hidNyukinhou") %>">
				<INPUT type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px"></FORM></CENTER></TD></TR>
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
'*  更新履歴　: 2001/09/26 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************

	afKoushinChk = true

	'データベース接続
	call cfConnectDatabase
	
	'データ削除チェック
	xStr = "Select 得意先CD from M_得意先 where 得意先CD = " & Request("hidTokuisakiCd")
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
					<FONT color=red ><STRONG>得意先コード「<% = Request("hidTokuisakiCd") %>」は、ユーザにより<BR>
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

