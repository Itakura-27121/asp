<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : title.asp
'*  版数　　　　　: 002
'*  機能概要　　　: タイトル画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/01/24 Ver 001 版数を001とする  by 林田
'*				 : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*				 : Rev 24.4.5 V2A9-1037 Fullstar 、チャットBOT埋め込み対応の件(help-11339) by 阿部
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
		<link rel="StyleSheet" type="text/css" href="<% = SELLING_STYLESHEET %>">
	</head>

    <!-- fullstar -->
    <script type="application/javascript" src="https://view.fullstar10.com/js/review.js"></script>
	<SCRIPT Language="JavaScript">
	    //チャットBOT
	    (function (c, n, s) {
	        if (c[n] === void 0) {c['ULObject'] = n;
	            c[n] = c[n] || function () {(c[n].q = c[n].q || []).push(arguments)};
	            c[n].l = 1 * new Date();var e = document.createElement('script');
	            e.async = 1;e.src = s + "/chatbot.js";
	            var t = document.getElementsByTagName('script')[0];t.parentNode.insertBefore(e, t);}
	    })(window, 'ul_widget', 'https://support-widget.userlocal.jp');
	    ul_widget('init', { 'id': '8b8f9609164a451eb206', 'lg_id': '' });

	    //fullstar
	    function asFullstar(){
	        fs.clear();fs.show("48452144-e98c-4903-af9c-43ec1ca8c41a", "ユーザーのUUID", { company_name: "ユーザーの会社名", user_name: "ユーザーの氏名", user_email: "ユーザーのEmail", plan_name: "ユーザーのプラン名", tags: "" });fs.tracking();fs.survey();fs.guide();fs.checklist();fs.tooltip();
	    }

	    asFullstar();

		<!--
		//ブラウザの戻るボタンを無効化
		history.forward();
		-->
	</SCRIPT>

	<body>
		<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 HEIGHT="45px">
			<TR>
				<TD NOWRAP width=175px valign=top >
				<!--タイトル画像-->
				<img SRC="images/urikakesyokai_title.gif" WIDTH="180" HEIGHT="40">
				</TD>
			</TR>
		</TABLE>
		<TABLE BORDER="1" CELLSPACING="1" CELLPADDING="2" 
							bordercolor=<% = SELLING_TABLE_BORDERCOLOR %> 
							bordercolordark=<% = SELLING_TABLE_BORDERCOLORDARK %> 
							bordercolorlight=<% = SELLING_TABLE_BORDERCOLORLIGHT %>>

			<TR>
				<TD bgcolor="<% = SELLING_TABLE_TITLE %>" width=60px height=12px NOWRAP>
					<font color="white">USER</font>
				</TD>
				<TD bgcolor="<% = SELLING_TABLE_FIELD %>" height=12px NOWRAP>
					<% = Session("LogonID") %>
				</TD>
			</TR>

			<TR>
				<TD bgcolor="<% = SELLING_TABLE_TITLE %>" width=60px height=12px nowrap>
					<font color="white">企業名</font>
				</TD>
				<TD colspan="3" NOWRAP bgcolor="<% = SELLING_TABLE_FIELD %>" height=12px>
					<% = Session("wk_ComName") %>
				</TD>
			</TR>

		</TABLE>
	</body>
</html>

