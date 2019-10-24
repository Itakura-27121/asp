<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : title.asp
'*  版数　　　　　: 002
'*  機能概要　　　: タイトル画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/01/09 Ver 001 版数を001とする  by 中本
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
	<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
</head>

<SCRIPT Language="JavaScript">
	<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
		
	var SubWin
	//ウインドウを開く・データセット
	function asOpenWin(xVal1,xVal2,xVal3,xVal4,xVal5,xVal6,xVal7,xVal8,xVal9,xVal10)
	{
		SubWin = window.open("../ggf140/crw.asp" +
				 "?hidTaisyoYM=" + xVal1 + 
				 "&hidKensakuJoken=" + xVal2 + 
				 "&hidTenpoCd=" + xVal3 + 
				 "&hidBumonCd=" + xVal4 + 
				 "&hidDaiBunruiCd=" + xVal5 + 
				 "&hidCyuBunruiCd=" + xVal6 +
				 "&hidSyokuzaiCd=" + xVal7 +
				 "&hidTenpoKbn=" + xVal8 + 
				 "&hidYM_Getsudo=" + xVal9 + 
				 "&hidKigyoCd=" + xVal10 
				 ,"SubWin2"
				 ,"toolbar=no,menubar=no,'width=800px','height=600px',scrollbar=no,status=no,location=no,resizable=yes");
	}
	
	//ウインドウを閉じる
	function asWindowChk()
	{
		if (SubWin==null){
			return true;
		}
		if (SubWin.closed){
			return true;
		}else{
			SubWin.close();
		}
	}	
	
	//ウィンドウを更新する
	function asWindowReload()
	{
		SubWin.location.reload(true);
	}
	-->
</SCRIPT>

<body>
	<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 HEIGHT="45px">
		<TR>
			<TD NOWRAP width=175px valign=top >
			<!--タイトル画像-->
			<img SRC="images/ggf140.gif" WIDTH="180" HEIGHT="40">
			</TD>
		</TR>
	</TABLE>
	<TABLE BORDER="1" CELLSPACING="1" CELLPADDING="2" 
						bordercolor=<% = GG_TABLE_BORDERCOLOR %> 
						bordercolordark=<% = GG_TABLE_BORDERCOLORDARK %> 
						bordercolorlight=<% = GG_TABLE_BORDERCOLORLIGHT %>>
		<TR>
			<TD bgcolor="<% = GG_TABLE_TITLE %>" width=60px height=12px NOWRAP>
				<font color="white">USER</font></TD>
			<TD bgcolor="<% = GG_TABLE_FIELD %>" height=12px NOWRAP>
				<% = Session("LogonID") %></TD>
		</TR>
		<TR>
			<TD bgcolor="<% = GG_TABLE_TITLE %>" width=60px height=12px nowrap>
				<font color="white">企業名</font></TD>
			<TD colspan="3" NOWRAP bgcolor="<% = GG_TABLE_FIELD %>" height=12px>
				<% = Session("wk_ComName") %></TD>
		</TR>
		<TR>

			<TD bgcolor="<% = GG_TABLE_TITLE %>" width="45px" height="12px" NOWRAP>
				<font color="white">店舗名</font></TD>
			<TD NOWRAP bgcolor="<% = GG_TABLE_FIELD %>" height="12px">
				<% = Session("wk_BrcName") %></TD>
		</TR>
	</TABLE>
</body>
</html>

