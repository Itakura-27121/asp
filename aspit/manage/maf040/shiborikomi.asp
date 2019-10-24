<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : Shiborikomi.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2003/03/11 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MA_MASTER_STYLESHEET %>">
</head>
<!--HTML本文開始-->
<BODY>
<CENTER>
<FORM action="javascript:void(0)" method=POST name=frmShiborikomi>
<table WIDTH="240px" height=20px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
<TR bgcolor=<% = MASTER_TABLE_TITLE %>>
<TD ALIGN="center"><FONT color=white>オブジェクト絞りこみ条件</FONT></TD>
</TR>
</TABLE>
<table WIDTH="240px" height=20px BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<TR>
		<TD NOWRAP WIDTH=55px bgcolor=<% = MASTER_TABLE_TITLE %> align=center>
		<FONT color=white>区分</FONT>
		</TD>
		<td nowrap width="180px" bgcolor="<% = MASTER_TABLE_FIELD %>">
		<select size="1" name="lstOKubun" style="WIDTH:175px">
		<option value="" selected>選択なし</option>
		<option value="T">[T]able：ﾃｰﾌﾞﾙ</option>
		<option value="F">[F]unction：ﾌｧﾝｸｼｮﾝ(関数)</option>
		<option value="V">[V]iew：ﾋﾞｭｰ</option>
		<option value="TR">[TR]igger：ﾄﾘｶﾞ</option>
		<option value="P">[P]rocedure：ﾌﾟﾛｼｰｼﾞｬ</option>
		<option value="I">[I]ndex：ｲﾝﾃﾞｯｸｽ</option>
		</select>
		</td>
	</TR>
	<TR>
		<TD NOWRAP WIDTH=55px bgcolor=<% = MASTER_TABLE_TITLE %> align=center>
		<FONT color=white>名称</FONT>
		</TD>
		<TD NOWRAP bgcolor=<% = MASTER_TABLE_FIELD %>>
		＊<INPUT type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 120px">＊
		</TD>
	</TR>
	<TR>
		<TD NOWRAP WIDTH=55px bgcolor=<% = MASTER_TABLE_TITLE %> align=center>
		<FONT color=white>選択</FONT>
		</TD>
		<TD NOWRAP bgcolor=<% = MASTER_TABLE_FIELD %>>
		<input type=radio name="rdoSentaku" value="9" checked 
		onclick="document.frmShiborikomi.hidSentaku.value = 9">全て
		<input type=radio name="rdoSentaku" value="1" 
		onclick="document.frmShiborikomi.hidSentaku.value = 1">選択
		<input type=radio name="rdoSentaku" value="0" 
		onclick="document.frmShiborikomi.hidSentaku.value = 0">未選択
		<input type=hidden name="hidSentaku" value="9">
		</TD>
	</TR>
</TABLE>
</FORM>
</CENTER>
</BODY>
</HTML>