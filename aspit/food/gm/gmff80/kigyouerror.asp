<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../common/include.asp"-->
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</HEAD>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</SCRIPT>

<BODY>
	<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<TR align="center">
		<TD NOWRAP align="center">
			<CENTER>
			<% If Request("menuBtnFlag") Then%>
			<FONT color="red"><STRONG>企業マスタに設定がありません。</STRONG></FONT>
			<FORM action="../../menu/default.asp" method="POST" name="menu" target="_parent">
				<INPUT type="hidden" name="hidMenuType" value="<% = Session("WK_ComType") %>">
				<INPUT type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px">
			</FORM>
			<% Else %>
			<FONT color="red"><STRONG>選択可能な企業が存在しません。<BR>営業所を選び直して下さい。</STRONG></FONT>
			<% End If %>
			</CENTER>
		</TD>
	</TR>
	</TABLE>
	</FORM>
</BODY>
</HTML>
