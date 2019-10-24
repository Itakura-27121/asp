<%@ LANGUAGE = VBSCRIPT %>
<%
'**********************************************************************
' program id   : カレンダーマスタ登録（月別）
'              : メッセージ処理ファイル
' FILE name    : Calendar2Message.asp
'**********************************************************************
%>

<LINK REL=stylesheet TYPE="text/css" HREF="../enquete.css">

<!-- #include file="./InitProc.inc" -->

<HTML>
<HEAD>
<TITLE>マスタメンテナンス</TITLE>
</HEAD>
<BODY>
	<CENTER>
	<FORM action="<%=Calendar2ContentInpURL%>" method="post" target="Calendar2ContentFrame">
		<H3><%= Session("Msg3") %></H3>
		<P>
<!--		<INPUT type="image" src="../Image/button/B0ok.gif" name="OK" border="0"> -->
		</P>
	</FORM>
	</CENTER>
</BODY>
</HTML>
