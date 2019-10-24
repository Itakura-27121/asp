<!-- pop_pdf.asp Rev 11.6.16 -->

<%
'************************************************************************
'*  ファイル名　  : pop_pdf.asp
'*  版数　　　　　: 001
'*  機能概要　　　: PDF画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2011/06/16 Ver 001 版数を001とする by T.Yamamura
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>売上日報プレビュー</title>
</head>
<frameset rows="*" cols="*">
	<frame name="fraKensaku" scrolling="no" src="/temprdf/<%=Request("hidPdfName")%>">
</frameset>
</html>
