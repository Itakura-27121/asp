<%@ Language=VBScript %>
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2000/12/01 Ver 001 版数を001とする  by山本
'*  　　　　　　　: 2004/06/25 Ver 4.6.25 部門名表示対応  by toho大森
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<!--Revision 4.6.25 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>受注照会(明細)</title>

</head>

<%
	SESSION("PROCID") = "GJF030"	'Insert 2001/03/16(Fri) By Yamaguchi.
	'メイン
	call Main
	
Sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<frameset cols="*" frameborder="YES" border="1" framespacing="0" rows="100%,*"> 
		<!--明細部分のファイル指定(下)-->
		<frame name="RptFrame" scrolling="auto" noresize src="crw.asp?hidChkValue=<%=request("chkSyoukai")%>&amp;hidHattyubi=<%=request("hidHattyubi")%>&amp;hidSelectKigyoCd=<%=request("hidSelectKigyoCd")%>&amp;hidKigyouNm=<%=request("hidKigyouNm")%>">
	</frameset>
	<!--フレームが使用できないブラウザでの処理-->
	<noframes>
	<body>
	<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。
	</body>
	</noframes>
	</html>
	<%
end sub
%>
