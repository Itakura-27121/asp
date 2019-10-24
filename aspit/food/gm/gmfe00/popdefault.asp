<%@ Language=VBScript %>
<% Option Explicit %>
<%
'*******************************************************************************
' Include
'*******************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp" -->
<%
'*******************************************************************************
'	ファイル名		: popdefault.asp
'	版数			: 1.0.0
'	機能概要		: 初期画面を表示
'	備考			:
'	更新履歴		: 2007/01/10 Rev6.12.27 新規作成 by 安倍
'*******************************************************************************
%>

<html>
<!-- Revision 6.12.27 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>オーダブック反映詳細</title>
</head>

<script language="JavaScript">
<!--
	history.forward();
-->
</script>

<%
	SESSION("PROCID") = "GMFE00"
	Call asMain

Sub asMain()
	' セッション値を設定
	Call cfSessionSet
	' セッションチェック
	If Not cfSessionChk Then Exit Sub

%>
<frameset rows="250px,*" cols="*" frameborder="YES" border="1" framespacing="1">
	<frameset rows="*" cols="*,700px,100px" frameborder="YES" border="1" framespacing="1">
		<frame name="fraPopTitle" scrolling="no" marginheight="5px" marginwidth="5px" src="poptitle.asp?
			hidScreenPhase=1
			&hidSessionId=<%=Request("hidSessionId")%>
			&hidSakuseiJikan=<%=Request("hidSakuseiJikan")%>
			&hidKigyoCd=<%=Request("hidKigyoCd")%>
			&hidKensakuJyouken=<%=Request("hidKensakuJyouken")%>
			&hidKeyCd=<%=Request("hidKeyCd")%>
			&hidKeyNm=<%=Request("hidKeyNm")%>
			&hidHattyuBunruiCd=<%=Request("hidHattyuBunruiCd")%>
			&hidHattyuBunruiNm=<%=Request("hidHattyuBunruiNm")%>
			&hidSyokuzaiKensu=<%=Request("hidSyokuzaiKensu")%>
			&selPopHyoujiKensu=<%=Request("selPopHyoujiKensu")%>
			&chkSentaku=1">
		<frame name="fraPopSearch" scrolling="no" marginheight="5px" marginwidth="5px" src="popsearch.asp?
			hidSessionId=<%=Request("hidSessionId")%>
			&hidSakuseiJikan=<%=Request("hidSakuseiJikan")%>
			&hidKigyoCd=<%=Request("hidKigyoCd")%>
			&hidKensakuJyouken=<%=Request("hidKensakuJyouken")%>
			&hidKeyCd=<%=Request("hidKeyCd")%>
			&hidKeyNm=<%=Request("hidKeyNm")%>
			&hidHattyuBunruiCd=<%=Request("hidHattyuBunruiCd")%>
			&hidHattyuBunruiNm=<%=Request("hidHattyuBunruiNm")%>
			&hidSyokuzaiKensu=<%=Request("hidSyokuzaiKensu")%>
			&selPopHyoujiKensu=<%=Request("selPopHyoujiKensu")%>">
		<frame name="fraPopCommand" scrolling="no" marginheight="5px" marginwidth="5px" src="popcommand.asp?
			hidScreenPhase=1
			&hidSessionId=<%=Request("hidSessionId")%>
			&hidSakuseiJikan=<%=Request("hidSakuseiJikan")%>
			&hidKigyoCd=<%=Request("hidKigyoCd")%>
			&hidKensakuJyouken=<%=Request("hidKensakuJyouken")%>
			&hidKeyCd=<%=Request("hidKeyCd")%>
			&hidKeyNm=<%=Request("hidKeyNm")%>
			&hidHattyuBunruiCd=<%=Request("hidHattyuBunruiCd")%>
			&hidHattyuBunruiNm=<%=Request("hidHattyuBunruiNm")%>
			&hidSyokuzaiKensu=<%=Request("hidSyokuzaiKensu")%>
			&selPopHyoujiKensu=<%=Request("selPopHyoujiKensu")%>
			&chkSentaku=1">
	</frameset>
	<frame name="fraPopMeisai" scrolling="auto" marginheight="5px" marginwidth="5px" src="../null.asp">
</frameset>

<!-- フレームが使用できないブラウザでの処理 -->
<noframes>
	<body>
		<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。</p>
	</body>
</noframes>
</html>
<%
End Sub
%>

