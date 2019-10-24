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
'	ファイル名		: default.asp
'	版数			: 1.0.0
'	機能概要		: 初期画面を表示
'	備考			:
'	更新履歴		: 2006/12/26 Rev 6.12.27 新規作成 by 安倍
'*					: 2007/06/18 Rev7.6.18 オーダーブックA4版レイアウト変更 by 安倍
'*             　　 : 2010/05/10 Rev10.5.10 SVF化対応 by 宮本
'*          　    　: 2012/06/05 Rev 12.6.5 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*******************************************************************************
%>

<html>
<!-- Revision 12.6.5 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>オーダブック作成支援</title>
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
	Dim xPhase

	' セッション値を設定
	Call cfSessionSet
	' セッションチェック
	If Not cfSessionChk Then Exit Sub
	' ユーザ使用制限チェック
	Call csCheckUseFunction(SESSION("PROCID"))

	xPhase = Request("hidPhase")
	If Trim(CStr(xPhase)) = "" Then
		xPhase = 0
	End If
%>
<frameset rows="390px,*" cols="*" frameborder="YES" border="1" framespacing="1">
	<frameset rows="*" cols="*,750px,100px" frameborder="YES" border="1" framespacing="1">
		<frame name="fraTitle" scrolling="no" marginheight="5px" marginwidth="5px" src="title.asp">
		<frame name="fraSearch" scrolling="no" marginheight="5px" marginwidth="5px" src="../null.asp">
		<frame name="fraCommand" scrolling="no" marginheight="5px" marginwidth="5px" src="command.asp?hidPhase=<%=xPhase%>">
	</frameset>
	<frame name="fraMeisai" scrolling="auto" marginheight="5px" marginwidth="5px" src="../null.asp">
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

