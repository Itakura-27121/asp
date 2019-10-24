<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名      : pop_default.asp
'*  版数            : 001
'*  機能概要        : お客様情報メンテナンス
'*  備考            :
'*  更新履歴　　  　: 2010/11/08 Rev 10.11.8 新規作成  by 神田
'*　　　　　　　    : 2011/04/27 Rev 11.4.27 型エラー対応 by M.Iiduka
'*　　　　　　　    : 2011/08/24 Rev 11.8.24 銀行支店がなくなった場合の対応 by M.Iiduka
'************************************************************************

'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../food/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/putlog.asp"-->
<!--#INCLUDE FILE="../portal/common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>お客様情報メンテナンス</title>
</head>

<script Language="JavaScript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();
-->
</script>

<%

	SESSION("PROCID") = "MNT"
	'メイン
	Call asMain
	
Sub asMain()
	
	'セッションの値設定
	Call cfSessionSet

	'セッションチェック
	If Not cfPortalSessionChk Then Exit Sub
	
%>
<frameset frameborder="0" border="0" framespacing="1">
	<frame name="fraMeisai" src="pop_meisai.asp?hidUserDataFlg=<%=Request("hidUserDataFlg")%>" scrolling="auto">
</frameset>
<!--フレームが使用できないブラウザでの処理-->
<noframes>
<body>
<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。
</body>
</noframes>
</html>

<%
End Sub
%>
