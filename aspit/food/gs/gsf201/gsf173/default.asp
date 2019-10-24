<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : default.asp
'*  版数            : 001
'*  機能概要        : 初期画面を表示
'*  備考            :
'*  更新履歴        : 2011/03/17 Rev 10.3.17 新規登録 by といの
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../gsf170/apcommon.asp"-->

<!-- Revision 11.3.17 -->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>仕入実績ダウンロード</title>
</head>

<script Language="JavaScript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();
-->
</script>

<%
	SESSION("PROCID") = "GSF173"
	'メイン
	Call asMain
	
Sub asMain()
	
	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'使用可能ユーザであるかどうかチェック
	If afNotDebug() Then
		Call csCheckUseFunction(SESSION("PROCID"))
	End If
	%>
<frameset rows="53px,*" frameborder="YES" border="1" FRAMESPACING="1" rows="*"> 
	<frameset cols="*,110px" frameborder="YES" border="1" FRAMESPACING="1" cols="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="../../gsf170/title.asp" MARGINHEIGHT="5px" MARGINWIDTH="5px">
		<!--コマンド部分のファイル指定(上右)-->
		<frame name="fraCommand" scrolling="no" src="../../gsf170/command.asp"  marginheight="5px" marginwidth="5px">
	</frameset>
	<frameset cols="580px,*" frameborder="YES" border="1" FRAMESPACING="1" cols="*">
		<!--検索部分のファイル指定(下左)-->
		<frame name="fraKensaku" scrolling="auto" src="../../gsf170/kensaku.asp" MARGINHEIGHT="5px" MARGINWIDTH="5px">
		<!--項目選択部分のファイル指定(下右)-->
		<frame name="fraDL" scrolling="auto" src="../../null.asp" MARGINHEIGHT="5px" MARGINWIDTH="5px">
	</frameset>
</frameset>

<!--フレームが使用できないブラウザでの処理-->
<noframes>
	<body>
		<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。</p>
	</body>
</noframes>
</html>
	<%
end sub
%>
