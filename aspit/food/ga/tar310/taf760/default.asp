<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : degfault.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2008/10/30 Ver 8.10.30 新規作成 by 北原
'*  　　　　　　　: 2011/08/19 Rev 11.8.19 新売上管理対応  by 橋本
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common_t/include_ForOld.asp"-->
<%	'新系互換のための共通JavaScript読み込み
	Call csIncludeCommonJavascriptHtmlHeader_ForOld()
%>
<html>
<!--Revision 11.8.19 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>取込エラーメニュー一覧</title>

</head>

<script language="javascript">
<!--
	history.forward(); 
//-->
</script>


<%
	SESSION("PROCID") = "TAF760"
	'メイン
	call Main
	
Sub Main()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	%>
	<frameset rows="155px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,700px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="0px">
		</frameset>
		<frameset cols="230px,*" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--明細部分のファイル指定(下左)-->
			<frame name="fraList" scrolling="no" src="../../null.asp" marginheight="5px" marginwidth="5px">		
			<!--明細部分のファイル指定(下右)-->
			<frame name="fraMeisai" scrolling="auto" src="../../null.asp" marginheight="5px" marginwidth="5px">
		</frameset>	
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
