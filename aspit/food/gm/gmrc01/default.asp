<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ﾌｧｲﾙ名		    : default.asp
'*  版数			: 001
'*  機能概要		: フレーム
'*  備考	  		: FCジー機能
'*  更新履歴　　	: 2010/04/01 Rev10.4.1 新規作成 by 宮本
'*				    : 2012/12/21 Rev 12.12.21 帳票のポップアップ機能追加　by 渡邉
'************************************************************************
%>

<html>
<!-- Revision 12.12.21 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>

<title>配送確認カレンダ</title>
</head>

<%
	SESSION("PROCID") = "gmrc01"	
	'メイン
	call Main
	
Sub Main()

	'セッションの値設定
	call cfSessionSet
	'セッションチェック
	if not cfSessionChk then exit sub
	Call csCheckUseFunction("GMRC01")
	%>
	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="200px,*">
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,400px,100px">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="../gmrc00/title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="no" src="list.asp" marginheight="5px" marginwidth="5px">
			<!--コマンドボタン部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="../gmrc00/command.asp?hidProcID=<%=Request("hidProcID")%>" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--明細部分のファイル指定-->
		<frame name="fraMeisai" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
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
