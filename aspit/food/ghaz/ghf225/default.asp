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
'*  ファイル名	    : default.asp
'*  版数			: 001
'*  機能概要		: フレーム分割
'*  備考			:
'*  更新履歴		: Rev 12.5.17 新規作成（イートアンド専用画面）by 土井
'************************************************************************
%>

<html>
<!-- Revision 12.5.17 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>発注データアップロード</title>
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<%
	SESSION("PROCID") = "GHF225"	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))

	%>
		<frameset id="fraParent" rows="160px,*" frameborder="YES" border="1" framespacing="1" cols="*">
			<frameset cols="*,430px,100px" frameborder="YES" border="1" framespacing="1" cols="*">
				<!--タイトル部分のファイル指定(上左)-->
				<frame name="fraTitle" scrolling="no" src="../ghf220/title.asp" marginheight="5px" marginwidth="5px">
				<!--検索部分のファイル指定(上中)-->
				<frame name="fraList" scrolling="no" src="../ghf220/list.asp" marginheight="5px" marginwidth="5px">
				<!--コマンド部分のファイル指定(上右)-->
				<frame name="fraCommand" scrolling="no" src="../ghf220/command.asp" marginheight="5px" marginwidth="5px">
			</frameset>
			<!--明細部分のファイル指定(下)-->
				<frame name="fraMeisai" noresize src="../null.asp" marginheight="5px" marginwidth="5px">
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
