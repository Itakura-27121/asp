<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示(フレーム分割)
'*  備考　　　　　:
'*  更新履歴　　　: 2005/10/14 Rev 5.10.14 版数を001とする  by toho大森
'*  更新履歴　　　: 2005/11/15 Rev 5.11.15 更新日時追加対応  by 安倍
'*  更新履歴　　　: 2005/12/14 Rev 5.12.14 ピッキング日追加対応  by toho大森
'*  更新履歴　　　: 2008/07/30 Rev 8.7.30 数量⇒発注した数量を表示するよう修正 by M.Iiduka
'*  更新履歴　　　: 2008/08/18 Rev 8.8.18 数量⇒入数を考慮した数量、単位⇒在庫単位を表示するよう修正 by M.Iiduka
'*  更新履歴　	  : 2010/03/16 Rev 10.3.16 SVF化対応、閉店店舗対応 by 宮本
'*                : Rev 22.5.11 【保守対応】V2A9-374_卸在庫の画面遷移について(help-7811)  by 川上
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<!-- Revision 22.5.11 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>ピッキングリスト</title>
</head>
<script language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

-->
</script>
<%
	SESSION("PROCID") = "GHR240"
	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	%>
	<frameset rows="230px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,565px,100px" frameborder="YES" border="1" framespacing="1" rows="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="auto" src="list.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="15px" marginwidth="5px">
		</frameset>
		<!--明細部分のファイル指定(中)-->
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

