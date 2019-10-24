<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名      : default.asp
'*  版数            : 001
'*  機能概要        : FDB商品情報ｱｯﾌﾟﾛｰﾄﾞ
'*  備考            :
'*  更新履歴        : 2009/11/18  新規作成　by 橋本
'*					: 2010/09/09  Rev 10.9.9 CSV項目追加　by 神田
'*                  : Rev 12.10.1 品質230対応(既存バグ修正) by 田坂
'*                  : Rev 12.11.9  情報公開可能年月日を考慮してしまう不具合を修正 by 田坂
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->

<html>
<!-- Revision 12.11.9 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>商品情報ｱｯﾌﾟﾛｰﾄﾞ</title>

<script type="text/javascript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

-->
</script>
</head>

<%
	SESSION("PROCID") = "FMF120"
	'メイン
	call Main
	
Sub Main()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub

	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))

%>
<frameset rows="80px,*" frameborder="YES" border="1" FRAMESPACING="1" rows="*"> 
	<frameset cols="*,250px" frameborder="YES" border="1" FRAMESPACING="1" cols="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
		<!--コマンド部分のファイル指定(上右)-->
		<frame name="fraCommand" scrolling="no" src="command.asp?" marginheight="5px" marginwidth="5px">
	</frameset>
	<frameset>
		<!--明細のファイル指定(下)-->
		<frame name="fraMeisai" scrolling="auto" src="meisai.asp?" marginheight="5px" marginwidth="5px">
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
