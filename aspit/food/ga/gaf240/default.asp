<%@ Language=VBScript %>
<% Option Explicit %>
<%
'*************************************************************
'  Revision 8.3.4 2008/03/04 by 大庭
'*************************************************************
%>
<%
'************************************************************************
'*  ファイル名	: default.asp
'*  版数			: 001
'*  機能概要		: フレーム
'*  備考			:
'*  更新履歴　　	: 2001/10/23 Ver 001 版数を001とする  by 高松
'*  更新履歴		: 2002/05/01 Rev 1.1.0 年度の取得関数変更  by 宮城
'*			    	: 2002/05/30 Rev 1.1.0 年度の取得部分変更  by 中本
'*				    : 2008/03/04 Rev 8.3.4 値引予算対応  by 大庭
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<!--Revision 8.3.4 2008/03/04 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<title>売上月別予算入力</title>
</head>

<%
	
	SESSION("PROCID") = "GAF240"
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	%>
	<frameset rows="167px,1px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="400px,*,110px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--ﾌﾟﾚﾋﾞｭｰ部分のファイル指定(上中)-->
		<frame name="fraNUll" src="../null.asp"  scrolling="no" marginheight="0px" marginwidth="0px">
		<frameset rows="53px,*" frameborder="no" border="0" framespacing="0" cols="*">
			<frame name="fraMidashi" src="../null.asp"  scrolling="auto" marginwidth="5px" noresize>
			<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight="0px" marginwidth="5px">	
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
