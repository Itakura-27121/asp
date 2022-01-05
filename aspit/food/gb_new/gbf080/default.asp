<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 22.1.4 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*	ファイル名	: default.asp
'*  機能概要		: 初期画面表示
'*  備考			:
'*  更新履歴		: 2001/10/04 Ver 001 版数を001とする  by 山村
'*  更新履歴		: 2002/01/07 Ver 002 起動元判断追加  by 宮城
'*  　　　　		: 2002/04/26 Rev 1.3.0 年月の初期表示変更  by 中本
'*  　　　　		: 2004/08/24 Rev 4.8.24 社員・PAを別々に締めれるように変更  by 山村
'*  　　　　		: 2005/04/22 Rev 5.4.22 FC対応  by 元野
'*  　　　　		: 2007/03/01 Rev 7.3.1 ﾕｰｻﾞ使用可否ﾁｪｯｸ追加,ﾛｸﾞ出力対応  by 山村
'*                  : 2009/01/14 Rev 9.1.14 勤怠エラーが出た場合のﾒｯｾｰｼﾞ追加　by 東嶋
'*                  : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>勤怠締</title>
</head>
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>

<%
	SESSION("PROCID") = "GBF080"	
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
	<frameset rows="145px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,420px,105px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--ﾍｯﾀﾞｰ部指定(中)-->
			<frame name="fraSearch" scrolling="no" src="search.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--明細部指定(下)-->
		<frame name="fraList" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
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
