<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 21.12.3 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 仕入先別推移表：フレームを表示
'*  備考        :
'*  更新履歴    : 2001/03/29 Ver 001 ?A???d001?A?・?e  by ???I
'*              : 2001/04/17 Ver 002 METAA，T?I?E?u?I?X?@by ?N?c
'*              : 2002/02/12 Rev1.1.0 レスポンス改善
'*              : 2002/04/24 Rev 1.2.0 ①DLL名の定数化②帳票作成処理開始ﾒｯｾｰｼﾞ表示  by 中本
'*              : 2003/10/24 Rev 3.10.24 部門別対応  by 山村
'*              : 2006/06/28 Rev 6.6.28 自社仕入先CD対応 by 安倍
'*              : 2009/02/17 Ver 9.2.17 イートアンド対応 by 北原
'*              : 2010/04/06 Ver 10.4.6 SVF帳票対応 by 樋野
'*              : Rev 21.12.3  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6&32 by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--

	//ブラウザの戻るボタンを無効化
	history.forward();
	
-->
</script>
<title>仕入先別推移表</title>
</head>

<%

	SESSION("PROCID") = "GSR100"	
	
	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub

	' 本画面のユーザによる使用制限チェック
	Call csCheckUseFunction(SESSION("PROCID"))
	%>
	<frameset rows="200px,*" frameborder="yes" border="1" framespacing="1" cols="*"> 
		<frameset cols="*,480px,100px" frameborder="yes" border="1" framespacing="1" rows="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="../gsr100/title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="no" src="../gsr100/list.asp" marginheight="0px" marginwidth="5px">
			<!--コマンドボタン部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
		</frameset>
			<!--明細部分のファイル指定(下)-->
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
