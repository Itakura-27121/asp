<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 21.12.22 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : フレーム分割
'*  備考        :
'*  更新履歴    : 2001/02/13 Ver 001 ?A???d001?A?・?e  by ?c??
'*              : 2001/04/17 Ver 002 METAA，T?I?E?u?I?X?@by ?N?c
'*              : 2002/04/24 Rev 1.1.1 ①DLL名の定数化②帳票作成処理開始ﾒｯｾｰｼﾞ表示  by 中本
'*              : 2006/06/19 Ver 6.6.20 優先出力コード、表示順の追加、
'*              :                       処理単位でのステータスアップ追加、
'*              :                       WZ_操作監視履歴への出力追加 by T.Yoshimura
'*              : 2007/03/27 Rev 7.3.27 合計行表示対応, ActiveReport2化 by 安倍
'*              : 2010/03/30 Ver 006 SVF化 by 鈴木
'*              : 2012/01/20 Rev 12.01.20 支払区分による支払予定日調整機能追加 by 酒匂
'*              : Rev 21.12.22 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<script Language="JavaScript">
<!--

// ブラウザの戻るボタンを無効化
history.forward();
	
-->
</script>
<title>支払予定表</title>
</head>

<%
	SESSION("PROCID") = "GKR020"
	
	'メイン
	Call asMain
	
Sub asMain()

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction("GKR020")
	
%>
<frameset rows="122px,*" frameborder="yes" border="1" framespacing="1" cols="*"> 
	<frameset cols="*,463px,100px" frameborder="yes" border="1" framespacing="1" rows="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
		<!--検索部分のファイル指定(上中)-->
		<frame name="fraList" scrolling="no" src="list.asp" marginheight="5px" marginwidth="5px">
		<!--コマンドボタン部分のファイル指定(上右)-->
		<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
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
End Sub
%>
