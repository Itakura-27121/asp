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
'*  ファイル名　  : default.asp
'*  版数　　　　　: 1.0.0
'*  機能概要　　　: 初期画面を表示 
'*  備考　　　　　:
'*  更新履歴　　　: 2001/07/31 Ver 1.0.0 版数を001とする  by 志藤
'*  更新履歴　　　: 2006/04/13 Ver 6.4.13 gaf090と統合  by 山村
'*  　　　　　　　: 2008/04/13 Ver 8.4.13 ドライブレターはネットワーク接続したものを使用するように変更  by 山村
'*                : 2009/11/26 Rev.9.11.26 ネットワークドライブログ追加 by M.Iiduka
'*              　: 2010/01/14 Ver 10.1.14 BASPに変更 by M.Iiduka
'*                : 2010/05/21 Rev 10.5.21 2003サーバ移行対応 by M.Iiduka
'************************************************************************
%>

<html>
<!-- Revision 10.5.21 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>データアップロード/マスタダウンロード</title>
</head>

<%
	SESSION("PROCID") = "GAF060"	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	' 現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))
	%>
	<frameset rows="85px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,120px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--明細部分のファイル指定(下)-->
		<frameset rows="50%,*" frameborder="YES" border="1" framespacing="1" cols="*">
			<frame name="fraMeisai" scrolling="auto" src="sousin.asp" marginheight="5px" marginwidth="5px">
			<frame name="fraJushin" scrolling="auto" src="jyusin1.asp" marginheight="5px" marginwidth="5px"> 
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
<SCRIPT Language="JavaScript">
<!--
	history.forward();		//ブラウザの戻るボタンを無効化
-->
</SCRIPT>
