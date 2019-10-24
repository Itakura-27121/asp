<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　: GBR100をコピー(FC対応)
'*  更新履歴　	  : 2005/04/4 Ver 1.0.0 by nishimura
'*                : 2008/01/11 Ver 8.1.11 新環境バグ対応＊asDisplayMsg追加 by 飯塚
'*                : 2009/06/12 Ver 9.6.12 複数店舗選択機能追加、閉店店舗非表示対応 by 大庭
'*                : 2010/2/24 Ver 10.2.24 帳票SVF対応、FCR・SVR対応 By 大庭
'*    　 　　　	  : Rev 12.3.19 新勤怠管理対応  by 土井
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
<!--Revision 12.3.19 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<title>勤怠集計表(部署)</title>
</head>

<%
	SESSION("PROCID") = "TBR101"	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'ユーザごとの画面呼び出し権限のチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	%>
	<frameset rows="190px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,510px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="../tbr100/title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--ﾌﾟﾚﾋﾞｭｰ部分のファイル指定(下)-->
		<frame name="fraPreview" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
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
