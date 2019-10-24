<%@ Language=VBScript %><% Option Explicit %>
<!-- Revision 18.11.12 default.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*	ファイル名	: default.asp
'*  版数			: 001
'*  機能概要		: 初期画面表示
'*  備考			:
'*  更新履歴		: 2002/08/27 Ver 001 版数を001とする  by 山村
'*  　　　　		: 2004/06/28 Ver 4.6.28 部門名表示対応  by toho大森
'*  　　　　		: 2006/12/08 Ver 6.12.8 新規分,発注分も出力できるように変更  by 山村
'*                  : 2010/03/21 Ver 10.3.21 SVF化 by M.Iiduka
'*                  : 2010/04/23 Ver 10.4.23 型変換エラーバグ対応 by M.Iiduka
'*                  : Rev 15.7.8 伝票番号指定時に調整伝票が出力対象となる不具合対応 by 高木
'*                  :            本番との差異を反映（meisai.asp  Ver 10.4.23分??） by 高木
'*                  : Rev 18.11.12 【保守対応】返品_納品明細書　タイムアウトエラー対応(help-3391) by tamura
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
//-->
</script>
<title>納品/返品明細書</title>
</head>

<%
	SESSION("PROCID") = "GSR140"	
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
	<frameset rows="160px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,420px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--明細部分のファイル指定(下)-->
		<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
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
