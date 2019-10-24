<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名	: default.asp
'*  版数			: 001
'*  機能概要		: フレーム分割
'*  備考			:
'*  更新履歴		: 2001/05/07 Ver 001 版数を001とする  by 山村
'*  更新履歴		: 2001/12/13 Ver 002 相場品表示方法変更  by 宮城
'*  更新履歴		: 2001/12/18 Ver 003 食材IDをCSVに落とさないように  by 宮城
'*  更新履歴　　　　: 2001/12/20 Ver 004 アップロード使用可  by 宮城
'*  更新履歴　　　　: 2002/04/22 Ver 005 表示件数追加  by 宮城
'*  更新履歴　　　　: 2002/08/01 Ver 006 単価ｱﾝﾏｯﾁの条件追加  by 宮城
'*  更新履歴　	 　 : 2003/09/24 Rev 3.9.24 企業食材名称の制御 by 山村
'*  更新履歴		: 2011/02/01 Rev 11.2.1 食材ｱｯﾌﾟﾛｰﾄﾞの2重押下防止  by 土井
'*  更新履歴		: Rev 11.12.20 検索条件に取扱食材追加 by 田坂
'*  更新履歴		: Rev 12.8.19 コマンドﾎﾞﾀﾝ制御 by 山村
'************************************************************************
%>

<html>
<!-- Revision 12.8.19 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>業者食材一覧</title>
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<%
	SESSION("PROCID") = "GMF490"	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet

	' 画面の使用制限チェック
	call csCheckUseFunction(SESSION("PROCID"))
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	if Request("hidPhase")="1" then
	'業者企業食材マスタ
	%>
		<frameset rows="60px,*" frameborder="YES" border="1" framespacing="1" cols="*">
			<frameset cols="*,105px" frameborder="YES" border="1" framespacing="1" cols="*">
				<!--タイトル部分のファイル指定(上左)-->
				<frame name="fraTitle" scrolling="no" src="title.asp?hidCommandPhase=3" marginheight="5px" marginwidth="5px">
				<!--コマンド部分のファイル指定(上右)-->
				<frame name="fraCommand" scrolling="no" src="command.asp?hidCommandPhase=3" marginheight="5px" marginwidth="5px">
			</frameset>
			<!--一覧部分のファイル指定(中)-->
				<!--一覧部分のファイル指定(下)-->
				<frame name="fraList" noresize scrolling="auto" src="../gmf210/meisai.asp?hidID=<%=Request("hidID")%>&submitFlg=1&oldSyokuzaiCd=<%=Request("oldSyokuzaiCd")%>" marginheight="5px" marginwidth="5px">
			</frameset>
		</frameset>
	<%
	else
	'業者食材一覧
	%>
		<frameset rows="155px,*" frameborder="YES" border="1" framespacing="1" cols="*">
			<frameset cols="*,420px,105px" frameborder="YES" border="1" framespacing="1" cols="*">
				<!--タイトル部分のファイル指定(上左)-->
				<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
				<!--検索部分のファイル指定(上中)-->
				<frame name="fraSearch" scrolling="no" src="kensaku.asp" marginheight="10px" marginwidth="5px">
				<!--コマンド部分のファイル指定(上右)-->
				<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
			</frameset>
			<!--一覧部分のファイル指定(中)-->
				<!--一覧部分のファイル指定(下)-->
				<frame name="fraList" noresize scrolling="auto" src="../null.asp" marginheight="0px" marginwidth="0px">
			</frameset>
		</frameset>
	<%
	end if
	%>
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
