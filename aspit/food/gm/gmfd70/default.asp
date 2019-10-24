<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名      : default.asp
'*  版数            : 001
'*  機能概要        : 初期画面を表示
'*  備考            :
'*  更新履歴        : 新規作成
'*          　　  　: Rev 12.5.25 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<!-- Revision 12.5.25 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>店舗実施メニュー選択マスタ</title>
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<%
	SESSION("PROCID") = "GMFD70"
	'メイン
	call asMain
	
Sub asMain()
Dim apstrLeftFrameRows
Dim apstrfraCommandSrc
Const MENU_MODE="menu"
Const TENPO_MODE="tenpo"

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	if Request("type") = TENPO_MODE then
		apstrLeftFrameRows = "*,210px"
		apstrfraCommandSrc = "command.asp?type=tenpo"
	else
		apstrLeftFrameRows = "*,240px"
		apstrfraCommandSrc = "command.asp?type=menu"
	end if
	%>

<frameset cols="295px,*" frameborder="YES" border="1" FRAMESPACING="1" rows="*"> 
	<frameset rows="<% =apstrLeftFrameRows %>" frameborder="YES" border="1" FRAMESPACING="1" cols="*">
		<!--リスト部分のファイル指定(左上)-->
		<frame name="fraList" scrolling="auto" src="../null.asp" MARGINHEIGHT="5px" MARGINWIDTH="5px">
		<!--絞り込み部分のファイル指定(左下)-->
		<frame name="fraShiborikomi" scrolling="no" src="../null.asp" MARGINHEIGHT="5px" MARGINWIDTH="5px">
	</frameset>
	<frameset rows="55px,*" frameborder="YES" border="1" FRAMESPACING="1" cols="*">
		<frameset cols="*,190px" frameborder="YES" border="1" FRAMESPACING="1" rows="*"> 
			<!--タイトル部分のファイル指定(上中)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" MARGINHEIGHT="5px" MARGINWIDTH="5px">
			<!--コマンドボタン部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="<% =apstrfraCommandSrc %>" MARGINHEIGHT="5px" MARGINWIDTH="5px">
		</frameset>
		<!--明細部分のファイル指定(右下)-->
		<frame name="fraMeisai" scrolling="auto" src="../null.asp" MARGINHEIGHT="5px" MARGINWIDTH="5px">
	</frameset>
</frameset>

<!--フレームが使用できないブラウザでの処理-->
<noframes>
	<body>
		<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。</p>
	</body>
</noframes>
</html>
	<%
end sub
%>
