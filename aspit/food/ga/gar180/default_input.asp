<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名	: default_input.asp
'*  版数		: 001
'*  機能概要	: フレーム分割(他PGからの遷移用)
'*  備考		:
'*  更新履歴	: 2001/10/11 Ver 001 版数を001とする  by 中本
'*				: 2010/03/11 Ver 002 ｼﾞｰｻﾞｰSVR機能追加 by 鈴木
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<script Language="JavaScript">
<!--

// ブラウザの戻るボタンを無効化
history.forward();

// プレビューボタンの自動押下処理
function asjAutoLoad(){
	if ((fraCommand.imgPreview == undefined) || (fraKensaku.frmKensaku == undefined)) {
		return
	}
	fraCommand.imgPreview.onclick();
}

-->
</script>
<title>予算実績表（日別）</title>
</head>
<%
	SESSION("PROCID") = "GAR180"
	'メイン
	Call asMain
	
Sub asMain()

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
%>
<frameset rows="210px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<frameset cols="*,480px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" marginheight="5px" marginwidth="5px" src="title.asp">
		<!--検索部分のファイル指定(上中)-->
		<frame name="fraKensaku" scrolling="no" marginheight="5px" marginwidth="5px" src="kensaku.asp?hidPhase=1&hidTenpoCd=<%=Request("hidTenpoCd")%>&hidNendo=<%=Request("hidNendo")%>&hidUriage=<%=Request("hidUriage")%>&hidDay=<%=request("hidDay") %>">
		<!--コマンド部分のファイル指定(上右)-->
		<frame name="fraCommand" scrolling="no" marginheight="5px" marginwidth="5px" src="command_input.asp">
	</frameset>
	<!--ﾌﾟﾚﾋﾞｭｰ部分のファイル指定(上中)-->
	<frame name="fraMeisai" scrolling="no" marginheight="5px" marginwidth="5px" src="../null.asp">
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
