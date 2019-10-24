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
'*  ファイル名　  : default_input.asp
'*  版数　　　　　: 001
'*  機能概要	  : フレーム分割(他PGからの遷移用)
'*  備考　　　　　:
'*  更新履歴	　: 2010/03/12 Rev 10.3.12 新規作成  by 宮本
'************************************************************************
%>
<html>
<!-- Revision 10.3.12 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

// プレビューボタンの自動押下処理
function asjAutoLoad(){
	if ((fraCommand.imgPreview == undefined) || (fraKensaku.frmKensaku == undefined)) {
		return
	}
	fraCommand.imgPreview.onclick();
}

//-->
</script>
<title>予算実績表(月別)</title>
</head>

<%
	SESSION("PROCID") = "GAR213"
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
	<FRAMESET rows="205px,*" frameborder="YES" border="1" framespacing="1" cols="*"> 
		<FRAMESET cols="*,480px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="../gar210/title.asp" marginheight="5px" marginwidth="5px" >
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="no"
			 src="kensaku.asp?hidTenpoCd=<% = Request("hidTenpoCd") %>
								&hidTenpoNm=<% = Request("hidTenpoNm") %>
								&hidNendo=<% = request("hidNendo") %>
								&hidPhase=<% = request("hidPhase") %>
								&hidUriage=<%=request("hidUriage") %>
								&hidDay=<% = request("hidDay") %>
								&rdoSort=1&hidEditFlg=1"
								marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="../gar210/command_input.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--ﾌﾟﾚﾋﾞｭｰ部分のファイル指定(上中)-->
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
