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
'*  ファイル名	: default_input.asp
'*  版数		: 001
'*  機能概要	: フレーム分割(他PGからの遷移用)
'*  備考		: FCジー機能
'*  更新履歴	: 2010/03/12 Rev 10.3.12 新規作成  by 宮本
'************************************************************************
%>

<HTML>
<!-- Revision 10.3.12 -->
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<SCRIPT Language="JavaScript">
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

-->
</SCRIPT>
<TITLE>予算実績表（月別）</TITLE>
</HEAD>

<%
	SESSION("PROCID") = "GAR211"
	'メイン
	Call asMain
	
Sub asMain()

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub

	'現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))

%>

<FRAMESET rows="235px,*" frameborder="YES" border="1" framespacing="1" cols="*"> 
	<FRAMESET cols="*,480px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--タイトル部分のファイル指定(上左)-->
		<FRAME name="fraTitle"   scrolling="no" marginheight="5px" marginwidth="5px" src="../gar210/title.asp" >
		<!--検索部分のファイル指定(上中)-->
		<FRAME name="fraKensaku" scrolling="no" marginheight="5px" marginwidth="5px"
			 src="kensaku.asp?hidTenpoCd=<% = Request("hidTenpoCd") %>
								&hidTenpoNm=<% = Request("hidTenpoNm") %>
								&hidNendo=<% = request("hidNendo") %>
								&hidPhase=<% = request("hidPhase") %>
								&hidUriage=<%=request("hidUriage") %>
								&hidDay=<% = request("hidDay") %>
								&rdoSort=1&hidEditFlg=1">
		<!--コマンド部分のファイル指定(上右)-->
		<FRAME name="fraCommand" scrolling="no" marginheight="5px" marginwidth="5px" src="../gar210/command_input.asp">
	</FRAMESET>
	<!--ﾌﾟﾚﾋﾞｭｰ部分のファイル指定(上中)-->
	<FRAME name="fraMeisai" scrolling="no" marginheight="5px" marginwidth="5px" src="../null.asp">
</FRAMESET>

<!--フレームが使用できないブラウザでの処理-->
<NOFRAMES>
<BODY>
<P>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。
</BODY>
</NOFRAMES>
</HTML>

<%
End Sub
%>
