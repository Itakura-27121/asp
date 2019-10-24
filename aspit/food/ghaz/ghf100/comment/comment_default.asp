<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../../common/multidevice.asp"-->
<!--#INCLUDE FILE="../UserActionLog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : comment_default.asp
'*  機能概要　　　: 発注コメント入力画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.8.10 新規作成 by tamura
'************************************************************************
Dim apstrTenpoCd
Dim apstrBumonCd
Dim apstrShiireCd
Dim apstrHaisoPtnCd
Dim apstrWkTime				'ワークファイル登録用作成日時
Dim apNouhinKbn
Dim apstrHacchuDay
Dim apstrBaseDay
Dim apstrChkWkUpdateTime



	SESSION("PROCID") = "GHF100"	
	'メイン
	Call asMain

	
Sub asMain()

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub

	' 現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	if Session("Wk_ComType")="3" then
		Call csCheckUseFunction("GHF010")
	else
		Call csCheckUseFunction(SESSION("PROCID"))
	end if
	
	apstrTenpoCd		= Request("hidTenpoCd")
	apstrBumonCd		= Request("hidBumonCd")
	apstrShiireCd		= Request("hidShiireCd")
	apstrHaisoPtnCd		= Request("hidHaisoPtnCd")
	apstrWkTime			= Request("hidWkTime")					'ワークファイル登録用作成日時
	apNouhinKbn         = request("hidNouhinKbn")
	apstrHacchuDay      = request("hidHacchuDay")
	apstrBaseDay        = request("hidBaseDay")
	apstrChkWkUpdateTime = request("hidChkWkUpdateTime")
	
	

	if cstr(apstrWkTime) = "" then
		apstrWkTime = cfSetDatetime 
	end if
	
    '■■■■■操作ログ出力(画面起動)■■■■■
    Call asPutUserActionLog_Start(apstrTenpoCd,apstrBumonCd,apstrShiireCd,apstrHaisoPtnCd,apNouhinKbn,apstrHacchuDay)
	
%>

<html>
<!-- Revision 12.8.10 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>発注コメント入力</title>
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
//-->
</script>
</head>
	<frameset rows="130px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,315px,100px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="comment_title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="no" src="comment_kensaku.asp?hidWkTime=<%=apstrWkTime%>&hidTenpoCd=<%= apstrTenpoCd %>&hidBumonCd=<%= apstrBumonCd %>&hidShiireCd=<%= apstrShiireCd %>&hidHaisoPtnCd=<%= apstrHaisoPtnCd%>&hidNouhinKbn=<%=apNouhinKbn%>" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="comment_command.asp" marginheight="15px" marginwidth="5px">
		</frameset>
		<!--明細部分のファイル指定(下)-->
		<frame name="fraMeisai" scrolling="auto" src="comment_meisai.asp?hidWkTime=<%=apstrWkTime%>&hidTenpoCd=<%= apstrTenpoCd %>&hidBumonCd=<%= apstrBumonCd %>&hidShiireCd=<%= apstrShiireCd %>&hidHaisoPtnCd=<%= apstrHaisoPtnCd%>&hidNouhinKbn=<%=apNouhinKbn%>&hidHacchuDay=<%=apstrHacchuDay%>&hidBaseDay=<%=apstrBaseDay%>&hidChkWkUpdateTime=<%=apstrChkWkUpdateTime%>" marginheight="5px" marginwidth="5px">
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
