<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 003
'*  機能概要　　　: フレーム分割
'*  備考　　　　　:
'*  更新履歴　　　: 2011/04/01 Ver 001 版数を001とする  by 樋野
'*          　　　: 2011/07/18 Rev 11.7.18 仕入先CDのUpdate処理追加  by 土井
'*          　　　: Rev 11.8.24 入荷なし商品対応 by oisi
'*                : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************
%>
<html>
<!-- Revision 20.8.12 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>物流センター取扱商品マスタ</title>
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>


<%
	SESSION("PROCID") = "GMFH70"	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	'画面の使用制限チェック
	call csCheckUseFunction(SESSION("PROCID"))	
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
<%	select case Session("wk_ComType")%>
<%	case "3"		'企業本部ﾛｸﾞｲﾝ%>
		<frameset rows="260px,*,80px" frameborder="YES" border="1" framespacing="1" cols="*">
<%	case "2"		'仕入先ﾛｸﾞｲﾝ%>
		<frameset rows="260px,*" frameborder="YES" border="1" framespacing="1" cols="*">
<% end select %>
		<frameset cols="*,500px,120px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--明細部分のファイル指定(下)-->
		<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
<%	select case Session("wk_ComType")%>
<%	case "3"		'企業本部ﾛｸﾞｲﾝ%>
		<frame name="fraCopy" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
<% end select %>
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
