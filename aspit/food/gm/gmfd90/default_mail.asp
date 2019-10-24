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
'*  ファイル名　  : default_mail.asp
'*  版数　　　　　: 12.8.6
'*  機能概要　　　: 発注ｺﾒﾝﾄﾒｰﾙ受信設定初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.8.6 新規作成  by tamura
'************************************************************************
%>
<html>
<!-- Revision 12.8.6 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>発注ｺﾒﾝﾄﾒｰﾙ受信設定</title>
</head>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>
<%
	SESSION("PROCID") = "GMFD90"
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<frameset rows="60px,*,100px" frameborder="YES" border="1" framespacing="1" cols="*"> 
		<frameset cols="*,100px" frameborder="YES" border="1" framespacing="1" rows="*">
			<!--タイトル部分のファイル指定(右上)-->
			<frame name="fraTitle" scrolling="no" src="title_mail.asp" marginheight="5px" marginwidth="5px">
			<!--コマンドボタン部分のファイル指定(左下)-->
			<frame name="fraCommand" scrolling="no" src="command_mail.asp?hidKigyoCd=<%=Request("hidKigyoCd")%>&hidKigyoNm=<%=Server.URLEncode(Request("hidKigyoNm"))%>" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--明細部分のファイル指定(右)-->
		<frame name="fraList" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
		<frame name="fraUpdate" scrolling="no" src="update_mail.asp?hidKigyoCd=<%=Request("hidKigyoCd")%>" marginheight="5px" marginwidth="5px">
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

