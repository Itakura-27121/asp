<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 21.10.29 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"--> <!--INCLUDE一括呼び出しファイル-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->  <!--ログ出力ファイル-->
<!--#INCLUDE FILE="common.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面表示
'*  備考        :
'*  更新履歴    : Rev.12.6.22 新規作成 by 田坂
'*              : Rev.13.2.8 数量入力後すぐにページ遷移使用とすると出来ないバグ修正 by 鈴木
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title><%= P_CON_TITLE %></title>
</head>
<script type="text/javascript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
//-->
</script>
<%
	SESSION("PROCID") = P_CON_PROGRAM_ID
	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then
        Exit Sub
    End If
	
	' ユーザ使用制限チェック
	Call csCheckUseFunction(P_CON_PROGRAM_ID)
%>
	<frameset rows="75px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,185px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="2px" marginwidth="2px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="2px" marginwidth="2px">
		</frameset>
		<frameset cols="301px,*" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--検索部分のファイル指定(左下)-->
			<frame name="fraKensaku" scrolling="auto" src="../null.asp" marginheight="2px" marginwidth="2px">
			<!--明細部分のファイル指定(右下)-->
			<frame name="fraList" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
		</frameset>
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
