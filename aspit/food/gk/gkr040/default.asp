<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ?t?@?C?????@  : default.asp
'*  ?A???@?@?@?@?@: 002
'*  ?@?\?T?v?@?@?@: ???u?a?E?d?\?|
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@?@?@: 2000/12/01 Ver 001 ?A???d001?A?・?e  by ?a?J
'*				  : 2001/04/17 Ver 002 METAA，T?I?E?u?I?X?@by ?N?c
'*				  : 2005/04/26 Rev 5.4.26 仕入先選択なしマルチ選択不具合対応 by toho大森
'*				  : 2005/06/22 Rev 5.7.1 AR2化、改ページ時のバグ修正、消費税表示対応 by 山村
'*                : 2009/03/10 Rev 9.3.10 ストアド移行 by 鈴木
'*			　    : 2010/03/16 Rev 10.3.26 SVF対応 by 弓山
'*			　    : 2010/07/28 Rev 10.7.28 金額表示区分追加 by 樋野
'*			　    : 2010/12/24 Rev 10.12.24 部門単位表示対応 by 田中
'*			　    : 2011/02/09 Rev 11.02.09 本部、店舗単価表示によるバグ修正 by 東嶋
'*			　    : 2011/10/17 Rev 11.10.17 店舗単位表示対応 by 酒匂
'*  　　　　　　　: Rev 12.1.7 店舗絞込機能追加 by 神田
'************************************************************************
%>

<html>
<!---Revision 12.1.7 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<title>買掛元帳</title>
</head>

<%
	SESSION("PROCID") = "GKR040"
	'メイン
	Call asMain


Sub asMain()

	'セッションの値設定
	Call cfSessionSet

	'セッションチェック
	If Not cfSessionChk Then Exit Sub

	' ユーザ使用制限チェック
	Call csCheckUseFunction(SESSION("PROCID"))	

	%>
	<frameset rows="200px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,820px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--ﾌﾟﾚﾋﾞｭｰ部分のファイル指定(上中)-->
		<frame name="fraPreview" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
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
