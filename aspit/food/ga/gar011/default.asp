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
'*  ファイル名	: default.asp
'*  版数		: 001
'*  機能概要	: フレーム分割
'*  備考		:
'*  更新履歴　　: 2004/05/20 Ver 001 版数を001とする  by 山村
'*  　　		: 2004/06/21 Ver 4.6.21  画面表示変更　（FCｻﾞｰ⇒R、FCｼﾞｰ⇒E)  by 山村
'*  　　		: 2005/02/23 Ver 5.2.23  通常版とcrw.aspを統合  by toho大森
'*  　　		: 2006/11/20 Rev 6.11.21 クレジット明細を下部（チケット売上）に表示できる機能追加 by 安倍
'*  　　		: 2009/09/25 Rev 9.9.25  新規作成(gar440から移行)
'*  　　		:                        閉店店舗対応、10件以上のチケット表示対応 by 鈴木
'*  　　　      : 2010/02/08 Rev 10.2.08  ｻﾞｰ、SVR対応、帳票SVF化対応 by 大庭
'*  　　　　　　: 2011/02/08 Rev 11.2,8  総売上表示対応 by 神田
'************************************************************************
%>
<html>
<!-- Revision 11.2,8 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>売上日報(F)</title>
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>

<%
	SESSION("PROCID") = "GAR011"
		
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	' ユーザ使用制限チェック
	Call csCheckUseFunction(SESSION("PROCID"))
	%>
	<frameset rows="220px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,390px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="no" src="list.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--プレビュー部分のファイル指定(上中)-->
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
end sub
%>
