<%@ Language=VBScript %>
<% Option Explicit %>
<%
%>
<%
'************************************************************************
'*  ファイル名	: default.asp
'*  版数			: 001
'*  機能概要		: フレーム分割
'*  備考			:
'*  更新履歴　　	: 2001/10/04 Ver 001 版数を001とする  by 中本
'*  　　　　		: 2002/04/24 Rev 1.1.0 ①DLL名の定数化②帳票作成処理開始ﾒｯｾｰｼﾞ表示  by 中本
'*  更新履歴		: 2002/05/01 Rev 1.1.0 年度の取得関数変更  by 宮城
'*				: 2003/02/26 Rev 1.1.1 年度チェックをコメント化  by 不老
'*  更新履歴		: 2003/06/16 Rev 3.6.16 初期表示日付を変更  by 山村
'*  更新履歴		: 2004/07/09 Rev 4.7.9 業態別基本マスタ対応、GAR510とcrw.aspを共有  by 山村
'*  更新履歴		: 2010/03/10 Rev 10.3.10 帳票SVF化対応、FCｼﾞｰ機能・SVR機能対応、gar510/crw.aspより移行 by 後藤
'*            　    : 2012/05/10 Rev 12.5.10 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<!-- Revision 12.5.10 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
<title>ABCD分析</title>
</head>

<%
	SESSION("PROCID") = "GAR170"
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<frameset rows="210px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,500px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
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
