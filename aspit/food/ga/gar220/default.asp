<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 18.2.15 -->
<%
'*************************************************************
'  Revision 1.0.1 2001/10/15 by Takamatsu.
'*************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名	: default.asp
'*  版数			: 001
'*  機能概要		: フレーム分割
'*  備考			:
'*  更新履歴　　	: 2001/10/15 Ver 001 版数を001とする  by 高松
'*  更新履歴		: 2002/01/10 Rev.1.1.1 B_日別実働時間F→VA_日別実働時間に変更 By J.Y
'*  更新履歴		: 2002/04/24 Rev 1.2.1 ①DLL名の定数化②帳票作成処理開始ﾒｯｾｰｼﾞ表示  by 中本
'*  更新履歴		: 2002/05/01 Rev 1.2.1 年度の取得関数変更  by 宮城
'*  更新履歴		: 2002/06/12 Rev 1.2.1 開店日・閉店日考慮  by 宮城
'*  更新履歴		: 2003/06/16 Rev 3.6.16 初期表示日付を変更  by 山村
'*  更新履歴		: 2007/12/25 Rev7.12.25 年度表示の不具合に対応 by 安倍
'*  更新履歴        : 2010/02/23 Rev10.2.23 企業・店舗取得共通化(閉店店舗含む)・SVF対応・FCジーﾌﾟﾛｸﾞﾗﾑ移動・SVR対応 by tamura
'*　更新履歴　　　　: 2011/02/14 Rev 11.2.14 総売上表示対応 by 神田
'*                  : Rev 18.2.15  No.18_004 ASPITサーバー移行に伴うプログラム改修(s-826) SQLNCLI使用停止 by tamura
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<title>店舗稼動状況表</title>
</head>

<%
	SESSION("PROCID") = "GAR220"
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	' ユーザ使用制限チェック
	Call csCheckUseFunction("GAR220")

	%>
	<frameset rows="128px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="260px,*,110px" frameborder="YES" border="1" framespacing="1" cols="*">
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
end sub
%>
