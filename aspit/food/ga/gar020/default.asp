<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 21.12.10 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : フレーム分割
'*  備考        :
'*  更新履歴    : 2001/07/25 Ver 001     版数を001とする  by 林田
'*              : 2002/04/24 Rev.1.1.3   ①DLL名の定数化②帳票作成処理開始ﾒｯｾｰｼﾞ表示  by 中本
'*              : 2002/05/01 Rev 1.1.3   年度の取得関数変更  by 宮城
'*              : 2002/06/13 Rev 1.1.3   店舗開店日・閉店日追加対応  by 宮城
'*              : 2003/02/26 Rev 1.1.4   店舗開店日・閉店日とりあえずｺﾒﾝﾄ、年度チェックをコメント化  by 不老
'*              : 2003/06/16 Rev 3.6.16  初期表示日付を変更  by 山村
'*              : 2003/07/07 Rev 3.7.7   月度チェックのバグ対応  by 藤田
'*              : 2003/11/28 Rev 3.11.28 累計ＦＲＯＭの求め方のバグ修正  by 山村
'*              : 2004/07/01 Rev 4.7.1   営業報告とcrw.aspを共有、業態別設定対応  by 山村
'*              : 2004/08/05 Rev 4.8.5   Rev 4.7.1不具合対応(店舗ログイン考慮)  by toho大森
'*              : 2009/06/15 Rev 9.6.15  PF2次フェーズ by 片平
'*              : 2010/02/10 Rev 10.2.10 ジー・ザー・SVR対応、帳票をSVFに変更 by 鈴木
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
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
//-->
</script>
<title>営業報告</title>
</head>

<%
	SESSION("PROCID") = "GAR020"

	'メイン
	Call asMain
%>

<%	
Sub asMain()

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))
	
%>
<frameset rows="145px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<frameset cols="*,435px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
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
