<%@ Language=VBScript %>
<% Option Explicit %>
<!--Revision 21.12.10 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        : FCジー機能
'*  更新履歴    : 2007/12/13 Rev 7.12.13 新規作成  by 大庭
'*              : 2009/06/05 Rev 9.6.5 店舗検索ポップアップを追加
'*              :                      日別データ出力に対応 By 鈴木
'*              : 2009/07/13 Rev 9.7.13  企業選択なしの時、全店舗表示に修正 By 鈴木
'*              : 2010/3/10 Rev 10.3.10 SVR化対応 by 大庭
'*              : Rev 12.12.13 入力ﾘｾｯﾄ押下時の店舗名ﾘｽﾄが表示されないﾊﾞｸﾞ修正
'*              :                ﾗｼﾞｵﾎﾞﾀﾝの選択をﾗﾍﾞﾙ押下でできるよう修正        by 高木
'*              : Rev 18.6.19  No.18_024 宅配システム営業日報人件費率計算式変更(s-854) 検索条件に人件費率計算追加 by tamura
'*              : Rev 18.6.26  No.18_024 宅配システム営業日報人件費率計算式変更(s-854) 文言修正 by tamura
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
-->
</script>
<title>営業日報</title>
</head>

<%
	SESSION("PROCID") = "GAR661"

	' ユーザ使用制限チェック
	call csCheckUseFunction(SESSION("PROCID"))
	call asMain
	
'メイン	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<frameset rows="232px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,550px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="../gar660/title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--ﾌﾟﾚﾋﾞｭｰ部分のファイル指定(下)-->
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
