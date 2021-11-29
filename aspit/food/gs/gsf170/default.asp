<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 21.11.29 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="./apcommon.asp"-->
<%
'************************************************************************
'* ファイル名   : default.asp
'* 機能概要     : 初期画面を表示
'* 備考         : 
'* 更新履歴     : 2004/09/30 Rev 4.9.30  新規登録 by やまむら
'*              : 2004/11/09 Rev 4.11.9  処理ステータス見直し by やまむら
'*              : 2006/09/14 Ver 6.9.14  FC対応＆店舗利用対応  by T.Yoshimura
'*              : 2007/04/03 Rev 7.4.4   DLパターン機能追加 by 安倍
'*              : 2010/05/13 Rev 10.5.13 DLパターン削除時不具合修正 by M.Iiduka
'*              : 2010/06/16 Rev 10.6.16 食材CD[]対応 by oisi
'*              : 2011/01/12 Ver 11.1.12 年始に仕入日に本日年が指定できないバグ修正 by M.Iiduka
'*              : 2011/02/09 Ver 11.2.9  消費税項目を追加 by 鈴木
'*              : 2011/03/04 Ver 11.3.4  変数宣言が行われていないバグ修正 by yamamura
'*              : 2011/03/11 Ver 11.3.17  SVR対応 by 樋野
'*              : 2012/03/16 Ver 12.3.16 集計項目のみ選択した場合にエラーとなるバグ修正 by 鈴木
'*              : Rev 12.5.31 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*              : Rev 13.1.29 納品先追加対応(広島駅弁当) by 渡邉
'*              : Rev 13.9.17 食材特殊フォーマット使用フラグが"2"の場合のバグ対応 by 鈴木
'*              : Rev 16.1.13 食材名曖昧検索時のレスポンス対応 by 森川
'*              : Rev 18.7.15 データ削除ロールバックのロック待ちによるタイムアウト対応 by 鈴木
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No7 by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>仕入実績ダウンロード</title>
</head>
<script Language="JavaScript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();
-->
</script>

<%
	SESSION("PROCID") = "GSF170"
	'メイン
	Call asMain
%>

<%
Sub asMain()
	
	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	'使用可能ユーザであるかどうかチェック
	If afNotDebug() Then
		Call csCheckUseFunction(SESSION("PROCID"))
	End If
	
%>
<frameset rows="53px,*" frameborder="YES" border="1" FRAMESPACING="1" rows="*"> 
	<frameset cols="*,110px" frameborder="YES" border="1" FRAMESPACING="1" cols="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="title.asp" MARGINHEIGHT="5px" MARGINWIDTH="5px">
		<!--コマンド部分のファイル指定(上右)-->
		<frame name="fraCommand" scrolling="no" src="command.asp"  marginheight="5px" marginwidth="5px">
	</frameset>
	<frameset cols="600px,*" frameborder="YES" border="1" FRAMESPACING="1" cols="*">
		<!--検索部分のファイル指定(下左)-->
		<frame name="fraKensaku" scrolling="auto" src="kensaku.asp" MARGINHEIGHT="5px" MARGINWIDTH="5px">
		<!--項目選択部分のファイル指定(下右)-->
		<frame name="fraDL" scrolling="auto" src="../null.asp" MARGINHEIGHT="5px" MARGINWIDTH="5px">
	</frameset>
</frameset>
<!--フレームが使用できないブラウザでの処理-->
<noframes>
	<body>
		<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。</p>
	</body>
</noframes>
</html>
<%
End Sub
%>
