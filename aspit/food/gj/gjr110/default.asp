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
'*  ファイル名		: default.asp
'*  版数			: 013
'*  機能概要		: 初期画面を表示
'*  備考			: 
'*  更新履歴		: 2002/10/02 Rev 1.0.0 新規作成 by 宮城
'*					: 2002/12/24 Rev 1.1.0 AP対応(食材CD変更時対応)
'*					: 2003/06/19 Rev 3.6.19 分類CD別帳票作成 by toho大森
'*					: 2003/07/09 Rev 3.7.9 分類CD別帳票不具合修正 by toho大森
'*					: 2004/03/10 Rev 4.3.10 操作監視履歴に検索完了時間を更新するように変更  by 山村
'*					: 2004/09/24 Rev 4.9.24 2重クリック防止追加、ステータス表示 by 山村
'*					: 2005/01/25 Rev 5.1.25 ActiveReport2対応  by toho大森
'*					: 2005/06/20 Rev 5.6.20 発注単位→単価単位に修正  by 山村
'*					: 2005/06/24 Rev 5.6.24 レスポンス改善対応  by toho大森
'*					: 2005/07/07 Rev 5.7.7 返品伝票時の数量マイナス計上不具合対応  by toho大森
'*					: 2010/04/02 Rev 10.4.2 SVF化 by 鈴木
'*					: 2010/06/02 Rev 10.6.2 画面選択項目「出力区分」追加 by 樋野
'*					: 2010/11/22 Rev 10.11.22 ロケーション対応 by 鈴木
'*					: 2010/12/27 Rev 10.12.27 年の期間を変更 by 土井
'*					: 2011/10/13 Rev 11.10.13 日付範囲指定、表示単位の追加 by 酒匂
'*					: Rev 12.6.11 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'************************************************************************
%>
<html>
<!--Revision 12.6.11-->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<script language="javascript">
<!--
	history.forward(); 
-->
</script>
<title>トータルピッキングリスト</title>
</head>
<%
	SESSION("PROCID") = "GJR110"	
	'メイン
	Call asMain
%>

<%
Sub asMain()

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	' 現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))
	
%>
<frameset rows="237px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<frameset cols="*,580px,130px" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
		<!--検索部分のファイル指定(上右)-->
		<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="5px">
		<!--コマンド部分のファイル指定(上右)-->
		<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
	</frameset>
	<!--明細部分のファイル指定(下)-->
	<frame name="fraCrw" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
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
