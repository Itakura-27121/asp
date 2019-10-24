<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<%
'************************************************************************
'*  ファイル名	: default.asp
'*  版数		: 001
'*  機能概要	: メイン
'*  備考		:
'*  更新履歴　　: 2005/03/18 Rev 5.3.18 新規作成  by yamamura
'*				: 2005/04/01 Rev 5.4.1 検索条件追加  by yamamura
'*				: 2005/05/20 Rev 5.5.20 部門・科目対応  by toho大森
'*				: 2005/06/15 Rev 5.6.15 検索条件既定値変更  by toho大森
'*				: 2005/07/05 Rev 5.7.5 店舗ログイン時の部門表示不具合修正  by toho大森
'*				: 2005/08/04 Rev 5.8.4 店舗選択なしでの表示遅延不具合修正  by toho大森
'*				: 2005/12/28 Rev 5.12.28 発注量が同一の場合にマージされてしまうバグ修正  by 山村
'*				: 2006/05/31 Rev 6.5.31 使用できない設定になっている食材対応(本来ありえない？)  by 山村
'*				: 2007/03/23 Rev 7.3.23 発注実績/入出荷一覧改善  by 飯塚
'*				: 2007/08/21 Rev 7.8.21 出力順に項目を追加 by 安倍
'*				: 2008/05/26 Rev 8.5.26 速度改善 by 安倍
'*				: 2009/02/19 Rev 9.2.19 ﾚｽﾎﾟﾝｽ改善(WK作成→EXEに変更) by 土井
'*				: 2010/03/04 Rev 10.3.4 SVF化、ｼﾞｰ/ｻﾞｰ/SVR機能追加 by 鈴木
'*				: 2010/12/28 Rev 10.12.28 検索項目「表示内容」の表示非表示制御を追加 by 神田
'*				: 2011/03/22 Rev 11.3.22 iPad/iPhone対応 by 神田
'*				: Rev 11.10.21 ﾏﾙﾁ端末対応(ｼﾞｰ/ｻﾞｰ/SVRも対応) by 神田
'*				: Rev 12.6.26 【案件No.369】[アイビイケイ] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*  　　　　　　: Rev 12.8.24  発注コメント機能追加対応 by tamura
'*				: 2012/12/25 Rev 12.12.25 帳票のポップアップ機能追加　by 渡邉
'*              : Rev 19.10.31   No.19_035  ios12,android9対応(s-978) by 川浪
'************************************************************************
%>
<!-- Revision 19.10.31 -->
<%
	SESSION("PROCID") = "GHR190"
	
	'メイン
	Call asMain


Sub asMain()

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	' 現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction("GHR190")

	'使用ﾃﾞﾊﾞｲｽﾁｪｯｸ
	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		'ﾀﾌﾞﾚｯﾄ
		Response.Redirect("list_ipad.asp")
		Exit Sub
	End If
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		'ｽﾏｰﾄﾌｫﾝ
		Response.Redirect("list_iphone.asp")
		Exit Sub
	End If
	'PCﾛｸﾞｵﾝ時
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<!-- 日本語指定を明示 -->
<meta http-equiv="content-language" content="ja" >
<!-- クライアント側chromeの母国語設定が日本語以外であっても翻訳のサジェストをさせない -->
<meta name="google" content="notranslate" >
<title>入荷予定一覧</title>
</head>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>
<frameset rows="288px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<frameset cols="*,500px,110px" frameborder="YES" border="1" framespacing="1" rows="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
		<!--検索部分のファイル指定(上中)-->
		<frame name="fraList" scrolling="no" src="list.asp" marginheight="5px" marginwidth="5px">
		<!--コマンド部分のファイル指定(上右)-->
		<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="15px" marginwidth="5px">
	</frameset>
	<!--明細部分のファイル指定(中)-->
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
End Sub
%>
