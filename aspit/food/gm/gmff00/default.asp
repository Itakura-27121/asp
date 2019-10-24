<%@ Language=VBScript %><% Option Explicit %>
<!-- Revision 16.5.18 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　	  : 2007/11/07 Rev 7.11.7 新規作成  by 田村
'*  更新履歴　	  : 2005/05/30 Rev 8.5.30 popup画面で更新ﾃﾞｰﾀが表示に反映されないﾊﾞｸﾞ修正 by大庭
'*  更新履歴　　　: 2008/06/09 Rev 8.6.9 popup画面で明細1件のとき削除されないバグ修正 by 大庭
'*  更新履歴　	  : 2008/09/12 Rev 8.9.12 メニューをキャンペーンの期間で絞るように変更、メニューCD表示  by 山村
'*  更新履歴　	  : 2009/02/17 Rev 9.2.12 ﾒﾆｭｰ名称に"&","+"が入っている場合に正しく表示されないバグ修正  by 山村
'*  更新履歴　	  : 2009/07/02 Rev 9.7.2 ポケットフーズ2次フェーズ対応 by M.Iiduka
'*  更新履歴　	  : 2009/09/11 Rev 9.9.11 販促チラシから遷移した場合の通常価格表示の日付判断部のバグ修正 by yamamura
'*                : Rev 16.5.18  価格0円登録可能対応 by tamura
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>キャンペーン商品設定</title>
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<%
	SESSION("PROCID") = "GMFF00"	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	'使用可能ユーザであるかどうかチェック
	call csCheckUseFunction(SESSION("PROCID"))
	%>
	<frameset rows="245px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
		<frameset cols="*,500px,130px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(右上)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight=5px marginwidth=5px>
			<!--検索部分のファイル指定(左上)-->
			<frame name="fraList" scrolling="auto" src="kensaku.asp" marginheight=5px marginwidth=5px>
			<!--コマンドボタン部分のファイル指定(左下)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight=5px marginwidth=5px>
		</frameset>
		<!--明細部分のファイル指定(右)-->
		<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight=5px marginwidth=5px>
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
