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
'*  版数		: 008
'*  機能概要	: 検索条件表示
'*  備考		:
'*  更新履歴	: 2005/03/18 Ver 001 版数を001とする  by yamamura 
'*				: 2005/05/20 Rev 5.5.20 科目対応  by yamamura 
'*				: 2005/06/01 Rev 5.6.1 発注制御食材対応  by toho大森
'*				: 2005/06/21 Rev 5.6.21 発注数量出力対応  by toho大森
'*				: 2005/06/27 Rev 5.6.27 検索条件既定値クッキー対応  by toho大森
'*				: 2008/01/16 Ver 8.1.16 新環境バグ対応＊エラー画面のバグ修正 by 飯塚
'*				: 2008/11/05 Ver 8.11.5 [発注数、店舗:"選択無し"]でのプレビュー時エラー対応 by 飯塚
'*				: 2010/04/05 Ver 10.4.5 SVF化、閉店店舗対応 by 鈴木
'*				: 2010/05/25 Ver 10.5.255 ユーザチェック削除 by M.Iiduka
'*				: 2011/04/22 Ver 11.4.22 検索条件「ﾒﾆｭｰ分類1・2」、ｶﾚﾝﾀﾞｰ表示の追加 by 高木
'*              : Rev 12.5.17 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
%>
<html>
<!-- Revision 12.5.17 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>食材計算結果一覧</title>
</head>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>
<%
	SESSION("PROCID") = "GHR200"	
	
	'メイン
	Call asMain
	
Sub asMain()
	
	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	' 現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	'Call csCheckUseFunction(SESSION("PROCID"))
	
%>
<frameset rows="255px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<frameset cols="*,370px,110px" frameborder="YES" border="1" framespacing="1" rows="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
		<!--検索部分のファイル指定(上中)-->
		<frame name="fraList" scrolling="no" src="list.asp?hidHacchuDay=<%=Request("hidHacchuDay")%>
														  &hidTenpoCd=<%=Request("hidTenpoCd")%>
														  &hidBumonCd=<%=Request("hidBumonCd")%>
														  &hidKamoku=<%=Request("hidKamoku")%>
														  &hidMenuBunruiHacchuKbn=<%=Request("hidMenuBunruiHacchuKbn")%>
														  &hidMenuBunrui1=<%=Request("hidMenuBunrui1")%>
														  &hidMenuBunrui2=<%=Request("hidMenuBunrui2")%>
														  " marginheight="5px" marginwidth="5px">
		<!--コマンド部分のファイル指定(上右)-->
		<frame name="fraCommand" scrolling="no" src="command.asp?hidPhase=<%=Request("hidPhase")%>" marginheight="15px" marginwidth="5px">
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

