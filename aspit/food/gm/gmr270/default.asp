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
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2000/12/01 Ver 001 版数を001とする  by 大谷
'*              : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*              : 2001/11/21 Ver 003 業態によるｵｰﾀﾞｰﾌﾞｯｸ登録を可能に  by 高松
'*              : 2001/12/26 Ver 004 発注分類の取得方法変更  by みやぎ
'*              : 2002/01/21 Ver 005 仕入先の場合、企業名の表示を変更  by 高松
'*              : 2002/03/11 Ver 006 店舗起動時の業態・店舗選択追加  by 宮城
'*              : 2002/04/02 Ver 007 仕入先起動・業態検索時の店舗情報とのマッチング  by 宮城
'*              : 2002/04/24 Rev 1.4.2 ①DLL名の定数化②帳票作成処理開始ﾒｯｾｰｼﾞ表示  by 中本
'*              : 2002/07/26 Rev 1.4.3 レポート用企業略称取得  by 宮城
'*              : 2002/08/12 Rev 1.4.3 店舗起動時業態検索で店舗仕入先選択をＪＯＩＮ  by 宮城
'*              : 2003/03/03 Rev 1.4.4 M_発注分類・M_業態発注分類をM_企業・M_店舗と紐付け  by 不老
'*              : 2003/05/12 Rev 3.5.12 店舗起動時のバグ修正  by 山村
'*              : 2003/05/13 Rev 3.5.13 プレビュー時も出力有無区分を見るように変更  by 山村
'*              : 2004/02/13 Rev 4.2.13 未使用食材は表示されないように変更  by 山村
'*              : 2004/03/03 Rev 4.3.3 食材コード表示機能追加対応  by toho大森
'*              : 2004/04/26 Rev 4.4.26 未使用食材は表示機能バグ修正  by 山村
'*              : 2005/01/11 Rev 5.1.17 B4版ｵｰﾀﾞﾌﾞｯｸ対応  by 山村
'*              : 2005/06/20 Rev 5.6.20 ﾀｲﾄﾙ表示対応  by 山村
'*              : 2005/07/15 Rev 5.7.15 業態ＯＢ表示バグ修正  by 山村
'*              : 2006/02/10 Rev 6.2.10 店舗選択無し時も仕入先優先順位が有効になるように修正 by 山村
'*              : 2007/06/14 Ver 7.6.14 オーダーブックA4版レイアウト変更対応  by 飯塚
'*              : 2008/06/26 Rev 8.6.26 仕入先側画面表示時に検索画面が表示されない不具合修正 by 安倍
'*              : 2009/11/24 Rev9.11.24 閉店非表示対応 by 池松
'*              : 2010/03/22 Rev10.3.22 ｼﾞｰ、ｻﾞｰ、SVR対応、SVF化対応 by 宮本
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

<title>オーダブック印刷</title>
</head>

<%
Dim xRow

	if cstr(Session("Wk_ComType")) = cstr(CON_SIIRE) then '【仕入先】
		xRow="230px"
	else
		xRow="205px"
	end if
	
	SESSION("PROCID") = "GMR270"	'Insert 2001/03/16(Fri) By Yamaguchi.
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
	<frameset rows="<%=xRow%>,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,480px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="no" src="kensaku.asp?hidPhase=<%=Request("hidPhase")%>" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp?hidPhase=<%=Request("hidPhase")%>" marginheight="15px" marginwidth="5px">
		</frameset>
		<!--明細部分のファイル指定(下)-->
		<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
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
