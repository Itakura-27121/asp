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
'*  版数			: 001
'*  機能概要		: フレーム分割
'*  備考			:
'*  更新履歴　　	: 2001/10/3 Ver 001 版数を001とする  by 宮城
'*  更新履歴　　	: 2001/12/6 Ver 002 版数を002とする・SQL文修正  by 宮城
'*  更新履歴　　	: 2001/12/20 Ver 003 改ページ・レイヤー追加＆検索条件変更  by 宮城
'*  更新履歴　　	: 2001/12/26 Ver 004 版数を004とする・日付のフォーマットエラー修正  by 宮城
'*  更新履歴　　	: 2001/12/28 Ver 005 版数を005とする・ランタイムエラー修正  by 宮城
'*  更新履歴　　	: 2002/01/16 Ver 006 売価・原価を条件に追加  by 宮城
'*  更新履歴　　	: 2002/03/18 Ver 007 WKテーブル作成時のバグ修正  by 山村
'*  更新履歴　　	: 2002/08/20 Ver 008 ﾒﾆｭｰｸﾞﾙｰﾌﾟの条件廃棄  by 宮城
'*  更新履歴　　	: 2002/10/25 Ver 009 新・旧メニュー対応  by 宮城
'*                  : 2007/02/19 Rev 7.2.19 決算日などの設定による年選択の不具合に対応 by 安倍
'*  更新履歴　　	: 2007/07/19 Rev 7.7.18 ﾒﾆｭｰ名称の違うﾃﾞｰﾀは別物として表示するように修正 by 山村
'                                           部門単位で
'*                  : 2009/10/05 Rev 9.10.5 閉店店舗対応、入力制御処理追加 by 鈴木
'*                  : 2009/10/26 Rev 9.10.26 入力可能時刻による制御を追加 by 鈴木
'*            　    : 2012/05/09 Rev 12.5.9 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
%>

<html>
<!--Revision 12.5.9 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<title>売上ﾒﾆｭｰ別入力</title>
</head>

<%
	SESSION("PROCID") = "GAF130"
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	Call csCheckUseFunction("GAF130")
	
%>
<frameset rows="135px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<frameset cols="*,420px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
		<!--検索部分のファイル指定(上中)-->
		<%if Request("hidstart")=0 then%>
		<frame name="fraKensaku" scrolling="no" src="kensaku.asp?hidstr=1&hidstart=0&hidTenpocd=0&hidDate=0" marginheight="5px" marginwidth="5px">
		<%else%>
		<frame name="fraKensaku" scrolling="no" src="kensaku.asp?hidstr=<%=request("hidstr")%>&hidTenpocd=<%=request("hidTenpocd")%>&hidstart=1&hidDate=<%=request("hiddate")%>&nextjyoken=<%=request("nextjyoken")%>" marginheight="5px" marginwidth="5px">
		<%end if%>
		<!--コマンド部分のファイル指定(上右)-->
		<%if Request("hidstart")=0 then%>
		<frame name="fraCommand" scrolling="no" src="command.asp?hidstart=0&hidCommandPhase=0" marginheight="5px" marginwidth="5px">
		<%else%>
		<frame name="fraCommand" scrolling="no" src="command.asp?hidstart=1&hidCommandPhase=0&nextjyoken=<%=request("nextjyoken")%>" marginheight="5px" marginwidth="5px">
		<%end if%>
	</frameset>
	<!--ﾌﾟﾚﾋﾞｭｰ部分のファイル指定(上中)-->
	<frameset rows="*" frameborder="no" border="0" framespacing="0" cols="*">
		<frame name="fraMeisai" src="../null.asp" scrolling="no" marginheight="0px" marginwidth="0px">
	</frameset>	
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
