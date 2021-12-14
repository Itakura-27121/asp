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
'*  更新履歴    : 2001/10/09 Ver 001 版数を001とする  by 宮城
'*              : 2002/04/24 Rev 1.1.1 ①DLL名の定数化②帳票作成処理開始ﾒｯｾｰｼﾞ表示  by 中本
'*              : 2005/08/01 Rev 5.8.1 総合計のバグ修正(WKを使用するように変更)  by 山村
'*              : 2006/03/01 Rev 6.3.1 週計表示対応 by 安倍
'*              : 2008/06/27 Rev 8.6.27 仕入金額表示不具合対応 by 安倍
'*              : 2010/04/07 Rev 10.4.7 閉店店舗非表示対応 by 田坂
'*              : 2010/04/08 Rev 10.4.8 SVF化 by 田坂
'*              : 2010/04/16 Rev 10.4.16 FCジー・FCザー・SVR機能追加 by 田坂
'*              : 2010/08/24 Rev 10.8.24 金額表示区分追加 by 樋野
'*              : 2011/05/16 Rev 11.5.16 金額赤字表示機能を追加
'*              :                        月給人件費/交通費/ｶｳﾝﾄ金額を追加(ｳｲﾝｽﾞｼﾞｬﾊﾟﾝのみ対応) by 神田
'*              : 2011/08/25 Rev 11.8.25 管理者ユーザで検索時、ｳｲﾝｽﾞｼﾞｬﾊﾟﾝ対応されないバグ修正 by M.Iiduka
'*              : Rev 12.7.5 月給人件費が二重計上されていたバグ修正。
'*              :            （日別実働が月給者人件費を加味するようになった際の対応漏れ） by 鈴木
'*              : Rev 12.12.19 ウインズ独自の処理を削除（交通費、ｶｳﾝﾄ金額表示） by 高木
'*              : Rev 13.4.18 簡易損益タブレット対応 by 田坂
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************


	SESSION("PROCID") = "gfr020"
	'セッションの値設定
	Call cfSessionSet
	'メイン
	Call asMain
	
Sub asMain()

Dim xFrameHeight
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub

	' 画面表示制御対象チェック
	Call csCheckUseFunction(SESSION("PROCID"))

	'*** ﾌﾚｰﾑ高さを設定 *************************
	If Cstr(Trim(SESSION("Wk_ComType"))) = CON_HONBU Then
	'本部ﾛｸﾞｲﾝ
		xFrameHeight = "220px"
	Else
	'店舗ﾛｸﾞｲﾝ
		xFrameHeight = "130px"
	End If

	If Cstr(Trim(SESSION("Wk_ComType"))) = CON_HONBU Then
	'本部ﾛｸﾞｲﾝ
		xFrameHeight = "275px"
	Else
	'店舗ﾛｸﾞｲﾝ
		xFrameHeight = "180px"
	End If

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" content="text/html; charset=x-sjis">
<meta name="GENERATOR" content="Microsoft Visual Studio 6.0">
<title>日次損益表</title>
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
</head>

<frameset rows="<%=xFrameHeight%>,*" frameborder="YES" border="1" framespacing="1" cols="*">
<frameset cols="*,435px,130px" frameborder="YES" border="1" framespacing="1" rows="*">
	<frame name="fraTitle" src="title.asp" scrolling="no" marginheight="5px" marginwidth="5px">
	<frame name="fraKensaku" src="kensaku.asp" scrolling="no" marginheight="5px" marginwidth="5px">
	<frame name="fraCommand" src="command.asp" scrolling="no" marginheight="5px" marginwidth="5px">
</frameset>
	<frame name="fraMeisai" src="../null.asp" scrolling="no">
</frameset>
	
<noframes>
<body>

<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。</p>

</body>
</noframes>
</html>
<%
End Sub
%>
