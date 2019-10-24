<%@ Language=VBScript %>
<% Option Explicit %>
<!--Revision 17.4.18 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<!--#INCLUDE FILE="../food/common_t/include.asp"-->
<%
'************************************************************************
'*  ファイル名　　: default.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　: 
'*  更新履歴　　　: 2009/08/31 Rev 9.8.31 新規作成 by 鈴木
'*                : 2011/01/26 Rev 11.1.26 iPad/iPhone対応を追加  by 神田
'*                : Rev 11.8.9   Android端末対応(Includeするﾌｧｲﾙをcommon_t以下に変更) by 神田
'*                : Rev 12.4.20  iOS5で表示されないバグを修正 by 田坂
'*                : Rev 12.10.9  掲示板メール送信機能対応 by 神田
'*                : Rev 13.2.22  PROCIDの値をSESSIONを使わずhiddenで対応 by 渡邉
'*                : Rev 13.9.17  M_投稿用採番.最新番号が032768以上の場合、投稿出来ない不具合を修正 by 田坂
'*          　    : Rev 15.2.16 ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞｻｰﾊﾞ対応 by 樋野
'*          　    : Rev 15.6.17 各種メール受信設定対応 by 安田
'*                : Rev 15.8.7   レスポンス対応(select * ⇒ 項目記載へ)  by tamura
'*                : Rev 17.4.18  掲示板メール修正対応 by 力久
'************************************************************************
%>
<%
	dim apstrtProcid			'PGIDを設定
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script type="text/javascript">
<!--
    //ブラウザの戻るボタンを無効化
    history.forward();
-->
</script>
<title>掲示板</title>
</head>

<%
	'PGID設定
	'SESSION("PROCID") = "bbs"
	
	'メイン処理実行
	Call asMain

Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする by 鈴木
'*  更新履歴  : Rev 12.4.20 iOS5で表示されないバグを修正 by 田坂
'*  更新履歴　: Rev 13.2.22 PROCIDの値をSESSIONを使わずhiddenで対応 by 渡邉
'************************************************************************
	Dim xintHeight	'上部フレームの高さ
	
	'セッションチェック
	If Not cfPortalSessionChk Then Exit Sub
	
	'セッションの値設定
	Call cfSessionSet
	
	'ログイン種別に応じて検索フレームの大きさを設定
	If Session("ComType") = CInt(CON_ASPIT) Then
		xintHeight = 350
	Else
		xintHeight = 425
		If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
			'ﾀﾌﾞﾚｯﾄ端末
			xintHeight = 430
		End If
		If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		'ｽﾏｰﾄﾌｫﾝ端末
'			xintHeight = 420
			xintHeight = 450
		End If
	End If

	'使用ﾃﾞﾊﾞｲｽ判断 add Rev 11.1.26
	Call csSessionSetLogonDevice()

	'HTML作成
%>

<%'******** フォーム（検索部表示） ********%>
<body onload="frmKensaku.submit();">
<form name="frmKensaku" action="kensaku.asp" method="post" target="fraKensaku">
	<input type="hidden" name="hidProcid"     value="bbs">
	
	<%If Request("hidDispMode") = "" Then%>
	<input type="hidden" name="hidDispMode"   value="1">
	<input type="hidden" name="hidBBSAllCd"   value="<%= Request("hidBBSAllCd")%>">
	<%Else%>
	<input type="hidden" name="hidDispMode"   value="2">
	<input type="hidden" name="hidKeyWord"          value="<%= Request("hidSrcKeyWord")%>">
	<input type="hidden" name="hidKeyWordRdoAnd"    value="<%= Request("hidSrcKeyWordRdoAnd")%>">
	<input type="hidden" name="hidKeyWordChkTitle"  value="<%= Request("hidSrcKeyWordChkTitle")%>">
	<input type="hidden" name="hidKeyWordChkNaiyou" value="<%= Request("hidSrcKeyWordChkNaiyou")%>">
	<input type="hidden" name="hidKeyWordChkToukou" value="<%= Request("hidSrcKeyWordChkToukou")%>">
	<input type="hidden" name="hidFromYear"         value="<%= Request("hidSrcFromYear")%>">
	<input type="hidden" name="hidFromMonth"        value="<%= Request("hidSrcFromMonth")%>">
	<input type="hidden" name="hidFromDay"          value="<%= Request("hidSrcFromDay")%>">
	<input type="hidden" name="hidToYear"           value="<%= Request("hidSrcToYear")%>">
	<input type="hidden" name="hidToMonth"          value="<%= Request("hidSrcToMonth")%>">
	<input type="hidden" name="hidToDay"            value="<%= Request("hidSrcToDay")%>">
	<input type="hidden" name="hidChkImportant"     value="<%= Request("hidSrcChkImportant")%>">
	<input type="hidden" name="hidChkFile"          value="<%= Request("hidSrcChkFile")%>">
	<input type="hidden" name="hidChkUnread"        value="<%= Request("hidSrcChkUnread")%>">
	<input type="hidden" name="hidChkUnanswer"      value="<%= Request("hidSrcChkUnanswer")%>">
	<input type="hidden" name="hidChkWait"          value="<%= Request("hidSrcChkWait")%>">
	<input type="hidden" name="hidPrevSqlWhere"     value="<%= Request("hidSrcPrevSqlWhere")%>">
	
	<%End If%>
</form>
<script type="text/javascript">
    height_top = <%= xintHeight%>
    height_bottom = document.body.clientHeight - height_top - 30;
    document.write('<iframe src="null.asp" frameborder="0" scrolling="no" name="fraKensaku" width="100%" height="' + height_top + '"></iframe><br />');
    document.write('<iframe src="null.asp" frameborder="0" scrolling="no" name="fraMeisai" width="100%" height="' + height_bottom + '"></iframe><br />');
</script>
</body>
</html>
<%
End Sub
%>
