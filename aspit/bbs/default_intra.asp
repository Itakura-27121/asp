<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<!--#INCLUDE FILE="../food/common_t/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : default_intra.asp
'*  機能概要　　　: 初期画面を表示(社内情報交換)
'*  備考　　　　　:
'*  更新履歴	  : 2009/08/31 Rev 9.8.31 新規作成 by 鈴木
'*  更新履歴      : 2011/01/26 Rev 11.1.26 iPad/iPhone対応を追加  by 神田
'*  更新履歴      : Rev 11.8.9 Android端末対応(Includeするﾌｧｲﾙをcommon_t以下に変更) by 神田
'*  更新履歴      : Rev 12.4.20 iOS5で表示されないバグを修正 by 田坂
'*  更新履歴　　　: Rev 13.2.22 PROCIDの値をSESSIONを使わずhiddenで対応 by 渡邉
'************************************************************************
%>

<HTML>
<!--Revision 12.4.20 -->
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script type="text/javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</SCRIPT>
<TITLE>社内情報交換</TITLE>
</HEAD>

<%
	'PGID設定
	'SESSION("PROCID") = "Intra"
	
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
			xintHeight = 420
		End If
	End If
	
	'HTML作成	
%>

<%'******** フォーム（検索部表示） ********%>
<body onload="frmKensaku.submit();">
<FORM name="frmKensaku" action="kensaku.asp" method="post" target="fraKensaku">
	<INPUT type="hidden" name="hidProcid"     value="Intra">
	
	<%If Request("hidDispMode") = "" Then%>
	<INPUT type="hidden" name="hidDispMode"   value="1">
	<%Else%>
	<INPUT type="hidden" name="hidDispMode"   value="2">
	<INPUT type="hidden" name="hidKeyWord"          value="<%= Request("hidSrcKeyWord")%>">
	<INPUT type="hidden" name="hidKeyWordRdoAnd"    value="<%= Request("hidSrcKeyWordRdoAnd")%>">
	<INPUT type="hidden" name="hidKeyWordChkTitle"  value="<%= Request("hidSrcKeyWordChkTitle")%>">
	<INPUT type="hidden" name="hidKeyWordChkNaiyou" value="<%= Request("hidSrcKeyWordChkNaiyou")%>">
	<INPUT type="hidden" name="hidKeyWordChkToukou" value="<%= Request("hidSrcKeyWordChkToukou")%>">
	<INPUT type="hidden" name="hidFromYear"         value="<%= Request("hidSrcFromYear")%>">
	<INPUT type="hidden" name="hidFromMonth"        value="<%= Request("hidSrcFromMonth")%>">
	<INPUT type="hidden" name="hidFromDay"          value="<%= Request("hidSrcFromDay")%>">
	<INPUT type="hidden" name="hidToYear"           value="<%= Request("hidSrcToYear")%>">
	<INPUT type="hidden" name="hidToMonth"          value="<%= Request("hidSrcToMonth")%>">
	<INPUT type="hidden" name="hidToDay"            value="<%= Request("hidSrcToDay")%>">
	<INPUT type="hidden" name="hidChkImportant"     value="<%= Request("hidSrcChkImportant")%>">
	<INPUT type="hidden" name="hidChkFile"          value="<%= Request("hidSrcChkFile")%>">
	<INPUT type="hidden" name="hidChkUnread"        value="<%= Request("hidSrcChkUnread")%>">
	<INPUT type="hidden" name="hidChkUnanswer"      value="<%= Request("hidSrcChkUnanswer")%>">
	<INPUT type="hidden" name="hidChkWait"          value="<%= Request("hidSrcChkWait")%>">
	<INPUT type="hidden" name="hidPrevSqlWhere"     value="<%= Request("hidSrcPrevSqlWhere")%>">
	
	<%End If%>
</FORM>
<script type="text/javascript">
    height_top = <%= xintHeight%>
    height_bottom = document.body.clientHeight - height_top - 30;
    document.write('<iframe src="null.asp" frameborder="0" scrolling="no" name="fraKensaku" width="100%" height="' + height_top + '"></iframe><br />');
    document.write('<iframe src="null.asp" frameborder="0" scrolling="no" name="fraMeisai" width="100%" height="' + height_bottom + '"></iframe><br />');
</script>
</body>
</HTML>
<%
End Sub
%>
