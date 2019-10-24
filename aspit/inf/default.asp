<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../food/common/include.asp"-->
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名      : default.asp
'*  機能概要        : ASPITからのお知らせ
'*  備考            :
'*  更新履歴        : 2009/08/27 Rev 9.8.27 新規作成  by M.Iiduka
'*  更新履歴        : 2011/01/26 Rev 11.1.26 iPad/iPhone対応を追加  by 神田
'*  更新履歴        : Rev 12.4.20 iOS5で表示されないバグを修正 by 田坂
'*  更新履歴        : Rev 14.10.22 セッションチェックが行われない不具合の対応 by 末永
'************************************************************************
%>
<!-- Revision 14.10.22 -->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>ＡＳＰＩＴからのお知らせ</title>
</head>

<script type="text/javascript">
<!--
    // ブラウザの戻るボタンを無効化
    history.forward();
-->
</script>

<%
	SESSION("PROCID") = "inf"
	'メイン
	Call asMain
	
Sub asMain()
	
	
	'セッションチェック
	If Not cfPortalSessionChk Then Exit Sub
	
	'セッションの値設定
	Call cfSessionSet
	
	'使用ﾃﾞﾊﾞｲｽ判断 add Rev 11.1.26
	Call csSessionSetLogonDevice()

%>
<%'******** フォーム（検索部表示） ********%>
<body onload="frmDefault.submit();">
<form name="frmDefault" action="kensaku.asp" method="post" target="fraKensaku">
	<input type="hidden" name="hidListPhase" value="<%= Request("hidListPhase")%>">
	<input type="hidden" name="hidHoziJouken" value="<%= Request("hidHoziJouken")%>">
	<input type="hidden" name="hidHoziKensu" value="<%= Request("hidHoziKensu")%>">
	<input type="hidden" name="hidHoziCategory" value="<%= Request("hidHoziCategory")%>">
	<input type="hidden" name="hidHoziToukouTaishou" value="<%= Request("hidHoziToukouTaishou")%>">
	<input type="hidden" name="hidHoziKeyword" value="<%= Request("hidHoziKeyword")%>">
	<input type="hidden" name="hidHoziAndOr" value="<%= Request("hidHoziAndOr")%>">
	<input type="hidden" name="hidHoziKeywordTitle" value="<%= Request("hidHoziKeywordTitle")%>">
	<input type="hidden" name="hidHoziKeywordNaiyou" value="<%= Request("hidHoziKeywordNaiyou")%>">
	<input type="hidden" name="hidHoziDateFromY" value="<%= Request("hidHoziDateFromY")%>">
	<input type="hidden" name="hidHoziDateFromM" value="<%= Request("hidHoziDateFromM")%>">
	<input type="hidden" name="hidHoziDateFromD" value="<%= Request("hidHoziDateFromD")%>">
	<input type="hidden" name="hidHoziDateToY" value="<%= Request("hidHoziDateToY")%>">
	<input type="hidden" name="hidHoziDateToM" value="<%= Request("hidHoziDateToM")%>">
	<input type="hidden" name="hidHoziDateToD" value="<%= Request("hidHoziDateToD")%>">
	<input type="hidden" name="hidHoziTemp" value="<%= Request("hidHoziTemp")%>">
	<input type="hidden" name="hidHoziJuyo" value="<%= Request("hidHoziJuyo")%>">
	<input type="hidden" name="hidHoziSentaku" value="<%= Request("hidHoziSentaku")%>">
	<input type="hidden" name="hidKensakuHoukou" value="<%= Request("hidKensakuHoukou")%>">
	<input type="hidden" name="hidRcdNumber" value="<%= Request("hidRcdNumber")%>">
</form>
<script type="text/javascript">
    height_top = 350
    height_bottom = document.body.clientHeight - height_top - 30;
    document.write('<iframe src="null.asp" frameborder="0" scrolling="no" name="fraKensaku" width="100%" height="' + height_top + '"></iframe><br />');
    document.write('<iframe src="null.asp" frameborder="0" scrolling="no" name="fraList" width="100%" height="' + height_bottom + '"></iframe><br />');
</script>
</body>
</html>
<%
End Sub
%>