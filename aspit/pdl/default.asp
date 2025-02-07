<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 25.2.7 -->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : ダウンロード
'*  備考        :
'*  更新履歴    : 2009/09/14 Rev 9.9.14 新規作成  by M.Iiduka
'*              : Rev 14.10.22 セッションチェックが行われない不具合の対応 by 末永
'*              : Rev 18.7.23  No.18_014 ポータル機能強化 ポータルURLを定数に置換 by 鈴木
'*              : Rev 22.1.11  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'*              : Rev 25.2.7   V2A9-1196 TOPページのダウンロードに動画を上げてほしい (help-13000)  by 吉村
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../food/common/include.asp"-->
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/putlog.asp"-->


<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>ダウンロード</title>
<style>
#containerKensaku {
	position: absolute;
	top: 0;
	left: 0;
	width: 100%;
	height: 340px;
}
#containerList {
	position: absolute;
	top: 340px;
	right: 0;
	width: calc(100% - 20px);
	height: calc(100% - 342px);
}
iframe {
	border: none;
	height: 100%;
	width: 100%;
}
</style>
</head>
<%
	SESSION("PROCID") = "inf"
	'メイン
	Call asMain
	
Sub asMain()
	'セッションチェック
	If Not cfPortalSessionChk Then Exit Sub
		
	'セッションの値設定
	Call cfSessionSet
	
%>
<body onload="frmDefault.submit();">
	<%'******** フォーム（検索部表示） ********%>
	<form name="frmDefault" action="kensaku.asp" method="post" target="fraKensaku">
		<input type="hidden" name="hidListPhase" value="<%= Request("hidListPhase")%>">
		<input type="hidden" name="hidHoziJouken" value="<%= Request("hidHoziJouken")%>">
		<input type="hidden" name="hidHoziFileKbn" value="<%= Request("hidHoziFileKbn")%>">
		<input type="hidden" name="hidHoziKeyword" value="<%= Request("hidHoziKeyword")%>">
		<input type="hidden" name="hidHoziKeywordKoumoku" value="<%= Request("hidHoziKeywordKoumoku")%>">
		<input type="hidden" name="hidHoziKeywordGaiyou" value="<%= Request("hidHoziKeywordGaiyou")%>">
		<input type="hidden" name="hidHoziAndOr" value="<%= Request("hidHoziAndOr")%>">
		<input type="hidden" name="hidHoziDateFromY" value="<%= Request("hidHoziDateFromY")%>">
		<input type="hidden" name="hidHoziDateFromM" value="<%= Request("hidHoziDateFromM")%>">
		<input type="hidden" name="hidHoziDateFromD" value="<%= Request("hidHoziDateFromD")%>">
		<input type="hidden" name="hidHoziDateToY" value="<%= Request("hidHoziDateToY")%>">
		<input type="hidden" name="hidHoziDateToM" value="<%= Request("hidHoziDateToM")%>">
		<input type="hidden" name="hidHoziDateToD" value="<%= Request("hidHoziDateToD")%>">
		<input type="hidden" name="hidHoziNew" value="<%= Request("hidHoziNew")%>">
		<input type="hidden" name="hidHoziTaishou" value="<%= Request("hidHoziTaishou")%>">
		<input type="hidden" name="hidHoziSentaku" value="<%= Request("hidHoziSentaku")%>">
		<input type="hidden" name="hidMeisaiFlg" value="<%= Request("hidMeisaiFlg")%>"> <%'1:掲載日範囲指定あり%>
	</form>
    <div id="containerKensaku">
        <iframe name="fraKensaku" src="null.asp"></iframe>
    </div>
    <div id="containerList">
        <iframe name="fraList" src="null.asp"></iframe>
    </div>
    
</body>
<script Language="JavaScript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
</html>
<%
end sub
%>
