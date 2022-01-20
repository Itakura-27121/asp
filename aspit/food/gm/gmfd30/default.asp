<%@ Language=VBScript %>
<% Option Explicit %>
<!--Revision 22.1.20 -->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2006/07/26 Ver 6.7.26 新規作成  by by T.Yoshimura
'*              : Rev 12.5.25 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*              : Rev 21.12.27 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'*              : Rev 22.1.20  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>メニュー分類選択マスタ</title>
</head>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</SCRIPT>
<%
	SESSION("PROCID") = "GMFD30"
	'メイン
	call asMain
	
Sub asMain()
Dim apstrLeftFrameRows
Dim apstrfraCommandSrc

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	if Request("type") <> "menu" then
		apstrLeftFrameRows = "*,335px"
		apstrfraCommandSrc = "command.asp?type=bunrui"
	else
		apstrLeftFrameRows = "*,200px"
		apstrfraCommandSrc = "command.asp?type=menu"
	end if
	
	%>
<frameset cols="295px,*" frameborder="YES" border="1" FRAMESPACING="1" rows="*"> 
	<frameset rows="<% =apstrLeftFrameRows %>" frameborder="YES" border="1" FRAMESPACING="1" cols="*">
		<!--リスト部分のファイル指定(左上)-->
		<frame name="fraList" scrolling="auto" src="../null.asp" MARGINHEIGHT="5px" MARGINWIDTH="5px">
		<!--絞り込み部分のファイル指定(左下)-->
		<frame name="fraShiborikomi" scrolling="no" src="../null.asp" MARGINHEIGHT="5px" MARGINWIDTH="5px">
	</frameset>
	<frameset rows="55px,*" frameborder="YES" border="1" FRAMESPACING="1" cols="*">
		<frameset cols="*,190px" frameborder="YES" border="1" FRAMESPACING="1" rows="*"> 
			<!--タイトル部分のファイル指定(上中)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" MARGINHEIGHT="5px" MARGINWIDTH="5px">
			<!--コマンドボタン部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="<% =apstrfraCommandSrc %>" MARGINHEIGHT="5px" MARGINWIDTH="5px">
		</frameset>
		<!--明細部分のファイル指定(右下)-->
		<frame name="fraMeisai" scrolling="auto" src="../null.asp" MARGINHEIGHT="5px" MARGINWIDTH="5px">
	</frameset>
</frameset>

<!--フレームが使用できないブラウザでの処理-->
<noframes>
	<body>
		<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。</p>
	</body>
</noframes>
</html>
	<%
end sub
%>
