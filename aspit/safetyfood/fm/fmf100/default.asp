<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 22.6.8 -->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : Rev 9.11.4   新規作成  by Seike
'*              : Rev 10.7.12  項目名出力・食材情報を追加　by 神田
'*              : Rev 14.7.2   食の安心２次対応　by 樋野
'*              :              「非公開商品制御」選択時の不具合を修正　by 末永
'*              : Rev 20.11.13 No.165 食の安心情報サービスへのアレルゲン一覧表の機能追加（s-1037） by 鈴木
'*              : Rev 22.1.12  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'*              : Rev 22.6.8   V2A9-278 食の安心情報サービス　アレルゲン項目追加対応（s-1128）by 横尾
'************************************************************************
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>商品情報条件設定</title>
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
</head>

<%
	SESSION("PROCID") = "FMF100"
	'メイン
	call Main

Sub Main()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub

	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	'照会画面からの偏移時のみフラグがon
	if Request("hidShokaiflg")<>"" then
		call EDITHTMLShokai()	'照会画面偏移時
	else
		call EDITHTML()			'通常画面
	end if

end sub
%>
<%Sub EDITHTML()
'************************************************************************
'*  関数名      : Sub EDITHTML() 
'*  機能概要    : 通常用フレームセット
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2009/11/4 Rev 9.11.4 新規作成  by Seike
'*              : Rev 22.1.12  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
%>
	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="100px,*">
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,600px,110px">
			<!--タイトル部分のファイル指定(上右)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="5px">
			<!--コマンドボタン部分のファイル指定(上左)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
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
end sub
%>
<%Sub EDITHTMLShokai()
'************************************************************************
'*  関数名　　: Sub EDITHTMLShokai() 
'*  版数　　　: 001
'*  機能概要　: 照会画面偏移時フレームセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/4 Rev 9.11.4 新規作成  by Seike
'************************************************************************
%>
	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="100px,*">
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,110px">
			<!--タイトル部分のファイル指定(上右)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--コマンドボタン部分のファイル指定(上左)-->
			<frame name="fraCommand" scrolling="no" src="command.asp?hidShokaiflg=<%=Request("hidShokaiflg")%>&hidCreateData=<%=Request("hidCreateData")%>" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--明細部分のファイル指定(中)-->
		<frame name="fraMeisai" scrolling="auto" src="meisai.asp?hidShokaiflg=<%=Request("hidShokaiflg")%>&hidCreateData=<%=Request("hidCreateData")%>" marginheight="5px" marginwidth="5px">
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