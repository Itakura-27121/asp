<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common_t/include_ForOld.asp"-->
<%	'新系互換のための共通JavaScript読み込み
	Call csIncludeCommonJavascriptHtmlHeader_ForOld()
'************************************************************************
'*  ?t?@?C?????@  : default.asp
'*  ?A???@?@?@?@?@: 001
'*  ?@?\?T?v?@?@?@: ???u?a?E?d?\?|
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@?@?@: 2001/10/02 Ver 001 ?A???d001?A?・?e  by ?E?μ?T?c
'*          ?@?@?@: Gbr040?d?I?X
'*          ?@?@?@: 2002/04/24 Rev 1.1.0 ?@DLL???I?e???≫?A???[?i?￢?????J?nO￣?°?T?\?|  by ???{
'*          ?@?@?@: 2002/06/19 Rev 1.2.0 ?H???n???C?A?I??    by ?{?e
'*          ?@?@?@: 2002/09/10 Rev 1.2.0 ?H???n???I?????a?R?????g?????o?d???I?X    by ?{?e
'*          ?@?@?@: 2003/01/09 Rev 1.2.1 ?I?U?u???u?u?t?I?C?3    by ?R?o
'*          ?@?@?@: 2004/02/04 Rev 4.2.4 ?l???i?I?]?A?o?a?a?I?d?@?\?I??    by toho?a?X
'*          ?@?@?@: 2005/04/04 Rev 5.4.4 ???[?N?Erpx?d?g?p?B?[???????C?A by nishimura
'*          　　　: 2005/06/01 Rev 5.6.1 FC判断部を型をそろえて比較するように修正 by nishimura
'*                : 2008/01/11 Ver 8.1.11 新環境バグ対応＊asDisplayMsg追加 by 飯塚
'*                : 2009/06/12 Ver 9.6.12 複数店舗選択機能追加、閉店店舗非表示対応 by 大庭
'*                : 2010/2/24 Ver 10.2.24 帳票SVF対応、FCR・SVR対応 By 大庭
'*    　 　　　	  : Rev 12.3.19 新勤怠管理対応  by 土井
'************************************************************************
%>
<html>
<!--Revision 12.3.19-->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<title>勤怠集計表(部署)</title>
</head>

<%
	SESSION("PROCID") = "TBR100"	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub

	' ユーザごとの画面呼び出し権限のチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	%>
	<frameset rows="170px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,510px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--ﾌﾟﾚﾋﾞｭｰ部分のファイル指定(下)-->
		<frame name="fraPreview" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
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
