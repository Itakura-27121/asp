<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 24.4.5 -->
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
'*  更新履歴    : 2001/03/26 Ver 001 版数を001とする  by白石
'*              : 2001/11/07 Ver 001 項目追加  by山村
'*              : 2001/12/13 Ver 002 チェック方法変更  by  宮城
'*              : 2002/07/16 Ver 1.2.0 本部売価入力時に店舗売価に反映させる  by 宮城
'*              : 2004/04/13 Ver 4.4.13 単価チェック修正  by 山村
'*              : 2005/08/10 Rev5.8.10 検索条件追加対応 by 安倍
'*              : 2010/06/29 Rev10.6.29 相場品の反映条件の修正（修正日付がNULLの場合の対応) by 山村
'*              : 2010/09/20 Rev10.9.20 修正日付がNULLの場合、承認にあがらないバグ修正 by 山村
'*              : Rev 14.2.25  M_業者企業食材_承認履歴更新処理追加 by 森川
'*              : Rev 19.3.28  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'*              : Rev 21.10.21 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'*              : Rev 22.1.18  No.323 【保守対応】業者食材単価マスタで更新ができない不具合 by 松尾
'*              : Rev 23.05.24 V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 山下
'*              : Rev 24.4.5 V2A9-1037 Fullstar 、チャットBOT埋め込み対応の件(help-11339) by 阿部
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>業者食材単価マスタ</title>

</head>

<%
	SESSION("PROCID") = "GMF440"	
	'メイン
	call Main
	
Sub Main()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<frameset rows="185px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,480px,120px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight=5px marginwidth=5px>
			<!--検索部分のファイル指定(上右)-->
			<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight=5px marginwidth=5px>
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight=5px marginwidth=5px>
		</frameset>
		<!--明細部分のファイル指定(下)-->
		<frame name="fraMeisai" scrolling="no" src="../null.asp" marginheight=5px marginwidth=5px>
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
<SCRIPT Language="JavaScript">
<!--
	history.forward();		//ブラウザの戻るボタンを無効化
-->
</SCRIPT>
