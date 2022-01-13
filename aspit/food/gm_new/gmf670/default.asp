<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 22.1.4-->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : フレーム分割
'*  備考        :
'*  更新履歴    : 2001/11/29 Ver 001 版数を001とする  by 山村
'*              : 2005/04/19 Rev 5.4.19 旧ﾊﾞｰｼﾞｮﾝの勤怠ｼｽﾃﾑに対応するため一部変更 by 山村
'*              : 2006/05/25 Rev 6.5.25 検索条件追加 by 山村
'*              : 2008/01/11 Ver 8.1.11 新環境バグ対応＊asErrorHTML修正 by 飯塚
'*              : 2008/01/11 Rev 9.12.16 勤怠自動打刻対応 by Seike
'*              : 2011/05/26 Rev 11.5.26 M_社員の項目追加に影響されないように対応 by 山村
'*              : Rev 11.9.6 管理区分2,3追加対応(M_社員⇒VM_社員を見る) by 池松
'*              : Rev 21.12.21 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'*              : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>従業員ダウンロード</title>
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<%
	SESSION("PROCID") = "GMF670"	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	'業者食材一覧
	%>
		<frameset rows="200px,*" frameborder="YES" border="1" framespacing="1" cols="*">
			<frameset cols="*,450px,105px" frameborder="YES" border="1" framespacing="1" cols="*">
				<!--タイトル部分のファイル指定(上左)-->
				<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
				<!--検索部分のファイル指定(上中)-->
				<frame name="fraSearch" scrolling="no" src="search.asp" marginheight="10px" marginwidth="5px">
				<!--コマンド部分のファイル指定(上右)-->
				<frame name="fraCommand" scrolling="no" src="command.asp?hidCommandPhase=0" marginheight="5px" marginwidth="5px">
			</frameset>
			<!--一覧部分のファイル指定(中)-->
				<!--一覧部分のファイル指定(下)-->
				<frame name="fraList" noresize scrolling="no" src="../null.asp" marginheight="0px" marginwidth="0px">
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
