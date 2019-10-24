<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名	: default.asp
'*  版数		: 011
'*  機能概要	: フレーム分割
'*  備考		:
'*  更新履歴	: 2001/08/09 Ver 001 版数を001とする  by 林田
'*				: 2002/01/10 Rev.1.1.1 B_日別実働時間F→VA_日別実働時間に変更 By J.Y
'*				: 2002/04/03 Rev.1.2.1 dllの個別設定対応 By miyagi
'*				: 2002/04/24 Rev 1.3.1 ①DLL名の定数化②帳票作成処理開始ﾒｯｾｰｼﾞ表示  by 中本
'*				: 2002/05/01 Rev 1.4.1 年度の取得関数変更  by 宮城
'*				: 2002/06/17 Rev 1.5.1 店舗開店日・閉店日追加対応  by 中本
'*				: 2003/06/16 Rev 3.6.16 初期表示日付を変更  by 山村
'*				: 2003/11/21 Rev 3.11.27 勤怠予定表示によるレイアウト変更  by 山村
'*				: 2004/08/06 Rev 4.8.6 前年同様日比較対応に伴いFC売上報告書と統合  by 山村
'*				: 2006/06/16 Ver 6.6.16 検索条件の「業態別」「地区別」に「店舗別」追加
'*              :                       検索条件に「店舗順、金額順、客数順、客単価順」追加
'*              :                       ActiveReport2.0対応 by T.Yoshimura
'*				: 2010/04/16 Rev 10.4.16 SVF化、FCｼﾞｰｻﾞｰ・SVR機能追加、新ﾌｫｰﾏｯﾄ追加 by 鈴木
'*　　　　　　　: 2011/02/10 Rev 11.2.10 総売上表示対応 by 神田
'************************************************************************
%>
<html>
<!-- Revision 11.2.10 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<title>売上報告書</title>
</head>

<%
	SESSION("PROCID") = "GAR050"
	'メイン
	Call asMain
%>

<%
Sub asMain()
	
	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
%>
<frameset rows="285px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<frameset cols="*,430px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
		<!--検索部分のファイル指定(上中)-->
		<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="5px">
		<!--コマンド部分のファイル指定(上右)-->
		<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
	</frameset>
	<!--ﾌﾟﾚﾋﾞｭｰ部分のファイル指定(上中)-->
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
End Sub
%>
