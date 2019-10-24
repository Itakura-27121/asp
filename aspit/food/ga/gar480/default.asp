<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : default.asp
'*  版数            : 001
'*  機能概要        : フレーム分割
'*  備考            :
'*  更新履歴        : 2004/06/09 Ver 001 版数を001とする  by 山村
'*                  : 2004/06/21 Ver 4.6.21 画面表示変更　（FCｻﾞｰ⇒R、FCｼﾞｰ⇒E)  by toho大森
'*                  : 2004/08/06 Ver 4.8.6 通常の売上報告書との統合  by toho大森
'*                  : 2006/03/09 Ver 6.3.9 累計FROMの判断条件修正  by 山村
'*                  : 2006/06/16 Ver 6.6.16 検索条件の「業態別」「地区別」に「店舗別」追加
'*                                          検索条件に「店舗順、金額順、客数順、客単価順」追加
'*                                          ActiveReport2.0対応 by T.Yoshimura
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<!-- Revision 6.6.16 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>売上報告書(F)</title>
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>

<%
	SESSION("PROCID") = "GAR480"
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
'2006/06/05 Ver 6.6.16 by T.Yoshimura----BEGIN
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
'2006/06/05 Ver 6.6.16 by T.Yoshimura----END
	%>
<% '2006/06/05 Ver 6.6.16 by T.Yoshimura----MODIFY rows="245px,*" => rows="265px,*" %>
	<frameset rows="265px,*" frameborder="YES" border="1" framespacing="1" cols="*">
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
end sub
%>
