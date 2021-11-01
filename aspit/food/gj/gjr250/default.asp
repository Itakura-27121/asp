<%@ Language=VBScript %>
<%Option Explicit%>
<!-- Revision 21.10.29 -->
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
'*  更新履歴    : 2010/03/02 Rev 10.3.2 新規作成 by M.Iiduka
'*              : 2010/05/13 Rev 10.5.13 業者情報の出力選択を追加 by 鈴木
'*              : 2011/09/15 Rev 11.9.15 仕入先ログイン時の金額非表示対応 by y.ikematsu
'*              : Rev 12.5.24 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>納品明細書</title>
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
</head>

<%
	SESSION("PROCID") = "GJR250"
	'メイン
	Call asMain
	
Sub asMain()

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub

	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))

%>
<frameset rows="225px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<frameset cols="*,580px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="../gjr200/title.asp" marginheight="5px" marginwidth="5px">
		<!--検索部分のファイル指定(上中)-->
		<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="5px">
		<!--コマンド部分のファイル指定(上右)-->
		<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
	</frameset>
	<!--明細部分のファイル指定(下)-->
	<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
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
