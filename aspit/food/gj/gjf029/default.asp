<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../gjf020/common.asp"-->
<%
'************************************************************************
'*	ファイル名	: default.asp
'*	機能概要	: 初期画面を表示
'*	備考		:
'*	更新履歴	: Rev.11.6.22 CK在庫管理対応 by 田坂
'*				: Rev 12.6.13 【案件No.369】[IBK] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*				: Rev 12.8.21 gjf029ダウンロード機能追加 by 酒匂
'*				: Rev 12.9.12 【案件No.12_016】発注コメント機能追加対応 by tamura
'************************************************************************
%>
<html>
<!-- Revision 12.9.12 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<script language="javascript">
<!--

history.forward(); 

-->
</script>

<title><%=P_CON_TITLE%></title>
</head>

<%
	SESSION("PROCID") = P_CON_PROGRAM_ID_KIGYOU
	
	'メイン
	Call asMain
%>

<%
Sub asMain()

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	' 現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))
	
%>
<frameset rows="170px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<frameset cols="*,430px,130px" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="../gjf020/title.asp" marginheight=5px marginwidth=5px>
		<!--検索部分のファイル指定(上右)-->
		<frame name="fraKensaku" scrolling="no"
		 src="../gjf020/kensaku.asp?hidSelectKigyoCd=<%=Request("hidKigyoCd")%>&hidHattyubi=<%=Request("hidHattyubi")%>
						&hidKigyouNm=<%=Request("hidKigyouNm")%>&hidShimeTime=<%=Request("hidShimeTime")%>
						&hidTaisyoTnp=<%=Request("hidTaisyoTnp")%>&hidrdoJyoken=<%=Request("hidrdoJyoken")%>" marginheight=5px marginwidth=5px>
		<!--コマンド部分のファイル指定(上右)-->
		<frame name="fraCommand" scrolling="no"
		 src="../gjf020/command.asp?hidSelectKigyoCd=<%=Request("hidKigyoCd")%>&hidHattyubi=<%=Request("hidHattyubi")%>
						&hidKigyouNm=<%=Request("hidKigyouNm")%>" marginheight=5px marginwidth=5px>
	</frameset>
	<!--明細部分のファイル指定(下)-->
	<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight=5px marginwidth=5px>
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
