<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : default_input.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/05/09 Ver 001 版数を001とする  by 中本
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../gmf470/const470.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>業者企業食材マスタ</title>
</head>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</SCRIPT>
<%
	SESSION("PROCID") = "GMF480"	
	'メイン
	call asMain
	
Sub asMain()
	Dim apstrSrc_Meisai		'fraMeisaiのsrc部分のHTML
	Dim apstrSrc_Command	'fraCommandのsrc部分のHTML

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'企業食材マスタへ
	apstrSrc_Meisai = "../gmf470/meisai.asp?hidKigyoCD=" & Request("hidKigyoCd") 
	apstrSrc_Meisai = apstrSrc_Meisai & "&hidPhase=" & P_SGADD 
	apstrSrc_Meisai = apstrSrc_Meisai & "&txtKShokuCd=" & Request("hidKSyokuzaiCD")
	apstrSrc_Meisai = apstrSrc_Meisai & "&hidShokuzaiID=" & Request("hidID")
	apstrSrc_Meisai = apstrSrc_Meisai & "&hidInfoPtn=3"
	apstrSrc_Meisai = apstrSrc_Meisai & "&hidProgID=GMF430"
	%>
	<frameset rows="105px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,115px"  frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle_Input" scrolling="no" src="title_input.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" 
				   src="command_input.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--一覧部分のファイル指定(下)-->
		<frame name="fraMeisai" noresize scrolling="auto" src="<%=apstrSrc_Meisai%>" marginheight="5px" marginwidth="5px">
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
