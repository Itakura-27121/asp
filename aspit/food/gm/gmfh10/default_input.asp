<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : default_input.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 新規画面・更新画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2010/08/09 Ver 001 版数を001とする  by 神田
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="vbscript_const.asp" -->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>取扱商品マスタ</title>
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>

<%
	SESSION("PROCID") = "GMFH10"
	
	'メイン
	Call asMain
	
Sub asMain()

	Dim apstrSrc_Meisai		'fraMeisaiのsrc部分のHTML

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'取扱商品ﾏｽﾀへ
	apstrSrc_Meisai = "meisai_toriatsukai.asp"
	
	'取扱商品ﾏｽﾀから遷移時
	If Request("hidMakerCD") = "" Then
		apstrSrc_Meisai = apstrSrc_Meisai & "?hidPhase=" & Request("hidPhase")			'ﾌｪｲｽﾞ
	'商品情報登録から遷移時
	Else
		apstrSrc_Meisai = apstrSrc_Meisai & "?hidPhase=" & G_CON_SHINKI					'ﾌｪｲｽﾞ
	End If
	apstrSrc_Meisai = apstrSrc_Meisai & "&hidGyoshaCd=" & Request("hidGyosyaCd")		'業者ｺｰﾄﾞ
	apstrSrc_Meisai = apstrSrc_Meisai & "&hidGSyokuzaiCd=" & Request("hidSyokuzaiCD")	'食材ｺｰﾄﾞ
	
	'===商品情報遷移情報========
	If Request("hidMakerCD") <> "" Then
		apstrSrc_Meisai = apstrSrc_Meisai & "&hidMakerCd=" & Request("hidMakerCD")			'ﾒｰｶｰｺｰﾄﾞ
		apstrSrc_Meisai = apstrSrc_Meisai & "&hidMakerPCd=" & Request("hidMakerPCd")		'ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ
		apstrSrc_Meisai = apstrSrc_Meisai & "&hidCoShohin=" & Request("hidKyotuShohinCD")	'共通商品ｺｰﾄﾞ
		apstrSrc_Meisai = apstrSrc_Meisai & "&hidFDBFLG=0"									'FDBFLG
		apstrSrc_Meisai = apstrSrc_Meisai & "&hidITFCode=0"									'ITFｺｰﾄﾞ
		apstrSrc_Meisai = apstrSrc_Meisai & "&hidMakerNm=" & Request("hidMakerNm")			'ﾒｰｶｰ名
		apstrSrc_Meisai = apstrSrc_Meisai & "&hidShohinNmCho=" & Request("hidShohinNmCho")	'商品名・長
		apstrSrc_Meisai = apstrSrc_Meisai & "&hidShohinNmKana=" & Request("hidShohinNmKana")'ﾒｰｶｰ正式商品名(ｶﾅ)
		apstrSrc_Meisai = apstrSrc_Meisai & "&hidShohinkbn=0"								'商品情報管理区分
	End If
	
	%>
	<frameset rows="70px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,115px"  frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle_Input" scrolling="no" src="title_toriatsukai.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand_Input" scrolling="no" 
				   src="command_toriatsukai.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--一覧部分のファイル指定(下)-->
		<frame name="fraMeisai_Input" noresize scrolling="auto" src="<%=apstrSrc_Meisai%>" marginheight="5px" marginwidth="5px">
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
