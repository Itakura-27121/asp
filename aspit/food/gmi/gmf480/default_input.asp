<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../gmf470/const470.asp"-->
<%
'************************************************************************
'*  ファイル名　  : default_input.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/05/09 Ver 001 版数を001とする  by 中本
'*				  : 2010/08/02 Rev 10.8.2 商品情報登録からの遷移を追加　by 神田
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>企業食材マスタ</title>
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

	If Request("hidMakerCd") <> "" Then
		'商品情報登録からの遷移時
		apstrSrc_Meisai = apstrSrc_Meisai & "&hidPhase=" & P_SKADD								'ﾌｪｲｽﾞ
		apstrSrc_Meisai = apstrSrc_Meisai & "&hidMakerCD=" & Request("hidMakerCd")				'ﾒｰｶｰｺｰﾄﾞ
		apstrSrc_Meisai = apstrSrc_Meisai & "&hidMakerPCd=" & Request("hidMakerPCd")			'ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ
		apstrSrc_Meisai = apstrSrc_Meisai & "&hidKyotuShohinCD=" & Request("hidKyotuShohinCD")	'共通商品ｺｰﾄﾞ
		apstrSrc_Meisai = apstrSrc_Meisai & "&hidMakerNm=" & Request("hidMakerNm")				'ﾒｰｶｰ名
		apstrSrc_Meisai = apstrSrc_Meisai & "&hidShohinNmCho=" & Request("hidShohinNmCho")		'商品名・長
		apstrSrc_Meisai = apstrSrc_Meisai & "&hidShohinNmKana=" & Request("hidShohinNmKana")	'ﾒｰｶｰ正式商品名(ｶﾅ)
		apstrSrc_Meisai = apstrSrc_Meisai & "&hidFDBFLG=" & Request("hidFDBFLG")				'FDBFLG
		apstrSrc_Meisai = apstrSrc_Meisai & "&hidTBLFLG=" & Request("hidTBLFLG")				'TBLFLG		

	Else
		'企業食材一覧から新規登録時	
		if cint(Request("hidFlg")) = 0 then
			apstrSrc_Meisai = apstrSrc_Meisai & "&hidPhase=" & P_SKADD 
		else
			apstrSrc_Meisai = apstrSrc_Meisai & "&txtKShokuCd=" & Request("hidSyokuzaiCD")
			apstrSrc_Meisai = apstrSrc_Meisai & "&hidPhase=" & P_UKUPD 
		end if
	End If
	apstrSrc_Meisai = apstrSrc_Meisai & "&hidInfoPtn=3"
	apstrSrc_Meisai = apstrSrc_Meisai & "&hidProgID=GMF480"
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
