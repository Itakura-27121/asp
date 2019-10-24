<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : default_input.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 業者企業食材ﾏｽﾀ POP表示画面
'*  備考　　　　　:
'*  更新履歴　　　: 2010/08/05 Ver 001 版数を001とする  by 神田
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->


<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<title>業者企業食材マスタ</title>

</HEAD>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</SCRIPT>
<%
	SESSION("PROCID") = "GMF210"
		
	'メイン
	call asMain
	
Sub asMain()
	Dim apstrSrc_Meisai		'fraMeisaiのsrc部分のHTML
	Dim apstrSrc_Command	'fraCommandのsrc部分のHTML

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	'業者企業食材マスタへ
	apstrSrc_Meisai = "meisai.asp?hidPhase=10"												'ﾌｪｲｽﾞ(商品情報遷移時)
	apstrSrc_Meisai = apstrSrc_Meisai & "&hidGyosyaCd=" & Session("wk_ComCD")				'業者ｺｰﾄﾞ

	'===商品情報登録からの遷移情報====
	apstrSrc_Meisai = apstrSrc_Meisai & "&hidMakerCD=" & Request("hidMakerCd")				'ﾒｰｶｰｺｰﾄﾞ
	apstrSrc_Meisai = apstrSrc_Meisai & "&hidMakerPCd=" & Request("hidMakerPCd")			'ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ
	apstrSrc_Meisai = apstrSrc_Meisai & "&hidCoShohin=" & Request("hidKyotuShohinCD")		'共通商品ｺｰﾄﾞ
	apstrSrc_Meisai = apstrSrc_Meisai & "&hidITFCode="										'ITFｺｰﾄﾞ
	apstrSrc_Meisai = apstrSrc_Meisai & "&hidFDBFLG=" & Request("hidFDBFLG")				'FDBFLG

	apstrSrc_Meisai = apstrSrc_Meisai & "&hidMakerNm=" & Request("hidMakerNm")				'ﾒｰｶｰ名
	apstrSrc_Meisai = apstrSrc_Meisai & "&hidShohinNmCho=" & Request("hidShohinNmCho")		'商品名・長
	apstrSrc_Meisai = apstrSrc_Meisai & "&hidShohinNmKana=" & Request("hidShohinNmKana")	'ﾒｰｶｰ正式商品名(ｶﾅ)
	
	If Request("hidMakerCd") <> "" Then
		apstrSrc_Meisai = apstrSrc_Meisai & "&hidShohinFLG=" & 1	'商品情報登録からの遷移ﾌﾗｸﾞ
	End If
	
	'==取扱商品ﾏｽﾀからの遷移情報==
	apstrSrc_Meisai = apstrSrc_Meisai & "&hidGSyokuzaiCd=" & Request("hidGSyokuzaiCd")		'業者食材ｺｰﾄﾞ
	
	%>
	<frameset rows="105px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,115px"  frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp?hidInputFlg=1" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand_input" scrolling="no" 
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

