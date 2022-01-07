<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 22.1.4 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<%
'************************************************************************
'*  ファイル名　　: default.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2004/09/13 Rev 4.9.13 版数を001とする  by 山村
'*  　　　　　　　: 2005/09/02 Rev 5.9.2 レスポンスアップ対応  by toho大森
'*  　　　　　　　: 2005/09/10 Rev 5.9.10 レスポンスアップ対応(更新部)  by toho大森
'*  　　　　　　　: 2005/11/07 Rev 5.11.7 バグ対応  by toho大森
'*  　　　　　　　: 2005/11/11 Rev 5.11.11 レスポンスアップ対応  by yamamura
'*  　　　　　　　: 2007/04/02 Rev 7.4.2 旧仕入先がNULLの場合のバグ修正  by yamamura
'* 　             : 2008/07/07 Rev 8.7.7 棚卸単位変換対応、FC統合のためID変更(ggf280→ggf201) by 大庭
'*                : 2009/01/21 Rev 9.1.21 複数棚卸単位対応 by 大庭
'*                : 2009/06/05 Rev 9.6.4 分類別棚卸対応 by 大庭
'*                : Rev 11.9.8 ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝ対応 by 神田
'*				  : Rev 11.12.8 単価洗替え対応 by 酒匂
'*				　: Rev 14.1.20 入力状況チェック機能追加 by 酒匂
'*			　    : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
<%
	SESSION("PROCID") = "GGF201"
		
	'メイン
	Call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))

	'使用ﾃﾞﾊﾞｲｽﾁｪｯｸ
	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		'ﾀﾌﾞﾚｯﾄの場合
		Response.Redirect("../ggf200/kensaku_tablet.asp")
		Exit Sub
	ElseIf cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		'ｽﾏｰﾄﾌｫﾝの場合
		Response.Redirect("../ggf200/kensaku_smartphone.asp")
		Exit Sub
	End If
	
	'PCの場合
	Call asMakeDefault_PC()

End Sub
%>

<%
Sub asMakeDefault_PC()
'************************************************************************
'*  関数名　　: Sub asMakeDefault_PC() 
'*  機能概要　: PC用Frame作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.9.8 新規作成 by 神田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>棚卸入力(F)</title>
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="187px,*">
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,680px,100px">
			<!--タイトル部分のファイル指定(上右)-->
			<frame name="fraTitle" scrolling="no" src="../ggf200/title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="no" src="list.asp" marginheight="5px" marginwidth="5px">
			<!--コマンドボタン部分のファイル指定(上左)-->
			<frame name="fraCommand" scrolling="no" src="../ggf200/command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--プレビュー部分のファイル指定(中)-->
		<frame name="fraMeisai" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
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
