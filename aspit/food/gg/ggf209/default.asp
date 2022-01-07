<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 22.1.4 default.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->

<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2002/01/18 Ver 001 版数を001とする  by 田代
'*              : 2002/04/25 Rev 1.1.0 棚卸日初期表示変更 by 中本
'*              : 2004/05/25 Rev 4.5.25 バグ修正対応 by 山村
'*              : 2004/09/23 Rev 4.9.23 FC棚卸統合(meisai.asp) by 山村
'*              : 2005/11/11 Rev 5.11.11 店舗選択部増幅 by 山村
'*              : 2008/07/07 Rev 8.7.7 棚卸単位変換対応、FC統合(ggf280→ggf200) by 大庭
'*              : 2009/01/21 Rev 9.1.21 複数棚卸単位対応 by 大庭
'*              : 2009/05/03 Rev 9.5.3 バグ修正 by 山村
'*              : 2009/06/05 Rev 9.6.4 分類別棚卸対応 by 大庭
'*              : Rev 11.7.16 ﾄﾗﾝｻﾞｸｼｮﾝの修正 by 鈴木
'*              : Rev 11.9.7 更新時に棚卸数を再度取得するよう修正 by 東嶋
'*              : Rev 11.9.8 ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝ対応 by 神田
'*              : Rev 11.12.8 単価洗替え対応 by 酒匂
'*              : Rev 12.2.15 VX100対応 by 鈴木
'*              : Rev 12.8.2  棚卸単価=0による除算ｴﾗｰ対応 by 土井
'*              : Rev 13.5.15 最新単価検索時の更新処理エラー対応 by 高木
'*              : Rev 13.11.6 棚卸制御区分対応、バグ修正 by 原田
'*              : Rev 14.1.20 入力状況チェック機能追加 by 酒匂 
'*              : Rev 14.2.20 入力状況検索機能追加 by 福岡
'*              : Rev 14.2.27 ggf200より移植 アメイズ仕様 by tamura
'*              : Rev 14.9.9  デバイス判別修正 by 吉村
'*              : Rev 14.9.30 月別総平均単価の計算方法をアメイズ仕様に変更 by 田坂
'*              : Rev 14.11.4 翌月棚卸単価計算時の不具合を修正 by 田坂
'*              : Rev 20.1.22  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*              : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
<%
	SESSION("PROCID") = "GGF209"

	Call asMain()



Sub asMain()

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))


	'使用ﾃﾞﾊﾞｲｽﾁｪｯｸ
	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		'ﾀﾌﾞﾚｯﾄの場合
		Response.Redirect("kensaku_tablet.asp")
		Exit Sub
	ElseIf cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		'ｽﾏｰﾄﾌｫﾝの場合
		Response.Redirect("kensaku_smartphone.asp")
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
<title>棚卸入力</title>
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="185px,*">
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,610px,100px">
			<!--タイトル部分のファイル指定(上右)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="no" src="list.asp" marginheight="5px" marginwidth="5px">
			<!--コマンドボタン部分のファイル指定(上左)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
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
