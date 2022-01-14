<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 22.1.14 default.asp -->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2010/10/14 Ver 001 新規作成  by 神田
'*              : 2012/02/10 Rev 12.2.10  関連有無の条件にASPIT使用期間を追加 by 酒匂
'*              : 2014/06/27 Rev 14.6.27 カレンダー追加  by 樋野
'*              : Rev 15.5.13 商品関連は、M_FDB商品情報_商品基本他 も存在して商品関連有りとする様修正 by tamura
'*              : Rev 16.7.21 上記修正は、M_FDB商品関連_企業 には不要な条件であったため修正 by 土井
'*              : Rev 22.1.11  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'*              : Rev 22.1.14 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************

%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>商品関連付けマスタ</title>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

-->
</script>
</head>

<%
	SESSION("PROCID") = "FMF180"
	'メイン
	Call asMain
	
Sub asMain()

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub

	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))

Dim xUserAgent
Dim xTopHeight
    xUserAgent = LCase(Request.ServerVariables("HTTP_USER_AGENT"))
    If InStr(xUserAgent, "msie") > 0 Or InStr(xUserAgent, "trident") > 0 Then
        xTopHeight = "210px"
    Else
        xTopHeight = "235px"
    End If

%>
<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="<%=xTopHeight%>,*">
	<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,600px,110px">
		<!--タイトル部分のファイル指定(上右)-->
		<frame name="fraTitle" scrolling="no" src="../fmf030/title.asp" marginheight="5px" marginwidth="5px">
		<!--検索部分のファイル指定(上中)-->
		<frame name="fraKensaku" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
		<!--コマンドボタン部分のファイル指定(上左)-->
		<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
	</frameset>
	<!--明細部分のファイル指定(中)-->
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
