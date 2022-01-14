<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 22.1.14 -->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2008/12/15 Ver 001 新規作成  by 北原
'*              : 2009/04/21 Ver 002 ﾒｰｶｰ機能追加 by tamura
'*              : 2009/07/17 Ver 003 最終更新日の初期表示を空欄にする by 鈴木
'*              : 2009/10/30 Ver 004 所得条件の追加 項目【業者食材CD】 追加 by Seike
'*              : 2010/03/30 Ver 005 SVF化 by 鈴木
'*              : 2010/08/30 Rev 10.8.30 企業依頼食材：存在する業者食材の場合、企業依頼として表示しない
'*              :                        企業依頼食材(一覧ピンク行)の説明文言追加 by M.Iiduka
'*              : 2010/10/14 Rev 10.10.14 企業ﾛｸﾞｲﾝ関連付ﾏｽﾀ遷移時処理を追加　by 神田
'*              : 2010/12/22 Rev 10.12.22 関連表示でASPIT使用期間を考慮  by 土井
'*              : 2010/12/22 Rev 10.12.22 レイアウト修正  by M.Iiduka
'*              : Rev 11.12.26 業者食材名称に"#"が含まれる場合にエラーとなるバグ修正 by 鈴木
'*              : Rev 12.2.10  検索条件にASPIT使用期間を追加 by 酒匂
'*              : Rev 12.7.30  詳細ボタン押下時、更新モードにならないバグを修正 by 田坂
'*              : Rev 14.6.24  ｶﾚﾝﾀﾞｰ追加 by 樋野
'*              : Rev 14.9.12  企業公開商品の抽出条件修正 by 末永
'*              : Rev 15.5.28  仕入先で企業複数選択して関連付け時、企業全体設定となるバグ修正 by tamura
'*              : Rev 17.3.16  企業が関連付けた場合のTBLFLG更新漏れ対応　by 土井
'*              : Rev 19.1.25  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) ASP画面遷移をPHP新画面へ切替 by 藤本
'*              : Rev 22.1.11  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'*              : Rev 22.1.14  No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
<%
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
	SESSION("PROCID") = "FMF030"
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
        xTopHeight = "250px"
    Else
        xTopHeight = "265px"
    End If

%>
<frameset id="fraParent" cols="*" frameborder="YES" border="1" framespacing="1" rows="<%=xTopHeight%>,*">
	<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,600px,110px">
		<!--タイトル部分のファイル指定(上右)-->
		<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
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
