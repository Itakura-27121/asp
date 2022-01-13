<%@ Language=VBScript %>
<% Option Explicit %>
<!--Revision 22.1.13 -->
<%
'************************************************************************
'*  ファイル名  : popdefault.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2008/12/01 Ver 8.12.1 新規作成 by 山村
'*              : 2009/05/28 Ver 9.5.18 食材10件ごとに改ページ、新規食材追加対応 by 鈴木
'*              : 2009/11/09 Ver 9.11.9 商品情報管理区分･取扱終了日を食材の検索条件に追加 by 鈴木
'*              : 2010/09/09 Ver 10.9.9 新規メール区分設定条件変更 by 樋野
'*              : Rev 20.11.16 No.165 食の安心情報サービスへのアレルゲン一覧表の機能追加（s-1037） by 鈴木
'*              : Rev 22.1.13  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common/include.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>業者食材一覧</title>

</head>

<script language="javascript">
<!--
	history.forward(); 
-->
</script>
<%
	SESSION("PROCID") = "FMF050"

	'メイン
	Call Main
	
Sub Main()

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
%>
<frameset rows="50%,50%" frameborder="YES" border="1" FRAMESPACING="1"> 
	<!--業者食材一覧のファイル指定(上)-->
<%
    Dim xMeisaiUrl
    xMeisaiUrl = "popmeisai.asp"
    xMeisaiUrl = xMeisaiUrl & "?ShokuzaiCDFr="         & request("ShokuzaiCDFr")
    xMeisaiUrl = xMeisaiUrl & "&ShokuzaiName="         & request("ShokuzaiName")
    xMeisaiUrl = xMeisaiUrl & "&ShokuzaiName="         & request("ShokuzaiName")
    xMeisaiUrl = xMeisaiUrl & "&ShokuzaiCDTo="         & request("ShokuzaiCDTo")
    xMeisaiUrl = xMeisaiUrl & "&selSiire="             & request("selSiire")
    xMeisaiUrl = xMeisaiUrl & "&selMacroTax="          & request("selMacroTax")
    xMeisaiUrl = xMeisaiUrl & "&rdoShohinExist="       & request("rdoShohinExist")
    xMeisaiUrl = xMeisaiUrl & "&chkAddNotHandling="    & request("chkAddNotHandling")
    xMeisaiUrl = xMeisaiUrl & "&txtShohinName="        & request("txtShohinName")
    xMeisaiUrl = xMeisaiUrl & "&rdoShohinName="        & request("rdoShohinName")
    xMeisaiUrl = xMeisaiUrl & "&txtKikaku="            & request("txtKikaku")
    xMeisaiUrl = xMeisaiUrl & "&rdoKikaku="            & request("rdoKikaku")
    xMeisaiUrl = xMeisaiUrl & "&hidMakerName="         & request("hidMakerName")
    xMeisaiUrl = xMeisaiUrl & "&hidJICFS="             & request("hidJICFS")
    xMeisaiUrl = xMeisaiUrl & "&hidJICFSName="         & request("hidJICFSName")
    xMeisaiUrl = xMeisaiUrl & "&selAllergen="          & request("selAllergen")
    xMeisaiUrl = xMeisaiUrl & "&chkAllergen="          & request("chkAllergen")
    xMeisaiUrl = xMeisaiUrl & "&checkAllergen="        & request("checkAllergen")
    xMeisaiUrl = xMeisaiUrl & "&chkContami="           & request("chkContami")
    xMeisaiUrl = xMeisaiUrl & "&selGensanCu="          & request("selGensanCu")
    xMeisaiUrl = xMeisaiUrl & "&txtGensanCu="          & request("txtGensanCu")
    xMeisaiUrl = xMeisaiUrl & "&chkGensanCu="          & request("chkGensanCu")
    xMeisaiUrl = xMeisaiUrl & "&txtGenzairyo="         & request("txtGenzairyo")
    xMeisaiUrl = xMeisaiUrl & "&rdoGenzairyo="         & request("rdoGenzairyo")
    xMeisaiUrl = xMeisaiUrl & "&txtGenzairyoGensanCu=" & request("txtGenzairyoGensanCu")
    xMeisaiUrl = xMeisaiUrl & "&rdoGenzairyoGensanCu=" & request("rdoGenzairyoGensanCu")
    xMeisaiUrl = xMeisaiUrl & "&selShgenryo="          & request("selShgenryo")
    xMeisaiUrl = xMeisaiUrl & "&txtLastUpdateYear="    & request("txtLastUpdateYear")
    xMeisaiUrl = xMeisaiUrl & "&selLastUpdateMonth="   & request("selLastUpdateMonth")
    xMeisaiUrl = xMeisaiUrl & "&selLastUpdateDay="     & request("selLastUpdateDay")
    xMeisaiUrl = xMeisaiUrl & "&hidKikanKbn="          & request("hidKikanKbn")
    xMeisaiUrl = xMeisaiUrl & "&hidKikanFrom_Year="    & request("hidKikanFrom_Year")
    xMeisaiUrl = xMeisaiUrl & "&hidKikanFrom_Month="   & request("hidKikanFrom_Month")
    xMeisaiUrl = xMeisaiUrl & "&hidKikanFrom_Day="     & request("hidKikanFrom_Day")
    xMeisaiUrl = xMeisaiUrl & "&hidKikanTo_Year="      & request("hidKikanTo_Year")
    xMeisaiUrl = xMeisaiUrl & "&hidKikanTo_Month="     & request("hidKikanTo_Month")
    xMeisaiUrl = xMeisaiUrl & "&hidKikanTo_Day="       & request("hidKikanTo_Day")
    xMeisaiUrl = xMeisaiUrl & "&hidChiku="             & request("hidChiku")
    xMeisaiUrl = xMeisaiUrl & "&hidGyotai="            & request("hidGyotai")
    xMeisaiUrl = xMeisaiUrl & "&hidTenpo="             & request("hidTenpo")
    xMeisaiUrl = xMeisaiUrl & "&hidBumon="             & request("hidBumon")
%>
	<frame name="fraPopMeisai" scrolling="auto" src="<%= xMeisaiUrl %>" MARGINHEIGHT="5px" MARGINWIDTH="5px">
	<!--メール送信待ちリストのファイル指定(下)-->
	<frame name="fraPopMail" scrolling="auto" src="popmail.asp?hidUpdFlg=<%= request("hidUpdFlg") %>" MARGINHEIGHT="5px" MARGINWIDTH="5px">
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

