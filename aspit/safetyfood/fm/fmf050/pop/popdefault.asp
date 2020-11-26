<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : popdefault.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2008/12/01 Ver 8.12.1 新規作成 by 山村
'*          　　　: 2009/05/28 Ver 9.5.18 食材10件ごとに改ページ、新規食材追加対応 by 鈴木
'*          　　　: 2009/11/09 Ver 9.11.9 商品情報管理区分･取扱終了日を食材の検索条件に追加 by 鈴木
'*          　　　: 2010/09/09 Ver 10.9.9 新規メール区分設定条件変更 by 樋野
'*                : Rev 20.11.16 No.165 食の安心情報サービスへのアレルゲン一覧表の機能追加（s-1037） by 鈴木
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common/include.asp"-->
<html>
<!--Revision 20.11.16 -->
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
<frameset rows="1,1" frameborder="YES" border="1" FRAMESPACING="1" rows="*"> 
	<frameset  frameborder="YES" border="1" FRAMESPACING="1" cols="*">
		<!--業者食材一覧のファイル指定(上)-->
		<frame name="fraPopMeisai" scrolling="auto" src="popmeisai.asp?ShokuzaiCDFr=<%        = request("ShokuzaiCDFr") %>
																	  &ShokuzaiName=<%        = request("ShokuzaiName") %>
																	  &ShokuzaiCDTo=<%        = request("ShokuzaiCDTo") %>
																	  &selSiire=<%            = request("selSiire") %>
																	  &selMacroTax=<%         = request("selMacroTax") %>
																	  &rdoShohinExist=<%      = request("rdoShohinExist") %>
																	  &chkAddNotHandling=<%   = request("chkAddNotHandling") %>
																	  &txtShohinName=<%       = request("txtShohinName") %>
																	  &rdoShohinName=<%       = request("rdoShohinName") %>
																	  &txtKikaku=<%           = request("txtKikaku") %>
																	  &rdoKikaku=<%           = request("rdoKikaku") %>
																	  &hidMakerName=<%        = request("hidMakerName") %>
																	  &hidJICFS=<%            = request("hidJICFS") %>
																	  &hidJICFSName=<%        = request("hidJICFSName") %>
																	  &selAllergen=<%         = request("selAllergen") %>
																	  &chkAllergen=<%         = request("chkAllergen") %>
																	  &checkAllergen=<%       = request("checkAllergen") %>
																	  &chkContami=<%          = request("chkContami") %>
																	  &selGensanCu=<%         = request("selGensanCu") %>
																	  &txtGensanCu=<%         = request("txtGensanCu") %>
																	  &chkGensanCu=<%         = request("chkGensanCu") %>
																	  &txtGenzairyo=<%        = request("txtGenzairyo") %>
																	  &rdoGenzairyo=<%        = request("rdoGenzairyo") %>
																	  &txtGenzairyoGensanCu=<%= request("txtGenzairyoGensanCu") %>
																	  &rdoGenzairyoGensanCu=<%= request("rdoGenzairyoGensanCu") %>
																	  &selShgenryo=<%         = request("selShgenryo") %>
																	  &txtLastUpdateYear=<%   = request("txtLastUpdateYear") %>
																	  &selLastUpdateMonth=<%  = request("selLastUpdateMonth") %>
																	  &selLastUpdateDay=<%    = request("selLastUpdateDay") %>
																	  &hidKikanKbn=<%         = request("hidKikanKbn") %>
																	  &hidKikanFrom_Year=<%   = request("hidKikanFrom_Year") %>
																	  &hidKikanFrom_Month=<%  = request("hidKikanFrom_Month") %>
																	  &hidKikanFrom_Day=<%    = request("hidKikanFrom_Day") %>
																	  &hidKikanTo_Year=<%     = request("hidKikanTo_Year") %>
																	  &hidKikanTo_Month=<%    = request("hidKikanTo_Month") %>
																	  &hidKikanTo_Day=<%      = request("hidKikanTo_Day") %>
																	  &hidChiku=<%            = request("hidChiku") %>
																	  &hidGyotai=<%           = request("hidGyotai") %>
																	  &hidTenpo=<%            = request("hidTenpo") %>
																	  &hidBumon=<%            = request("hidBumon") %>
																	  " MARGINHEIGHT="5px" MARGINWIDTH="5px">
		<!--メール送信待ちリストのファイル指定(下)-->
		<frame name="fraPopMail" scrolling="auto" src="popmail.asp?hidUpdFlg=<%= request("hidUpdFlg") %>" MARGINHEIGHT="5px" MARGINWIDTH="5px">
	</frameset>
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

