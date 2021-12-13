<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンドフレームを表示
'*  備考        :
'*  更新履歴    : 2001/04/11 Ver 001 ?A???d001?A?・?e  by ???I
'*              : 2003/12/22 Ver 3.12.22 抽出条件追加対応 by toho大森
'*              : 2010/04/22 Rev 10.4.22 入力チェック追加 by 田坂
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
	history.forward();
	
//検索画面の値を取得
function afSend_Value()
{
	var		apstrMonth;
	var		apstrYear;

    //入力チェック	
	if (parent.fraList.afChkSearch()==false){return;}
	
	//企業CDの値を取得
//	document.frmMeisai.hidKigyoCd.value = parent.fraList.document.frmSearch.hidKigyoCd.value;
	//店舗CDの値を取得
//	document.frmMeisai.hidTenpoCd.value = parent.fraList.document.frmSearch.hidTenpoCd.value;
	//出力単位の値を取得

//	if (parent.fraList.document.frmSearch.radTani_T.checked == true ){
//		document.frmMeisai.hidTani.value = 0;
//		parent.fraList.document.frmSearch.hidTani.value = 0;
//	}else{
//		document.frmMeisai.hidTani.value = 1;
//		parent.fraList.document.frmSearch.hidTani.value = 1;
//	}	

	//引継仕入日
//	document.frmMeisai.hidYear.value = parent.fraList.document.frmSearch.ShiireFrom_Year.value;
//	parent.fraList.document.frmSearch.hidYear.value = parent.fraList.document.frmSearch.ShiireFrom_Year.value;

//	document.frmMeisai.hidMonth.value = parent.fraList.document.frmSearch.ShiireFrom_Month.value;
//	parent.fraList.document.frmSearch.hidMonth.value = parent.fraList.document.frmSearch.ShiireFrom_Month.value;


	//店舗区分
//	document.frmMeisai.hidHonbu.value = parent.fraList.document.frmSearch.hidHonbu.value;
//	parent.fraList.document.frmSearch.hidHonbu.value = parent.fraList.document.frmSearch.hidHonbu.value;

	if (parent.fraList.document.frmSearch.hidHonbu.value == 1)
	{
		if (afSend_Tenpo() == false)
		{
			return false;
		}
	}
	else
	{
		parent.fraList.document.frmSearch.hidselTenpoCnt.value = 1;
//		document.frmMeisai.hidselTenpoCnt.value = 1;
//		document.frmMeisai.hidselTenpoCd[0].value = parent.fraList.document.frmSearch.hidselTenpoCd.value;	
	}		 
	if (afSend_Bunrui() == false)
	{
		return false;
	}
	afPreview();
	return true;
}
function afSend_Bunrui()
{
	var apintCnt
		
	if (parent.fraList.document.frmSearch.selDataBunrui[0].selected)
	{
		parent.fraList.document.frmSearch.hidselBunruiCnt.value = 1;
		parent.fraList.document.frmSearch.hidselBunruiCd.value = "NOSELECT";
//		document.frmMeisai.hidselBunruiCnt.value = 1;
//		document.frmMeisai.hidselBunruiCd[0].value = "NOSELECT";
	}
	else
	{
		apintCnt = 0;
		for(var i = 0;i<= parent.fraList.document.frmSearch.selDataBunrui.length-1;i++)
		{
			if (parent.fraList.document.frmSearch.selDataBunrui(i).selected)
			{
				document.frmMeisai.hidselBunruiCd(apintCnt).value = parent.fraList.document.frmSearch.hidselBunruiCd(i).value;
				apintCnt = apintCnt + 1; 
			}
		}
		
		if (apintCnt > 100)
		{
			alert("食材大分類は100件以内で選択してください");
			return false;	
		}
		else 
		{
			if (apintCnt == 0)
			{
				alert("食材大分類を選択してください");
				return false;
			}
			else
			{
				document.frmMeisai.hidselBunruiCnt.value = apintCnt;
				return true;
			}
		}
	}

	return true;
}
function afSend_Tenpo()
{
	var apintCnt
		

	if (parent.fraList.document.frmSearch.selDataTenpo[0].selected)
	{
		document.frmMeisai.hidselTenpoCnt.value = 1;
		document.frmMeisai.hidselTenpoCd[0].value = "NOSELECT";
	}
	else
	{
		apintCnt = 0;
		for(var i = 0;i<= parent.fraList.document.frmSearch.selDataTenpo.length-1;i++)
		{
			if (parent.fraList.document.frmSearch.selDataTenpo(i).selected)
			{
				document.frmMeisai.hidselTenpoCd(apintCnt).value = parent.fraList.document.frmSearch.hidselTenpoCd(i).value;
				apintCnt = apintCnt + 1; 
			}
		}

		if (apintCnt > 100)
		{
			alert("店舗は100件以内で選択してください");
			return false;	
		}
		else 
		{
			if (apintCnt == 0)
			{
				alert("店舗を選択してください");
				return false;
			}
			else
			{
				document.frmMeisai.hidselTenpoCnt.value = apintCnt;
				return true;
			}
		}
	}
	return true;
}

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//コマンドボタン動作処理
function afPreviewimg1(){
	if (afIsEnabled(document.imgPreview)) {
		document.imgPreview.src="../images/preview_on.gif";
	}
}
function afPreviewimg2(){
	if (afIsEnabled(document.imgPreview)) {
		document.imgPreview.src="../images/preview.gif";
	}
}
function afMenuimg1()
{
    document.imgMenu.src="../images/menu_on.gif";
}
function afMenuimg2()
{
    document.imgMenu.src="../images/menu.gif";
}
function afTopimg1()
{
    document.imgTop.src="../images/top_on.gif";
}
function afTopimg2()
{
    document.imgTop.src="../images/top.gif";
}

function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "食材別推移表" %>
	return true;
}

function afPreview()
{
	//大小比較チェック → 追加
	<% csDatecompare "parent.fraList.frmSearch.ShiireFrom_Year",_
	                 "parent.fraList.frmSearch.ShiireFrom_Month",_
	                 "parent.fraList.frmSearch.hidShiireFrom_Day",_
	                 "parent.fraList.frmSearch.ShiireTo_Year",_
	                 "parent.fraList.frmSearch.ShiireTo_Month",_
	                 "parent.fraList.frmSearch.hidShiireTo_Day" %>

	//From月のフォーマット
	if (FromMonth.length == 1){
		FromMonth = "0" + FromMonth;
	}
	//To月のフォーマット
	if (ToMonth.length == 1){
		ToMonth = "0" + ToMonth;
	}
	if (eval(ToYear + ToMonth) - eval(FromYear + FromMonth) > 99){
		alert("12ヶ月以上の期間は指定できません。");
		return false;}


	if (parent.fraList.frmSearch.hidGokei.value==1 && parent.fraList.frmSearch.hidChiku.value==1 && parent.fraList.frmSearch.hidBumon.value==3){
		alert("表示単位は全て無は選択できません");
		return false;}
	document.imgPreview.setAttribute("disabled", true);
	document.imgPreview.src="../images/preview_disable.gif";
	parent.fraList.document.frmSearch.action='meisai.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
	parent.fraList.document.frmSearch.submit();
}
-->
</script>
<% 
	call csSetCookie	'クッキー設定関数の呼び出し
	call csGetCookie	'クッキー取得関数の呼び出し
%>
</head>

<body>
	<table align="center" border="0" cellspacing="0" cellpadding="0" width="100%" height="100%">
	<tr><td nowrap>
	<!--コマンドボタン-->
	<table align="center" width="100%" border="0" cellspacing="0" cellpadding="0">
		<tr>
			<!--プレビューボタン(使用可)-->
			<td nowrap align="center"><a href="command.asp#" target="_self" onMouseOver="afPreviewimg1()" onMouseOut="afPreviewimg2()">
			<img src="../images/preview.gif" name="imgPreview" alt="プレビュー" onclick="afSend_Value();" border="0" width="90" height="18"></td></a>
		</tr>
		<tr>
		    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td nowrap align="center"><a href="command.asp#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
			<img src="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" width="90" height="18"></td></a>
		</tr>
		<tr>
		    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
			<td nowrap align="center"><a href="command.asp#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
			<img src="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmLogin.submit();}" border="0" width="90" height="18"></td></a>
		</tr>
	</table>
	</td></tr>


<!--明細表示-->
<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	<input type="hidden" name="hidKigyoCd">		<!--検索画面での企業CDからvalueが設定-->
	<input type="hidden" name="hidTenpoCd">		<!--検索画面での店舗CDからvalueが設定-->
	<input type="hidden" name="hidTani">		<!--検索画面での出力単位からvalueが設定-->
	<input type="hidden" name="hidYear">		<!--検索画面での仕入日年（From）-->
	<input type="hidden" name="hidMonth">		<!--検索画面での仕入日月（From）-->
	<input type="hidden" name="hidselBunruiCnt"><!--指定分類数-->
	<input type="hidden" name="hidselTenpoCnt">	<!--指定店舗数-->
	<input type="hidden" name="hidHonbu">		<!--店舗区分 ０：店舗 １：本部-->	
<%
	Dim apintI

	apintI = 0
	While apintI < 100
%>
		<input type="hidden" name="hidselBunruiCd" value="0">
<%		apintI = apintI + 1
	Wend
	apintI = 0
	While apintI < 100
%>
		<input type="hidden" name="hidselTenpoCd" value="0">
<%		apintI = apintI + 1
	Wend

%></form>
<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
</form>
<!--ﾛｸﾞｲﾝID入力画面に戻る-->
<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
</form>
	</table>

</body>
</html>
