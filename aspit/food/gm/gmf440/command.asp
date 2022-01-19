<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/03/26 Ver 001 版数を001とする  by白石
'*				  : 2001/12/13 Ver 003 相場品区分によるチェック方法変更　by 宮城
'*				  : 2005/08/10 Rev5.8.20 検索条件追加に対応 by 安倍
'*                : 2005/09/14 Rev5.8.20 登録日付未設定レコードも明細表示対象にする by 安倍
'*                : Rev 21.10.21 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'*                : Rev 22.1.18  No.323 【保守対応】業者食材単価マスタで更新ができない不具合 by 松尾
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************

	Dim i				'カウンタ
	Dim xChikuData()	'検索結果データ

%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script Language="JavaScript">
<!--

<%

	call csFuncIsBlank
	call csFuncIsNumeric2
	call csFuncToHankaku
	call csFuncChkLength
	call csFuncChkSQL
	call csFuncChkZenkaku
	call csFuncIsNumeric
%>


//開始日妥当チェック(検索ボタン押下時)
function KaisibiChk()
{


	//新単価開始日妥当チェック
	<% csChkDate "parent.fraKensaku.frmSearch.DataFrom_Year", _
			     "parent.fraKensaku.frmSearch.DataFrom_Month", _
			     "parent.fraKensaku.frmSearch.DataFrom_Day" %>
			     
	document.kensakuimg.disabled=true;
	document.kensakuimg.src="../images/kensakukaishi_disable.gif";
	document.koushinimg.disabled=true;
	document.koushinimg.src="../images/koushin_disable.gif";

	return true;
}
//更新チェック(更新ボタン押下時)
function KousinChk()
{
	var apintIdx;
	var apintKousin;
	var apstrRet;
	var apstrFrom
	var apstrTo

	apintKousin = 0;
	if (parent.fraMeisai.frmMeisai.hidDispCnt.value == 1)
	{
		//食材コード
		document.frmUp.hidKSyokuzai[0].value = parent.fraMeisai.frmMeisai.hidKSyokuzai.value;
		//本部売価
		document.frmUp.txtHonbuTanKa[0].value = parent.fraMeisai.frmMeisai.txtHonbuTanKa.value;
		//本部新売価
		document.frmUp.txtTenpoTanKa[0].value = parent.fraMeisai.frmMeisai.txtTenpoTanKa.value;
		//企業コード
		document.frmUp.hidKigyoCd[0].value = parent.fraMeisai.frmMeisai.hidKigyoCd.value;
		//食材ID
		document.frmUp.hidSID[0].value = parent.fraMeisai.frmMeisai.hidSID.value;
// add-sta 2005/09/14 by 安倍 仕様変更対応
		// 登録ﾕｰｻﾞID
		document.frmUp.hidUserID[0].value = parent.fraMeisai.frmMeisai.hidUserID.value;
// add-end 2005/09/14 by 安倍 仕様変更対応

		if (((parent.fraMeisai.document.frmMeisai.txtHonbuTanKa.value!="") && (parent.fraMeisai.document.frmMeisai.txtTenpoTanKa.value==""))
			|| ((parent.fraMeisai.document.frmMeisai.txtTenpoTanKa.value!="") && (parent.fraMeisai.document.frmMeisai.txtHonbuTanKa.value=="")))
				{alert("両方の売価を設定して下さい");
				return false;}
		//更新チェック
		//本部売価チェック
		if ((parent.fraMeisai.frmMeisai.txtHonbuTanKa.value != "") && (parent.fraMeisai.frmMeisai.txtHonbuTanKa.value != null))
		{
			if (afChkNumber(parent.fraMeisai.frmMeisai.txtHonbuTanKa,'本部新売価',8,2,11,false,parent.fraMeisai.frmMeisai.hidSoubaKbn,1)==false){
				return false;
			}
			if (parseFloat(parent.fraMeisai.frmMeisai.txtHonbuTanKa.value) != parseFloat(parent.fraMeisai.frmMeisai.hidHonbuTanKa.value))
			{
				apintKousin = 1;
				document.frmUp.hidUpData1[0].value = 1;
				document.frmUp.hidUpData2[0].value = 1;
			}
		}
		//店舗売価チェック
		if ((parent.fraMeisai.frmMeisai.txtTenpoTanKa.value != "") && (parent.fraMeisai.frmMeisai.txtTenpoTanKa.value != null))
		{
			if (afChkNumber(parent.fraMeisai.frmMeisai.txtTenpoTanKa,'店舗新売価',8,2,11,false,parent.fraMeisai.frmMeisai.hidSoubaKbn,0)==false){
				return false;
			}
			if (parseFloat(parent.fraMeisai.frmMeisai.txtTenpoTanKa.value) != parseFloat(parent.fraMeisai.frmMeisai.hidTenpoTanKa.value))
			{
				apintKousin = 1;
				document.frmUp.hidUpData1[0].value = 1;
				document.frmUp.hidUpData2[0].value = 1;
			}
		}
		//if (parent.fraMeisai.document.frmMeisai.hidSoubaKbn.value!=0){
		//	if (Number(parent.fraMeisai.document.frmMeisai.txtTenpoTanKa.value)!=Number(parent.fraMeisai.document.frmMeisai.txtHonbuTanKa.value)){
		//		alert("相場品は(本部単価=店舗単価)を設定してください");
		//		parent.fraMeisai.document.frmMeisai.txtHonbuTanKa.focus();
		//		return false;}
		//}
	}
	else
	{
		apintIdx = 0;
		while (apintIdx < parent.fraMeisai.frmMeisai.hidDispCnt.value )
		{
			//食材コード
			document.frmUp.hidKSyokuzai[apintIdx].value = parent.fraMeisai.frmMeisai.hidKSyokuzai[apintIdx].value;
			//本部売価
			document.frmUp.txtHonbuTanKa[apintIdx].value = parent.fraMeisai.frmMeisai.txtHonbuTanKa[apintIdx].value;
			//本部新売価
			document.frmUp.txtTenpoTanKa[apintIdx].value = parent.fraMeisai.frmMeisai.txtTenpoTanKa[apintIdx].value;
			//企業コード
			document.frmUp.hidKigyoCd[apintIdx].value = parent.fraMeisai.frmMeisai.hidKigyoCd[apintIdx].value;
			//食材ID
			document.frmUp.hidSID[apintIdx].value = parent.fraMeisai.frmMeisai.hidSID[apintIdx].value;
// add-sta 2005/09/14 by 安倍 仕様変更対応
			// 登録ﾕｰｻﾞID
			document.frmUp.hidUserID[apintIdx].value = parent.fraMeisai.frmMeisai.hidUserID[apintIdx].value;
// add-end 2005/09/14 by 安倍 仕様変更対応
			
			if (((parent.fraMeisai.document.frmMeisai.txtHonbuTanKa[apintIdx].value!="") && (parent.fraMeisai.document.frmMeisai.txtTenpoTanKa[apintIdx].value==""))
				|| ((parent.fraMeisai.document.frmMeisai.txtTenpoTanKa[apintIdx].value!="") && (parent.fraMeisai.document.frmMeisai.txtHonbuTanKa[apintIdx].value=="")))
					{alert("両方の売価を設定して下さい");
					return false;}
			//更新チェック
			//本部売価チェック
			if ((parent.fraMeisai.frmMeisai.txtHonbuTanKa[apintIdx].value != "") && (parent.fraMeisai.frmMeisai.txtHonbuTanKa[apintIdx].value != null))
			{
				if (afChkNumber(parent.fraMeisai.frmMeisai.txtHonbuTanKa[apintIdx],'本部新売価',8,2,11,false,parent.fraMeisai.frmMeisai.hidSoubaKbn[apintIdx],1)==false){
					return false;
				}
				if (parseFloat(parent.fraMeisai.frmMeisai.txtHonbuTanKa[apintIdx].value) != parseFloat(parent.fraMeisai.frmMeisai.hidHonbuTanKa[apintIdx].value))
				{
					apintKousin = 1;
					document.frmUp.hidUpData1[apintIdx].value = 1;
					document.frmUp.hidUpData2[apintIdx].value = 1;
				}
			}
			//店舗売価チェック
			if ((parent.fraMeisai.frmMeisai.txtTenpoTanKa[apintIdx].value != "") && (parent.fraMeisai.frmMeisai.txtTenpoTanKa[apintIdx].value != null))
			{
				if (afChkNumber(parent.fraMeisai.frmMeisai.txtTenpoTanKa[apintIdx],'店舗新売価',8,2,11,false,parent.fraMeisai.frmMeisai.hidSoubaKbn[apintIdx],0)==false){
					return false;
				}
				if (parseFloat(parent.fraMeisai.frmMeisai.txtTenpoTanKa[apintIdx].value) != parseFloat(parent.fraMeisai.frmMeisai.hidTenpoTanKa[apintIdx].value))
				{
					apintKousin = 1;
					document.frmUp.hidUpData1[apintIdx].value = 1;
					document.frmUp.hidUpData2[apintIdx].value = 1;
				}
			}
			//if (parent.fraMeisai.document.frmMeisai.hidSoubaKbn[apintIdx].value!=0){
			//	if (Number(parent.fraMeisai.document.frmMeisai.txtTenpoTanKa[apintIdx].value)!=Number(parent.fraMeisai.document.frmMeisai.txtHonbuTanKa[apintIdx].value)){
			//		alert("相場品は(本部単価=店舗単価)を設定してください");
			//		parent.fraMeisai.document.frmMeisai.txtHonbuTanKa[apintIdx].focus();
			//		return false;}
			//}
			apintIdx = apintIdx + 1;
		}
	}
	if (apintKousin == 1){
		apstrRet = confirm("新単価開始日『" + parent.fraKensaku.frmSearch.DataFrom_Year.value + "/" 
					+ parent.fraKensaku.frmSearch.DataFrom_Month.value + "/"
					+ parent.fraKensaku.frmSearch.DataFrom_Day.value + "』で更新します。" + "\r" + "よろしいですか？");
		if (apstrRet == true){
			if (KaisibiChk() == false)
				return false;
			apstrTo = parent.fraKensaku.frmSearch.DataFrom_Year.value + parent.fraKensaku.frmSearch.DataFrom_Month.value + parent.fraKensaku.frmSearch.DataFrom_Day.value;
			apstrFrom = document.frmInfo.hidToNen.value + document.frmInfo.hidToTuki.value + document.frmInfo.hidToHi.value;
			if ( apstrFrom > apstrTo){
				apstrRet = confirm("新単価開始日に過去日付が設定されています。" + "\r" + "よろしいですか？");
				if (apstrRet == false){
					return false;
				}
			}
			//新単価開始日
			document.frmUp.hidDispCnt.value = parent.fraMeisai.frmMeisai.hidDispCnt.value;
			document.frmUp.hidFromNen.value = parent.fraKensaku.frmSearch.DataFrom_Year.value;
			document.frmUp.hidFromTuki.value = parent.fraKensaku.frmSearch.DataFrom_Month.value;
			document.frmUp.hidFromHi.value = parent.fraKensaku.frmSearch.DataFrom_Day.value;
			document.kensakuimg.disabled=true;
			document.kensakuimg.src="../images/kensakukaishi_disable.gif";
			document.koushinimg.disabled=true;
			document.koushinimg.src="../images/koushin_disable.gif";
			frmUp.submit();
		}
	}
	else{
		alert("変更後単価が設定されていません");
	}
	return true;
}

//数値チェック
function afChkNumber(apCtlNm,agstrMsg,aglngKeta,aglngKeta1,aglngKeta2,apblnBlk,apSouba,apKubun)
{
	if (apblnBlk==null || apblnBlk==true){
		if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false};}		//ブランクチェック
	csFuncToHankaku(apCtlNm);											//全角⇒半角
	if (aglngKeta1 == 0){
		if (csFuncIsNumeric(apCtlNm)==false){return false};					//数値チェック
	}
	else{
		if (csFuncIsNumeric2(apCtlNm,aglngKeta,aglngKeta1)==false){return false};		//数値チェック
	}
	if (csFuncChkLength(apCtlNm,aglngKeta2)==false){return false};		//桁数チェック
	if (apSouba.value!=2 && apCtlNm.value==0){
		alert("相場品(通常),通常品の食材は単価を設定してください");
		apCtlNm.focus();
		return false;}
	else{
		if (apSouba.value==2 && apCtlNm.value==0 && apKubun==0){
			alert("相場品の食材は店舗単価を設定してください");
			apCtlNm.focus();
			return false;}
		}
	
}

//確認ASPのデータを取得
function asGetdataFromKenskau()
{
//	年月日ＦＲＯＭ
    document.frmInfo.hidFromNen.value = parent.fraKensaku.document.frmSearch.DataFrom_Year.value;
    document.frmInfo.hidFromTuki.value = parent.fraKensaku.document.frmSearch.DataFrom_Month.value;
    document.frmInfo.hidFromHi.value = parent.fraKensaku.document.frmSearch.DataFrom_Day.value;
//  仕入先
    document.frmInfo.hidKigyo.value = parent.fraKensaku.document.frmSearch.DataKigyo.value;
//  処理分類
    document.frmInfo.hidKensu.value = parent.fraKensaku.document.frmSearch.selHyoujiKensuList.value;
// add-sta 2005/08/10 by H.Abe Rev5.8.10
	// 食材コード開始値
	document.frmInfo.hidSyokuzaiCodeFrom.value = parent.fraKensaku.document.frmSearch.txtSyokuzaiCodeFrom.value;
	// 食材コード終了値
	document.frmInfo.hidSyokuzaiCodeTo.value = parent.fraKensaku.document.frmSearch.txtSyokuzaiCodeTo.value;
	// 食材名称
	document.frmInfo.hidSyokuzaiName.value = parent.fraKensaku.document.frmSearch.txtSyokuzaiName.value;
	// 単価適用区分
	document.frmInfo.hidTankaTekiyouKbn.value = parent.fraKensaku.document.frmSearch.hidTankaTekiyouKbn.value;
// add-sta 2005/09/15 by H.Abe 不具合対応
	// 単価適用区分(更新処理用)
	document.frmUp.hidTankaTekiyouKbn.value = parent.fraKensaku.document.frmSearch.hidTankaTekiyouKbn.value;
// add-end 2005/09/15 by H.Abe 不具合対応
// add-end 2005/08/10 by H.Abe Rev5.8.10
}   


//コマンドボタン動作処理
function kensakuimg1(){
	if (kensakuimg.disabled==false){
		document.kensakuimg.src="../images/kensakukaishi_on.gif";}
}
function kensakuimg2(){
	if (kensakuimg.disabled==false){
		document.kensakuimg.src="../images/kensakukaishi.gif";}
}
function koushinimg1(){
	if (koushinimg.disabled==false){
		document.koushinimg.src="../images/koushin_on.gif";}
}
function koushinimg2(){
	if (koushinimg.disabled==false){
		document.koushinimg.src="../images/koushin.gif";}
}
function menuimg1()
{
document.menuimg.src="../images/menu_on.gif";
}
function menuimg2()
{
document.menuimg.src="../images/menu.gif";
}
function topimg1()
{
document.topimg.src="../images/top_on.gif";
}
function topimg2()
{
document.topimg.src="../images/top.gif";
}
function askEnd()
{
	//プログラム終了確認
	<% csAskEnd "業者食材単価マスタ" %>
	return true;
}
-->
</script>
</head>

<body>
	<!--コマンドボタン-->
	<table  width="100%" ALIGN="center" HEIGHT="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<TR align="center"><td>
	<table  width="110px" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr>
			<!--検索ボタン(使用可)-->
			<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="kensakuimg1()" onMouseOut="kensakuimg2()">
			<img SRC="../images/kensakukaishi.gif" name="kensakuimg" alt="検索"
			 onclick="asGetdataFromKenskau();if(KaisibiChk()){frmInfo.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
		<tr>
<%		
		if Request("hidCommandPhase") = "1" then	%>
				<!--更新ボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="koushinimg1()" onMouseOut="koushinimg2()">
				<img SRC="../images/koushin.gif" name="koushinimg" alt="更新"
				 onclick="asGetdataFromKenskau();KousinChk();" border="0" WIDTH="90" HEIGHT="18"></td></a>
<%		else	%>
				<!--更新ボタン(使用不可)-->
				<td NOWRAP ALIGN="center">
				<img SRC="../images/koushin_disable.gif" name="koushinimg" alt="更新不可" border="0" WIDTH="90" HEIGHT="18"></td></a>
<%		end if	%>
		</tr>
		<tr>
		    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="menuimg1()" onMouseOut="menuimg2()">
			<img SRC="../images/menu.gif" name="menuimg" alt="ﾒﾆｭｰに戻る"  
			onclick="if(askEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
		<tr>
		    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
			<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="topimg1()" onMouseOut="topimg2()">
			<img SRC="../images/top.gif" name="topimg" alt="topに戻る"  
			onclick="if(askEnd()){frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
	</table>
	</TD></TR>
	</TABLE>
	</TD></TR>
	</TABLE>

<form action="meisai.asp" method="POST" name="frmInfo" target="fraMeisai">
    <input type="hidden" name="hidFromNen">
    <input type="hidden" name="hidFromTuki">
    <input type="hidden" name="hidFromHi">
    <input type="hidden" name="hidKensu">
    <input type="hidden" name="hidKigyo">
	<input type="hidden" name="hidKensakuHoukou" value="0">	<!-- 検索方向（０：初期表示）-->
	<input type="hidden" name="hidRcdNumber" value="0">		<!-- 表示先頭位置		    -->
	<input type="hidden" name="hidMode" value="0">			<!-- 検索モード  		    -->	
    <input type="hidden" name="hidToNen" value="<%=DatePart("yyyy",now)%>">
    <input type="hidden" name="hidToTuki" value="<%=right("00" & DatePart("m",now),2)%>">
    <input type="hidden" name="hidToHi" value="<%=right("00" & DatePart("d",now),2)%>">
<!-- add-sta 2005/08/10 by H.Abe Rev5.8.10 -->
	<input type="hidden" name="hidSyokuzaiCodeFrom">
	<input type="hidden" name="hidSyokuzaiCodeTo">
	<input type="hidden" name="hidSyokuzaiName">
	<input type="hidden" name="hidTankaTekiyouKbn">
<!-- add-end 2005/08/10 by H.Abe Rev5.8.10 -->
</form>
<form action="meisai.asp" method="POST" name="frmUp" target="fraMeisai">
    <input type="hidden" name="hidFromNen">
    <input type="hidden" name="hidFromTuki">
    <input type="hidden" name="hidFromHi">
    <input type="hidden" name="hidKensu">
    <input type="hidden" name="hidKigyo">
	<input type="hidden" name="hidKensakuHoukou" value="0">	<!-- 検索方向（０：初期表示）-->
	<input type="hidden" name="hidRcdNumber" value="0">		<!-- 表示先頭位置		    -->
    <input type="hidden" name="hidDispCnt">
	<INPUT type="hidden" name="hidKousin" value="1">
	<INPUT type="hidden" name="hidmode" value="1">
<!-- add-sta 2005/08/10 by H.Abe Rev5.8.10 -->
	<input type="hidden" name="hidTankaTekiyouKbn">
<!-- add-end 2005/08/10 by H.Abe Rev5.8.10 -->

<%
	Dim apintI

	apintI = 0
	While apintI < 25
%>
		<INPUT type="hidden" name="hidKSyokuzai" >
		<input type="hidden" name="txtHonbuTanKa">
		<input type="hidden" name="txtTenpoTanKa">
		<INPUT type="hidden" name="hidKigyoCd">
		<INPUT type="hidden" name="hidSID">
<!-- ad-sta 2005/09/14 by 安倍 仕様変更対応 -->
		<INPUT type="hidden" name="hidUserID">
<!-- ad-end 2005/09/14 by 安倍 仕様変更対応 -->
		<INPUT type="hidden" name="hidUpData1"value="0">		
		<INPUT type="hidden" name="hidUpData2"value="0">		

<%		apintI = apintI + 1
	Wend

%>
</form>

<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
</form>
<!--ﾛｸﾞｲﾝID入力画面に戻る-->
<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
</form>
</body>
</html>
<SCRIPT Language="JavaScript">
<!--
	history.forward();		//ブラウザの戻るボタンを無効化
-->
</SCRIPT>

