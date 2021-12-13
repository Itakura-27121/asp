<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド画面を表示
'*  備考        :
'*  更新履歴    : 2010/11/24 Ver 001 版数を001とする  by 神田
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=Master_StyleSheet%>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//コマンドボタン動作処理
function imgKensaku1(){
	if (afIsEnabled(document.imgKensaku)) {
		document.imgKensaku.src="../images/kensakukaishi_on.gif";
	}
}
function imgKensaku2(){
	if (afIsEnabled(document.imgKensaku)) {
		document.imgKensaku.src="../images/kensakukaishi.gif";
	}
}
function imgKoushin1(){
	if (afIsEnabled(document.imgKoushin)) {
		document.imgKoushin.src="../images/koushin_on.gif";
	}
}
function imgKoushin2(){
	if (afIsEnabled(document.imgKoushin)) {
		document.imgKoushin.src="../images/koushin.gif";
	}
}
function imgSentaku1(){
	if (afIsEnabled(document.imgSentaku)) {
		document.imgSentaku.src="images/sentakunomihyoji_on.gif";
	}
}
function imgSentaku2(){
	if (afIsEnabled(document.imgSentaku)) {
		document.imgSentaku.src="images/sentakunomihyoji.gif";
	}
}
function imgMisentaku1(){
	if (afIsEnabled(document.imgMisentaku)) {
		document.imgMisentaku.src="images/misettei_on.gif";
	}
}
function imgMisentaku2(){
	if (afIsEnabled(document.imgMisentaku)) {
		document.imgMisentaku.src="images/misettei.gif";
	}
}
function imgFukusha1(){
	document.imgFukusha.src="images/fukusha_on.gif";
}
function imgFukusha2(){
	document.imgFukusha.src="images/fukusha.gif";
}
function imgMenu1(){
    document.imgMenu.src="../images/menu_on.gif";
}
function imgMenu2(){
    document.imgMenu.src="../images/menu.gif";
}
function imgTop1(){
    document.imgTop.src="../images/top_on.gif";
}
function imgTop2(){
    document.imgTop.src="../images/top.gif";
}
function imgFukusya1(){
	if (imgFukusya.disabled==false){
		document.imgFukusya.src="../images/fukusya_on.gif";
	}
}
function imgFukusya2(){
	if (imgFukusya.disabled==false){
		document.imgFukusya.src="../images/fukusya.gif";
	}
}
function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "ロケーション設定マスタ" %>
	return true;
}


function afFrmInfo(xFlg)
{
	//選択日付の妥当性チェック  
	if(parent.fraKensaku.afTaisyobiChk()){}else{return false;}
	
	parent.fraKensaku.document.frmKensaku.hidBtnAllFlg.value=0;
	
	if (xFlg==1){
		parent.fraKensaku.document.frmKensaku.hidBtnMode.value = "未選択分";
	}else{
		parent.fraKensaku.document.frmKensaku.hidBtnMode.value = "選択分";
		if (xFlg==0) {
			parent.fraKensaku.document.frmKensaku.hidBtnAllFlg.value=1;
		}
	}
	
	if (parent.fraKensaku.document.frmKensaku.hidUpFlg.value==1) {
		if (confirm("更新後検索実行しますが、よろしいですか？")==true) {
			parent.fraKensaku.afSetDefaultKensu();
			parent.fraKensaku.document.frmKensaku.hidUpFlg.value = 0;
			parent.fraKensaku.document.frmKensaku.hidPhase.value = xFlg;
			parent.fraMeisai.document.frmMeisai.hidUpFlg.value=3;
			parent.fraKensaku.document.frmKensaku.action = "meisai.asp";
			parent.fraKensaku.document.frmKensaku.target = "fraMeisai";
			document.imgKensaku.setAttribute("disabled", true);
			document.imgKensaku.src="../images/kensakukaishi_disable.gif";
			document.imgKoushin.setAttribute("disabled", true);
			document.imgKoushin.src="../images/Koushin_disable.gif";
			document.imgSentaku.setAttribute("disabled", true);
			document.imgSentaku.src="images/sentakunomihyoji_disable.gif";
			document.imgMisentaku.setAttribute("disabled", true);
			document.imgMisentaku.src="images/misettei_disable.gif";
			parent.fraMeisai.document.frmMeisai.submit();
			return true;
		}	
	}
	document.imgKensaku.setAttribute("disabled", true);
	document.imgKensaku.src="../images/kensakukaishi_disable.gif";
	document.imgKoushin.setAttribute("disabled", true);
	document.imgKoushin.src="../images/Koushin_disable.gif";
	document.imgSentaku.setAttribute("disabled", true);
	document.imgSentaku.src="images/sentakunomihyoji_disable.gif";
	document.imgMisentaku.setAttribute("disabled", true);
	document.imgMisentaku.src="images/misettei_disable.gif";
	parent.fraKensaku.afSetDefaultKensu();
	parent.fraKensaku.document.frmKensaku.hidUpFlg.value = 0;
	parent.fraKensaku.document.frmKensaku.hidPhase.value = xFlg;
	//営業所ｾｯﾄ
	parent.fraKensaku.document.frmKensaku.hidEigyoCd.value = parent.fraKensaku.document.frmKensaku.selEigyosho.value;
	//ﾛｹｰｼｮﾝｾｯﾄ
	parent.fraKensaku.document.frmKensaku.hidLocation.value = parent.fraKensaku.document.frmKensaku.selLocation.value;
	parent.fraKensaku.document.frmKensaku.action = "meisai.asp";
	parent.fraKensaku.document.frmKensaku.target = "fraMeisai";
	parent.fraKensaku.document.frmKensaku.submit();
}

//複写画面Close
function asjSubWinClose(){
	if(window.subWinCopy){
		window.subWinCopy.close();
	}
}

//複写画面Open
function asOpenWinFukusha(jUserDataFlg)
{
	var jUrl;
	var jOpt;
	
	jUrl = "default_pop.asp";	
	jOpt = "toolbar=no,width=800,height=680,menubar=no,scrollbars=no,status=no,location=no,resizable=yes"
	
    subWinCopy = window.open(jUrl,"subWinCopy",jOpt);
}

-->
</script>
</head>
<%

Dim apintError
	
	Call Main()
	
Sub Main()
'***********************************************************
'ファイル名　: Sub Main()
'版数　　　　: 001 
'機能概要　　: メイン処理
'備考　　　　: 
'更新履歴　　: 2010/11/24 Ver 001 版数を001とする  by 神田
'***********************************************************
%>
<body onunload="asjSubWinClose();">
<table  height="100%" width="100%">
<tr><td valign=middle align="center">
	<table align="center" border="0" cellspacing="0" cellpadding="0" width="100%">
		<!--検索ボタン(使用可)-->
		<tr>
		<td align="center" nowrap>
			<a href="#" target="_self" onMouseOver="imgKensaku1()" onMouseOut="imgKensaku2()">
			<img src="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="{afFrmInfo(0)}" border="0" width="90" height="18"></a></td>
		</tr>
		<!--選択のみ表示ボタン(使用可)-->
		<tr>
		<td align="center" nowrap>
			<a href="#" target="_self" onMouseOver="imgSentaku1()" onMouseOut="imgSentaku2()">
			<img src="images/sentakunomihyoji.gif" name="imgSentaku" alt="選択のみ表示" onclick="{afFrmInfo(1);}" border="0" width="90" height="18"></a></td>
		</tr>
		<!--未設定食材検索ボタン(使用可)-->
		<tr>
		<td align="center" nowrap>
			<a href="#" target="_self" onMouseOver="imgMisentaku1()" onMouseOut="imgMisentaku2()">
			<img src="images/misettei.gif" name="imgMisentaku" alt="どのﾛｹｰｼｮﾝにも設定されていない食材のみ表示" onclick="{afFrmInfo(4);}" border="0" width="90" height="18"></a></td>
		</tr>
		<!--複写登録ボタン(使用可)-->
		<tr>
		<td align="center" nowrap>
			<a href="#" target="_self" onMouseOver="imgFukusha1()" onMouseOut="imgFukusha2()">
			<img src="images/fukusha.gif" name="imgFukusha" alt="複写登録" onclick="asjSubWinClose();asOpenWinFukusha();" border="0" width="90" height="18"></a></td>
		</tr>

	<%If Request("hidCommandPhase") = "1" Then
		'検索結果表示後%>
		<!--更新ボタン(使用可)-->
		<tr>
		<td align="center" nowrap>
			<a href="#" target="_self" onMouseOver="imgKoushin1()" onMouseOut="imgKoushin2()">
			<img src="../images/koushin.gif" name="imgKoushin" alt="更新" 
			 onclick="parent.fraMeisai.afUpdateMsg();" border="0" width="90" height="18"></a></td>
		</tr>
	<%Else
		'初期表示%>
		<!--更新ボタン(使用不可)-->
		<tr>
		<td align="center" nowrap>
			<img src="../images/koushin_disable.gif" name="imgKoushin" alt="" border="0" width="90" height="18"></td>
		</tr>
	<%End If%>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<tr>
		<td align="center" nowrap>
			<a href="#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
			<img src="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" width="90" height="18"></a></td>
		</tr>
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<tr>
		<td align="center" nowrap>
			<a href="#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
			<img src="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" width="90" height="18"></a></td>
		</tr>
	</table>
	</td>
	</tr>
	

	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<%=Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
	</form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false">
	</form>
	</table>	

</body>
</html>
<%
End Sub
%>