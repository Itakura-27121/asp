<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　	  : 2007/11/07 Rev 7.11.7 新規作成  by 田村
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
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//コマンドボタン動作処理
function afKensakuimg1()
{
	if (kensakuimg.disabled==false){
		document.kensakuimg.src="../images/kensakukaishi_on.gif";
	}
}
function afKensakuimg2()
{
	if (kensakuimg.disabled==false){
		document.kensakuimg.src="../images/kensakukaishi.gif";
	}
}
function afMenuimg1()
{
document.menuimg.src="../images/menu_on.gif";
}
function afMenuimg2()
{
document.menuimg.src="../images/menu.gif";
}
function afTopimg1()
{
document.topimg.src="../images/top_on.gif";
}
function afTopimg2()
{
document.topimg.src="../images/top.gif";
}
function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "キャンペーン商品設定" %>
	return true;
}
//入力チェック
<% call csFuncIsBlank%>
<% call csFuncChkLength%>
<% call csFuncIsNumeric2%>
//検索内容のチェック
function afChkSearch()
{	parent.fraList.document.frmSearch
	//選択リストチェック
	if (parent.fraList.document.frmSearch.hidTirasiSetteiKbn.value==0){
		if (parent.fraList.document.frmSearch.selTaisyo.value==""){
			alert("業態を選択して下さい");
			parent.fraList.document.frmSearch.selTaisyo.focus();
			return false;
		}
	}
	if (parent.fraList.document.frmSearch.hidTirasiSetteiKbn.value==1){
		if (parent.fraList.document.frmSearch.selTaisyo.value==""){
			alert("店舗を選択して下さい");
			parent.fraList.document.frmSearch.selTaisyo.focus();
			return false;
		}
	}
	//全角から半角へ変更
	<% csToHankaku "parent.fraList.document.frmSearch.txtFrom" %>
	<% csToHankaku "parent.fraList.document.frmSearch.txtTo" %>
	<% csToHankaku "parent.fraList.document.frmSearch.txtYear" %>
	//数値チェック
	if (csFuncIsNumeric2(parent.fraList.document.frmSearch.txtFrom,8,0)==false){return false;}
	if (csFuncIsNumeric2(parent.fraList.document.frmSearch.txtTo,8,0)==false){return false;}
	if (csFuncIsNumeric2(parent.fraList.document.frmSearch.txtYear,4,0)==false){return false;}
	//マイナス値チェック
	if (ChkMinus(parent.fraList.document.frmSearch.txtFrom)==false){return false;}
	if (ChkMinus(parent.fraList.document.frmSearch.txtTo)==false){return false;}
	if (ChkMinus(parent.fraList.document.frmSearch.txtYear)==false){return false;}
	
	//ブランクチェック
	if (parent.fraList.document.frmSearch.txtYear.value!="" || parent.fraList.document.frmSearch.selMonth.value!="" || parent.fraList.document.frmSearch.selDay.value!=""){
		if (csFuncIsBlank(parent.fraList.document.frmSearch.txtYear,'開始日付')==false){
			parent.fraList.document.frmSearch.txtYear.focus();
			return false;
		}
		if (csFuncIsBlank(parent.fraList.document.frmSearch.selMonth,'開始日付')==false){
			parent.fraList.document.frmSearch.selMonth.focus();
			return false;
		}
		if (csFuncIsBlank(parent.fraList.document.frmSearch.selDay,'開始日付')==false){
			parent.fraList.document.frmSearch.selDay.focus();
			return false;
		}
		//文字数チェック
		<% csChkSQL "parent.fraList.document.frmSearch.txtTirasiNm" %> //商品情報文字数チェック
		if (csFuncChkLength(parent.fraList.document.frmSearch.txtTirasiNm,50)==false){return false;}	//文字数制限
		if (parent.fraList.document.frmSearch.txtYear.value.length!=4){
			alert("開始年数が適切ではありません");
			parent.fraList.document.frmSearch.txtYear.focus();	
			return false;
		}
		//日付チェック
		<% csChkDate "parent.fraList.document.frmSearch.txtYear","parent.fraList.document.frmSearch.selMonth","parent.fraList.document.frmSearch.selDay" %>
	}
	
	//妥当性チェック
	if (parent.fraList.document.frmSearch.txtFrom.value!="" && parent.fraList.document.frmSearch.txtTo.value!=""){
		if (parent.fraList.document.frmSearch.txtFrom.value>parent.fraList.document.frmSearch.txtTo.value){
			parent.fraList.document.frmSearch.txtFrom.focus();
			alert("ﾁﾗｼ識別番号の検索範囲が適切ではありません");
			return false;
		}
	}
	return true;
}
//マイナス値チェック
function ChkMinus(xTxt){
	if (eval(xTxt.value) < 0){
		alert("マイナス値は入力できません");xTxt.focus();
		return false;}
	return true;
}

// キャンペーン設定画面の開閉
var subWin
function asOpenSubWin(apintSeniPhase
	,aplngTirasiCd
	,apstrKikan
	,apstrTirasiNm
	,apintPushFlg
	,apintTaisyoCd
	,apintTaisyoNm
	,apintSetteiTaisyo
	,apstrWKDateTime
	,apintTirasiTaisyoKbn
	,apintBunrui){
	var url;
	var option;
	
	if (subWin!=null){
		subWin.close();
	}
	
	//店舗検索ウィンドウがあれば閉じる
	parent.fraList.afjWinClose();

	url = 'pop/popdefault.asp?hidSeniPhase=' + apintSeniPhase;
	url = url + '&hidTirasiCd=' + aplngTirasiCd;
	url = url + '&hidKikan=' + apstrKikan;
	url = url + '&hidTirasiNm=' + apstrTirasiNm;
	url = url + '&hidPushFlg=' + apintPushFlg;
	url = url + '&hidTaisyoCd=' + apintTaisyoCd;
	url = url + '&hidTaisyoNm=' + apintTaisyoNm;
	url = url + '&hidSetteiTaisyo= ' + apintSetteiTaisyo;
	url = url + '&hidDateTime= ' + apstrWKDateTime;
	url = url + '&hidTirasiTaisyoKbn= ' + apintTirasiTaisyoKbn;
	url = url + '&hidBunrui= ' + apintBunrui;

	option = 'width=990,height=700,scrollbars=yes';
	option = option + ',toolbar=no,menubar=no';
	option = option + ',status=no,location=no,resizable=yes';
	
	subWin = window.open(url,'subWindow',option);
	subWin.moveTo(0,0);
}


//ｻﾌﾞｳｨﾝﾄﾞｳ閉じる
function asWinClose()
{
		if (subWin!=null){
			subWin.close();
		}
}

//検索ボタン押下時
function afKensaku()
{	
	kensakuimg.disabled=true;
	kensakuimg.src="../images/kensakukaishi_disable.gif";
	parent.fraList.asSetDispCnt(parent.fraList.frmSearch.selHyoujiKensuList.value);
	parent.fraList.frmSearch.submit();
}

//-->
</script>

<body  onunload="asWinClose();">

<table height="100%" width="100%">
<tr><td valign="middle" ALIGN="center">

<%	'HTML文作成
	'初期表示
%>
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
	<tr>
		<!--検索画面ボタン(使用可)-->
		<td NOWRAP align="center">
			<a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
			<img SRC="../images/kensakukaishi.gif" name="kensakuimg" alt="検索" onclick="if(afChkSearch()){afKensaku();}" border="0" WIDTH="90" HEIGHT="18"></td></a></tr>
	<tr>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<td NOWRAP align="center">
			<a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
			<img SRC="../images/menu.gif" name="menuimg" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
	</tr>
	<tr>
		<td NOWRAP align="center">
			<a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
			<img SRC="../images/top.gif" name="topimg" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a></tr>
	
	</table>
	</td></tr>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
		</form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false">
		</form>
</table>
</body>
</html>
