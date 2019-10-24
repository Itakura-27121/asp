<%@ Language=VBScript %>
<% Option Explicit %>
<%

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<%
'************************************************************************
'*  ファイル名　  : nyuryoku_shime.asp
'*  機能概要　　　: 登録画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2002/06/04 Rev1.0.0  版数を001とする  by 中本
'*                : 2005/07/12 Rev5.7.12 仕入先配送パターン追加対応 by 安倍
'*                : 2007/06/12 Rev7.6.13 通常配送に全て配送設定無しの設定を可能とする by 安倍
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//明細更新(画面)
// 更新履歴: 2005/07/12 by 安倍 仕入先配送パターン追加対応
function afUpdMeisai()
{
	if (document.frmNyuryoku.selShime_HH.value=="05" && document.frmNyuryoku.selShime_NN.value=="30"){
		alert("締時間『05:30』は設定できません");
		document.frmNyuryoku.selShime_HH.focus();
		return false;}

	if (frmNyuryoku.hidUpdPhase.value!='3'){
		if (asChkNormalTime()==false){
			alert("締時間を入力してください");
			return false;}

		if (document.frmNyuryoku.selNohinbi_HH1.value=="05" && document.frmNyuryoku.selNohinbi_NN1.value=="30"){
			alert("締時間『05:30』は設定できません");
			document.frmNyuryoku.selNohinbi_HH1.focus();
			return false;}
		if (document.frmNyuryoku.selNohinbi_HH2.value=="05" && document.frmNyuryoku.selNohinbi_NN2.value=="30"){
			alert("締時間『05:30』は設定できません");
			document.frmNyuryoku.selNohinbi_HH2.focus();
			return false;}
		if (document.frmNyuryoku.selNohinbi_HH3.value=="05" && document.frmNyuryoku.selNohinbi_NN3.value=="30"){
			alert("締時間『05:30』は設定できません");
			document.frmNyuryoku.selNohinbi_HH3.focus();
			return false;}
		if (document.frmNyuryoku.selNohinbi_HH4.value=="05" && document.frmNyuryoku.selNohinbi_NN4.value=="30"){
			alert("締時間『05:30』は設定できません");
			document.frmNyuryoku.selNohinbi_HH4.focus();
			return false;}
		if (document.frmNyuryoku.selNohinbi_HH5.value=="05" && document.frmNyuryoku.selNohinbi_NN5.value=="30"){
			alert("締時間『05:30』は設定できません");
			document.frmNyuryoku.selNohinbi_HH5.focus();
			return false;}
		if (document.frmNyuryoku.selNohinbi_HH6.value=="05" && document.frmNyuryoku.selNohinbi_NN6.value=="30"){
			alert("締時間『05:30』は設定できません");
			document.frmNyuryoku.selNohinbi_HH6.focus();
			return false;}
		if (document.frmNyuryoku.selNohinbi_HH7.value=="05" && document.frmNyuryoku.selNohinbi_NN7.value=="30"){
			alert("締時間『05:30』は設定できません");
			document.frmNyuryoku.selNohinbi_HH7.focus();
			return false;}

		if (frmNyuryoku.hidUpdPhase.value=='2'){
			//締時間チェック
			if (document.frmNyuryoku.hidTodayUpdFlg.value=="1"){
				if (asChkNohinTime()==false){return false;}
				if (asChkTodayNormalTime() == false){
					alert("締時間を入力してください");
					return false;
				}
			if (document.frmNyuryoku.selTodayNohinbi_HH1.value=="05" && document.frmNyuryoku.selTodayNohinbi_NN1.value=="30"){
				alert("締時間『05:30』は設定できません");
				document.frmNyuryoku.selTodayNohinbi_HH1.focus();
				return false;}
			if (document.frmNyuryoku.selTodayNohinbi_HH2.value=="05" && document.frmNyuryoku.selTodayNohinbi_NN2.value=="30"){
				alert("締時間『05:30』は設定できません");
				document.frmNyuryoku.selTodayNohinbi_HH2.focus();
				return false;}
			if (document.frmNyuryoku.selTodayNohinbi_HH3.value=="05" && document.frmNyuryoku.selTodayNohinbi_NN3.value=="30"){
				alert("締時間『05:30』は設定できません");
				document.frmNyuryoku.selTodayNohinbi_HH3.focus();
				return false;}
			if (document.frmNyuryoku.selTodayNohinbi_HH4.value=="05" && document.frmNyuryoku.selTodayNohinbi_NN4.value=="30"){
				alert("締時間『05:30』は設定できません");
				document.frmNyuryoku.selTodayNohinbi_HH4.focus();
				return false;}
			if (document.frmNyuryoku.selTodayNohinbi_HH5.value=="05" && document.frmNyuryoku.selTodayNohinbi_NN5.value=="30"){
				alert("締時間『05:30』は設定できません");
				document.frmNyuryoku.selTodayNohinbi_HH5.focus();
				return false;}
			if (document.frmNyuryoku.selTodayNohinbi_HH6.value=="05" && document.frmNyuryoku.selTodayNohinbi_NN6.value=="30"){
				alert("締時間『05:30』は設定できません");
				document.frmNyuryoku.selTodayNohinbi_HH6.focus();
				return false;}
			if (document.frmNyuryoku.selTodayNohinbi_HH7.value=="05" && document.frmNyuryoku.selTodayNohinbi_NN7.value=="30"){
				alert("締時間『05:30』は設定できません");
				document.frmNyuryoku.selTodayNohinbi_HH7.focus();
				return false;}
			}
		}
	
		if (confirm("更新しますか？")==false){
			return false;
		}
	}else{
		if (confirm("削除しますか？")==false){
			return false;
		}
	}		
	// 明細一覧の表示を"次のデータ"ボタンが押されたときと同じに設定
	document.frmNyuryoku.hidKensakuHoukou.value = 1;
	// 明細一覧の表示位置を現在位置から1ページ分前に戻した件数に設定
	document.frmNyuryoku.hidRcdNumber.value = document.frmNyuryoku.hidRcdNumber.value - document.frmNyuryoku.selKensu.value;
	document.frmNyuryoku.action = "meisai_shime.asp";
	document.frmNyuryoku.target = "fraMeisai";
	frmNyuryoku.submit();

}

//締時間チェック
function asChkNormalTime()
{
	if (document.frmNyuryoku.selNohinbi_HH1.value=="NN"){
		document.frmNyuryoku.selNohinbi_HH1.focus();
		return false;}
	if (document.frmNyuryoku.selNohinbi_NN1.value=="NN"){
		document.frmNyuryoku.selNohinbi_NN1.focus();
		return false;}
	if (document.frmNyuryoku.selNohinbi_HH2.value=="NN"){
		document.frmNyuryoku.selNohinbi_HH2.focus();
		return false;}
	if (document.frmNyuryoku.selNohinbi_NN2.value=="NN"){
		document.frmNyuryoku.selNohinbi_NN2.focus();
		return false;}
	if (document.frmNyuryoku.selNohinbi_HH3.value=="NN"){
		document.frmNyuryoku.selNohinbi_HH3.focus();
		return false;}
	if (document.frmNyuryoku.selNohinbi_NN3.value=="NN"){
		document.frmNyuryoku.selNohinbi_NN3.focus();
		return false;}
	if (document.frmNyuryoku.selNohinbi_HH4.value=="NN"){
		document.frmNyuryoku.selNohinbi_HH4.focus();
		return false;}
	if (document.frmNyuryoku.selNohinbi_NN4.value=="NN"){
		document.frmNyuryoku.selNohinbi_NN4.focus();
		return false;}
	if (document.frmNyuryoku.selNohinbi_HH5.value=="NN"){
		document.frmNyuryoku.selNohinbi_HH5.focus();
		return false;}
	if (document.frmNyuryoku.selNohinbi_NN5.value=="NN"){
		document.frmNyuryoku.selNohinbi_NN5.focus();
		return false;}
	if (document.frmNyuryoku.selNohinbi_HH6.value=="NN"){
		document.frmNyuryoku.selNohinbi_HH6.focus();
		return false;}
	if (document.frmNyuryoku.selNohinbi_NN6.value=="NN"){
		document.frmNyuryoku.selNohinbi_NN6.focus();
		return false;}
	if (document.frmNyuryoku.selNohinbi_HH7.value=="NN"){
		document.frmNyuryoku.selNohinbi_HH7.focus();
		return false;}
	if (document.frmNyuryoku.selNohinbi_NN7.value=="NN"){
		document.frmNyuryoku.selNohinbi_NN7.focus();
		return false;}

	return true;
}

// add-sta 2005/09/17 by H.Abe
//締時間チェック
function asChkTodayNormalTime()
{
	if (document.frmNyuryoku.selTodayNohinbi_HH1.disabled == false){
		if (document.frmNyuryoku.selTodayNohinbi_HH1.value==""){
			document.frmNyuryoku.selTodayNohinbi_HH1.focus();
			return false;
		}
		if (document.frmNyuryoku.selTodayNohinbi_NN1.value==""){
			document.frmNyuryoku.selTodayNohinbi_NN1.focus();
			return false;
		}
	}
	if (document.frmNyuryoku.selTodayNohinbi_HH2.disabled == false){
		if (document.frmNyuryoku.selTodayNohinbi_HH2.value==""){
			document.frmNyuryoku.selTodayNohinbi_HH2.focus();
			return false;
		}
		if (document.frmNyuryoku.selTodayNohinbi_NN2.value==""){
			document.frmNyuryoku.selTodayNohinbi_NN2.focus();
			return false;
		}
	}
	if (document.frmNyuryoku.selTodayNohinbi_HH3.disabled == false){
		if (document.frmNyuryoku.selTodayNohinbi_HH3.value==""){
			document.frmNyuryoku.selTodayNohinbi_HH3.focus();
			return false;
		}
		if (document.frmNyuryoku.selTodayNohinbi_NN3.value==""){
			document.frmNyuryoku.selTodayNohinbi_NN3.focus();
			return false;
		}
	}
	if (document.frmNyuryoku.selTodayNohinbi_HH4.disabled == false){
		if (document.frmNyuryoku.selTodayNohinbi_HH4.value==""){
			document.frmNyuryoku.selTodayNohinbi_HH4.focus();
			return false;
		}
		if (document.frmNyuryoku.selTodayNohinbi_NN4.value==""){
			document.frmNyuryoku.selTodayNohinbi_NN4.focus();
			return false;
		}
	}
	if (document.frmNyuryoku.selTodayNohinbi_HH5.disabled == false){
		if (document.frmNyuryoku.selTodayNohinbi_HH5.value==""){
			document.frmNyuryoku.selTodayNohinbi_HH5.focus();
			return false;
		}
		if (document.frmNyuryoku.selTodayNohinbi_NN5.value==""){
			document.frmNyuryoku.selTodayNohinbi_NN5.focus();
			return false;
		}
	}
	if (document.frmNyuryoku.selTodayNohinbi_HH6.disabled == false){
		if (document.frmNyuryoku.selTodayNohinbi_HH6.value==""){
			document.frmNyuryoku.selTodayNohinbi_HH6.focus();
			return false;
		}
		if (document.frmNyuryoku.selTodayNohinbi_NN6.value==""){
			document.frmNyuryoku.selTodayNohinbi_NN6.focus();
			return false;
		}
	}
	if (document.frmNyuryoku.selTodayNohinbi_HH7.disabled == false){
		if (document.frmNyuryoku.selTodayNohinbi_HH7.value==""){
			document.frmNyuryoku.selTodayNohinbi_HH7.focus();
			return false;
		}
		if (document.frmNyuryoku.selTodayNohinbi_NN7.value==""){
			document.frmNyuryoku.selTodayNohinbi_NN7.focus();
			return false;
		}
	}

	return true;
}
// add-end 2005/09/17 by H.Abe

function asChkNohinTime()
{
	if (document.frmNyuryoku.selTodayNohinbi_HH1.disabled==false){
		var apvcrNohinTime =document.frmNyuryoku.selNohinbi_HH1.value + ":" + document.frmNyuryoku.selNohinbi_NN1.value;
		var apvcrTodayNohinTime =document.frmNyuryoku.selTodayNohinbi_HH1.value + ":" + document.frmNyuryoku.selTodayNohinbi_NN1.value;
		if (asChkTime(apvcrNohinTime,apvcrTodayNohinTime)==false){return false;}
	}
	if (document.frmNyuryoku.selTodayNohinbi_HH2.disabled==false){
		var apvcrNohinTime =document.frmNyuryoku.selNohinbi_HH2.value + ":" + document.frmNyuryoku.selNohinbi_NN2.value;
		var apvcrTodayNohinTime =document.frmNyuryoku.selTodayNohinbi_HH2.value + ":" + document.frmNyuryoku.selTodayNohinbi_NN2.value;
		if (asChkTime(apvcrNohinTime,apvcrTodayNohinTime)==false){return false;}
	}
	if (document.frmNyuryoku.selTodayNohinbi_HH3.disabled==false){
		var apvcrNohinTime =document.frmNyuryoku.selNohinbi_HH3.value + ":" + document.frmNyuryoku.selNohinbi_NN3.value;
		var apvcrTodayNohinTime =document.frmNyuryoku.selTodayNohinbi_HH3.value + ":" + document.frmNyuryoku.selTodayNohinbi_NN3.value;
		if (asChkTime(apvcrNohinTime,apvcrTodayNohinTime)==false){return false;}
	}
	if (document.frmNyuryoku.selTodayNohinbi_HH4.disabled==false){
		var apvcrNohinTime =document.frmNyuryoku.selNohinbi_HH4.value + ":" + document.frmNyuryoku.selNohinbi_NN4.value;
		var apvcrTodayNohinTime =document.frmNyuryoku.selTodayNohinbi_HH4.value + ":" + document.frmNyuryoku.selTodayNohinbi_NN4.value;
		if (asChkTime(apvcrNohinTime,apvcrTodayNohinTime)==false){return false;}
	}
	if (document.frmNyuryoku.selTodayNohinbi_HH5.disabled==false){
		var apvcrNohinTime =document.frmNyuryoku.selNohinbi_HH5.value + ":" + document.frmNyuryoku.selNohinbi_NN5.value;
		var apvcrTodayNohinTime =document.frmNyuryoku.selTodayNohinbi_HH5.value + ":" + document.frmNyuryoku.selTodayNohinbi_NN5.value;
		if (asChkTime(apvcrNohinTime,apvcrTodayNohinTime)==false){return false;}
	}
	if (document.frmNyuryoku.selTodayNohinbi_HH6.disabled==false){
		var apvcrNohinTime =document.frmNyuryoku.selNohinbi_HH6.value + ":" + document.frmNyuryoku.selNohinbi_NN6.value;
		var apvcrTodayNohinTime =document.frmNyuryoku.selTodayNohinbi_HH6.value + ":" + document.frmNyuryoku.selTodayNohinbi_NN6.value;
		if (asChkTime(apvcrNohinTime,apvcrTodayNohinTime)==false){return false;}
	}
	if (document.frmNyuryoku.selTodayNohinbi_HH7.disabled==false){
		var apvcrNohinTime =document.frmNyuryoku.selNohinbi_HH7.value + ":" + document.frmNyuryoku.selNohinbi_NN7.value;
		var apvcrTodayNohinTime =document.frmNyuryoku.selTodayNohinbi_HH7.value + ":" + document.frmNyuryoku.selTodayNohinbi_NN7.value;
		if (asChkTime(apvcrNohinTime,apvcrTodayNohinTime)==false){return false;}
	}

	return true;

}

function asChkTime(apvcrNohinTime,apvcrTodayNohinTime)
{
	var apvcrKirikaeTime =document.frmNyuryoku.hidKirikaeTime.value;

	if (apvcrKirikaeTime >= apvcrNohinTime){	//日をまたぐとき
		if ((apvcrKirikaeTime < apvcrTodayNohinTime && apvcrTodayNohinTime < "24:00")||
			("00:00" <= apvcrTodayNohinTime && apvcrTodayNohinTime < apvcrNohinTime)){
			return true;
		}else{
			alert("当日締時間は、通常締時間より早い時間を設定してください");
			return false;
		}
	}else{ 
		if (apvcrKirikaeTime < apvcrTodayNohinTime && apvcrTodayNohinTime < apvcrNohinTime){
			return true;
		}else{
			alert("当日締時間は、通常締時間より早い時間を設定してください");
			return false;
		}
	}	
}

function afDefaultSet(){
	
	var apstrShimeTime = document.frmNyuryoku.hidShimeHH.value + ':' + document.frmNyuryoku.hidShimeNN.value;
	
	if (apstrShimeTime==document.frmNyuryoku.selNohinbi_HH1.value + ':' + document.frmNyuryoku.selNohinbi_NN1.value){
		document.frmNyuryoku.selNohinbi_HH1.selectedIndex=document.frmNyuryoku.selShime_HH.selectedIndex;
		document.frmNyuryoku.selNohinbi_NN1.selectedIndex=document.frmNyuryoku.selShime_NN.selectedIndex;
	}
	if (apstrShimeTime==document.frmNyuryoku.selNohinbi_HH2.value + ':' + document.frmNyuryoku.selNohinbi_NN2.value){
		document.frmNyuryoku.selNohinbi_HH2.selectedIndex=document.frmNyuryoku.selShime_HH.selectedIndex;
		document.frmNyuryoku.selNohinbi_NN2.selectedIndex=document.frmNyuryoku.selShime_NN.selectedIndex;
	}
	if (apstrShimeTime==document.frmNyuryoku.selNohinbi_HH3.value + ':' + document.frmNyuryoku.selNohinbi_NN3.value){
		document.frmNyuryoku.selNohinbi_HH3.selectedIndex=document.frmNyuryoku.selShime_HH.selectedIndex;
		document.frmNyuryoku.selNohinbi_NN3.selectedIndex=document.frmNyuryoku.selShime_NN.selectedIndex;
	}
	if (apstrShimeTime==document.frmNyuryoku.selNohinbi_HH4.value + ':' + document.frmNyuryoku.selNohinbi_NN4.value){
		document.frmNyuryoku.selNohinbi_HH4.selectedIndex=document.frmNyuryoku.selShime_HH.selectedIndex;
		document.frmNyuryoku.selNohinbi_NN4.selectedIndex=document.frmNyuryoku.selShime_NN.selectedIndex;
	}
	if (apstrShimeTime==document.frmNyuryoku.selNohinbi_HH5.value + ':' + document.frmNyuryoku.selNohinbi_NN5.value){
		document.frmNyuryoku.selNohinbi_HH5.selectedIndex=document.frmNyuryoku.selShime_HH.selectedIndex;
		document.frmNyuryoku.selNohinbi_NN5.selectedIndex=document.frmNyuryoku.selShime_NN.selectedIndex;
	}
	if (apstrShimeTime==document.frmNyuryoku.selNohinbi_HH6.value + ':' + document.frmNyuryoku.selNohinbi_NN6.value){
		document.frmNyuryoku.selNohinbi_HH6.selectedIndex=document.frmNyuryoku.selShime_HH.selectedIndex;
		document.frmNyuryoku.selNohinbi_NN6.selectedIndex=document.frmNyuryoku.selShime_NN.selectedIndex;
	}
	if (apstrShimeTime==document.frmNyuryoku.selNohinbi_HH7.value + ':' + document.frmNyuryoku.selNohinbi_NN7.value){
		document.frmNyuryoku.selNohinbi_HH7.selectedIndex=document.frmNyuryoku.selShime_HH.selectedIndex;
		document.frmNyuryoku.selNohinbi_NN7.selectedIndex=document.frmNyuryoku.selShime_NN.selectedIndex;
	}

	if (document.frmNyuryoku.hidTodayUpdFlg.value=="1"){
		if ((document.frmNyuryoku.selTodayNohinbi_HH1.disabled==false) && apstrShimeTime==document.frmNyuryoku.selTodayNohinbi_HH1.value + ':' + document.frmNyuryoku.selTodayNohinbi_NN1.value){
			document.frmNyuryoku.selTodayNohinbi_HH1.selectedIndex=document.frmNyuryoku.selShime_HH.selectedIndex;
			document.frmNyuryoku.selTodayNohinbi_NN1.selectedIndex=document.frmNyuryoku.selShime_NN.selectedIndex;
		}
		if ((document.frmNyuryoku.selTodayNohinbi_HH2.disabled==false) && apstrShimeTime==document.frmNyuryoku.selTodayNohinbi_HH2.value + ':' + document.frmNyuryoku.selTodayNohinbi_NN2.value){
			document.frmNyuryoku.selTodayNohinbi_HH2.selectedIndex=document.frmNyuryoku.selShime_HH.selectedIndex;
			document.frmNyuryoku.selTodayNohinbi_NN2.selectedIndex=document.frmNyuryoku.selShime_NN.selectedIndex;
		}
		if ((document.frmNyuryoku.selTodayNohinbi_HH3.disabled==false) && apstrShimeTime==document.frmNyuryoku.selTodayNohinbi_HH3.value + ':' + document.frmNyuryoku.selTodayNohinbi_NN3.value){
			document.frmNyuryoku.selTodayNohinbi_HH3.selectedIndex=document.frmNyuryoku.selShime_HH.selectedIndex;
			document.frmNyuryoku.selTodayNohinbi_NN3.selectedIndex=document.frmNyuryoku.selShime_NN.selectedIndex;
		}
		if ((document.frmNyuryoku.selTodayNohinbi_HH4.disabled==false) && apstrShimeTime==document.frmNyuryoku.selTodayNohinbi_HH4.value + ':' + document.frmNyuryoku.selTodayNohinbi_NN4.value){
			document.frmNyuryoku.selTodayNohinbi_HH4.selectedIndex=document.frmNyuryoku.selShime_HH.selectedIndex;
			document.frmNyuryoku.selTodayNohinbi_NN4.selectedIndex=document.frmNyuryoku.selShime_NN.selectedIndex;
		}
		if ((document.frmNyuryoku.selTodayNohinbi_HH5.disabled==false) && apstrShimeTime==document.frmNyuryoku.selTodayNohinbi_HH5.value + ':' + document.frmNyuryoku.selTodayNohinbi_NN5.value){
			document.frmNyuryoku.selTodayNohinbi_HH5.selectedIndex=document.frmNyuryoku.selShime_HH.selectedIndex;
			document.frmNyuryoku.selTodayNohinbi_NN5.selectedIndex=document.frmNyuryoku.selShime_NN.selectedIndex;
		}
		if ((document.frmNyuryoku.selTodayNohinbi_HH6.disabled==false) && apstrShimeTime==document.frmNyuryoku.selTodayNohinbi_HH6.value + ':' + document.frmNyuryoku.selTodayNohinbi_NN6.value){
			document.frmNyuryoku.selTodayNohinbi_HH6.selectedIndex=document.frmNyuryoku.selShime_HH.selectedIndex;
			document.frmNyuryoku.selTodayNohinbi_NN6.selectedIndex=document.frmNyuryoku.selShime_NN.selectedIndex;
		}
		if ((document.frmNyuryoku.selTodayNohinbi_HH7.disabled==false) && apstrShimeTime==document.frmNyuryoku.selTodayNohinbi_HH7.value + ':' + document.frmNyuryoku.selTodayNohinbi_NN7.value){
			document.frmNyuryoku.selTodayNohinbi_HH7.selectedIndex=document.frmNyuryoku.selShime_HH.selectedIndex;
			document.frmNyuryoku.selTodayNohinbi_NN7.selectedIndex=document.frmNyuryoku.selShime_NN.selectedIndex;
		}
	}
	
	document.frmNyuryoku.hidShimeHH.value = document.frmNyuryoku.selShime_HH.value;
	document.frmNyuryoku.hidShimeNN.value = document.frmNyuryoku.selShime_NN.value;
}

-->
</script>
</head>

<%

dim agintChangeMeisai		'更新明細行
	
Dim aglngKigyoCd			'企業コード
Dim aglngKigyoNm			'企業名
Dim agintNohinbi(7)			'納品日1～7
Dim agintTodayNohinbi(7)	'当日納品日1～7
Dim agstrSentaku			'営業所・店舗選択ﾌﾗｸﾞ
Dim aglngHyoujikensu		'明細部に表示件数
Dim	aglngRcdNum
Dim	agintKensakuHoko
Dim aglngTenpoCd			'店舗CD
Dim aglngTikuCd				'営業所CD
Dim aglngKbn				'更新区分
Dim agintTodayUpdFlg		'当日分更新ﾌﾗｸﾞ
dim aglngGyoshaCd			'引継業者CD
Dim agstrKirikaeTime		'発注日切替時間
Dim agstrShimeTime			'発注締時間
Dim agstrHaisoMTbl()
Dim agstrHaisoPatternCd		' 配送パターンCD

Dim agintI					'ﾙｰﾌﾟｶｳﾝﾀ

	'メイン
	call Main

Sub Main()
'************************************************************************
'*  関数名　　: sub Main()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2002/06/05 Ver 001 版数を001とする  by 中本
'*            : 2005/07/12 Rev5.7.12 仕入先配送パターン追加対応 by 安倍
'************************************************************************
	Dim apintIdx

	'セッションチェック
	if not cfSessionChk then exit sub
	aglngGyoshaCd	 = ccur(Session("wk_ComCD"))	'引継業者CD

	'引継情報を変数に格納
	agintChangeMeisai= Request("hidIndex")		'更新明細行
	aglngKigyoCd	= Request("hidKigyoCd" & agintChangeMeisai)		'企業コード
	aglngKigyoNm	= Request("hidKigyoNm" & agintChangeMeisai)		'企業名
	aglngKbn		= Request("hidKBN" & agintChangeMeisai)			'更新区分
	' 配送パターンコード
	agstrHaisoPatternCd = Request("hidHaisoPatternCd" & agintChangeMeisai)
	
	agintNohinbi(1) = afSetNohinbi(Request("hidNohin1_" & agintChangeMeisai))	'納品日1
	agintNohinbi(2) = afSetNohinbi(Request("hidNohin2_" & agintChangeMeisai))	'納品日2
	agintNohinbi(3) = afSetNohinbi(Request("hidNohin3_" & agintChangeMeisai))	'納品日3
	agintNohinbi(4) = afSetNohinbi(Request("hidNohin4_" & agintChangeMeisai))	'納品日4
	agintNohinbi(5) = afSetNohinbi(Request("hidNohin5_" & agintChangeMeisai))	'納品日5
	agintNohinbi(6) = afSetNohinbi(Request("hidNohin6_" & agintChangeMeisai))	'納品日6
	agintNohinbi(7) = afSetNohinbi(Request("hidNohin7_" & agintChangeMeisai))	'納品日7	
	
	agintTodayNohinbi(1) = afSetNohinbi(Request("hidTodayNohin1_" & agintChangeMeisai))	'当日納品日1
	agintTodayNohinbi(2) = afSetNohinbi(Request("hidTodayNohin2_" & agintChangeMeisai))	'当日納品日2
	agintTodayNohinbi(3) = afSetNohinbi(Request("hidTodayNohin3_" & agintChangeMeisai))	'当日納品日3
	agintTodayNohinbi(4) = afSetNohinbi(Request("hidTodayNohin4_" & agintChangeMeisai))	'当日納品日4
	agintTodayNohinbi(5) = afSetNohinbi(Request("hidTodayNohin5_" & agintChangeMeisai))	'当日納品日5
	agintTodayNohinbi(6) = afSetNohinbi(Request("hidTodayNohin6_" & agintChangeMeisai))	'当日納品日6
	agintTodayNohinbi(7) = afSetNohinbi(Request("hidTodayNohin7_" & agintChangeMeisai))	'当日納品日7	
			
	aglngHyoujikensu = Request("selKensu") 
	aglngRcdNum = clng(Request("hidRcdNumber"))
	agintKensakuHoko = Request("hidKensakuHoukou")
				
	agstrSentaku = Request("hidSentaku")
	
	aglngTikuCd = Request("hidTikuCd" & agintChangeMeisai)
	aglngTenpoCd = Request("hidTenpoCd" & agintChangeMeisai)
			
	'発注切替時間取得
	if afGetControlM() = false then exit sub
	
	'企業仕入先の発注締時間取得
	if afGetShimeTime() = false then exit sub

	'当日分更新可能チェック
	if afGetNohinbi() = false then exit sub
			
	'店舗または地区の場合、通常納品未設定時は上位の情報を取得
	if (aglngKbn = "1" or aglngKbn = "2") AND _
	   (isnull(Request("hidNohin1_" & agintChangeMeisai)) = true OR Request("hidNohin1_" & agintChangeMeisai)="" OR Request("hidNohin1_" & agintChangeMeisai)=" ") THEN 
		' 基本配送であるならば
		If agstrHaisoPatternCd = "0" Then
			If afGetDfNohin() = false Then Exit Sub
		Else
			agintNohinbi(1) = "0"
			agintNohinbi(2) = "0"
			agintNohinbi(3) = "0"
			agintNohinbi(4) = "0"
			agintNohinbi(5) = "0"
			agintNohinbi(6) = "0"
			agintNohinbi(7) = "0"
		End If	
	end if

	call asEditHTML
	
end sub
%>


<%
Sub asEditHTML
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/06/05 Ver 001 版数を001とする  by 中本
'*            : 2013/07/12 Rev13.7.12 締時間の表示をIE9.0以上に対応 by 原田
'************************************************************************
Dim apintCnt
Dim apstrMeisyo
Dim apstrUnabled
Dim apstrDisabled

	Select Case Request("hidKBN" & agintChangeMeisai)
	'店舗
	Case 1
		apstrMeisyo = "店舗名"
	'営業所
	Case 2
		apstrMeisyo = "営業所名"
	'企業
	Case else
		apstrMeisyo = "企業名"
	End Select

%>
	
	<body onload="frmNyuryoku.selNohinbi_HH1.focus();">
	<form action="nyuryoku.asp" method="post" name="frmNyuryoku" target="fraUpdate" onsubmit="return false">
	<center>
	<!--見出し・明細部-->
	<TABLE WIDTH="1018px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" 
		   bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
		   bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
		   bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<TR bgcolor=<% = MASTER_TABLE_TITLE %>>
			<TD width=19% height=14px align=center>
				<FONT color=white><%=apstrMeisyo%></FONT>
			</TD>
			<TD width=9% align=center>
				<FONT color=white>既定締時間</FONT>
			</TD>
			<TD width=4% align=center bgcolor=<% = MASTER_TABLE_TITLE %>>
				<FONT color=white>締</FONT></TD>			
			<TD width=9% align=center>
				<FONT color=white>日</FONT>
			</TD>
			<TD width=9% align=center>
				<FONT color=white>月</FONT>
			</TD>
			<TD width=9% align=center>
				<FONT color=white>火</FONT>
			</TD>
			<TD width=9% align=center>
				<FONT color=white>水</FONT>
			</TD>
			<TD width=9% align=center>
				<FONT color=white>木</FONT>
			</TD>
			<TD width=9% align=center>
				<FONT color=white>金</FONT>
			</TD>
			<TD width=9% align=center>
				<FONT color=white>土</FONT>
			</TD>
			<TD width=5% align=center>
				<FONT color=white>更新</FONT>
			</TD>
		</TR>
		

		<TR height=10px bgcolor=<% = MASTER_TABLE_FIELD %>>
			<!--企業名-->
			<TD align=left rowspan="2"><% = aglngKigyoNm %></TD>			

			<TD align=left rowspan="2">
				<select name="selShime_HH" style="WIDTH: 40px" onchange="afDefaultSet();">
					<option value="NN" selected></option>
				<% for apintCnt = 0 to 23 
					if not(apintCnt = 6) then%>
					<% if (RIGHT("00" & apintCnt,2) = LEFT(agstrShimeTime,2)) then %>
						<option value="<%=RIGHT("00" & apintCnt,2)%>" selected><%=RIGHT("00" & apintCnt,2)%></option>
					<% else %>
						<option value="<%=RIGHT("00" & apintCnt,2)%>"><%=RIGHT("00" & apintCnt,2)%></option>
					<% end if 
					end if%>
				<% next %>
				</select>：<select name="selShime_NN" style="WIDTH: 40px" onchange="afDefaultSet();">
				<% select case RIGHT(agstrShimeTime,2)
				   case "00" %>
						<option value="NN"></option>
						<option value="00" selected>00</option>
						<option value="30">30</option>
				<% case "30"%>	
						<option value="NN"></option>
						<option value="00">00</option>
						<option value="30" selected>30</option>
				<% case else%>
						<option value="NN" selected></option>
						<option value="00">00</option>
						<option value="30">30</option>
				<% end select%>	
				</select>
				<INPUT type="hidden" name="hidShimeHH" value="<% = LEFT(agstrShimeTime,2) %>">
				<INPUT type="hidden" name="hidShimeNN" value="<% = RIGHT(agstrShimeTime,2) %>">
			</TD>			

			<TD align=center bgcolor=<% = MASTER_TABLE_TITLE %>>
			<FONT color=white>通常</FONT></TD>			

			<!--納品日1～7-->
			<% for agintI = 1 to 7 %>
			<TD align=center>
				<select name="selNohinbi_HH<%=agintI%>" style="WIDTH: 40px">
					<option value="NN"></option>
				<% for apintCnt = 0 to 23 
					if not(apintCnt = 6) then%>
					<% if (RIGHT("00" & apintCnt,2) = LEFT(agintNohinbi(agintI),2)) then %>
						<option value="<%=RIGHT("00" & apintCnt,2)%>" selected><%=RIGHT("00" & apintCnt,2)%></option>
					<% else %>
						<option value="<%=RIGHT("00" & apintCnt,2)%>"><%=RIGHT("00" & apintCnt,2)%></option>
					<% end if 
					end if%>
				<% next %>
				</select>：<select name="selNohinbi_NN<%=agintI%>" style="WIDTH: 40px">
				<% select case RIGHT(agintNohinbi(agintI),2)
				   case "00" %>
						<option value="NN"></option>
						<option value="00" selected>00</option>
						<option value="30">30</option>
				<% case "30"%>	
						<option value="NN"></option>
						<option value="00">00</option>
						<option value="30" selected>30</option>
				<% case else%>
						<option value="NN" selected></option>
						<option value="00">00</option>
						<option value="30">30</option>
				<% end select%>	
				</select>
			</TD>
			<% next %>			
			
			<TD align=center rowspan="2">
				<INPUT type="button" value="更新" name=btnTenpo align="center" style="WIDTH: 50px; height:20px"	width=50px onclick="{frmNyuryoku.hidUpdPhase.value='2';afUpdMeisai();}">
				<INPUT type="button" value="削除" name=btnTenpo align="center" style="WIDTH: 50px; height:20px"	width=50px onclick="{frmNyuryoku.hidUpdPhase.value='3';afUpdMeisai();}">
			</TD>
		</TR>

		<TR height=10px bgcolor=<% = MASTER_TABLE_FIELD %>>
			<TD align=center bgcolor=<% = MASTER_TABLE_TITLE %>>
			<FONT color=white>当日</FONT></TD>			
			
			<!--納品日1～7-->
			<% for agintI = 1 to 7 %>
			<TD align=center>
			<%		if agstrHaisoMTbl(agintI-1,0) <> "0" then%>
						<select name="selTodayNohinbi_HH<%=agintI%>" style="WIDTH: 40px">
			<%		else%>
						<select name="selTodayNohinbi_HH<%=agintI%>" style="WIDTH: 40px" disabled>
			<%		end if%>
						<option value="" selected></option>
					<% for apintCnt = 0 to 23 
						if not(apintCnt = 6) then%>
						<% if (RIGHT("00" & apintCnt,2) = LEFT(agintTodayNohinbi(agintI),2)) then %>
							<option value="<%=RIGHT("00" & apintCnt,2)%>" selected><%=RIGHT("00" & apintCnt,2)%></option>
						<% else %>
							<option value="<%=RIGHT("00" & apintCnt,2)%>"><%=RIGHT("00" & apintCnt,2)%></option>
						<% end if 
						end if%>
					<% next
					if agstrHaisoMTbl(agintI-1,0) <> "0" then
						apstrDisabled = ""
					else
						apstrDisabled = "disabled"
					end if%>
					</select>：<select name="selTodayNohinbi_NN<%=agintI%>" style="WIDTH: 40px" <%=apstrDisabled%>>
					<% select case RIGHT(agintTodayNohinbi(agintI),2)
					   case "00" %>
							<option value=""></option>
							<option value="00" selected>00</option>
							<option value="30">30</option>
					<% case "30"%>	
							<option value="00">00</option>
							<option value="30" selected>30</option>
					<% case else%>
							<option value="" selected></option>
							<option value="00">00</option>
							<option value="30">30</option>
					<% end select%>	
					</select>
			</TD>
			<% next %>		
		</TR>
	</TABLE>
	<INPUT type="hidden" name="hidUpFlg"		value="1">
	<INPUT type="hidden" name="hidUpdPhase"		value="">
	
	<INPUT type="hidden" name="selKigyo"		value="<%=aglngKigyoCd%>">
	<INPUT type="hidden" name="hidTikuCd"		value=<% = aglngTikuCd %>>
	<INPUT type="hidden" name="hidTenpoCd"		value=<% = aglngTenpoCd %>>
	<INPUT type="hidden" name="selKensu"		value="<%=aglngHyoujikensu%>">
	<INPUT type="hidden" name="hidSentaku"		value="<%=agstrSentaku %>">
	<INPUT type="hidden" name="hidKensakuHoukou" value="<%=agintKensakuHoko%>">
	<INPUT type="hidden" name="hidRcdNumber"	value=<%= aglngRcdNum %>>
	<INPUT type="hidden" name="hidKBN"			value=<% = aglngKbn %>>
	<INPUT type="hidden" name="hidTodayUpdFlg"	value="<% = agintTodayUpdFlg %>">
	<INPUT type="hidden" name="hidTodayUpdFlg_Yobi"	value="<% = agstrHaisoMTbl(0,0)%>,<%=agstrHaisoMTbl(1,0)%>,<%=agstrHaisoMTbl(2,0)%>,<%=agstrHaisoMTbl(3,0)%>,<%=agstrHaisoMTbl(4,0)%>,<%=agstrHaisoMTbl(5,0)%>,<%=agstrHaisoMTbl(6,0)%>">

	<INPUT type="hidden" name="hidKirikaeTime"	value="<% = agstrKirikaeTime %>">
	<INPUT type="hidden" name="selHaisoPattern" value="<% = agstrHaisoPatternCd %>" >
	
	
	</form>
	</center>
	
	</body>
	</html>

<%

End Sub
%>

<%function afSetNohinbi(apintNohinbi)
'************************************************************************
'*  関数名　　: function afSetNohinbi() 
'*  版数　　　: 001
'*  機能概要　: 曜日をセットする
'*  引数　　　: apintNohinbi
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/06/05 Ver 001 版数を001とする  by 中本
'************************************************************************

	if isnull(apintNohinbi) = true or apintNohinbi = "" or apintNohinbi = " " then
	    afSetNohinbi = ""
	else
	    afSetNohinbi = apintNohinbi
	end if 

end function%>

<%
function afGetControlM()
'************************************************************************
'*  関数名　　: function afGetControlM() 
'*  版数　　　: 001
'*  機能概要　: 発注日切替時間取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/06/05 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apintCnt	'検索件数
	Dim apstrSQL

	afGetControlM = false
	
	'M_企業選択からデータ取得
	apstrSQL = "SELECT 発注日切替時間 FROM M_ｺﾝﾄﾛｰﾙ WHERE ID=1"
		   
    select case cfGetSearchData(apstrSQL,agstrKirikaeTime,true)
    case SQL_SUCCESS
	case SQL_DATA_NONE
		call asMsgHTML("基本マスタが登録されていません","")
		exit function
	case SQL_NG
		Call csOutputLogtxt(Err.Number, "afGetControlM(nyuryoku_shime.asp)" & ":" & Err.Description & ":" & apstrSQL, "Error", "gmf870")
		call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
		exit function
    end select
	
	afGetControlM = true
	
End function
%>

<%
function afGetShimeTime()
'************************************************************************
'*  関数名　　: function afGetShimeTime() 
'*  版数　　　: 001
'*  機能概要　: 発注日切替時間取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/06/05 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apintCnt	'検索件数
	Dim apstrSQL

	afGetShimeTime = false
	
	'M_企業仕入先からデータ取得
	apstrSQL = "SELECT 発注締時間 FROM M_企業仕入先" & _
			   " WHERE 企業CD=" & aglngKigyoCd & _
			   " AND 仕入先CD=" & aglngGyoshaCd
		   
    select case cfGetSearchData(apstrSQL,agstrShimeTime,true)
    case SQL_SUCCESS
	case SQL_DATA_NONE
		'存在しない場合は""
		agstrShimeTime = ""
	case SQL_NG
		Call csOutputLogtxt(Err.Number, "afGetShimeTime(nyuryoku_shime.asp)" & ":" & Err.Description & ":" & apstrSQL, "Error", "gmf870")
		call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
		exit function
    end select
	
	afGetShimeTime = true
	
End function
%>

<%
function afGetNohinbi()
'************************************************************************
'*  関数名　　: function afGetNohinbi() 
'*  版数　　　: 001
'*  機能概要　: 当日納品日存在チェック
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/06/05 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apintCnt	'検索件数
	Dim apstrSQL
	Dim apintIdx
	Dim apstrNm
	Dim aplngCd

	afGetNohinbi = false
	
	'店舗または地区の場合
	if aglngKbn = "1" OR aglngKbn = "2" then
		if aglngKbn = "1" then
			apstrNm = "店舗"
			aplngCd = aglngTenpoCd	
		else
			apstrNm = "地区"
			aplngCd = aglngTikuCd	
		end if		   

		apstrSQL = "SELECT 納品日1,納品日2,納品日3" & _
				   ",納品日4,納品日5,納品日6,納品日7" & _
				   " FROM M_配送基本" & apstrNm & _
				   " WHERE 企業CD=" & aglngKigyoCd & _
				   " AND 仕入先CD=" & aglngGyoshaCd & _
				   " AND " & apstrNm & "CD=" & aplngCd	 & _
				   " AND 配送パターンCD = " & agstrHaisoPatternCd & _
				   " AND 当日納品区分=1" 	
			   
		select case cfMkArraySearchData(apstrSQL,apintCnt,agstrHaisoMTbl,True)
		case SQL_SUCCESS
			agintTodayUpdFlg = 1
			afGetNohinbi = true
			exit function
		case SQL_DATA_NONE
		case SQL_NG
			Call csOutputLogtxt(Err.Number, "afGetNohinbi(nyuryoku_shime.asp)" & ":" & Err.Description & ":" & apstrSQL, "Error", "gmf870")
			call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
			exit function
		end select
	end if	    

	'店舗で当日納品が設定されていない場合、M_基本配送地区を検索
	if aglngKbn = "1" then
		apstrSQL = "SELECT 納品日1,納品日2,納品日3" & _
				   ",納品日4,納品日5,納品日6,納品日7" & _
				   " FROM M_配送基本地区" & _
				   " WHERE 企業CD=" & aglngKigyoCd & _
				   " AND 仕入先CD=" & aglngGyoshaCd & _
				   " AND 地区CD=" & aglngTikuCd	 & _
				   " AND 配送パターンCD = " & agstrHaisoPatternCd & _
				   " AND 当日納品区分=1" 	
		select case cfMkArraySearchData(apstrSQL,apintCnt,agstrHaisoMTbl,True)
		case SQL_SUCCESS
			agintTodayUpdFlg = 1
			afGetNohinbi = true
			exit function
		case SQL_DATA_NONE
		case SQL_NG
			Call csOutputLogtxt(Err.Number, "afGetNohinbi(nyuryoku_shime.asp)" & ":" & Err.Description & ":" & apstrSQL, "Error", "gmf870")
			call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
			exit function
		end select
	end if

	'企業の場合、または店舗、地区で当日納品が設定されていない場合
	apstrSQL = "SELECT 納品日1,納品日2,納品日3" & _
			   ",納品日4,納品日5,納品日6,納品日7" & _
			   " FROM M_配送基本" & _
			   " WHERE 企業CD=" & aglngKigyoCd & _
			   " AND 仕入先CD=" & aglngGyoshaCd & _
				" AND 配送パターンCD = " & agstrHaisoPatternCd & _
			   " AND 当日納品区分=1" 	
			   
	select case cfMkArraySearchData(apstrSQL,apintCnt,agstrHaisoMTbl,True)
	case SQL_SUCCESS
		agintTodayUpdFlg = 1
	case SQL_DATA_NONE
		redim agstrHaisoMTbl(6,0)
		agintTodayUpdFlg = 0
		agstrHaisoMTbl(0,0) = 0
		agstrHaisoMTbl(1,0) = 0
		agstrHaisoMTbl(2,0) = 0
		agstrHaisoMTbl(3,0) = 0
		agstrHaisoMTbl(4,0) = 0
		agstrHaisoMTbl(5,0) = 0
		agstrHaisoMTbl(6,0) = 0
	case SQL_NG
		Call csOutputLogtxt(Err.Number, "afGetNohinbi(nyuryoku_shime.asp)" & ":" & Err.Description & ":" & apstrSQL, "Error", "gmf870")
		call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
		exit function
	end select

	afGetNohinbi = true
	
End function
%>

<%
function afGetDfNohin()
'************************************************************************
'*  関数名　　: function afGetDfNohin() 
'*  版数　　　: 001
'*  機能概要　: 上位の通常発注データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/08/01 Ver 001 版数を001とする  by 中本
'*            : 2005/07/12 Rev5.7.12 仕入先配送パターン追加対応 by 安倍
'************************************************************************
	Dim apintCnt	'検索件数
	Dim apintArray()
	Dim apstrSQL
	Dim apWkCd

	On Error Resume Next
	afGetDfNohin = false

	apstrSQL = "PM_通常発注締時間取得 "
	apstrSQL = apstrSQL & aglngKigyoCd & "," & Session("wk_ComCD") & "," & aglngTenpoCd & "," & aglngTikuCd
	apstrSQL = apstrSQL & "," & aglngKbn & "," & CInt(agstrHaisoPatternCd)

	'検索データの取得
	select case cfMkArraySearchData(apstrSQL,apintCnt,apintArray,True)
	case SQL_DATA_NONE
		call asMsgHTML("通常発注情報が設定されていません","")
		exit function
	case SQL_NG
		Call csOutputLogtxt(Err.Number, "afGetDfNohin(nyuryoku_shime.asp)" & ":" & Err.Description, "Error", "gmf870")
		call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
		exit function
	case else
		agintNohinbi(1) = afSetNohinbi(apintArray(0,0))	'納品日1
		agintNohinbi(2) = afSetNohinbi(apintArray(1,0))	'納品日2
		agintNohinbi(3) = afSetNohinbi(apintArray(2,0))	'納品日3
		agintNohinbi(4) = afSetNohinbi(apintArray(3,0))	'納品日4
		agintNohinbi(5) = afSetNohinbi(apintArray(4,0))	'納品日5
		agintNohinbi(6) = afSetNohinbi(apintArray(5,0))	'納品日6
		agintNohinbi(7) = afSetNohinbi(apintArray(6,0))	'納品日7	
		agintTodayNohinbi(1)= afSetNohinbi(apintArray(7,0))	'当日納品日7
		agintTodayNohinbi(2)= afSetNohinbi(apintArray(8,0))	'当日納品日7
		agintTodayNohinbi(3)= afSetNohinbi(apintArray(9,0))	'当日納品日7
		agintTodayNohinbi(4)= afSetNohinbi(apintArray(10,0))	'当日納品日7
		agintTodayNohinbi(5)= afSetNohinbi(apintArray(11,0))	'当日納品日7
		agintTodayNohinbi(6)= afSetNohinbi(apintArray(12,0))	'当日納品日7
		agintTodayNohinbi(7)= afSetNohinbi(apintArray(13,0))	'当日納品日7
	end select	
	
	afGetDfNohin = true
	
End function
%>

<%
Sub asMsgHTML(apstrMsg1,apstrMsg2)
'************************************************************************
'*  関数名　　: Sub asMsgHTML() 
'*  版数　　　: 001
'*  機能概要　: メッセージHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/06/04 Ver 001 版数を001とする  by 中本
'************************************************************************

	'HTML作成
	%>
	<BODY onload="">
	<CENTER>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<center>
				<font color="red">
				<strong><%=apstrMsg1%><BR><%=apstrMsg2%>
				</strong>
				</font>
			</center>
			</td>
		</tr>
	</table>
	</CENTER>
	</BODY>
	</HTML>
	<%
end sub
%>
