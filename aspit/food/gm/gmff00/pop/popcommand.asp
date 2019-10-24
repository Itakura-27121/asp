<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : popcommand.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　	  : 2007/11/07 Rev 7.11.7 新規作成  by 田村
'*  更新履歴　	  : 2005/05/30 Rev 8.5.30 更新ﾃﾞｰﾀが表示に反映されないﾊﾞｸﾞ修正 by大庭
'*  更新履歴    　: 2008/06/09 Rev 8.6.9 明細1件のとき削除されないバグ修正 by 大庭
'*  更新履歴　    : 2009/07/02 Rev 9.7.2 ポケットフーズ2次フェーズ対応 by M.Iiduka
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../<% = Master_StyleSheet %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
<% call csFuncIsBlank%>
<% call csFuncIsNumeric2%>
<% call csFuncToHankaku%>
<% call csFuncChkLength%>

//検索内容のチェック
function afChkSearch()
{	
	//hidBunruiの設定
	if(parent.fraList.frmSearch.hidBunrui.value==99){
		var xIdx;
		for(xIdx=0;xIdx<4;xIdx++){
			if(parent.fraList.frmSearch.rdoBunrui[xIdx].checked==true){
				parent.fraList.frmSearch.hidBunruiSentaku.value = xIdx + 1;
			}
		}
	}
	
	if (parent.fraList.document.frmSearch.hidHyojiGamenKbn.value==0){
		//選択リストチェック
		if (parent.fraList.document.frmSearch.hidSetteiKbn.value==0){
			if (parent.fraList.document.frmSearch.selTaisyo.value==""){
				alert("業態を選択して下さい");
				parent.fraList.document.frmSearch.selTaisyo.focus();
				return false;
			}
		}
		if (parent.fraList.document.frmSearch.hidSetteiKbn.value==1){
			if (parent.fraList.document.frmSearch.selTaisyo.value==""){
				alert("店舗を選択して下さい");
				parent.fraList.document.frmSearch.selTaisyo.focus();
				return false;
			}
		}
	}
	//全角から半角へ変更
	<% csToHankaku "parent.fraList.document.frmSearch.txtMenuCdFrom" %>
	<% csToHankaku "parent.fraList.document.frmSearch.txtMenuCdTo" %>
	//数値チェック
	if (csFuncIsNumeric2(parent.fraList.document.frmSearch.txtMenuCdFrom,8,0)==false){return false;}
	if (csFuncIsNumeric2(parent.fraList.document.frmSearch.txtMenuCdTo,8,0)==false){return false;}	
	//マイナス値チェック
	if (ChkMinus(parent.fraList.document.frmSearch.txtMenuCdFrom)==false){return false;}
	if (ChkMinus(parent.fraList.document.frmSearch.txtMenuCdTo)==false){return false;}

	//大小比較チェック
	<% csNumcompare "parent.fraList.document.frmSearch.txtMenuCdFrom","parent.fraList.document.frmSearch.txtMenuCdTo" %>

	<% csChkSQL "parent.fraList.document.frmSearch.txtMenuNm" %> //商品情報文字数チェック
	if (csFuncChkLength(parent.fraList.document.frmSearch.txtMenuNm,50)==false){return false;}	//文字数制限

	//分類の選択ができる場合(ただし"全て"以外)、アラート
	if(parent.fraList.frmSearch.hidBunrui.value==99 && parent.fraList.frmSearch.hidBunruiSentaku.value!=4){
		var xMsg;
		if(parent.fraList.frmSearch.hidBunruiSentaku.value==1){
			xMsg = "『キャンペーン』"
		}
		if(parent.fraList.frmSearch.hidBunruiSentaku.value==2){
			xMsg = "『引換』"
		}
		if(parent.fraList.frmSearch.hidBunruiSentaku.value==3){
			xMsg = "『契約』"
		}
		if (confirm(xMsg + " にて設定を行います")==false){
			return false;
		}
	}
	
	return true;
}
function afFukusyaChkSearch()
{
		//選択リストチェック
		if (parent.fraList.document.frmSearch.hidSetteiKbn.value==0){
			if (parent.fraList.document.frmSearch.selTaisyo.value==""){
				alert("業態を選択して下さい");
				parent.fraList.document.frmSearch.selTaisyo.focus();
				return false;
			}
		}
		if (parent.fraList.document.frmSearch.hidSetteiKbn.value==1){
			if (parent.fraList.document.frmSearch.selTaisyo.value==""){
				alert("店舗を選択して下さい");
				parent.fraList.document.frmSearch.selTaisyo.focus();
				return false;
			}
		}
		//未選択対象チェック
		if (parent.fraList.document.frmSearch.hidTaisyoBetuSettei.value==1){
			alert("複写対象は未設定のものを指定してください");
			return false;
		}
	return true;
}

function afKyanpenKakakuChk()
{
	if(parent.fraMeisai.frmMeisai.hidBunruiSentaku.value=="4"){
		return true;
	}
	if (parent.fraMeisai.frmMeisai.hidDispCnt.value!=0){
		for (xjIdx=0;xjIdx < (parent.fraMeisai.frmMeisai.txtKyanpenKakaku.length);xjIdx++){
			//ｷｬﾝﾍﾟｰﾝ価格
			if (csFuncToHankaku(parent.fraMeisai.frmMeisai.txtKyanpenKakaku[xjIdx])==false){return false;}			//全角→半角			
			if (csFuncIsNumeric2(parent.fraMeisai.frmMeisai.txtKyanpenKakaku[xjIdx],6,0)==false){return false;}		
			if (ChkMinus(parent.fraMeisai.frmMeisai.txtKyanpenKakaku[xjIdx])==false){return false;}					//マイナス値チェック
		}
	}else{
		//ｷｬﾝﾍﾟｰﾝ価格
		if (csFuncToHankaku(parent.fraMeisai.frmMeisai.txtKyanpenKakaku)==false){return false;}				//全角→半角		
		if (csFuncIsNumeric2(parent.fraMeisai.frmMeisai.txtKyanpenKakaku,6,0)==false){return false;}		
		if (ChkMinus(parent.fraMeisai.frmMeisai.txtKyanpenKakaku)==false){return false;}					//マイナス値チェック
	}
	
	//ｷｬﾝﾍﾟｰﾝﾒﾆｭｰ名称チェック
		var xIndex;
		var jIdx;
		var aryMenuCnt;
		var xDidpCnt;
		var xCount;
	
		xDidpCnt = Number(parent.fraMeisai.frmMeisai.hidDispCnt.value);
		aryMenuCnt = parent.fraMeisai.frmMeisai.hidMenuCntArray.value.split(",");

		xIndex = 0;
		//全サブメニューLOOP
		if((parent.fraMeisai.frmMeisai.hidDispMenuCnt.value == "1")||(xDidpCnt == 0)){
			if (csFuncChkLength(parent.fraMeisai.frmMeisai.txtKMenuNm,50)==false){return false}; //桁数チェック
		}else{
			for(jIdx=0;jIdx<=xDidpCnt;jIdx++){
				if(Number(aryMenuCnt[xIndex])==1){
					if (csFuncChkLength(parent.fraMeisai.frmMeisai.txtKMenuNm[xIndex],50)==false){return false}; //桁数チェック
					xIndex = xIndex + 1;
				}else{
					aryMenuCnt[xIndex] = Number(aryMenuCnt[xIndex]) - 1;
				}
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

function afFukusyaChkSearch()
{
	if (parent.fraMeisai.frmFukusya.selFukusyaTenpoList.selectedIndex==-1){
		alert("対象先店舗を選択してください");
		return false;
	}
	
	return true;
}


//コマンドボタン動作処理
function afshiborikomiimg1()
{
	if (shiborikomiimg.disabled==false){
		document.shiborikomiimg.src="../../images/shiborikomi_on.gif";
	}
}
function afshiborikomiimg2()
{
	if (shiborikomiimg.disabled==false){
		document.shiborikomiimg.src="../../images/shiborikomi.gif";
	}
}
function afFukusyaimg1()
{
	if (fukusyaimg.disabled==false){
		document.fukusyaimg.src="../../images/fukusya_on.gif";
	}
}
function afFukusyaimg2()
{
	if (fukusyaimg.disabled==false){
		document.fukusyaimg.src="../../images/fukusya.gif";
	}
}
function afKoushinimg1()
{
	if (koushinimg.disabled==false){
		document.koushinimg.src="../../images/koushin_on.gif";
	}
}
function afKoushinimg2()
{
	if (koushinimg.disabled==false){
		document.koushinimg.src="../../images/koushin.gif";
	}
}
function afTojiruimg1()
{
	document.tojiruimg.src="../../images/tojiru_on.gif";
}
function afTojiruimg2()
{
	document.tojiruimg.src="../../images/tojiru.gif";
}
function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "キャンペーン商品設定" %>
	return true;
}

//検索ボタン押下時
function afshiborikomi()
{	
	shiborikomiimg.disabled=true;
	shiborikomiimg.src="../../images/shiborikomi_disable.gif";
//	fukusyaimg.disabled=true
//	fukusyaimg.src="../../images/fukusya_disable.gif";
	koushinimg.disabled=true
	koushinimg.src="../../images/koushin_disable.gif";
	//クッキー保存
	parent.fraList.asSetDispCnt(parent.fraList.frmSearch.selHyoujiKensuList.value);

	//ｷｬﾝﾍﾟｰﾝ価格入力後絞込検索(ｷｬﾝﾍﾟｰﾝ価格登録用)<始>
	if (parent.fraList.frmSearch!=undefined){
		if (parent.fraMeisai.frmMeisai!=undefined){
			if (parent.fraMeisai.frmMeisai.txtKyanpenKakaku!=undefined){
			var xKyanpenKakaku=""
			var xMenuCd=""
			var xMenuNm=""
			var xTujoKakaku=""
			var xjIdx=""
						
				if (parent.fraMeisai.frmMeisai.txtKyanpenKakaku.length!=undefined){
					for (xjIdx=0;xjIdx < parent.fraMeisai.frmMeisai.txtKyanpenKakaku.length ;xjIdx++){
						xKyanpenKakaku=xKyanpenKakaku + ',' + parent.fraMeisai.frmMeisai.txtKyanpenKakaku[xjIdx].value
						xMenuCd=xMenuCd + ',' + parent.fraMeisai.frmMeisai.hidMenuCd[xjIdx].value
						xMenuNm=xMenuNm + ',' + parent.fraMeisai.frmMeisai.hidMenuNm[xjIdx].value
						xTujoKakaku=xTujoKakaku + ',' + parent.fraMeisai.frmMeisai.hidTujoKakaku[xjIdx].value
					}
					parent.fraList.frmSearch.txtKyanpenKakaku.value=xKyanpenKakaku.substr(1)
					parent.fraList.frmSearch.hidMenuCd.value=xMenuCd.substr(1)
					parent.fraList.frmSearch.hidMenuNm.value=xMenuNm.substr(1)
					parent.fraList.frmSearch.hidTujoKakaku.value=xTujoKakaku.substr(1)
				}else{
					parent.fraList.frmSearch.txtKyanpenKakaku.value=parent.fraMeisai.frmMeisai.txtKyanpenKakaku.value
					parent.fraList.frmSearch.hidMenuCd.value=parent.fraMeisai.frmMeisai.hidMenuCd.value
					parent.fraList.frmSearch.hidMenuNm.value=parent.fraMeisai.frmMeisai.hidMenuNm.value
					parent.fraList.frmSearch.hidTujoKakaku.value=parent.fraMeisai.frmMeisai.hidTujoKakaku.value
				}

			}
		}
	}
	//ｷｬﾝﾍﾟｰﾝ価格入力後絞込検索(ｷｬﾝﾍﾟｰﾝ価格登録用)<終>
	
	
	parent.fraList.asSetDispCnt(parent.fraList.frmSearch.selHyoujiKensuList.value);
	parent.fraList.frmSearch.hidPhase.value=0
	parent.fraList.frmSearch.submit();
}

function afKoushin()
{
	if (parent.fraList.frmSearch.hidPhase.value==3){	//複写更新処理
		koushinimg.disabled=true
		koushinimg.src="../../images/koushin_disable.gif";
		
		var xjIdx=""
		for (xjIdx=0;xjIdx<parent.fraMeisai.frmFukusya.selFukusyaTenpoList.length;xjIdx++){
			if (parent.fraMeisai.frmFukusya.selFukusyaTenpoList[xjIdx].selected==true){
				if (xjIdx==0){
					parent.fraMeisai.frmFukusya.hidTaisyoNm.value=parent.fraMeisai.frmFukusya.selFukusyaTenpoList[xjIdx].text
				}else{
					parent.fraMeisai.frmFukusya.hidTaisyoNm.value=parent.fraMeisai.frmFukusya.hidTaisyoNm.value + ',' + parent.fraMeisai.frmFukusya.selFukusyaTenpoList[xjIdx].text
				}
			}
		}	
		parent.fraMeisai.frmFukusya.submit();
		parent.fraList.frmSearch.hidPhase.value=0
	}else{
		parent.fraList.frmSearch.hidSyukaiFlg.value='';
		parent.fraMeisai.frmMeisai.hidPhase.value=2	//通常更新処理
		shiborikomiimg.src="../../images/shiborikomi_disable.gif";
		shiborikomiimg.disabled=true
		koushinimg.src="../../images/koushin_disable.gif";
		koushinimg.disabled=true
		parent.fraMeisai.frmMeisai.submit();
	}
}

function affukusya()
{
	shiborikomiimg.src="../../images/shiborikomi_disable.gif";
	shiborikomiimg.disabled=true
	fukusyaimg.src="../../images/fukusya_disable.gif";
	fukusyaimg.disabled=true
	koushinimg.src="../../images/koushin_disable.gif";
	koushinimg.disabled=true
	parent.fraList.frmSearch.hidPhase.value=3	
	parent.fraList.frmSearch.submit();
	
}


// キャンペーン設定画面の開閉
var subWin
function afTenpoSentaku(apintMenuCd
	,apstrMenuNm
	,apstrTujoKakaku
	,apstrDateTime
	,apinthidPhasePopTenpo
	,apintSentakuBasyo
	,apintSetteiKbn
	,apintSelTaisyo) {
	var url;
	var option;
	
	url = '../popTenpo/poptenpo.asp?hidMenuCd=' + apintMenuCd;
	url = url + '&hidMenuNm=' + apstrMenuNm;
	url = url + '&hidTujoKakaku=' + apstrTujoKakaku;
	url = url + '&hidSakuseiNitiji=' + apstrDateTime;
	url = url + '&hidPhasePopTenpo=' + apinthidPhasePopTenpo;
	url = url + '&hidPopSentakuBasyo=' + apintSentakuBasyo;
	url = url + '&hidSetteiKbn=' + apintSetteiKbn;
	url = url + '&hidSelTaisyo=' + apintSelTaisyo;
	
	option = 'width=600,height=500,scrollbars=yes';
	option = option + ',toolbar=no,menubar=no';
	option = option + ',status=no,location=no,resizable=yes';
	
	subWin = window.open(url,'subWindowTenpo',option);
}

function asWinTenpoClose()
{
		if (subWin!=null){
			subWin.close();
		}
}
//販促ﾁﾗｼｷｬﾝﾍﾟｰﾝ設定ﾎﾞﾀﾝdisable解除
function asKyanpenbtnDisable(){
	<% if cint(request("hidSeniPhase"))<>0 then	%>
		if (parent.opener.parent.fraMeisai.frmKyanpen!=undefined){
			parent.opener.parent.fraMeisai.frmKyanpen.Kyanpenbtn.disabled=false
		}
	<% end if	%>
}

function afAskKousin(){
	if (parent.fraList.frmSearch.hidPhase.value==3){	//複写更新処理
		if (afFukusyaChkSearch()==false){
			return false;
		}
	}
	if (confirm("更新してよろしいですか？")==false){
		return false;
	}
	return true;
}
//popｷｬﾝﾍﾟｰﾝ画面が閉じる時、販促ﾁﾗｼへﾃﾞｰﾀ送付
function asSendDataHansoku(){
	if (parent.fraMeisai!=undefined){
		if (parent.fraMeisai.asSendDataHansoku!=undefined){
			parent.fraMeisai.asSendDataHansoku();
		}
	}
}

function asKakunin(){
	<% if cint(request("hidSeniPhase"))<>0 then	%>
	if (parent.fraMeisai.frmMeisai!=undefined){
		if (parent.fraMeisai.frmMeisai.hidKyanpenTourokuFlg.value!=1){
			if (confirm("販促ﾁﾗｼ登録時にｷｬﾝﾍﾟｰﾝﾃﾞｰﾀを登録しますか？")==false){
				if (parent.opener.parent.fraMeisai.frmKyanpen!=undefined){
					parent.opener.parent.fraMeisai.frmKyanpen.hidKyanpenTourokuFlg.value=2
				}
			}else{
				if (parent.opener.parent.fraMeisai.frmKyanpen!=undefined){
					parent.opener.parent.fraMeisai.frmKyanpen.hidKyanpenTourokuFlg.value=1
				}
			}
		}
	}
	<% end if	%>
}
/*
function asKeikoku(){
	<%' if cint(request("hidSeniPhase"))<>0 then	%>
	if (parent.fraMeisai.frmMeisai!=undefined){
		if (parent.fraMeisai.frmMeisai.hidKyanpenTourokuFlg.value!=1){
			parent.opener.parent.fraMeisai.frmKyanpen.hidKyanpenTourokuFlg.value=2
			alert("ｷｬﾝﾍﾟｰﾝﾃﾞｰﾀは反映されません")	
		}
	}
	<%' end if	%>
}
*/
//-->
</script>

<body onunload="asKakunin();asKyanpenbtnDisable();asWinTenpoClose();">

<table height="100%" width="100%">
<tr><td valign="middle" ALIGN="center">

<%	'HTML文作成
	'初期表示
	
	
%>
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
	<tr>
		<!--検索画面ボタン(使用可)-->
		<td NOWRAP align="center">
			<a href="#" target="_self" onMouseOver="afshiborikomiimg1()" onMouseOut="afshiborikomiimg2()">
			<img SRC="../../images/shiborikomi.gif" name="shiborikomiimg" alt="絞込検索" onclick="if(afChkSearch()){afshiborikomi();}" border="0" WIDTH="90" HEIGHT="18"></td></a></tr>
	<tr>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<!--
		<% if (cint(request("hidPushFlg"))=1) and Trim(request("hidTirasiTaisyoKbn"))<>"1" then%>
			<td NOWRAP align="center">
				<a href="#" target="_self" onMouseOver ="afFukusyaimg1()" onMouseOut="afFukusyaimg2()">
				<img SRC="../../images/fukusya.gif" name="fukusyaimg" alt="複写" onclick="affukusya();" border="0" WIDTH="90" HEIGHT="18"></td></a>
		
		<% else	%>

		
		
			<td NOWRAP align="center">
				<a href="#" target="_self" onMouseOver="afFukusyaimg1()" onMouseOut="afFukusyaimg2()">
				<img SRC="../../images/fukusya_disable.gif" disabled name="fukusyaimg" alt="複写"border="0" WIDTH="90" HEIGHT="18"></td></a>
		<% end if	%>
		-->
		
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
	</tr>
	<tr>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<td NOWRAP align="center">
			<a href="#" target="_self" onMouseOver="afKoushinimg1()" onMouseOut="afKoushinimg2()">
			<img SRC="../../images/koushin_disable.gif" disabled name="koushinimg" alt="更新" onclick="if(parent.fraCommand.afKyanpenKakakuChk()){if(afAskKousin()){asSendDataHansoku();parent.fraMeisai.afDataSet();afKoushin();}}" border="0" WIDTH="90" HEIGHT="18" disabled></td></a>
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
	</tr>
	<tr>
		<td NOWRAP align="center">
			<a href="#" target="_self" onMouseOver="afTojiruimg1()" onMouseOut="afTojiruimg2()">
			<img SRC="../../images/tojiru.gif" name="tojiruimg" alt="閉じる" onclick="if(afAskEnd()){asKyanpenbtnDisable();top.window.close();}" border="0" WIDTH="90" HEIGHT="18"></td></a></tr>
	
	</table>
	</td></tr>
	<!--検索画面に戻る-->
	<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai">
		<input type="hidden" name="selHyoujiKensuList" value="<%=Request("selHyoujiKensuList")%>">
	</form>
	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../../menu/default.asp?hidType=<%=CON_HONBU%>" method="POST" name="frmMenu" target="_parent">
	</form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
	</form>
</table>
</body>
</html>
