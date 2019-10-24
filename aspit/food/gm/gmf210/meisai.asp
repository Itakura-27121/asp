<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->

<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 業者企業食材マスタの検索画面を作成
'*  備考        :
'*  更新履歴    : 2001/03/16 Ver 001 版数を001とする  by 白石
'*              : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*              : 2001/05/09 Ver 003 ﾃｰﾌﾞﾙﾚｲｱｳﾄ変更対応　by 志藤
'*              : 2001/05/10 Ver 003 ﾃｰﾌﾞﾙﾚｲｱｳﾄ変更対応　by 山村
'*              : 2001/12/13 Ver 004 諸口・相場品エラーチェックと表示方法変更　by 宮城
'*              : 2002/04/08 Ver 005 ボタン表示を上部にも追加　by 宮城
'*              : 2002/04/15 Ver 006 分類、名称が変更の場合は自動承認しない by 山村
'*              : 2003/09/22 Ver 3.9.22 企業食材名称を企業食材マスタから表示する by 山村
'*              : 2004/02/23 Ver 4.2.23 諸口を複数設定できるように変更 by 山村
'*              : 2005/07/22 Rev5.7.25 配送パターン追加対応 by 安倍
'*              : 2008/12/17 Rev8.12.17 FDB関連食材追加対応 by 山村智
'*              : 2009/05/22 Rev9.5.22 ITFｺｰﾄﾞ追加対応 by 片平
'*              : 2009/10/01 Rev 9.10.1 相場品の場合に企業反映日付がNULL登録されるバグ修正 by M.Iiduka
'*              : 2009/10/20 Rev 9.10.20 商品情報管理区分 by Seike
'*              : 2010/03/31 Rev 10.3.31 企業単位→全企業単位に関連付けを行った場合に正しく登録されないバグ修正 by 山村
'*              : 2010/08/05 Rev 10.8.5 商品情報登録からの遷移情報を追加　by 神田
'*              : 2010/08/09 Rev 10.8.9 取扱商品ﾏｽﾀからの遷移情報を追加　by 神田
'*              : 2011/01/17 Rev 11.1.17 企業食材CD必須解除/企業食材重複ﾁｪｯｸ追加/業者取扱開始日・業者取扱終了日追加 by 西野
'*              : 2011/07/09 Rev 11.7.09 相場品チェックでメッセージがが空白になるバグ修正 by 山村
'*              : 2011/08/05 Rev 11.8.5 本部単価のチェック処理を修正(固定金額以外で0が許可されていた) by M.Iiduka
'*              :                       「諸口」or「相場品で企業承認がされていない」の場合、更新時エラー
'*              :                       売価を""にした際のチェックメッセージの項目名まちがいを修正(10⇒売価)
'*              : Rev 12.3.19    相場品 かつ 項目変更なし かつ 修正日付 <= 企業反映日付 の場合のみ承認済みに更新するように修正　by 土井
'*              : Rev 13.3.5 前回店舗新売価のラベル修正 by 鈴木
'*              : Rev 13.5.10 未承認食材のオーダーブック登録対応 by 佐藤
'*							  半角カンマ登録不可機能追加 
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<title>業者食材マスタ</title>
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

<%

	call csFuncIsBlank
	call csFuncIsNumeric2
	call csFuncToHankaku
	call csFuncChkLength
	call csFuncChkSQL
	call csFuncChkZenkaku
	call csFuncIsNumeric
	call csFuncChkSyokuzaiCd

%>

//2013/05/10 add sato
//半角カンマチェック
function afChkComma(ptxtBox){


	var xValue = ptxtBox.value;
	
	if (xValue.indexOf(",") != -1) {
		alert("半角カンマは使用できません");
		ptxtBox.focus();
		return false;
	}

	return true;
}


//更新データチェック
function afChkKakunin()
{
	var apstrYear;
	var apstrMonth;
	var apstrDay;
	var apstrSysDate
	var apstrDate1;
	var apstrDate2;
	

	
	apstrSysDate = new Date()
//業者食材コード
	if (csFuncChkSyokuzaiCd(frmKakunin.hidGSyokuzaiCd,'業者食材コード')==false){return false};
//企業食材コード
	if (csFuncChkSyokuzaiCd(frmKakunin.txtKSyokuzaiCd,'企業食材コード',1)==false){return false};
//業者食材名称
	if (afChkStrBlk(frmKakunin.txtGSyokuzaiNm,'業者食材名称',50)==false){return false};
//業者食材カナ名称
	if (afChkStrBlk(frmKakunin.txtGSyokuzaiNmk,'業者食材カナ名称',30,null,true,true)==false){return false};
//企業食材名称
	if (afChkStrBlk(frmKakunin.txtKSyokuzaiNm,'企業食材名称',50)==false){return false};
//企業食材カナ名称
	if (afChkStrBlk(frmKakunin.txtKSyokuzaiNmk,'企業食材カナ名称',30,null,true,true)==false){return false};
//規格
	if (afChkStrBlk(frmKakunin.txtKikaku,'規格',20,false)==false){return false};
//規格カナ名称
	if (afChkStrBlk(frmKakunin.txtKikakuNmk,'規格カナ名称',20,false,true,true)==false){return false};
	
	//2013/05/10 add sato
	//半角カンマチェック
	if (afChkComma(frmKakunin.txtGSyokuzaiNm) == false) {return false};
	if (afChkComma(frmKakunin.txtGSyokuzaiNmk) == false) {return false};
	if (afChkComma(frmKakunin.txtKSyokuzaiNm) == false) {return false};
	if (afChkComma(frmKakunin.txtKSyokuzaiNmk) == false) {return false};
	if (afChkComma(frmKakunin.txtKikaku) == false) {return false};
	if (afChkComma(frmKakunin.txtKikakuNmk) == false) {return false};
	
//取扱開始日
	apstrYear  = document.frmKakunin.selToriFromYear.value;
	apstrMonth = document.frmKakunin.selToriFromMonth.value;
	apstrDay   = document.frmKakunin.selToriFromDay.value;
	if ((apstrYear != "") || (apstrMonth != "99") || (apstrDay != "99")){
	<% csChkDate "document.frmKakunin.selToriFromYear", _
			     "document.frmKakunin.selToriFromMonth", _
			     "document.frmKakunin.selToriFromDay" %>
	}
	if ((apstrYear=="")==true){
	document.frmKakunin.hidToriFrom.value = 
				'9999/' + apstrMonth + '/' + apstrDay;
	apstrDate1 = '9999' + apstrMonth + apstrDay;
	}else{
	document.frmKakunin.hidToriFrom.value = 
				apstrYear + '/' + apstrMonth + '/' + apstrDay;
	apstrDate1 = apstrYear + apstrMonth + apstrDay;}
//取扱終了日
	apstrYear  = document.frmKakunin.selToriToYear.value;
	apstrMonth = document.frmKakunin.selToriToMonth.value;
	apstrDay   = document.frmKakunin.selToriToDay.value;
	if ((apstrYear != "") || (apstrMonth != "99") || (apstrDay != "99")){
		<% csChkDate "document.frmKakunin.selToriToYear", _
			     "document.frmKakunin.selToriToMonth", _
			     "document.frmKakunin.selToriToDay" %>
	}
	if ((apstrYear=="")==true){
	document.frmKakunin.hidToriTo.value = 
				'9999/' + apstrMonth + '/' + apstrDay;
	apstrDate1 = '9999' + apstrMonth + apstrDay;
	}else{
	document.frmKakunin.hidToriTo.value = 
				apstrYear + '/' + apstrMonth + '/' + apstrDay;
	
	apstrDate2 = apstrYear + apstrMonth + apstrDay;}
//取扱日の関連チェック
	if (apstrDate1 > apstrDate2){
			alert("日付の設定に誤りがあります");
			document.frmKakunin.selToriToYear.focus();
			return false;
	}

//発注入数
	if (afChkNumber(frmKakunin.txtHacyuIri,'発注入数',6,3,10,true)==false){return false};
	if (document.frmKakunin.txtHacyuIri.value <= 0){
		alert("発注入数の設定に誤りがあります");
		document.frmKakunin.txtHacyuIri.focus();
		return false;
	}
//新二次店開始日
/*	apstrYear  = document.frmKakunin.selNew2FromYear.value;
	apstrMonth = document.frmKakunin.selNew2FromMonth.value;
	apstrDay   = document.frmKakunin.selNew2FromDay.value;
	if ((apstrYear != "9999") || (apstrMonth != "99") || (apstrDay != "99")){
		<% csChkDate "document.frmKakunin.selNew2FromYear", _
			     "document.frmKakunin.selNew2FromMonth", _
			     "document.frmKakunin.selNew2FromDay" %>
	}
	document.frmKakunin.hidNew2From.value = 
				apstrYear + '/' + apstrMonth + '/' + apstrDay;
*/
//新２次店発注時の関連チェック
/*	if (document.frmKakunin.selHacyuKbn.value == "1"){
		if (document.frmKakunin.sel2SiireCd.value == "0"){ 
			alert("仕入先コードが設定されていません");
			document.frmKakunin.sel2SiireCd.focus();
			return false;
		}
	//新２次店開始日の関連チェック
		if ((document.frmKakunin.hidNew2From.value == "9999/99/99") && (document.frmKakunin.selNew2SiireCd.value != "0")){
			alert("日付が設定されていません");
			document.frmKakunin.selNew2FromYear.focus();
			return false;
		}
	//新２次店仕入先の関連チェック
		if ((document.frmKakunin.selNew2SiireCd.value == "0") && (document.frmKakunin.hidNew2From.value != "9999/99/99")){
			alert("仕入先コードが設定されていません");
			document.frmKakunin.selNew2SiireCd.focus();
			return false;
		}
	}
*/

	
//業者情報のチェック ＞＞＞＞＞＞
//業者新単価開始日
	apstrYear  = document.frmKakunin.selGNTanFromYear.value;
	apstrMonth = document.frmKakunin.selGNTanFromMonth.value;
	apstrDay   = document.frmKakunin.selGNTanFromDay.value;
	if ((apstrYear != "") || (apstrMonth != "99") || (apstrDay != "99")){
		<% csChkDate "document.frmKakunin.selGNTanFromYear", _
			     "document.frmKakunin.selGNTanFromMonth", _
			     "document.frmKakunin.selGNTanFromDay" %>
	}
	if ((apstrYear=="")==true){
	document.frmKakunin.hidGNTanFrom.value = 
				'9999/' + apstrMonth + '/' + apstrDay;
	}else{
	document.frmKakunin.hidGNTanFrom.value = 
				apstrYear + '/' + apstrMonth + '/' + apstrDay;}
//業者本部売価
	if (afChkNumber(frmKakunin.txtGHOldUri,'業者本部売価',7,2,10,true)==false){return false};
//業務本部新売価
	if (afChkNumber(frmKakunin.txtGHNewUri,'業者本部新売価',7,2,10,true)==false){return false};
//業者店舗売価
	if (afChkNumber(frmKakunin.txtGTOldUri,'業者店舗売価',7,2,10,true)==false){return false};
//業務店舗新売価
	if (afChkNumber(frmKakunin.txtGTNewUri,'業務店舗新売価',7,2,10,true)==false){return false};

	if (frmKakunin.selSyokuti.value==1){
		if (frmKakunin.selSoubahin.value==0){}
		else{
			alert("諸口の場合は相場品区分は空白を選択してください");
			frmKakunin.selSoubahin.focus();
			return false
		}
	}
	//相場品：２は本部売価のみチェック
	if (frmKakunin.selSoubahin.value==0){
		//相場品：０で諸口：１だけチェック(中で)
		if (afChkSoubahin2(frmKakunin.txtGHOldUri,frmKakunin.hidrdGTenpoBaika,0)==false){return false};
		if (afChkSoubahin2(frmKakunin.txtGTOldUri,frmKakunin.hidrdGTenpoBaika,1)==false){return false};
		if (document.frmKakunin.hidGNTanFrom.value != "9999/99/99"){
			if (afChkSoubahin2(frmKakunin.txtGHNewUri,frmKakunin.hidrdGTenpoShinBaika,0)==false){return false};
			if (afChkSoubahin2(frmKakunin.txtGTNewUri,frmKakunin.hidrdGTenpoShinBaika,1)==false){return false};
		}
	}else{
		if (afChkSoubahin(frmKakunin.txtGHOldUri,frmKakunin.hidrdGTenpoBaika,0)==false){return false};
		if (document.frmKakunin.hidGNTanFrom.value != "9999/99/99"){
			if (afChkSoubahin(frmKakunin.txtGHNewUri,frmKakunin.hidrdGTenpoShinBaika,0)==false){return false};
		}
		if (afChkSoubahin(frmKakunin.txtGTOldUri,frmKakunin.hidrdGTenpoBaika,1)==false){return false};
		if (document.frmKakunin.hidGNTanFrom.value != "9999/99/99"){
			if (afChkSoubahin(frmKakunin.txtGTNewUri,frmKakunin.hidrdGTenpoShinBaika,1)==false){return false};
		}
	}
			
//業者新単価開始日の関連チェック
	if ((document.frmKakunin.hidGNTanFrom.value == "9999/99/99") && 
		((document.frmKakunin.txtGHNewUri.value != 0) || (document.frmKakunin.txtGTNewUri.value != 0))){
		alert("日付が設定されていません");
		document.frmKakunin.selGNTanFromYear.focus();
		return false;
	}

	// 配送パターン名称を設定
	frmKakunin.hidHaisoNM.value=frmKakunin.selHaiso[frmKakunin.selHaiso.selectedIndex].text;

	return true;
}

function afChkSoubahin(xCtl,xBaika,xFlg)
{
	//本部売価チェック
	if (xFlg==0){
		// 金額が設定されていないならば
		if (xCtl.value==0){
			alert("相場品は本部売価を設定してください")
			xCtl.focus();
			return false;
		}
	//店舗売価チェック
	}else{
		// 金額が設定されておらず、固定金額が指定されているならば
		if (xCtl.value==0 && xBaika.value==2){
			alert("相場品は店舗売価を設定してください")
			xCtl.focus();
			return false;
		}
	}
	return true;
}

function afChkSoubahin2(xCtl,xBaika,xFlg)
{
	//諸口は売価all=0
	if (frmKakunin.selSyokuti.value==1){
		if (xCtl.value!=0){
			alert("諸口は売価=0を設定してください")
			xCtl.focus();
			return false;
		}
	}
	else{
		//本部売価チェック
		if (xFlg==0){
			// 金額が設定されていないならば
			if (xCtl.value==0){
				alert("通常品は本部売価を設定してください")
				xCtl.focus();
				return false;
			}
		//店舗売価チェック
		}else{
			// 金額が設定されておらず、固定金額が指定されているならば
			if (xCtl.value==0 && xBaika.value==2){
				alert("通常品は店舗売価を設定してください")
				xCtl.focus();
				return false;
			}
		}
	}
	return true;
}
//新規登録＆複写登録データチェック
function afChkShinki()
{
	apstrChkSel = 0;
	if (afChkKakunin()==false){return false};
	return true;
}


//文字チェック
function afChkStrBlk(apCtlNm,agstrMsg,aglngKeta,apblnBlk,apblnNum,apblnZen)
{
	if (apblnNum==true){csFuncToHankaku(apCtlNm);};						//全角⇒半角
	csFuncChkSQL(apCtlNm);												//シングルクォーテーション削除
	if (apblnBlk==null || apblnBlk==true){
		if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false};}		//ブランクチェック
	if (csFuncChkLength(apCtlNm,aglngKeta)==false){return false};		//桁数チェック
	if (apblnZen==true){
		if (csFuncChkZenkaku(apCtlNm)==false){return false};			//全角チェック
	}
}

//数値チェック
function afChkNumber(apCtlNm,agstrMsg,aglngKeta,aglngKeta1,aglngKeta2,apblnBlk)
{
	if (apCtlNm.value.charAt(0)=="-") {
		alert("正の数値を入力してください");

		//ロックされていない場合のみセットフォーカス
		if(apCtlNm.disabled == false){
			apCtlNm.focus();
		}
		return false;
	}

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
	
}
//日付データ設定
function afSetDate()
{
//取扱開始日
	if ((document.frmKakunin.selToriFromYear.value=="")==true){
	document.frmKakunin.hidToriFrom.value = 
					'9999/'	+ document.frmKakunin.selToriFromMonth.value + '/' 
					+ document.frmKakunin.selToriFromDay.value;
	}else{
	document.frmKakunin.hidToriFrom.value = 
				document.frmKakunin.selToriFromYear.value + '/'
					+ document.frmKakunin.selToriFromMonth.value + '/' 
					+ document.frmKakunin.selToriFromDay.value;}
//取扱終了日
	if ((document.frmKakunin.selToriToYear.value=="")==true){
	document.frmKakunin.hidToriTo.value = 
				'9999/' + document.frmKakunin.selToriToMonth.value + '/' 
					+ document.frmKakunin.selToriToDay.value;
	}else{
	document.frmKakunin.hidToriTo.value = 
				document.frmKakunin.selToriToYear.value + '/' 
					+ document.frmKakunin.selToriToMonth.value + '/' 
					+ document.frmKakunin.selToriToDay.value;}
/*
//新二次店開始日
	document.frmKakunin.hidNew2From.value = 
				document.frmKakunin.selNew2FromYear.value + '/' 
					+ document.frmKakunin.selNew2FromMonth.value + '/' 
					+ document.frmKakunin.selNew2FromDay.value;
*/
//業者新単価開始日
	if ((document.frmKakunin.selGNTanFromYear.value=="")==true){
	document.frmKakunin.hidGNTanFrom.value = 
					'9999/' + document.frmKakunin.selGNTanFromMonth.value + '/' 
					+ document.frmKakunin.selGNTanFromDay.value;
	}else{	
	document.frmKakunin.hidGNTanFrom.value = 
				document.frmKakunin.selGNTanFromYear.value + '/' 
					+ document.frmKakunin.selGNTanFromMonth.value + '/' 
					+ document.frmKakunin.selGNTanFromDay.value;}
}

function asSetName(apFlg,apChk)
{
	if (apFlg==1){
		frmKakunin.hidKigyoNm.value=frmKakunin.hidKigyoCd[frmKakunin.hidKigyoCd.selectedIndex].text;}
	if (apChk==1){
		frmKakunin.hidDaibunruiNm.value=frmKakunin.selDaibunrui[frmKakunin.selDaibunrui.selectedIndex].text;
		frmKakunin.hidChubunruiNm.value=frmKakunin.selChubunrui[frmKakunin.selChubunrui.selectedIndex].text;}
}
//企業食材名称が未入力の際、業者食材名称を設定
function asDataMove1()
{
	if ((document.frmKakunin.txtKSyokuzaiNm.value == "") || (document.frmKakunin.txtKSyokuzaiNm.value == null))
		document.frmKakunin.txtKSyokuzaiNm.value = document.frmKakunin.txtGSyokuzaiNm.value	;
}
//企業食材カナ名称が未入力の際、業者食材カナ名称を設定
function asDataMove2()
{
	if ((document.frmKakunin.txtKSyokuzaiNmk.value == "") || (document.frmKakunin.txtKSyokuzaiNmk.value == null))
		document.frmKakunin.txtKSyokuzaiNmk.value = document.frmKakunin.txtGSyokuzaiNmk.value	;
}
//業者店舗売価が未入力の際、業者本部売価を設定
function asDataMove3()
{
	// "固定金額"が選択されている場合のみ
	if (document.frmKakunin.txtGTOldUri.value == 0 && divTenpoBaika.innerText == "店舗売価"){
		document.frmKakunin.txtGTOldUri.value = document.frmKakunin.txtGHOldUri.value;
	}
}
//業務店舗新売価が未入力の際、業務本部新売価を設定
function asDataMove4()
{
	// "固定金額"が選択されている場合のみ
	if (document.frmKakunin.txtGTNewUri.value == 0 && divTenpoShinBaika.innerText == "店舗新売価"){
		document.frmKakunin.txtGTNewUri.value = document.frmKakunin.txtGHNewUri.value;	
	}
}

// ラジオボタン選択によって表示内容を変化
function asChangeTenpoBaika(apVal, apMode)
{
	// UP率が選択されているならば
	if(apVal == 0){
		divTenpoBaika.innerText="店舗UP率(%)"
		document.frmKakunin.hidrdGTenpoBaika.value=0
	}
	else if(apVal == 1){
		divTenpoBaika.innerText="店舗UP金額"
		document.frmKakunin.hidrdGTenpoBaika.value=1
	}
	else {
		divTenpoBaika.innerText="店舗売価"
		document.frmKakunin.hidrdGTenpoBaika.value=2
	}

	// 新規登録もしくは複写登録画面の場合は金額計算処理を行わない
	if(apMode != 0){
		asCalcTenpoBaika(parseFloat(document.frmKakunin.txtGHOldUri.value),
				parseFloat(document.frmKakunin.txtGTOldUri.value), 0, apVal);
	}
}

// ラジオボタン選択によって表示内容を変化
function asChangeShinTenpoBaika(apVal, apMode)
{
	var	apStr=""

	// UP率が選択されているならば
	if(apVal == 0){
		divTenpoShinBaika.innerText="店舗新UP率(%)"
		document.frmKakunin.hidrdGTenpoShinBaika.value=0
	}
	else if(apVal == 1){
		divTenpoShinBaika.innerText="店舗新UP金額"
		document.frmKakunin.hidrdGTenpoShinBaika.value=1
	}
	else {
		divTenpoShinBaika.innerText="店舗新売価"
		document.frmKakunin.hidrdGTenpoShinBaika.value=2
	}

	// 新規登録もしくは複写登録画面の場合は金額計算処理を行わない
	if(apMode != 0){
		asCalcTenpoBaika(parseFloat(document.frmKakunin.txtGHNewUri.value),
				parseFloat(document.frmKakunin.txtGTNewUri.value), 1, apVal);
	}
}

// 売価変更イベントハンドラ
function asChangeBaika(apObject,apSel)
{
	var apKbn;

	// 本部売価
	if(apSel == 0){
		if(afChkNumber(apObject,'本部売価',7,2)){
			return false;
		}
		document.frmKakunin.txtGHOldUri.value = apObject.value;
		apKbn = document.frmKakunin.hidrdGTenpoBaika.value;
	}
	// 本部新売価
	else if(apSel == 1){
		if(afChkNumber(apObject,'本部新売価',7,2)){
			return false;
		}
		document.frmKakunin.txtGHNewUri.value = apObject.value;
		apKbn = document.frmKakunin.hidrdGTenpoShinBaika.value;
	}
	// 店舗売価
	else if(apSel == 2){
		if(afChkNumber(apObject,'店舗売価',7,2)){
			return false;
		}
		document.frmKakunin.txtGTOldUri.value = apObject.value;
		apKbn = document.frmKakunin.hidrdGTenpoBaika.value;
	}
	// 店舗新売価
	else{
		if(afChkNumber(apObject,'店舗新売価',7,2)){
			return false;
		}
		document.frmKakunin.txtGTNewUri.value = apObject.value;
		apKbn = document.frmKakunin.hidrdGTenpoShinBaika.value;
	}

	if(apSel == 0 || apSel == 2){
		asCalcTenpoBaika(parseFloat(document.frmKakunin.txtGHOldUri.value),
						parseFloat(document.frmKakunin.txtGTOldUri.value), apSel, apKbn);
	}
	else{
		asCalcTenpoBaika(parseFloat(document.frmKakunin.txtGHNewUri.value),
						parseFloat(document.frmKakunin.txtGTNewUri.value), apSel, apKbn);
	}
}

// 本部売価と単価適用区分から店舗売価を計算
function asCalcTenpoBaika(apHonbu,apTenpo,apSel,apKbn)
{
	var	apCalc;

	if(isNaN(apHonbu)){
		apHonbu = 0;
	}
	if(isNaN(apTenpo)){
		apTenpo = 0;
	}

	// 単価適用区分が"UP率"が選択されている場合
	if(apKbn == 0){
		apCalc = csRoundNumber( (apHonbu + (apHonbu * (apTenpo / 100))) * 1000, 1, 2 ) / 1000;
	}
	// "UP金額"が選択されている場合
	else if(apKbn == 1){
		apCalc = apHonbu + apTenpo;
	}
	// "固定金額"が選択されている場合
	else{
		apCalc = apTenpo;
	}

	if(apSel == 0 || apSel == 2){
		//calcGTTanka.innerHTML = "<FONT>" + apCalc + "</FONT>";
		calcGTTanka.innerHTML = apCalc ;
	}
	else{
		//calcGNewTTanka.innerHTML = "<FONT>" + apCalc + "</FONT>";
		calcGNewTTanka.innerHTML = apCalc ;
	}
}

//add-sta 2008/12/17 T.Yamamura
//FDB商品関連マスタ画面起動処理
var sub_Win
function apOpenFDBKanren(agstrGyosyaCd,agstrKigyoCd,agstrKSyokuzaiCd,agstrGSyokuzaiNm) {
	var url
	var option
	
	//ﾗｼﾞｵﾎﾞﾀﾝで企業毎選択時は企業を、全企業選択時は企業CD=0を引数として渡す
	if(frmKakunin.rdoKigyo[1].checked==true){agstrKigyoCd=0;}
	
	apSubWindowChk()
	
	url = '../../../Safetyfood/fm/fmf030/defaultkanren.asp?hidGyosyaCd='+ agstrGyosyaCd; 
	url = url + '&hidSelectKigyoCd=' + agstrKigyoCd + '&hidShokuzaiCd=' + agstrKSyokuzaiCd + '&hidTransFlg=1';
    url = url + '&hidShokuzaiNm=' + agstrGSyokuzaiNm
	option = 'width=1010,height=685,'
	option = option + 'toolbar=no,menubar=no,scrollbar=yes,'
	option = option + 'status=no,location=no,resizable=yes'

	sub_Win = window.open(url,'subWindowKanren',option)

}
//画面ｳｲﾝﾄﾞｳを閉じる
function apSubWindowChk()
{

	if (sub_Win==null){
		return true;	
	}
	
	if (sub_Win.closed){
		return true;
	}else{
		sub_Win.close();
	}

}

//食材削除処理
function apClearKanrenShokzai() {
    frmKakunin.txtShohinName.value = "";
    //Rev 9.5.21 初期値変更(0⇒1へ) by doi
    frmKakunin.rdoKigyo[1].checked = true;
}

//add-end 2008/12/17 T.Yamamura

//▼add-sta 2009/10/20 Seike▼
function apDisableKanrenShokzai(xint) {
	if (xint == 0) {
		frmKakunin.btnSiireSearch.disabled= false;
		frmKakunin.btnSiireDelete.disabled= false;
	}else if(frmKakunin.txtShohinName.value!=""){
		if(frmKakunin.btnSiireSearch.disabled == false ){
			if(confirm('関連食材の設定を破棄します。よろしいですか？')){
				frmKakunin.btnSiireSearch.disabled= true;
				frmKakunin.btnSiireDelete.disabled= true;
				frmKakunin.txtShohinName.value = "";
				frmKakunin.rdoKigyo[1].checked = true;
			}
			else{
			frmKakunin.Shohinkbn[1].checked = true;
			}
		}
	}else{
		frmKakunin.btnSiireSearch.disabled= true;
		frmKakunin.btnSiireDelete.disabled= true;
	}
}
//▲add-end 2009/10/20 Seike▲

//2013/05/10 add sato
//オーダブックマスタ（食材指定）画面をポップアップで表示
var sub_WinOrder
function apOpenOrderBookM(pKSyokuzaiCd,pKSyokuzaiNm,pKigyoCd) {
	var url
	var option
	
	apSubWindowChkOrder();

	//企業食材CDと食材名も引数で渡す
	url = '../gmfa20/default.asp?hidFromGMF210=true&hidKSyokuzaiCd=' + pKSyokuzaiCd + '&hidKSyokuzaiNm='+ pKSyokuzaiNm + '&hidKigyoCd='+ pKigyoCd; 
	
	option = 'width=1010,height=685,'
	option = option + 'toolbar=no,menubar=no,scrollbar=yes,'
	option = option + 'status=no,location=no,resizable=yes'

	sub_WinOrder = window.open(url,'subWindowOrder',option);

}
//画面ｳｲﾝﾄﾞｳを閉じる
function apSubWindowChkOrder()
{

	if (sub_WinOrder==null){
		return true;	
	}
	
	if (sub_WinOrder.closed){
		return true;
	}else{
		sub_WinOrder.close();
	}
	
	return true;
}
//-->
</script>

<%
	'ﾌｨｰﾙﾄﾞ用変数
	
	Dim agstrID				'食材ID
	Dim agstrGyosyaCd		'業者コード
	Dim agstrGSyokuzaiCd	'業者食材コード
	Dim agstrKigyoCd		'企業コード
	Dim agstrKigyoNm		'企業名称
	Dim agstrKSyokuzaiCd	'企業食材コード
	Dim agstrGSyokuzaiNm	'業者食材名称
	Dim agstrGSyokuzaiNmk	'業者食材カナ名称
	Dim agstrKSyokuzaiNm	'企業食材名称
	Dim agstrKSyokuzaiNmk	'企業食材カナ名称
	Dim agstrKikaku			'規格
	Dim agstrKikakuNmk		'規格カナ名称
	Dim agstrToriFrom		'取扱開始日
	Dim agstrToriTo			'取扱終了日
	
	Dim agstrGNTanFrom		'業者新単価開始日
	Dim agstrGHOldUri		'業者本部旧売価
	Dim agstrGHNewUri		'業務本部新売価
	Dim agstrGTOldUri		'業者店舗旧売価
	Dim agstrGTNewUri		'業務店舗新売価
	
	Dim agstrGZenNTanFrom	'業者前回新単価開始日
	Dim agstrGZenHOUrika	'業者前回本部旧売価
	Dim agstrGZenHNUrika	'業務前回本部新売価
	Dim agstrGZenTOUrika	'業者前回店舗旧売価
	Dim agstrGZenTNUrika	'業務前回店舗新売価
	
	Dim agstrNTanFrom		'新単価開始日
	Dim agstrHOldUri		'本部旧売価
	Dim agstrHNewUri		'本部新売価
	Dim agstrTOldUri		'店舗旧売価
	Dim agstrTNewUri		'店舗新売価
	
	Dim agstrGOldTankaKbn	'業者店舗旧単価適用区分
	Dim agstrGNewTankaKbn	'業者店舗新単価適用区分
	Dim agstrTOldTankaKbn	'店舗旧単価適用区分
	Dim	agstrTNewTankaKbn	'店舗新単価適用区分

	Dim agstrZenNTanFrom	'前回新単価開始日
	Dim agstrZenHOUrika		'前回本部旧売価
	Dim agstrZenHNUrika		'前回本部新売価
	Dim agstrZenTOUrika		'前回店舗旧売価
	Dim agstrZenTNUrika		'前回店舗新売価
	
	Dim agstrTanTani		'単価単位
	Dim agstrHacyuIri		'発注入数
	Dim agstrHacyuTani		'発注単位
	Dim agstrSZeiKbn		'消費税区分
	Dim agstrHacyuKbn		'発注区分
	Dim agstrButuKbn		'物流区分
	Dim agstrNew2From		'新二次店開始日
	Dim agstr2SiireCd		'二次仕入先コード
	Dim agstrNew2SiireCd	'新二次仕入先コード

'追加 2001/11/02 Revision 1.1.0 by 山村 ----s
	Dim agintSyokutiKbn		'諸口区分
	Dim agintSoubaKbn		'相場品区分
'追加 2001/11/02 Revision 1.1.0 by 山村 ----e
	
	Dim agstrHaisoData()	'配送パターンリスト
	Dim aglngHaisoCount		'配送パターン検索結果件数
	Dim agintHaisoResult	'配送パターン検索結果
	Dim agstrHaisoCd		'配送パターンCD
	Dim agstrHaisoNm		'配送パターン名称

	Dim agstrTourokuUser	'登録ユーザーＩＤ
	Dim agstrTourokuDate	'登録日付
	Dim agstrSyuuseiUser	'修正ユーザーＩＤ
	Dim agstrSyuuseiDate	'修正日付
	Dim agstrKigyouUser		'企業反映ユーザーＩＤ
	Dim agstrKigyouDate		'企業反映日付

	Dim agstrKigyoData()	'企業検索結果データ
	Dim aglntKigyoCnt		'企業検索データ総数
	Dim agstrTaniData()		'単位検索結果データ
	Dim aglntTaniCnt		'単位検索データ総数
	Dim agstrSiireData()	'仕入先検索結果データ
	Dim aglntSiireCnt		'仕入先検索データ総数
	Dim agintResultFlg		'検索結果フラグ
	Dim agintNowDate		'現在日付	
	Dim Idx	
	Dim aplngYear_First
	Dim aplngYear_Last
	dim apintRecCont
	
'2001/10/04 by yamamura 追加 -----s
	Dim aglngDaibunruiCd		'大分類CD
	Dim agstrDaibunruiData()	'大分類検索結果データ
	Dim aglntDaibunruiCnt		'大分類検索データ総数
	Dim agintDaibnuruiFlg		'大分類検索結果
	Dim aglngChubunruiCd		'中分類CD
	Dim agstrChubunruiData()	'中分類検索結果データ
	Dim aglntChubunruiCnt		'中分類検索データ総数
	Dim agintChubnuruiFlg		'中分類検索結果
'2001/10/04 by yamamura 追加 -----e
	Dim agstrGSM				'業者食材名称(諸口重複時使用)		2001/12/12 miyagi
	Dim agintPhase		'ﾌｪｰｽﾞ
	Dim agintFlg
	
	Dim agintInin			'業者委任ﾌﾗｸﾞ
	Dim agbolReSetFlg			' 企業マスタからの再設定有無判定フラグ

'add-sta 2008/12/18 T.Yamamura
	Dim agstrFDBKigyoCd		'FDB用企業コード
	Dim agstrFDBFLG		    'FDBフラグ
	Dim agstrFDBName		'FDB商品名称
	Dim agstrMakerCd		'ﾒｰｶｰｺｰﾄﾞ
	Dim agstrMakerPriCd		'ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ
	Dim agstrComItemCd		'共通商品ｺｰﾄﾞ
	Dim agintFDBKbn         'FDB使用区分
'add-end 2008/12/18 T.Yamamura

'add-sta 2009/05/22 Katahira
	Dim agstrITFCd		    'ITFフラグ
'add-end 2008/05/22 Katahira

'add-sta 2009/05/22 Seike
	Dim agstrShohinkbn
'add-end 2009/05/22 Seike

'---Rev 10.8.5-------s
	Dim apstrFDBGyoshaCd	'業者CD[M_FDB商品情報_商品基本他]
'---Rev 10.8.5-------e
    Dim agstrKToriFrom      '企業取扱開始日
    Dim agstrKToriTo        '企業取扱終了日

	'01/12/12 format()	miyagi
	agintNowDate = format(Date,"yyyy/mm/dd")
	'メイン
	
	call asMain
	
sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	Call csRoundNumber

	'ﾌｨｰﾙﾄﾞ設定
	agstrID				= Request("hidID")			'食材ID 
	agstrGyosyaCd		= Request("hidGyosyaCd")	'業者コード
	agstrGSyokuzaiCd	= Request("hidGSyokuzaiCd")	'業務食材コード
	agstrKigyoCd		= Request("hidKigyoCd")		'企業コード
	agstrKigyoNm		= Request("hidKigyoNm")		'企業略称
	agstrKSyokuzaiCd	= Request("txtKSyokuzaiCd")	'企業食材コード
	
'---Rev 10.8.5-------s	
	'===商品情報登録から遷移したかﾁｪｯｸ===
	If (Request("hidMakerNm") = "") And (Request("hidShohinNmCho") = "") Then
		agstrGSyokuzaiNm	= Request("txtGSyokuzaiNm")	'業者食材名称
		agstrKSyokuzaiNm	= Request("txtKSyokuzaiNm")	'企業食材名称	
	Else
		'商品情報登録遷移情報(ﾒｰｶｰ名 OR 商品名(長))が存在した場合
		agstrGSyokuzaiNm	= Request("hidMakerNm") & Request("hidShohinNmCho")
		agstrKSyokuzaiNm	= Request("hidMakerNm") & Request("hidShohinNmCho")
	End If
	
	'===商品情報登録から遷移したかﾁｪｯｸ===
	If Request("hidShohinNmKana") = "" Then
		agstrGSyokuzaiNmk	= Request("txtGSyokuzaiNmk")'業者食材カナ名称
		agstrKSyokuzaiNmk	= Request("txtKSyokuzaiNmk")'企業食材カナ名称
	Else
		'商品情報登録遷移情報(ﾒｰｶｰ正式商品名(ｶﾅ))が存在した場合
		agstrGSyokuzaiNmk	= Request("hidShohinNmKana")
		agstrKSyokuzaiNmk	= Request("hidShohinNmKana")
	End If
'---Rev 10.8.5-------e
	
	agstrKikaku			= Request("txtKikaku")		'規格
	agstrKikakuNmk		= Request("txtKikakuNmk")	'規格カナ名称
	agstrToriFrom		= Request("hidToriFrom")	'取扱開始日
	agstrToriTo			= Request("hidToriTo")		'取扱終了日
	agstrKToriFrom      = Request("hidKToriFrom")   '企業取扱開始日
    agstrKToriTo        = Request("hidKToriTo")     '企業取扱終了日
	agstrTanTani		= Request("selTanTani")		'単価単位
	if Request("txtHacyuIri") = "" then
		 agstrHacyuIri = "1.000"
	else
		agstrHacyuIri		= Formatnumber(Request("txtHacyuIri"),3,-1,0,0)	'発注入数
	end if
	agstrHacyuTani		= Request("selHacyuTani")	'発注単位
	agstrSZeiKbn		= Request("selSZeiKbn")		'消費税区分
	agstrHacyuKbn		= Request("selHacyuKbn")	'発注区分
	agstrButuKbn		= Request("selButuKbn")		'物流区分
	agstrNew2From		= Request("hidNew2From")	'新二次店開始日
	agstr2SiireCd		= Request("sel2SiireCd")	'二次仕入先コード
	agstrNew2SiireCd	= Request("selNew2SiireCd")	'新二次仕入先コード
	agstrGNTanFrom		= Request("hidGNTanFrom")	'業者新単価開始日
	agstrGHOldUri		= Formatnumber(cfSetZero(Request("txtGHOldUri")),2,-1,0,0)	'業者本部旧売価
	agstrGHNewUri		= Formatnumber(cfSetZero(Request("txtGHNewUri")),2,-1,0,0)	'業務本部新売価
	agstrGTOldUri		= Formatnumber(cfSetZero(Request("txtGTOldUri")),2,-1,0,0)	'業者店舗旧売価
	agstrGTNewUri		= Formatnumber(cfSetZero(Request("txtGTNewUri")),2,-1,0,0)   '業務店舗新売価	
	
	agstrNTanFrom		= Request("hidNTanFrom")
	agstrHOldUri		= Formatnumber(cfSetZero( Request("hidHOldUri")),2,-1,0,0) 
	agstrHNewUri		= Formatnumber(cfSetZero( Request("hidHNewUri")),2,-1,0,0)
	agstrTOldUri		= Formatnumber(cfSetZero( Request("hidTOldUri")),2,-1,0,0)
	agstrTNewUri		= Formatnumber(cfSetZero( Request("hidTNewUri")),2,-1,0,0)
	
	'業者店舗旧単価適用区分
	If IsNull(Request("rdGTenpoBaika")) Or Request("rdGTenpoBaika") = "" Then
		' デフォルトは固定金額
		agstrGOldTankaKbn = "2"
	Else
		agstrGOldTankaKbn   = Request("rdGTenpoBaika")
	End If
	'業者店舗新単価適用区分
	If IsNull(Request("rdGTenpoShinBaika")) Or Request("rdGTenpoShinBaika") = "" Then
		' デフォルトは固定金額
		agstrGNewTankaKbn = "2"
	Else
		agstrGNewTankaKbn   = Request("rdGTenpoShinBaika")
	End If
	'配送パターンCD
	agstrHaisoCd        = Request("selHaiso")
	'店舗旧単価適用区分
	agstrTOldTankaKbn   = Request("rdTTenpoBaika")
	'店舗新単価適用区分
	agstrTNewTankaKbn   = Request("rdTTenpoShinBaika")

	agstrGZenNTanFrom	= Request("hidGZenNTanFrom")
	agstrGZenHOUrika	= Formatnumber(cfSetZero( Request("hidGZenHOUrika")),2,-1,0,0)
	agstrGZenHNUrika	= Formatnumber(cfSetZero( Request("hidGZenHNUrika")),2,-1,0,0)
	agstrGZenTOUrika	= Formatnumber(cfSetZero( Request("hidGZenTOUrika")),2,-1,0,0)
	agstrGZenTNUrika	= Formatnumber(cfSetZero( Request("hidGZenTNUrika")),2,-1,0,0)

	agstrZenNTanFrom	= Request("hidZenNTanFrom")
	agstrZenHOUrika		= Formatnumber(cfSetZero( Request("hidZenHOUrika")),2,-1,0,0)
	agstrZenHNUrika		= Formatnumber(cfSetZero( Request("hidZenHNUrika")),2,-1,0,0)
	agstrZenTOUrika		= Formatnumber(cfSetZero( Request("hidZenTOUrika")),2,-1,0,0)
	agstrZenTNUrika		= Formatnumber(cfSetZero( Request("hidZenTNUrika")),2,-1,0,0)
	agstrKigyouDate		= Request("hidKigyoHanei")
'2001/10/04 by yamamura 追加 -----s
	aglngDaibunruiCd	= Request("selDaibunrui")	'大分類CD
	if aglngDaibunruiCd = "NOSELECT" then
		aglngDaibunruiCd = 0
	end if
	aglngChubunruiCd	= Request("selChubunrui")	'中分類CD
	if aglngChubunruiCd = "NOSELECT" then
		aglngChubunruiCd = 0
	end if
'2001/10/04 by yamamura 追加 -----e

'追加 2001/11/02 Revision 1.1.0 by 山村 ----s
	agintSyokutiKbn	= Request("selSyokuti")		'諸口区分
	agintSoubaKbn	= Request("selSoubahin")	'相場品区分
'追加 2001/11/02 Revision 1.1.0 by 山村 ----e

'add-sta 2008/12/18 T.Yamamura
    agstrFDBFLG     = Request("hidFDBFLG")
    
'--Rev 10.8.5-------s

	'商品情報登録遷移ﾁｪｯｸ
	If Request("hidShohinNmCho") <> "" Then
		'商品情報登録遷移時
		agstrFDBName	= Request("hidShohinNmCho")
	    agstrFDBKigyoCd = "0"
	Else
		agstrFDBName    = Request("hidShohinName")		'関連食材
		agstrFDBKigyoCd = Request("hidFDBKigyoCd")
    End If
'--Rev 10.8.5-------e
    
	agstrMakerCd    = Request("hidMakerCd")
	agstrMakerPriCd = Request("hidMakerPCd")
	agstrComItemCd  = Request("hidCoShohin")
'add-end 2008/12/18 T.Yamamura
        	
'add-sta 2009/05/22 Katahira
    agstrITFCd = Request("hidITFCode")
'add-end 2008/05/22 Katahira

'add-sta 2009/10/20 Seike

'--Rev 10.8.5-------s
	
	'商品情報登録遷移ﾁｪｯｸ
	If Request("hidPhase") = 10 Then
		'商品情報登録遷移時
		agstrShohinkbn = "0"						
	Else
		agstrShohinkbn = Request("hidShohinkbn")	'商品情報管理区分
    End If
'--Rev 10.8.5-------e
    
    if Trim(agstrShohinkbn)="" then
		agstrShohinkbn="0"
	end if
'add-end 2009/10/20 Seike

	agintInin	    = Request("hidInin")      '業者委任ﾌﾗｸﾞ
	agstrKigyouDate = Request("hidKigyouDate")'企業反映日付

	'フェイズ設定
	agintPhase = Request("hidPhase")
	
	' 企業マスタからの再設定有無フラグに初期値(再設定無し)を設定
	agbolReSetFlg = false
	if afGetFDBKbn() = false then exit sub
	
	select Case agintPhase
	Case 0
	'明細表示
		call asGetMeisai
	Case 1
	'更新キャンセル時表示
		call asMeisaiHTML
	Case 2,10
	'新規登録 OR 商品情報/取扱商品ﾏｽﾀ遷移時
		If (agintPhase = 10) And (Request("hidGSyokuzaiCd") <> "") Then
		'取扱商品ﾏｽﾀ遷移時はﾃﾞｰﾀ取得
			If afGetData_ToriShohin() = False Then Exit Sub
		End If
		agintInin="1"
		call asShinkiHTML
	Case 3
	'登録キャンセル時時表示
		call asShinkiHTML	
	Case 4
	'複写登録
		agintInin="1"
		call asShinkiHTML
	Case 7
	'データ削除終了
		call asDelHTML
	Case 8
	'データ登録終了
		call asTourokuHTML
	Case 9
	'データ更新終了
		call asKoushinHTML
	End select
End sub
%>

<%
function afGetFDBKbn()
'************************************************************************
'*  関数名　　: asGetMeisai() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/01/20 Rev8.12.17 FDB関連食材追加対応 by 大庭
'*			  : 2010/08/05 Rev10.8.5 ｴﾗｰ時ﾛｸﾞを追加 by 神田
'************************************************************************
Dim xSql 
Dim xCnt 
Dim xTemp()
	afGetFDBKbn = false

	xSql = "select FDB使用区分 FROM M_仕入先"
	xSql = xSql & " where 仕入先CD=" & session("wk_ComCd")
	
	select case cfMkArraySearchData(xSql,xCnt,xTemp,true)
	case SQL_SUCCESS
		agintFDBKbn = xTemp(0,0)
	case SQL_DATA_NONE
		Call asDisplayMsg(3)
		exit function
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "afGetFDBKbn(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmf210")
		Call asDisplayMsg(99)
		exit function
	end select

	afGetFDBKbn=true
end function 
%>
<%
sub asGetMeisai()
'************************************************************************
'*  関数名　　: asGetMeisai() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　	 : 2001/03/16 Ver 001 版数を001とする  　　　by 白石
'*  更新履歴　	 : 2009/01/05 Rev8.12.17 FDB関連食材追加対応 by 北原
'*               : 2009/05/22 Rev9.5.22 ITFｺｰﾄﾞ追加対応 by 片平
'*				 : 2010/08/05 Rev10.8.5 ｴﾗｰ時ﾛｸﾞを追加 by 神田
'*				 : 2011/01/17 Rev 11.1.17 業者取扱開始日・業者取扱終了日追加対応 by 西野
'************************************************************************
	
	'データベース接続
	call cfConnectDatabase

	'SQL文作成
	xStr = " SELECT 食材ID, M_業者企業食材.業者CD, M_業者企業食材.業者食材CD, M_業者企業食材.企業CD, 企業略称, 企業食材CD "
	xStr = xStr & " , 業者食材名称, 業者食材ｶﾅ名称, 企業食材名称, 企業食材ｶﾅ名称, 規格, 規格ｶﾅ名称 "
	xStr = xStr & " , 取扱開始日, 取扱終了日, 業者新単価開始日, 業者本部旧売価, 業者本部新売価 "
	xStr = xStr & " , 業者店舗旧売価, 業者店舗新売価, 業者前回新単価開始日, 業者前回本部旧売価 "
	xStr = xStr & " , 業者前回本部新売価, 業者前回店舗旧売価, 業者前回店舗新売価, 新単価開始日 "
	xStr = xStr & " , 本部旧売価, 本部新売価, 店舗旧売価, 店舗新売価, 前回新単価開始日, 前回本部旧売価 "
	xStr = xStr & " , 前回本部新売価, 前回店舗旧売価, 前回店舗新売価, 業者単価単位, 業者発注入数, 業者発注単位 "
	xStr = xStr & " , M_業者企業食材.業者消費税区分, 業者発注区分, 業者物流区分, 業者新二次店開始日 "
	xStr = xStr & " , 業者二次店仕入先CD, 業者新二次店仕入先CD, 大分類CD, 中分類CD, 登録ﾕｰｻﾞID "
	xStr = xStr & " , 登録日付, 修正ﾕｰｻﾞID, 修正日付, 企業反映ﾕｰｻﾞID, 企業反映日付, 諸口区分, 業者相場品区分 "
	xStr = xStr & " , 業者店舗旧単価適用区分, 業者店舗新単価適用区分, 配送パターンCD "
	xStr = xStr & " , 店舗旧単価適用区分, 店舗新単価適用区分 "
	xStr = xStr & " , ISNULL(ISNULL(M_FDB商品情報_商品基本他.商品名・長, FDB商品情報.商品名・長),'') AS FDB商品名称 "
	xStr = xStr & " , ISNULL(M_FDB商品関連.企業CD, 全企業FDB商品関連.企業CD) AS FDB企業CD "
	xStr = xStr & " , ISNULL(M_FDB商品関連.FDBFLG, 全企業FDB商品関連.FDBFLG) AS FDBFLG "
	xStr = xStr & " , ISNULL(ISNULL(M_FDB商品情報_商品基本他.メーカーコード, FDB商品情報.メーカーコード),'') AS メーカーコード "
	xStr = xStr & " , ISNULL(ISNULL(M_FDB商品情報_商品基本他.メーカープライベートコード, FDB商品情報.メーカープライベートコード),'') AS メーカープライベートコード "
	xStr = xStr & " , ISNULL(ISNULL(M_FDB商品情報_商品基本他.共通商品コード, FDB商品情報.共通商品コード),'') AS 共通商品コード "
'add-sta 2009/05/22 Katahira
	xStr = xStr & " , ISNULL(M_FDB商品関連.ITFコード, 全企業FDB商品関連.ITFコード) AS ITFコード "
'add-end 2008/05/22 Katahira
'add-sta 2009/10/20 Seike
	xStr = xStr & " , 商品情報管理区分 "
'add-end 2009/10/20 Seike
	xStr = xStr & " , 業者取扱開始日, 業者取扱終了日 "
	xStr = xStr & " FROM M_業者企業食材 "
	xStr = xStr & " LEFT JOIN M_企業 ON M_業者企業食材.企業CD=M_企業.企業CD "	
	xStr = xStr & " LEFT JOIN M_FDB商品関連 ON "
	xStr = xStr & " M_業者企業食材.業者食材CD=M_FDB商品関連.業者食材CD AND "
	xStr = xStr & " M_業者企業食材.業者CD=M_FDB商品関連.業者CD AND "	
	xStr = xStr & " M_業者企業食材.企業CD=M_FDB商品関連.企業CD "
	xStr = xStr & " LEFT JOIN M_FDB商品関連 全企業FDB商品関連 ON "
	xStr = xStr & " M_業者企業食材.業者食材CD=全企業FDB商品関連.業者食材CD AND "	
	xStr = xStr & " M_業者企業食材.業者CD=全企業FDB商品関連.業者CD AND "	
	xStr = xStr & " 全企業FDB商品関連.企業CD=0 "
	xStr = xStr & " LEFT JOIN M_FDB商品情報_商品基本他 ON "
	xStr = xStr & " M_FDB商品情報_商品基本他.業者CD= ( CASE WHEN M_FDB商品関連.FDBFLG=1 THEN 0 ELSE M_FDB商品関連.業者CD END ) AND "
	xStr = xStr & " M_FDB商品関連.メーカーコード=M_FDB商品情報_商品基本他.メーカーコード AND "
	xStr = xStr & " M_FDB商品関連.メーカープライベートコード=M_FDB商品情報_商品基本他.メーカープライベートコード AND "
	xStr = xStr & " M_FDB商品関連.共通商品コード=M_FDB商品情報_商品基本他.共通商品コード "
	xStr = xStr & " LEFT JOIN M_FDB商品情報_商品基本他 FDB商品情報 ON "
	xStr = xStr & " FDB商品情報.業者CD= ( CASE WHEN 全企業FDB商品関連.FDBFLG=1 THEN 0 ELSE 全企業FDB商品関連.業者CD END ) AND "
	xStr = xStr & " 全企業FDB商品関連.メーカーコード=FDB商品情報.メーカーコード AND "
	xStr = xStr & " 全企業FDB商品関連.メーカープライベートコード=FDB商品情報.メーカープライベートコード AND "
	xStr = xStr & " 全企業FDB商品関連.共通商品コード=FDB商品情報.共通商品コード "	
	xStr = xStr & " WHERE 食材ID =  " & agstrID	
	objRS.Open xStr,objConn
	If err <> 0 Then
		Call csOutputLogTxt(Err.Number, "asGetMeisai(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf210")
		Call asDisplayMsg(99)
		Exit Sub
	End If

	if objRS.EOF then
	'データがすでに削除されている時の処理
	%>
		<html>
		<head>
		<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
		<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
		<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
		</head>
	
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center>
					<font color="red"><strong>業者食材コード「<% = agstrGSyokuzaiCd %>」は、他のユーザにより<br>
					データが削除されています</strong></font></center></td></tr>
			</table>
		</body>
		</html>
	<%
		call cfCloseDatabase
	else
		agstrID				= objRS("食材ID")			'食材ID
		agstrGyosyaCd		= objRS("業者CD")			'業者コード
		agstrGSyokuzaiCd	= objRS("業者食材CD")		'業務食材コード
		agstrKigyoCd		= objRS("企業CD")			'企業コード
		agstrKigyoNm		= objRS("企業略称")			'企業略称
		agstrKSyokuzaiCd	= objRS("企業食材CD")		'企業食材コード
		agstrGSyokuzaiNm	= objRS("業者食材名称")		'業者食材名称
		agstrGSyokuzaiNmk	= objRS("業者食材ｶﾅ名称")	'業者食材カナ名称
		agstrKSyokuzaiNm	= objRS("企業食材名称")		'企業食材名称
		agstrKSyokuzaiNmk	= objRS("企業食材ｶﾅ名称")	'企業食材カナ名称
		agstrKikaku			= objRS("規格")				'規格
		agstrKikakuNmk		= objRS("規格ｶﾅ名称")		'規格カナ名称
		agstrToriFrom		= objRS("業者取扱開始日")	'業者取扱開始日
		agstrToriTo			= objRS("業者取扱終了日")	'業者取扱終了日
        agstrKToriFrom      = objRS("取扱開始日")       '企業取扱開始日
        agstrKToriTo        = objRS("取扱終了日")       '企業取扱終了日
	
		agstrGNTanFrom		= objRS("業者新単価開始日")	'業者新単価開始日
		agstrGHOldUri		= Formatnumber(cfSetZero(objRS("業者本部旧売価")),2,-1,0,0)	'業者本部旧売価
		agstrGHNewUri		= Formatnumber(cfSetZero(objRS("業者本部新売価")),2,-1,0,0)	'業務本部新売価
		agstrGTOldUri		= Formatnumber(cfSetZero(objRS("業者店舗旧売価")),2,-1,0,0)	'業者店舗旧売価
		agstrGTNewUri		= Formatnumber(cfSetZero(objRS("業者店舗新売価")),2,-1,0,0)	'業務店舗新売価
	
		agstrGZenNTanFrom	= objRS("業者前回新単価開始日")	'業者前回新単価開始日
		agstrGZenHOUrika	= objRS("業者前回本部旧売価")	'業者前回本部旧売価
		agstrGZenHNUrika	= objRS("業者前回本部新売価")	'業務前回本部新売価
		agstrGZenTOUrika	= objRS("業者前回店舗旧売価")	'業者前回店舗旧売価
		agstrGZenTNUrika	= objRS("業者前回店舗新売価")	'業務前回店舗新売価
	
		agstrNTanFrom		= objRS("新単価開始日")		'新単価開始日
		agstrHOldUri		= objRS("本部旧売価")		'本部旧売価
		agstrHNewUri		= objRS("本部新売価")		'本部新売価
		agstrTOldUri		= objRS("店舗旧売価")		'店舗旧売価
		agstrTNewUri		= objRS("店舗新売価")		'店舗新売価

		agstrGOldTankaKbn   = objRS("業者店舗旧単価適用区分")	'業者店舗旧単価適用区分
		agstrGNewTankaKbn   = objRS("業者店舗新単価適用区分")	'業者店舗新単価適用区分
		agstrTOldTankaKbn	= objRS("店舗旧単価適用区分")	'店舗旧単価適用区分
		agstrTNewTankaKbn	= objRS("店舗新単価適用区分")	'店舗新単価適用区分
		
		agstrZenNTanFrom	= objRS("前回新単価開始日")	'前回新単価開始日
		agstrZenHOUrika		= objRS("前回本部旧売価")	'前回本部旧売価
		agstrZenHNUrika		= objRS("前回本部新売価")	'前回本部新売価
		agstrZenTOUrika		= objRS("前回店舗旧売価")	'前回店舗旧売価
		agstrZenTNUrika		= objRS("前回店舗新売価")	'前回店舗新売価

'*********** Rev 1.1.3 START 業者＊＊対応 2002/03/14 By J.Yamaguchi ************
		'agstrTanTani		= objRS("単価単位")			'単価単位
		'agstrHacyuIri		= Formatnumber(cfSetZero(objRS("発注入数")),3,-1,0,0)			'発注入数
		'agstrHacyuTani		= objRS("発注単位")			'発注単位
		'agstrSZeiKbn		= objRS("消費税区分")		'消費税区分
		'agstrHacyuKbn		= objRS("発注区分")			'発注区分
		'agstrButuKbn		= objRS("物流区分")			'物流区分
		'agstrNew2From		= objRS("新二次店開始日")	'新二次店開始日
		'agstr2SiireCd		= objRS("二次店仕入先CD")	'二次仕入先コード
		'agstrNew2SiireCd	= objRS("新二次店仕入先CD")	'新二次仕入先コード
	
		agstrTanTani		= objRS("業者単価単位")			'単価単位
		agstrHacyuIri		= Formatnumber(cfSetZero(objRS("業者発注入数")),3,-1,0,0)			'発注入数
		agstrHacyuTani		= objRS("業者発注単位")			'発注単位
		agstrSZeiKbn		= objRS("業者消費税区分")		'消費税区分
		agstrHacyuKbn		= objRS("業者発注区分")			'発注区分
		agstrButuKbn		= objRS("業者物流区分")			'物流区分
		agstrNew2From		= objRS("業者新二次店開始日")	'新二次店開始日
		agstr2SiireCd		= objRS("業者二次店仕入先CD")	'二次仕入先コード
		agstrNew2SiireCd	= objRS("業者新二次店仕入先CD")	'新二次仕入先コード
'*********** Rev 1.1.3 END  ************

		agstrTourokuUser	= objRS("登録ﾕｰｻﾞID")		'登録ユーザーＩＤ
		agstrTourokuDate	= objRS("登録日付")			'登録日付
		agstrSyuuseiUser	= objRS("修正ﾕｰｻﾞID")		'修正ユーザーＩＤ
		agstrSyuuseiDate	= objRS("修正日付")			'修正日付
		agstrKigyouUser		= objRS("企業反映ﾕｰｻﾞID")	'企業反映ユーザーＩＤ
		agstrKigyouDate		= objRS("企業反映日付")		'企業反映日付

'2001/10/04 by yamamura 追加 -----s
		aglngDaibunruiCd	= objRS("大分類CD")			'大分類CD
		aglngChubunruiCd	= objRS("中分類CD")			'中分類CD
'2001/10/04 by yamamura 追加 -----e

'追加 2001/11/02 Revision 1.1.0 by 山村 ----s
		agintSyokutiKbn		= objRS("諸口区分")			'諸口区分
		agintSoubaKbn		= objRS("業者相場品区分")		'業者相場品区分	01/12/12	miyagi
'追加 2001/11/02 Revision 1.1.0 by 山村 ----e

		agstrHaisoCd        = objRS("配送パターンCD")	' 配送パターンCD

'2009/01/05 Add by kita start		
		agstrFDBName        = objRS("FDB商品名称")
		agstrFDBFLG         = objRS("FDBFLG")
		agstrFDBKigyoCd     = objRS("FDB企業CD")
		agstrMakerCd        = objRS("メーカーコード")
		agstrMakerPriCd     = objRS("メーカープライベートコード")
		agstrComItemCd      = objRS("共通商品コード")
'2009/01/05 Add by kita End		

'add-sta 2009/05/22 Katahira
		agstrITFCd			= objRS("ITFコード")
'add-end 2008/05/22 Katahira
'add-sta 2009/10/20 Seike
		agstrShohinkbn			= objRS("商品情報管理区分")
'add-end 2009/10/20 Seike
		
		objRS.close
		
		'業者委任チェック
		xStr = "SELECT 業者委任ﾌﾗｸﾞ FROM M_企業仕入先 " & _
		       "WHERE 企業CD = " & agstrKigyoCd & " AND 仕入先CD = '" & agstrGyosyaCd & "'"
		objRS.Open xStr,objConn
		If err <> 0 Then
			Call csOutputLogTxt(Err.Number, "asGetMeisai(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf210")
			Call asDisplayMsg(99)
			Exit Sub
		End If
		
		if not(objRS.EOF) then
			agintInin = objRS("業者委任ﾌﾗｸﾞ")
		else
			agintInin = 0
		end if
		objRS.close
		
		xStr = "SELECT 企業食材名称,企業食材ｶﾅ名称,大分類CD,中分類CD FROM M_企業食材 " & _
		       "WHERE 企業CD = " & agstrKigyoCd & " AND 企業食材CD = '" & agstrKSyokuzaiCd & "'"
		objRS.Open xStr,objConn
		If err <> 0 Then		
			Call csOutputLogTxt(Err.Number, "asGetMeisai(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf210")
			Call asDisplayMsg(99)
			Exit Sub
		End If
		
		if not(objRS.EOF) then
		'企業食材マスタより再設定
			if cint(agintInin)=1 then
				if agstrTourokuDate<=agstrKigyouDate then
					agstrKSyokuzaiNm	= objRS("企業食材名称")		'企業食材名称
					agstrKSyokuzaiNmk	= objRS("企業食材ｶﾅ名称")	'企業食材カナ名称
					aglngDaibunruiCd	= objRS("大分類CD")			'大分類CD
					aglngChubunruiCd	= objRS("中分類CD")			'中分類CD
					agbolReSetFlg       = true						' 再設定あり
				end if
			else
				agstrKSyokuzaiNm	= objRS("企業食材名称")		'企業食材名称
				agstrKSyokuzaiNmk	= objRS("企業食材ｶﾅ名称")	'企業食材カナ名称
				aglngDaibunruiCd	= objRS("大分類CD")			'大分類CD
				aglngChubunruiCd	= objRS("中分類CD")			'中分類CD
				agbolReSetFlg       = true						' 再設定あり
			end if
		else
			agintInin = 1
		end if
		
		call cfCloseDatabase
	
		call asMeisaiHTML
	end if
	
end sub
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/16 Ver 001 版数を001とする        by 白石
'*            : 2005/07/22 Rev5.7.25 配送パターン追加対応 by 安倍
'*			  : 2011/01/17 Rev 11.1.17 企業食材CD必須解除/業者取扱開始日・業者取扱終了日追加対応 企業反映日付追加 by 西野
'************************************************************************
Dim apstrEnable
'Dim apstrKigyoNm
Dim apstrWork
Dim apstrHtml
Dim apstrTemp

	'HTML作成
	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if
'	ソースの頭に置いたため削除	HAYASHIDA
'	call asHTML_HEADDER
	if asGetData = false then
		exit sub
	end if 

'2001/10/04 by yamamura 追加 (大分類、中分類)-----s
	
	cgstrSecondValueNm	= "jChubunrui"	'子リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "jChubunruiNm"	'子リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "jChubunruiCnt"	'子リスト親毎カウント JAVA格納配列名
	
	call csChgSecondListValue

'++++++++++++++++++++++++++++++++++++++++
		'GLOBAL変数にセットする(子)
		call csMoveArray(agstrDaibunruiData,cgintFirst)
		call csMoveArray(agstrChubunruiData,cgintSecond)
		call csMakeSecondArray(agintChubnuruiFlg,aglntDaibunruiCnt,1,1,2,3)
'++++++++++++++++++++++++++++++++++++++++	

'2001/10/04 by yamamura 追加 (大分類、中分類)-----e

	' 配送パターンを企業に関連付けて親子リストにする
	Call asCreateHaisoList

%>
<%
	if (Request("oldSyokuzaiCd")="" and Request("submitFlg")="1") or  Request("submitFlg")="0" then	
		apstrHtml = "<input name='hidGSyokuzaiCd' maxlength='13' type='text' style='HEIGHT: 22px; WIDTH: 110px' value=" & agstrGSyokuzaiCd & ">" & _
					"<img src='../../common/images/necessary.gif' WIDTH='41' HEIGHT='17'></td>" %>
	<body OnLoad="frmKakunin.hidGSyokuzaiCd.focus();csChgSecondListValue(frmKakunin.selChubunrui,frmKakunin.selDaibunrui.selectedIndex,<%=clng(aglngChubunruiCd)%>,true,true,jChubunrui,jChubunruiNm,jChubunruiCnt);asChangeTenpoBaika(<%=agstrGOldTankaKbn%>,1);asChangeShinTenpoBaika(<%=agstrGNewTankaKbn%>,1);" 
		OnUnLoad="apSubWindowChk();apSubWindowChkOrder();">
<%	
	else
		if Request("submitFlg")="1" then
			agstrGSyokuzaiCd = Request("oldSyokuzaiCd")
		end if
		'apstrHtml = agstrGSyokuzaiCd & "<input type='hidden' name='hidGSyokuzaiCd' value='" & agstrGSyokuzaiCd & "' >" 
		apstrHtml = "<input name='hidGSyokuzaiCd' maxlength='13' type='text' style='HEIGHT: 22px; WIDTH: 110px' value=" & agstrGSyokuzaiCd & ">" & _
					"<img src='../../common/images/necessary.gif' WIDTH='41' HEIGHT='17'></td>" 
'' upd-sta 2005/08/17 by H.Abe
'		if agbolReSetFlg = false Then
		If Cint(agintPhase) <> 0 And CInt(agintPhase) <> 1 Then
'' upd-end 2005/08/17 by H.Abe %>
	<body OnLoad="frmKakunin.txtKSyokuzaiCd.focus();csChgSecondListValue(frmKakunin.selChubunrui,frmKakunin.selDaibunrui.selectedIndex,<%=clng(aglngChubunruiCd)%>,true,true,jChubunrui,jChubunruiNm,jChubunruiCnt);asChangeTenpoBaika(<%=agstrGOldTankaKbn%>,1);asChangeShinTenpoBaika(<%=agstrGNewTankaKbn%>,1);" 
		OnUnLoad="apSubWindowChk();apSubWindowChkOrder();"><%
		else	
			if cstr(agintInin) = "0" then%>
	<body OnLoad="frmKakunin.txtGSyokuzaiNm.focus();asChangeTenpoBaika(<%=agstrGOldTankaKbn%>,1);asChangeShinTenpoBaika(<%=agstrGNewTankaKbn%>,1);" 
		OnUnLoad="apSubWindowChk();apSubWindowChkOrder();"><%
			else%>
	<body OnLoad="frmKakunin.txtGSyokuzaiNm.focus();csChgSecondListValue(frmKakunin.selChubunrui,frmKakunin.selDaibunrui.selectedIndex,<%=clng(aglngChubunruiCd)%>,true,true,jChubunrui,jChubunruiNm,jChubunruiCnt);asChangeTenpoBaika(<%=agstrGOldTankaKbn%>,1);asChangeShinTenpoBaika(<%=agstrGNewTankaKbn%>,1);" 
		OnUnLoad="apSubWindowChk();apSubWindowChkOrder();"><%
			end if
		end if	%>	
	
<%
	end if	%>
	
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">			
			<form action="kakunin.asp" method="post" name="frmKakunin" target="_self" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
				<tr>
					<td>				
						<input type="button" value="更新" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;if (afChkKakunin()){frmKakunin.hidPhase.value=9;asSetName(0,<%=agintInin%>);frmKakunin.submit();}" id="button1" name="button1"></td>
					<td>
<%			if cstr(agintInin) = "0" then%>
						<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"
						 onclick="reset();
						 asChangeTenpoBaika(frmKakunin.hidrdGTenpoBaika.value,1);
						 asChangeShinTenpoBaika(frmKakunin.hidrdGTenpoShinBaika.value,1);"></td>
<%			else	%>
						<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"
						 onclick="reset();csChgSecondListValue(frmKakunin.selChubunrui,frmKakunin.selDaibunrui.selectedIndex,<%=clng(aglngChubunruiCd)%>,true,true,jChubunrui,jChubunruiNm,jChubunruiCnt);
						 asChangeTenpoBaika(frmKakunin.hidrdGTenpoBaika.value,1);
						 asChangeShinTenpoBaika(frmKakunin.hidrdGTenpoShinBaika.value,1);"></td>
<%			end if	%>
					<td>
						<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" onclick="afSetDate();frmKakunin.hidPhase.value=7;asSetName(0,<%=agintInin%>);frmKakunin.submit();" id="button2" name="button2" <%=apstrEnable%>></td>
					<%
						if Request("submitFlg")<>"1" then
					%>		<td align="center">
							<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="afSetDate();frmKakunin.action='meisai.asp';frmKakunin.hidPhase.value=4;frmKakunin.submit();" id="button2" name="btnCopyAdd"></td>
					<%
						end if
					%>
				</table>
				<table WIDTH="600px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
				bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<input type="hidden" name="hidGyosyaCd" value="<% = agstrGyosyaCd %>">
 				<tr>
					<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">業者食材コード</font></td>
					<td height="24px" colspan="3" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"><%=apstrHtml%>

						<input type="hidden" name="oldSyokuzaiCd" value="<% = Request("oldSyokuzaiCd") %>" >
						<input type="hidden" name="hidID" value="<% = agstrID %>" >
					</td>   
				</tr>
				<tr>
					<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">企業名称</font></td>
					<td height="24px" colspan="3" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
<%	'					agstrKigyoNm = "　"
	'					Idx = 0
	'					Do until Idx > ubound(agstrKigyoData,2)
	'						if clng(agstrKigyoData(0,Idx)) = clng(agstrKigyoCd) then
	'							agstrKigyoNm = agstrKigyoData(1,Idx)
	'						end if
	'						Idx = Idx + 1
	'					loop %>
						<%=agstrKigyoNm%>
						<input type="hidden" name="hidKigyoNm" value="<% = agstrKigyoNm %>" >
						<input type="hidden" name="hidKigyoCd" value="<% = agstrKigyoCd %>" >
						<input type="hidden" name="hidInin" value="<% = agintInin %>" >
						</td>
				</tr>
				<tr>
					<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">企業食材コード</font>
						<input type="hidden" name="hidKigyoHanei" value="<%=agstrKigyouDate%>"></td>
<%
	if agstrKigyouDate="" or isnull(agstrKigyouDate) then  %>
					<td height="24px" colspan="3" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="txtKSyokuzaiCd" maxlength="13" value="<% = agstrKSyokuzaiCd %>" style="HEIGHT: 22px; WIDTH: 110px">
					<!--<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">-->
					</td><%
	else%>
					<td height="24px" colspan="3" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="hidden" name="txtKSyokuzaiCd"  value="<% = agstrKSyokuzaiCd %>"><% = agstrKSyokuzaiCd %></td><%
	end if%>	  
				</tr>
				<tr>
					<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">業者食材名称</font></td>
					<td height="24px" colspan="3" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="txtGSyokuzaiNm" maxlength="50" value="<% = agstrGSyokuzaiNm %>" 
						style="text-align:left; HEIGHT: 22px; WIDTH: 320px">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td>   
				</tr>
				<tr>
					<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">業者食材カナ名称</font></td>
					<td height="24px" colspan="3" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="txtGSyokuzaiNmk" maxlength="30" value="<% = agstrGSyokuzaiNmk %>" 
						style="text-align:left; HEIGHT: 22px; WIDTH: 320px">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td>  
				</tr>
<%	call asKyotuHTML2(1) %>
				</table>
				<table border="1" width="600px"  cellspacing="1" align="center">
				<tr>
					<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>"></td>
					<td width="370px" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="24px" colspan="2">
						<font color="white">業者情報</font>
					</td>
					<td width="110px" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="24px" colspan="2">
						<font color="white">企業情報</font>
					</td>
				</tr>
				<tr>
					<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">新単価開始日</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
					<%'年Fromセット %>
					<%	if left(agstrGNTanFrom,4) = "9999" then
							apstrTemp = ""
						else
							apstrTemp = left(agstrGNTanFrom,4)
						end if%>
						<input type="text" name="selGNTanFromYear" maxlength="4" style="text-align: right;HEIGHT: 20px; WIDTH: 55px"
						onblur="if ((selGNTanFromYear.value!=''||selGNTanFromMonth.value!=99||selGNTanFromDay.value!=99)==true){HSbaika.innerHTML='<%="<img src=../../common/images/necessary.gif WIDTH=41 HEIGHT=17>"%>';TSbaika.innerHTML='<%="<img src=../../common/images/necessary.gif WIDTH=41 HEIGHT=17>"%>'}else{TSbaika.innerHTML='';HSbaika.innerHTML='';}"
						value="<%=apstrTemp%>">年
			
					<%'月Fromセット%>
						<select size="1" name="selGNTanFromMonth" style="HEIGHT: 20px; WIDTH: 40px"
						onchange="if ((selGNTanFromYear.value!=''||selGNTanFromMonth.value!=99||selGNTanFromDay.value!=99)==true){HSbaika.innerHTML='<%="<img src=../../common/images/necessary.gif WIDTH=41 HEIGHT=17>"%>';TSbaika.innerHTML='<%="<img src=../../common/images/necessary.gif WIDTH=41 HEIGHT=17>"%>'}else{TSbaika.innerHTML='';HSbaika.innerHTML='';}">
<%						if ( mid(agstrGNTanFrom,6,2) = "99") then	%> 
							<option value="99" selected>　</option>
<%						else	%>
							<option value="99">　</option>
<%						end if	%>					
<%						for Idx = 1 to  12
							if int(Idx) = cint(mid(agstrGNTanFrom,6,2)) then	%>
								<option value="<%=right("00" & Idx,2)%>" selected><%=Idx%></option>
<%							else	%>
								<option value="<%=right("00" & Idx,2)%>"><%=Idx%></option>
<%							end if			
						next	%>
						</select>月
			
					<%'日Fromセット%>
						<select size="1" name="selGNTanFromDay" style="HEIGHT: 20px; WIDTH: 40px"
						onchange="if ((selGNTanFromYear.value!=''||selGNTanFromMonth.value!=99||selGNTanFromDay.value!=99)==true){HSbaika.innerHTML='<%="<img src=../../common/images/necessary.gif WIDTH=41 HEIGHT=17>"%>';TSbaika.innerHTML='<%="<img src=../../common/images/necessary.gif WIDTH=41 HEIGHT=17>"%>'}else{TSbaika.innerHTML='';HSbaika.innerHTML='';}">
<%						if ( right(agstrGNTanFrom,2) = "99") then	%> 
							<option value="99" selected>　</option>
<%						else	%>
							<option value="99">　</option>
<%						end if	%>					
<%						for Idx = 1 to  31
							if cint(Idx) = cint(right(agstrGNTanFrom,2)) then	%>
								<option value="<%=right("00" & Idx,2)%>" selected><%=Idx%></option>
<%							else	%>
								<option value="<%=right("00" & Idx,2)%>"><%=Idx%></option>
<%							end if			
						next	%>
						</select>日
						<input type="hidden" name="hidGNTanFrom" value=<%=agstrGNTanFrom%>></td>   
					
<%					if  agstrNTanFrom = "9999/99/99" then %>
						<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">　
<%					else	%>　
						<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"><% = agstrNTanFrom %>
<%					end if	%>
						<input type="hidden" name="hidNTanFrom" value=<%=agstrNTanFrom%>>
					</td>				
				</tr>				
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">本部売価</font></td>
					<td  noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
						<nobr>
						<input name="txtGHOldUri" maxlength="10" value="<% = agstrGHOldUri %>"
							style="width: 100;height: 20px;text-align:right" onChange="asChangeBaika(this,0);">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
						</nobr></td>   
					<td width="90px" height="24px" align="right" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"><% = Formatnumber(cfSetZero(agstrHOldUri),2,-1,0,-1) %>
						<input type="hidden" name="hidHOldUri" value="<% = Formatnumber(cfSetZero(agstrHOldUri),2,-1,0,0) %>">
					</td>				
				</tr>				
				<tr>
					<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">本部新売価</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
						<nobr>
						<input name="txtGHNewUri" maxlength="10" value="<% = agstrGHNewUri %>"
							style="width: 100;height: 20px;text-align:right" onChange="asChangeBaika(this,1);">
						<%if agstrGNTanFrom <> "" and agstrGNTanFrom <> "9999/99/99" then%><a id="HSbaika"><img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></a><%else%><a id="HSbaika"></a><%end if%>   
						</nobr></td>   
					<td width="90px" height="24px" align="right" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"><% = Formatnumber(cfSetZero(agstrHNewUri),2,-1,0,-1) %>
						<input type="hidden" name="hidHNewUri" value="<% = Formatnumber(cfSetZero(agstrHNewUri),2,-1,0,0) %>">
					</td>				
				</tr>				
				<tr>
					<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>" rowspan="2">
						<font color="white"><div id="divTenpoBaika"></font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<nobr>
						<input name="txtGTOldUri" maxlength="10" value="<% = agstrGTOldUri %>"
							style="width: 100;height: 20px;text-align:right" onChange="asChangeBaika(this,2);">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
						</nobr>
					</td>
					<td noWrap width="90px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<div id="calcGTTanka"></div>
					</td>
					<td width="90px" height="24px" align="right" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" rowspan="2">
						<%=Formatnumber(cfSetZero(agstrTOldUri),2,-1,0,-1)%><BR>
					<%	If agstrTOldTankaKbn = "0" Then %>
						(UP率(%))
					<%	ElseIf agstrTOldTankaKbn = "1" Then %>
						(UP金額)
					<%	Else %>
						(固定金額)
					<%	End If %>
						<input type="hidden" name="hidTOldUri" value="<%= Formatnumber(cfSetZero(agstrTOldUri),2,-1,0,0)%>">
						<input type="hidden" name="rdTTenpoBaika" value="<%=agstrTOldTankaKbn%>">
					</td>
				</tr>
				<tr>
					<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
						<input type="radio" value="0" name="rdGTenpoBaika"
						<%	If agstrGOldTankaKbn = "0" Then %>
								checked
						<% End If %> onclick="asChangeTenpoBaika(0,1);">UP率(%)</input>
						<input type="radio" value="1" name="rdGTenpoBaika"
						<%	If agstrGOldTankaKbn = "1" Then %>
								checked
						<%	End If %> onclick="asChangeTenpoBaika(1,1);">UP金額</input>
						<input type="radio" value="2" name="rdGTenpoBaika"
						<%	If agstrGOldTankaKbn <> "0" And agstrGOldTankaKbn <> "1" Then %>
								checked
						<%	End If %> onclick="asChangeTenpoBaika(2,1);">固定金額</input>
						<input type="hidden" name="hidrdGTenpoBaika" value="<%= agstrGOldTankaKbn %>">
					</td>  
				</tr>				
				<tr>
					<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>" rowspan="2">
						<font color="white"><div id="divTenpoShinBaika"></font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<nobr>
						<input name="txtGTNewUri" maxlength="10" value="<% = agstrGTNewUri %>"
							style="width: 100;height: 20px;text-align:right" onChange="asChangeBaika(this,3);">
						<%if agstrNTanFrom <> "" and agstrNTanFrom <> "9999/99/99" then%><a id="TSbaika"><img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></a><%else%><a id="TSbaika"></a><%end if%>
						</nobr>
					</td>  
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<div id="calcGNewTTanka"></div>
					</td>
					<td width="90px" height="24px" align="right" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" rowspan="2">
						<%=Formatnumber(cfSetZero(agstrTNewUri),2,-1,0,-1)%><BR>
					<%	If agstrTNewTankaKbn = "0" Then %>
						(UP率(%))
					<%	ElseIf agstrTNewTankaKbn = "1" Then %>
						(UP金額)
					<%	Else %>
						(固定金額)
					<%	End If %>
						<input type="hidden" name="hidTNewUri" value="<% = Formatnumber(cfSetZero(agstrTNewUri),2,-1,0,0) %>">
						<input type="hidden" name="rdTTenpoShinBaika" value="<%=agstrTNewTankaKbn%>">
					</td>
				</tr>
				<tr>
					<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
						<input type="radio" value="0" name="rdGTenpoShinBaika"
						<%	If agstrGNewTankaKbn = "0" Then %>
								checked
						<% End If %> onclick="asChangeShinTenpoBaika(0,1);">UP率(%)</input>
						<input type="radio" value="1" name="rdGTenpoShinBaika"
						<%	If agstrGNewTankaKbn = "1" Then %>
								checked
						<%	End If %> onclick="asChangeShinTenpoBaika(1,1);">UP金額</input>
						<input type="radio" value="2" name="rdGTenpoShinBaika"
						<%	If agstrGNewTankaKbn <> "0" And agstrGNewTankaKbn <> "1" Then %>
								checked
						<%	End If %> onclick="asChangeShinTenpoBaika(2,1);">固定金額</input>
						<input type="hidden" name="hidrdGTenpoShinBaika" value="<% = agstrGNewTankaKbn %>">
					</td>   
				</tr>				
				<tr>
					<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">前回新単価開始日</font></td>
<%					if  agstrGZenNTanFrom = "9999/99/99" then 
						apstrWork = "　"
					else	
						apstrWork = agstrGZenNTanFrom					
					end if	
%>
					<td height="24px" colspan="2" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"><% = apstrWork %>
						<input type="hidden" name="hidGZenNTanFrom" value="<% = agstrGZenNTanFrom %>">
					</td>				
<%					if  agstrZenNTanFrom = "9999/99/99" then 
						apstrWork = "　"
					else	
						apstrWork = agstrZenNTanFrom					
					end if	
%>
					<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"><% = apstrWork %>
						<input type="hidden" name="hidZenNTanFrom" value="<% = agstrZenNTanFrom %>">
					</td>
				</tr>				
				<tr>
					<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">前回本部売価</font></td>
					<td width="100px" height="24px" align="right" colspan="2" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"><% = Formatnumber(cfSetZero(agstrGZenHOUrika),2,-1,0,-1) %>
						<input type="hidden" name="hidGZenHOUrika" value="<% = Formatnumber(cfSetZero(agstrGZenHOUrika),2,-1,0,0) %>">
					</td>				
					<td width="90px" height="24px" align="right" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"><% = Formatnumber(cfSetZero(agstrZenHOUrika),2,-1,0,-1) %>
						<input type="hidden" name="hidZenHOUrika" value="<% = Formatnumber(cfSetZero(agstrZenHOUrika),2,-1,0,0) %>">
					</td>				
				</tr>				
				<tr>
					<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">前回本部新売価</font></td>
					<td width="100px" height="24px" align="right" colspan="2" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"><% = Formatnumber(cfSetZero(agstrGZenHNUrika),2,-1,0,-1) %>
						<input type="hidden" name="hidGZenHNUrika" value="<% = Formatnumber(cfSetZero(agstrGZenHNUrika),2,-1,0,0) %>">
					</td>				
					<td width="90px" height="24px" align="right" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"><% = Formatnumber(cfSetZero(agstrZenHNUrika),2,-1,0,-1) %>
						<input type="hidden" name="hidZenHNUrika" value="<% = Formatnumber(cfSetZero(agstrZenHNUrika),2,-1,0,0) %>">
					</td>				
				</tr>				
				<tr>
					<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">前回店舗売価</font></td>
					<td width="100px" height="24px" align="right" colspan="2" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"><% = Formatnumber(cfSetZero(agstrGZenTOUrika),2,-1,0,-1) %>
						<input type="hidden" name="hidGZenTOUrika" value="<% = Formatnumber(cfSetZero(agstrGZenTOUrika),2,-1,0,0) %>">
					</td>				
					<td width="90px" height="24px" align="right" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"><% = Formatnumber(cfSetZero(agstrZenTOUrika),2,-1,0,-1) %>
						<input type="hidden" name="hidZenTOUrika" value="<% = Formatnumber(cfSetZero(agstrZenTOUrika),2,-1,0,0) %>">
					</td>				
				</tr>				
				<tr>
					<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">前回店舗新売価</font></td>
					<td width="100px" height="24px" align="right" colspan="2" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"><% = Formatnumber(cfSetZero(agstrGZenTNUrika),2,-1,0,-1) %>
						<input type="hidden" name="hidGZenTNUrika" value="<% = Formatnumber(cfSetZero(agstrGZenTNUrika),2,-1,0,0) %>">
					</td>				
					<td width="90px" height="24px" align="right" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"><% = Formatnumber(cfSetZero(agstrZenTNUrika),2,-1,0,-1) %>
						<input type="hidden" name="hidZenTNUrika" value="<% = Formatnumber(cfSetZero(agstrZenTNUrika),2,-1,0,0) %>">
					</td>				
				</tr>				
				</table>
				<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
				<tr>
					<td>
						<input type="button" value="更新" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;if (afChkKakunin()){frmKakunin.hidPhase.value=9;asSetName(0,<%=agintInin%>);frmKakunin.submit();}" id="button1" name="button1"></td>
						<input type="hidden" name="submitFlg" value="<% = Request("submitFlg") %>">
						<input type="hidden" name="delChkFlg" value="<% = Request("delChkFlg") %>" >
					<td>
<%			if cstr(agintInin) = "0" then%>
						<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"
						 onclick="reset();
						 asChangeTenpoBaika(frmKakunin.hidrdGTenpoBaika.value,1);
						 asChangeShinTenpoBaika(frmKakunin.hidrdGTenpoShinBaika.value,1);"></td>
<%			else	%>
						<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"
						 onclick="reset();csChgSecondListValue(frmKakunin.selChubunrui,frmKakunin.selDaibunrui.selectedIndex,<%=clng(aglngChubunruiCd)%>,true,true,jChubunrui,jChubunruiNm,jChubunruiCnt);
						 asChangeTenpoBaika(frmKakunin.hidrdGTenpoBaika.value,1);
						 asChangeShinTenpoBaika(frmKakunin.hidrdGTenpoShinBaika.value,1);"></td>
<%			end if	%>
					<td>
						<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" onclick="afSetDate();frmKakunin.hidPhase.value=7;asSetName(0,<%=agintInin%>);frmKakunin.submit();" id="button2" name="button2" <%=apstrEnable%>></td>
<%
	if Request("submitFlg")<>"1" then
%>					<td align="center">
						<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="afSetDate();frmKakunin.action='meisai.asp';frmKakunin.hidPhase.value=4;frmKakunin.submit();" id="button2" name="btnCopyAdd"></td>
<%
	end if
%>
				<input type="hidden" name="hidKigyouDate" value="<%=agstrKigyouDate%>">
				</table>
			</form></td></tr>
		</table>
	</body>
	</html>

<%
end sub
%>

<%
Sub asShinkiHTML()
'************************************************************************
'*  関数名　　: Sub asShinkiHTML() 
'*  版数　　　: 001
'*  機能概要　: 新規・複写登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/16 Ver 001 版数を001とする  by 白石
'*			  : 2011/01/17 Rev 11.1.17 企業食材CD必須解除 by 西野
'************************************************************************
Dim apstrEnable
Dim apstrTemp
	
	'HTML作成
	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if
'	ソースの頭に置いたため削除	HAYASHIDA
'	call asHTML_HEADDER
	if asGetData = false then
		exit sub
	end if 	

'2001/10/04 by yamamura 追加 (大分類、中分類)-----s
	
	cgstrSecondValueNm	= "jDaibunrui"	'子リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "jDaibunruiNm"	'子リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "jDaibunruiCnt"	'子リスト親毎カウント JAVA格納配列名
	
	cgstrThirdValueNm = "jChubunrui"		'孫リストボックスVALUE JAVA格納配列名
	cgstrThirdTextNm = "jChubunruiNm"	'孫リストボックスTEXT JAVA格納配列名
	cgstrThirdCountNm = "jChubunruiCnt"	'孫リスト親毎カウント JAVA格納配列名
 
	
	call csChgSecondListValue
	call csChgThirdListValue

'++++++++++++++++++++++++++++++++++++++++
		'GLOBAL変数にセットする(子)
		call csMoveArray(agstrKigyoData,cgintFirst)
		call csMoveArray(agstrDaibunruiData,cgintSecond)
		call csMakeSecondArray(agintDaibnuruiFlg,aglntKigyoCnt,0,0,1,2)
'++++++++++++++++++++++++++++++++++++++++

'++++++++++++++++++++++++++++++++++++++++
		'GLOBAL変数にセットする(子)
		call csMoveArray(agstrChubunruiData,cgintThird)
		call csMakeThirdArray(agintChubnuruiFlg,aglntKigyoCnt,0,0,1,0,1,2,3)
'++++++++++++++++++++++++++++++++++++++++

'2001/10/04 by yamamura 追加 (大分類、中分類)-----e

	' 配送パターンを企業に関連付けて親子リストにする
	Call asCreateHaisoList

%>

	<body OnLoad="frmKakunin.hidGSyokuzaiCd.focus();
				  csChgSecondListValue(frmKakunin.selDaibunrui,frmKakunin.hidKigyoCd.selectedIndex,<%=clng(aglngDaibunruiCd)%>,false,true,jDaibunrui,jDaibunruiNm,jDaibunruiCnt);
				  csChgThirdListValue(frmKakunin.selChubunrui,frmKakunin.hidKigyoCd.selectedIndex,frmKakunin.selDaibunrui.selectedIndex,<%=clng(aglngChubunruiCd)%>,false,true,true,jChubunrui,jChubunruiNm,jChubunruiCnt);
				  csChgSecondListValue(frmKakunin.selHaiso,frmKakunin.hidKigyoCd.selectedIndex,null,false,false,valHaiso,txtHaiso,cntHaiso);
				  asChangeTenpoBaika(<%=agstrGOldTankaKbn%>,0); asChangeShinTenpoBaika(<%=agstrGNewTankaKbn%>,0);"
		OnUnLoad="apSubWindowChk();apSubWindowChkOrder();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">			
			<form action="kakunin.asp" method="post" name="frmKakunin" target="_self" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
				<tr align="center">
					<td>
						<input type="button" value="登録" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;
								 if (afChkShinki()){frmKakunin.hidPhase.value=8;asSetName(1,<%=agintInin%>);frmKakunin.submit();}" id="button1" name="button1"></td>
					<td>
						<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1" 
						 onclick="reset();
						 csChgSecondListValue(frmKakunin.selDaibunrui,frmKakunin.hidKigyoCd.selectedIndex,<%=clng(aglngDaibunruiCd)%>,false,true,jDaibunrui,jDaibunruiNm,jDaibunruiCnt);
						 csChgThirdListValue(frmKakunin.selChubunrui,frmKakunin.hidKigyoCd.selectedIndex,frmKakunin.selDaibunrui.selectedIndex,<%=clng(aglngChubunruiCd)%>,false,true,true,jChubunrui,jChubunruiNm,jChubunruiCnt);
						 asChangeTenpoBaika(frmKakunin.hidrdGTenpoBaika.value,0);
						 asChangeShinTenpoBaika(frmKakunin.hidrdGTenpoShinBaika.value,0);">
				    </td></tr></table>
				<table WIDTH="520px"  ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<input type="hidden" name="hidGyosyaCd" value="<% = agstrGyosyaCd %>">
 				<tr>
					<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">業者食材コード</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" COLSPAN="3">
						<input name="hidGSyokuzaiCd" maxlength="13" value="<% = agstrGSyokuzaiCd %>" style="HEIGHT: 22px; WIDTH: 110px">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td>   
				</tr>				
				<tr>
					<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">企業名称</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" COLSPAN="3">
						<input type="hidden" name="hidKigyoNm">
						<input type="hidden" name="hidInin" value="<% = agintInin %>" >
						<select size="1" name="hidKigyoCd" style="HEIGHT: 22px; WIDTH: 200px" 
						onchange="frmKakunin.hidKigyoNm.value=frmKakunin.hidKigyoCd[frmKakunin.hidKigyoCd.selectedIndex].text;
								  csChgSecondListValue(frmKakunin.selDaibunrui,this.selectedIndex,null,false,true,jDaibunrui,jDaibunruiNm,jDaibunruiCnt);
								  csChgThirdListValue(frmKakunin.selChubunrui,this.selectedIndex,frmKakunin.selDaibunrui.selectedIndex,null,false,true,true,jChubunrui,jChubunruiNm,jChubunruiCnt);
								  csChgSecondListValue(frmKakunin.selHaiso,this.selectedIndex,null,false,false,valHaiso,txtHaiso,cntHaiso);">
<%						call csMakeList(agstrKigyoData,0,1,clng(agstrKigyoCd),false,aglntKigyoCnt)%>
						</select></td>
				</tr>
				<tr>
					<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">企業食材コード</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" COLSPAN="3">
						<input name="txtKSyokuzaiCd" maxlength="13" value="<% = agstrKSyokuzaiCd %>" style="HEIGHT: 22px; WIDTH: 110px">
						<!--<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">-->
						<input type="hidden" name="hidKigyoHanei" value="<%=agstrKigyouDate%>">
						<font color="red">※企業側で設定する場合、入力不要</font></td>  
				</tr>
				<tr>
					<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">業者食材名称</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" COLSPAN="3">
						<input name="txtGSyokuzaiNm" maxlength="50" value="<% = agstrGSyokuzaiNm %>" 
						style="text-align:left; HEIGHT: 22px; WIDTH: 320px" onBlur="asDataMove1()">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td>   
				</tr>
				<tr>
					<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
						<font color="white">業者食材カナ名称</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" COLSPAN="3">
						<input name="txtGSyokuzaiNmk" maxlength="30" value="<% = agstrGSyokuzaiNmk %>" 
						style="text-align:left; HEIGHT: 22px; WIDTH: 320px" onBlur="asDataMove2()">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td>  
				</tr>
<%	call asKyotuHTML2(0) %>
				</table>
				<table WIDTH="520px"  ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="24px" COLSPAN="3">
						<font color="white">業者情報</font>
					</td>
				</tr>
				<tr>
					<td width="117px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">新単価開始日</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" COLSPAN="2">
					<%'年Fromセット
						if isnull(agstrGNTanFrom) = true or agstrGNTanFrom = "" then
							agstrGNTanFrom = "9999/99/99"
						end if
						if left(agstrGNTanFrom,4) = "9999" then
							apstrTemp = ""
						else
							apstrTemp = left(agstrGNTanFrom,4)
						end if%>
						<input type="text" name="selGNTanFromYear" maxlength="4" style="text-align: right;HEIGHT: 20px; WIDTH: 55px"
						onblur="if ((selGNTanFromYear.value!=''||selGNTanFromMonth.value!=99||selGNTanFromDay.value!=99)==true){HSbaika.innerHTML='<%="<img src=../../common/images/necessary.gif WIDTH=41 HEIGHT=17>"%>';TSbaika.innerHTML='<%="<img src=../../common/images/necessary.gif WIDTH=41 HEIGHT=17>"%>'}else{TSbaika.innerHTML='';HSbaika.innerHTML='';}"
						value="<%=apstrTemp%>">年
			
					<%'月Fromセット%>
						<select size="1" name="selGNTanFromMonth" style="HEIGHT: 20px; WIDTH: 40px"
						onchange="if ((selGNTanFromYear.value!=''||selGNTanFromMonth.value!=99||selGNTanFromDay.value!=99)==true){HSbaika.innerHTML='<%="<img src=../../common/images/necessary.gif WIDTH=41 HEIGHT=17>"%>';TSbaika.innerHTML='<%="<img src=../../common/images/necessary.gif WIDTH=41 HEIGHT=17>"%>'}else{TSbaika.innerHTML='';HSbaika.innerHTML='';}">
<%						if ( mid(agstrGNTanFrom,6,2) = "99") then	%> 
							<option value="99" selected>　</option>
<%						else	%>
							<option value="99">　</option>
<%						end if	%>					
<%						for Idx = 1 to  12
							if int(Idx) = cint(mid(agstrGNTanFrom,6,2)) then	%>
								<option value="<%=right("00" & Idx,2)%>" selected><%=Idx%></option>
<%							else	%>
								<option value="<%=right("00" & Idx,2)%>"><%=Idx%></option>
<%							end if			
						next	%>
						</select>月
			
					<%'日Fromセット%>
						<select size="1" name="selGNTanFromDay" style="HEIGHT: 20px; WIDTH: 40px"
						onchange="if ((selGNTanFromYear.value!=''||selGNTanFromMonth.value!=99||selGNTanFromDay.value!=99)==true){HSbaika.innerHTML='<%="<img src=../../common/images/necessary.gif WIDTH=41 HEIGHT=17>"%>';TSbaika.innerHTML='<%="<img src=../../common/images/necessary.gif WIDTH=41 HEIGHT=17>"%>'}else{TSbaika.innerHTML='';HSbaika.innerHTML='';}">
<%						if ( right(agstrGNTanFrom,2) = "99") then	%> 
							<option value="99" selected>　</option>
<%						else	%>
							<option value="99">　</option>
<%						end if	%>					
<%						for Idx = 1 to  31
							if cint(Idx) = cint(right(agstrGNTanFrom,2)) then	%>
								<option value="<%=right("00" & Idx,2)%>" selected><%=Idx%></option>
<%							else	%>
								<option value="<%=right("00" & Idx,2)%>"><%=Idx%></option>
<%							end if			
						next	%>
						</select>日
						<input type="hidden" name="hidGNTanFrom" value=<%= agstrGNTanFrom%>></td>   
				</tr>				
				<tr>
					<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">本部売価</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" COLSPAN="2">
						<input name="txtGHOldUri" maxlength="10" value="<% = agstrGHOldUri %>"
						 style="width: 100;height: 20px;text-align:right" onBlur="asDataMove3()">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td>   
				</tr>				
				<tr>
					<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">本部新売価</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" COLSPAN="2">
						<input name="txtGHNewUri" maxlength="10" value="<% = agstrGHNewUri %>" 
						 style="width: 100;height: 20px;text-align:right" onBlur="asDataMove4()">
						<%if agstrGNTanFrom <> "" and agstrGNTanFrom <> "9999/99/99" then%><a id="HSbaika"><img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></a><%else%><a id="HSbaika"></a><%end if%></td>   
				</tr>				
				<tr>
					<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white"><div id="divTenpoBaika"></font>
					</td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="txtGTOldUri" maxlength="10" value="<% = agstrGTOldUri %>" style="width: 100;height: 20px;text-align:right">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td>   
					<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="radio" value="0" name="rdGTenpoBaika"
						<%	If agstrGOldTankaKbn = "0" Then %>
								checked
						<% End If %> onclick="asChangeTenpoBaika(0,0);">UP率(%)</input>
						<input type="radio" value="1" name="rdGTenpoBaika"
						<%	If agstrGOldTankaKbn = "1" Then %>
								checked
						<%	End If %> onclick="asChangeTenpoBaika(1,0);">UP金額</input>
						<input type="radio" value="2" name="rdGTenpoBaika"
						<%	If agstrGOldTankaKbn <> "0" And agstrGOldTankaKbn <> "1" Then %>
								checked
						<%	End If %> onclick="asChangeTenpoBaika(2,0);">固定金額</input>
						<input type="hidden" name="hidrdGTenpoBaika" value="<%= agstrGOldTankaKbn %>">
						<input type="hidden" name="rdTTenpoBaika" value="<%= Request("rdTTenpoBaika") %>">
					</td>  
				</tr>				
				<tr>
					<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white"><div id="divTenpoShinBaika"></font>
					</td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="txtGTNewUri" maxlength="10" value="<% = agstrGTNewUri %>" style="width: 100;height: 20px;text-align:right">
						<%if agstrGNTanFrom <> "" and agstrGNTanFrom <> "9999/99/99" then%><a id="TSbaika"><img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></a><%else%><a id="TSbaika"></a><%end if%></td>   
					<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="radio" value="0" name="rdGTenpoShinBaika"
						<%	If agstrGNewTankaKbn = "0" Then %>
								checked
						<% End If %> onclick="asChangeShinTenpoBaika(0,0);">UP率(%)</input>
						<input type="radio" value="1" name="rdGTenpoShinBaika"
						<%	If agstrGNewTankaKbn = "1" Then %>
								checked
						<%	End If %> onclick="asChangeShinTenpoBaika(1,0);">UP金額</input>
						<input type="radio" value="2" name="rdGTenpoShinBaika"
						<%	If agstrGNewTankaKbn <> "0" And agstrGNewTankaKbn <> "1" Then %>
								checked
						<%	End If %> onclick="asChangeShinTenpoBaika(2,0);">固定金額</input>
						<input type="hidden" name="hidrdGTenpoShinBaika" value="<%= agstrGNewTankaKbn %>">
						<input type="hidden" name="rdTTenpoShinBaika" value="<%= Request("rdTTenpoShinBaika") %>">
					</td>   
				</tr>				
				</table>
				<input type="hidden" name="hidNTanFrom" value="9999/99/99">
				<input type="hidden" name="hidHOldUri" value="0.00">
				<input type="hidden" name="hidHNewUri" value="0.00">
				<input type="hidden" name="hidTOldUri" value="0.00">
				<input type="hidden" name="hidTNewUri" value="0.00">
				<input type="hidden" name="hidGZenNTanFrom" value="9999/99/99">
				<input type="hidden" name="hidZenNTanFrom" value="9999/99/99">
				<input type="hidden" name="hidGZenHOUrika" value="0.00">
				<input type="hidden" name="hidZenHOUrika" value="0.00">
				<input type="hidden" name="hidGZenHNUrika" value="0.00">
				<input type="hidden" name="hidZenHNUrika" value="0.00">
				<input type="hidden" name="hidGZenTOUrika" value="0.00">
				<input type="hidden" name="hidZenTOUrika" value="0.00">
				<input type="hidden" name="hidGZenTNUrika" value="0.00">
				<input type="hidden" name="hidZenTNUrika" value="0.00">

				<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
				<tr align="center">
					<td>
						<input type="button" value="登録" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;
								 if (afChkShinki()){frmKakunin.hidPhase.value=8;asSetName(1,<%=agintInin%>);frmKakunin.submit();}" id="button1" name="button1"></td>
					<td>
						<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1" 
						 onclick="reset();
						 csChgSecondListValue(frmKakunin.selDaibunrui,frmKakunin.hidKigyoCd.selectedIndex,<%=clng(aglngDaibunruiCd)%>,false,true,jDaibunrui,jDaibunruiNm,jDaibunruiCnt);
						 csChgThirdListValue(frmKakunin.selChubunrui,frmKakunin.hidKigyoCd.selectedIndex,frmKakunin.selDaibunrui.selectedIndex,<%=clng(aglngChubunruiCd)%>,false,true,true,jChubunrui,jChubunruiNm,jChubunruiCnt);
						 asChangeTenpoBaika(frmKakunin.hidrdGTenpoBaika.value,0);
						 asChangeShinTenpoBaika(frmKakunin.hidrdGTenpoShinBaika.value,0);">
				    </td></tr></table>
			</form></td></tr>
		</table>
	</body>
	</html>

<%
End sub
%>

<%
Sub asKoushinHTML()
'************************************************************************
'*  関数名　　: Sub asKoushinHTML() 
'*  版数　　　: 001
'*  機能概要　: データ更新時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/16 Ver 001 版数を001とする  by 白石
'*  更新履歴　: 2001/12/12 Ver 002 版数を002とする  by 宮城
'*            : 2005/07/25 Rev5.7.25 配送パターン追加対応 by 安倍
'*            : 2008/12/17 Rev8.12.17 FDB関連食材追加対応　山村智
'*            : 2009/05/22 Rev9.5.22 ITFｺｰﾄﾞ追加対応 by 片平
'*            : 2009/10/01 Rev 9.10.1 相場品の場合に企業反映日付がNULL登録されるバグ修正 by M.Iiduka
'*            : 2009/10/20 Rev 9.10.20 商品情報管理区分追加 by Seike
'*			  : 2010/08/05 Rev 10.8.5  商品情報登録からの遷移情報ﾁｪｯｸ追加　by 神田
'*			  : 2011/01/17 Rev 11.1.17 業者取扱開始日・業者取扱終了日追加対応 by 西野
'************************************************************************
dim xTemp
dim xNijitenCd
dim xShinNijitenCd
dim xSyokuti
dim xSyounin
dim xFlg

'on error resume next
	if afChkSyonin = false then 
		call asDisplayMsg(99)
		exit sub
	end if
	'データベース接続
	call cfConnectDatabase
	
	xSyokuti = 0
	
	'諸口の重複チェック＆相場品使用区分 2001/12/12 miyagi
	if agintSyokutiKbn = 1 then
		if asChkSyokuchi = false then
			xSyokuti = 1
		end if
	else
		if agintSoubaKbn = 2 then
			if asSoubahinShiyou = false then
				xSyokuti = 2
			end if
		end if
	end if
	
	xStr ="select 業者食材CD from M_業者企業食材" 
	xStr = xStr & " where 食材ID = " & Request("hidID")
'	xStr = xStr & " where 業者CD = " & agstrGyosyaCd
'	xStr = xStr & " AND 業者食材CD = '" & agstrGSyokuzaiCd
'	xStr = xStr & "' AND 企業CD = " & agstrKigyoCd
	objRS.Open xStr,objConn,3,3
	If err <> 0 Then
		Call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf210")
		Call asDisplayMsg(99)
		Exit Sub
	End If
	
%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>
<%	
	if objRS.EOF then
		'データがすでに削除されている時の処理
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center><font color="red"><strong>業者コード「<% = Request("hidGyosyaCd") %>」・業者食材コード「<% = Request("hidGSyokuzaiCd") %>」・<br>
					企業コード「<% = Request("hidKigyoCd") %>」は、他のユーザにより<br>
			データが削除されています</strong></font></center></td></tr>
			</table>
		</body>
		</html>
		<%
	else
		xFlg = 0
		if objRS("業者食材CD")<>"" or not isnull(objRS("業者食材CD")) then
			if objRS("業者食材CD") <> agstrGSyokuzaiCd then
				xFlg = 1
			end if
		end if
		if objRS("業者食材CD")="" or isnull(objRS("業者食材CD")) or xSyokuti <> 0 or xFlg = 1 then
	
			objRS.close
			xStr ="select 業者CD from M_業者企業食材" 
			xStr = xStr & " where 業者CD = " & agstrGyosyaCd
			xStr = xStr & " AND 業者食材CD = '" & agstrGSyokuzaiCd
			xStr = xStr & "' AND 企業CD = " & agstrKigyoCd
			objRS.Open xStr,objConn,3,3
			If err <> 0 Then
				Call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf210")
				Call asDisplayMsg(99)
				Exit Sub
			End If
			
			if objRS.EOF=false or xSyokuti <> 0 then
	
				select case xSyokuti 
				case 0%>
				<body>
					<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
					<tr align="center">
						<td NOWRAP align="center">
						<center><font color="red"><strong>業者コード「<% = Request("hidGyosyaCd") %>」・業者食材コード「<% = Request("hidGSyokuzaiCd") %>」・<br>
							企業コード「<% = Request("hidKigyoCd") %>」は登録済みです</strong></font><p>
				<%case 1%>
				<body>
					<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
					<tr align="center">
						<td NOWRAP align="center">
						<center><font color="red"><strong>業者食材名称「<% = agstrGSM%>」が既に諸口として登録済みです</strong></font><p>
				<%case 2%>
				<body>
					<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
					<tr align="center">
						<td NOWRAP align="center">
						<center><font color="red"><strong><% = agstrGSM%></strong></font><p>
				<%end select%>
						
					<form action="meisai.asp" method="post" target="_self" id=form2 name=form2>
						<input type="hidden" name="hidPhase" value="1">
						<input type="hidden" name="hidID" value="<% = agstrID %>" >
						<input type="hidden" name="hidGyosyaCd" value="<% = agstrGyosyaCd %>">   
						<input type="hidden" name="oldSyokuzaiCd" value="<% = Request("oldSyokuzaiCd") %>">
						<input type="hidden" name="hidGSyokuzaiCd" value="<%= agstrGSyokuzaiCd %>">
						<input type="hidden" name="hidKigyoCd" value="<%= agstrKigyoCd %>">
						<input type="hidden" name="hidKigyoNm" value="<% = Request("hidKigyoNm") %>" >
						<input type="hidden" name="txtKSyokuzaiCd" value="<% =agstrKSyokuzaiCd %>">
						<input type="hidden" name="txtGSyokuzaiNm" value="<% = agstrGSyokuzaiNm %>">
						<input type="hidden" name="txtGSyokuzaiNmk" value="<% = agstrGSyokuzaiNmk %>">
						<input type="hidden" name="txtKSyokuzaiNm" value="<% = agstrKSyokuzaiNm %>">
						<input type="hidden" name="txtKSyokuzaiNmk" value="<% = agstrKSyokuzaiNmk %>">
						<input type="hidden" name="txtKikaku" value="<% = agstrKikaku %>">
						<input type="hidden" name="txtKikakuNmk" value="<% = agstrKikakuNmk %>">
						<input type="hidden" name="hidToriFrom" value="<% = agstrToriFrom %>">
						<input type="hidden" name="hidToriTo" value="<% = agstrToriTo %>">
						<input type="hidden" name="selTanTani" value="<% = agstrTanTani %>">
						<input type="hidden" name="selHacyuTani" value="<% = agstrHacyuTani %>">
						<input type="hidden" name="txtHacyuIri" value="<% = agstrHacyuIri %>">
						<input type="hidden" name="selSZeiKbn" value="<% = agstrSZeiKbn %>">
						<input type="hidden" name="selHacyuKbn" value="<% = agstrHacyuKbn %>">
						<input type="hidden" name="selButuKbn" value="<% = agstrButuKbn %>">
						<input type="hidden" name="hidNew2From" value="<% = agstrNew2From %>">
						<input type="hidden" name="sel2SiireCd" value="<% = agstr2SiireCd %>">
						<input type="hidden" name="selNew2SiireCd" value="<% = agstrNew2SiireCd %>">
						<input type="hidden" name="hidGNTanFrom" value="<% = agstrGNTanFrom %>">   
						<input type="hidden" name="hidNTanFrom" value="<% = agstrNTanFrom %>">
						<input type="hidden" name="txtGHOldUri" value="<% = agstrGHOldUri %>">
						<input type="hidden" name="hidHOldUri" value="<% = agstrHOldUri %>">
						<input type="hidden" name="txtGHNewUri" value="<% = agstrGHNewUri %>">
						<input type="hidden" name="hidHNewUri" value="<% = agstrHNewUri %>">
						<input type="hidden" name="txtGTOldUri" value="<% = agstrGTOldUri %>">
						<input type="hidden" name="hidTOldUri" value="<% = agstrTOldUri %>">
						<input type="hidden" name="txtGTNewUri" value="<% = agstrGTNewUri %>">
						<input type="hidden" name="hidTNewUri" value="<% = agstrTNewUri %>">
						<input type="hidden" name="rdGTenpoBaika" value="<% = agstrGOldTankaKbn %>">
						<input type="hidden" name="rdGTenpoShinBaika" value="<% = agstrGNewTankaKbn %>">
						<input type="hidden" name="hidrdGTenpoBaika" value="<% = agstrGOldTankaKbn %>">
						<input type="hidden" name="hidrdGTenpoShinBaika" value="<% = agstrGNewTankaKbn %>">
						<input type="hidden" name="rdTTenpoBaika" value="<% = agstrTOldTankaKbn %>">
						<input type="hidden" name="rdTTenpoShinBaika" value="<% = agstrTNewTankaKbn %>">
						<input type="hidden" name="hidGZenNTanFrom" value="<% = agstrGZenNTanFrom %>">
						<input type="hidden" name="hidZenNTanFrom" value="<% = agstrZenNTanFrom %>">
						<input type="hidden" name="hidGZenHOUrika" value="<% = agstrGZenHOUrika %>">
						<input type="hidden" name="hidZenHOUrika" value="<% = agstrZenHOUrika %>">
						<input type="hidden" name="hidGZenHNUrika" value="<% = agstrGZenHNUrika %>">
						<input type="hidden" name="hidZenHNUrika" value="<% = agstrZenHNUrika %>">
						<input type="hidden" name="hidGZenTOUrika" value="<% = agstrGZenTOUrika %>">
						<input type="hidden" name="hidZenTOUrika" value="<% = agstrZenTOUrika %>">
						<input type="hidden" name="hidGZenTNUrika" value="<% = agstrGZenTNUrika %>">
						<input type="hidden" name="hidZenTNUrika" value="<% = agstrZenTNUrika %>">
						<input type="hidden" name="selDaibunrui" value="<% = aglngDaibunruiCd %>">
						<input type="hidden" name="selChubunrui" value="<% = aglngChubunruiCd %>">
						<input type="hidden" name="selSyokuti" value="<% = agintSyokutiKbn %>">
						<input type="hidden" name="selSoubahin" value="<% = agintSoubaKbn %>">
						<input type="hidden" name="submitFlg" value="<% = Request("submitFlg") %>">
						<input type="hidden" name="hidKigyoHanei" value="<%=agstrKigyouDate%>">
						<input type="hidden" name="hidInin" value="<% = Request("hidInin") %>">
<% 'add-sta 2008/12/17 T.Yamamura %>
						<input type="hidden" name="hidShohinName" value="<% = Request("hidShohinName") %>">
						<input type="hidden" name="hidMakerCd" value="<% = Request("hidMakerCd") %>">
						<input type="hidden" name="hidMakerPCd" value="<% = Request("hidMakerPCd") %>">
						<input type="hidden" name="hidCoShohin" value="<% = Request("hidCoShohin") %>">
						<input type="hidden" name="hidFDBFLG" value="<% = Request("hidFDBFLG") %>">
						<input type="hidden" name="hidFDBKigyoCd" value="<% = Request("hidFDBKigyoCd") %>">
						<input type="hidden" name="hidShohinFLG" value="<%=Cstr(Request("hidShohinFLG"))%>">
<% 'add-end 2008/12/17 T.Yamamura %>

<% 'add-sta 2009/05/22 Katahira %>
						<input type="hidden" name="hidITFCode" value="<% = Request("hidITFCode") %>">
<% 'add-end 2009/05/22 Katahira %>
<% 'add-sta 2009/10/20 Seike %>
						<input type="hidden" name="hidShohinkbn" value="<% = Request("hidShohinkbn") %>">
<% 'add-end 2009/10/20 Seike %>
						<input type="hidden" name="hidKToriFrom" value="<% = agstrKToriFrom %>">
						<input type="hidden" name="hidKToriTo" value="<% = agstrKToriTo %>">
						<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></form></center></td></tr>
					</table>
				</body>
				</html>
				<%
				'データベース接続解除
				call cfCloseDatabase
				exit sub
			end if
		end if

		'データ更新
		if agstr2SiireCd = "" then
			xNijitenCd = 0  			 	'二次仕入先コード
		else
			xNijitenCd = agstr2SiireCd	 	'二次仕入先コード
		end if
		if agstrNew2SiireCd = "" then
			xShinNijitenCd = 0 	 			'新二次仕入先コード
		else
			xShinNijitenCd = agstrNew2SiireCd	 '新二次仕入先コード
		end if

		objConn.BeginTrans
		
'add-sta 2008/12/17 T.Yamamura
    
	'FDB関連食材がブランクの時は関連削除処理
	if Request("FDBShokuzaik") = "" then
		if  trim(agstrFDBKigyoCd) <> "" then
			objRS.Close
			xStr ="select 業者CD from M_FDB商品関連" 
			xStr = xStr & " where 業者CD = " & agstrGyosyaCd
			xStr = xStr & " AND 業者食材CD = '" & agstrGSyokuzaiCd
			xStr = xStr & "' AND 企業CD = " & agstrFDBKigyoCd
			objRS.Open xStr,objConn
			If err <> 0 Then
				Call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf210")
				Call asDisplayMsg(99)
				objConn.RollbackTrans
				Exit Sub
			End If
				
			if objRS.EOF=false then
			    objRS.Close
			    xStr = "DELETE FROM M_FDB商品関連 "
			    xStr = 	xStr & " WHERE 業者CD = " & agstrGyosyaCd
				xStr = 	xStr & " AND 企業CD = " & agstrFDBKigyoCd
			    xStr = 	xStr & " AND 業者食材CD = '" & agstrGSyokuzaiCd & "'"
				'SQL実行 
				objConn.EXECUTE xStr,apintRecCont
				If err = 0 Then
					Call csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				Else
				'ﾒｯｾｰｼﾞ表示
				    call csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				    call asDisplayMsg(99)
					objConn.RollbackTrans
					exit sub
				end if
			end if
	    end if   
     'FDB関連食材が入力ありの時は関連紐付処理   
    else 
    
        if Request("rdoKigyo") = 1 then
            agstrFDBKigyoCd = 0
        else
            agstrFDBKigyoCd = agstrKigyoCd
        end if

'---Rev 10.8.5-------s
		'業者CDのｾｯﾄ
		If Cstr(Trim(Request("hidFDBFLG"))) = "1" Then
			apstrFDBGyoshaCd = 0
		Else
			apstrFDBGyoshaCd = agstrGyosyaCd
		End If
'---Rev 10.8.5-------e
            
	    xStr = "DELETE FROM M_FDB商品関連 "
	    xStr = 	xStr & " WHERE 業者CD = " & agstrGyosyaCd 
	    xStr = 	xStr & " AND 企業CD = " & agstrKigyoCd 
	    xStr = 	xStr & " AND 業者食材CD = '" & agstrGSyokuzaiCd & "'"
	    'SQL実行 
	    objConn.EXECUTE xStr,apintRecCont
	    If err = 0 Then
			Call csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	    Else
	    'ﾒｯｾｰｼﾞ表示
		    call csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		    call asDisplayMsg(99)
			objConn.RollbackTrans
			exit sub
	    end if

        objRS.Close
                
'upd-sta 2009/05/22 Katahira
'	    xStr = " INSERT INTO M_FDB商品関連 (業者CD, 業者食材CD, 企業CD, メーカーコード, メーカープライベートコード,"
'	    xStr = xStr & " 共通商品コード, FDBFLG, ﾕｰｻﾞID, 更新日付 "
'	    xStr = xStr & " ) VALUES ("
'	    xStr = xStr &  agstrGyosyaCd & ",'" & agstrGSyokuzaiCd & "'," & agstrFDBKigyoCd
'	    xStr = xStr & ",'" & Request("hidMakerCd") & "','" & Request("hidMakerPCd") & "','" & Request("hidCoShohin") & "'"
'	    xStr = xStr & ",'" & agstrFDBFLG & "','" & Session("LogonID") & "','" & cfSetDatetime & "')"
		xStr ="select 業者CD from M_FDB商品関連" 
		xStr = xStr & " where 業者CD = " & agstrGyosyaCd
		xStr = xStr & " AND 業者食材CD = '" & agstrGSyokuzaiCd
		xStr = xStr & "' AND 企業CD = " & agstrFDBKigyoCd
		objRS.Open xStr,objConn
		If err <> 0 Then
			Call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf210")
			Call asDisplayMsg(99)
			objConn.RollbackTrans
			Exit Sub
		End If
       
		if objRS.EOF=true then

'---Rev 10.8.5-------s
			objRS.Close
			
			'商品情報ｷｰ項目の存在ﾁｪｯｸ
			If (Request("hidMakerCd") <> "") And (Request("hidMakerPCd") <> "") And (Request("hidCoShohin") <> "") Then
				'商品がﾏｽﾀに登録されているかﾁｪｯｸ
				xStr = ""
				xStr = xStr & " SELECT 業者CD"
				xStr = xStr & " FROM M_FDB商品情報_商品基本他"
'''				xStr = xStr & " WHERE	業者CD = " & agstrGyosyaCd
				xStr = xStr & " WHERE 業者CD = " & apstrFDBGyoshaCd
				xStr = xStr & " AND   ﾒｰｶｰｺｰﾄﾞ = '" & Request("hidMakerCd") & "'"
				xStr = xStr & " AND   ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ = '" & Request("hidMakerPCd") & "'"
				xStr = xStr & " AND   共通商品ｺｰﾄﾞ = '" & Request("hidCoShohin") & "'"
				'SQL実行
				objRS.Open xStr,objConn
				If err<>0 Then
				'ﾒｯｾｰｼﾞ表示
				    Call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf210")
				    Call asDisplayMsg(99)
					objConn.RollbackTrans
					Exit Sub
				End If

				'ﾃﾞｰﾀが存在しない場合はﾛｸﾞを書いて、M_FDB商品関連には登録しない
				If objRS.EOF=True Then
					Call csInsLog(1,xStr,0,ERR.NUMBER,"商品情報が存在しないのでM_FDB商品関連には登録しません。ｷｰ項目:[業者CD]="& agstrGyosyaCd & "[ﾒｰｶｰｺｰﾄﾞ]="& Request("hidMakerCd") & "[ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ]="& Request("hidMakerPCd") & "[共通商品ｺｰﾄﾞ]="& Request("hidCoShohin"),FALSE)
				'ﾃﾞｰﾀが存在する場合は、M_FDB商品関連に登録
				Else
'---Rev 10.8.5-------e
				
				    xStr = " INSERT INTO M_FDB商品関連 ("
				    xStr = xStr & "業者CD, 業者食材CD, 企業CD, メーカーコード, メーカープライベートコード,"
				    xStr = xStr & " 共通商品コード, FDBFLG,"
				    xStr = xStr & " ITFコード,"	    
				    xStr = xStr & " ﾕｰｻﾞID, 更新日付 "
				    xStr = xStr & " ) VALUES ("
				    xStr = xStr &  agstrGyosyaCd & ",'" & agstrGSyokuzaiCd & "'," & agstrFDBKigyoCd & ",'" & Request("hidMakerCd") & "','" & Request("hidMakerPCd")
				    xStr = xStr & "','" & Request("hidCoShohin") & "'" & ",'" & agstrFDBFLG
				    if Isnull(agstrITFCd) or agstrITFCd = "" then
						xStr = xStr & "','0"
					else
						xStr = xStr & "','"  & agstrITFCd	    
				    end if
				    xStr = xStr & "','"  & Session("LogonID") & "','" & cfSetDatetime & "')"    
			'upd-end 2008/05/22 Katahira  
			  
				    'SQL実行 
					objConn.EXECUTE xStr,apintRecCont
					If err = 0 Then
						Call csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					Else
				    'ﾒｯｾｰｼﾞ表示
						call csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
						call asDisplayMsg(99)
						objConn.RollbackTrans
						exit sub
					end if
				End If
			End If
			
		end if
		objRS.Close
		
	end if
'add-end 2008/12/17 T.Yamamura
		xStr = " UPDATE M_業者企業食材 SET" & _
			   " 業者CD =" & agstrGyosyaCd & _
			   ",業者食材CD ='" & agstrGSyokuzaiCd & _
			   "',企業CD =" & agstrKigyoCd & _
			   ",企業食材CD ='" & agstrKSyokuzaiCd & _
			   "',業者食材名称 ='" & agstrGSyokuzaiNm & "'" & _
			   ",業者食材ｶﾅ名称 ='" & agstrGSyokuzaiNmk & "'" & _
			   ",企業食材名称 ='" & agstrKSyokuzaiNm & "'" & _
			   ",企業食材ｶﾅ名称 = '" & agstrKSyokuzaiNmk & "'" & _
			   ",規格 ='" & agstrKikaku & "'" & _
			   ",規格ｶﾅ名称 ='" & agstrKikakuNmk & "'" & _
			   ",大分類CD =" & aglngDaibunruiCd & _
			   ",中分類CD =" & aglngChubunruiCd & _
			   ",業者新単価開始日 ='" & right("0000" & agstrGNTanFrom,10) & "'" & _
			   ",業者本部旧売価 =" & agstrGHOldUri & _
			   ",業者本部新売価 =" & agstrGHNewUri & _
			   ",業者店舗旧売価 =" & agstrGTOldUri & _
			   ",業者店舗新売価 =" & agstrGTNewUri & _
			   ",業者単価単位 =" & agstrTanTani & _
			   ",業者発注入数 =" & agstrHacyuIri & _
			   ",業者発注単位 =" & agstrHacyuTani & _
			   ",業者消費税区分 =" & agstrSZeiKbn & _
			   ",業者発注区分 =" & agstrHacyuKbn & _
			   ",業者物流区分 =" & agstrButuKbn & _
			   ",諸口区分 =" & agintSyokutiKbn  

		xStr = xStr & ", 業者店舗旧単価適用区分 = " & agstrGOldTankaKbn
		xStr = xStr & ", 業者店舗新単価適用区分 = " & agstrGNewTankaKbn
		xStr = xStr & ", 配送パターンCD = " & Request("selHaiso")
		'▼add-sta	Rev9.10.20	▼
		xStr = xStr & ", 商品情報管理区分 = " & cint(agstrShohinkbn)
		'▲add-end	by seike	▲
		xStr = xStr & ",業者取扱開始日 ='" & right("0000" & agstrToriFrom,10) & "'" 
		xStr = xStr & ",業者取扱終了日 ='" & right("0000" & agstrToriTo,10) & "'"
		if cint(agintFlg) <> 2 then	'(承認済み＆入力業者相場品=2)or未承認or新規
			xStr = xStr & ",新単価開始日 ='" & agstrGNTanFrom & "'" & _
			   ",本部旧売価 =" & agstrGHOldUri & _
			   ",本部新売価 =" & agstrGHNewUri & _
			   ",店舗旧売価 =" & agstrGTOldUri & _
			   ",店舗新売価 =" & agstrGTNewUri & _
			   ", 店舗旧単価適用区分 = " & agstrGOldTankaKbn & _
			   ", 店舗新単価適用区分 = " & agstrGNewTankaKbn & _
			   ",前回新単価開始日 = 業者前回新単価開始日" & _
			   ",前回本部旧売価 = 業者前回本部旧売価" & _
			   ",前回本部新売価 = 業者前回本部新売価" & _
			   ",前回店舗旧売価 = 業者前回店舗旧売価" & _
			   ",前回店舗新売価 = 業者前回店舗新売価" & _
			   ",単価単位 =" & agstrTanTani & _
			   ",発注入数 =" & agstrHacyuIri & _
			   ",発注単位 =" & agstrHacyuTani & _
			   ",消費税区分 =" & agstrSZeiKbn & _
			   ",発注区分 =" & agstrHacyuKbn & _
			   ",物流区分 =" & agstrButuKbn
		end if

		if cint(agintSyokutikbn) = 1 then
			xStr = xStr & ",業者相場品区分 =2" 
		else
			xStr = xStr & ",業者相場品区分 =" & agintSoubaKbn
			if cint(agintFlg) = 0 then
				xStr = xStr & ",相場品区分 =" & agintSoubaKbn
			end if
		end if
				   xStr = xStr & ",企業更新ﾌﾗｸﾞ=0" 			
		if cint(agintFlg) = 3 then '承認済み＆相場品=2&業者相場品=2
			xStr = xStr & ",登録ﾕｰｻﾞID = CASE WHEN 登録ﾕｰｻﾞID IS NULL THEN '" & Session("LogonID") & "' ELSE 登録ﾕｰｻﾞID END " & _
					",登録日付 = CASE WHEN 登録ﾕｰｻﾞID IS NULL THEN '" & cfSetdatetime() & "' ELSE 登録日付 END " & _
					",修正ﾕｰｻﾞID = CASE WHEN NOT 登録ﾕｰｻﾞID IS NULL THEN '" & Session("LogonID") & "' ELSE 修正ﾕｰｻﾞID END " & _
					",修正日付 = CASE WHEN NOT 登録ﾕｰｻﾞID IS NULL THEN '" & cfSetdatetime() & "' ELSE 修正日付 END " & _
					",企業反映ﾕｰｻﾞID = '" & Session("LogonID") & "'" & _
					",企業反映日付 = '" & cfSetdatetime() & "'"
		else  
			xStr = xStr & ",登録ﾕｰｻﾞID = CASE WHEN 登録ﾕｰｻﾞID IS NULL THEN '" & Session("LogonID") & "' ELSE 登録ﾕｰｻﾞID END " & _
					",登録日付 = CASE WHEN 登録ﾕｰｻﾞID IS NULL THEN '" & cfSetdatetime() & "' ELSE 登録日付 END " & _
					",修正ﾕｰｻﾞID = CASE WHEN NOT 登録ﾕｰｻﾞID IS NULL THEN '" & Session("LogonID") & "' ELSE 修正ﾕｰｻﾞID END " & _
					",修正日付 = CASE WHEN NOT 登録ﾕｰｻﾞID IS NULL THEN '" & cfSetdatetime() & "' ELSE 修正日付 END "
		end if	   

		xStr = xStr & " WHERE 食材ID = " & agstrID & " "& _
				"AND (業者食材CD <>'" & agstrGSyokuzaiCd & _
				"' or 企業CD <> " & agstrKigyoCd & _
				" or 企業食材CD <> '" & agstrKSyokuzaiCd & _
				"' or 業者食材名称 <>'" & agstrGSyokuzaiNm & "'" & _
				" or 業者食材ｶﾅ名称 <>'" & agstrGSyokuzaiNmk & "'" & _
				" or 企業食材名称 <>'" & agstrKSyokuzaiNm & "'" & _
				" or 企業食材ｶﾅ名称 <> '" & agstrKSyokuzaiNmk & "'" & _
				" or 規格 <>'" & agstrKikaku & "'" & _
				" or 規格ｶﾅ名称 <>'" & agstrKikakuNmk & "'" & _
				" or 大分類CD <>" & aglngDaibunruiCd & _
				" or 中分類CD <>" & aglngChubunruiCd & _
				" or 業者新単価開始日 <>'" & right("0000" & agstrGNTanFrom,10) & "'" & _
				" or 業者本部旧売価 <>" & agstrGHOldUri & _
				" or 業者本部新売価 <>" & agstrGHNewUri & _
				" or 業者店舗旧売価 <>" & agstrGTOldUri & _
				" or 業者店舗新売価 <>" & agstrGTNewUri & _
				" or 業者単価単位 <>" & agstrTanTani & _
				" or 業者発注入数 <>" & agstrHacyuIri & _
				" or 業者発注単位 <>" & agstrHacyuTani & _
				" or 業者消費税区分 <>" & agstrSZeiKbn & _
				" or 業者発注区分 <>" & agstrHacyuKbn & _
				" or 業者物流区分 <>" & agstrButuKbn & _
				" or 諸口区分 <>" & agintSyokutiKbn  
		 
		if cint(agintFlg) <> 2 then
			xStr = xStr & " or 新単価開始日 ='" & agstrGNTanFrom & "'" & _
				" or 本部旧売価 <>" & agstrGHOldUri & _
				" or 本部新売価 <>" & agstrGHNewUri & _
				" or 店舗旧売価 <>" & agstrGTOldUri & _
				" or 店舗新売価 <>" & agstrGTNewUri & _
				" or 前回新単価開始日 <> 業者前回新単価開始日" & _
				" or 前回本部旧売価 <> 業者前回本部旧売価" & _
				" or 前回本部新売価 <> 業者前回本部新売価" & _
				" or 前回店舗旧売価 <> 業者前回店舗旧売価" & _
				" or 前回店舗新売価 <> 業者前回店舗新売価" & _
				" or 単価単位 <>" & agstrTanTani & _
				" or 発注入数 <>" & agstrHacyuIri & _
				" or 発注単位 <>" & agstrHacyuTani & _
				" or 消費税区分 <>" & agstrSZeiKbn & _
				" or 発注区分 <>" & agstrHacyuKbn & _
				" or 物流区分 <>" & agstrButuKbn
		end if
		if cint(agintSyokutikbn) = 1 then
			xStr = xStr & " or 業者相場品区分 <>2" 
		else
			xStr = xStr & " or 業者相場品区分 <>" & agintSoubaKbn
			if cint(agintFlg) = 0 then
				xStr = xStr & " or 相場品区分 <>" & agintSoubaKbn
			end if
		end if

		xStr = xStr & " OR 業者店舗旧単価適用区分 <> " & agstrGOldTankaKbn
		xStr = xStr & " OR 業者店舗新単価適用区分 <> " & agstrGNewTankaKbn
		xStr = xStr & " OR 配送パターンCD <> " & Request("selHaiso")
		'2009/10/20add-sta by Seike
		xStr = xStr & " OR 商品情報管理区分 <> " & cint(agstrShohinkbn)
		'2009/10/20add-end by Seike
		xStr = xStr & " or 業者取扱開始日 <>'" & right("0000" & agstrToriFrom,10) & "'"
		xStr = xStr & " or 業者取扱終了日 <>'" & right("0000" & agstrToriTo,10) & "'"	
		xStr = xStr & " or 企業更新ﾌﾗｸﾞ = 1)"

'2001/10/04 by yamamura 追加 (大分類、中分類)-----e
		objConn.EXECUTE xStr,apintRecCont

		'HTML作成
		if err<>0 then
			'ﾒｯｾｰｼﾞ表示
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			objConn.RollbackTrans
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(6)
			objConn.CommitTrans
		end if
	end if
	'データベース接続解除
	call cfCloseDatabase
End sub
%>


<%
function afChkSyonin()
'************************************************************************
'*  関数名　　: function afChkSyonin() 
'*  版数　　　: 001
'*  機能概要　: 承認済みで相場品=2かどうか
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2002/03/16 Ver 001 版数を001とする  by 宮城
'*			  : 2010/08/05 Rev 10.8.5 ｴﾗｰ時ﾛｸﾞを追加　by 神田
'*			  : 2011/03/01 Rev 11.1.17 業者取扱開始日終了日変更時は承認に上げるよう修正　by 土井
'*			  : Rev 12.3.19    相場品 かつ 項目変更なし かつ 修正日付 <= 企業反映日付 の場合のみ承認済みに更新するように修正　by 土井
'************************************************************************
Dim apintCnt

on error resume next

	afChkSyonin = false

	'データベース接続
	call cfConnectDatabase
		
'分類、企業食材名称変更承認不可対応 --s
    xStr = "SELECT 相場品区分,業者相場品区分,企業反映日付,現食材.半製品区分,"
    xStr = xStr & "現食材.企業食材名称,現食材.大分類CD, "
    xStr = xStr & "現食材.企業食材ｶﾅ名称,現食材.中分類CD, "
    xStr = xStr & "企業食材.企業CD as 企業食材企業CD,"
    xStr = xStr & "現地区食材.企業CD as 地区企業CD,"
    xStr = xStr & "現店舗食材.企業CD as 店舗企業CD,"
    xStr = xStr & "CASE WHEN 業者委任ﾌﾗｸﾞ=0 THEN 現食材.企業食材名称 ELSE '" & agstrKSyokuzaiNm & "' END AS G_企業食材名称,"
    xStr = xStr & "CASE WHEN 業者委任ﾌﾗｸﾞ=0 THEN 現食材.企業食材ｶﾅ名称 ELSE '" & agstrKSyokuzaiNmk & "' END AS G_企業食材ｶﾅ名称,"
    'add-sta Rev 11.1.17
    xStr = xStr & "業者取扱開始日,業者取扱終了日,"
    'add-end Rev 11.1.17
    xStr = xStr & "CASE WHEN 業者委任ﾌﾗｸﾞ=0 THEN 現食材.大分類CD ELSE " & aglngDaibunruiCd & " END AS G_大分類CD, "
    xStr = xStr & "CASE WHEN 業者委任ﾌﾗｸﾞ=0 THEN 現食材.中分類CD ELSE " & aglngChubunruiCd & " END AS G_中分類CD "
    xStr = xStr & ", CASE WHEN 修正日付 is not null  THEN 修正日付 ELSE (CASE WHEN 登録日付 is not null  THEN 登録日付 ELSE '" & cfSetdatetime() & "' END) END AS 比較対象日付 "	'Rev 12.3.19 add
    xStr = xStr & "FROM M_業者企業食材 "
    xStr = xStr & "LEFT JOIN M_企業食材 現食材 ON 現食材.企業CD = M_業者企業食材.企業CD AND 現食材.企業食材CD = M_業者企業食材.企業食材CD  "
    xStr = xStr & "LEFT JOIN M_企業食材 企業食材 ON 企業食材.新食材ID = M_業者企業食材.食材ID OR 企業食材.旧食材ID = M_業者企業食材.食材ID  "
    xStr = xStr & "LEFT JOIN M_食材地区単価 現地区食材 ON 現地区食材.新食材ID = M_業者企業食材.食材ID OR 現地区食材.旧食材ID = M_業者企業食材.食材ID  "
    xStr = xStr & "LEFT JOIN M_食材店舗単価 現店舗食材 ON 現店舗食材.新食材ID = M_業者企業食材.食材ID OR 現店舗食材.旧食材ID = M_業者企業食材.食材ID  "
    xStr = xStr & "LEFT JOIN VM_企業仕入先 ON VM_企業仕入先.企業CD = M_業者企業食材.企業CD AND VM_企業仕入先.仕入先CD = M_業者企業食材.業者CD  "
	xStr = xStr & " where 食材ID = " & agstrID
		
	objRS.Open xStr,objConn,3,3
	If err<>0 Then
		Call csOutputLogTxt(Err.Number, "afChkSyonin(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf210")
		Call asDisplayMsg(99)
		Exit Function
	End If
		
	if objRS.EOF then
		agintFlg = 0
	else
		if (objRS("企業反映日付") = "" or isnull(objRS("企業反映日付"))) _
			or (isnull(objRS("企業食材企業CD")) and isnull(objRS("地区企業CD")) and isnull(objRS("店舗企業CD"))) then
			agintFlg = 0
		else
			if cint(objRS("相場品区分")) = 2 and cint(agintSoubaKbn) = 2 then
				if isnull(objRS("企業食材企業CD")) then
					agintFlg = 3
				else
            	  'Rev 12.3.19 edit 相場品 かつ 項目変更なし かつ (登録日付 or 修正日付) <= 企業反映日付 の場合のみ承認済みに更新するように修正
					'edit-sta Rev 11.1.17
					'if clng(objRS("大分類CD")) = clng(objRS("G_大分類CD")) and clng(objRS("中分類CD")) = clng(objRS("G_中分類CD")) _
					'   and cstr(objRS("企業食材ｶﾅ名称")) = cstr(objRS("G_企業食材ｶﾅ名称")) and cstr(objRS("企業食材名称")) = cstr(objRS("G_企業食材名称")) then
					'if clng(objRS("大分類CD")) = clng(objRS("G_大分類CD")) and clng(objRS("中分類CD")) = clng(objRS("G_中分類CD")) _
					'   and cstr(objRS("企業食材ｶﾅ名称")) = cstr(objRS("G_企業食材ｶﾅ名称")) and cstr(objRS("企業食材名称")) = cstr(objRS("G_企業食材名称")) _
					'   and cstr(objRS("業者取扱開始日")) = agstrToriFrom and cstr(objRS("業者取扱終了日")) = agstrToriTo then					
					'edit-end Rev 11.1.17
					if clng(objRS("大分類CD")) = clng(objRS("G_大分類CD")) and clng(objRS("中分類CD")) = clng(objRS("G_中分類CD")) _
					   and cstr(objRS("企業食材ｶﾅ名称")) = cstr(objRS("G_企業食材ｶﾅ名称")) and cstr(objRS("企業食材名称")) = cstr(objRS("G_企業食材名称")) _
					   and cstr(objRS("業者取扱開始日")) = agstrToriFrom and cstr(objRS("業者取扱終了日")) = agstrToriTo _
					   and (objRS("比較対象日付") <= objRS("企業反映日付")) then					
						agintFlg = 3
					else
						agintFlg = 1
					end if
				end if
			else
				agintFlg = 2
			end if
		end if
	end if

'分類、企業食材名称変更承認不可対応 --e

	'データベース接続解除
	call cfCloseDatabase
		
	afChkSyonin = True
		
end function
%>


<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: データ削除時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/16 Ver 001 版数を001とする  by 白石
'*      	  : 2008/12/17 Rev 8.12.17 FDB関連食材追加対応　T.Yamamura
'*			  : 2010/08/05 Rev 10.8.5 ｴﾗｰ時ﾛｸﾞを追加　by 神田
'************************************************************************
Dim xCnt

	'データベース接続
	call cfConnectDatabase
	
	xStr = "SELECT * FROM M_企業食材 " & _
		   "WHERE 旧食材ID = " & agstrID & " OR " & _
		   "新食材ID = " & agstrID 
	objRS.Open xStr,objConn
	If err <> 0 Then
		Call csOutputLogTxt(Err.Number, "asDelHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf210")
		Call asDisplayMsg(99)
		Exit Sub
	End If
	
	if objRS.EOF then
		objRS.close
		xStr = "SELECT * FROM M_食材店舗単価 " & _
			   "WHERE 旧食材ID = " & agstrID & " OR " & _
			   "新食材ID = " & agstrID 
		objRS.Open xStr,objConn
		If err <> 0 Then
			Call csOutputLogTxt(Err.Number, "asDelHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf210")
			Call asDisplayMsg(99)
			Exit Sub
		End If
		
		if objRS.EOF then
			objRS.close
			xStr = "SELECT * FROM M_食材地区単価 " & _
				   "WHERE 旧食材ID = " & agstrID & " OR " & _
				   "新食材ID = " & agstrID 
			objRS.Open xStr,objConn
			If err <> 0 Then
				Call csOutputLogTxt(Err.Number, "asDelHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf210")
				Call asDisplayMsg(99)
				Exit Sub
			End If
			
			if objRS.EOF then
				objRS.close
				
				'ﾄﾗﾝｻﾞｸｼｮﾝ開始
				objConn.BeginTrans
				'データ削除
				xStr ="DELETE from M_業者企業食材" 
				xStr = xStr & " where 食材ID = " & agstrID
			'	xStr = xStr & " where 業者CD = " & agstrGyosyaCd
			'	xStr = xStr & " AND 業者食材CD = '" & agstrGSyokuzaiCd
			'	xStr = xStr & "' AND 企業CD = " & agstrKigyoCd
				objConn.execute xStr,xCnt
				If err = 0 Then
					Call csInsLog(1,xStr,xCnt,ERR.NUMBER,ERR.DESCRIPTION,False)
				Else
					Call csInsLog(1,xStr,xCnt,ERR.NUMBER,ERR.DESCRIPTION,True)
					Call asDisplayMsg(99)
					objConn.RollbackTrans
					Exit Sub
				End If

'add-sta 2008/12/17 T.Yamamura
				'M_FDB商品関連削除処理
				if Not (delShohinKanren()) then
					objConn.RollbackTrans
					exit sub
				end if
'add-sta 2008/12/17 T.Yamamura
				'ｺﾐｯﾄ
				objConn.CommitTrans

			%>
				<html>
				<head>
				<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
				<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
				<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
				</head>
				<body>
					<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
					<tr align="center">
						<td NOWRAP align="center">
						<center><font color="red"><strong>削除が終了しました</strong></font></center></td></tr>
					</table>
				</body>
				</html>
				<%
				'データベース接続解除
				call cfCloseDatabase
				exit sub
			end if
		end if
	end if
%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>
	<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<center><font color="red"><strong>企業食材で使用中のため削除できません</strong></font></center></td></tr>
		</table>
	</body>
	</html>
	<%
	'データベース接続解除
	call cfCloseDatabase
End sub
%>

<%
Sub asTourokuHTML()
'************************************************************************
'*  関数名　　: Sub asTourokuHTML() 
'*  版数　　　: 001
'*  機能概要　: データ登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　	 : 2001/03/16 Ver 001 版数を001とする  by 白石
'*  更新履歴　	 : 2001/12/12 Ver 002 諸口の重複チェック  by 宮城
'*               : 2009/05/22 Rev9.5.22 ITFｺｰﾄﾞ追加対応 by 片平
'*               : 2009/10/20 Rev9.10.20 商品情報管理区分追加対応 by Seike
'*				 : 2010/08/05 Rev 10.8.5 商品情報登録からの遷移情報ﾁｪｯｸ追加　by 神田
'*				 : 2011/01/17 Rev 11.1.17 企業食材重複チェック追加 by 西野
'************************************************************************
dim xTemp
dim xKikaku
dim xKikakuKana

dim xZenGShinTanS        '業者前回新単価開始日
dim xZenGHKyuBaika       '業者前回本部旧売価
dim xZenGHShinBaika      '業者前回本部新売価
dim xZenGTKyuBaika       '業者前回店舗旧売価
dim xZenGTShinBaika      '業者前回店舗新売価
dim xShintanS            '新単価開始日
dim xHKyuBaika           '本部旧売価
dim xHShinBaika          '本部新売価
dim xTKyuBaika           '店舗旧売価
dim xTShinBaika          '店舗新売価

dim xZenShintanS         '前回新単価開始日
dim xZenHKyuBaika        '前回本部旧売価
dim xZenHShinBaika       '前回本部新売価
dim xZenTKyuBaika        '前回店舗旧売価
dim xZenTShinBaika       '前回店舗新売価

dim xNijitenCd
dim xShinNijitenCd
dim xCheckflg

dim xSyokuti

	on error resume next

	'データベース接続
	call cfConnectDatabase
	
	xSyokuti = 0
	xCheckflg = 0
	
	'諸口の重複チェック＆相場品使用区分 	2001/12/12 miyagi
	if agintSyokutiKbn = 1 then
		if asChkSyokuchi = false then
			xSyokuti = 1
		end if
	else
		if agintSoubaKbn = 2 then
			if asSoubahinShiyou = false then
				xSyokuti = 2
			end if
		end if
	end if
	
	'データ重複チェック
	xStr ="select 業者CD from M_業者企業食材" 
	xStr = xStr & " where 業者CD = " & agstrGyosyaCd
	xStr = xStr & " AND 業者食材CD = '" & agstrGSyokuzaiCd
	xStr = xStr & "' AND 企業CD = " & agstrKigyoCd
	objRS.Open xStr,objConn
	If err <> 0 Then
		Call csOutputLogTxt(Err.Number, "asTourokuHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf210")
		Call asDisplayMsg(99)
		Exit Sub
	Else
		IF Not(objRS.EOF) Then
			xCheckflg = 1
		End If
	End If
	
	'企業食材重複チェック(半製品で登録済かのチェック)
	if agstrKSyokuzaiCd <> "" then
		objRS.Close
		xStr ="select 企業CD from M_企業食材"
		xStr = xStr & "     where 企業CD = " & agstrKigyoCd
		xStr = xStr & "       and 企業食材CD = '" & agstrKSyokuzaiCd & "'"
		xStr = xStr & "       and 半製品区分 = 1"
		objRS.Open xStr,objConn
		If err <> 0 Then
			Call csOutputLogTxt(Err.Number, "asTourokuHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf210")
			Call asDisplayMsg(99)
			Exit Sub
		Else
			IF Not(objRS.EOF) And xCheckflg = 0 Then
				xCheckflg = 2
			End If
		End If

	end if

%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>
<%	
	
	if objRS.EOF=false or xSyokuti <> 0 or xCheckflg<>0 then%>
		<%select case  xSyokuti 
		case 0 %>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<%if xCheckflg = 1 then%>
				<center><font color="red"><strong>業者コード「<% = Request("hidGyosyaCd") %>」・業者食材コード「<% = Request("hidGSyokuzaiCd") %>」・<br>
					企業コード「<% = Request("hidKigyoCd") %>」は登録済みです</strong></font>
				<%elseif xCheckflg = 2 then%>
				<center><font color="red"><strong>企業コード「<% = Request("hidKigyoCd") %>」・企業食材コード「<% = Request("txtKSyokuzaiCd") %>」
					は登録済みです</strong></font>
				<%end if%>
		<%case 1%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center><font color="red"><strong>業者食材名称「<%=agstrGSM%>」が既に諸口として登録済みです</strong></font>
		<%case 2%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center><font color="red"><strong><%=agstrGSM%></strong></font>
		<%end select%>
			<form action="meisai.asp" method="post" target="_self">
				<input type="hidden" name="hidPhase" value="3">
				<input type="hidden" name="hidGyosyaCd" value="<% = agstrGyosyaCd %>">   
				<input type="hidden" name="hidGSyokuzaiCd" value="<%= agstrGSyokuzaiCd %>">
				<input type="hidden" name="hidKigyoCd" value="<%= agstrKigyoCd %>">
				<input type="hidden" name="txtKSyokuzaiCd" value="<% =agstrKSyokuzaiCd %>">
				<input type="hidden" name="txtGSyokuzaiNm" value="<% = agstrGSyokuzaiNm %>">
				<input type="hidden" name="txtGSyokuzaiNmk" value="<% = agstrGSyokuzaiNmk %>">
				<input type="hidden" name="txtKSyokuzaiNm" value="<% = agstrKSyokuzaiNm %>">
				<input type="hidden" name="txtKSyokuzaiNmk" value="<% = agstrKSyokuzaiNmk %>">
				<input type="hidden" name="txtKikaku" value="<% = agstrKikaku %>">
				<input type="hidden" name="txtKikakuNmk" value="<% = agstrKikakuNmk %>">
				<input type="hidden" name="hidToriFrom" value="<% = agstrToriFrom %>">
				<input type="hidden" name="hidToriTo" value="<% = agstrToriTo %>">
				<input type="hidden" name="selTanTani" value="<% = agstrTanTani %>">
				<input type="hidden" name="selHacyuTani" value="<% = agstrHacyuTani %>">
				<input type="hidden" name="txtHacyuIri" value="<% = agstrHacyuIri %>">
				<input type="hidden" name="selSZeiKbn" value="<% = agstrSZeiKbn %>">
				<input type="hidden" name="selHacyuKbn" value="<% = agstrHacyuKbn %>">
				<input type="hidden" name="selButuKbn" value="<% = agstrButuKbn %>">
				<input type="hidden" name="hidNew2From" value="<% = agstrNew2From %>">
				<input type="hidden" name="sel2SiireCd" value="<% = agstr2SiireCd %>">
				<input type="hidden" name="selNew2SiireCd" value="<% = agstrNew2SiireCd %>">
				<input type="hidden" name="hidGNTanFrom" value="<% = agstrGNTanFrom %>">   
				<input type="hidden" name="hidNTanFrom" value="<% = agstrNTanFrom %>">
				<input type="hidden" name="txtGHOldUri" value="<% = agstrGHOldUri %>">
				<input type="hidden" name="hidHOldUri" value="<% = agstrHOldUri %>">
				<input type="hidden" name="txtGHNewUri" value="<% = agstrGHNewUri %>">
				<input type="hidden" name="hidHNewUri" value="<% = agstrHNewUri %>">
				<input type="hidden" name="txtGTOldUri" value="<% = agstrGTOldUri %>">
				<input type="hidden" name="hidTOldUri" value="<% = agstrTOldUri %>">
				<input type="hidden" name="txtGTNewUri" value="<% = agstrGTNewUri %>">
				<input type="hidden" name="hidTNewUri" value="<% = agstrTNewUri %>">
				<input type="hidden" name="rdGTenpoBaika" value="<% = agstrGOldTankaKbn %>">
				<input type="hidden" name="rdGTenpoShinBaika" value="<% = agstrGNewTankaKbn %>">
				<input type="hidden" name="hidrdGTenpoBaika" value="<% = agstrGOldTankaKbn %>">
				<input type="hidden" name="hidrdGTenpoShinBaika" value="<% = agstrGNewTankaKbn %>">
				<input type="hidden" name="rdTTenpoBaika" value="<% = agstrTOldTankaKbn %>">
				<input type="hidden" name="rdTTenpoShinBaika" value="<% = agstrTNewTankaKbn %>">
				<input type="hidden" name="hidGZenNTanFrom" value="<% = agstrGZenNTanFrom %>">
				<input type="hidden" name="hidZenNTanFrom" value="<% = agstrZenNTanFrom %>">
				<input type="hidden" name="hidGZenHOUrika" value="<% = agstrGZenHOUrika %>">
				<input type="hidden" name="hidZenHOUrika" value="<% = agstrZenHOUrika %>">
				<input type="hidden" name="hidGZenHNUrika" value="<% = agstrGZenHNUrika %>">
				<input type="hidden" name="hidZenHNUrika" value="<% = agstrZenHNUrika %>">
				<input type="hidden" name="hidGZenTOUrika" value="<% = agstrGZenTOUrika %>">
				<input type="hidden" name="hidZenTOUrika" value="<% = agstrZenTOUrika %>">
				<input type="hidden" name="hidGZenTNUrika" value="<% = agstrGZenTNUrika %>">
				<input type="hidden" name="hidZenTNUrika" value="<% = agstrZenTNUrika %>">
				<input type="hidden" name="selDaibunrui" value="<% = aglngDaibunruiCd %>">
				<input type="hidden" name="selChubunrui" value="<% = aglngChubunruiCd %>">
				<input type="hidden" name="selSyokuti" value="<% = agintSyokutiKbn %>">
				<input type="hidden" name="selSoubahin" value="<% = agintSoubaKbn %>">
				<input type="hidden" name="hidKigyoHanei" value="<%=agstrKigyouDate%>">
				<input type="hidden" name="hidInin" value="<% = Request("hidInin") %>">
<% 'add-sta 2008/12/17 T.Yamamura %>
				<input type="hidden" name="hidShohinName" value="<% = Request("hidShohinName") %>">
				<input type="hidden" name="hidMakerCd" value="<% = Request("hidMakerCd") %>">
				<input type="hidden" name="hidMakerPCd" value="<% = Request("hidMakerPCd") %>">
				<input type="hidden" name="hidCoShohin" value="<% = Request("hidCoShohin") %>">
				<input type="hidden" name="hidFDBFLG" value="<% = Request("hidFDBFLG") %>">
				<input type="hidden" name="hidShohinFLG" value="<%=Cstr(Request("hidShohinFLG"))%>"> 
<% 'add-end 2008/12/17 T.Yamamura %>
<% 'add-sta 2009/05/22 Katahira %>
				<input type="hidden" name="hidITFCode" value="<%=Request("hidITFCode")%>">
<% 'add-end 2008/05/22 Katahira %>
<% 'add-sta 2009/10/20 Seike %>
				<input type="hidden" name="hidShohinkbn" value="<%=Request("hidShohinkbn")%>">
<% 'add-end 2009/10/20 Seike %>
				<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></form></center></td></tr>
			</table>
		</body>
		</html>
		<%
		'データベース接続解除
		call cfCloseDatabase
		exit sub
	end if
	
	objRS.Close
	
	if agstrKikaku <> "" then
		xKikaku = agstrKikaku			 			'規格
	end if
	if agstrKikakuNmk <> "" then
		xKikakuKana = agstrKikakuNmk		 		'規格カナ名称
	end if
					
	xZenGShinTanS	= "9999/99/99"		'業者前回新単価開始日
	xZenGHKyuBaika = 0.00				'業者前回本部旧売価
	xZenGHShinBaika = 0.00				'業務前回本部新売価
	xZenGTKyuBaika = 0.00				'業者前回店舗旧売価
	xZenGTShinBaika = 0.00				'業務前回店舗新売価
	
	xShintanS = agstrGNTanFrom				'新単価開始日
	xHKyuBaika = agstrGHOldUri					'本部旧売価
	xHShinBaika = agstrGHNewUri						'本部新売価
	xTKyuBaika = agstrGTOldUri						'店舗旧売価
	xTShinBaika = agstrGTNewUri						'店舗新売価
	
	xZenShintanS	 = "9999/99/99"			'前回新単価開始日
	xZenHKyuBaika = 0.00					'前回本部旧売価
	xZenHShinBaika = 0.00					'前回本部新売価
	xZenTKyuBaika = 0.00					'前回店舗旧売価
	xZenTShinBaika = 0.00					'前回店舗新売価
	
	if agstr2SiireCd <> "" then
		xNijitenCd = agstr2SiireCd		'二次仕入先コード
	else
		xNijitenCd = 0					'二次仕入先コード	
	end if
	if agstrNew2SiireCd <> "" then
		xShinNijitenCd = agstrNew2SiireCd	'新二次仕入先コード
	else
		xShinNijitenCd = 0				'新二次仕入先コード
	end if

'add-sta 2008/12/17 T.Yamamura
    if Request("rdoKigyo") = 1 then
        agstrFDBKigyoCd = 0
    else
        agstrFDBKigyoCd = agstrKigyoCd
    end if
    
    '業者CDのｾｯﾄ
    If Cstr(Trim(Request("hidFDBFLG"))) = "1" Then
		apstrFDBGyoshaCd = 0
	Else
		apstrFDBGyoshaCd = agstrGyosyaCd
    End If
    

	'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	objConn.BeginTrans

    'FDB関連食材がブランクの時は関連削除処理
    if Request("FDBShokuzaik") = "" then
		if  trim(agstrFDBKigyoCd) <> "" then
 			xStr ="select 業者CD from M_FDB商品関連" 
			xStr = xStr & " where 業者CD = " & agstrGyosyaCd
			xStr = xStr & " AND 業者食材CD = '" & agstrGSyokuzaiCd
			xStr = xStr & "' AND 企業CD = " & agstrFDBKigyoCd
			objRS.Open xStr,objConn
			If err <> 0 Then
				Call csOutputLogTxt(Err.Number, "asTourokuHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf210")
				Call asDisplayMsg(99)
				objConn.RollbackTrans
				Exit Sub
			End If
       
			if objRS.EOF=false then
			    objRS.Close
			    xStr = "DELETE FROM M_FDB商品関連 "
			    xStr = 	xStr & " WHERE 業者CD = " & agstrGyosyaCd 
			    xStr = 	xStr & " AND 企業CD = " & agstrFDBKigyoCd 
			    xStr = 	xStr & " AND 業者食材CD = '" & agstrGSyokuzaiCd & "'"
			    'SQL実行 
			    objConn.EXECUTE xStr,apintRecCont
			    If err = 0 Then
					Call csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			    Else
			    'ﾒｯｾｰｼﾞ表示
			        call csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			        call asDisplayMsg(99)
			        objConn.RollbackTrans
			        Exit Sub
			    end if
			end if 
		end if
     'FDB関連食材が存在する時は関連紐付処理   
    else 
	    xStr ="select 業者CD from M_FDB商品関連" 
	    xStr = xStr & " where 業者CD = " & agstrGyosyaCd
	    xStr = xStr & " AND 業者食材CD = '" & agstrGSyokuzaiCd
	    xStr = xStr & "' AND 企業CD = " & agstrFDBKigyoCd
	    objRS.Open xStr,objConn
		If err <> 0 Then
			Call csOutputLogTxt(Err.Number, "asTourokuHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf210")
			Call asDisplayMsg(99)
			objConn.RollbackTrans
			Exit Sub
		End If
		
        if objRS.EOF=true then
            objRS.Close

'upd-sta 2009/05/22 Katahira
'	        xStr = " INSERT INTO M_FDB商品関連 (業者CD, 業者食材CD, 企業CD, メーカーコード, メーカープライベートコード,"
'	        xStr = xStr & " 共通商品コード, FDBFLG, ﾕｰｻﾞID, 更新日付 "
'	        xStr = xStr & " ) VALUES ("
'	        xStr = xStr & "" & agstrGyosyaCd & ",'" & agstrGSyokuzaiCd & "'," & agstrFDBKigyoCd
'	        xStr = xStr & ",'" & Request("hidMakerCd") & "','" & Request("hidMakerPCd") & "','" & Request("hidCoShohin") & "'"
'	        xStr = xStr & ",'" & agstrFDBFLG & "','" & Session("LogonID") & "','" & cfSetDatetime & "')"

'---Rev 10.8.5-------s
			'商品情報ｷｰ項目の存在ﾁｪｯｸ
			If (Request("hidMakerCd") <> "") And (Request("hidMakerPCd") <> "") And (Request("hidCoShohin") <> "") Then

				'商品がﾏｽﾀに登録されているかﾁｪｯｸ
				xStr = ""
				xStr = xStr & " SELECT 業者CD"
				xStr = xStr & " FROM M_FDB商品情報_商品基本他"
'''				xStr = xStr & " WHERE	業者CD = " & agstrGyosyaCd
				xStr = xStr & " WHERE 業者CD = " & apstrFDBGyoshaCd
				xStr = xStr & " AND   ﾒｰｶｰｺｰﾄﾞ = '" & Request("hidMakerCd") & "'"
				xStr = xStr & " AND   ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ = '" & Request("hidMakerPCd") & "'"
				xStr = xStr & " AND   共通商品ｺｰﾄﾞ = '" & Request("hidCoShohin") & "'"
				'SQL実行
				objRS.Open xStr,objConn
				If err<>0 Then
				'ﾒｯｾｰｼﾞ表示
					Call csOutputLogTxt(Err.Number, "asTourokuHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf210")
				    Call asDisplayMsg(99)
					objConn.RollbackTrans
					Exit Sub
				End If

				'ﾃﾞｰﾀが存在しない場合はﾛｸﾞを書いて、M_FDB商品関連には登録しない
				If objRS.EOF=True Then
					Call csInsLog(1,xStr,0,ERR.NUMBER,"商品情報が存在しないのでM_FDB商品関連には登録しません。ｷｰ項目:[業者CD]="& agstrGyosyaCd & "[ﾒｰｶｰｺｰﾄﾞ]="& Request("hidMakerCd") & "[ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ]="& Request("hidMakerPCd") & "[共通商品ｺｰﾄﾞ]="& Request("hidCoShohin"),FALSE)
				'ﾃﾞｰﾀが存在する場合は、M_FDB商品関連に登録
				Else
'---Rev 10.8.5-------e

					xStr = " INSERT INTO M_FDB商品関連 ("
					xStr = xStr & "業者CD, 業者食材CD, 企業CD, メーカーコード, メーカープライベートコード,"
					xStr = xStr & " 共通商品コード, FDBFLG,"
					xStr = xStr & " ITFコード,"	    
					xStr = xStr & " ﾕｰｻﾞID, 更新日付 "
					xStr = xStr & " ) VALUES ("
					xStr = xStr &  agstrGyosyaCd & ",'" & agstrGSyokuzaiCd & "'," & agstrFDBKigyoCd & ",'" & Request("hidMakerCd") & "','" & Request("hidMakerPCd")
					xStr = xStr & "','" & Request("hidCoShohin") & "'" & ",'" & agstrFDBFLG
					if Isnull(agstrITFCd) or agstrITFCd = "" then
						xStr = xStr & "','0"
					else
						xStr = xStr & "','"  & agstrITFCd
					end if			
					xStr = xStr & "','"  & Session("LogonID") & "','" & cfSetDatetime & "')"    
		'upd-end 2008/05/22 Katahira 

			        'SQL実行 
			        objConn.EXECUTE xStr,apintRecCont
					If err = 0 Then
						Call csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					Else
			        'ﾒｯｾｰｼﾞ表示
						call csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
						call asDisplayMsg(99)
						objConn.RollbackTrans
						Exit Sub
					end if
				End If
			End If
		        
		end if
	end if
'add-end 2008/12/17 T.Yamamura

	xStr = " INSERT INTO M_業者企業食材 (業者CD, 業者食材CD, 企業CD, 企業食材CD, 業者食材名称,"
	xStr = xStr & " 業者食材ｶﾅ名称, 企業食材名称, 企業食材ｶﾅ名称, 規格, 規格ｶﾅ名称, 取扱開始日, 取扱終了日,"
	xStr = xStr & " 大分類CD, 中分類CD,"
	xStr = xStr & " 業者新単価開始日, 業者本部旧売価, 業者本部新売価, 業者店舗旧売価, 業者店舗新売価,"
	xStr = xStr & " 業者前回新単価開始日, 業者前回本部旧売価, 業者前回本部新売価, 業者前回店舗旧売価,"
	xStr = xStr & " 業者前回店舗新売価, 新単価開始日, 本部旧売価, 本部新売価, 店舗旧売価, 店舗新売価,"
	xStr = xStr & " 前回新単価開始日, 前回本部旧売価, 前回本部新売価, 前回店舗旧売価, 前回店舗新売価,"
	xStr = xStr & " 単価単位, 発注入数, 発注単位, 消費税区分, 発注区分, 物流区分, 新二次店開始日, 二次店仕入先CD,"
	xStr = xStr & " 新二次店仕入先CD, "
	xStr = xStr & " 業者単価単位, 業者発注入数, 業者発注単位, 業者消費税区分, 業者発注区分, 業者物流区分, 業者新二次店開始日, "
	xStr = xStr & " 業者二次店仕入先CD,業者新二次店仕入先CD, 登録ﾕｰｻﾞID, 登録日付,諸口区分 "
	xStr = xStr & " ,業者店舗旧単価適用区分 ,業者店舗新単価適用区分 "
	xStr = xStr & " ,店舗旧単価適用区分 ,店舗新単価適用区分, 配送パターンCD "
	xStr = xStr & " ,業者相場品区分,相場品区分 "
'add-sta 2009/10/20 Seike
	xStr = xStr & " ,商品情報管理区分 "
'add-sta 2009/10/20 Seike
	xStr = xStr & " ,業者取扱開始日, 業者取扱終了日 " 
	xStr = xStr & " ) VALUES ("
	xStr = xStr & "" & agstrGyosyaCd & ",'" & agstrGSyokuzaiCd & "'," & agstrKigyoCd
	xStr = xStr & ",'" & agstrKSyokuzaiCd & "','" & agstrGSyokuzaiNm & "','" & agstrGSyokuzaiNmk & "'"
	xStr = xStr & ",'" & agstrKSyokuzaiNm & "','" & agstrKSyokuzaiNmk & "','" & xKikaku & "'"
	xStr = xStr & ",'" & xKikakuKana & "','" & right("0000" & agstrToriFrom,10) & "','" & right("0000" & agstrToriTo,10) & "'"
	xStr = xStr & "," & aglngDaibunruiCd & "," & aglngChubunruiCd
	xStr = xStr & ",'" & right("0000" & agstrGNTanFrom,10) & "'," & agstrGHOldUri & "," & agstrGHNewUri
	xStr = xStr & "," & agstrGTOldUri & "," & agstrGTNewUri & ",'" & xZenGShinTanS & "'"
	xStr = xStr & "," & xZenGHKyuBaika & "," & xZenGHShinBaika & "," & xZenGTKyuBaika
	xStr = xStr & "," & xZenGTShinBaika & ",'" & xShintanS & "'," & xHKyuBaika
	xStr = xStr & "," & xHShinBaika & "," & xTKyuBaika & "," & xTShinBaika
	xStr = xStr & ",'" & xZenShintanS & "'," & xZenHKyuBaika & "," & xZenHShinBaika
	xStr = xStr & "," & xZenTKyuBaika & "," & xZenTShinBaika & "," & agstrTanTani
	xStr = xStr & "," & agstrHacyuIri & "," & agstrHacyuTani & "," & agstrSZeiKbn
	xStr = xStr & "," & agstrHacyuKbn & "," & agstrButuKbn & ",'9999/99/99'"
	xStr = xStr & ",0,0," & agstrTanTani
	xStr = xStr & "," & agstrHacyuIri & "," & agstrHacyuTani & "," & agstrSZeiKbn
	xStr = xStr & "," & agstrHacyuKbn & "," & agstrButuKbn & ",'9999/99/99'"
	xStr = xStr & ",0,0"
	xStr = xStr & ",'" & Session("LogonID") & "'"
	xStr = xStr & ",'" & cfSetdatetime() & "'," & agintSyokutiKbn & ","
	xStr = xStr & agstrGOldTankaKbn & "," & agstrGNewTankaKbn
	xStr = xStr & "," & agstrGOldTankaKbn & "," & agstrGNewTankaKbn & "," & Request("selHaiso") & ","
      '01/12/13	miyagi
      if cint(agintSyokutikbn) = 1 then
		 xStr = xStr & "2,2 " 
	  else
		 xStr = xStr & "" & agintSoubaKbn & "," & agintSoubaKbn
	  end if
	xStr = xStr & "," & agstrShohinkbn 
	xStr = xStr & ",'" & right("0000" & agstrToriFrom,10) & "'"
	xStr = xStr & ",'" & right("0000" & agstrToriTo,10) & "'"
	xStr = xStr & ")"
		
'2001/10/04 by yamamura 追加 (大分類、中分類)-----e
'	Response.Write xStr
	'SQL実行
	objConn.EXECUTE xStr,apintRecCont
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
		objConn.RollbackTrans
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(4)
		objConn.CommitTrans
	end if
	
	'データベース接続解除
	call cfCloseDatabase
	

End sub
%>
<%
function asGetData()
'************************************************************************
'*  関数名　　: Sub asGetData() 
'*  版数　　　: 001
'*  機能概要　: 明細用のデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　	 : 2001/03/16 Ver 001 版数を001とする  by 白石
'*            : 2005/07/25 Rev5.7.25 配送パターン追加対応 by 安倍
'*			  : 2010/08/05 Rev10.8.5 ｴﾗｰ時ﾛｸﾞ追加　by 神田
'************************************************************************

	asGetData = false
	'システム年 
	aplngYear_First = DatePart("yyyy",now)						
	'年終わりセット
	aplngYear_Last = DatePart("yyyy",dateadd("yyyy",4,now))	

' 企業データの取得
	'SQL文
'	xStr = "select 企業CD,企業略称 from M_企業 order by 企業CD" 
	xStr = "SELECT M_企業選択.企業CD,M_企業.企業略称 " & _
		   "FROM M_企業 INNER JOIN M_企業選択 ON " & _
		   "M_企業.企業CD=M_企業選択.企業CD " & _
		   "WHERE M_企業選択.仕入先CD = " & Session("wk_ComCD") & _
		   " ORDER BY M_企業選択.企業CD"
	
	'検索データの取得
	agintResultFlg = cfMkArraySearchData(xStr,aglntKigyoCnt,agstrKigyoData,True)
		
	select case agintResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		 call asDisplayMsg(1)
		 exit function
	case SQL_NG
	'Dbエラー時処理
		 Call csOutputLogTxt(Err.Number, "asGetData(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf210")
		 call asDisplayMsg(99)
		 exit function
	end select
' 単位データの取得
	'SQL文
	xStr = "select 単位CD,単位名称 from M_単位 order by 単位CD" 
	
	'検索データの取得
	agintResultFlg = cfMkArraySearchData(xStr,aglntTaniCnt,agstrTaniData,True)
		
	select case agintResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		 call asDisplayMsg(2)
		 exit function
	case SQL_NG
	'Dbエラー時処理
		 Call csOutputLogTxt(Err.Number, "asGetData(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf210")
		 call asDisplayMsg(99)
		 exit function
	end select
' 仕入先データの取得
	'SQL文
	xStr = "select 仕入先CD,仕入先略称 from M_仕入先 order by 仕入先CD" 
	
	'検索データの取得
	agintResultFlg = cfMkArraySearchData(xStr,aglntSiireCnt,agstrSiireData,True)
		
	select case agintResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		 call asDisplayMsg(3)
		 exit function
	case SQL_NG
	'Dbエラー時処理
		 Call csOutputLogTxt(Err.Number, "asGetData(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf210")
		 call asDisplayMsg(99)
		 exit function
	end select

'2001/10/04 by yamamura 追加 -----s

	xStr = "select M_大分類.企業CD,大分類CD,大分類名称 " & _
		   "from M_企業選択 INNER JOIN M_大分類 ON M_企業選択.企業CD = M_大分類.企業CD " & _
		   "where M_企業選択.仕入先CD = " & Session("wk_ComCD") 
if cint(agintPhase)=1 or cint(agintPhase)=0 then
	xStr = xStr & " AND M_企業選択.企業CD=" & clng(agstrKigyoCd)
end if
	xStr = xStr & " order by M_大分類.企業CD,大分類CD " 
	
	'検索データの取得
	agintDaibnuruiFlg = cfMkArraySearchData(xStr,aglntDaibunruiCnt,agstrDaibunruiData,True)
		
	select case agintDaibnuruiFlg
	case SQL_NG
	'Dbエラー時処理
		 Call csOutputLogTxt(Err.Number, "asGetData(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf210")
		 call asDisplayMsg(99)
		 exit function
	end select

	xStr = "select M_大分類.企業CD,M_大分類.大分類CD,中分類CD,中分類名称 " & _
		   "from M_企業選択 INNER JOIN M_大分類 ON M_企業選択.企業CD = M_大分類.企業CD " & _
		   "INNER join M_中分類 on M_中分類.企業CD = M_大分類.企業CD AND M_中分類.大分類CD = M_大分類.大分類CD " & _
		   "where M_企業選択.仕入先CD = " & Session("wk_ComCD") 
if cint(agintPhase)=1 or cint(agintPhase)=0 then
	xStr = xStr & " AND M_企業選択.企業CD=" & clng(agstrKigyoCd)
end if
	xStr = xStr & " order by M_大分類.企業CD,M_大分類.大分類CD,中分類CD " 
	
	'検索データの取得
	agintChubnuruiFlg = cfMkArraySearchData(xStr,aglntChubunruiCnt,agstrChubunruiData,True)
		
	select case agintChubnuruiFlg
	case SQL_NG
	'Dbエラー時処理
		 Call csOutputLogTxt(Err.Number, "asGetData(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf210")
		 call asDisplayMsg(99)
		 exit function
	end select
'2001/10/04 by yamamura 追加 -----e
	
	' 配送パターンデータ取得処理
	If afGetHaisoData(agintPhase) = false Then
		Exit Function
	End If

	asGetData = true
end function

Sub asKyotuHTML2(xFlg)
'************************************************************************
'*  関数名    : asKyotuHTML2() 
'*  版数      : 001
'*  機能概要  : 明細共通HTML文作成
'*  引数      : apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値    : 無し
'*  備考      :
'*  更新履歴  : 2001/03/16 Ver 001 版数を001とする  by 白石
'*            : 2005/07/22 Rev5.7.25 配送パターン追加対応 by 安倍
'*            : 2008/12/16 Rev8.12.16 FDB関連食材項目追加対応 by 山村智
'*            : 2009/05/22 Rev9.5.22 ITFｺｰﾄﾞ追加対応 by 片平
'*            : 2009/10/20 Rev9.10.21 商品情報管理区分追加対応 by 片平
'*			  : 2011/01/17 Rev 11.1.17 相場品(通常)削除/業者取扱開始日・業者取扱終了日追加対応 by 西野
'************************************************************************
Dim apstrTemp
Dim xIdx
Dim xTemp

	if cstr(agintInin) = "0" then
%>
				<tr>
					<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">企業食材名称</font></td>
					<td height="24px" COLSPAN="3" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"><% = agstrKSyokuzaiNm %>
						<input name="txtKSyokuzaiNm" type="hidden" value="<% = agstrKSyokuzaiNm %>"></td>   
				</tr>
				<tr>
					<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">企業食材カナ名称</font></td>
					<td height="24px" COLSPAN="3" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"><% = agstrKSyokuzaiNmk %>
						<input name="txtKSyokuzaiNmk" type="hidden" value="<% = agstrKSyokuzaiNmk %>"></td>   
				</tr>
<%	else	%>
				<tr>
					<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">企業食材名称</font></td>
					<td height="24px" COLSPAN="3" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="txtKSyokuzaiNm" maxlength="50" value="<% = agstrKSyokuzaiNm %>" style="text-align:left; HEIGHT: 20px; WIDTH: 320px">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td>   
				</tr>
				<tr>
					<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">企業食材カナ名称</font></td>
					<td height="24px" COLSPAN="3" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="txtKSyokuzaiNmk" maxlength="30" value="<% = agstrKSyokuzaiNmk %>" style="text-align:left; HEIGHT: 20px; WIDTH: 320px">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td>   
				</tr>
<%	end if	%>
				<tr>
					<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">規格</font></td>
					<td height="24px" COLSPAN="3" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="txtKikaku" maxlength="20" value="<% = agstrKikaku %>" style="text-align:left; HEIGHT: 20px; WIDTH: 320px">
						</td>   
				</tr>
				<tr>
					<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">規格カナ名称</font></td>
					<td height="24px" COLSPAN="3" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="txtKikakuNmk" maxlength="20" value="<% = agstrKikakuNmk %>" style="text-align:left; HEIGHT: 20px; WIDTH: 320px">
						</td>   
				</tr>
<%	if cint(agintPhase)=0 or cint(agintPhase)=1 then	
		if cstr(agintInin) = "0" then%>
				<tr>
					<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">大分類</font></td>
<%			xTemp=""
			for xIdx = 0 to aglntDaibunruiCnt - 1
				if clng(agstrDaibunruiData(1,xIdx))=clng(aglngDaibunruiCd) then
					xTemp = agstrDaibunruiData(2,xIdx)
				end if
			next	 
%>						<td height="24px" COLSPAN="3" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"><%= xTemp%>
						<input type="hidden" name="selDaibunrui" value="<%= aglngDaibunruiCd%>">   
						<input type="hidden" name="hidDaibunruiNm" value="<%= xTemp%>"></td>   
				</tr>
				<tr>
					<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">中分類</font></td>
<%			xTemp=""
 			for xIdx = 0 to aglntChubunruiCnt - 1
				if clng(agstrChubunruiData(1,xIdx))=clng(aglngDaibunruiCd) and clng(agstrChubunruiData(2,xIdx))=clng(aglngChubunruiCd)then
					xTemp = agstrChubunruiData(3,xIdx)
				end if
			next	 
%>						
					<td height="24px" COLSPAN="3" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"><%= xTemp%>
						<input type="hidden" name="selChubunrui" value="<%= aglngChubunruiCd%>">   
						<input type="hidden" name="hidChubunruiNm"value="<%= xTemp%>" ></td>   
				</tr>
<%		else	%>
				<tr>
					<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">大分類</font></td>
					<td height="24px" COLSPAN="3" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" name="selDaibunrui" style="HEIGHT: 20px; WIDTH: 160px"
						 onchange="csChgSecondListValue(frmKakunin.selChubunrui,this.selectedIndex,null,true,true,jChubunrui,jChubunruiNm,jChubunruiCnt);">
<%				 call csMakeList(agstrDaibunruiData,1,2,clng(aglngDaibunruiCd),true,aglntDaibunruiCnt)	%>
						</select>
						<input type="hidden" name="hidDaibunruiNm" ></td>   
				</tr>
				<tr>
					<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">中分類</font></td>
					<td height="24px" COLSPAN="3" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" name="selChubunrui" style="HEIGHT: 20px; WIDTH: 160px">
						</select>
						<input type="hidden" name="hidChubunruiNm" ></td>   
				</tr>
<%		end if	%>
<%	else	%>
				<tr>
					<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">大分類</font></td>
					<td height="24px" COLSPAN="3" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" name="selDaibunrui" style="HEIGHT: 20px; WIDTH: 160px" 
						onchange="csChgThirdListValue(frmKakunin.selChubunrui,frmKakunin.hidKigyoCd.selectedIndex,this.selectedIndex,null,false,true,true,jChubunrui,jChubunruiNm,jChubunruiCnt)">
						</select>
						<input type="hidden" name="hidDaibunruiNm" ></td>   
				</tr>
				<tr>
					<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">中分類</font></td>
					<td height="24px" COLSPAN="3" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" name="selChubunrui" style="HEIGHT: 20px; WIDTH: 160px">
						</select>
						<input type="hidden" name="hidChubunruiNm" ></td>   
				</tr>
<%  end if	%>
				<tr>
					<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">取扱開始日</font></td>
<%					if cint(agintPhase)<>2 and cint(agintPhase)<>3 and cint(agintPhase)<>10 then %>
						<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
<%					else%>
						<td height="24px" COLSPAN="3" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
<%					end if%>
<%						if ( agstrToriFrom = "") or (isNull(agstrToriFrom) = true) then 
							agstrToriFrom = agintNowDate
						end if	%>					
					<%'年Fromセット
						if left(agstrToriFrom,4) = "9999" then
							apstrTemp = ""
						else
							apstrTemp = left(agstrToriFrom,4)
						end if%>
						
						<input type="4" maxlength="4" name="selToriFromYear" style="text-align:right;HEIGHT: 20px; WIDTH: 55px"
							value="<%=apstrTemp%>">年
			
					<%'月Fromセット%>
						<select size="1" name="selToriFromMonth" style="HEIGHT: 20px; WIDTH: 40px">
<%						for Idx = 1 to  12
							if int(Idx) = cint(mid(agstrToriFrom,6,2)) then	%>
								<option value="<%=right("00" & Idx,2)%>" selected><%=Idx%></option>
<%							else	%>
								<option value="<%=right("00" & Idx,2)%>"><%=Idx%></option>
<%							end if			
						next	%>
						</select>月
			
					<%'日Fromセット%>
						<select size="1" name="selToriFromDay" style="HEIGHT: 20px; WIDTH: 40px">
<%						for Idx = 1 to  31
							if cint(Idx) = cint(right(agstrToriFrom,2)) then	%>
								<option value="<%=right("00" & Idx,2)%>" selected><%=Idx%></option>
<%							else	%>
								<option value="<%=right("00" & Idx,2)%>"><%=Idx%></option>
<%							end if			
						next	%>
						</select>日
						<input type="hidden" name="hidToriFrom" value=<%=agstrToriFrom%>></td>
<%					'新規登録以外、企業取扱開始日表示%>				
<%					if cint(agintPhase)<>2 and cint(agintPhase)<>3 and cint(agintPhase)<>4 and cint(agintPhase)<>10 then %>
						<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
							<font color="white">企業取扱開始日</font></td>
						<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" align ="center"><%=agstrKToriFrom%>&nbsp;
							<input type="hidden" name="hidKToriFrom" value=<%=agstrKToriFrom%>></td>
<%					end if%>
				</tr>
				<tr>
					<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">取扱終了日</font></td>
<%					if cint(agintPhase)<>2 and cint(agintPhase)<>3 and cint(agintPhase)<>10 then %>
						<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
<%					else%>
						<td height="24px" COLSPAN="3" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
<%					end if%>					
					<%	if (agstrToriTo = "") or (isNull(agstrToriTo) = true) then 
							agstrToriTo = "9999/99/99"
						end if

						'年Fromセット
						if left(agstrToriTo,4) = "9999" then
							apstrTemp = ""
						else
							apstrTemp = left(agstrToriTo,4)
						end if%>
						<input type="4" maxlength="4" name="selToriToYear" style="text-align:right; HEIGHT: 20px; WIDTH: 55px"
							value="<%=apstrTemp%>">年
			
					<%'月Fromセット%>
						<select size="1" name="selToriToMonth" style="HEIGHT: 20px; WIDTH: 40px">
<%						if ( mid(agstrToriTo,6,2) = "99") then	%> 
							<option value="99" selected>  </option>
<%						else	%>
							<option value="99">  </option>
<%						end if	%>					
<%						for Idx = 1 to  12
							if int(Idx) = cint(mid(agstrToriTo,6,2)) then	%>
								<option value="<%=right("00" & Idx,2)%>" selected><%=Idx%></option>
<%							else	%>
								<option value="<%=right("00" & Idx,2)%>"><%=Idx%></option>
<%							end if			
						next	%>
						</select>月
			
					<%'日Fromセット%>
						<select size="1" name="selToriToDay" style="HEIGHT: 20px; WIDTH: 40px">
<%						if ( right(agstrToriTo,2) = "99") then	%> 
							<option value="99" selected>  </option>
<%						else	%>
							<option value="99">  </option>
<%						end if	%>					
<%						for Idx = 1 to  31
							if cint(Idx) = cint(right(agstrToriTo,2)) then	%>
								<option value="<%=right("00" & Idx,2)%>" selected><%=Idx%></option>
<%							else	%>
								<option value="<%=right("00" & Idx,2)%>"><%=Idx%></option>
<%							end if			
						next	%>
						</select>日
						<input type="hidden" name="hidToriTo" value=<%=agstrToriTo%>></td>
<%					'新規登録以外、企業取扱終了日表示%>					
<%					if cint(agintPhase)<>2 and cint(agintPhase)<>3 and cint(agintPhase)<>4 and cint(agintPhase)<>10 then %>
						<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
							<font color="white">企業取扱終了日</font></td>
						<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" align ="center">
						<% Dim workKToriTo
						   if agstrKToriTo <> "" and agstrKToriTo <> "9999/99/99" Then
								workKToriTo = agstrKToriTo
						   end if%><%=workKToriTo%>&nbsp;
						   <input type="hidden" name="hidKToriTo" value=<%=agstrKToriTo%>></td>
<%					end if%>
				</tr>
				<tr>
					<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">単価単位</font></td>
					<td height="24px" COLSPAN="3" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" name="selTanTani" style="HEIGHT: 20px; WIDTH: 160px">
<%						Idx = 0
						Do until Idx > ubound(agstrTaniData,2)
							if clng(agstrTaniData(0,Idx)) = clng(agstrTanTani) then %>
								<option value="<%=agstrTaniData(0,Idx)%>" selected><%=agstrTaniData(1,Idx)%></option>
<%							else %>
								<option value="<%=agstrTaniData(0,Idx)%>"><%=agstrTaniData(1,Idx)%></option>
<%							end if 
							Idx = Idx + 1
						loop %>
						</select></td>   
				</tr>
				<tr>
					<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">発注単位</font></td>
					<td height="24px" COLSPAN="3" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" name="selHacyuTani" style="HEIGHT: 20px; WIDTH: 160px">
<%						Idx = 0
						Do until Idx > ubound(agstrTaniData,2)
							if clng(agstrTaniData(0,Idx)) = clng(agstrHacyuTani) then %>
								<option value="<%=agstrTaniData(0,Idx)%>" selected><%=agstrTaniData(1,Idx)%></option>
<%							else %>
								<option value="<%=agstrTaniData(0,Idx)%>"><%=agstrTaniData(1,Idx)%></option>
<%							end if 
							Idx = Idx + 1
						loop %>
						</select></td>   
				</tr>
				<tr>
					<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">発注入数</font></td>
					<td height="24px" COLSPAN="3" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<nobr>
						<input name="txtHacyuIri" maxlength="10" value="<% = agstrHacyuIri %>" style="width: 100;height: 20px;text-align:right">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">   
						</nobr></td>
				</tr>
				<tr>
					<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">消費税区分</font></td>
					<td height="24px" COLSPAN="3" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" name="selSZeiKbn" style="HEIGHT: 20px; WIDTH: 160px">
<%  						if clng(agstrSZeiKbn) = 0 then %>
								<option value="0" selected>外税</option>
<%							else %>
								<option value="0">外税</option>
<%							end if 
	  						if clng(agstrSZeiKbn) = 1 then %>
								<option value="1" selected>内税</option>
<%							else %>
								<option value="1">内税</option>
<%							end if 
	  						if clng(agstrSZeiKbn) = 2 then %>
								<option value="2" selected>非課税</option>
<%							else %>
								<option value="2">非課税</option>
<%							end if %>
						</select></td>   
				</tr>
				<tr>
					<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">発注区分</font></td>
					<td height="24px" COLSPAN="3" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" name="selHacyuKbn" style="HEIGHT: 20px; WIDTH: 160px">
<%  						if clng(agstrHacyuKbn) = 0 then %>
								<option value="0" selected>通常</option>
<%							else %>
								<option value="0">通常</option>
<%							end if 
	  						if clng(agstrHacyuKbn) = 1 then %>
								<option value="1" selected>二次店発注</option>
<%							else %>
								<option value="1">二次店発注</option>
<%							end if %>
						</select></td>   
				<tr>
					<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">物流区分</font></td>
					<td height="24px" COLSPAN="3" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" name="selButuKbn" style="HEIGHT: 20px; WIDTH: 160px">
<%  						if clng(agstrButuKbn) = 0 then %>
								<option value="0" selected>直送</option>
<%							else %>
								<option value="0">直送</option>
<%							end if 
	  						if clng(agstrButuKbn) = 1 then %>
								<option value="1" selected>一括物流</option>
<%							else %>
								<option value="1">一括物流</option>
<%							end if 
	  						if clng(agstrButuKbn) = 2 then %>
								<option value="2" selected>共同配送</option>
<%							else %>
								<option value="2">共同配送</option>
<%							end if %>
						</select></td> 
<%	'追加 2001/11/02 Rev 1.1.0 by yamamura --s %>  
				<tr>
					<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">諸口区分</font></td>
					<td height="24px" COLSPAN="3" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<%if xFlg = 0 then  '新規・複写登録%>
							<select size="1" name="selSyokuti" style="HEIGHT: 20px; WIDTH: 120px" 
								onchange="if (this.value==1){selSoubahin.selectedIndex=0;
																selSoubahin.disabled=true;}
															else{selSoubahin.value=0;
																selSoubahin.disabled=false;}">
	<%  						if cint(agintSyokutiKbn) = 0 then %>
									<option value="0" selected></option>
	<%							else %>
									<option value="0"></option>
	<%							end if %>
		  						<%if cint(agintSyokutiKbn) = 1 then %>
									<option value="1" selected>諸口</option>
	<%							else %>
									<option value="1">諸口</option>
	<%							end if %>
							</select>
						<%else				'明細%>
							<%if cint(agintSyokutikbn) = 0 then%>
								<input type=hidden name="selSyokuti" value="0">
							<%else%>
								諸口
								<input type=hidden name="selSyokuti" value="1">
							<%end if%>
						<%end if%>
						</td>
				<tr>
					<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">相場品区分</font></td>
					<td height="24px" COLSPAN="3" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
							<%if cint(agintSyokutikbn) = 1 then%>
								<select size="1" name="selSoubahin" style="HEIGHT: 20px; WIDTH: 120px" disabled>
								<option value="0" selected></option>
							<!--<option value="1">相場品(通常)</option>-->
								<option value="2">相場品</option>
							<%else%>
								<select size="1" name="selSoubahin" style="HEIGHT: 20px; WIDTH: 120px">
								<%if clng(agintSoubaKbn) = 0 then %>
									<option value="0" selected></option>
	<%							else %>
									<option value="0"></option>
	<%							end if %>
	<!--
	<%	  						if clng(agintSoubaKbn) = 1 then %>
									<option value="1" selected>相場品(通常)</option>
	<%							else %>
									<option value="1">相場品(通常)</option>
	<%							end if %>
    -->
	<%	  						if clng(agintSoubaKbn) = 2 then %>
									<option value="2" selected>相場品</option>
	<%							else %>
									<option value="2">相場品</option>
	<%							end if %>
							<%end if%>
						</select></td>   
				</tr>
				<tr>
					<td width="120px" height=24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">配送パターン</font>
					</td>
					<td nowrap height="24px" COLSPAN="3" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" name="selHaiso" style="HEIGHT:20px; WIDTH: 200px">
							<% Call csMakeList(agstrHaisoData,1,2,agstrHaisoCd,false,aglngHaisoCount) %>
						</select>
						<input type="hidden" name="hidHaisoNM" value="">
					</td>
				</tr>
<%	'追加 2001/11/02 Rev 1.1.0 by yamamura --e %>  
<%	'add-sta 2008/12/16 FDB項目追加 T.Yamamura %>  

		<%if trim(agintFDBKbn) = "1" then%>
				<%'■Rev9.10.20■%>
	            <tr>
		            <td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			            <font color="white">商品情報管理区分</font>
			        </td>
			        <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>"  COLSPAN="3">
			        <%'**商品情報登録からの遷移時**%>
			        <%If Cstr(Request("hidShohinFLG")) = "1" Then%>
						<input type="radio" value="1" name="Shohinkbn" style="width:30px;" disabled onclick="apDisableKanrenShokzai(1)" >対象外
						<input type="radio" value="0" name="Shohinkbn" style="width:30px;" disabled onclick="apDisableKanrenShokzai(0)" checked>対象			        
			        <%'**業者企業食材ﾏｽﾀ or 取扱商品ﾏｽﾀからの遷移時**%>
			        <%Else%>
						<%if agstrShohinkbn = "1" then%>						
							<input type="radio" value="1" name="Shohinkbn" style="width:30px;" onclick="apDisableKanrenShokzai(1)" checked>対象外
							<input type="radio" value="0" name="Shohinkbn" style="width:30px;" onclick="apDisableKanrenShokzai(0)" >対象
						<%else%>
							<input type="radio" value="1" name="Shohinkbn" style="width:30px;" onclick="apDisableKanrenShokzai(1)" >対象外
							<input type="radio" value="0" name="Shohinkbn" style="width:30px;" onclick="apDisableKanrenShokzai(0)" checked>対象
						<%end if%>
			        <%End If%>
			        </td>
			    </tr>
			    <%'■By seike■%>
	            <tr>
		            <td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>" rowspan="2">
			            <font color="white">関連商品情報</font></td>
				    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>"  COLSPAN="3">
					    <input type='text' name='txtShohinName' style='width:276px;height:22px;text-align:left;border:none;background-color:transparent;' 
					    value='<%=agstrFDBName%>' maxlength="30" READONLY>
					    <%'■Rev9.10.20■%>
				        <%if agstrShohinkbn = "1" or Cstr(Request("hidShohinFLG")) = "1" then%>	<%'商品情報管理区分or商品情報登録遷移時Disabled%>
				        <input type="button" value="食材選択" style="Width:95px;" name="btnSiireSearch" disabled onclick="apOpenFDBKanren('<%=agstrGyosyaCd%>','<%=agstrKigyoCd%>','<%=agstrGSyokuzaiCd%>','<%=agstrGSyokuzaiNm%>');">
				        <%else%>
				        <input type="button" value="食材選択" style="Width:95px;" name="btnSiireSearch" onclick="apOpenFDBKanren('<%=agstrGyosyaCd%>','<%=agstrKigyoCd%>','<%=agstrGSyokuzaiCd%>','<%=agstrGSyokuzaiNm%>');">
				        <%end if%>				
					
				        <%'■by Seike■%>
						<input type="hidden" name="hidShohinName" value="<%=agstrFDBName%>">
						<input type="hidden" name="hidMakerCd" value="<%=agstrMakerCd%>">
						<input type="hidden" name="hidMakerPCd" value="<%=agstrMakerPriCd%>">
						<input type="hidden" name="hidCoShohin" value="<%=agstrComItemCd%>">
						<input type="hidden" name="hidFDBFLG" value="<%=agstrFDBFLG%>">
						<input type="hidden" name="hidFDBKigyoCd" value="<%=agstrFDBKigyoCd%>">
						<input type="hidden" name="hidShohinFLG" value="<%=Cstr(Request("hidShohinFLG"))%>">
						<% 'add-sta 2009/05/22 Katahira %>
						<input type="hidden" name="hidITFCode" value="<%=agstrITFCd%>">
						<% 'add-end 2008/05/22 Katahira %>
		            </td>
				</tr>
				<tr>
			        <td  nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" COLSPAN="3">
<% 'Edit-Start 初期値変更 Rev 9.5.21 by doi %>
<!--			            <%if ( agstrFDBName <> "" and agstrFDBKigyoCd = "0" ) or Request("rdoKigyo") = 1 then%>
				        <input type="radio" name="rdoKigyo" style="width:30px;" value="0">企業毎
				        <input type="radio" name="rdoKigyo" style="width:30px;" value="1" checked>全企業
				        <%else%>
				        <input type="radio" name="rdoKigyo" style="width:30px;" value="0" checked>企業毎
				        <input type="radio" name="rdoKigyo" style="width:30px;" value="1">全企業
				        <%end if%>
-->
						<%'---Rev 10.8.5-------s%>
						<%'ﾗｼﾞｵﾎﾞﾀﾝが入力されているときは、前回の値を引き継ぐ%>
						<%If Cstr(Request("rdoKigyo")) = "" Then%>
							<%if (agstrFDBName<>"" and agstrFDBKigyoCd="0") or (Trim(agstrFDBName)="" and (Trim(agstrFDBKigyoCd)="" or isnull(agstrFDBKigyoCd))) or Request("rdoKigyo") = 1 then%>
							<input type="radio" name="rdoKigyo" style="width:30px;" value="0">企業毎
							<input type="radio" name="rdoKigyo" style="width:30px;" value="1" checked>全企業
							<%else%>
							<input type="radio" name="rdoKigyo" style="width:30px;" value="0" checked>企業毎
							<input type="radio" name="rdoKigyo" style="width:30px;" value="1">全企業
							<%end if%>
				        <%Else%>
							<%If Cstr(Request("rdoKigyo")) = "1" Then%>
							<input type="radio" name="rdoKigyo" style="width:30px;" value="0">企業毎
							<input type="radio" name="rdoKigyo" style="width:30px;" value="1" checked>全企業
							<%Else%>
							<input type="radio" name="rdoKigyo" style="width:30px;" value="0" checked>企業毎
							<input type="radio" name="rdoKigyo" style="width:30px;" value="1">全企業
							<%End If%>
				        <%End If%>
				        <%'---Rev 10.8.5-------e%>
						
<% 'Edit-End 初期値変更 Rev 9.5.21 by doi %>
				        &emsp;&emsp;&emsp;&emsp;&emsp;&emsp;&emsp;&emsp;&emsp;&emsp;
				        <%'■update by Seike■%>
				        <%if agstrShohinkbn = "1" then%>
				        <input type="button" value="関連削除" style="Width:95px;" name="btnSiireDelete" disabled 
				        <%else%>
				        <input type="button" value="関連削除" style="Width:95px;" name="btnSiireDelete"
				        <%end if%>
				        <%'■update by Seike■%>
					     onclick="apClearKanrenShokzai();">
		            </td>
                </tr>
<%	'add-sta 2009/10/20 FDB項目追加 T.Yamamura %>
        <%else%>
        <input type="hidden" value="0" name="Shohinkbn">
<%	'add-end 2009/10/20 FDB項目追加 T.Yamamura %>
        <%end if%>
        
<%	'add-end 2008/12/16 FDB項目追加 T.Yamamura %>             
<%
end sub%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/13 Ver 001 版数を001とする  by 山村
'*            : 2005/07/25 Rev5.7.25 配送パターン追加対応 by 安倍
'*            : Rev 13.5.10 未承認食材のオーダーブック登録対応 by 佐藤
'************************************************************************
Dim apstrMsg
Dim apstrEnable
Dim apstrMsg_orderbook

	

	select case apintMsgCd
	case 1
		apstrMsg = "企業が選択されていません"
	case 2
		apstrMsg = "単位マスタが設定されていません"
	case 3
		apstrMsg = "仕入先マスタが設定されていません"
	case 4
		apstrMsg = "登録が終了しました"
	case 5
		apstrMsg = "削除が終了しました"
	case 6
		apstrMsg = "更新が終了しました"
	Case 7
		apstrMsg = "仕入先配送パターンマスタが設定されていません"
	case 99
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select	
	
	apstrEnable = ""
	apstrMsg_orderbook = ""
	
	'2013/05/10 add sato
	'企業食材コードが入力されていない場合はオーダーブックマスタ(食材指定)ボタンを無効にする
	if (agstrKSyokuzaiCd = "") then
		apstrEnable = "disabled"
		apstrMsg_orderbook = "※企業食材コード未登録時はオーダーブック登録出来ません"
	
	else
		'企業仕入先マスタにデータが無い場合もオーダーブックマスタ(食材指定)ボタンは無効にする
			if afChkKigyoCd = false then
				apstrEnable = "disabled"
				apstrMsg_orderbook = "※企業CD：" & agstrKigyoCd & "は企業仕入先マスタに登録されていない為、オーダーブック登録出来ません"
			end if

	end if
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>

<%
	if Request("submitFlg")="1" and apintMsgCd=6 then
%>
	<body onload="parent.opener.asListSubmit();" OnUnLoad="apSubWindowChkOrder();">
<%
	else
%>
	<body OnUnLoad="apSubWindowChkOrder();">
<%
	end if
%>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
<%
	if apintMsgCd=3 then
%>
				<form action="meisai.asp" method="post" target="_self" id="form1" name="form1">
					<input type="hidden" name="hidPhase" value="3">
					<input type="hidden" name="txtGroupCd" value="<% = agintGroupCd %>">
					<input type="hidden" name="selGyotaiCd" value="<% = agintGyotaiCd %>">
					<input type="hidden" name="hidGroupNm" value="<% = agstrGroupNm %>">
					<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1">
				</form>
				
<%	'2013/05/10 add sato
	elseif (apintMsgCd = 4 or apintMsgCd = 6) then 
%>
				<form action="meisai.asp" method="post" name="frmKakunin" target="_self" onsubmit="return false">
					<input type="button" value="オーダーブックマスタ(食材指定)へ" <% = apstrEnable %>
					style="HEIGHT: 25px; WIDTH: 200px" onclick="apOpenOrderBookM('<% = agstrKSyokuzaiCd %>','<% = agstrKSyokuzaiNm %>','<% = agstrKigyoCd %>');" name="btnOrderBook">
	<% if apstrMsg_orderbook <> "" then%>	
				<br><font color="red"><strong><%=apstrMsg_orderbook%></strong></font>
	<% end if%>	
				</form>
<%
	end if
%>
				</center></td></tr>
		</table>
	</body>
	
	</html>
	<% 

End sub

function asChkSyokuchi()
'************************************************************************
'*  関数名　　: function asChkSyokuchi() 
'*  版数　　　: 001
'*  機能概要　: 諸口の重複チェック
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: データベース接続後のみ有効
'*  更新履歴　: 2001/12/12 Ver 001 版数を001とする  by 宮城
'*			  : 2010/08/05 Rev 10.8.5 ｴﾗｰ時ﾛｸﾞを追加　by 神田
'************************************************************************
Dim apstrsql 

	agstrGSM = ""
	asChkSyokuchi = false
	asChkSyokuchi = true
	
	exit function
	
	if Request("selDaibunrui")<>"NOSELECT" then 
		apstrsql = "select 企業CD,業者食材名称 from M_業者企業食材"
		apstrsql = apstrsql & " where 業者CD = " & Request("hidGyosyaCd") & ""
		apstrsql = apstrsql & " AND 企業CD = " & Request("hidKigyoCd")  &""
		apstrsql = apstrsql & " AND 諸口区分 = 1"
		apstrsql = apstrsql & " AND 大分類CD = " & Request("selDaibunrui")
		apstrsql = apstrsql & " AND 業者食材CD <> '" & Request("hidGSyokuzaiCd") & "'"
		objRS.Open apstrsql,objConn
		If err <> 0 Then
			Call csOutputLogTxt(Err.Number, "asChkSyokuchi(meisai.asp):" & Err.Description & "【SQL】" & apstrsql, "Error", "gmf210")
			Call asDisplayMsg(99)
			Exit Function
		End If
		
		if objRS.EOF = false then
			agstrGSM = objRS("業者食材名称")
			objRS.close
			exit function
		end if
		objRS.close
	end if
	asChkSyokuchi = true
	
end function

function asSoubahinShiyou()
'************************************************************************
'*  関数名　　: function asSoubahinShiyou() 
'*  版数　　　: 001
'*  機能概要　: 相場品使用区分チェック
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: データベース接続後のみ有効
'*  更新履歴　: 2001/12/14 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apstrsql 

	agstrGSM = ""
	asSoubahinShiyou = false
	apstrsql = "select 相場品使用区分 from M_企業仕入先 "
	apstrsql = apstrsql & " where 仕入先CD = " & Request("hidGyosyaCd") & ""
	apstrsql = apstrsql & " AND 企業CD = " & Request("hidKigyoCd") 
	
	objRS.Open apstrsql,objConn
	
	If err <> 0 Then
		Call csOutputLogTxt(Err.Number, "asSoubahinShiyou(meisai.asp):" & Err.Description & "【SQL】" & apstrsql, "Error", "gmf210")
		Call asDisplayMsg(99)
		Exit Function
	End If
	
	if objRS.EOF then
		'agstrGSM = "企業仕入先マスタが他のユーザにより削除されています"
		'objRS.close
		'exit function
	else
		if cint(objRS("相場品使用区分")) = 0 then
			agstrGSM = "相場品使用区分が「使用不可」のため「相場品」の登録はできません"
			objRS.close
			exit function
		end if
	end if
	objRS.close
	asSoubahinShiyou = true
end function
%>

<%
Function afGetHaisoData(apintType)
'************************************************************************
'*  関数名　　: Function afGetHaisoData() 
'*  版数　　　: 001
'*  機能概要　: 配送パターンデータ取得
'*  引数　　　: apintType: != 0 and != 1	新規登録処理時
'*            : apintType: == 0 or == 1 	更新/削除処理時
'*  戻り値　　: true: 正常, false: 異常
'*  備考　　　:
'*  更新履歴　: 2005/07/25 Rev5.7.25 新規作成 by 安倍
'************************************************************************
	Dim xSql

	afGetHaisoData = false

	' データ取得用クエリを作成
	xSql = " SELECT M_企業.企業CD "
	xSql = xSql & ", M_仕入先配送パターン.配送パターンCD "
	xSql = xSql & ", M_仕入先配送パターン.配送パターン名称 "
	xSql = xSql & " FROM M_仕入先配送パターン "
	xSql = xSql & " INNER JOIN M_企業 ON "
	xSql = xSql & " M_企業.企業CD = M_仕入先配送パターン.企業CD "
	xSql = xSql & " WHERE M_仕入先配送パターン.仕入先CD = " & agstrGyosyaCd
	If apintType = 0 Or apintType = 1 Then
		xSql = xSql & " AND M_仕入先配送パターン.企業CD = " & agstrKigyoCd
	End If
	xSql = xSql & " UNION ( SELECT 企業CD, 0, '基本配送' "
	xSql = xSql & " FROM M_企業選択 "
	xSql = xSql & " WHERE M_企業選択.仕入先CD = " & agstrGyosyaCd 
	If apintType = 0 Or apintType = 1 Then
		xSql = xSql & " AND M_企業選択.企業CD = " & agstrKigyoCd & ") "
	Else
		xSql = xSql & ") "
	End If
	xSql = xSql & " ORDER BY M_企業.企業CD ASC, "
	xSql = xSql & " M_仕入先配送パターン.配送パターンCD ASC "

	' 検索データを取得
	agintHaisoResult = cfMkArraySearchData(xSql, aglngHaisoCount, agstrHaisoData, true)

	Select Case agintHaisoResult
		Case SQL_DATA_NONE, SQL_DATA_DEL
			' データ無し時
			Call asDisplayMsg(7)
			Exit Function
		Case SQL_NG
			' DBエラー時
			Call csOutputLogTxt(Err.Number, "afGetHaisoData(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmf210")
			Call asDisplayMsg(99)
			Exit Function
	End Select

	afGetHaisoData = true
End Function

Sub asCreateHaisoList()
'************************************************************************
'*  関数名　　: Sub asCreateHaisoList()
'*  版数　　　: 001
'*  機能概要　: 配送パターンリストと企業リストを親子関係にする
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/07/25 Rev5.7.25 新規作成 by 安倍
'************************************************************************
	' 子リストボックスVALUE JavaScript格納配列名を設定
	cgstrSecondValueNm = "valHaiso"
	' 子リストボックスTEXT JavaScript格納配列名を設定
	cgstrSecondTextNm  = "txtHaiso"
	' 子リストボックスCOUNT JavaScript格納配列名を設定
	cgstrSecondCountNm = "cntHaiso"

	Call csChgSecondListValue

	' 企業CDリストを親に設定
	Call csMoveArray(agstrKigyoData, cgintFirst)
	' 配送パターンCDリストを子に設定
	Call csMoveArray(agstrHaisoData, cgintSecond)
	' 親子関係を作成
	Call csMakeSecondArray(agintHaisoResult, aglntKigyoCnt, 0, 0, 1, 2)
End Sub
%>

<%
Function delShohinKanren()
'************************************************************************
'*  関数名　　: delShohinKanren
'*  版数　　　: 001
'*  機能概要　: M_FDB商品関連削除処理
'*  引数　　　: 無し
'*  戻り値　　: true: 正常, false: 異常
'*  備考　　　:
'*  更新履歴　: 2008/12/17 Rev8.12.17 新規作成 by 安倍
'*			  : 2010/08/05 Rev10.8.5 削除条件変更　by 神田
'************************************************************************
	Dim xSql
    Dim apintType
    Dim agintShohinKanren
    Dim aglngShohinKanrenCnt
    Dim agstrShohinKanrenTbl
    Dim xDelFlg
    Dim xCnt
    Dim xData()
    
	delShohinKanren = false
	
	xSql = "SELECT 業者CD FROM M_FDB商品関連 "
	xSql = 	xSql & " WHERE 業者CD = " & agstrGyosyaCd 
'	xSql = 	xSql & " AND 企業CD = " & agstrKigyoCd 
	xSql = 	xSql & " AND 業者食材CD = '" & agstrGSyokuzaiCd & "'"

    objRS.Open xSql,objConn
	If err <> 0 Then
		Call csOutputLogTxt(Err.Number, "delShohinKanren(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmf210")
		Call asDisplayMsg(99)
		Exit Function
	End If
	
	' 検索データを取得
	if objRS.EOF = false then
	    objRS.Close

	    xSql = "DELETE FROM M_FDB商品関連 "
	    xSql = 	xSql & " WHERE 業者CD = " & agstrGyosyaCd 
	    xSql = 	xSql & " AND 企業CD = " & agstrKigyoCd 
	    xSql = 	xSql & " AND 業者食材CD = '" & agstrGSyokuzaiCd & "'"
	
	    objConn.execute xSql
	    if err <> 0 then
'	        'エラー
'	        objConn.RollbackTrans  
			' DBエラー時
			Call csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			Call asDisplayMsg(99)
			Exit Function
		else
			Call csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	    end if
	    
'---Rev 10.8.5-------s
		'M_業者企業食材のﾃﾞｰﾀ存在ﾁｪｯｸ
		xSql = ""
		xSql = xSql & " SELECT 企業CD FROM M_業者企業食材"
		xSql = xSql & " WHERE 業者CD = " & agstrGyosyaCd
		xSql = xSql & " AND 業者食材CD = '" & agstrGSyokuzaiCd & "'"
		Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
'''		Case SQL_DATA_NONE
'''			Call asDisplayMsg(3)
'''			Exit Function
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afGetFDBKbn(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmf210")
			Call asDisplayMsg(99)
			Exit Function
		Case SQL_DATA_NONE
'''			'業者企業食材に1件のみﾃﾞｰﾀ有
'''			If Cint(xCnt) = 0 Then
			'商品関連[企業CD=0(全企業)]のﾃﾞｰﾀを削除
			xSql = ""
			xSql = xSql & " DELETE FROM M_FDB商品関連"
			xSql = xSql & " WHERE 業者CD = " & agstrGyosyaCd
			xSql = xSql & " AND 業者食材CD = '" & agstrGSyokuzaiCd & "'"
			xSql = xSql & " AND 企業CD = 0"
		    objConn.execute xSql,xCnt
		    If err <> 0 Then
				'ｴﾗｰ時
				Call csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				Call asDisplayMsg(99)
				Exit Function
			Else
				'削除成功
				Call csInsLog(1,xSql,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			End If
'''			End If
		End Select		
'---Rev 10.8.5-------e
	
	end if

	delShohinKanren = true

End Function
%>

<%
Function afGetData_ToriShohin()
'************************************************************************
'*  関数名　　: Function afGetData_ToriShohin()
'*  版数　　　: 001
'*  機能概要　: 取扱商品ﾏｽﾀ(gmfh10)遷移時・ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: True :ﾃﾞｰﾀ取得成功
'*			  : False:ﾃﾞｰﾀ取得失敗
'*  備考　　　:
'*  更新履歴　: 2010/08/09 Rev 10.8.9 新規作成  by 神田
'************************************************************************
	Dim xSql	'SQL文
	Dim xResult	'結果ﾌﾗｸﾞ
	Dim xCnt	'ﾃﾞｰﾀ総数
	Dim xData()	'取得ﾃﾞｰﾀ
	
	afGetData_ToriShohin = False
	
	'■■M_業者食材からﾃﾞｰﾀ取得■■
	xSql = ""
	xSql = xSql & " SELECT 業者食材CD,"
	xSql = xSql & "        業者食材名称,"
	xSql = xSql & "        業者食材ｶﾅ名称,"
	xSql = xSql & "        規格,"
	xSql = xSql & "        規格ｶﾅ名称,"
	xSql = xSql & "        取扱開始日,"
	xSql = xSql & "        取扱終了日,"
	xSql = xSql & "        単価単位,"
	xSql = xSql & "        発注単位,"
	xSql = xSql & "        発注入数,"
	xSql = xSql & "        消費税区分,"
	xSql = xSql & "        発注区分,"
	xSql = xSql & "        物流区分,"
	xSql = xSql & "        諸口区分,"
	xSql = xSql & "        商品情報管理区分"
	xSql = xSql & " FROM M_業者食材"
	xSql = xSql & " WHERE 業者CD = " & Cint(Request("hidGyosyaCd"))
	xSql = xSql & " AND	業者食材CD = '" & Cstr(Request("hidGSyokuzaiCd")) & "'"
	
	xResult = cfMkArraySearchData(xSql,xCnt,xData,True)
	
	If xResult = SQL_NG Then	'エラー時
		Call csOutputLogTxt(Err.Number, "afGetData_ToriShohin(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmf210")
		Call asDisplayMsg(99)
		Exit Function	
	End If
	
	If xResult = SQL_SUCCESS Then
		'ﾃﾞｰﾀｾｯﾄ
		agstrGSyokuzaiCd	= xData(0,0)	'業者食材ｺｰﾄﾞ
		agstrGSyokuzaiNm	= xData(1,0)	'業者食材名称
		agstrGSyokuzaiNmk	= xData(2,0)	'業者食材ｶﾅ名称
		agstrKikaku			= xData(3,0)	'規格
		agstrKikakuNmk		= xData(4,0)	'規格ｶﾅ名称
		agstrToriFrom		= xData(5,0)	'取扱開始日
		agstrToriTo			= xData(6,0)	'取扱終了日
		agstrTanTani		= xData(7,0)	'単価単位
		agstrHacyuTani		= xData(8,0)	'発注単位
		agstrHacyuIri		= Formatnumber(xData(9,0),3,-1,0,0)'発注入数
		agstrSZeiKbn		= xData(10,0)	'消費税区分
		agstrHacyuKbn		= xData(11,0)	'発注区分
		agstrButuKbn		= xData(12,0)	'物流区分
		agintSyokutiKbn		= xData(13,0)	'諸口区分	
		agstrShohinkbn		= xData(14,0)	'商品情報管理区分
	End If
	
	'■■商品情報ﾃﾞｰﾀを取得■■
	xSql = ""
	xSql = xSql & " SELECT M_FDB商品情報_商品基本他.商品名・長,"
	xSql = xSql & "        M_FDB商品関連.ﾒｰｶｰｺｰﾄﾞ,"
	xSql = xSql & "        M_FDB商品関連.ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ,"
	xSql = xSql & "        M_FDB商品関連.共通商品ｺｰﾄﾞ,"
	xSql = xSql & "        M_FDB商品関連.FDBFLG,"
	xSql = xSql & "        M_FDB商品関連.ITFｺｰﾄﾞ"
	xSql = xSql & " FROM M_FDB商品関連"
	xSql = xSql & " INNER JOIN M_FDB商品情報_商品基本他"
	xSql = xSql & " ON M_FDB商品情報_商品基本他.業者CD = (CASE WHEN M_FDB商品関連.FDBFLG = 1 THEN 0"
	xSql = xSql & "											ELSE M_FDB商品関連.業者CD END)"
	xSql = xSql & " AND M_FDB商品情報_商品基本他.ﾒｰｶｰｺｰﾄﾞ = M_FDB商品関連.ﾒｰｶｰｺｰﾄﾞ"
	xSql = xSql & " AND M_FDB商品情報_商品基本他.ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ = M_FDB商品関連.ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ"
	xSql = xSql & " AND M_FDB商品情報_商品基本他.共通商品ｺｰﾄﾞ = M_FDB商品関連.共通商品ｺｰﾄﾞ"
	xSql = xSql & " WHERE M_FDB商品関連.業者CD = " & Cint(Request("hidGyosyaCd"))
	xSql = xSql & " AND M_FDB商品関連.企業CD = 0"
	xSql = xSql & " AND M_FDB商品関連.業者食材CD = '" & Cstr(Request("hidGSyokuzaiCd")) & "'"
	
	xResult = cfMkArraySearchData(xSql,xCnt,xData,True)

	If xResult = SQL_NG Then	'エラー時
		Call csOutputLogTxt(Err.Number, "afGetData_ToriShohin(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmf210")
		Call asDisplayMsg(99)
		Exit Function	
	End If
	
	If xResult = SQL_SUCCESS Then
		'ﾃﾞｰﾀｾｯﾄ	
		agstrFDBName	= xData(0,0)	'関連商品情報
		agstrMakerCd	= xData(1,0)	'ﾒｰｶｰｺｰﾄﾞ
		agstrMakerPriCd	= xData(2,0)	'ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ
		agstrComItemCd	= xData(3,0)	'共通商品ｺｰﾄﾞ
		agstrFDBFLG		= xData(4,0)	'FDBFLG
		agstrITFCd		= xData(5,0)	'ITFｺｰﾄﾞ
		agstrFDBKigyoCd	= 0				'FDB企業CD
	End If
	
	afGetData_ToriShohin = True

End Function

function afChkKigyoCd()
'************************************************************************
'*  関数名　　: function afChkKigyoCd() 
'*  版数　　　: 001
'*  機能概要　: 企業仕入先マスタ存在チェック
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev.13.5.15 新規作成 by 佐藤
'************************************************************************
Dim xSql
Dim xTemp

	afChkKigyoCd = false
	
	If objRS.State <> 0 Then
		'閉じていない場合は閉じる
		objRS.Close
	End If	

	
	'企業仕入先マスタ存在チェック
	xSql = ""
	xSql = xSql & " SELECT 'X' "
	xSql = xSql & " FROM M_企業仕入先 "
	xSql = xSql & " WHERE 企業CD = " & agstrKigyoCd
	xSql = xSql & " AND	仕入先CD = " & agstrGyosyaCd
	
	select case cfGetSearchData(xSql,xTemp,false)
	case SQL_NG
	'エラー
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		exit function
	end select
	
	afChkKigyoCd = true

End function
%>
