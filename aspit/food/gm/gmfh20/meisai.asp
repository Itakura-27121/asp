<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2010/08/26 Ver 001 版数を001とする  by 神田
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<!--#INCLUDE FILE="const.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=MASTER_STYLESHEET%>">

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

//フォーカスセット
//jKigyoCnt:[新規時]新規の企業数Or[修正時]全企業数 , jKoshinKbn:更新区分
function asjSet_Focus(jKigyoCnt,jKoshinKbn)
{
	if (jKoshinKbn==0){	//新規の場合
		if (jKigyoCnt==1){
			document.frmMeisai.txtKShokuzaiCd.focus();
		}else{
			document.frmMeisai.txtKShokuzaiCd[0].focus();
		}	
	}else{	//修正の場合
		if (jKigyoCnt==1){
			document.frmMeisai.txtKShokuzaiNm.focus();
		}else{
			document.frmMeisai.txtKShokuzaiNm[0].focus();
		}	
	} 
}

//検索ﾎﾞﾀﾝ非活性,活性化
//jMode(0:非活性 1:活性化)
function asjKensakuBtn(jMode)
{
	if (jMode==0){
		parent.fraCommand.kensakuimg.disabled = true;
		parent.fraCommand.kensakuimg.src="../images/kensakukaishi_disable.gif";
	}else{
		parent.fraCommand.kensakuimg.disabled = false;
		parent.fraCommand.kensakuimg.src="../images/kensakukaishi.gif";
	}
}

//削除する企業をｾｯﾄ
function asjSetDelKigyoCd(jKigyoCd)
{
	document.frmMeisai.hidKigyoCd_Del.value = jKigyoCd;
}

//ﾘｾｯﾄﾎﾞﾀﾝ処理
//jIdx:ｶｳﾝﾀ , jShinCnt:現在位置までの新規企業数 , jKbn:更新区分(0:新規,1:修正) , jKigyoCnt:全企業数
function asjSetRst(jIdx,jShinCnt,jKbn,jKigyoCnt)
{
var jChu
var jChuNm
var jChuCnt
var jIdx2
var jRdoName

	jIdx2 = jIdx + 1
	jChu = eval('jChubunrui_' + jIdx)
	jChuNm = eval('jChubunruiNm_' + jIdx)
	jChuCnt = eval('jChubunruiCnt_' + jIdx)
	
	//全企業数が1の場合
	if (jKigyoCnt==1){
		if (jKbn==0){	//新規の場合
			document.frmMeisai.txtKShokuzaiCd.value = document.frmMeisai.hidRstKShokuzaiCd.value	//企業食材ｺｰﾄﾞ
		}
		document.frmMeisai.txtKShokuzaiNm.value	= document.frmMeisai.hidRstKShokuzaiNm.value		//企業食材名称	
		document.frmMeisai.txtKShokuKana.value	= document.frmMeisai.hidRstKShokuKana.value			//企業食材ｶﾅ名称		
		//大分類ｺｰﾄﾞ
		if (document.frmMeisai.hidRstDaibunrui.value==0){
		document.frmMeisai.selDaibunrui.value	= 'NOSELECT'
		}else{
		document.frmMeisai.selDaibunrui.value	= document.frmMeisai.hidRstDaibunrui.value
		}	
		//中分類ｺｰﾄﾞ
		csChgSecondListValue(frmMeisai.selChubunrui,document.frmMeisai.hidRstDaibunrui.value,document.frmMeisai.hidRstChubunrui.value,true,true,jChu,jChuNm,jChuCnt);
		document.frmMeisai.selHaiso.value			= document.frmMeisai.hidRstHaiso.value			//配送ﾊﾟﾀｰﾝ
		document.frmMeisai.selTankaTani.value		= document.frmMeisai.hidRstTankaTani.value		//単価単位
		document.frmMeisai.selHacchuTani.value		= document.frmMeisai.hidRstHacchuTani.value		//発注単位
		document.frmMeisai.txtHacchuIri.value		= document.frmMeisai.hidRstHacchuIri.value		//発注入数
		document.frmMeisai.selSZeiKbn.value			= document.frmMeisai.hidRstSZeiKbn.value		//消費税区分
		document.frmMeisai.txtNewStartYear.value	= document.frmMeisai.hidRstNewStartYear.value	//新単価開始日(年)
		document.frmMeisai.selNewStartMonth.value	= document.frmMeisai.hidRstNewStartMonth.value	//新単価開始日(月)
		document.frmMeisai.selNewStartDay.value		= document.frmMeisai.hidRstNewStartDay.value	//新単価開始日(日)
		document.frmMeisai.txtHonbuBaika.value		= document.frmMeisai.hidRstHonbuBaika.value		//本部売価
		document.frmMeisai.txtNewHonbuBaika.value	= document.frmMeisai.hidRstNewHonbuBaika.value	//本部新売価
		document.frmMeisai.txtTenpoBaika.value		= document.frmMeisai.hidRstTenpoBaika.value		//店舗売価
		jRdoName = eval('document.frmMeisai.rdoTenpoBaika_' + jIdx2)	//radioﾎﾞﾀﾝ名設定
		jRdoName[document.frmMeisai.hidRstTenpoBaikaKbn.value].checked = true						//店舗売価区分
		document.frmMeisai.txtNewTenpoBaika.value	= document.frmMeisai.hidRstNewTenpoBaika.value	//店舗新売価
		jRdoName = eval('document.frmMeisai.rdoNewTenpoBaika_' + jIdx2)	//radioﾎﾞﾀﾝ名設定
		jRdoName[document.frmMeisai.hidRstNewTenpoBaikaKbn.value].checked = true					//店舗新売価区分
		//ﾌｫｰｶｽｾｯﾄ
		if (jKbn==0){
			document.frmMeisai.txtKShokuzaiCd.focus();	//新規の場合は食材CDにﾌｫｰｶｽｾｯﾄ
		}else{
			document.frmMeisai.txtKShokuzaiNm.focus();	//修正の場合は食材名称にﾌｫｰｶｽｾｯﾄ
		}
	//全企業数が2以上の場合
	}else{
		if (jKbn==0){	//新規の場合
			if (jIdx==(jShinCnt-1)){
				document.frmMeisai.txtKShokuzaiCd[jIdx].value = document.frmMeisai.hidRstKShokuzaiCd[jIdx].value		//企業食材ｺｰﾄﾞ
			}else{
				document.frmMeisai.txtKShokuzaiCd[jShinCnt-1].value = document.frmMeisai.hidRstKShokuzaiCd[jIdx].value	//企業食材ｺｰﾄﾞ
			}
		}
		document.frmMeisai.txtKShokuzaiNm[jIdx].value	= document.frmMeisai.hidRstKShokuzaiNm[jIdx].value		//企業食材名称	
		document.frmMeisai.txtKShokuKana[jIdx].value	= document.frmMeisai.hidRstKShokuKana[jIdx].value		//企業食材ｶﾅ名称
		//大分類ｺｰﾄﾞ
		if (document.frmMeisai.hidRstDaibunrui[jIdx].value==0){
		document.frmMeisai.selDaibunrui[jIdx].value	= 'NOSELECT'
		}else{
		document.frmMeisai.selDaibunrui[jIdx].value	= document.frmMeisai.hidRstDaibunrui[jIdx].value
		}
		//中分類ｺｰﾄﾞ
		csChgSecondListValue(frmMeisai.selChubunrui[jIdx],document.frmMeisai.hidRstDaibunrui[jIdx].value,document.frmMeisai.hidRstChubunrui[jIdx].value,true,true,jChu,jChuNm,jChuCnt);
		document.frmMeisai.selHaiso[jIdx].value			= document.frmMeisai.hidRstHaiso[jIdx].value			//配送ﾊﾟﾀｰﾝ
		document.frmMeisai.selTankaTani[jIdx].value		= document.frmMeisai.hidRstTankaTani[jIdx].value		//単価単位
		document.frmMeisai.selHacchuTani[jIdx].value	= document.frmMeisai.hidRstHacchuTani[jIdx].value		//発注単位
		document.frmMeisai.txtHacchuIri[jIdx].value		= document.frmMeisai.hidRstHacchuIri[jIdx].value		//発注入数
		document.frmMeisai.selSZeiKbn[jIdx].value		= document.frmMeisai.hidRstSZeiKbn[jIdx].value			//消費税区分
		document.frmMeisai.txtNewStartYear[jIdx].value	= document.frmMeisai.hidRstNewStartYear[jIdx].value		//新単価開始日(年)
		document.frmMeisai.selNewStartMonth[jIdx].value	= document.frmMeisai.hidRstNewStartMonth[jIdx].value	//新単価開始日(月)
		document.frmMeisai.selNewStartDay[jIdx].value	= document.frmMeisai.hidRstNewStartDay[jIdx].value		//新単価開始日(日)
		document.frmMeisai.txtHonbuBaika[jIdx].value	= document.frmMeisai.hidRstHonbuBaika[jIdx].value		//本部売価
		document.frmMeisai.txtNewHonbuBaika[jIdx].value	= document.frmMeisai.hidRstNewHonbuBaika[jIdx].value	//本部新売価
		document.frmMeisai.txtTenpoBaika[jIdx].value	= document.frmMeisai.hidRstTenpoBaika[jIdx].value		//店舗売価
		jRdoName = eval('document.frmMeisai.rdoTenpoBaika_' + jIdx2)	//radioﾎﾞﾀﾝ名設定
		jRdoName[document.frmMeisai.hidRstTenpoBaikaKbn[jIdx].value].checked = true								//店舗売価区分
		document.frmMeisai.txtNewTenpoBaika[jIdx].value	= document.frmMeisai.hidRstNewTenpoBaika[jIdx].value	//店舗新売価
		jRdoName = eval('document.frmMeisai.rdoNewTenpoBaika_' + jIdx2)	//radioﾎﾞﾀﾝ名設定
		jRdoName[document.frmMeisai.hidRstNewTenpoBaikaKbn[jIdx].value].checked = true							//店舗新売価区分
		//ﾌｫｰｶｽｾｯﾄ
		if (jKbn==0){
			if (jIdx==(jShinCnt-1)){
				document.frmMeisai.txtKShokuzaiCd[jIdx].focus();
			}else{
				document.frmMeisai.txtKShokuzaiCd[jShinCnt-1].focus();
			}
		}else{
			document.frmMeisai.txtKShokuzaiNm[jIdx].focus();
		}
	}
}

//入力ﾁｪｯｸ
//jShinCnt:全新規企業数 , jKigyoCnt:全企業数
function csjChkKakunin(jShinCnt,jKigyoCnt){
var jYear;
var jMonth;
var jDay;
var jDate1;
var jDate2;
var jHonbuNewBaika;
var jTenpoNewBaika;
var jRdoBaika;
var jRdoNewBaika;
var jIdx;

	//全企業数が1の場合
	if (jKigyoCnt==1){
		//企業食材ｺｰﾄﾞ
		if (jShinCnt==1){
			if (csFuncChkSyokuzaiCd(frmMeisai.txtKShokuzaiCd,'企業食材コード')==false){return false};
		}
		//企業食材名称
		if (csjChkStrBlk(frmMeisai.txtKShokuzaiNm,'企業食材名称',50)==false){return false};
		//企業食材ｶﾅ名称
		if (csjChkStrBlk(frmMeisai.txtKShokuKana,'企業食材カナ名称',50,null,true,true)==false){return false};
		//発注入数
		if (csjChkNumber(frmMeisai.txtHacchuIri,'発注入数',6,3,10,true)==false){return false};
		if (document.frmMeisai.txtHacchuIri.value <= 0){
			alert("発注入数の設定に誤りがあります");
			document.frmMeisai.txtHacchuIri.focus();
			return false;
		}
		//新単価開始日
		csFuncToHankaku(frmMeisai.txtNewStartYear);									//全角⇒半角
		if (csFuncIsNumeric2(frmMeisai.txtNewStartYear,4,0)==false){return false}	//数値チェック

		jYear  = document.frmMeisai.txtNewStartYear.value;
		jMonth = document.frmMeisai.selNewStartMonth.value;
		jDay   = document.frmMeisai.selNewStartDay.value;

		if ((jYear<0)==true){						//ﾏｲﾅｽﾁｪｯｸ
			alert("正しい数値を入力してください");
			document.frmMeisai.txtNewStartYear.focus();
		return false}
		if ((jYear != "") || (jMonth != "99") || (jDay != "99")){
			<% csChkDate "document.frmMeisai.txtNewStartYear", _
				     "document.frmMeisai.selNewStartMonth", _
				     "document.frmMeisai.selNewStartDay" %>
		}
		
		//本部売価
		if (csjChkNumber(frmMeisai.txtHonbuBaika,'本部売価',7,2,10,true)==false){return false};
		if (csjShokuchiCheck_1(frmMeisai.txtHonbuBaika)==false){return false};
		//店舗売価
		if (csjChkNumber(frmMeisai.txtTenpoBaika,'店舗売価',7,2,10,true)==false){return false};
		if (csjShokuchiCheck_2(frmMeisai.txtTenpoBaika,document.frmMeisai.rdoTenpoBaika_1)==false){return false};
			
		jHonbuNewBaika = frmMeisai.txtNewHonbuBaika.value;
		jTenpoNewBaika = frmMeisai.txtNewTenpoBaika.value;
		//新単価開始日・本部新売価・店舗新売価が入力されている場合、ｾﾞﾛﾁｪｯｸを行う
		if ((jYear != "") || (jMonth != "99") || (jDay != "99") || (jHonbuNewBaika != 0) || (jTenpoNewBaika != 0)){
			if ((jYear == "") && (jMonth == "99") && (jDay == "99")){
			alert("日付が設定されていません");
			document.frmMeisai.txtNewStartYear.focus();
			return false;
			}
			//本部新売価
			if (csjChkNumber(frmMeisai.txtNewHonbuBaika,'本部新売価',7,2,10,true)==false){return false};
			if (csjShokuchiCheck_1(frmMeisai.txtNewHonbuBaika)==false){return false};
			//店舗新売価
			if (csjChkNumber(frmMeisai.txtNewTenpoBaika,'店舗新売価',7,2,10,true)==false){return false};
			if (csjShokuchiCheck_2(frmMeisai.txtNewTenpoBaika,document.frmMeisai.rdoNewTenpoBaika_1)==false){return false};
		}else{
			//本部新売価
			if (csjChkNumber(frmMeisai.txtNewHonbuBaika,'本部新売価',7,2,10,false)==false){return false};
			//店舗新売価
			if (csjChkNumber(frmMeisai.txtNewTenpoBaika,'店舗新売価',7,2,10,false)==false){return false};
		}

	//全企業数が2以上の場合
	}else{
		//企業食材ｺｰﾄﾞ
		if (jShinCnt==1){
			if (csFuncChkSyokuzaiCd(frmMeisai.txtKShokuzaiCd,'企業食材コード')==false){return false};
		}
		if (jShinCnt>1){
			for(var i = 0; i < jShinCnt; i++){
				if (csFuncChkSyokuzaiCd(frmMeisai.txtKShokuzaiCd[i],'企業食材コード')==false){return false};
			}
		}
		for (var i = 0; i < jKigyoCnt; i++){
			//企業食材名称
			if (csjChkStrBlk(frmMeisai.txtKShokuzaiNm[i],'企業食材名称',50)==false){return false};
			//企業食材ｶﾅ名称
			if (csjChkStrBlk(frmMeisai.txtKShokuKana[i],'企業食材カナ名称',50,null,true,true)==false){return false};
			//発注入数
			if (csjChkNumber(frmMeisai.txtHacchuIri[i],'発注入数',6,3,10,true)==false){return false};
			if (document.frmMeisai.txtHacchuIri[i].value <= 0){
				alert("発注入数の設定に誤りがあります");
				document.frmMeisai.txtHacchuIri[i].focus();
				return false;
			}
			//新単価開始日
			csFuncToHankaku(frmMeisai.txtNewStartYear[i]);									//全角⇒半角
			if (csFuncIsNumeric2(frmMeisai.txtNewStartYear[i],4,0)==false){return false}	//数値チェック

			jYear  = document.frmMeisai.txtNewStartYear[i].value;
			jMonth = document.frmMeisai.selNewStartMonth[i].value;
			jDay   = document.frmMeisai.selNewStartDay[i].value;
			
			if ((jYear<0)==true){						//ﾏｲﾅｽﾁｪｯｸ
				alert("正しい数値を入力してください");
				document.frmMeisai.txtNewStartYear[i].focus();
			return false}	

			if ((jYear != "") || (jMonth != "99") || (jDay != "99")){
				<% csChkDate "document.frmMeisai.txtNewStartYear[i]", _
					     "document.frmMeisai.selNewStartMonth[i]", _
					     "document.frmMeisai.selNewStartDay[i]" %>
			}
			jIdx = i + 1;
			jRdoBaika    = eval('document.frmMeisai.rdoTenpoBaika_' + jIdx)		//radioﾎﾞﾀﾝ名設定
			jRdoNewBaika = eval('document.frmMeisai.rdoNewTenpoBaika_' + jIdx)	//radioﾎﾞﾀﾝ名設定
			//本部売価
			if (csjChkNumber(frmMeisai.txtHonbuBaika[i],'本部売価',7,2,10,true)==false){return false};
			if (csjShokuchiCheck_1(frmMeisai.txtHonbuBaika[i])==false){return false};
			//店舗売価
			if (csjChkNumber(frmMeisai.txtTenpoBaika[i],'店舗売価',7,2,10,true)==false){return false};
			if (csjShokuchiCheck_2(frmMeisai.txtTenpoBaika[i],jRdoBaika)==false){return false};
			
			jHonbuNewBaika = frmMeisai.txtNewHonbuBaika[i].value;
			jTenpoNewBaika = frmMeisai.txtNewTenpoBaika[i].value;
			//新単価開始日・本部新売価・店舗新売価が入力されている場合、ｾﾞﾛﾁｪｯｸを行う
			if ((jYear != "") || (jMonth != "99") || (jDay != "99") || (jHonbuNewBaika != 0) || (jTenpoNewBaika != 0)){
				if ((jYear == "") && (jMonth == "99") && (jDay == "99")){
				alert("日付が設定されていません");
				document.frmMeisai.txtNewStartYear[i].focus();
				return false;
				}
				//本部新売価
				if (csjChkNumber(frmMeisai.txtNewHonbuBaika[i],'本部新売価',7,2,10,true)==false){return false};
				if (csjShokuchiCheck_1(frmMeisai.txtNewHonbuBaika[i])==false){return false};
				//店舗新売価
				if (csjChkNumber(frmMeisai.txtNewTenpoBaika[i],'店舗新売価',7,2,10,true)==false){return false};
				if (csjShokuchiCheck_2(frmMeisai.txtNewTenpoBaika[i],jRdoNewBaika)==false){return false};
			}else{
				//本部新売価
				if (csjChkNumber(frmMeisai.txtNewHonbuBaika[i],'本部新売価',7,2,10,false)==false){return false};
				//店舗新売価
				if (csjChkNumber(frmMeisai.txtNewTenpoBaika[i],'店舗新売価',7,2,10,false)==false){return false};
			}
		}
	}
	return true;
}

//文字チェック
function csjChkStrBlk(jCtlNm,jMsg,jKeta,jBlnkChk,jToHankaku,jZenChk)
{
	if (jToHankaku==true){csFuncToHankaku(jCtlNm);};			//全角⇒半角
	csFuncChkSQL(jCtlNm);										//シングルクォーテーション削除
	if (jBlnkChk==null || jBlnkChk==true){
		if (csFuncIsBlank(jCtlNm,jMsg)==false){return false};}	//ブランクチェック
	if (csFuncChkLength(jCtlNm,jKeta)==false){return false};	//桁数チェック
	if (jZenChk==true){
		if (csFuncChkZenkaku(jCtlNm)==false){return false};		//全角チェック
	}
}

//数値チェック
function csjChkNumber(jCtlNm,jMsg,jSeisuKeta,jShosuKeta,jKeta,jBlnkChk)
{		
	if (jBlnkChk==null || jBlnkChk==true){
		if (csFuncIsBlank(jCtlNm,jMsg)==false){return false};		//ブランクチェック
	}else{
		if ((jCtlNm.value=="")==true){jCtlNm.value=0};}				//nullの場合はゼロ
	csFuncToHankaku(jCtlNm);										//全角⇒半角
	if (jShosuKeta == 0){
		if (csFuncIsNumeric(jCtlNm)==false){return false};			//数値チェック
	}
	else{
		if (csFuncIsNumeric2(jCtlNm,jSeisuKeta,jShosuKeta)==false)	//数値チェック
		{return false};
	}
	if (csFuncChkLength(jCtlNm,jKeta)==false){return false};		//桁数チェック
	if (jCtlNm.value.charAt(0)=="-") {
		alert("正の数値を入力してください");
		//ロックされていない場合のみセットフォーカス
		if(jCtlNm.disabled == false){
			jCtlNm.focus();
		}
		return false;
	}
}

//諸口区分ﾁｪｯｸ(本部売価・本部新売価用)
function csjShokuchiCheck_1(xCtl){
	if (document.frmMeisai.hidShokuchi.value == 1){	//諸口は売価all=0
		if (xCtl.value != 0){
			alert("諸口は売価=0を設定してください")
			xCtl.focus();
			return false;
		}
	}else{	// 金額が設定されていない
		if (xCtl.value == 0){
			alert("通常品は売価を設定してください")
			xCtl.focus();
			return false;
		}
	}
	return true;
}

//諸口区分ﾁｪｯｸ(店舗売価・店舗新売価用)
//xCtl:売価 , xKbn:売価適用区分
function csjShokuchiCheck_2(xCtl,xKbn){
	if (document.frmMeisai.hidShokuchi.value == 1){	//諸口は売価all=0
		if (xCtl.value != 0){
			alert("諸口は売価=0を設定してください")
			xCtl.focus();
			return false;
		}
	}else{	// 金額が設定されておらず、固定金額が指定されているならば
		if (xCtl.value == 0 && xKbn[2].checked == true){
			alert("通常品は売価を設定してください")
			xCtl.focus();
			return false;
		}
	}
	return true;
}

//削除用入力ﾁｪｯｸ(※alertは出さない,不適当な値は初期値にｾｯﾄ)
//jKigyoCnt:全企業数
function asjCheckDel(jKigyoCnt){
	//全企業数が1の場合
	if (jKigyoCnt==1){
		//発注入数
		if (csjIsNumeric_Del(frmMeisai.txtHacchuIri) == false){frmMeisai.txtHacchuIri.value = 1.000;}
		//新単価開始日
		if (csjIsNumeric_Del(frmMeisai.txtNewStartYear) == false){frmMeisai.txtNewStartYear.value = "";}
		//本部売価
		if (csjIsNumeric_Del(frmMeisai.txtHonbuBaika) == false){frmMeisai.txtHonbuBaika.value = 0;}
		//店舗売価
		if (csjIsNumeric_Del(frmMeisai.txtTenpoBaika) == false){frmMeisai.txtTenpoBaika.value = 0;}
		//本部新売価
		if (csjIsNumeric_Del(frmMeisai.txtNewHonbuBaika) == false){frmMeisai.txtNewHonbuBaika.value = 0;}
		//店舗新売価
		if (csjIsNumeric_Del(frmMeisai.txtNewTenpoBaika) == false){frmMeisai.txtNewTenpoBaika.value = 0;}
	//全企業数が2以上の場合
	}else{
		for (var i = 0; i < jKigyoCnt; i++){
			//発注入数
			if (csjIsNumeric_Del(frmMeisai.txtHacchuIri[i]) == false){frmMeisai.txtHacchuIri[i].value = 1.000;}
			//新単価開始日
			if (csjIsNumeric_Del(frmMeisai.txtNewStartYear[i]) == false){frmMeisai.txtNewStartYear[i].value = "";}
			//本部売価
			if (csjIsNumeric_Del(frmMeisai.txtHonbuBaika[i]) == false){frmMeisai.txtHonbuBaika[i].value = 0;}
			//店舗売価
			if (csjIsNumeric_Del(frmMeisai.txtTenpoBaika[i]) == false){frmMeisai.txtTenpoBaika[i].value = 0;}
			//本部新売価
			if (csjIsNumeric_Del(frmMeisai.txtNewHonbuBaika[i]) == false){frmMeisai.txtNewHonbuBaika[i].value = 0;}
			//店舗新売価
			if (csjIsNumeric_Del(frmMeisai.txtNewTenpoBaika[i]) == false){frmMeisai.txtNewTenpoBaika[i].value = 0;}
		}	
	}
}

//削除用数値ﾁｪｯｸ
function csjIsNumeric_Del(jCntl){
var jValue=jCntl.value;
var jFugou="";
var jDotChk=0;
	//全角⇒半角				
	csFuncToHankaku(jCntl);
	//半角全角スペースを削除
	while(jValue.search("[ 　]")!=-1){
		jValue=jValue.replace(" ", "").replace("　", "");
	}
	//先頭に符号があるなら一時退避させる
	if (jValue.charAt(0)=="+"||jValue.charAt(0)=="-"){
		jFugou = jValue.charAt(0);
		jValue = jValue.slice(1,99);
	}
	//先頭が"0"なら取り除く
	i=0;
	while (jValue.charAt(i)=="0"){
		jValue = jValue.slice(1,99)
	}
	if (jValue=="" && jCntl.value!=""){
		jValue = "0";
	}
	//先頭が"."なら0を先頭に加える
	if (jValue.charAt(0)=="."){
		jValue = "0" + jValue;
	}
	//最後が"."なら"."を取り除く
	if (jValue.charAt(jValue.length - 1)=="."){
		jValue = jValue.slice(0,eval(jValue.length) - 1);
	}
	
	for (i=0; i<jValue.length; i++){
		if ("0123456789.".indexOf(jValue.charAt(i),0) < 0){return false;}
		if (jValue.charAt(i)=="."){
			jDotChk = jDotChk + 1;
		}
		if (jDotChk==2){return false;}
	}
	if (jFugou=="-"){
		jCntl.value = jFugou + jValue;
	}else{
		jCntl.value = jValue;
	}
	if ((jCntl.value=="")==true){return false;};
	return true;
}

//売価変更イベントハンドラ
//jKbn:区分(0:本部売価選択時 , 1:本部新売価選択時) , jIdx:企業ｶｳﾝﾀ , jKigyoCnt:全企業数
function asjChangeBaika(jKbn,jIdx,jKigyoCnt)
{
var jRdoName
var jIdx2 = jIdx + 1
	if (jKigyoCnt == 1){
		if (jKbn == '0'){		//本部売価が変更されたとき
			jRdoName = eval('document.frmMeisai.rdoTenpoBaika_' + jIdx2)	//radioﾎﾞﾀﾝ名設定
			// "固定金額"が選択されている場合のみ
			if (document.frmMeisai.txtTenpoBaika.value == 0 && jRdoName[2].checked == true){
				document.frmMeisai.txtTenpoBaika.value = document.frmMeisai.txtHonbuBaika.value;
			}
		}else{	//本部新売価が変更されたとき
			jRdoName = eval('document.frmMeisai.rdoNewTenpoBaika_' + jIdx2)	//radioﾎﾞﾀﾝ名設定
			// "固定金額"が選択されている場合のみ
			if (document.frmMeisai.txtNewTenpoBaika.value == 0 && jRdoName[2].checked == true){
				document.frmMeisai.txtNewTenpoBaika.value = document.frmMeisai.txtNewHonbuBaika.value;
			}
		}
	}else{
		if (jKbn == '0'){		//本部売価が変更されたとき
			jRdoName = eval('document.frmMeisai.rdoTenpoBaika_' + jIdx2)	//radioﾎﾞﾀﾝ名設定
			// "固定金額"が選択されている場合のみ
			if (document.frmMeisai.txtTenpoBaika[jIdx].value == 0 && jRdoName[2].checked == true){
				document.frmMeisai.txtTenpoBaika[jIdx].value = document.frmMeisai.txtHonbuBaika[jIdx].value;
			}
		}else{	//本部新売価が変更されたとき
			jRdoName = eval('document.frmMeisai.rdoNewTenpoBaika_' + jIdx2)	//radioﾎﾞﾀﾝ名設定
			// "固定金額"が選択されている場合のみ
			if (document.frmMeisai.txtNewTenpoBaika[jIdx].value == 0 && jRdoName[2].checked == true){
				document.frmMeisai.txtNewTenpoBaika[jIdx].value = document.frmMeisai.txtNewHonbuBaika[jIdx].value;
			}
		}
	}
}


-->
</script>
</head>

<%
'▼▼ﾌｨｰﾙﾄﾞ用変数▼▼

Dim apintGyoshaCd		'業者CD
Dim apintPhase			'ﾌｪｰｽﾞ

'○○業者食材情報○○
Dim apintGShokuCd		'業者食材ｺｰﾄﾞ
Dim apstrGShokuNm		'業者食材名称
Dim apstrKikaku			'規格
Dim apstrKikakuKana		'規格ｶﾅ名称
Dim apstrGZeiKbn		'消費税区分
Dim apstrShokuchiKbn	'諸口区分

'○○ﾃｰﾌﾞﾙ作成用変数○○
Dim apstrBGColor		'入力ﾌｫｰﾑ背景色
Dim apintKigyoCnt		'表示する企業数
Dim apintTblWidth		'大枠ﾃｰﾌﾞﾙの横幅
Dim apintDivWidth		'ｽｸﾛｰﾙ部ﾃｰﾌﾞﾙの横幅
Dim apstrDivOption		'ｽｸﾛｰﾙ部ﾃｰﾌﾞﾙのOption

'○○取得ﾃﾞｰﾀ○○
Dim apstrSrchKigyo		'検索条件の企業CD
Dim apstrAllKigyoCd		'検索条件の全企業CD

Dim apstrTblDate		'ﾜｰｸ作成日時
Dim apstrSessionId		'ﾜｰｸSessionID
Dim apstrInputTblDate	'登録時の作成日時
Dim apstrInputSessionId	'登録時のSessionID

Dim apstrKensakuData()	'検索条件から取得した明細ﾃﾞｰﾀ
Dim apstrKensakuCnt		'ﾃﾞｰﾀ総数
Dim apintShiKigyoCnt	'新規の企業数
Dim apintShuKigyoCnt	'修正の企業数

Dim apstrWKData()		'ﾜｰｸから取得した明細ﾃﾞｰﾀ
Dim apstrWKCnt			'ﾜｰｸﾃﾞｰﾀ総数

Dim apstrMstData()		'ﾏｽﾀから取得した明細ﾃﾞｰﾀ
Dim apstrMstCnt			'ﾏｽﾀﾃﾞｰﾀ総数

Dim apstrTaniData()		'単位ﾃﾞｰﾀ

Dim apintKigyoCdData()	'企業ｺｰﾄﾞ配列

'○○SelectBox作成用ﾃﾞｰﾀ変数○○
Dim apintKigyoFlg			'企業検索結果ﾌﾗｸﾞ
Dim aplntKigyoCnt			'選択された企業数
Dim apstrKigyoData()		'選択された企業ﾃﾞｰﾀ

Dim apintAllDaibnuruiFlg	'全企業大分類検索結果ﾌﾗｸﾞ
Dim aplntAllDaibunruiCnt	'全企業大分類ﾃﾞｰﾀ数
Dim apstrAllDaibunruiData()	'全企業大分類ﾃﾞｰﾀ
Dim apstrDaibunruiData()	'各企業毎の大分類ﾃﾞｰﾀ
Dim aplntDaibunruiCnt		'各企業毎の大分類ﾃﾞｰﾀ数

Dim apintAllChubnuruiFlg	'全企業中分類検索結果ﾌﾗｸﾞ
Dim aplntAllChubunruiCnt	'全企業中分類ﾃﾞｰﾀ数
Dim apstrAllChubunruiData()	'全企業中分類ﾃﾞｰﾀ
Dim apintChubnuruiFlg		'企業毎の中分類検索結果ﾌﾗｸﾞ
Dim apstrChubunruiData()	'企業毎の中分類ﾃﾞｰﾀ

Dim apintAllHaisoFlg		'全企業配送検索結果ﾌﾗｸﾞ
Dim aplngAllHaisoCnt		'全企業配送ﾃﾞｰﾀ数
Dim apstrAllHaisoData()		'全企業配送ﾃﾞｰﾀ
Dim aplngHaisoCnt			'各企業毎の配送ﾃﾞｰﾀ数
Dim apstrHaisoData()		'各企業毎の配送ﾃﾞｰﾀ

'▲▲ﾌｨｰﾙﾄﾞ用変数▲▲


	'メイン
	Call asMain
%>
</html>


<%	
Sub asMain()
'************************************************************************
'*  関数名　　: sub asMain()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2010/08/26 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xIdx

'▼▼▼ﾃﾞｰﾀ取得▼▼▼

	'基本ﾃﾞｰﾀｾｯﾄ
	apintPhase = Request("hidPhase")			'ﾌｪｰｽﾞ
	apintGyoshaCd = Request("hidGyoshaCd")		'業者CD
	apintGShokuCd = Request("hidGSyokuzaiCD")	'業者食材ｺｰﾄﾞ
		
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub

	'■■処理選択■■
	Select Case apintPhase
	
	'○○新規画面作成○○
	Case G_CON_SHINKI
		'ﾃﾞｰﾀｾｯﾄ
		If Request("selKigyo") <> "" Then
			apstrSrchKigyo = Split(Request("selKigyo"),",")		'企業CD
		Else
			apstrSrchKigyo = Split("NoSelected",",")			'企業CD
		End If
		apstrAllKigyoCd = Split(Request("hidAllKigyoCd"),",")	'全企業CD
		
		'業者食材ﾃﾞｰﾀ取得
		If afGetGShokuData = False Then Exit Sub
		
		'検索ﾃﾞｰﾀ取得
		If afGetSrchData = False Then Exit Sub
		apintKigyoCnt = apstrKensakuCnt		'表示する企業数ｾｯﾄ
		
	
	'○○確認画面作成○○
	Case G_CON_KAKUNIN
		'ﾃﾞｰﾀｾｯﾄ
		apstrTblDate	= Request("hidTblDate")		'作成日時
		apstrSessionId	= Request("hidSessionId")	'SessionID
		apstrGShokuNm	= Request("hidGShokuNm")	'業者食材名称
		apstrKikaku		= Request("hidKikaku")		'規格
		apstrKikakuKana	= Request("hidKikakuKana")	'規格ｶﾅ名称
		apstrGZeiKbn	= Request("hidGZeiKbn")		'消費税区分
		apstrShokuchiKbn= Request("hidShokuchi")	'諸口区分
		
		'ﾜｰｸﾃｰﾌﾞﾙ更新
		If afUpdateWKData = False Then Exit Sub
		
		'ﾜｰｸﾃｰﾌﾞﾙ情報取得
		If afGetWKData_Kakunin = False Then Exit Sub
		apintKigyoCnt = apstrWKCnt			'表示する企業数ｾｯﾄ
	
	'○○戻るﾎﾞﾀﾝｸﾘｯｸ時○○
	Case G_CON_MODORU
		'ﾃﾞｰﾀｾｯﾄ
		apstrTblDate	= Request("hidTblDate")		'作成日時
		apstrSessionId	= Request("hidSessionId")	'SessionID
		apstrGShokuNm	= Request("hidGShokuNm")	'業者食材名称
		apstrKikaku		= Request("hidKikaku")		'規格
		apstrKikakuKana	= Request("hidKikakuKana")	'規格ｶﾅ名称
		apstrGZeiKbn	= Request("hidGZeiKbn")		'消費税区分
		apstrShokuchiKbn= Request("hidShokuchi")	'諸口区分
		
		'ﾜｰｸﾃｰﾌﾞﾙ情報取得	
		If afGetWKData_Modoru = False Then Exit Sub
		apintKigyoCnt = apstrKensakuCnt			'表示する企業数ｾｯﾄ
		
	
	'○○削除ﾎﾞﾀﾝｸﾘｯｸ時○○
	Case G_CON_DEL
		'ﾃﾞｰﾀｾｯﾄ
		apstrTblDate	= Request("hidTblDate")		'作成日時
		apstrSessionId	= Request("hidSessionId")	'SessionID
		apstrGShokuNm	= Request("hidGShokuNm")	'業者食材名称
		apstrKikaku		= Request("hidKikaku")		'規格
		apstrKikakuKana	= Request("hidKikakuKana")	'規格ｶﾅ名称
		apstrGZeiKbn	= Request("hidGZeiKbn")		'消費税区分
		apstrShokuchiKbn= Request("hidShokuchi")	'諸口区分

		'ﾜｰｸﾃｰﾌﾞﾙ更新
		If afUpdateWKData = False Then Exit Sub

		'企業ﾃﾞｰﾀをﾜｰｸから削除
		If afDeleteWKData(Request("hidKigyoCd_Del")) = False Then Exit Sub
		
		'ﾜｰｸﾃｰﾌﾞﾙ情報取得	
		If afGetWKData_Modoru = False Then Exit Sub
		apintKigyoCnt = apstrKensakuCnt			'表示する企業数ｾｯﾄ
		
	
	'○○登録処理○○
	Case G_CON_KOSHIN
		'ﾃﾞｰﾀｾｯﾄ
		apstrTblDate	= Request("hidTblDate")		'作成日時
		apstrSessionId	= Request("hidSessionId")	'SessionID
			
		'ﾜｰｸﾃｰﾌﾞﾙ情報取得
		If afGetWKData_Modoru = False Then Exit Sub
		If afGetWKData_Kakunin = False Then Exit Sub
		
		'登録処理
		If afToroku = False Then Exit Sub

		'登録成功ﾒｯｾｰｼﾞ表示
		Call asErrorHTML(SQL_SUCCESS,"")

		Exit Sub
	End Select


	'■■企業ｺｰﾄﾞを配列化・新規/修正企業数をｾｯﾄ■■
	If apintPhase <> G_CON_KAKUNIN Then	'入力画面作成時
		apintShiKigyoCnt = 0	'新規の企業数
		apintShuKigyoCnt = 0	'修正の企業数
		Erase apintKigyoCdData
		Redim apintKigyoCdData(Ubound(apstrKensakuData,2))
		For xIdx = 0 To Ubound(apstrKensakuData,2)
			If Cstr(apstrKensakuData(0,xIdx)) = "0" Then
				apintShiKigyoCnt = apintShiKigyoCnt + 1	'新規の企業数
			Else
				apintShuKigyoCnt = apintShuKigyoCnt + 1	'修正の企業数
			End If
			apintKigyoCdData(xIdx) = apstrKensakuData(3,xIdx)
		Next
	Else	'確認画面作成時
		Erase apintKigyoCdData
		Redim apintKigyoCdData(Ubound(apstrWKData,2))
		For xIdx = 0 To Ubound(apstrWKData,2)
			apintKigyoCdData(xIdx) = apstrWKData(1,xIdx)
		Next
	End If


	'■■各ﾃﾞｰﾀ取得■■
	'単位ﾃﾞｰﾀ取得
	If afGetTani = False Then Exit Sub
	
	'大分類・中分類ﾃﾞｰﾀ取得
	If afGetDaibunruiData(apintKigyoCdData) = False Then Exit Sub
	
	'配送ﾊﾟﾀｰﾝﾃﾞｰﾀ取得
	If afGetHaisoData(apintKigyoCdData) = False Then Exit Sub


'▲▲▲ﾃﾞｰﾀ取得▲▲▲



'▼▼▼html作成▼▼▼
%>
<body
<%If apintPhase <> G_CON_KAKUNIN Then	'入力画面作成時%>
	<%If Cstr(apstrKensakuData(0,0)) = "0" Then	'一件目の更新区分が新規の時は業者食材ｺｰﾄﾞにｾｯﾄﾌｫｰｶｽ%>
		OnLoad="asjSet_Focus(<%=apintShiKigyoCnt%>,0);
	<%Else	'一件目の更新区分が修正の時は業者食材名称にｾｯﾄﾌｫｰｶｽ%>
		OnLoad="asjSet_Focus(<%=apintKigyoCnt%>,1);
	<%End If%>
	<%For xIdx = 0 To Ubound(apstrKensakuData,2)%>
		<%If Ubound(apstrKensakuData,2) = 0 Then%>
			csChgSecondListValue(frmMeisai.selChubunrui,frmMeisai.selDaibunrui.selectedIndex,<%=clng(apstrKensakuData(12,xIdx))%>,true,true,jChubunrui_<%=xIdx%>,jChubunruiNm_<%=xIdx%>,jChubunruiCnt_<%=xIdx%>);
		<%Else%>
			csChgSecondListValue(frmMeisai.selChubunrui(<%=xIdx%>),frmMeisai.selDaibunrui(<%=xIdx%>).selectedIndex,<%=clng(apstrKensakuData(12,xIdx))%>,true,true,jChubunrui_<%=xIdx%>,jChubunruiNm_<%=xIdx%>,jChubunruiCnt_<%=xIdx%>);
		<%End If%>
	<%Next%>
	"
<%End If%>
>

<center>
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	<%'■■業者食材情報部■■%>
		<%Call asMakeHtmlGShoku%>
		
	<%'■■業者企業食材登録部■■%>
		<%Call asMakeHtmlToroku%>
		
	<%'====hidden項目====%>
		<input type="hidden" name="hidTblDate"    value="<%=apstrTblDate%>">	<%'作成日時%>
		<input type="hidden" name="hidSessionId"  value="<%=apstrSessionId%>">	<%'SessionID%>
	</form>
</center>
</body>

<%
'▲▲▲html作成▲▲▲


End Sub
%>





<%
'■■■■■■■■■■■■■■■■■■■■■■■■■■
'■					ﾃﾞｰﾀ処理関数部				   ■
'■■■■■■■■■■■■■■■■■■■■■■■■■■
%>
<%	
Function afGetGShokuData()
'************************************************************************
'*  関数名　　: Function afGetGShokuData()
'*  版数　　　: 001
'*  機能概要　: 業者食材ﾃﾞｰﾀを取得
'*  引数　　　: 無し
'*  戻り値　　: True :ﾃﾞｰﾀ取得成功
'*			  : False:ﾃﾞｰﾀ取得失敗
'*  備考　　　:
'*  更新履歴　: 2010/08/26 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xSql	'SQL文
Dim xResult	'検索結果
Dim xCnt	'ﾃﾞｰﾀ数
Dim xData()	'取得ﾃﾞｰﾀ

	xSql = ""
	xSql = xSql & " SELECT 業者食材名称,規格,規格ｶﾅ名称,消費税区分,諸口区分"
	xSql = xSql & " FROM M_業者食材"
	xSql = xSql & " WHERE 業者CD = " & Request("hidGyoshaCd")
	xSql = xSql & " AND   業者食材CD = '" & Request("hidGSyokuzaiCD") & "'"

	xResult = cfMkArraySearchData(xSql,xCnt,xData,True)
	
	Select Case xResult
	Case SQL_DATA_NONE	'ﾃﾞｰﾀ無し処理
		Call asErrorHTML(SQL_DATA_NONE,Cstr(Request("hidGSyokuzaiCD")))
		Exit Function
		
	Case SQL_NG 		'ｴﾗｰ時
		Call csOutputLogTxt(Err.Number, "afGetGShokuData(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmfh20")
		Call asErrorHTML(SQL_NG,"")
		Exit Function
		
	End Select

	'ﾃﾞｰﾀｾｯﾄ
	apstrGShokuNm	 = xData(0,0)	'業者食材名称
	apstrKikaku		 = xData(1,0)	'規格
	apstrKikakuKana  = xData(2,0)	'規格ｶﾅ名称
	apstrGZeiKbn	 = xData(3,0)	'消費税区分
	apstrShokuchiKbn = xData(4,0)	'諸口区分

	afGetGShokuData = True

End Function
%>

<%	
Function afGetSrchData()
'************************************************************************
'*  関数名　　: Function afGetSrchData()
'*  版数　　　: 001
'*  機能概要　: 検索ﾃﾞｰﾀを取得
'*  引数　　　: 無し
'*  戻り値　　: True :ﾃﾞｰﾀ取得成功
'*			  : False:ﾃﾞｰﾀ取得失敗
'*  備考　　　:
'*  更新履歴　: 2010/08/26 Ver 001 版数を001とする  by 神田
'************************************************************************

Dim xSql
Dim xResult
Dim xIdx
	
	afGetSrchData = False

	'■■検索ﾃﾞｰﾀを取得■■
	xSql = ""
	xSql = xSql & " SELECT  CASE WHEN M_業者企業食材.企業食材CD IS NULL THEN 0 ELSE 1 END AS 更新区分"
	xSql = xSql & "        ,M_企業名.仕入先CD AS 業者CD"
	xSql = xSql & "        ,ISNULL(M_業者企業食材.業者食材CD,'" & apintGShokuCd & "') AS 業者食材CD"
	xSql = xSql & "        ,M_企業名.企業CD"
	xSql = xSql & "        ,ISNULL(M_業者企業食材.企業食材CD,'') AS 企業食材CD"
	xSql = xSql & "        ,ISNULL(M_業者企業食材.業者食材名称,M_業者食材.業者食材名称) AS 業者食材名称"
	xSql = xSql & "        ,ISNULL(M_業者企業食材.業者食材ｶﾅ名称,M_業者食材.業者食材ｶﾅ名称) AS 業者食材ｶﾅ名称"
	xSql = xSql & "        ,ISNULL(M_業者企業食材.企業食材名称,'') AS 企業食材名称"
	xSql = xSql & "        ,ISNULL(M_業者企業食材.企業食材ｶﾅ名称,'') AS 企業食材ｶﾅ名称"
	xSql = xSql & "        ,ISNULL(M_業者企業食材.規格,M_業者食材.規格) AS 規格"
	xSql = xSql & "        ,ISNULL(M_業者企業食材.規格ｶﾅ名称,M_業者食材.規格ｶﾅ名称) AS 規格ｶﾅ名称"
	xSql = xSql & "        ,ISNULL(M_業者企業食材.大分類CD,0)"
	xSql = xSql & "        ,ISNULL(M_業者企業食材.中分類CD,0)"
	xSql = xSql & "        ,ISNULL(M_業者企業食材.取扱開始日,M_業者食材.取扱開始日) AS 取扱開始日"
	xSql = xSql & "        ,ISNULL(M_業者企業食材.取扱終了日,M_業者食材.取扱終了日) AS 取扱終了日"
	xSql = xSql & "        ,ISNULL(M_業者企業食材.新単価開始日,'') AS 新単価開始日"
	xSql = xSql & "        ,ISNULL(M_業者企業食材.本部旧売価,0) AS 本部旧売価"
	xSql = xSql & "        ,ISNULL(M_業者企業食材.本部新売価,0) AS 本部新売価"
	xSql = xSql & "        ,ISNULL(M_業者企業食材.店舗旧売価,0) AS 店舗旧売価"
	xSql = xSql & "        ,ISNULL(M_業者企業食材.店舗新売価,0) AS 店舗新売価"	
	xSql = xSql & "        ,ISNULL(M_業者企業食材.店舗旧単価適用区分,2) AS 店舗旧単価適用区分"
	xSql = xSql & "        ,ISNULL(M_業者企業食材.店舗新単価適用区分,2) AS 店舗新単価適用区分"	
	xSql = xSql & "        ,ISNULL(M_業者企業食材.単価単位,M_業者食材.単価単位) AS 単価単位"
	xSql = xSql & "        ,ISNULL(M_業者企業食材.発注入数,M_業者食材.発注入数) AS 発注入数"
	xSql = xSql & "        ,ISNULL(M_業者企業食材.発注単位,M_業者食材.発注単位) AS 発注単位"
	xSql = xSql & "        ,ISNULL(M_業者企業食材.消費税区分,M_業者食材.消費税区分) AS 消費税区分"
	xSql = xSql & "        ,ISNULL(M_業者企業食材.発注区分,M_業者食材.発注区分) AS 発注区分"
	xSql = xSql & "        ,ISNULL(M_業者企業食材.物流区分,M_業者食材.物流区分) AS 物流区分"
	xSql = xSql & "        ,ISNULL(M_業者企業食材.諸口区分,M_業者食材.諸口区分) AS 諸口区分"
	xSql = xSql & "        ,ISNULL(M_業者企業食材.配送ﾊﾟﾀｰﾝCD,0) AS 配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & "        ,ISNULL(M_業者企業食材.商品情報管理区分,M_業者食材.商品情報管理区分) AS 商品情報管理区分"
	xSql = xSql & "        ,M_企業名.企業名称"
	xSql = xSql & " FROM"
	xSql = xSql & " (SELECT M_企業仕入先.仕入先CD,M_企業仕入先.企業CD,M_企業.企業名称"
	xSql = xSql & "  FROM M_企業仕入先"
	xSql = xSql & "  INNER JOIN M_企業"
	xSql = xSql & "  ON  M_企業仕入先.企業CD = M_企業.企業CD"
	xSql = xSql & "  WHERE M_企業仕入先.仕入先CD = " & apintGyoshaCd
	'企業ｺｰﾄﾞが選択された場合
	If Trim(apstrSrchKigyo(0)) <> "NoSelected" Then
		For xIdx = 0 To Ubound(apstrSrchKigyo,1)
			If xIdx = 0 Then
				xSql = xSql & "  AND ("
			Else
				xSql = xSql & "    OR "
			End If
			xSql = xSql & "M_企業仕入先.企業CD = '" & Trim(apstrSrchKigyo(xIdx)) & "'"
		Next
		xSql = xSql & ")"
	End If
	xSql = xSql & " ) AS M_企業名"
	xSql = xSql & " LEFT JOIN"
	xSql = xSql & " M_業者食材"
	xSql = xSql & " ON M_業者食材.業者CD = M_企業名.仕入先CD"
	xSql = xSql & " AND M_業者食材.業者食材CD = '" & apintGShokuCd & "'"
	xSql = xSql & " LEFT JOIN"
	xSql = xSql & " M_業者企業食材"
	xSql = xSql & " ON  M_業者食材.業者CD = M_業者企業食材.業者CD"
	xSql = xSql & " AND M_業者食材.業者食材CD = M_業者企業食材.業者食材CD"
	xSql = xSql & " AND M_業者企業食材.企業CD = M_企業名.企業CD"
	xSql = xSql & " ORDER BY M_企業名.企業CD"

	xResult = cfMkArraySearchData(xSql,apstrKensakuCnt,apstrKensakuData,True)
	
	If xResult <> SQL_SUCCESS Then
		'ｴﾗｰ時,ﾃﾞｰﾀ無し処理
		Call csOutputLogTxt(Err.Number, "afGetSrchData(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmfh20")
		Call asErrorHTML(SQL_NG,"")
		Exit Function
	End If

	'更新日付を取得
	apstrTblDate = cfSetDatetime
	'SessionIDを取得
	apstrSessionId = Session.SessionID


	'■■取得ﾃﾞｰﾀをWMに入れる■■
	
	Call cfConnectDatabase	'データベース接続
	
	xSql = ""
	xSql = xSql & " DELETE FROM WM_業者企業食材設定"
	xSql = xSql & " WHERE SESSIONID  = '" & apstrSessionId & "'"
	xSql = xSql & " AND   作成日時   = '" & apstrTblDate & "'"
	xSql = xSql & " AND   業者CD     = "  & apintGyoshaCd
	xSql = xSql & " AND   業者食材CD = '" & apintGShokuCd & "'"		
	'SQL実行
	objConn.EXECUTE xSql
		
	If err <> 0 Then
	'ｴﾗｰ時
		Call csOutputLogTxt(Err.Number, "afGetSrchData(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmfh20")
		Call asErrorHTML(SQL_NG,"")
		Call cfCloseDatabase		
		Exit Function
	End If

	For xIdx = 0 To Ubound(apstrKensakuData,2)
		xSql = ""
		xSql = xSql & " INSERT INTO WM_業者企業食材設定"
		xSql = xSql & " ("
		xSql = xSql & "  SESSIONID"
		xSql = xSql & " ,作成日時"
		xSql = xSql & " ,更新区分"
		xSql = xSql & " ,業者CD"
		xSql = xSql & " ,業者食材CD"
		xSql = xSql & " ,企業CD"
		xSql = xSql & " ,企業食材CD"
		xSql = xSql & " ,業者食材名称"
		xSql = xSql & " ,業者食材ｶﾅ名称"
		xSql = xSql & " ,企業食材名称"
		xSql = xSql & " ,企業食材ｶﾅ名称"
		xSql = xSql & " ,規格"
		xSql = xSql & " ,規格ｶﾅ名称"
		xSql = xSql & " ,大分類CD"
		xSql = xSql & " ,中分類CD"
		xSql = xSql & " ,取扱開始日"
		xSql = xSql & " ,取扱終了日"
		xSql = xSql & " ,新単価開始日"
		xSql = xSql & " ,本部旧売価"
		xSql = xSql & " ,本部新売価"
		xSql = xSql & " ,店舗旧売価"
		xSql = xSql & " ,店舗新売価"
		xSql = xSql & " ,店舗旧単価適用区分"
		xSql = xSql & " ,店舗新単価適用区分"
		xSql = xSql & " ,単価単位"
		xSql = xSql & " ,発注入数"
		xSql = xSql & " ,発注単位"
		xSql = xSql & " ,消費税区分"
		xSql = xSql & " ,発注区分"
		xSql = xSql & " ,物流区分"
		xSql = xSql & " ,諸口区分"
		xSql = xSql & " ,配送ﾊﾟﾀｰﾝ"
		xSql = xSql & " ,商品情報管理区分"
		xSql = xSql & " )VALUES("
		xSql = xSql & " '" & apstrSessionId & "'"				'SESSIONID
		xSql = xSql & ",'" & apstrTblDate & "'"					'作成日時
		xSql = xSql & ","  & apstrKensakuData(0,xIdx) 			'更新区分
		xSql = xSql & ","  & apstrKensakuData(1,xIdx) 			'業者CD
		xSql = xSql & ",'" & apstrKensakuData(2,xIdx)  & "'" 	'業者食材CD
		xSql = xSql & ","  & apstrKensakuData(3,xIdx) 			'企業CD
		xSql = xSql & ",'" & apstrKensakuData(4,xIdx)  & "'" 	'企業食材CD
		xSql = xSql & ",'" & apstrKensakuData(5,xIdx)  & "'"	'業者食材名称
		xSql = xSql & ",'" & apstrKensakuData(6,xIdx)  & "'"	'業者食材ｶﾅ名称
		xSql = xSql & ",'" & apstrKensakuData(7,xIdx)  & "'" 	'企業食材名称
		xSql = xSql & ",'" & apstrKensakuData(8,xIdx)  & "'" 	'企業食材ｶﾅ名称
		xSql = xSql & ",'" & apstrKensakuData(9,xIdx)  & "'" 	'規格
		xSql = xSql & ",'" & apstrKensakuData(10,xIdx) & "'"	'規格ｶﾅ名称
		xSql = xSql & ","  & apstrKensakuData(11,xIdx) 			'大分類CD
		xSql = xSql & ","  & apstrKensakuData(12,xIdx) 			'中分類CD
		xSql = xSql & ",'" & apstrKensakuData(13,xIdx) & "'"	'取扱開始日
		xSql = xSql & ",'" & apstrKensakuData(14,xIdx) & "'"	'取扱終了日
		xSql = xSql & ",'" & apstrKensakuData(15,xIdx) & "'"	'新単価開始日
		xSql = xSql & ","  & apstrKensakuData(16,xIdx) 			'本部旧売価
		xSql = xSql & ","  & apstrKensakuData(17,xIdx) 			'本部新売価
		xSql = xSql & ","  & apstrKensakuData(18,xIdx) 			'店舗旧売価
		xSql = xSql & ","  & apstrKensakuData(19,xIdx) 			'店舗新売価
		xSql = xSql & ","  & apstrKensakuData(20,xIdx) 			'店舗旧単価適用区分
		xSql = xSql & ","  & apstrKensakuData(21,xIdx) 			'店舗新単価適用区分
		xSql = xSql & ","  & apstrKensakuData(22,xIdx) 			'単価単位
		xSql = xSql & ","  & apstrKensakuData(23,xIdx) 			'発注入数
		xSql = xSql & ","  & apstrKensakuData(24,xIdx) 			'発注単位
		xSql = xSql & ","  & apstrKensakuData(25,xIdx) 			'消費税区分
		xSql = xSql & ","  & apstrKensakuData(26,xIdx) 			'発注区分
		xSql = xSql & ","  & apstrKensakuData(27,xIdx) 			'物流区分
		xSql = xSql & ","  & apstrKensakuData(28,xIdx) 			'諸口区分
		xSql = xSql & ","  & apstrKensakuData(29,xIdx) 			'配送ﾊﾟﾀｰﾝ
		xSql = xSql & ","  & apstrKensakuData(30,xIdx)			'商品情報管理区分
		xSql = xSql & ")"

		'SQL実行
		objConn.EXECUTE xSql
		If err <> 0 Then
		'ｴﾗｰ時
			Call csOutputLogTxt(Err.Number, "afGetSrchData(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmfh20")
			Call asErrorHTML(SQL_NG,"")
			Call cfCloseDatabase
			Exit Function
		End If
	Next

	'データベース接続解除
	Call cfCloseDatabase

	afGetSrchData = True


End Function
%>

<%	
Function afUpdateWKData()
'************************************************************************
'*  関数名　　: Function afUpdateWKData()
'*  版数　　　: 001
'*  機能概要　: ﾜｰｸﾃｰﾌﾞﾙﾃﾞｰﾀを更新
'*  引数　　　: 無し
'*  戻り値　　: True :ﾃﾞｰﾀ取得成功
'*			  : False:ﾃﾞｰﾀ取得失敗
'*  備考　　　:
'*  更新履歴　: 2010/08/26 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xIdx
Dim xIdx2
Dim xMojiCnt
Dim xSql
Dim xResult
Dim xKigyoCd	'UPDATE用企業CD

Dim xKShokuCd	'UPDATE用企業食材CD
Dim xKShokuNm	'UPDATE用企業食材名称
Dim xKShokuKana	'UPDATE用企業食材ｶﾅ名称

Dim xKoshinKbn	'UPDATE用更新区分
Dim xTankaDate	'UPDATE用新単価開始日


	afUpdateWKData = False

	'■■Request値を配列化■■
	xKigyoCd = Split(Request("hidKigyoCd"),",")		'企業CD
	xKoshinKbn = Split(Request("hidKoshinKbn"),",")	'更新区分
	
	Call cfConnectDatabase	'データベース接続
	
	xIdx2 = 1
	
	'■■UPDATE文■■
	For xIdx = 1 To Ubound(xKigyoCd,1)+1
		
		'企業食材名称ｾｯﾄ
		xMojiCnt = Len(Request("txtKShokuzaiNm")(xIdx))-1
		xKShokuNm = Request("txtKShokuzaiNm")(xIdx)
		Do Until afGetLenByte(xKShokuNm) <= 50
			xKShokuNm = Left(Request("txtKShokuzaiNm")(xIdx),xMojiCnt)
			xMojiCnt = xMojiCnt - 1
		Loop
		
		'企業食材ｶﾅ名称ｾｯﾄ
		xMojiCnt = Len(Request("txtKShokuKana")(xIdx))-1
		xKShokuKana = Request("txtKShokuKana")(xIdx)
		Do Until afGetLenByte(xKShokuKana) <= 50
			xKShokuKana = Left(Request("txtKShokuKana")(xIdx),xMojiCnt)
			xMojiCnt = xMojiCnt - 1
		Loop
		
		'新単価開始日ｾｯﾄ
		If (Request("txtNewStartYear")(xIdx) = "") AND (Request("selNewStartMonth")(xIdx) = "99") AND (Request("selNewStartDay")(xIdx) = "99") Then
			xTankaDate = "9999/99/99"
		Else
			xTankaDate = Right("0000" & Request("txtNewStartYear")(xIdx),4) & "/" & Request("selNewStartMonth")(xIdx) & "/" & Request("selNewStartDay")(xIdx)
		End If
		
		xSql  = ""
		xSql = xSql & " UPDATE WM_業者企業食材設定"
		xSql = xSql & " SET"
		
		'新規の時のみ企業食材CDを更新
		If Trim(xKoshinKbn(xIdx-1)) = 0 Then
			'企業食材CDｾｯﾄ
			xMojiCnt = Len(Request("txtKShokuzaiCd")(xIdx2))-1
			xKShokuCd = Request("txtKShokuzaiCd")(xIdx2)
			Do Until afGetLenByte(xKShokuCd) <= 13
				xKShokuCd = Left(Request("txtKShokuzaiCd")(xIdx2),xMojiCnt)
				xMojiCnt = xMojiCnt - 1
			Loop
			'SQL文
			xSql = xSql & "     企業食材CD = '" & xKShokuCd & "',"
			xIdx2 = xIdx2 + 1
		End If
		
		xSql = xSql & "      企業食材名称       = '" & xKShokuNm & "'"
		xSql = xSql & ",     企業食材ｶﾅ名称     = '" & xKShokuKana & "'"
		
		If Request("selDaibunrui")(xIdx) = "NOSELECT" Then	'選択無しの場合
			xSql = xSql & ", 大分類CD           = 0"
		Else
			xSql = xSql & ", 大分類CD           = " & Request("selDaibunrui")(xIdx)
		End If
		
		If Request("selChubunrui")(xIdx) = "NOSELECT" Then	'選択無しの場合
			xSql = xSql & ", 中分類CD           = 0"
		Else
			xSql = xSql & ", 中分類CD           = " & Request("selChubunrui")(xIdx)
		End If
		
		xSql = xSql & ",     配送ﾊﾟﾀｰﾝ          = "  & Request("selHaiso")(xIdx)
		xSql = xSql & ",     単価単位           = "  & Request("selTankaTani")(xIdx)
		xSql = xSql & ",     発注単位           = "  & Request("selHacchuTani")(xIdx)
		xSql = xSql & ",     発注入数           = "  & Request("txtHacchuIri")(xIdx)
		xSql = xSql & ",     消費税区分         = "  & Request("selSZeiKbn")(xIdx)
		xSql = xSql & ",     新単価開始日       = '" & xTankaDate & "'"
		xSql = xSql & ",     本部旧売価         = "  & Request("txtHonbuBaika")(xIdx)
		xSql = xSql & ",     本部新売価         = "  & Request("txtNewHonbuBaika")(xIdx)
		xSql = xSql & ",     店舗旧売価         = "  & Request("txtTenpoBaika")(xIdx)
		xSql = xSql & ",     店舗旧単価適用区分 = "  & Request("rdoTenpoBaika_" & xIdx & "")
		xSql = xSql & ",     店舗新売価         = "  & Request("txtNewTenpoBaika")(xIdx)
		xSql = xSql & ",     店舗新単価適用区分 = "  & Request("rdoNewTenpoBaika_" & xIdx & "")
		xSql = xSql & " WHERE SESSIONID = '" & apstrSessionId & "'"
		xSql = xSql & " AND   作成日時  = '" & apstrTblDate & "'"
		xSql = xSql & " AND   企業CD    = " & Trim(xKigyoCd(xIdx-1))
	
		'SQL実行
		objConn.EXECUTE xSql
		If err <> 0 Then
		'ｴﾗｰ時
			Call csOutputLogTxt(Err.Number, "afUpdateWKData(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmfh20")
			If apintPhase = G_CON_KAKUNIN Then
				Call asErrorHTML(1,"")
			Else
				Call asErrorHTML(SQL_NG,"")
			End If
			Call cfCloseDatabase
			Exit Function
		End If
	Next

	'データベース接続解除
	Call cfCloseDatabase

	afUpdateWKData = True

End Function
%>

<%	
Function afGetWKData_Kakunin()
'************************************************************************
'*  関数名　　: Function afGetWKData_Kakunin()
'*  版数　　　: 001
'*  機能概要　: 確認画面用ﾜｰｸﾃｰﾌﾞﾙﾃﾞｰﾀを取得
'*  引数　　　: 無し
'*  戻り値　　: True :ﾃﾞｰﾀ取得成功
'*			  : False:ﾃﾞｰﾀ取得失敗
'*  備考　　　:
'*  更新履歴　: 2010/08/26 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xSql
Dim xResult

	afGetWKData_Kakunin = False

	xSql = ""
	xSql = xSql & " SELECT  更新区分"
	xSql = xSql & "        ,WM_業者企業食材設定.企業CD"
	xSql = xSql & "        ,企業食材CD"
	xSql = xSql & "        ,企業食材名称"
	xSql = xSql & "        ,企業食材ｶﾅ名称"
	xSql = xSql & "        ,大分類CD"
	xSql = xSql & "        ,中分類CD"
	xSql = xSql & "        ,配送ﾊﾟﾀｰﾝ"
	xSql = xSql & "        ,単価単位"
	xSql = xSql & "        ,発注単位"
	xSql = xSql & "        ,発注入数"
	xSql = xSql & "        ,WM_業者企業食材設定.消費税区分"
	xSql = xSql & "        ,新単価開始日"
	xSql = xSql & "        ,本部旧売価"
	xSql = xSql & "        ,本部新売価"
	xSql = xSql & "        ,店舗旧売価"
	xSql = xSql & "        ,店舗旧単価適用区分"
	xSql = xSql & "        ,店舗新売価"
	xSql = xSql & "        ,店舗新単価適用区分"
	xSql = xSql & "        ,M_企業.企業名称"
	xSql = xSql & " FROM WM_業者企業食材設定"
	xSql = xSql & " LEFT JOIN M_企業"
	xSql = xSql & " ON M_企業.企業CD = WM_業者企業食材設定.企業CD"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionId & "'"
	xSql = xSql & " AND   作成日時  = '" & apstrTblDate & "'"
	xSql = xSql & " ORDER BY 企業CD"

	xResult = cfMkArraySearchData(xSql,apstrWKCnt,apstrWKData,True)

	If xResult <> SQL_SUCCESS Then	'ｴﾗｰ時
		Call csOutputLogTxt(Err.Number, "afGetWKData_Kakunin(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmfh20")
		If apintPhase = G_CON_KAKUNIN Then
			Call asErrorHTML(1,"")
		Else
			Call asErrorHTML(2,"")
		End If
		Exit Function	
	End If

	afGetWKData_Kakunin = True

End Function
%>

<%	
Function afGetWKData_Modoru()
'************************************************************************
'*  関数名　　: Function afGetWKData_Modoru()
'*  版数　　　: 001
'*  機能概要　: 戻るﾎﾞﾀﾝｸﾘｯｸ時ﾜｰｸﾃｰﾌﾞﾙﾃﾞｰﾀを取得
'*  引数　　　: 無し
'*  戻り値　　: True :ﾃﾞｰﾀ取得成功
'*			  : False:ﾃﾞｰﾀ取得失敗
'*  備考　　　:
'*  更新履歴　: 2010/08/26 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xSql
Dim xResult

	afGetWKData_Modoru = False

	xSql = ""
	xSql = xSql & " SELECT  更新区分"
	xSql = xSql & "        ,業者CD"
	xSql = xSql & "        ,業者食材CD"
	xSql = xSql & "        ,WM_業者企業食材設定.企業CD"
	xSql = xSql & "        ,企業食材CD"
	xSql = xSql & "        ,業者食材名称"
	xSql = xSql & "        ,業者食材ｶﾅ名称"
	xSql = xSql & "        ,企業食材名称"
	xSql = xSql & "        ,企業食材ｶﾅ名称"
	xSql = xSql & "        ,規格"
	xSql = xSql & "        ,規格ｶﾅ名称"
	xSql = xSql & "        ,大分類CD"
	xSql = xSql & "        ,中分類CD"
	xSql = xSql & "        ,取扱開始日"
	xSql = xSql & "        ,取扱終了日"
	xSql = xSql & "        ,新単価開始日"
	xSql = xSql & "        ,本部旧売価"
	xSql = xSql & "        ,本部新売価"
	xSql = xSql & "        ,店舗旧売価"
	xSql = xSql & "        ,店舗新売価"	
	xSql = xSql & "        ,店舗旧単価適用区分"
	xSql = xSql & "        ,店舗新単価適用区分"
	xSql = xSql & "        ,単価単位"
	xSql = xSql & "        ,発注入数"
	xSql = xSql & "        ,発注単位"
	xSql = xSql & "        ,WM_業者企業食材設定.消費税区分"
	xSql = xSql & "        ,発注区分"
	xSql = xSql & "        ,物流区分"
	xSql = xSql & "        ,諸口区分"
	xSql = xSql & "        ,配送ﾊﾟﾀｰﾝ"
	xSql = xSql & "        ,商品情報管理区分"
	xSql = xSql & "        ,M_企業.企業名称"
	xSql = xSql & " FROM WM_業者企業食材設定"
	xSql = xSql & " LEFT JOIN M_企業"
	xSql = xSql & " ON M_企業.企業CD = WM_業者企業食材設定.企業CD"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionId & "'"
	xSql = xSql & " AND   作成日時  = '" & apstrTblDate & "'"
	xSql = xSql & " ORDER BY 企業CD"

	xResult = cfMkArraySearchData(xSql,apstrKensakuCnt,apstrKensakuData,True)
	
	If xResult <> SQL_SUCCESS Then	'ｴﾗｰ時
		Call csOutputLogTxt(Err.Number, "afGetWKData_Modoru(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmfh20")
		If apintPhase = G_CON_KOSHIN Then
			Call asErrorHTML(2,"")		
		Else
			If apintPhase = G_CON_DEL And xResult = SQL_DATA_NONE Then
			Else
				Call asErrorHTML(SQL_NG,"")
			End If
		End If
		Exit Function
	End If

	afGetWKData_Modoru = True

End Function
%>

<%	
Function afDeleteWKData(xKigyoCd)
'************************************************************************
'*  関数名　　: Function afDeleteWKData()
'*  版数　　　: 001
'*  機能概要　: ﾜｰｸﾃｰﾌﾞﾙﾃﾞｰﾀを削除
'*  引数　　　: xKigyoCd :削除する企業ｺｰﾄﾞ
'*  戻り値　　: True :処理成功
'*			  : False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2010/08/26 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xSql

	afDeleteWKData = False

	Call cfConnectDatabase	'データベース接続

	xSql = ""
	xSql = xSql & " DELETE FROM WM_業者企業食材設定"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionId & "'"
	xSql = xSql & " AND   作成日時  = '" & apstrTblDate & "'"
	xSql = xSql & " AND   企業CD    = " & xKigyoCd
	'SQL実行
	objConn.EXECUTE xSql
		
	If err <> 0 Then	'ｴﾗｰ時
		Call csOutputLogTxt(Err.Number, "afDeleteWKData(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmfh20")
		Call asErrorHTML(SQL_NG,"")
		Call cfCloseDatabase		
		Exit Function
	End If
		
	afDeleteWKData = True

End Function
%>

<%	
Function afGetMasterData(xKigyoCd,xKigyoShokuCd,xDBcon)
'************************************************************************
'*  関数名　　: Function afGetMasterData()
'*  版数　　　: 001
'*  機能概要　: ﾏｽﾀﾃﾞｰﾀを取得
'*  引数　　　: xKigyoCd      :企業CD
'*			  : xKigyoShokuCd :企業食材CD
'*			  : xDBcon :DBの処理(True:DBを閉じる,False:DBを閉じない)
'*  戻り値　　: True :ﾃﾞｰﾀ取得成功
'*			  : False:ﾃﾞｰﾀ取得失敗
'*  備考　　　:
'*  更新履歴　: 2010/08/26 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xSql
Dim xResult

	afGetMasterData = False

	xSql = ""
	xSql = xSql & " SELECT  企業食材名称"
	xSql = xSql & "        ,企業食材ｶﾅ名称"
	xSql = xSql & "        ,大分類CD"
	xSql = xSql & "        ,中分類CD"
	xSql = xSql & "        ,配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & "        ,単価単位"
	xSql = xSql & "        ,発注単位"
	xSql = xSql & "        ,発注入数"
	xSql = xSql & "        ,消費税区分"
	xSql = xSql & "        ,新単価開始日"
	xSql = xSql & "        ,本部旧売価"
	xSql = xSql & "        ,本部新売価"
	xSql = xSql & "        ,店舗旧売価"
	xSql = xSql & "        ,店舗旧単価適用区分"
	xSql = xSql & "        ,店舗新売価"
	xSql = xSql & "        ,店舗新単価適用区分"
	xSql = xSql & " FROM M_業者企業食材"
	xSql = xSql & " WHERE 業者CD     = "  & apintGyoshaCd
	xSql = xSql & " AND   業者食材CD = '" & apintGShokuCd & "'"
	xSql = xSql & " AND   企業CD     = "  & xKigyoCd
	xSql = xSql & " AND   企業食材CD = '" & xKigyoShokuCd & "'"
	
	If xDBcon = True Then
		xResult = cfMkArraySearchData(xSql,apstrMstCnt,apstrMstData,True)
	Else
		xResult = cfMkArraySearchData(xSql,apstrMstCnt,apstrMstData,False)
	End If
	
	Select Case xResult
	Case SQL_DATA_NONE	'ﾃﾞｰﾀ無し処理	
		Call asErrorHTML(SQL_DATA_NONE,Cstr(apintGShokuCd))
		Exit Function
		
	Case SQL_NG 		'ｴﾗｰ時
		Call csOutputLogTxt(Err.Number, "afGetMasterData(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmfh20")
		Call asErrorHTML(SQL_NG,"")
		Exit Function
		
	End Select

	afGetMasterData = True

End Function
%>

<%
Function afToroku()
'************************************************************************
'*  関数名　　: Function afToroku()
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ登録処理
'*  引数　　　: 無し
'*  戻り値　　: True :成功
'*			  : False:失敗
'*  備考　　　:
'*  更新履歴　: 2010/08/26 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xSql
Dim xSql2
Dim xResult
Dim xCnt
Dim xIdx
Dim xIdx2
Dim xGyoshaData()	'業者食材ﾃﾞｰﾀ
Dim xGyoshaCnt		'業者食材ﾃﾞｰﾀ数
Dim xKoshinFlg		'更新ﾌﾗｸﾞ(0:更新しない,1:更新する)

	afToroku = False
	Call cfConnectDatabase	'データベース接続
	
	'業者食材ﾏｽﾀﾃﾞｰﾀを取得
	xSql = ""
	xSql = xSql & " SELECT 単価単位,発注入数,発注単位,消費税区分,発注区分,物流区分"
	xSql = xSql & " FROM M_業者食材"
	xSql = xSql & " WHERE 業者CD = " & apintGyoshaCd
	xSql = xSql & " AND   業者食材CD = '" & apintGShokuCd & "'"
	xResult = cfMkArraySearchData(xSql,xGyoshaCnt,xGyoshaData,False)
	Select Case xResult
	Case SQL_DATA_NONE	'ﾃﾞｰﾀ無し処理	
		Call asErrorHTML(SQL_DATA_NONE,Cstr(apintGShokuCd))
		Exit Function		
	Case SQL_NG 		'ｴﾗｰ時
		Call csOutputLogTxt(Err.Number, "afToroku(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmfh20")
		Call asErrorHTML(2,"")
		Exit Function
	End Select

	'作成日時・SessionIDを設定
	apstrInputTblDate   = cfSetDatetime
	apstrInputSessionId = Session.SessionID
	
	objConn.BeginTrans

	'表示している企業分をﾙｰﾌﾟ処理
	For xIdx = 0 To Ubound(apstrKensakuData,2)
		'業者企業食材ﾏｽﾀに登録済みかﾁｪｯｸ
		xSql2 = ""
		xSql2 = xSql2 & " SELECT 食材ID"
		xSql2 = xSql2 & " FROM M_業者企業食材"
		xSql2 = xSql2 & " WHERE 業者CD     = "  & apintGyoshaCd
		xSql2 = xSql2 & " AND   業者食材CD = '" & apintGShokuCd & "'"
		xSql2 = xSql2 & " AND   企業CD     = "  & apstrKensakuData(3,xIdx)
		xSql2 = xSql2 & " AND   企業食材CD = '" & apstrKensakuData(4,xIdx) & "'"
		'SQL実行
		objRS.Open xSql2,objConn
		If err<>0 Then
		'ｴﾗｰ時
			objConn.RollbackTrans
			Call csOutputLogTxt(Err.Number, "afToroku(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmfh20")
		    Call asErrorHTML(2,"")
			Call cfCloseDatabase
			Exit Function
		End If
		xSql = ""
		
		'ﾏｽﾀﾃﾞｰﾀが存在した場合
		If objRS.EOF=False Then
			objRS.Close
			'対象企業のﾏｽﾀﾃﾞｰﾀ(M_業者企業食材)を取得
			If afGetMasterData(apstrWKData(1,xIdx),apstrWKData(2,xIdx),False) = False Then
				objConn.RollbackTrans
				Call csOutputLogTxt(Err.Number, "afToroku(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmfh20")
			    Call asErrorHTML(2,"")
				Call cfCloseDatabase
				Exit Function
			End If
			
			'各項目が更新されているかﾁｪｯｸ
			xKoshinFlg = 0
			For xIdx2 = 0 To 15
				If Cstr(apstrWKData(xIdx2+3,xIdx)) <> Cstr(apstrMstData(xIdx2,0)) Then
					xKoshinFlg = 1
				End If
			Next
		
			'更新処理をおこなう
			If xKoshinFlg = 1 Then
				xSql = ""
				xSql = xSql & " UPDATE M_業者企業食材"
				xSql = xSql & " SET"
				xSql = xSql & "  業者CD                 = "  & apstrKensakuData(1,xIdx)
				xSql = xSql & ", 業者食材CD             = '" & apstrKensakuData(2,xIdx)  & "'"
				xSql = xSql & ", 企業CD                 = "  & apstrKensakuData(3,xIdx)
				xSql = xSql & ", 企業食材CD             = '" & apstrKensakuData(4,xIdx)  & "'"
				xSql = xSql & ", 業者食材名称           = '" & apstrKensakuData(5,xIdx)  & "'"
				xSql = xSql & ", 業者食材ｶﾅ名称         = '" & apstrKensakuData(6,xIdx)  & "'"
				xSql = xSql & ", 企業食材名称           = '" & apstrKensakuData(7,xIdx)  & "'"
				xSql = xSql & ", 企業食材ｶﾅ名称         = '" & apstrKensakuData(8,xIdx)  & "'"
				xSql = xSql & ", 規格                   = '" & apstrKensakuData(9,xIdx)  & "'"
				xSql = xSql & ", 規格ｶﾅ名称             = '" & apstrKensakuData(10,xIdx) & "'"
				xSql = xSql & ", 大分類CD               = "  & apstrKensakuData(11,xIdx)
				xSql = xSql & ", 中分類CD               = "  & apstrKensakuData(12,xIdx)
				xSql = xSql & ", 取扱開始日             = '" & apstrKensakuData(13,xIdx) & "'"
				xSql = xSql & ", 取扱終了日             = '" & apstrKensakuData(14,xIdx) & "'"
				xSql = xSql & ", 業者新単価開始日       = '" & apstrKensakuData(15,xIdx) & "'"
				xSql = xSql & ", 業者本部旧売価         = "  & apstrKensakuData(16,xIdx)
				xSql = xSql & ", 業者本部新売価         = "  & apstrKensakuData(17,xIdx)
				xSql = xSql & ", 業者店舗旧売価         = "  & apstrKensakuData(18,xIdx)
				xSql = xSql & ", 業者店舗新売価         = "  & apstrKensakuData(19,xIdx)
				xSql = xSql & ", 業者店舗旧単価適用区分 = "  & apstrKensakuData(20,xIdx)
				xSql = xSql & ", 業者店舗新単価適用区分 = "  & apstrKensakuData(21,xIdx)
				xSql = xSql & ", 新単価開始日           = '" & apstrKensakuData(15,xIdx) & "'"
				xSql = xSql & ", 本部旧売価             = "  & apstrKensakuData(16,xIdx)
				xSql = xSql & ", 本部新売価             = "  & apstrKensakuData(17,xIdx)
				xSql = xSql & ", 店舗旧売価             = "  & apstrKensakuData(18,xIdx)
				xSql = xSql & ", 店舗新売価             = "  & apstrKensakuData(19,xIdx)
				xSql = xSql & ", 店舗旧単価適用区分     = "  & apstrKensakuData(20,xIdx)
				xSql = xSql & ", 店舗新単価適用区分     = "  & apstrKensakuData(21,xIdx)
				xSql = xSql & ", 前回新単価開始日       = 業者前回新単価開始日"
				xSql = xSql & ", 前回本部旧売価         = 業者前回本部旧売価"
				xSql = xSql & ", 前回本部新売価         = 業者前回本部新売価"
				xSql = xSql & ", 前回店舗旧売価         = 業者前回店舗旧売価"
				xSql = xSql & ", 前回店舗新売価         = 業者前回店舗新売価"
				xSql = xSql & ", 単価単位               = "  & apstrKensakuData(22,xIdx)
				xSql = xSql & ", 発注入数               = "  & apstrKensakuData(23,xIdx)
				xSql = xSql & ", 発注単位               = "  & apstrKensakuData(24,xIdx)
				xSql = xSql & ", 消費税区分             = "  & apstrKensakuData(25,xIdx)
				xSql = xSql & ", 業者単価単位           = "  & xGyoshaData(0,0)
				xSql = xSql & ", 業者発注入数           = "  & xGyoshaData(1,0)
				xSql = xSql & ", 業者発注単位           = "  & xGyoshaData(2,0)
				xSql = xSql & ", 業者消費税区分         = "  & xGyoshaData(3,0)
				xSql = xSql & ", 業者発注区分           = "  & xGyoshaData(4,0)
				xSql = xSql & ", 業者物流区分           = "  & xGyoshaData(5,0)
				xSql = xSql & ", 諸口区分               = "  & apstrKensakuData(28,xIdx)
				xSql = xSql & ", 配送ﾊﾟﾀｰﾝCD            = "  & apstrKensakuData(29,xIdx)
				xSql = xSql & ", 商品情報管理区分       = "  & apstrKensakuData(30,xIdx)
				xSql = xSql & ", 修正ﾕｰｻﾞID             = '" & Session("LogonID")  & "'"
				xSql = xSql & ", 修正日付               = '" & apstrInputTblDate   & "'"
				xSql = xSql & ", SESSIONID              = '" & apstrInputSessionId & "'"
				xSql = xSql & " WHERE 業者CD     = "  & apintGyoshaCd
				xSql = xSql & " AND   業者食材CD = '" & apintGShokuCd & "'"
				xSql = xSql & " AND   企業CD     = "  & apstrKensakuData(3,xIdx)
				xSql = xSql & " AND   企業食材CD = '" & apstrKensakuData(4,xIdx) & "'"
			End If
		
		'ﾏｽﾀﾃﾞｰﾀが存在しない場合
		Else
			objRS.Close
			xSql = ""
			xSql = xSql & " INSERT INTO M_業者企業食材"
			xSql = xSql & " ("
			xSql = xSql & "  業者CD"
			xSql = xSql & " ,業者食材CD"
			xSql = xSql & " ,企業CD"
			xSql = xSql & " ,企業食材CD"
			xSql = xSql & " ,業者食材名称"
			xSql = xSql & " ,業者食材ｶﾅ名称"
			xSql = xSql & " ,企業食材名称"
			xSql = xSql & " ,企業食材ｶﾅ名称"
			xSql = xSql & " ,規格"
			xSql = xSql & " ,規格ｶﾅ名称"
			xSql = xSql & " ,大分類CD"
			xSql = xSql & " ,中分類CD"
			xSql = xSql & " ,取扱開始日"
			xSql = xSql & " ,取扱終了日"
			xSql = xSql & " ,業者新単価開始日"
			xSql = xSql & " ,業者本部旧売価"
			xSql = xSql & " ,業者本部新売価"
			xSql = xSql & " ,業者店舗旧売価"
			xSql = xSql & " ,業者店舗新売価"
			xSql = xSql & " ,業者前回新単価開始日"
			xSql = xSql & " ,業者前回本部旧売価"
			xSql = xSql & " ,業者前回本部新売価"
			xSql = xSql & " ,業者前回店舗旧売価"
			xSql = xSql & " ,業者前回店舗新売価"
			xSql = xSql & " ,業者店舗旧単価適用区分"
			xSql = xSql & " ,業者店舗新単価適用区分"
			xSql = xSql & " ,新単価開始日"
			xSql = xSql & " ,本部旧売価"
			xSql = xSql & " ,本部新売価"
			xSql = xSql & " ,店舗旧売価"
			xSql = xSql & " ,店舗新売価"
			xSql = xSql & " ,店舗旧単価適用区分"
			xSql = xSql & " ,店舗新単価適用区分"
			xSql = xSql & " ,前回新単価開始日"
			xSql = xSql & " ,前回本部旧売価"
			xSql = xSql & " ,前回本部新売価"
			xSql = xSql & " ,前回店舗旧売価"
			xSql = xSql & " ,前回店舗新売価"
			xSql = xSql & " ,単価単位"
			xSql = xSql & " ,発注入数"
			xSql = xSql & " ,発注単位"
			xSql = xSql & " ,消費税区分"
			xSql = xSql & " ,新二次店開始日"
			xSql = xSql & " ,二次店仕入先CD"
			xSql = xSql & " ,新二次店仕入先CD"
			xSql = xSql & " ,業者単価単位"
			xSql = xSql & " ,業者発注入数"
			xSql = xSql & " ,業者発注単位"
			xSql = xSql & " ,業者消費税区分"
			xSql = xSql & " ,業者発注区分"
			xSql = xSql & " ,業者物流区分"
			xSql = xSql & " ,業者新二次店開始日"
			xSql = xSql & " ,業者二次店仕入先CD"
			xSql = xSql & " ,業者新二次店仕入先CD"
			xSql = xSql & " ,諸口区分"
			xSql = xSql & " ,配送ﾊﾟﾀｰﾝCD"
			xSql = xSql & " ,商品情報管理区分"
			xSql = xSql & " ,登録ﾕｰｻﾞID"
			xSql = xSql & " ,登録日付"
			xSql = xSql & " ,SESSIONID"
			xSql = xSql & " ,新規作成日時"
			xSql = xSql & " )VALUES("
			xSql = xSql &        apstrKensakuData(1,xIdx)			'業者CD
			xSql = xSql & ",'" & apstrKensakuData(2,xIdx)  & "'"	'業者食材CD
			xSql = xSql & ","  & apstrKensakuData(3,xIdx)			'企業CD
			xSql = xSql & ",'" & apstrKensakuData(4,xIdx)  & "'"	'企業食材CD
			xSql = xSql & ",'" & apstrKensakuData(5,xIdx)  & "'"	'業者食材名称
			xSql = xSql & ",'" & apstrKensakuData(6,xIdx)  & "'"	'業者食材ｶﾅ名称
			xSql = xSql & ",'" & apstrKensakuData(7,xIdx)  & "'"	'企業食材名称
			xSql = xSql & ",'" & apstrKensakuData(8,xIdx)  & "'"	'企業食材ｶﾅ名称
			xSql = xSql & ",'" & apstrKensakuData(9,xIdx)  & "'"	'規格
			xSql = xSql & ",'" & apstrKensakuData(10,xIdx) & "'"	'規格ｶﾅ名称
			xSql = xSql & ","  & apstrKensakuData(11,xIdx)			'大分類CD
			xSql = xSql & ","  & apstrKensakuData(12,xIdx)			'中分類CD
			xSql = xSql & ",'" & apstrKensakuData(13,xIdx) & "'"	'取扱開始日
			xSql = xSql & ",'" & apstrKensakuData(14,xIdx) & "'"	'取扱終了日
			xSql = xSql & ",'" & apstrKensakuData(15,xIdx) & "'"	'業者新単価開始日
			xSql = xSql & ","  & apstrKensakuData(16,xIdx)			'業者本部旧売価
			xSql = xSql & ","  & apstrKensakuData(17,xIdx)			'業者本部新売価
			xSql = xSql & ","  & apstrKensakuData(18,xIdx)			'業者店舗旧売価
			xSql = xSql & ","  & apstrKensakuData(19,xIdx)			'業者店舗新売価
			xSql = xSql & ",    '9999/99/99'"						'業者前回新単価開始日
			xSql = xSql & ",     0.00"								'業者前回本部旧売価
			xSql = xSql & ",     0.00"								'業者前回本部新売価
			xSql = xSql & ",     0.00"								'業者前回店舗旧売価
			xSql = xSql & ",     0.00"								'業者前回店舗新売価
			xSql = xSql & ","  & apstrKensakuData(20,xIdx)			'業者店舗旧単価適用区分
			xSql = xSql & ","  & apstrKensakuData(21,xIdx)			'業者店舗新単価適用区分
			xSql = xSql & ",'" & apstrKensakuData(15,xIdx) & "'"	'新単価開始日
			xSql = xSql & ","  & apstrKensakuData(16,xIdx)			'本部旧売価
			xSql = xSql & ","  & apstrKensakuData(17,xIdx)			'本部新売価
			xSql = xSql & ","  & apstrKensakuData(18,xIdx)			'店舗旧売価
			xSql = xSql & ","  & apstrKensakuData(19,xIdx)			'店舗新売価
			xSql = xSql & ","  & apstrKensakuData(20,xIdx)			'店舗旧単価適用区分
			xSql = xSql & ","  & apstrKensakuData(21,xIdx)			'店舗新単価適用区分
			xSql = xSql & ",    '9999/99/99'"						'前回新単価開始日
			xSql = xSql & ",     0.00"								'前回本部旧売価
			xSql = xSql & ",     0.00"								'前回本部新売価
			xSql = xSql & ",     0.00"								'前回店舗旧売価
			xSql = xSql & ",     0.00"								'前回店舗新売価
			xSql = xSql & ","  & apstrKensakuData(22,xIdx)			'単価単位
			xSql = xSql & ","  & apstrKensakuData(23,xIdx)			'発注入数
			xSql = xSql & ","  & apstrKensakuData(24,xIdx)			'発注単位
			xSql = xSql & ","  & apstrKensakuData(25,xIdx)			'消費税区分
			xSql = xSql & ",    '9999/99/99'"						'新二次店開始日
			xSql = xSql & ",     0.00"								'二次店仕入先CD
			xSql = xSql & ",     0.00"								'新二次店仕入先CD
			xSql = xSql & ","  & xGyoshaData(0,0)					'業者単価単位
			xSql = xSql & ","  & xGyoshaData(1,0)					'業者発注入数
			xSql = xSql & ","  & xGyoshaData(2,0)					'業者発注単位
			xSql = xSql & ","  & xGyoshaData(3,0)					'業者消費税区分
			xSql = xSql & ","  & xGyoshaData(4,0)					'業者発注区分
			xSql = xSql & ","  & xGyoshaData(5,0)					'業者物流区分
			xSql = xSql & ",    '9999/99/99'"						'業者新二次店開始日
			xSql = xSql & ",     0.00"								'業者二次店仕入先CD
			xSql = xSql & ",     0.00"								'業者新二次店仕入先CD
			xSql = xSql & ","  & apstrKensakuData(28,xIdx)			'諸口区分
			xSql = xSql & ","  & apstrKensakuData(29,xIdx)			'配送ﾊﾟﾀｰﾝCD
			xSql = xSql & ","  & apstrKensakuData(30,xIdx)			'商品情報管理区分
			xSql = xSql & ",'" & Session("LogonID")  & "'"			'登録ﾕｰｻﾞID
			xSql = xSql & ",'" & apstrInputTblDate   & "'"			'登録日付
			xSql = xSql & ",'" & apstrInputSessionId & "'"			'SESSIONID
			xSql = xSql & ",'" & apstrInputTblDate   & "'"			'新規作成日時
			xSql = xSql & ")"
		End If
		
		'SQL実行
		If xSql <> "" Then
			objConn.EXECUTE xSql,xCnt
			If err = 0 Then
			'ﾛｸﾞを書く
				Call csInsLog(1,xSql,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			Else
			'ｴﾗｰ時
				objConn.RollbackTrans
				Call csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				Call asErrorHTML(2,"")
				Exit Function
			End If
		End If
	Next
	
	objConn.CommitTrans
	'データベース接続解除
	Call cfCloseDatabase	
	
	afToroku = True

End Function
%>

<%
Function afGetTani()
'************************************************************************
'*  関数名　　: function afGetTani() 
'*  版数　　　: 001
'*  機能概要　: 単位データ取得
'*  引数　　　: 無し
'*  戻り値　　: True :成功
'*			  : False:失敗
'*  備考　　　:
'*  更新履歴　: 2010/08/26 Ver 001 版数を001とする  by 神田
'************************************************************************

Dim xResult
Dim xSql
Dim xCnt
	
	afGetTani = False

	'SQL文
	xStr = ""
	xStr = xStr & " SELECT 単位CD,単位名称"
	xStr = xStr & " FROM M_単位"
	xStr = xStr & " ORDER BY 単位CD" 	
	xResult = cfMkArraySearchData(xStr,xCnt,apstrTaniData,True)
	
	Select Case xResult
	Case SQL_DATA_NONE,SQL_DATA_DEL
	'ﾃﾞｰﾀ無し処理
		Call asErrorHTML(21,"")
		Exit Function	
	Case SQL_NG
	'ｴﾗｰ時
		Call csOutputLogTxt(Err.Number, "afGetTani(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmfh20")
		Call asErrorHTML(SQL_NG,"")
		Exit Function
	End Select

	afGetTani = True
	
End Function
%>

<%	
Function afGetDaibunruiData(xKigyoCd())
'************************************************************************
'*  関数名　　: Function afGetDaibunruiData()
'*  版数　　　: 001
'*  機能概要　: 大分類・中分類ﾃﾞｰﾀを取得
'*  引数　　　: xKigyoCd:企業ｺｰﾄﾞ配列
'*  戻り値　　: True :ﾃﾞｰﾀ取得成功
'*			  : False:ﾃﾞｰﾀ取得失敗
'*  備考　　　:
'*  更新履歴　: 2010/08/26 Ver 001 版数を001とする  by 神田
'************************************************************************

Dim xSql	'SQL文字列
Dim xIdx
	
	afGetDaibunruiData = False

	'■■大分類ﾃﾞｰﾀ取得■■
	xSql = ""
	xSql = xSql & " SELECT M_大分類.企業CD,大分類CD,大分類名称"
	xSql = xSql & " FROM M_企業選択"
	xSql = xSql & " INNER JOIN M_大分類"
	xSql = xSql & " ON M_企業選択.企業CD = M_大分類.企業CD "
	xSql = xSql & " WHERE M_企業選択.仕入先CD = " & Session("wk_ComCD")
	
	For xIdx = 0 To Ubound(xKigyoCd,1)
		If xIdx = 0 Then
			xSql = xSql & " AND  (M_企業選択.企業CD   = " & Clng(xKigyoCd(xIdx))
		Else
			xSql = xSql & " OR    M_企業選択.企業CD   = " & Clng(xKigyoCd(xIdx))
		End If
	Next
	xSql = xSql & ")"		

	'確認画面作成のときは「選択なし」を項目に追加
	If apintPhase = G_CON_KAKUNIN Then
		xSql = xSql & " UNION ("
		xSql = xSql & "        SELECT M_企業選択.企業CD,0,'選択なし'"
		xSql = xSql & " FROM M_企業選択"	
		xSql = xSql & " WHERE M_企業選択.仕入先CD = " & Session("wk_ComCD")
		For xIdx = 0 To Ubound(xKigyoCd,1)
			If xIdx = 0 Then
				xSql = xSql & " AND  (M_企業選択.企業CD   = " & Clng(xKigyoCd(xIdx))
			Else
				xSql = xSql & " OR    M_企業選択.企業CD   = " & Clng(xKigyoCd(xIdx))
			End If
		Next
		xSql = xSql & "))"
	End If
	xSql = xSql & " ORDER BY M_大分類.企業CD,大分類CD"
	'検索データの取得
	apintAllDaibnuruiFlg = cfMkArraySearchData(xSql,aplntAllDaibunruiCnt,apstrAllDaibunruiData,True)
		
	Select Case apintAllDaibnuruiFlg
	Case SQL_NG
	'Dbエラー時処理
		Call csOutputLogTxt(Err.Number, "afGetDaibunruiData(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmfh20")
		Call asErrorHTML(SQL_NG,"")
		Exit Function
	End Select

	'■■中分類ﾃﾞｰﾀ取得■■
	xSql = ""
	xSql = xSql & " SELECT M_大分類.企業CD,M_大分類.大分類CD,中分類CD,中分類名称"
	xSql = xSql & " FROM M_企業選択"
	xSql = xSql & " INNER JOIN M_大分類"
	xSql = xSql & " ON M_企業選択.企業CD = M_大分類.企業CD"
	xSql = xSql & " INNER JOIN M_中分類"
	xSql = xSql & " ON  M_中分類.企業CD   = M_大分類.企業CD"
	xSql = xSql & " AND M_中分類.大分類CD = M_大分類.大分類CD"
	xSql = xSql & " WHERE M_企業選択.仕入先CD = " & Session("wk_ComCD")
	
	For xIdx = 0 To Ubound(xKigyoCd,1)
		If xIdx = 0 Then
			xSql = xSql & " AND  (M_企業選択.企業CD   = " & Clng(xKigyoCd(xIdx))
		Else
			xSql = xSql & " OR    M_企業選択.企業CD   = " & Clng(xKigyoCd(xIdx))
		End If
	Next
	xSql = xSql & ")"	
	
	'確認画面のときは「選択なし」を項目に追加
	If apintPhase = G_CON_KAKUNIN Then
		xSql = xSql & " UNION ("
		xSql = xSql & "        SELECT M_企業選択.企業CD,0,0,'選択なし'"
		xSql = xSql & " FROM M_企業選択"
		xSql = xSql & " WHERE M_企業選択.仕入先CD = " & Session("wk_ComCD")
		For xIdx = 0 To Ubound(xKigyoCd,1)
			If xIdx = 0 Then
				xSql = xSql & " AND  (M_企業選択.企業CD   = " & Clng(xKigyoCd(xIdx))
			Else
				xSql = xSql & " OR    M_企業選択.企業CD   = " & Clng(xKigyoCd(xIdx))
			End If
		Next
		xSql = xSql & "))"
	End If
	
	xSql = xSql & " ORDER BY M_大分類.企業CD,M_大分類.大分類CD,中分類CD" 
	
	'検索データの取得
	apintAllChubnuruiFlg = cfMkArraySearchData(xSql,aplntAllChubunruiCnt,apstrAllChubunruiData,True)
		
	Select Case apintAllChubnuruiFlg
	Case SQL_NG
	'Dbエラー時処理
		Call csOutputLogTxt(Err.Number, "afGetDaibunruiData(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmfh20")
		Call asErrorHTML(SQL_NG,"")
		Exit Function
	End Select
	

	afGetDaibunruiData = True

End Function
%>

<%
Function afGetHaisoData(xKigyoCd())
'************************************************************************
'*  関数名　　: Function afGetHaisoData() 
'*  版数　　　: 001
'*  機能概要　: 配送ﾊﾟﾀｰﾝﾃﾞｰﾀ取得
'*  引数　　　: xKigyoCd:企業ｺｰﾄﾞ配列
'*  戻り値　　: True :ﾃﾞｰﾀ取得成功
'*			  : False:ﾃﾞｰﾀ取得失敗
'*  備考　　　:
'*  更新履歴　: 2010/08/26 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xSql
Dim xIdx

	afGetHaisoData = False

	xSql = ""
	xSql = xSql & " SELECT  M_企業.企業CD"
	xSql = xSql & "        ,M_仕入先配送パターン.配送パターンCD"
	xSql = xSql & "        ,M_仕入先配送パターン.配送パターン名称"
	xSql = xSql & " FROM M_仕入先配送パターン"
	xSql = xSql & " INNER JOIN M_企業"
	xSql = xSql & " ON M_企業.企業CD = M_仕入先配送パターン.企業CD"
	xSql = xSql & " WHERE M_仕入先配送パターン.仕入先CD = " & apintGyoshaCd

	For xIdx = 0 To Ubound(xKigyoCd,1)
		If xIdx = 0 Then
			xSql = xSql & " AND  (M_仕入先配送パターン.企業CD   = " & Clng(xKigyoCd(xIdx))
		Else
			xSql = xSql & " OR    M_仕入先配送パターン.企業CD   = " & Clng(xKigyoCd(xIdx))
		End If
	Next
	xSql = xSql & ")"
	xSql = xSql & " UNION"
	xSql = xSql & "       ( SELECT 企業CD,0,'基本配送'"
	xSql = xSql & "         FROM M_企業選択"
	xSql = xSql & "         WHERE M_企業選択.仕入先CD = " & apintGyoshaCd

	For xIdx = 0 To Ubound(xKigyoCd,1)
		If xIdx = 0 Then
			xSql = xSql & " AND  (M_企業選択.企業CD   = " & Clng(xKigyoCd(xIdx))
		Else
			xSql = xSql & " OR    M_企業選択.企業CD   = " & Clng(xKigyoCd(xIdx))
		End If
	Next
	xSql = xSql & "))"
	xSql = xSql & " ORDER BY M_企業.企業CD ASC,"
	xSql = xSql & "          M_仕入先配送パターン.配送パターンCD ASC"

	' 検索データを取得
	apintAllHaisoFlg = cfMkArraySearchData(xSql,aplngAllHaisoCnt,apstrAllHaisoData,true)

	If apintAllHaisoFlg <> SQL_SUCCESS Then
		Call csOutputLogTxt(Err.Number, "afGetHaisoData(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmfh20")
		Call asErrorHTML(SQL_NG,"")
		Exit Function
	End If

	afGetHaisoData = True

End Function
%>

<%
Function afGetLenByte(xObjct())
'************************************************************************
'*  関数名　　: Function afGetLenByte() 
'*  版数　　　: 001
'*  機能概要　: ﾊﾞｲﾄ数を求める
'*  引数　　　: xObjct:ﾊﾞｲﾄ数を求める文字列
'*  戻り値　　: ﾊﾞｲﾄ数
'*  備考　　　:
'*  更新履歴　: 2010/08/26 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xIdx
Dim xstrChr

	afGetLenByte = 0 
	If Trim(xObjct) <> "" Then 
	     For xIdx = 1 To Len(xObjct) 
	          xstrChr = Mid(xObjct, xIdx, 1) 
	          '２バイト文字は＋２ 
	          If (Asc(xstrChr) And &HFF00) <> 0 Then 
	               afGetLenByte = afGetLenByte + 2 
	          Else 
	               afGetLenByte = afGetLenByte + 1 
	          End If 
	     Next 
	End If

End Function
%>

<%
'■■■■■■■■■■■■■■■■■■■■■■■■■■
'■					html関数部					   ■
'■■■■■■■■■■■■■■■■■■■■■■■■■■
%>
<%	
Sub asMakeHtmlGShoku()
'************************************************************************
'*  関数名　　: Sub asMakeHtmlGShoku()
'*  版数　　　: 001
'*  機能概要　: 業者食材情報部html作成
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2010/08/26 Ver 001 版数を001とする  by 神田
'************************************************************************
%>

<table align="center" border="1" cellspacing="1" cellpadding="1" width="820px"
	 bordercolor="<%=MASTER_TABLE_BORDERCOLOR%>" bordercolordark="<%=MASTER_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=MASTER_TABLE_BORDERCOLORLIGHT%>">
	<%'--見出し部--%>
	<tr bgcolor="<%=MASTER_TABLE_TITLE%>" height="20px">
		<td width="13%" height="14px" align="center" bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">業者食材ｺｰﾄﾞ</font>
		</td>
		<td width="27%" height="14px" align="center" bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">業者食材名称</font>
		</td>
		<td width="15%" height="14px" align="center" bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">規格</font>
		</td>
		<td width="25%" height="14px" align="center" bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">規格カナ名称</font>
		</td>
		<td width="10%" height="14px" align="center" bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">消費税区分</font>
		</td>
		<td width="10%" height="14px" align="center" bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">諸口区分</font>
		</td>
	</tr>
	<%'--明細部--%>
	<tr bgcolor="<%=MASTER_TABLE_FIELD%>" height="20px">
		<!--業者食材コード-->
		<td width="13%" height="14px" align="left">
			<%=apintGShokuCd%>
			&nbsp
		</td>
		<!--業者食材名称-->
		<td width="27%" height="14px" align="left">
			<%=apstrGShokuNm%>
			&nbsp
		</td>
		<!--規格-->
		<td width="15%" height="14px" align="left">
			<%=apstrKikaku%>
			&nbsp
		</td>
		<!--規格カナ名称-->
		<td width="25%" height="14px" align="left" valign="middle">
			<%=apstrKikakuKana%>
			&nbsp
		</td>
		<!--消費税区分-->
		<td width="10%" height="14px" align="right">
			<%Select Case Cint(apstrGZeiKbn)%>
			<%Case 0%>
				外税
  			<%Case 1%>
  				内税
			<%Case 2%>
				非課税
			<%End Select%>
			&nbsp
		</td>
		<!--諸口区分-->
		<td width="10%" height="14px" align="right">
			<%If Cint(apstrShokuchiKbn) <> 0 Then%>
				諸口
			<%End If%>
			&nbsp
		</td>
	</tr>
</table>

<%'===hidden項目===%>
<input type="hidden" name="hidGyoshaCd"		value="<%=apintGyoshaCd%>">			<%'業者CD%>
<input type="hidden" name="hidGSyokuzaiCD"	value="<%=apintGShokuCd%>">			<%'業者食材CD%>
<input type="hidden" name="hidGShokuNm"		value="<%=apstrGShokuNm%>">			<%'業者食材名称%>
<input type="hidden" name="hidKikaku"		value="<%=apstrKikaku%>">			<%'規格%>
<input type="hidden" name="hidKikakuKana"	value="<%=apstrKikakuKana%>">		<%'規格ｶﾅ名称%>
<input type="hidden" name="hidGZeiKbn"		value="<%=Cint(apstrGZeiKbn)%>">	<%'消費税区分%>
<input type="hidden" name="hidShokuchi"		value="<%=Cint(apstrShokuchiKbn)%>"><%'諸口区分%>

<%
End Sub
%>

<%	
Sub asMakeHtmlToroku()
'************************************************************************
'*  関数名　　: Sub asMakeHtmlToroku()
'*  版数　　　: 001
'*  機能概要　: 業者企業食材登録部html作成
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2010/08/26 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xShinkiKigyoCnt	'全新規企業数
Dim xIdx

	'企業数によって、ﾃｰﾌﾞﾙ横幅をｾｯﾄ
	Select Case apintKigyoCnt
	
	Case 1
		apintTblWidth = ""
		apintDivWidth = ""
		apstrDivOption = ""
	Case 2
		apintTblWidth = ""
		If apintPhase <> G_CON_KAKUNIN Then	'入力画面作成時
			apstrDivOption = ""	
			apintDivWidth = ""
		Else
			apstrDivOption = "overflow-x:scroll;"
			apintDivWidth = "673px"
		End If
	Case 3
		apintTblWidth = "850px"
		apintDivWidth = "673px"
		If apintPhase <> G_CON_KAKUNIN Then	'入力画面作成時
			apstrDivOption = ""	
		Else
			apstrDivOption = "overflow-x:scroll;"
		End If
	Case Else
		apintTblWidth = "850px"
		apintDivWidth = "673px"
		apstrDivOption = "overflow-x:scroll;"
	End Select
	
	'全新規企業数をｾｯﾄ
	If apintPhase <> G_CON_KAKUNIN Then	'入力画面作成時
		xShinkiKigyoCnt = 0
		For xIdx = 0 To Ubound(apstrKensakuData,2)
			If Cstr(apstrKensakuData(0,xIdx)) = "0" Then	'新規時
				xShinkiKigyoCnt = xShinkiKigyoCnt + 1
			End If
		Next
	End If
%>

<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="500px" width="<%=apintTblWidth%>">
<tr height="10px"><td></td></tr>
<%If apintPhase <> G_CON_KAKUNIN Then%>
<tr>
	<td NOWRAP align="right" colspan="2">
		<input type="button" value="更新" style="HEIGHT: 25px; WIDTH: 110px" id="btnKoshin_1" name="btnKoshin_1"
		 onclick="frmMeisai.hidPhase.value=<%=G_CON_KAKUNIN%>;if (csjChkKakunin(<%=apintShiKigyoCnt%>,<%=apintKigyoCnt%>)){frmMeisai.submit();asjKensakuBtn(0);};">
	</td>
</tr>
<tr height="10px"><td></td></tr>
<%Else	'確認画面作成時%>
<tr>
	<td NOWRAP align="center" colspan="2">
		<input type="button" value="更新" style="HEIGHT: 25px; WIDTH: 110px" id="btnKoshin_2" name="btnKoshin_2"
		 onclick="frmMeisai.hidPhase.value=<%=G_CON_KOSHIN%>;frmMeisai.submit();">
		 <input type="button" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="btnBack" name="btnBack"
		 onclick="frmMeisai.hidPhase.value=<%=G_CON_MODORU%>;frmMeisai.submit();asjKensakuBtn(1);">
	</td>
</tr>
<tr height="10px"><td></td></tr>
<tr>
	<td NOWRAP align="center" colspan="2">
		<font color=red>以下の内容を更新しますか？</font>
	</td>
</tr>
<%End If%>
<tr>
	<td valign="top" align="left" width="170px">
		<%'==========見出し部==============================%>
		<table ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<%=MASTER_TABLE_BORDERCOLOR%>"
		 bordercolordark="<%=MASTER_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=MASTER_TABLE_BORDERCOLORLIGHT%>">
			<tr>
				<td noWrap width="160px" height="22px" bgcolor="<%=MASTER_TABLE_TITLE%>">
					<font color="white">更新区分</font>
				</td>
			</tr>
			<tr>
				<td noWrap width="160px" height="22px" bgcolor="<%=MASTER_TABLE_TITLE%>">
					<font color="white">対象企業</font>
				</td>
			</tr>
			<tr>
				<td noWrap width="160px" height="22px" bgcolor="<%=MASTER_TABLE_TITLE%>">
				<table width="160px" CELLSPACING="0" CELLPADDING="0">
				<tr><td>
					<font color="white">企業食材ｺｰﾄﾞ</font>
				</td>
				<td>
					<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17" align="right">
				</td></tr>
				</table>
				</td>
			</tr>
			<tr>
				<td noWrap width="160px" height="22px" bgcolor="<%=MASTER_TABLE_TITLE%>">
				<table width="160px" CELLSPACING="0" CELLPADDING="0">
				<tr><td>
					<font color="white">企業食材名称</font>
				</td>
				<td>
					<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17" align="right">
				</td></tr>
				</table>
				</td>
			</tr>
			<tr>
				<td noWrap width="160px" height="22px" bgcolor="<%=MASTER_TABLE_TITLE%>">
				<table width="160px" CELLSPACING="0" CELLPADDING="0">
				<tr><td>
					<font color="white">企業食材カナ名称</font>
				</td>
				<td>
					<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17" align="right">
				</td></tr>
				</table>
				</td>
			</tr>
			<tr>
				<td noWrap width="160px" height="22px" bgcolor="<%=MASTER_TABLE_TITLE%>">
					<font color="white">大分類</font>
				</td>
			</tr>
			<tr>
				<td noWrap width="160px" height="22px" bgcolor="<%=MASTER_TABLE_TITLE%>">
					<font color="white">中分類</font>
				</td>
			</tr>
			<tr>
				<td noWrap width="160px" height="22px" bgcolor="<%=MASTER_TABLE_TITLE%>">
					<font color="white">配送パターン</font>
				</td>
			</tr>
			<tr>
				<td noWrap width="160px" height="22px" bgcolor="<%=MASTER_TABLE_TITLE%>">
					<font color="white">単価単位</font>
				</td>
			</tr>
			<tr>
				<td noWrap width="160px" height="22px" bgcolor="<%=MASTER_TABLE_TITLE%>">
					<font color="white">発注単位</font>
				</td>
			</tr>
			<tr>
				<td noWrap width="160px" height="22px" bgcolor="<%=MASTER_TABLE_TITLE%>">
				<table width="160px" CELLSPACING="0" CELLPADDING="0">
				<tr><td>
					<font color="white">発注入数</font>
				</td>
				<td>
					<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17" align="right">
				</td></tr>
				</table>
				</td>
			</tr>
			<tr>
				<td noWrap width="160px" height="22px" bgcolor="<%=MASTER_TABLE_TITLE%>">
					<font color="white">消費税区分</font>
				</td>
			</tr>
			<tr>
				<td noWrap width="160px" height="22px" bgcolor="<%=MASTER_TABLE_TITLE%>">
					<font color="white">新単価開始日</font>
				</td>
			</tr>
			<tr>
				<td noWrap width="160px" height="22px" bgcolor="<%=MASTER_TABLE_TITLE%>">
				<table width="160px" CELLSPACING="0" CELLPADDING="0">
				<tr><td>
					<font color="white">本部売価</font>
				</td>
				<td>
					<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17" align="right">
				</td></tr>
				</table>
				</td>
			</tr>
			<tr>
				<td noWrap width="160px" height="22px" bgcolor="<%=MASTER_TABLE_TITLE%>">
					<font color="white">本部新売価</font>
				</td>
			</tr>
			<tr>
				<td noWrap width="160px" height="46px" bgcolor="<%=MASTER_TABLE_TITLE%>">
				<table width="160px" CELLSPACING="0" CELLPADDING="0">
				<tr><td>
					<font color="white">店舗売価</font>
				</td>
				<td>
					<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17" align="right">
				</td></tr>
				</table>
				</td>
			</tr>
			<tr>
				<td noWrap width="160px" height="46px" bgcolor="<%=MASTER_TABLE_TITLE%>">
					<font color="white">店舗新売価</font>
				</td>		
			</tr>
		</table>
	</td>
	<td valign="top" align="left">
		<%'==========明細部==============================%>
		<%
		'入力画面作成
		If apintPhase <> G_CON_KAKUNIN Then
			Call asMakeHtmlDataShinki
			
		'確認画面作成	
		Else		
			Call asMakeHtmlKakunin
		End If
		%>
	</td>
</tr>
</table>
		<%'==========hidden項目==============================%>
		<input type="hidden" name="hidPhase">
		<input type="hidden" name="hidKigyoCd_Del">	<%'削除する企業CD%>

<%
End Sub
%>

<%	
Sub asMakeHtmlDataShinki()
'************************************************************************
'*  関数名　　: Sub asMakeHtmlDataShinki()
'*  版数　　　: 001
'*  機能概要　: 新規画面作成時の明細部html
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2010/08/26 Ver 001 版数を001とする  by 神田
'************************************************************************

Dim xIdx	'ｶｳﾝﾀ
Dim xIdx2
Dim xCnt
Dim xCnt1
Dim xCnt2
Dim xTemp
Dim xShinKigyoCnt	'新規企業数

xShinKigyoCnt	= 0	'新規企業数

%>
<div id="Layer_Right" style="width:<%=apintDivWidth%>; height:418px; <%=apstrDivOption%>">
<table ALIGN="left" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<%For xIdx2 = 0 To Ubound(apstrKensakuData,2)%>
		<td noWrap>
		<table width="220px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<%=MASTER_TABLE_BORDERCOLOR%>" 
			 bordercolordark="<%=MASTER_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=MASTER_TABLE_BORDERCOLORLIGHT%>">
		<input type="hidden" name="hidKigyoCd" value="<%=apstrKensakuData(3,xIdx2)%>">
		
		<%
		'■■大分類・中分類・配送ﾃﾞｰﾀを配列にｾｯﾄ■■
		'○○大分類ｺｰﾄﾞをｾｯﾄ○○
		Erase apstrDaibunruiData	'配列の初期化
		xCnt1 = 0
		'大分類ﾃﾞｰﾀ存在ﾁｪｯｸ
		If apintAllDaibnuruiFlg <> SQL_DATA_NONE Then	'ﾃﾞｰﾀが存在
			For xCnt = 0 To Ubound(apstrAllDaibunruiData,2)
				If Cstr(apstrAllDaibunruiData(0,xCnt)) = Cstr(apstrKensakuData(3,xIdx2)) Then	'企業ｺｰﾄﾞが一致した時
					Redim preserve apstrDaibunruiData(Ubound(apstrAllDaibunruiData,1),xCnt1)
					For xCnt2 = 0 To Ubound(apstrAllDaibunruiData,1)
						apstrDaibunruiData(xCnt2,xCnt1) = Cstr(apstrAllDaibunruiData(xCnt2,xCnt))
					Next
					xCnt1 = xCnt1 + 1
				End If
			Next
		End If
		aplntDaibunruiCnt = xCnt1
		
		'○○中分類ｺｰﾄﾞをｾｯﾄ○○
		Erase apstrChubunruiData	'配列の初期化
		xCnt1 = 0
		'中分類ﾃﾞｰﾀ存在ﾁｪｯｸ
		If apintAllChubnuruiFlg <> SQL_DATA_NONE Then	'ﾃﾞｰﾀが存在
			For xCnt = 0 To Ubound(apstrAllChubunruiData,2)
				If Cstr(apstrAllChubunruiData(0,xCnt)) = Cstr(apstrKensakuData(3,xIdx2)) Then	'企業ｺｰﾄﾞが一致した時
					Redim preserve apstrChubunruiData(Ubound(apstrAllChubunruiData,1),xCnt1)
					For xCnt2 = 0 To Ubound(apstrAllChubunruiData,1)
						apstrChubunruiData(xCnt2,xCnt1) = Cstr(apstrAllChubunruiData(xCnt2,xCnt))
					Next
					xCnt1 = xCnt1 + 1
				End If
			Next
		End If

		If xCnt1 > 0 Then	'ﾃﾞｰﾀが存在
			apintChubnuruiFlg = SQL_SUCCESS
		Else	'ﾃﾞｰﾀが存在しない
			apintChubnuruiFlg = SQL_DATA_NONE
		End If
		
		'○○配送ｺｰﾄﾞをｾｯﾄ○○
		Erase apstrHaisoData
		xCnt1 = 0
		For xCnt = 0 To Ubound(apstrAllHaisoData,2)
			If Cstr(apstrAllHaisoData(0,xCnt)) = Cstr(apstrKensakuData(3,xIdx2)) Then	'企業ｺｰﾄﾞが一致した時
				Redim preserve apstrHaisoData(Ubound(apstrAllHaisoData,1),xCnt1)
				For xCnt2 = 0 To Ubound(apstrAllHaisoData,1)
					apstrHaisoData(xCnt2,xCnt1) = Cstr(apstrAllHaisoData(xCnt2,xCnt))
				Next
				xCnt1 = xCnt1 + 1
			End If
		Next
		aplngHaisoCnt = xCnt1	'ﾃﾞｰﾀ件数をｾｯﾄ
		
		cgstrSecondValueNm	= "jChubunrui_" & xIdx2		'子リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm	= "jChubunruiNm_" & xIdx2	'子リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "jChubunruiCnt_" & xIdx2	'子リスト親毎カウント JAVA格納配列名
		call csChgSecondListValue
		'++++++++++++++++++++++++++++++++++++++++
			'GLOBAL変数にセットする(子)
			call csMoveArray(apstrDaibunruiData,cgintFirst)
			call csMoveArray(apstrChubunruiData,cgintSecond)
			call csMakeSecondArray(apintChubnuruiFlg,aplntDaibunruiCnt,1,1,2,3)
		'++++++++++++++++++++++++++++++++++++++++
		
		'■■背景色を決定■■
		If Cstr(apstrKensakuData(0,xIdx2)) = "0" Then	'新規時
			apstrBGColor = G_CON_NEW_BGCOLOR
			xShinKigyoCnt = xShinKigyoCnt + 1
		Else
			apstrBGColor = G_CON_UPD_BGCOLOR
		End If
		%>
		
			<!--更新区分-->
			<tr>
				<td noWrap width="220px" height="22px" bgcolor="<%=apstrBGColor%>">
				<%If Cstr(apstrKensakuData(0,xIdx2)) = "0" Then	'新規時%>
					新規登録
				<%Else	'修正時%>
					修正
				<%End If%>
				<input type="hidden" name="hidKoshinKbn" value="<%=apstrKensakuData(0,xIdx2)%>">
				</td>
			</tr>
			
			<!--対象企業-->
			<tr>
				<td noWrap width="220px" height="22px" bgcolor="<%=apstrBGColor%>">
				<table CELLSPACING="0" CELLPADDING="0">
				<tr><td width="120px">
					<%=apstrKensakuData(31,xIdx2)%>
				</td>
				<td>
					<input type="button" value="削除" style="HEIGHT:18px; WIDTH:30px; font-size:11.5px" id="btnDel_<%=xIdx2%>" name="btnDel_<%=xIdx2%>"
					 onclick="frmMeisai.hidPhase.value=<%=G_CON_DEL%>;asjSetDelKigyoCd(<%=apstrKensakuData(3,xIdx2)%>);asjCheckDel(<%=apintKigyoCnt%>);frmMeisai.submit();">
				</td>
				<td>
					<input type="button" value="入力リセット" style="HEIGHT:18px; WIDTH:60px; font-size:11.5px" id="btnReset_<%=xIdx2%>" name="btnReset_<%=xIdx2%>"
					 onclick="asjSetRst(<%=xIdx2%>,<%=xShinKigyoCnt%>,<%=Cstr(apstrKensakuData(0,xIdx2))%>,<%=apstrKensakuCnt%>)">
				</td></tr>
				</table>
				</td>
			</tr>
			
			<!--企業食材ｺｰﾄﾞ-->
			<tr>
				<td noWrap width="220px" height="22px" bgcolor="<%=apstrBGColor%>">
				<%If Cstr(apstrKensakuData(0,xIdx2)) = "0" Then	'新規時%>
					<%If apintPhase = G_CON_SHINKI Then	'新規画面作成時%>
						<input name="txtKShokuzaiCd" maxlength="13" value="<%=apintGShokuCd%>" style="HEIGHT:18px; WIDTH:110px">
					<%Else%>
						<input name="txtKShokuzaiCd" maxlength="13" value="<%=Cstr(apstrKensakuData(4,xIdx2))%>" style="HEIGHT:18px; WIDTH:110px">
					<%End If%>
				<%Else	'修正時%>
					<%=apstrKensakuData(4,xIdx2)%>
				<%End If%>
				</td>
			</tr>
			
			<!--企業食材名称-->
			<tr>
				<td noWrap width="220px" height="22px" bgcolor="<%=apstrBGColor%>">
					<input name="txtKShokuzaiNm" maxlength="50" value="<%=apstrKensakuData(7,xIdx2)%>" style="HEIGHT:18px; WIDTH:200px">
				</td>
			</tr>
			
			<!--企業食材ｶﾅ名称-->
			<tr>
				<td noWrap width="220px" height="22px" bgcolor="<%=apstrBGColor%>">
					<input name="txtKShokuKana" maxlength="50" value="<%=apstrKensakuData(8,xIdx2)%>" style="HEIGHT:18px; WIDTH:200px">
				</td>
			</tr>
			
			<!--大分類-->
			<tr>
				<td noWrap width="220px" height="22px" bgcolor="<%=apstrBGColor%>">
					<select size="1" name="selDaibunrui" style="HEIGHT: 18px; WIDTH: 160px"
					<%If Ubound(apstrKensakuData,2) = 0 Then%>
						onchange="csChgSecondListValue(frmMeisai.selChubunrui,this.selectedIndex,null,true,true,jChubunrui_<%=xIdx2%>,jChubunruiNm_<%=xIdx2%>,jChubunruiCnt_<%=xIdx2%>);"
					<%Else%>
						onchange="csChgSecondListValue(frmMeisai.selChubunrui(<%=xIdx2%>),this.selectedIndex,null,true,true,jChubunrui_<%=xIdx2%>,jChubunruiNm_<%=xIdx2%>,jChubunruiCnt_<%=xIdx2%>);"
					<%End If%>
					>
					<%Call csMakeList(apstrDaibunruiData,1,2,clng(apstrKensakuData(11,xIdx2)),true,aplntDaibunruiCnt)%>
					</select>
				</td>
			</tr>
			
			<!--中分類-->
			<tr>
				<td noWrap width="220px" height="22px" bgcolor="<%=apstrBGColor%>">
					<select size="1" name="selChubunrui" style="HEIGHT: 18px; WIDTH: 160px">
					</select>
				</td>
			</tr>
			
			<!--配送ﾊﾟﾀｰﾝ-->
			<tr>
				<td noWrap width="220px" height="22px" bgcolor="<%=apstrBGColor%>">
					<select size="1" name="selHaiso" style="HEIGHT:18px; WIDTH: 200px">
					<%Call csMakeList(apstrHaisoData,1,2,apstrKensakuData(29,xIdx2),false,aplngHaisoCnt)%>
					</select>
				</td>
			</tr>
			
			<!--単価単位-->
			<tr>
				<td noWrap width="220px" height="22px" bgcolor="<%=apstrBGColor%>">
					<select size="1" name="selTankaTani" style="HEIGHT: 18px; WIDTH: 160px">
					<%xIdx = 0%>
					<%Do until xIdx > Ubound(apstrTaniData,2)%>
						<%If Clng(apstrTaniData(0,xIdx)) = Clng(apstrKensakuData(22,xIdx2)) Then%>
							<option value="<%=apstrTaniData(0,xIdx)%>" selected><%=apstrTaniData(1,xIdx)%></option>
						<%Else%>
							<option value="<%=apstrTaniData(0,xIdx)%>"><%=apstrTaniData(1,xIdx)%></option>
						<%End if
						xIdx = xIdx + 1%>
					<%Loop%>
				</select>
				</td>
			</tr>
			
			<!--発注単位-->
			<tr>
				<td noWrap width="220px" height="22px" bgcolor="<%=apstrBGColor%>">
					<select size="1" name="selHacchuTani" style="HEIGHT: 18px; WIDTH: 160px">
					<%xIdx = 0%>
					<%Do until xIdx > Ubound(apstrTaniData,2)%>
						<%If Clng(apstrTaniData(0,xIdx)) = Clng(apstrKensakuData(24,xIdx2)) Then%>
							<option value="<%=apstrTaniData(0,xIdx)%>" selected><%=apstrTaniData(1,xIdx)%></option>
						<%Else%>
							<option value="<%=apstrTaniData(0,xIdx)%>"><%=apstrTaniData(1,xIdx)%></option>
						<%End If 
						xIdx = xIdx + 1%>
					<%Loop%>
					</select>
				</td>
			</tr>
			
			<!--発注入数-->
			<tr>
				<td noWrap width="220px" height="22px" bgcolor="<%=apstrBGColor%>">
					<input name="txtHacchuIri" maxlength="10" value="<%=Formatnumber(apstrKensakuData(23,xIdx2),3,-1,0,0)%>" style="width:100;height:18px;text-align:right">
				</td>
			</tr>
			
			<!--消費税区分-->
			<tr>
				<td noWrap width="220px" height="22px" bgcolor="<%=apstrBGColor%>">
					<select size="1" name="selSZeiKbn" style="HEIGHT: 18px; WIDTH: 160px">
					<%If Clng(apstrKensakuData(25,xIdx2)) = 0 Then%>
						<option value="0" selected>外税</option>
					<%Else%>
						<option value="0">外税</option>
					<%End If%>
 						<%If Clng(apstrKensakuData(25,xIdx2)) = 1 Then%>
					<option value="1" selected>内税</option>
					<%Else%>
						<option value="1">内税</option>
					<%End If%>
					<%If Clng(apstrKensakuData(25,xIdx2)) = 2 Then%>
						<option value="2" selected>非課税</option>
					<%Else%>
						<option value="2">非課税</option>
					<%End If%>
					</select>
				</td>
			</tr>
			
			<!--新単価開始日-->
			<tr>
				<td noWrap width="220px" height="22px" bgcolor="<%=apstrBGColor%>">
					<%'年Toセット
					If left(apstrKensakuData(15,xIdx2),4) = "9999" Then
						xTemp = ""
					Else
						xTemp = left(apstrKensakuData(15,xIdx2),4)
					End If%>
					<input type="4" maxlength="4" name="txtNewStartYear" style="text-align:right; HEIGHT: 18px; WIDTH: 55px"
						value="<%=xTemp%>">年
	
					<%'月Toセット%>
					<select size="1" name="selNewStartMonth" style="HEIGHT: 18px; WIDTH: 40px">
					<%If mid(apstrKensakuData(15,xIdx2),6,2) = "" Then%> 
						<option value="99" selected>　</option>
					<%Else%>
						<option value="99">　</option>
					<%End If%>
					<%For xIdx = 1 To 12%>
						<%If right("00" & xIdx,2) = mid(apstrKensakuData(15,xIdx2),6,2) Then%>
							<option value="<%=right("00" & xIdx,2)%>" selected><%=xIdx%></option>
						<%Else%>
							<option value="<%=right("00" & xIdx,2)%>"><%=xIdx%></option>
						<%End If%>			
					<%Next%>
					</select>月
	
					<%'日Toセット%>
					<select size="1" name="selNewStartDay" style="HEIGHT: 18px; WIDTH: 40px">
					<%If ( right(apstrKensakuData(15,xIdx2),2) = "") Then%> 
						<option value="99" selected>　</option>
					<%Else%>
						<option value="99">　</option>
					<%End If%>
					<%For xIdx = 1 To 31%>
						<%If right("00" & xIdx,2) = right(apstrKensakuData(15,xIdx2),2) Then%>
							<option value="<%=right("00" & xIdx,2)%>" selected><%=xIdx%></option>
						<%Else%>
							<option value="<%=right("00" & xIdx,2)%>"><%=xIdx%></option>
						<%End If%>
					<%Next%>
					</select>日
				</td>
			</tr>
			
			<!--本部売価-->
			<tr>
				<td noWrap width="220px" height="22px" bgcolor="<%=apstrBGColor%>">
					<input name="txtHonbuBaika" maxlength="10" value="<%=Formatnumber(apstrKensakuData(16,xIdx2),2,-1,0,0)%>" style="width:100;height:18px;text-align:right"
					 onchange="asjChangeBaika('0',<%=xIdx2%>,<%=apstrKensakuCnt%>)">
				</td>
			</tr>
			
			<!--本部新売価-->
			<tr>
				<td noWrap width="220px" height="22px" bgcolor="<%=apstrBGColor%>">
					<input name="txtNewHonbuBaika" maxlength="10" value="<%=Formatnumber(apstrKensakuData(17,xIdx2),2,-1,0,0)%>" style="width:100;height:18px;text-align:right"
					 onchange="asjChangeBaika('1',<%=xIdx2%>,<%=apstrKensakuCnt%>)">
				</td>
			</tr>
			
			<!--店舗売価-->
			<tr>
				<td noWrap width="220px" height="22px" bgcolor="<%=apstrBGColor%>">
					<input name="txtTenpoBaika" maxlength="10" value="<%=Formatnumber(apstrKensakuData(18,xIdx2),2,-1,0,0)%>" style="width:100;height:18px;text-align:right">
				</td>
			</tr>
			<tr>
				<td noWrap width="220px" height="22px" bgcolor="<%=apstrBGColor%>">
					<input type="radio" value=0 name="rdoTenpoBaika_<%=xIdx2+1%>"
					<%If apstrKensakuData(20,xIdx2) = "0" Then %>
						checked
					<%End If%> >UP率(%)</input>
					<input type="radio" value=1 name="rdoTenpoBaika_<%=xIdx2+1%>"
					<%If apstrKensakuData(20,xIdx2) = "1" Then%>
							checked
					<%End If%> >UP金額</input>
					<input type="radio" value=2 name="rdoTenpoBaika_<%=xIdx2+1%>"
					<%If apstrKensakuData(20,xIdx2) <> "0" And apstrKensakuData(20,xIdx2) <> "1" Then%>
							checked
					<%End If%> >固定金額</input>
					<input type="hidden" name="hidTenpoBaika" value="<%'取得ﾃﾞｰﾀを代入する%>">
				</td>
			</tr>
			
			<!--店舗新売価-->
			<tr>
				<td noWrap width="220px" height="22px" bgcolor="<%=apstrBGColor%>">
					<input name="txtNewTenpoBaika" maxlength="10" value="<%=Formatnumber(apstrKensakuData(19,xIdx2),2,-1,0,0)%>" style="width:100;height:18px;text-align:right">
				</td>
			</tr>
			<tr>
				<td noWrap width="220px" height="22px" bgcolor="<%=apstrBGColor%>">
					<input type="radio" value="0" name="rdoNewTenpoBaika_<%=xIdx2+1%>"
					<%If apstrKensakuData(21,xIdx2) = "0" Then %>
						checked
					<%End If%> >UP率(%)</input>
					<input type="radio" value="1" name="rdoNewTenpoBaika_<%=xIdx2+1%>"
					<%If apstrKensakuData(21,xIdx2) = "1" Then%>
							checked
					<%End If%> >UP金額</input>
					<input type="radio" value="2" name="rdoNewTenpoBaika_<%=xIdx2+1%>"
					<%If apstrKensakuData(21,xIdx2) <> "0" And apstrKensakuData(21,xIdx2) <> "1" Then%>
							checked
					<%End If%> >固定金額</input>
					<input type="hidden" name="hidNewTenpoBaika" value="<%'取得ﾃﾞｰﾀを代入する%>">
				</td>
			</tr>
			
			<%'ﾘｾｯﾄﾎﾞﾀﾝ用hidden項目%>
			<input type="hidden" name="hidRstKShokuzaiCd"		value="<%=apstrKensakuData(4,xIdx2)%>">							<%'企業食材ｺｰﾄﾞ%>
			<input type="hidden" name="hidRstKShokuzaiNm"		value="<%=apstrKensakuData(7,xIdx2)%>">							<%'企業食材名称%>
			<input type="hidden" name="hidRstKShokuKana"		value="<%=apstrKensakuData(8,xIdx2)%>">							<%'企業食材ｶﾅ名称%>
			<input type="hidden" name="hidRstDaibunrui"			value="<%=Clng(apstrKensakuData(11,xIdx2))%>">					<%'大分類ｺｰﾄﾞ%>
			<input type="hidden" name="hidRstChubunrui"			value="<%=Clng(apstrKensakuData(12,xIdx2))%>">					<%'中分類ｺｰﾄﾞ%>
			<input type="hidden" name="hidRstHaiso"				value="<%=apstrKensakuData(29,xIdx2)%>">						<%'配送ﾊﾟﾀｰﾝ%>
			<input type="hidden" name="hidRstTankaTani"			value="<%=Clng(apstrKensakuData(22,xIdx2))%>">					<%'単価単位%>
			<input type="hidden" name="hidRstHacchuTani"		value="<%=Clng(apstrKensakuData(24,xIdx2))%>">					<%'発注単位%>
			<input type="hidden" name="hidRstHacchuIri"			value="<%=Formatnumber(apstrKensakuData(23,xIdx2),3,-1,0,0)%>">	<%'発注入数%>
			<input type="hidden" name="hidRstSZeiKbn"			value="<%=Clng(apstrKensakuData(25,xIdx2))%>">					<%'消費税区分%>
			<input type="hidden" name="hidRstNewStartYear"		value="<%=xTemp%>">												<%'新単価開始日(年)%>
			<%If mid(apstrKensakuData(15,xIdx2),6,2) = "" Then%>
			<input type="hidden" name="hidRstNewStartMonth"		value="99">														<%'新単価開始日(月)%>
			<%Else%>
			<input type="hidden" name="hidRstNewStartMonth"		value="<%=mid(apstrKensakuData(15,xIdx2),6,2)%>">				<%'新単価開始日(月)%>
			<%End If%>
			<%If right(apstrKensakuData(15,xIdx2),2) = "" Then%>
			<input type="hidden" name="hidRstNewStartDay"		value="99">														<%'新単価開始日(日)%>
			<%Else%>
			<input type="hidden" name="hidRstNewStartDay"		value="<%=right(apstrKensakuData(15,xIdx2),2)%>">				<%'新単価開始日(日)%>
			<%End If%>
			<input type="hidden" name="hidRstHonbuBaika"		value="<%=Formatnumber(apstrKensakuData(16,xIdx2),2,-1,0,0)%>">	<%'本部売価%>
			<input type="hidden" name="hidRstNewHonbuBaika"		value="<%=Formatnumber(apstrKensakuData(17,xIdx2),2,-1,0,0)%>">	<%'本部新売価%>
			<input type="hidden" name="hidRstTenpoBaika"		value="<%=Formatnumber(apstrKensakuData(18,xIdx2),2,-1,0,0)%>">	<%'店舗売価%>
			<input type="hidden" name="hidRstTenpoBaikaKbn"		value="<%=apstrKensakuData(20,xIdx2)%>">						<%'店舗売価区分%>
			<input type="hidden" name="hidRstNewTenpoBaika"		value="<%=Formatnumber(apstrKensakuData(19,xIdx2),2,-1,0,0)%>">	<%'店舗新売価%>
			<input type="hidden" name="hidRstNewTenpoBaikaKbn"	value="<%=apstrKensakuData(21,xIdx2)%>">						<%'店舗新売価区分%>
		</table>
		</td>
		<%Next%>
	</tr>
</table>
</div>

<%
End Sub
%>

<%	
Sub asMakeHtmlKakunin()
'************************************************************************
'*  関数名　　: Sub asMakeHtmlKakunin()
'*  版数　　　: 001
'*  機能概要　: 確認画面作成時の明細部html
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2010/08/26 Ver 001 版数を001とする  by 神田
'************************************************************************

Dim xIdx	'ｶｳﾝﾀ
Dim xIdx2
Dim xCnt
Dim xCnt1
Dim xCnt2
Dim xTemp
Dim xKbnFlg	'更新区分ﾌﾗｸﾞ(0:新規,1:修正)

%>
<div id="Layer_Right" style="width:<%=apintDivWidth%>; height:418px; <%=apstrDivOption%>">
<table ALIGN="left" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<%For xIdx2 = 0 To Ubound(apstrWKData,2)%>
		<td noWrap>
		<table  ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<%=MASTER_TABLE_BORDERCOLOR%>" 
			 bordercolordark="<%=MASTER_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=MASTER_TABLE_BORDERCOLORLIGHT%>">
		
		<%
		'■■大分類・中分類・配送ﾃﾞｰﾀを配列にｾｯﾄ■■
		'○○大分類ｺｰﾄﾞをｾｯﾄ○○
		Erase apstrDaibunruiData	'配列の初期化
		xCnt1 = 0
		For xCnt = 0 To Ubound(apstrAllDaibunruiData,2)
			If Cstr(apstrAllDaibunruiData(0,xCnt)) = Cstr(apstrWKData(1,xIdx2)) Then	'企業ｺｰﾄﾞが一致した時
				Redim preserve apstrDaibunruiData(Ubound(apstrAllDaibunruiData,1),xCnt1)
				For xCnt2 = 0 To Ubound(apstrAllDaibunruiData,1)
					apstrDaibunruiData(xCnt2,xCnt1) = Cstr(apstrAllDaibunruiData(xCnt2,xCnt))
				Next
				xCnt1 = xCnt1 + 1
			End If
		Next
		
		'○○中分類ｺｰﾄﾞをｾｯﾄ○○
		Erase apstrChubunruiData	'配列の初期化
		xCnt1 = 0
		For xCnt = 0 To Ubound(apstrAllChubunruiData,2)
			If Cstr(apstrAllChubunruiData(0,xCnt)) = Cstr(apstrWKData(1,xIdx2)) Then	'企業ｺｰﾄﾞが一致した時
				Redim preserve apstrChubunruiData(Ubound(apstrAllChubunruiData,1),xCnt1)
				For xCnt2 = 0 To Ubound(apstrAllChubunruiData,1)
					apstrChubunruiData(xCnt2,xCnt1) = Cstr(apstrAllChubunruiData(xCnt2,xCnt))
				Next
				xCnt1 = xCnt1 + 1
			End If
		Next
		
		'○○配送ｺｰﾄﾞをｾｯﾄ○○
		Erase apstrHaisoData
		xCnt1 = 0
		For xCnt = 0 To Ubound(apstrAllHaisoData,2)
			If Cstr(apstrAllHaisoData(0,xCnt)) = Cstr(apstrWKData(1,xIdx2)) Then	'企業ｺｰﾄﾞが一致した時
				Redim preserve apstrHaisoData(Ubound(apstrAllHaisoData,1),xCnt1)
				For xCnt2 = 0 To Ubound(apstrAllHaisoData,1)
					apstrHaisoData(xCnt2,xCnt1) = Cstr(apstrAllHaisoData(xCnt2,xCnt))
				Next
				xCnt1 = xCnt1 + 1
			End If
		Next

		
		'■■基本背景色を決定■■
		If Cstr(apstrWKData(0,xIdx2)) = "0" Then	'新規時
			apstrBGColor = G_CON_NEW_BGCOLOR
			xKbnFlg = "0"
		Else
			apstrBGColor = G_CON_UPD_BGCOLOR
			xKbnFlg = "1"
			'ﾏｽﾀﾃﾞｰﾀを取得
			If afGetMasterData(apstrWKData(1,xIdx2),apstrWKData(2,xIdx2),True) = False Then Exit Sub
		End If
		%>
		
			<!--更新区分-->
			<tr>
				<td noWrap width="220px" height="22px" bgcolor="<%=apstrBGColor%>">
				<%If xKbnFlg = "0" Then	'新規時%>
					新規登録
				<%Else	'修正時%>
					修正
				<%End If%>
				</td>
			</tr>
			
			<!--対象企業-->
			<tr>
				<td noWrap width="220px" height="22px" bgcolor="<%=apstrBGColor%>">
					<%=apstrWKData(19,xIdx2)%>&nbsp
				</td>
			</tr>
			
			<!--企業食材ｺｰﾄﾞ-->
			<tr>
				<td noWrap width="220px" height="22px" bgcolor="<%=apstrBGColor%>">
					<%=apstrWKData(2,xIdx2)%>&nbsp
				</td>
			</tr>
			
			<!--企業食材名称-->
			<tr>
				<%'項目変更の場合は背景色変更
				If xKbnFlg = "1" Then
					If Cstr(apstrWKData(3,xIdx2)) <> Cstr(apstrMstData(0,0)) Then
						apstrBGColor = G_CON_REV_BGCOLOR
					Else
						apstrBGColor = G_CON_UPD_BGCOLOR
					End If
				End If%>
				<td noWrap height="22px" bgcolor="<%=apstrBGColor%>">
					<%=apstrWKData(3,xIdx2)%>&nbsp
				</td>
			</tr>
			
			<!--企業食材ｶﾅ名称-->
			<tr>
				<%'項目変更の場合は背景色変更
				If xKbnFlg = "1" Then
					If Cstr(apstrWKData(4,xIdx2)) <> Cstr(apstrMstData(1,0)) Then
						apstrBGColor = G_CON_REV_BGCOLOR
					Else
						apstrBGColor = G_CON_UPD_BGCOLOR
					End If
				End If%>
				<td noWrap height="22px" bgcolor="<%=apstrBGColor%>">
					<%=apstrWKData(4,xIdx2)%>&nbsp
				</td>
			</tr>
			
			<!--大分類-->
			<tr>
				<%'項目変更の場合は背景色変更
				If xKbnFlg = "1" Then
					If Clng(apstrWKData(5,xIdx2)) <> Clng(apstrMstData(2,0)) Then
						apstrBGColor = G_CON_REV_BGCOLOR
					Else
						apstrBGColor = G_CON_UPD_BGCOLOR
					End If
				End If%>
				<td noWrap width="220px" height="22px" bgcolor="<%=apstrBGColor%>">
				<%
				For xIdx = 0 To Ubound(apstrDaibunruiData,2)
					If Clng(apstrDaibunruiData(1,xIdx)) = Clng(apstrWKData(5,xIdx2)) Then%>
						<%=apstrDaibunruiData(2,xIdx)%>&nbsp
					<%
					End If
				Next%>
				</td>
			</tr>
			
			<!--中分類-->
			<tr>
				<%'項目変更の場合は背景色変更
				If xKbnFlg = "1" Then
					If Clng(apstrWKData(6,xIdx2)) <> Clng(apstrMstData(3,0)) Then
						apstrBGColor = G_CON_REV_BGCOLOR
					Else
						apstrBGColor = G_CON_UPD_BGCOLOR
					End If
				End If%>
				<td noWrap width="220px" height="22px" bgcolor="<%=apstrBGColor%>">
				<%
				For xIdx = 0 To Ubound(apstrChubunruiData,2)
					If Clng(apstrChubunruiData(2,xIdx)) = Clng(apstrWKData(6,xIdx2)) Then%>
						<%=apstrChubunruiData(3,xIdx)%>&nbsp
					<%
					End If
				Next%>
				</td>
			</tr>
			
			<!--配送ﾊﾟﾀｰﾝ-->
			<tr>
				<%'項目変更の場合は背景色変更
				If xKbnFlg = "1" Then
					If Clng(apstrWKData(7,xIdx2)) <> Clng(apstrMstData(4,0)) Then
						apstrBGColor = G_CON_REV_BGCOLOR
					Else
						apstrBGColor = G_CON_UPD_BGCOLOR
					End If
				End If%>
				<td noWrap width="220px" height="22px" bgcolor="<%=apstrBGColor%>">
				<%
				For xIdx = 0 To Ubound(apstrHaisoData,2)
					If Clng(apstrHaisoData(1,xIdx)) = Clng(apstrWKData(7,xIdx2)) Then%>
						<%=apstrHaisoData(2,xIdx)%>&nbsp
					<%
					End If
				Next%>
				</td>
			</tr>
			
			<!--単価単位-->
			<tr>
				<%'項目変更の場合は背景色変更
				If xKbnFlg = "1" Then
					If Clng(apstrWKData(8,xIdx2)) <> Clng(apstrMstData(5,0)) Then
						apstrBGColor = G_CON_REV_BGCOLOR
					Else
						apstrBGColor = G_CON_UPD_BGCOLOR
					End If
				End If%>
				<td noWrap width="220px" height="22px" bgcolor="<%=apstrBGColor%>">
				<%
				For xIdx = 0 To Ubound(apstrTaniData,2)
					If Clng(apstrTaniData(0,xIdx)) = Clng(apstrWKData(8,xIdx2)) Then%>
						<%=apstrTaniData(1,xIdx)%>&nbsp
					<%
					End If
				Next%>
				</td>
			</tr>
			
			<!--発注単位-->
			<tr>
				<%'項目変更の場合は背景色変更
				If xKbnFlg = "1" Then
					If Clng(apstrWKData(9,xIdx2)) <> Clng(apstrMstData(6,0)) Then
						apstrBGColor = G_CON_REV_BGCOLOR
					Else
						apstrBGColor = G_CON_UPD_BGCOLOR
					End If
				End If%>
				<td noWrap width="220px" height="22px" bgcolor="<%=apstrBGColor%>">
				<%
				For xIdx = 0 To Ubound(apstrTaniData,2)
					If Clng(apstrTaniData(0,xIdx)) = Clng(apstrWKData(9,xIdx2)) Then%>
						<%=apstrTaniData(1,xIdx)%>&nbsp
					<%
					End If
				Next%>
				</td>
			</tr>
			
			<!--発注入数-->
			<tr>
				<%'項目変更の場合は背景色変更
				If xKbnFlg = "1" Then
					If Formatnumber(apstrWKData(10,xIdx2),3,-1,0,0) <> Formatnumber(apstrMstData(7,0),3,-1,0,0) Then
						apstrBGColor = G_CON_REV_BGCOLOR
					Else
						apstrBGColor = G_CON_UPD_BGCOLOR
					End If
				End If%>
				<td noWrap width="220px" height="22px" bgcolor="<%=apstrBGColor%>">
					<%=Formatnumber(apstrWKData(10,xIdx2),3,-1,0,0)%>
				</td>
			</tr>
			
			<!--消費税区分-->
			<tr>
				<%'項目変更の場合は背景色変更
				If xKbnFlg = "1" Then
					If Clng(apstrWKData(11,xIdx2)) <> Clng(apstrMstData(8,0)) Then
						apstrBGColor = G_CON_REV_BGCOLOR
					Else
						apstrBGColor = G_CON_UPD_BGCOLOR
					End If
				End If%>
				<td noWrap width="220px" height="22px" bgcolor="<%=apstrBGColor%>">
					<%Select Case Clng(apstrWKData(11,xIdx2))%>
					<%Case 0%>
						外税
					<%Case 1%>
						内税
					<%Case 2%>
						非課税
					<%End Select%>
				</td>
			</tr>
			
			<!--新単価開始日-->
			<tr>
				<%'項目変更の場合は背景色変更
				If xKbnFlg = "1" Then
					If Cstr(apstrWKData(12,xIdx2)) <> Cstr(apstrMstData(9,0)) Then
						apstrBGColor = G_CON_REV_BGCOLOR
					Else
						apstrBGColor = G_CON_UPD_BGCOLOR
					End If
				End If%>
				<td noWrap width="220px" height="22px" bgcolor="<%=apstrBGColor%>">
				<%If Cstr(apstrWKData(12,xIdx2)) = "9999/99/99" Then%>
					&nbsp
				<%Else%>
					<%=apstrWKData(12,xIdx2)%>&nbsp
				<%End If%>
				</td>
			</tr>
			
			<!--本部売価-->
			<tr>
				<%'項目変更の場合は背景色変更
				If xKbnFlg = "1" Then
					If Formatnumber(apstrWKData(13,xIdx2),2,-1,0,0) <> Formatnumber(apstrMstData(10,0),2,-1,0,0) Then
						apstrBGColor = G_CON_REV_BGCOLOR
					Else
						apstrBGColor = G_CON_UPD_BGCOLOR
					End If
				End If%>
				<td noWrap width="220px" height="22px" bgcolor="<%=apstrBGColor%>">
					<%=Formatnumber(apstrWKData(13,xIdx2),2,-1,0,0)%>&nbsp
				</td>
			</tr>
			
			<!--本部新売価-->
			<tr>
				<%'項目変更の場合は背景色変更
				If xKbnFlg = "1" Then
					If Formatnumber(apstrWKData(14,xIdx2),2,-1,0,0) <> Formatnumber(apstrMstData(11,0),2,-1,0,0) Then
						apstrBGColor = G_CON_REV_BGCOLOR
					Else
						apstrBGColor = G_CON_UPD_BGCOLOR
					End If
				End If%>
				<td noWrap width="220px" height="22px" bgcolor="<%=apstrBGColor%>">
					<%=Formatnumber(apstrWKData(14,xIdx2),2,-1,0,0)%>&nbsp
				</td>
			</tr>
			
			<!--店舗売価-->
			<tr>
				<%'項目変更の場合は背景色変更
				If xKbnFlg = "1" Then
					If Formatnumber(apstrWKData(15,xIdx2),2,-1,0,0) <> Formatnumber(apstrMstData(12,0),2,-1,0,0) Then
						apstrBGColor = G_CON_REV_BGCOLOR
					Else
						apstrBGColor = G_CON_UPD_BGCOLOR
					End If
				End If%>
				<td noWrap width="220px" height="22px" bgcolor="<%=apstrBGColor%>">
					<%=Formatnumber(apstrWKData(15,xIdx2),2,-1,0,0)%>&nbsp
				</td>
			</tr>
			<tr>
				<%'項目変更の場合は背景色変更
				If xKbnFlg = "1" Then
					If Cint(apstrWKData(16,xIdx2)) <> Cint(apstrMstData(13,0)) Then
						apstrBGColor = G_CON_REV_BGCOLOR
					Else
						apstrBGColor = G_CON_UPD_BGCOLOR
					End If
				End If%>
				<td noWrap width="220px" height="22px" bgcolor="<%=apstrBGColor%>">
					<%Select Case Cint(apstrWKData(16,xIdx2))%>
					<%Case 0%>
						UP率(%)
					<%Case 1%>
						UP金額
					<%Case 2%>
						固定金額
					<%End Select%>
				</td>
			</tr>
			
			<!--店舗新売価-->
			<tr>
				<%'項目変更の場合は背景色変更
				If xKbnFlg = "1" Then
					If Formatnumber(apstrWKData(17,xIdx2),2,-1,0,0) <> Formatnumber(apstrMstData(14,0),2,-1,0,0) Then
						apstrBGColor = G_CON_REV_BGCOLOR
					Else
						apstrBGColor = G_CON_UPD_BGCOLOR
					End If
				End If%>
				<td noWrap width="220px" height="22px" bgcolor="<%=apstrBGColor%>">
					<%=Formatnumber(apstrWKData(17,xIdx2),2,-1,0,0)%>&nbsp
				</td>
			</tr>
			<tr>
				<%'項目変更の場合は背景色変更
				If xKbnFlg = "1" Then
					If Cint(apstrWKData(18,xIdx2)) <> Cint(apstrMstData(15,0)) Then
						apstrBGColor = G_CON_REV_BGCOLOR
					Else
						apstrBGColor = G_CON_UPD_BGCOLOR
					End If
				End If%>
				<td noWrap width="220px" height="22px" bgcolor="<%=apstrBGColor%>">
					<%Select Case Cint(apstrWKData(18,xIdx2))%>
					<%Case 0%>
						UP率(%)
					<%Case 1%>
						UP金額
					<%Case 2%>
						固定金額
					<%End Select%>
				</td>
			</tr>
		</table>
		</td>
		<%Next%>
	</tr>
</table>
</div>

<%
End Sub
%>

<%
Sub asErrorHTML(xErrorCd,xErrorMsg)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: xErrorCd :ｴﾗｰｺｰﾄﾞ , xErrorMsg:ｴﾗｰﾒｯｾｰｼﾞ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/08/26 Ver 001 版数を001とする  by 神田
'************************************************************************
%>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<%'■■ﾒｯｾｰｼﾞ■■%>
				<%Select Case Cint(xErrorCd)%>

				<%Case 1%>
					<font color="red"><strong>業者企業食材マスタの更新確認に失敗しました。</strong></font>
					
				<%Case 2%>
					<font color="red"><strong>業者企業食材マスタの更新に失敗しました。</strong></font>
				
				<%Case SQL_DATA_NONE%>
					<font color="red"><strong>業者食材コード「<%=Cstr(xErrorMsg)%>」は、他のユーザにより<br>
											データが削除されています。</strong></font>
				<%Case 21%>
					<font color="red"><strong>単位マスタが設定されていません。</strong></font>
					
				<%'登録・更新完了ﾒｯｾｰｼﾞ%>	
				<%Case SQL_SUCCESS%>
					<font color="red"><strong>登録・更新が終了しました。</strong></font>

				<%'ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ処理%>
				<%Case SQL_NG%>
					<font color="red"><strong>処理がタイムアウトになりました。<br>時間をおいて再度実行してください。</strong></font>
				<%End Select%>
				<p>
				</center>
			</td>
		</tr>
	</table>
</body>
<%
End Sub
%>
