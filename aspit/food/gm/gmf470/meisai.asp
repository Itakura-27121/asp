<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="const470.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名	: meisai.asp
'*  機能概要	: 業者企業食材マスタの検索画面を作成
'*  備考		:
'*  更新履歴	: 2001/05/08 Ver 001 版数を001とする  by 大谷
'*				: 2001/12/13 Ver 002 諸口・相場品エラーチェックと表示方法変更  by 宮城
'*				: 2005/02/17 Ver 003	本部発注情報表示項目追加  by 元野
'*				: 2005/08/03 Rev5.8.4 配送パターン追加対応 by 安倍
'*				: 2010/08/02 Rev 10.8.2 PB/NB区分を追加・商品情報登録からの登録を追加　by 神田
'*				: 2011/01/17 Rev 11.1.17 業者取扱開始日・終了日を追加、相場品区分の変更　by 神田
'*				: 2011/03/11 Rev 11.3.11 業者取扱開始日／終了日を非表示に by M.Iiduka
'*				: Rev 11.12.6 業者食材登録時に企業食材情報を表示するように修正 by 鈴木
'*　        　　: 2013/02/07 Rev 13.2.7  項目『自社管理項目』追加 by 渡邉
'*　        　	: 2013/06/06 Rev 13.6.6  項目『ロス管理対象区分』『新半製品開始日』『新半製品原価』追加 by 佐藤
'*              : Rev 14.6.17 項目『商品情報管理区分』メンテナンスを可能とする by 森川
'************************************************************************
%>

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

//新規登録＆複写登録データチェック
function afChkShinki()
{
<% if cint(Request("hidPhase")) <= P_DKDEL then %>
//企業食材CD
	if (csFuncChkSyokuzaiCd(frmMeisai.txtKShokuCd,'企業食材コード')==false){return false}
<% end if %>
	if (afChkKakunin()==false){return false}
	
	return true;
}

function afReset(xPtn,xChubunri)
{
	
	afInfoSet(xPtn);
	csChgSecondListValue(frmMeisai.selChu,frmMeisai.selDai.selectedIndex,xChubunri,true,true,valChu,txtChu,cntChu);
}
//更新データチェック
function afChkKakunin()
{
	var apstrYear;
	var apstrMonth;
	var apstrDay;
	var apstrDate1;
	var apstrDate2;
	var apstrGDate1;
	var apstrGDate2;

<%	if cint(Request("hidPhase")) < P_CKADD or cint(Request("hidPhase")) <= P_DKDEL _
	or (cint(Request("hidPhase")) >= P_KADD and cint(Request("hidPhase")) <= P_CUPD) then 
	'if cint(Request("hidPhase")) <= 62 then%>	
	//企業食材名称
	if (afChkStrBlk(frmMeisai.txtKShokuNm,'企業食材名称',50)==false){return false}

	//企業食材カナ名称
	if (afChkStrBlk(frmMeisai.txtKShokuNmK,'企業食材カナ名称',30,null,true,true)==false){return false}

	//調理倍率
	if (afChkNumber(frmMeisai.txtChoritu,'調理倍率',6,3,10,false)==false){return false;}
	if (frmMeisai.txtChoritu.value <= 0){
		if (confirm("調理倍率が入力されていませんがよろしいですか？")==false){
			frmMeisai.txtChoritu.focus();
			return false;
		}	
	}
	//廃棄率
	if (afChkNumber(frmMeisai.txtHaiki,'廃棄率',2,1,4,false)==false){return false}
	
	
	//自社管理項目
	if (frmMeisai.hidTokusyuFlg.value==1){
		if (afChkStrBlk(frmMeisai.txtJisyakanri,'自社管理項目',50,false)==false){return false}
		//カンマが入っている場合は取り除く
		while(frmMeisai.txtJisyakanri.value.search("[,]")!=-1){
		frmMeisai.txtJisyakanri.value=frmMeisai.txtJisyakanri.value.replace(",", "").replace(",", "")}
	}
	
	//配送部門が選択されているときのみチェックする
	if (frmMeisai.selHaiso.value!='0' && frmMeisai.selHaiso.value!='NOSELECT'){
		//本部入数チェック
		if (afChkNumber(frmMeisai.txtIrisu,'本部入数',6,3,10,true)==false){return false;}	
		if (frmMeisai.txtIrisu.value<=0){alert("本部発注入数は0以上の数値を入れてください");
			frmMeisai.txtIrisu.focus();return false;}
//chg sta Rev 11.1.17
		//振替単価チェック
		if (frmMeisai.txtHurikae.value == ''){frmMeisai.txtHurikae.value = 0;}
		if (afChkNumber(frmMeisai.txtHurikae,'振替単価',8,2,11,true)==false){return false;}
		//新振替単価開始日チェック
		if (frmMeisai.NewHurikaeDtY.value!='' || frmMeisai.NewHurikaeDtM.value!=99 || frmMeisai.NewHurikaeDtD.value!=99){
			if (afChkNumber(frmMeisai.NewHurikaeDtY,'新振替単価開始日',4,0,4,false)==false){return false}
			<% csChkDate "frmMeisai.NewHurikaeDtY", "frmMeisai.NewHurikaeDtM", "frmMeisai.NewHurikaeDtD" %>
		}
		//新振替単価チェック
		if (frmMeisai.txtNewHurikae.value == ''){frmMeisai.txtNewHurikae.value = 0;}
		if (afChkNumber(frmMeisai.txtNewHurikae,'振替新単価',8,2,11,true)==false){return false;}
		//必須チェック
		if (frmMeisai.txtNewHurikae.value > 0){
			if (frmMeisai.NewHurikaeDtY.value == '' || frmMeisai.NewHurikaeDtM.value == 99 || frmMeisai.NewHurikaeDtD.value == 99){
				alert('新振替単価開始日を入力してください');
				frmMeisai.NewHurikaeDtY.focus();
				return false;
			}
		}
		if (frmMeisai.NewHurikaeDtY.value!='' || frmMeisai.NewHurikaeDtM.value!=99 || frmMeisai.NewHurikaeDtD.value!=99){
			if (frmMeisai.txtNewHurikae.value < 0){
				alert('新振替単価を入力してください');
				frmMeisai.txtNewHurikae.focus();
				return false;
			}
		}
//chg end Rev 11.1.17
	}

<%	end if %>
	//【食材】
<%	if cint(Request("hidPhase")) < P_UGUPD then %>
	if (frmMeisai.selHanseihin.value == "0"){
<%	end if %>

<%	if (cint(Request("hidPhase")) >= P_SKADD and cint(Request("hidPhase")) <= P_CKUPD) _
	or (cint(Request("hidPhase")) >= P_SGADD and cint(Request("hidPhase")) <= P_CGUPD) _
	or cint(Request("hidPhase")) = P_GNUPD  or cint(Request("hidPhase")) = P_CNUPD _
	or cint(Request("hidPhase")) = P_DGDSP or cint(Request("hidPhase")) = P_UGUPD then %>

	//大分類チェック
	if ((frmMeisai.selDai.value=="NOSELECT")==true){
		alert("大分類を選択してください");
		frmMeisai.selDai.focus();
		return false;}
	//日付の妥当性チェック
		
<%	if cint(Request("hidPhase")) <> P_DGDSP and cint(Request("hidPhase")) <> P_UGUPD _
	and cint(Request("hidPhase")) <> P_GNUPD and cint(Request("hidPhase")) <> P_CNUPD then%>
	//取扱開始日
	if (afChkNumber(frmMeisai.selToriFromYear,'取扱開始日',4,0,4,false)==false){return false}
	if (csFuncIsNumeric2(frmMeisai.selToriFromYear,4,0)==false){return false}		//数値チェック
	if ((frmMeisai.selToriFromYear.value=="")==true){
		apstrYear = 9999
	}
	else{
		apstrYear  = frmMeisai.selToriFromYear.value;
	}
	if ((apstrYear<=0)==true){
		alert("正しい数値を入力してください");
		frmMeisai.selToriFromYear.focus();
	return false}
	apstrMonth = frmMeisai.selToriFromMonth.value;
	apstrDay   = frmMeisai.selToriFromDay.value;
	if ((apstrYear != "9999") || (apstrMonth != "99") || (apstrDay != "99")){
		<% csChkDate "frmMeisai.selToriFromYear", "frmMeisai.selToriFromMonth", "frmMeisai.selToriFromDay" %>
	}
//chg sta Rev 11.1.17
	apstrDate1 = csjRight("0000" + apstrYear,4) + csjRight("00" + apstrMonth,2) + csjRight("00" + apstrDay,2);
//chg end Rev 11.1.17

	//取扱終了日
	if (afChkNumber(frmMeisai.selToriToYear,'取扱終了日',4,0,4,false)==false){return false}
	if (csFuncIsNumeric2(frmMeisai.selToriToYear,4,0)==false){return false}		//数値チェック
	if ((frmMeisai.selToriToYear.value=="")==true){
		apstrYear = 9999
	}
	else{
		apstrYear  = frmMeisai.selToriToYear.value;
	}
	if ((apstrYear<=0)==true){
		alert("正しい数値を入力してください");
		frmMeisai.selToriToYear.focus();
	return false;}
	apstrMonth = frmMeisai.selToriToMonth.value;
	apstrDay   = frmMeisai.selToriToDay.value;
	if ((apstrYear != "9999") || (apstrMonth != "99") || (apstrDay != "99")){
		<% csChkDate "frmMeisai.selToriToYear", "frmMeisai.selToriToMonth", "frmMeisai.selToriToDay" %>
	}
//chg sta Rev 11.1.17
	apstrDate2 = csjRight("0000" + apstrYear,4) + csjRight("00" + apstrMonth,2) + csjRight("00" + apstrDay,2);
//chg end Rev 11.1.17

	//取扱日の大小チェック
	if (apstrDate1 > apstrDate2){
		alert("日付の設定に誤りがあります");
		frmMeisai.selToriToYear.focus();
		return false;
	}
//add sta Rev 11.1.17
/*
	//業者取扱開始日
	if (afChkNumber(frmMeisai.selGToriFromYear,'業者取扱開始日',4,0,4,false)==false){return false}
	if (csFuncIsNumeric2(frmMeisai.selGToriFromYear,4,0)==false){return false}		//数値チェック
	if ((frmMeisai.selGToriFromYear.value=="")==true){
		apstrYear = 9999
	}
	else{
		apstrYear  = frmMeisai.selGToriFromYear.value;
	}
	if ((apstrYear<=0)==true){
		alert("正しい数値を入力してください");
		frmMeisai.selGToriFromYear.focus();
	return false}
	apstrMonth = frmMeisai.selGToriFromMonth.value;
	apstrDay   = frmMeisai.selGToriFromDay.value;
	if ((apstrYear != "9999") || (apstrMonth != "99") || (apstrDay != "99")){
		<% csChkDate "frmMeisai.selGToriFromYear", "frmMeisai.selGToriFromMonth", "frmMeisai.selGToriFromDay" %>
	}
	apstrGDate1 = csjRight("0000" + apstrYear,4) + csjRight("00" + apstrMonth,2) + csjRight("00" + apstrDay,2);

	//業者取扱終了日
	if (afChkNumber(frmMeisai.selGToriToYear,'業者取扱終了日',4,0,4,false)==false){return false}
	if (csFuncIsNumeric2(frmMeisai.selGToriToYear,4,0)==false){return false}		//数値チェック
	if ((frmMeisai.selGToriToYear.value=="")==true){
		apstrYear = 9999
	}
	else{
		apstrYear  = frmMeisai.selGToriToYear.value;
	}
	if ((apstrYear<=0)==true){
		alert("正しい数値を入力してください");
		frmMeisai.selGToriToYear.focus();
	return false;}
	apstrMonth = frmMeisai.selGToriToMonth.value;
	apstrDay   = frmMeisai.selGToriToDay.value;
	if ((apstrYear != "9999") || (apstrMonth != "99") || (apstrDay != "99")){
		<% csChkDate "frmMeisai.selGToriToYear", "frmMeisai.selGToriToMonth", "frmMeisai.selGToriToDay" %>
	}
	apstrGDate2 = csjRight("0000" + apstrYear,4) + csjRight("00" + apstrMonth,2) + csjRight("00" + apstrDay,2);

	
	//業者取扱日の大小チェック
	if (apstrGDate1 > apstrGDate2){
		alert("日付の設定に誤りがあります");
		frmMeisai.selGToriToYear.focus();
		return false;
	}

	//取扱日と業者取扱日の大小チェック	
	if (apstrDate1 < apstrGDate1){
		alert('取扱開始日は、業者取扱開始日以降の日付を入力してください');
		frmMeisai.selToriFromYear.focus();
		return false;
	}
	if (apstrDate2 > apstrGDate2){
		alert('取扱終了日は、業者取終了日以前の日付を入力してください');
		frmMeisai.selToriToYear.focus();
		return false;
	}
*/
//add end Rev 11.1.17

<%	end if%>
		
	//新単価開始日
	if (afChkNumber(frmMeisai.selSTanYear,'新単価開始日',4,0,4,false)==false){return false}
	if (csFuncIsNumeric2(frmMeisai.selSTanYear,4,0)==false){return false}		//数値チェック
	if ((frmMeisai.selSTanYear.value=="")==true){
		apstrYear = 9999
	}
	else{
		apstrYear  = frmMeisai.selSTanYear.value;
	}
	if ((apstrYear<=0)==true){alert("正しい数値を入力してください");return false}
	apstrMonth = frmMeisai.selSTanMonth.value;
	apstrDay   = frmMeisai.selSTanDay.value;
	if ((apstrYear != "9999") || (apstrMonth != "99") || (apstrDay != "99")){
		<% csChkDate "frmMeisai.selSTanYear", "frmMeisai.selSTanMonth", "frmMeisai.selSTanDay" %>
	}

	//業者食材コード
	if (csFuncChkSyokuzaiCd(frmMeisai.txtGShokuCd,'業者食材コード',false)==false){return false}
	//業者食材名称
	if (afChkStrBlk(frmMeisai.txtGShokuNm,'業者食材名称',50,true)==false){return false}
	//業者食材カナ名称
	if (afChkStrBlk(frmMeisai.txtGShokuNmK,'業者食材カナ名称',30,true,true,true)==false){return false}
	//規格
	if (afChkStrBlk(frmMeisai.txtKikaku,'規格',20,false)==false){return false}
	//規格カナ名称
	if (afChkStrBlk(frmMeisai.txtKikakuK,'規格カナ名称',30,false,true,true)==false){return false}

	//本部単価
	if (afChkNumber(frmMeisai.txtHTanka,'本部単価',7,2,10,false)==false){return false}
	//店舗単価
	if (afChkNumber(frmMeisai.txtTTanka,'店舗単価',7,2,10,false)==false){return false}
	
	//本部新単価
	if (afChkNumber(frmMeisai.txtHSTanka,'本部新単価',7,2,10,false)==false){return false}
	//店舗新単価
	if (afChkNumber(frmMeisai.txtTSTanka,'店舗新単価',7,2,10,false)==false){return false}
	
	if (Number(frmMeisai.txtHSTanka.value)!=0 || Number(frmMeisai.txtTSTanka.value)!=0){
		if ((apstrYear == "9999") || (apstrMonth == "99") || (apstrDay == "99")){
			alert("新単価開始日を入力してください");
			frmMeisai.selSTanYear.focus();
			return false;}}
				
	if (frmMeisai.selSyokutiKbn.value==1){
		if (frmMeisai.selSoubahinKbn.value==0){}else{
			alert("諸口の場合は相場品区分は空白を選択してください");
			frmMeisai.selSoubahinKbn.focus();
			return false}}
	if (frmMeisai.selSoubahinKbn.value==0){
		if (afChkSoubahin2(frmMeisai.txtHTanka,2)==false){return false}
		if (afChkSoubahin2(frmMeisai.txtTTanka,frmMeisai.hidTenpoTankaKbn.value)==false){return false}
		if (frmMeisai.selSTanYear.value != ""){
			if (afChkSoubahin2(frmMeisai.txtHSTanka,2)==false){return false}
			if (afChkSoubahin2(frmMeisai.txtTSTanka,frmMeisai.hidShinTenpoTankaKbn.value)==false){return false}
		}
	}else{
		if (afChkSoubahin(frmMeisai.txtTTanka, frmMeisai.hidTenpoTankaKbn.value)==false){return false}
		if (frmMeisai.selSTanYear.value != ""){
			if (afChkSoubahin(frmMeisai.txtTSTanka, frmMeisai.hidShinTenpoTankaKbn.value)==false){return false}}
			
		if (frmMeisai.selSoubahinKbn.value==1){
			if (afChkSoubahin(frmMeisai.txtHTanka, frmMeisai.hidTenpoTankaKbn.value)==false){return false}
			if (frmMeisai.selSTanYear.value != ""){
				if (afChkSoubahin(frmMeisai.txtHSTanka, frmMeisai.hidShinTenpoTankaKbn.value)==false){return false}}
		}
	}
		
	//発注入数
	if (afChkNumber(frmMeisai.txtHacchu,'発注入数',6,3,10,false)==false){return false;}
	if (frmMeisai.txtHacchu.value <= 0){
		alert("発注入数は0より大きな数値を入れてください");
		frmMeisai.txtHacchu.focus();
		return false;
	}
<%	end if %>
<%	if cint(Request("hidPhase")) < P_UGUPD then %>
	}else{
		//大分類チェック
		if ((frmMeisai.selDai.value=="NOSELECT")==true){
			alert("大分類を選択してください");
			frmMeisai.selDai.focus();
			return false;
		}

		//原価
		if (afChkNumber(frmMeisai.txtGenka,'原価',8,2,11,false)==false){return false}
		
		//新半製品開始日
		if (afChkNumber(frmMeisai.selHanseihinFromYear,'新半製品開始日',4,0,4,false)==false){return false}
		if (csFuncIsNumeric2(frmMeisai.selHanseihinFromYear,4,0)==false){return false}		//数値チェック
		if ((frmMeisai.selHanseihinFromYear.value=="")==true){
			apstrYear = 9999
		}else{
			apstrYear  = frmMeisai.selHanseihinFromYear.value;
		}
		
		if ((apstrYear<=0)==true){
			alert("正しい数値を入力してください");
			return false;
			
		}
		
		apstrMonth = frmMeisai.selHanseihinFromMonth.value;
		apstrDay   = frmMeisai.selHanseihinFromDay.value;
		
		if ((apstrYear != "9999") || (apstrMonth != "99") || (apstrDay != "99")){
			<% csChkDate "frmMeisai.selHanseihinFromYear", "frmMeisai.selHanseihinFromMonth", "frmMeisai.selHanseihinFromDay" %>
		}
		
		//新半製品原価
		if (afChkNumber(frmMeisai.txtHanseihinGenka,'新半製品原価',8,2,11,false)==false){return false}
			

		if (Number(frmMeisai.txtHanseihinGenka.value)>0){
			if ((apstrYear == "9999") || (apstrMonth == "99") || (apstrDay == "99")){
				alert("新半製品開始日を入力してください");
				frmMeisai.selHanseihinFromYear.focus();
				return false;
			}
		}
					
	}
	
<%	end if %>

	
	return true;
}

//add sta Rev 11.1.17
//Right関数
//xValue:変換する文字列 , xCnt:文字数
function csjRight(xValue,xCnt){
var jLength = xValue.length
	return xValue.substr(jLength - xCnt,xCnt)
}
//add end Rev 11.1.17

//文字チェック
function afChkStrBlk(apCtlNm,agstrMsg,aglngKeta,apblnBlk,apblnNum,apblnZen)
{
	if (apblnNum==true){csFuncToHankaku(apCtlNm);}						//全角⇒半角
	csFuncChkSQL(apCtlNm);												//シングルクォーテーション削除
	if (apblnBlk==null || apblnBlk==true){
		if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false}}		//ブランクチェック
	if (csFuncChkLength(apCtlNm,aglngKeta)==false){return false}		//桁数チェック
	if (apblnZen==true){
		if (csFuncChkZenkaku(apCtlNm)==false){return false}			//全角チェック
		}
}

//数値チェック
function afChkNumber(apCtlNm,agstrMsg,aglngKeta,aglngKeta1,aglngKeta2,apblnBlk)
{
	if (apblnBlk==null || apblnBlk==true){
		if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false}}		//ブランクチェック
	csFuncToHankaku(apCtlNm);											//全角⇒半角
	if (aglngKeta1 == 0){
		if (csFuncIsNumeric(apCtlNm)==false){return false}					//数値チェック
	}
	else{
		if (csFuncIsNumeric2(apCtlNm,aglngKeta,aglngKeta1)==false){return false}		//数値チェック
	}
	if (csFuncChkLength(apCtlNm,aglngKeta2)==false){return false}		//桁数チェック
	if (apCtlNm.value.charAt(0)=="-") {
		alert("正しい数値を入力してください");
		//ロックされていない場合のみセットフォーカス
		if(apCtlNm.disabled == false){
			apCtlNm.focus();
		}
		return false;}
}

function afChkSoubahin(xCtl, xValue)
{
	if (xCtl.value==0){
		if(xValue == 2) {
			// 固定金額が指定されている場合
			if (frmMeisai.selSoubahinKbn.value==1){
				alert("相場品(通常)は単価を設定してください")
			} else {
				alert("相場品は店舗単価を設定してください")
			}
			xCtl.focus();
			return false;
		}
	}
	return true;
}

function afChkSoubahin2(xCtl,xValue)
{		
	if (frmMeisai.selSyokutiKbn.value==1){
		if (xCtl.value!=0){
			alert("諸口は単価=0を設定してください")
			xCtl.focus();
			return false;
		}
	}
	else{
		// 単価適用区分に固定金額が指定されている場合は単価0円は設定不可
		if (xCtl.value==0 && xValue == 2 ){
			alert("通常品は単価を設定してください")
			xCtl.focus();
			return false;
		}
	}
	return true;
}
//業者店舗売価が未入力の際、業者本部売価を設定
function asDataMove3()
{
	// 単価適用区分が固定金額であるときのみ
	if (frmMeisai.txtTTanka.value == 0 && frmMeisai.hidTenpoTankaKbn.value == 2){
		frmMeisai.txtTTanka.value = frmMeisai.txtHTanka.value;
	}
}
//業務店舗新売価が未入力の際、業務本部新売価を設定
function asDataMove4()
{
	// 新単価適用区分が固定金額であるときのみ
	if (frmMeisai.txtTSTanka.value == 0 && frmMeisai.hidShinTenpoTankaKbn.value == 2){
		frmMeisai.txtTSTanka.value = frmMeisai.txtHSTanka.value;
	}
}

<% if cint(Request("hidPhase")) < P_SGADD then %>	
//データ設定
function afSetData()
{
	if (document.frmMeisai.selHanseihin.value == "1"){
	//半製品
		if (document.frmMeisai.selHaiso.value == "NOSELECT") {
		//配送部門選択なし		
			frmMeisai.hidInfoPtn.value = 1;
		
		}else{
		//配送部門選択
			frmMeisai.hidInfoPtn.value = 2;
		}

		frmMeisai.hidHanseihinNm.value = "半製品";
		frmMeisai.hidZaikoTaniNm.value = frmMeisai.selZaiko[frmMeisai.selZaiko.selectedIndex].text;
		
	}else{
	//食材
		if (document.frmMeisai.selHaiso.value == "NOSELECT") {
		//配送部門選択なし		
			frmMeisai.hidInfoPtn.value = 3;
		}else{
		//配送部門選択
			frmMeisai.hidInfoPtn.value = 4;
		}
	
		frmMeisai.hidHanseihinNm.value = "食材";
	<%	if cint(Request("hidPhase")) <= P_DKDEL and request("hidXphase") = "" then%>
			frmMeisai.hidGyoshaNm.value = frmMeisai.selGyosha[frmMeisai.selGyosha.selectedIndex].text;
	<%	end if %>
		frmMeisai.hidTanTaniNm.value = frmMeisai.selTanTani[frmMeisai.selTanTani.selectedIndex].text;
		frmMeisai.hidHaTaniNm.value = frmMeisai.selHaTani[frmMeisai.selHaTani.selectedIndex].text;
		frmMeisai.hidShohiKbnNm.value = frmMeisai.selShohiKbn[frmMeisai.selShohiKbn.selectedIndex].text;
		frmMeisai.hidHacchuKbnNm.value = frmMeisai.selHacchuKbn[frmMeisai.selHacchuKbn.selectedIndex].text;
		frmMeisai.hidButuKbnNm.value = frmMeisai.selButuKbn[frmMeisai.selButuKbn.selectedIndex].text;
		frmMeisai.hidSoubahinKbnNm.value = frmMeisai.selSoubahinKbn[frmMeisai.selSoubahinKbn.selectedIndex].text;
		// 配送パターン名称
		if (frmMeisai.selHaisoPattern){　//ｴﾗｰ防止のためｵﾌﾞｼﾞｪｸﾄの存在確認を追加　Rev 10.8.2
		frmMeisai.hidHaisoPatternNm.value = frmMeisai.selHaisoPattern[frmMeisai.selHaisoPattern.selectedIndex].text;
		}
	}

	//共通 
	frmMeisai.hidDaiNm.value = frmMeisai.selDai[frmMeisai.selDai.selectedIndex].text;
	frmMeisai.hidChuNm.value = frmMeisai.selChu[frmMeisai.selChu.selectedIndex].text;
	frmMeisai.hidHaisoNm.value = frmMeisai.selHaiso[frmMeisai.selHaiso.selectedIndex].text;
	frmMeisai.hidChoTaniNm.value = frmMeisai.selChoTani[frmMeisai.selChoTani.selectedIndex].text;
	frmMeisai.hidShiireKbnNm.value = frmMeisai.selShiireKbn[frmMeisai.selShiireKbn.selectedIndex].text;
	frmMeisai.hidKeihiKbnNm.value = frmMeisai.selKeihiKbn[frmMeisai.selKeihiKbn.selectedIndex].text;
	frmMeisai.hidTanaNm.value = frmMeisai.selTana[frmMeisai.selTana.selectedIndex].text;
	
	//---Rev 10.8.2------s
	frmMeisai.hidPbNbKbnNm.value = frmMeisai.selPbNbKbn[frmMeisai.selPbNbKbn.selectedIndex].text;
	//---Rev 10.8.2------e
	// 自社管理項目
	if (frmMeisai.hidTokusyuFlg.value==1){
		frmMeisai.hidJisyakanri.value = frmMeisai.txtJisyakanri.value;
	}
	
	if (document.frmMeisai.selHaiso.value != "NOSELECT" && selHonbu.innerHTML==''){selHonbu.innerHTML = agstrHTML_Haiso;}
	
	if (document.frmMeisai.selHaiso.value != "NOSELECT") {
		//本部
		frmMeisai.hidZaikoTaniNm.value = frmMeisai.selZaiko[frmMeisai.selZaiko.selectedIndex].text;
		frmMeisai.hidHHaTaniNm.value = frmMeisai.selHacchu[frmMeisai.selHacchu.selectedIndex].text;
//2005/02/18 Add
		//新振替単価開始日
		if ((frmMeisai.NewHurikaeDtY.value=="")==true){
			frmMeisai.NewHurikaeDt.value ='9999/' + frmMeisai.NewHurikaeDtM.value + '/' + frmMeisai.NewHurikaeDtD.value 
		}else{
			frmMeisai.NewHurikaeDt.value =frmMeisai.NewHurikaeDtY.value + '/' + frmMeisai.NewHurikaeDtM.value + '/' + frmMeisai.NewHurikaeDtD.value 
		}
		//配送区分
		if (frmMeisai.selHaiso.value=='99999'){
			frmMeisai.hidHaisoKbn.value  = '1';
		}else{
			frmMeisai.hidHaisoKbn.value  = '0';
		}
<%'		//振替単価適用区分%>
<%'		//if (frmMeisai.hidHurikaeKbn.value==''){frmMeisai.hidHurikaeKbn.value = '2';	}%>
<%'		//新振替単価適用区分%>
<%'		//if (frmMeisai.hidNewHurikaeKbn.value==''){frmMeisai.hidNewHurikaeKbn.value = '2';	}%>
<%'//2005/02/18 Add%>
	}
	// 配送部門が選択されていないとき
	else {
		//selHonbu.innerHTML = agstrZaikoTani_Haiso;
//		frmMeisai.hidZaikoTaniNm.value = 'NOSELECT';
//		frmMeisai.hidZaikoTaniNm.value = frmMeisai.selZaiko[frmMeisai.selZaiko.selectedIndex].text;
		// 配送区分に「特定配送部門」を設定
		frmMeisai.hidHaisoKbn.value = '0';
	}

}
<% else %>
//データ設定
function afSetData()
{
	//共通 
	<%if P_DGDSP <> cint(Request("hidPhase")) and request("hidXphase") = "" then%>
		frmMeisai.hidGyoshaNm.value = frmMeisai.selGyosha[frmMeisai.selGyosha.selectedIndex].text;
	<%end if%>
	frmMeisai.hidTanTaniNm.value = frmMeisai.selTanTani[frmMeisai.selTanTani.selectedIndex].text;
	frmMeisai.hidHaTaniNm.value = frmMeisai.selHaTani[frmMeisai.selHaTani.selectedIndex].text;
	frmMeisai.hidShohiKbnNm.value = frmMeisai.selShohiKbn[frmMeisai.selShohiKbn.selectedIndex].text;
	frmMeisai.hidHacchuKbnNm.value = frmMeisai.selHacchuKbn[frmMeisai.selHacchuKbn.selectedIndex].text;
	frmMeisai.hidButuKbnNm.value = frmMeisai.selButuKbn[frmMeisai.selButuKbn.selectedIndex].text;
	frmMeisai.hidSoubahinKbnNm.value = frmMeisai.selSoubahinKbn[frmMeisai.selSoubahinKbn.selectedIndex].text;
	// 配送パターン名称
	if (frmMeisai.selHaisoPattern){　//ｴﾗｰ防止のためｵﾌﾞｼﾞｪｸﾄの存在確認を追加　Rev 10.8.2
	frmMeisai.hidHaisoPatternNm.value = frmMeisai.selHaisoPattern[frmMeisai.selHaisoPattern.selectedIndex].text;
	}
}
<% end if %>

//業者食材名称が未入力の際、企業食材名称を設定
function asDataMove1()
{
	
	if ((document.frmMeisai.txtGShokuNm.value == "") || (document.frmMeisai.txtGShokuNm.value == null)){
		document.frmMeisai.txtGShokuNm.value = document.frmMeisai.txtKShokuNm.value;
	}
}
//業者食材カナ名称が未入力の際、企業食材カナ名称を設定
function asDataMove2()
{
	if ((document.frmMeisai.txtGShokuNmK.value == "") || (document.frmMeisai.txtGShokuNmK.value == null)){
		document.frmMeisai.txtGShokuNmK.value = document.frmMeisai.txtKShokuNmK.value;
	}
}

function afInfoSet(pPat){
    var xtr_ShohinInfoKanri = document.getElementById("tr_ShohinInfoKanrikbn");    <%'商品情報管理区分の列 %>
	if ((frmMeisai.selHaiso.value=='NOSELECT')||((frmMeisai.selHaiso.value=='0')&&(frmMeisai.hidHaisoKbn.value=='0'))){
		if (frmMeisai.selHanseihin.value==1){
			selHonbu.innerHTML = "";
			selInfo.innerHTML = agstrHTML_Hanseihin + agstrZaikoTani_Haiso + '</table>';
			<%'商品情報管理区分を非表示にする %>
			if (xtr_ShohinInfoKanri != null) {
			    xtr_ShohinInfoKanri.style.display = "none";
			}
		}else{
			selHonbu.innerHTML = "";
			selInfo.innerHTML = agstrHTML_Gyosya;
			<%'商品情報管理区分を表示する %>
			if (xtr_ShohinInfoKanri != null) {
			    xtr_ShohinInfoKanri.style.display = "block";
			}
			if (frmMeisai.selHanseihin.value==0){
				//ｴﾗｰ防止のためｵﾌﾞｼﾞｪｸﾄの存在確認を追加　Rev 10.8.2
				if (frmMeisai.selHaisoPattern){
					csChgSecondListValue(frmMeisai.selHaisoPattern,frmMeisai.selGyosha.selectedIndex,pPat,false,false,valHaisoPattern,txtHaisoPattern,cntHaisoPattern)
				}
			}
			//chg sta Rev 11.1.17
			//ｴﾗｰ防止のためｵﾌﾞｼﾞｪｸﾄの存在確認を追加　Rev 10.8.2
/*			if (frmMeisai.divTenpoTanka){
				//店舗単価・店舗新単価の項目名ｾｯﾄ
				afChangeTenpoTankaKbn(frmMeisai.hidTenpoTankaKbn.value,0);
				afChangeTenpoTankaKbn(frmMeisai.hidShinTenpoTankaKbn.value,1);
			}*/
			//店舗単価は初期値にｾｯﾄ
			afChangeTenpoTankaKbn(2,0);
			afChangeTenpoTankaKbn(2,1);
			//chg end Rev 11.1.17
		}	
	}else{
		if (frmMeisai.selHanseihin.value==1){
			selHonbu.innerHTML = agstrHTML_Haiso_Top + agstrZaikoTani_Haiso + agstrHTML_Haiso;
			selInfo.innerHTML = agstrHTML_Hanseihin + '</table>';
			<%'商品情報管理区分を非表示にする %>
			if (xtr_ShohinInfoKanri != null) {
			    xtr_ShohinInfoKanri.style.display = "none";
			}
			afChangeHurikaeTankaKbn(frmMeisai.hidHurikaeKbn.value,0);
			afChangeHurikaeTankaKbn(frmMeisai.hidNewHurikaeKbn.value,1);
		}else{
			selHonbu.innerHTML = agstrHTML_Haiso_Top + agstrZaikoTani_Haiso + agstrHTML_Haiso;
			selInfo.innerHTML = agstrHTML_Gyosya;
			<%'商品情報管理区分を表示する %>
			if (xtr_ShohinInfoKanri != null) {
			    xtr_ShohinInfoKanri.style.display = "block";
			}
			if (frmMeisai.selHanseihin.value==0){csChgSecondListValue(frmMeisai.selHaisoPattern,frmMeisai.selGyosha.selectedIndex,pPat,false,false,valHaisoPattern,txtHaisoPattern,cntHaisoPattern)};
			//chg sta Rev 11.1.17 店舗単価は初期値にｾｯﾄ
			//afChangeTenpoTankaKbn(frmMeisai.hidTenpoTankaKbn.value,0);
			//afChangeTenpoTankaKbn(frmMeisai.hidShinTenpoTankaKbn.value,1);
			afChangeTenpoTankaKbn(2,0);
			afChangeTenpoTankaKbn(2,1);
			//chg end Rev 11.1.17
<%	if cint(Request("hidPhase"))<>P_SGADD and cint(Request("hidPhase"))<>P_CGADD then	%>
			afChangeHurikaeTankaKbn(frmMeisai.hidHurikaeKbn.value,0);
			afChangeHurikaeTankaKbn(frmMeisai.hidNewHurikaeKbn.value,1);
<%	end if	%>
			}
	}		
}

function afSetImage()
{
	if ((frmMeisai.selSTanYear.value!="") || (frmMeisai.selSTanMonth.value!=99) || (frmMeisai.selSTanDay.value!=99)){
	HSbaika.innerHTML = "<img src='../../common/images/necessary.gif' WIDTH='41' HEIGHT='17'>"
	TSbaika.innerHTML = "<img src='../../common/images/necessary.gif' WIDTH='41' HEIGHT='17'>"
	}else{
	HSbaika.innerHTML = ""
	TSbaika.innerHTML = ""
	}
}


// 振替単価or振替新単価適用区分ラジオボタン変更イベントハンドラ
// 引数: apintSel == 0 : UP(率)
//                == 1 : UP金額
//                == 2 : 固定金額
//       apintDiv == 0 : 振替単価
//                == 1 : 振替新単価
function afChangeHurikaeTankaKbn(apintSel,apintDiv)
{
	var	apStr = "";

	if(apintSel == 0){
		apStr = "UP(率)"
	}
	else if(apintSel == 1){
		apStr = "UP金額"
	}

	if(apintDiv == 0){
		// 振替単価項目名を設定
		divHurikaeTanka.innerText = "振替単価" + apStr
	}
	else{
		// 振替新単価項目名を設定
		divShinHurikaeTanka.innerText = "振替新単価" + apStr
	}
}
// 店舗単価or店舗新単価適用区分ラジオボタン変更イベントハンドラ
// 引数: apintSel == 0 : UP(率)
//                == 1 : UP金額
//                == 2 : 固定金額
//       apintDiv == 0 : 店舗単価
//                == 1 : 店舗新単価
function afChangeTenpoTankaKbn(apintSel,apintDiv)
{
	var	apStr = "";
	var apDmy;

	apDmy = parseInt(apintSel);
	apintSel = apDmy;

	if(isNaN(apintSel) == true) {
		// 数値以外が来た場合は強制的に固定金額設定
		apintSel = 2;
	}
	if(apintSel == 0){
		apStr = "UP(率)"
	}
	else if(apintSel == 1){
		apStr = "UP金額"
	}

	if(apintDiv == 0){
		// 店舗単価項目名を設定
		divTenpoTanka.innerText = "店舗単価" + apStr

		asCalcTenpoBaika(document.frmMeisai.txtHTanka.value,
						document.frmMeisai.txtTTanka.value,
						apintDiv, apintSel);
	}
	else{
		// 店舗新単価項目名を設定
		divShinTenpoTanka.innerText = "店舗新単価" + apStr

		asCalcTenpoBaika(document.frmMeisai.txtHSTanka.value,
						document.frmMeisai.txtTSTanka.value,
						apintDiv, apintSel);
	}	
}

// 売価変更イベントハンドラ
function asChangeBaika(apObject,apMsg,apSel)
{
	var apKbn;
	var apMsgText;

	switch(apMsg){
		case 0:
			apMsgText = "本部単価";
			break;
		case 1:
			apMsgText = "本部新単価";
			break;
		case 2:
			apMsgText = "店舗単価";
			break;
		case 3:
			apMsgText = "店舗新単価";
	}

//	if(afChkNumber(apObject,apMsgText,10,7,2)){
//		return false;
//	}

	// 本部売価
	if(apSel == 0){
		document.frmMeisai.txtHTanka.value = apObject.value;
		apKbn = document.frmMeisai.hidTenpoTankaKbn.value;

		// 固定金額が設定されている場合でかつ店舗単価が0円ならば本部単価を店舗単価に設定
		if(document.frmMeisai.hidTenpoTankaKbn.value == 2 && document.frmMeisai.txtTTanka.value == 0.00) {
			document.frmMeisai.txtTTanka.value = document.frmMeisai.txtHTanka.value;
		}
	}
	// 本部新売価
	else if(apSel == 1){
		document.frmMeisai.txtHSTanka.value = apObject.value;
		apKbn = document.frmMeisai.hidShinTenpoTankaKbn.value;

		// 固定金額が設定されている場合でかつ店舗新単価が0円ならば本部新単価を店舗新単価に設定
		if(document.frmMeisai.hidShinTenpoTankaKbn.value == 2 && document.frmMeisai.txtTSTanka.value == 0.00) {
			document.frmMeisai.txtTSTanka.value = document.frmMeisai.txtHSTanka.value;
		}
	}
	// 店舗売価
	else if(apSel == 2){
		document.frmMeisai.txtTTanka.value = apObject.value;
		apKbn = document.frmMeisai.hidTenpoTankaKbn.value;
	}
	// 店舗新売価
	else{
		document.frmMeisai.txtTSTanka.value = apObject.value;
		apKbn = document.frmMeisai.hidShinTenpoTankaKbn.value;
	}

	if(apKbn == "" || isNaN(apKbn) == true) {
		apKbn = 2;
	}

	if(apSel == 0 || apSel == 2){
		asCalcTenpoBaika(document.frmMeisai.txtHTanka.value,
						document.frmMeisai.txtTTanka.value, apSel, apKbn);
	}
	else{
		asCalcTenpoBaika(document.frmMeisai.txtHSTanka.value,
						document.frmMeisai.txtTSTanka.value, apSel, apKbn);
	}
}

// 本部売価と単価適用区分から店舗売価を計算
function asCalcTenpoBaika(apHonbu,apTenpo,apSel,apKbn)
{
	var	apCalc;

	apHonbu = cfChgStrToNum(apHonbu)
	apTenpo = cfChgStrToNum(apTenpo)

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
		divBaika.innerText = apCalc;
	}
	else{
		divShinBaika.innerText = apCalc;
	}
}
//-->
</script>

<%

'ﾌｨｰﾙﾄﾞ用変数
Dim aglngKigyoCd		'企業CD
Dim agstrKShokuCd		'企業食材CD
Dim agstrKShokuNm		'企業食材名称
Dim agstrKShokuNmK		'企業食材カナ名称
Dim aglngHanseihin		'半製品区分
Dim aglngDaiCd			'大分類CD
Dim aglngChuCd			'中分類CD
Dim aglngHaisoCd		'配送部門CD
Dim aglngChotani		'調理単位
Dim agdblChoritu		'調理倍率
Dim agdblHaiki			'廃棄率
Dim aglngShiireKbn		'仕入区分
Dim aglngKeihiKbn		'経費区分
Dim aglngTana			'棚番

'---Rev.10.8.2--------------------s
Dim agstrPbNbKbn		'PB/NB区分
'---Rev 10.8.2--------------------e

Dim aglngShokuzaiID		'食材ID
Dim agselGyoshaCd		'業者CD
Dim aglngGyoshaCd
Dim agstrGShokuCd		'業者食材CD
Dim agstrGShokuNm		'業者食材名称
Dim agstrGShokuNmK		'業者食材カナ名称
Dim agstrKikaku			'規格
Dim agstrKikakuK		'規格カナ名称
Dim agstrToriFrom		'取扱開始日
Dim agstrToriTo			'取扱終了日
'add sta Rev 11.1.17
Dim apstrGToriFrom		'業者取扱開始日
Dim apstrGToriTo		'業者取扱終了日
'add end Rev 11.1.17
Dim agstrSTan			'新単価開始日
Dim agdblHTanka			'本部単価
Dim agdblTTanka			'店舗単価
Dim agdblHSTanka		'本部新単価
Dim agdblTSTanka		'店舗新単価
Dim aglngTanTani		'単価単位
Dim aglngHaTani			'発注単位
Dim agdblHacchuIrisu	'発注入数
Dim aglngShohiKbn		'消費税区分
Dim aglngHacchuKbn		'発注区分
Dim aglngButuKbn		'物流区分

'追加 Rev 1.1.0 by yamamura -------s
Dim agintSyokutiKbn		'諸口区分
Dim agintSoubahinKbn	'相場品区分
'追加 Rev 1.1.0 by yamamura -------e

Dim aglngZaiko			'在庫単位
Dim aglngHacchu			'発注単位
Dim agdblIrisu			'入数
Dim agdbcHurikae		'振替単位

Dim agdblGenka			'原価

'∞∞∞ 項目追加 05/02/17 ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞
	Dim aglngHaisoKbn				'配送区分
	Dim agstrNewHurikaeDt 			'新振替単価開始日
		Dim agstrNewHurikaeDtY 			'新振替単価開始日(年)
		Dim agstrNewHurikaeDtM 			'新振替単価開始日(月)
		Dim agstrNewHurikaeDtD 			'新振替単価開始日(日)
	Dim aglngHurikaeKbn	 			'振替単価適用区分
	Dim aglngNewHurikaeKbn	 		'新振替単価適用区分
	Dim aglngNewHurikae	 			'新振替単価
'∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞

Dim agstrDaiData()		'大分類保存配列
Dim agintDaiCnt			'大分類保存配列・件数
Dim agstrChuData()		'中分類保存配列
Dim agintChuCnt			'中分類保存配列・件数
Dim agstrHaisoData()	'配送部門保存配列
Dim agintHaisoCnt		'配送部門保存配列・件数
Dim agstrTaniData()		'単位検索結果データ
Dim agintTaniCnt		'単位検索データ総数
Dim agstrTanaData()		'棚番保存配列
Dim agintTanaCnt		'棚番保存配列・件数
Dim agstrGyoshaData()	'業者保存配列
Dim agintGyoshaCnt		'業者保存配列・件数

Dim agintResultFlg		'検索結果フラグ
Dim aglngYear_First
Dim aglngYear_Last
dim agintRecCont
Dim agstrSql
Dim agintPhase			'ﾌｪｰｽﾞ

Dim agintSinShiire  

Dim aglngIdx			'ループカウンタ
Dim agintDate
Dim agintYear
Dim agintMonth
Dim agstrSysDate		'システム日付
Dim aglngInfoPtn		'情報パターン（1:半製品 2:本部発注＆半製品 3:業者 4:本部発注＆業者）
Dim agstrSessionId		'セッションID
Dim agstrGSM

Dim agstrProgId			'gmf480からﾘﾝｸ時使用

Dim aglngTenpoTankaKbn		' 単価適用区分
Dim aglngShinTenpoTankaKbn	' 新単価適用区分

Dim	agstrHaisoPatternTbl()	' 配送パターン配列
Dim aglngHaisoPatternCnt	' 配送パターン検索結果件数
Dim agintHaisoPatternResult	' 配送パターン検索結果
Dim aglngHaisoPatternCd		' 配送パターンCD
Dim agstrHaisoPatternNm		' 配送パターン名称
Dim apintTokusyuFlg			'食材特殊フォーマット使用フラグ
Dim agstrJisyakanri			'自社管理項目

Dim apintLossKbn			'ロス管理対象区分 2013/06/06 add sato
Dim agstrHanseihinFrom		'新半製品開始日 2013/06/06 add sato
Dim agdblHanseihinGenka		'新半製品原価 2013/06/06 add sato

Dim apintShohinInfoKanriDispFlg '商品情報管理区分表示ﾌﾗｸﾞ（0:非表示 1:表示）
Dim agintShohinInfoKanriKbn     '商品情報管理区分（0:対象 1:対象外）
	
	'システム日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)

	'メイン
	call asMain

	
Sub asMain()
'************************************************************************
'*  関数名　　: sub asMain()
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'*          　: 2005/02/22 Rev 5.2.16 配送区分等の追加　by Motono
'*			  : 2010/08/02 Rev 10.8.2 PB/NB区分を追加　by 神田
'*　        　: 2013/02/07 Rev 13.2.7  項目『自社管理項目』追加 by 渡邉
'*            : Rev 14.6.17 項目『商品情報管理区分』メンテナンスを可能とする by 森川
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub

	Call cfChgStrToNum
	Call csRoundNumber
	
	'発注基本データ取得
	If Not afGetHKihonDate() Then
		apintTokusyuFlg = 0
	End If

	'年始め、終わりセット
	aglngYear_First = DatePart("yyyy",now)
	aglngYear_Last = DatePart("yyyy",dateadd("yyyy",4,now))
	
	agintYear=DatePart("yyyy",now)			'当年
	agintMonth=DatePart("m",now)			'当月
	agintDate=cint(right(agstrSysDate,2))	'日	
	
	'ﾌｨｰﾙﾄﾞ設定
	aglngKigyoCd	= Request("hidKigyoCd")				'企業コード
	aglngInfoPtn	= Request("hidInfoPtn")				'情報パターン
	agintPhase		= cint(Request("hidPhase"))			'フェイズ
	agstrSessionId	= session.SessionID					'セッションID

	aglngShokuzaiID	= Request("hidShokuzaiID")			'食材ID

	agstrKShokuCd	= Request("txtKShokuCd")			'企業食材コード
	agstrKShokuNm	= Request("txtKShokuNm")			'企業食材名称
	agstrKShokuNmK	= Request("txtKShokuNmK")			'企業食材カナ名称
	aglngHanseihin	= cfSetZero(Request("selHanseihin"))'半製品区分
	aglngDaiCd		= afSetNoselect(Request("selDai"))	'大分類
	aglngChuCd		= afSetNoselect(Request("selChu"))	'中分類
	aglngHaisoCd	= afSetNoselect(Request("selHaiso"))'配送部門
	aglngChotani	= Request("selChoTani")				'調理単位
	agdblChoritu	= Formatnumber(cfSetZero(Request("txtChoritu")),3,-1,0,0)	'調理倍率
	agdblHaiki		= Formatnumber(cfSetZero(Request("txtHaiki")),1,-1,0,0)		'廃棄率
	aglngShiireKbn	= cfSetZero(Request("selShiireKbn"))'仕入区分
	aglngKeihiKbn	= cfSetZero(Request("selKeihiKbn"))	'経費区分
	aglngTana		= afSetNoselect(Request("selTana"))	'棚番
	
'---Rev 10.8.2-----s
	agstrPbNbKbn	= CStr(Request("selPbNbKbn"))		'PB/NB区分
'---Rev 10.8.2-----e
	if apintTokusyuFlg = 0 then
		agstrJisyakanri = ""
	else
		agstrJisyakanri = Request("txtJisyakanri")		'自社管理項目
	end if
	
	'add 2013/06/06 --
	apintLossKbn		= Request("rdoLossKbn")				'ロス管理対象区分
	
	'新半製品開始日
	if (Request("selHanseihinFromYear")="") then
		agstrHanseihinFrom = "9999/99/99"
	else
		agstrHanseihinFrom = cfFormatDate(Request("selHanseihinFromYear"),Request("selHanseihinFromMonth"),Request("selHanseihinFromDay"))	
	end if	
	
	agdblHanseihinGenka		= Formatnumber(cfSetZero(Request("txtHanseihinGenka")),2,-1,0,0) 	'新半製品原価
	'add 2013/06/06 --
	
	agintShohinInfoKanriKbn = cfSetZero(Request("rdoShohinInfoKanriKbn"))   '商品情報管理区分
	
	agselGyoshaCd	= cfSetZero(Request("selGyosha"))	'業者コード
	agstrGShokuCd	= Request("txtGShokuCd")			'業者食材コード
	agstrGShokuNm	= Request("txtGShokuNm")			'業者食材名称
	agstrGShokuNmK	= Request("txtGShokuNmK")			'業者食材カナ名称
	agstrKikaku		= Request("txtKikaku")				'規格
	agstrKikakuK	= Request("txtKikakuK")				'規格カナ名称
	
	agintSinShiire  = Request("hidSinSiire")
	agstrProgId		= Request("hidProgID")				'ﾌﾟﾛｸﾞﾗﾑID
	
	if (Request("selToriFromYear")="") then
		agstrToriFrom = cfFormatDate(agintYear,agintMonth,agintDate)	
	else
		agstrToriFrom	= cfFormatDate(Request("selToriFromYear"),Request("selToriFromMonth"),Request("selToriFromDay"))	'取扱開始日
	end if
	
	if (Request("selToriToYear")="") then
		agstrToriTo = "9999/99/99"
	else
		agstrToriTo	= cfFormatDate(Request("selToriToYear"),Request("selToriToMonth"),Request("selToriToDay"))	'取扱終了日
	end if

'add sta Rev 11.1.17
	if (Request("selGToriFromYear")="") then
		apstrGToriFrom = cfFormatDate(agintYear,agintMonth,agintDate)	
	else
		apstrGToriFrom	= cfFormatDate(Request("selGToriFromYear"),Request("selGToriFromMonth"),Request("selGToriFromDay"))	'業者取扱開始日
	end if
	
	if (Request("selGToriToYear")="") then
		apstrGToriTo = "9999/99/99"
	else
		apstrGToriTo	= cfFormatDate(Request("selGToriToYear"),Request("selGToriToMonth"),Request("selGToriToDay"))	'業者取扱終了日
	end if
'add end Rev 11.1.17
	
	if (Request("selSTanYear")="") then
		agstrSTan = "9999/99/99"
	else
		agstrSTan = cfFormatDate(Request("selSTanYear"),Request("selSTanMonth"),Request("selSTanDay"))	'新単価開始日
	end if


	agdblHTanka		= Formatnumber(cfSetZero(Request("txtHTanka")),2,-1,0,0)	'本部単価
	agdblTTanka		= Formatnumber(cfSetZero(Request("txtTTanka")),2,-1,0,0)	'店舗単価
	agdblHSTanka	= Formatnumber(cfSetZero(Request("txtHSTanka")),2,-1,0,0)	'本部新単価
	agdblTSTanka	= Formatnumber(cfSetZero(Request("txtTSTanka")),2,-1,0,0)	'店舗新単価
	aglngTanTani	= cfSetZero(Request("selTanTani"))	'単価単位
	aglngHaTani		= cfSetZero(Request("selHaTani"))	'発注単位
	if Request("txtHacchu")="" then
		agdblHacchuIrisu = "1.000"
	else 
		agdblHacchuIrisu = Request("txtHacchu")
	end if
	agdblHacchuIrisu= Formatnumber(agdblHacchuIrisu,3,-1,0,0)	'発注入数
	aglngShohiKbn	= cfSetZero(Request("selShohiKbn"))	'消費税区分
	aglngHacchuKbn	= cfSetZero(Request("selHacchuKbn"))'発注区分
	aglngButuKbn	= cfSetZero(Request("selButuKbn"))	'物流区分

'追加 Rev 1.1.0 by yamamura -------s
	agintSyokutiKbn	= cfSetZero(Request("selSyokutiKbn"))	'諸口区分
	agintSoubahinKbn= cfSetZero(Request("selSoubahinKbn"))	'相場品区分
'追加 Rev 1.1.0 by yamamura -------e
	aglngZaiko		= cfSetZero(Request("selZaiko"))	'在庫単位
	aglngHacchu		= cfSetZero(Request("selHacchu"))	'発注単位
	agdblIrisu		= Formatnumber(cfSetZero(Request("txtIrisu")),3,-1,0,0) 	'入数
	agdbcHurikae	= Formatnumber(cfSetZero(Request("txtHurikae")),2,-1,0,0) 	'振替単価

	agdblGenka		= Formatnumber(cfSetZero(Request("txtGenka")),2,-1,0,0) 	'原価
'∞∞∞ 項目追加 05/02/17 ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞
	aglngHaisoKbn		= cfSetZero(Request("hidHaisoKbn"))			'配送区分
	if (Request("NewHurikaeDt")="") then
		agstrNewHurikaeDt = "9999/99/99"
	else
		agstrNewHurikaeDt	= Request("NewHurikaeDt")	'新振替単価開始日
	end if	
	agstrNewHurikaeDtY	= Left(agstrNewHurikaeDt,4)		'新振替単価開始日(年)
	agstrNewHurikaeDtM	= Mid(agstrNewHurikaeDt,6,2)	'新振替単価開始日(月)
	agstrNewHurikaeDtD	= Right(agstrNewHurikaeDt,2)	'新振替単価開始日(日)
	if (Request("hidHurikaeKbn")="") then
		aglngHurikaeKbn=2
	else
		aglngHurikaeKbn		= Request("hidHurikaeKbn")			'振替単価適用区分
	end if	
	if (Request("hidNewHurikaeKbn")="") then
		aglngNewHurikaeKbn=2
	else
		aglngNewHurikaeKbn	= Request("hidNewHurikaeKbn")			'振替単価適用区分
	end if	
	aglngNewHurikae		= Formatnumber(cfSetZero(Request("txtNewHurikae")),2,-1,0,0) 	'新振替単価
'∞∞∞ 項目追加 05/02/17 ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞

	' 単価区分
	aglngTenpoTankaKbn = Request("hidTenpoTankaKbn")
	If aglngTenpoTankaKbn = "" Or IsNull(aglngTenpoTankaKbn) Then
		' 値が未設定の場合はデフォルト値(固定金額)を設定
		aglngTenpoTankaKbn = 2
	End If
	' 新単価区分
	aglngShinTenpoTankaKbn = Request("hidShinTenpoTankaKbn")
	If aglngShinTenpoTankaKbn = "" Or IsNull(aglngShinTenpoTankaKbn) Then
		' 値が未設定の場合はデフォルト値(固定金額)を設定
		aglngShinTenpoTankaKbn = 2
	End If
	' 配送パターンCD
	aglngHaisoPatternCd = cfSetZero(Request("selHaisoPattern"))

	if agintPhase < P_UGUPD then
		'検索条件の大分類データ取得
		if not (afGetDai()) then exit sub
	
		'検索条件の中分類データ取得
		if not (afGetChu()) then exit sub

		'検索条件の配送部門データ取得
		if not (afGetHaiso()) then exit sub

		'検索条件の棚番データ取得
		if not (afGetTana()) then exit sub
	
		'親子コンボセット
		cgstrSecondValueNm	= "valChu"									'中分類リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm	= "txtChu"									'中分類リストボックスTEXT  JAVA格納配列名
		cgstrSecondCountNm	= "cntChu"									'中分類リスト企業毎カウントJAVA格納配列名
		call csMoveArray(agstrDaiData,cgintFirst)						'配列セット(大分類)
		call csMoveArray(agstrChuData,cgintSecond)						'配列セット(中分類)
		call csMakeSecondArray(agintResultFlg,agintDaiCnt,0,0,1,2)		'Java配列セット(大分類)
		call csResetSel
	
		call csChgSecondListValue()	
	end if
	
	'検索条件の単位データ取得
	if not (afGetTani()) then exit sub

	'検索条件の業者データ取得
	if not (afGetGyosha()) then exit sub

	'配送パターン取得
	If not afGetHaisoPatternData Then Exit Sub
	
	'商品情報管理区分表示ﾌﾗｸﾞの取得
	if not afGetShohinInfoDispFlg() then exit sub

	select Case agintPhase
	Case P_UKUPD,P_DKDEL,P_UGUPD,P_DGDSP,P_GNUPD
	'明細表示(企業食材更新時,企業食材削除時,業者食材更新時,業者食材表示時)
		if agintPhase >= P_UGUPD then
			aglngInfoPtn=3				'出力ﾊﾟﾀｰﾝのｾｯﾄ
		end if
		if not(asGetMeisai) then exit sub
		if agintPhase >= P_SGADD then
			call asGyosyaOnlyHTML
		else
			call asMeisaiHTML
		end if
	Case P_CKUPD,P_GNUPD,P_CNUPD
	'更新キャンセル時表示
		call asMakeHTML()
		call asMeisaiHTML
	Case P_SKADD
	'新規登録(企業食材追加時)
		agdblIrisu = "1.000"
		call asMakeHTML()
		agdblChoritu = "1.000"	'初期値設定
		call asShinkiHTML
	Case P_CKADD,P_FKADD
	'登録キャンセル,複写登録(企業食材)
		call asMakeHTML()
		call asShinkiHTML	
	case P_CGADD
		call asMakeHTML()
		call asGyosyaHTML
	case P_CGUPD
		call asMakeHTML()
		call asGyosyaOnlyHTML
	case P_SGADD
	'業者食材登録
		if not(asGetMeisai) then exit sub
		call asGyosyaHTML
	Case P_KDEL,P_GDEL,P_ADEL
	'データ削除終了
		call asDelHTML
	Case P_KADD,P_GADD
	'データ登録終了
		call asTourokuHTML
	Case P_KUPD,P_GUPD,P_CUPD
	'データ更新終了
		call asKoushinHTML
	End select
End sub
%>

<%
function afGetDai()
'************************************************************************
'*  関数名　　: function afGetDai() 
'*  機能概要　: 検索条件の大分類データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'************************************************************************

	afGetDai = false
	
	agstrSql = "SELECT 大分類CD,大分類名称 FROM M_大分類 WHERE 企業CD = " & aglngKigyoCd & " ORDER BY 大分類CD"
	select case cfMkArraySearchData(agstrSql,agintDaiCnt,agstrDaiData,True)
	case SQL_NG
	'エラー
		call asDisplayMsg(99,0)
		call csOutputLogTxt(err.number & err.Description, "afGetDai(meisai.asp)【SQL】" & agstrSql , "Error","gmf470")
		exit function
	case SQL_DATA_NONE,SQL_DATA_DEL
	'検索データ無しエラー
	'	call asDisplayMsg(7)
	'	exit function
	end select

	afGetDai = true
	
End function
%>
<%
function afGetChu()
'************************************************************************
'*  関数名　　: function afGetChu() 
'*  機能概要　: 検索条件の中分類データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'************************************************************************

	afGetChu = false
	
	agstrSql = "SELECT 大分類CD,中分類CD,中分類名称 FROM M_中分類 WHERE 企業CD = " & aglngKigyoCd & " ORDER BY 大分類CD,中分類CD"
	
	agintResultFlg = cfMkArraySearchData(agstrSql,agintChuCnt,agstrChuData,True)
 	select case agintResultFlg
	case SQL_NG
	'エラー
		call asDisplayMsg(99,0)
		call csOutputLogTxt(err.number & err.Description, "afGetChu(meisai.asp)【SQL】" & agstrSql , "Error","gmf470")
		exit function
	case SQL_DATA_NONE,SQL_DATA_DEL
	'検索データ無しエラー
	'	call asDisplayMsg(8)
	'	exit function
	end select

	afGetChu = true
	
End function
%>
<%
function afGetHaiso()
'************************************************************************
'*  関数名　　: function afGetHaiso() 
'*  機能概要　: 検索条件の配送部門データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'************************************************************************

	afGetHaiso = false
	
	agstrSql = "SELECT 店舗CD,店舗名称 FROM M_店舗 WHERE 店舗区分 = 2 and 企業CD = " & aglngKigyoCd & " ORDER BY 店舗CD"
	select case cfMkArraySearchData(agstrSql,agintHaisoCnt,agstrHaisoData,True)
	case SQL_NG
	'エラー
		call asDisplayMsg(99,0)
		call csOutputLogTxt(err.number & err.Description, "afGetHaiso(meisai.asp)【SQL】" & agstrSql , "Error","gmf470")
		exit function
	case SQL_DATA_NONE,SQL_DATA_DEL
	'検索データ無しエラー
	'	call asDisplayMsg(9)
	'	exit function
	end select

	afGetHaiso = true
	
End function
%>
<%
function afGetTani()
'************************************************************************
'*  関数名　　: function afGetTani() 
'*  機能概要　: 検索条件の単位データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'************************************************************************

	afGetTani = false

	'SQL文
	agstrSql = "select 単位CD,単位名称 from M_単位 order by 単位CD" 
	
	select case cfMkArraySearchData(agstrSql,agintTaniCnt,agstrTaniData,True)
	case SQL_NG
	'Dbエラー時処理
		 call asDisplayMsg(99,0)
		 call csOutputLogTxt(err.number & err.Description, "afGetTani(meisai.asp)【SQL】" & agstrSql , "Error","gmf470")
		 exit function
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		 call asDisplayMsg(10,0)
		 call csOutputLogTxt(err.number, "afGetTani(meisai.asp):DATA_NONE【SQL】" & agstrSql, "Error","gmf470")
		 exit function
	end select

	afGetTani = true
	
End function
%>
<%
function afGetTana()
'************************************************************************
'*  関数名　　: function afGetTana() 
'*  機能概要　: 検索条件の棚番データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'************************************************************************

	afGetTana = false
	
	agstrSql = "SELECT 棚番CD,棚番名称 FROM M_棚番 WHERE 企業CD = " & aglngKigyoCd & " ORDER BY 棚番CD"
	select case cfMkArraySearchData(agstrSql,agintTanaCnt,agstrTanaData,True)
	case SQL_NG,SQL_DATA_DEL
	'エラー
		call asDisplayMsg(99,0)
		call csOutputLogTxt(err.number & err.Description, "afGetTana(meisai.asp)【SQL】" & agstrSql , "Error","gmf470")
		exit function
	case SQL_DATA_NONE,SQL_DATA_DEL
	'検索データ無しエラー
	'	call asDisplayMsg(11)
	'	exit function
	end select

	afGetTana = true
	
End function
%>

<%
function afGetGyosha()
'************************************************************************
'*  関数名　　: function afGetGyosha() 
'*  機能概要　: 検索条件の業者データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'************************************************************************

	afGetGyosha = false

	
	agstrSql = "SELECT 仕入先CD,仕入先略称 FROM M_企業仕入先 WHERE 企業CD = " & aglngKigyoCd & " ORDER BY 仕入先CD"
	select case cfMkArraySearchData(agstrSql,agintGyoshaCnt,agstrGyoshaData,True)
	case SQL_NG,SQL_DATA_DEL
	'エラー
		call asDisplayMsg(99,0)
		call csOutputLogTxt(err.number & err.Description, "afGetGyosha(meisai.asp)【SQL】" & agstrSql , "Error","gmf470")
		exit function
	case SQL_DATA_NONE,SQL_DATA_DEL
	'検索データ無しエラー
		call asDisplayMsg(17,0)
		exit function
	end select

	afGetGyosha = true
	
End function
%>
<%
function afGetShohinInfoDispFlg()
'************************************************************************
'*  関数名　　: function afGetShohinInfoDispFlg() 
'*  機能概要　: 商品情報管理区分表示ﾌﾗｸﾞの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 14.6.17 項目『商品情報管理区分』メンテナンスを可能とする by 森川
'************************************************************************
    Dim xTemp
    
    afGetShohinInfoDispFlg = false
    
	agstrSql = "SELECT "
	agstrSql = agstrSql & " M_企業修正.食の安心情報サービス使用区分"
	agstrSql = agstrSql & " FROM M_企業修正"
	agstrSql = agstrSql & " WHERE M_企業修正.企業CD = " & aglngKigyoCd
	
	Select Case cfGetSearchData(agstrSql, xTemp, True)
	case SQL_NG
	'エラー
		call asDisplayMsg(99,0)
		call csOutputLogTxt(err.number & err.Description, "afGetShohinInfoDispFlg(meisai.asp)【SQL】" & agstrSql , "Error","gmf470")
		exit function
	case SQL_DATA_NONE
	'検索データ無しエラー
		call asDisplayMsg(19,0)
		call csOutputLogTxt(err.number, "afGetShohinInfoDispFlg(meisai.asp):DATA_NONE【SQL】" & agstrSql, "Error","gmf470")
		exit function
	end select
	
	apintShohinInfoKanriDispFlg = CStr(xTemp)
	
	afGetShohinInfoDispFlg = true
	
End function
%>
<%
function asGetMeisai()
'************************************************************************
'*  関数名		: asGetMeisai() 
'*  機能概要	: 明細データの取得
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: 2001/03/16 Ver 001 版数を001とする  by 大谷
'*				: 2005/02/22 Rev 5.2.16 配送区分等の追加　by Motono
'*				: 2010/08/02 Rev 10.8.2 PB/NB区分を追加　by 神田
'*				: Rev 11.12.6 業者食材登録時に企業食材情報を表示するように修正 by 鈴木
'*　        　　: 2013/02/07 Rev 13.2.7  項目『自社管理項目』追加 by 渡邉
'*　        　	: 2013/06/06 Rev 13.6.6  項目『ロス管理対象区分』追加 by 佐藤
'************************************************************************
	
	asGetMeisai = False
	
	'データベース接続
	Call cfConnectDatabase

	If agintPhase <= P_CGADD Then
		'SQL文作成
		agstrSql = "select * from M_企業食材 " _
				 & "where M_企業食材 .企業CD = " & aglngKigyoCd & " and M_企業食材 .企業食材CD = '" & agstrKShokuCd & "'"

		objRS.Open agstrSql,objConn

		If objRS.EOF Then
			'データがすでに削除されている時の処理
			%>
			<body>
				<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
				<tr align="center">
					<td NOWRAP align="center">
					<center>
						<font color="red" ><strong>企業食材マスタの企業食材コード「<% = agstrKShokuCd %>」は、他のユーザにより<br>
						データが削除されています</strong></font></center></td></tr>
				</table>
			</body>
			</html>
			<%
			Call cfCloseDatabase
			Exit Function
			
		Else

			agstrKShokuNm	= objRS("企業食材名称")		'企業食材名称
			agstrKShokuNmK	= objRS("企業食材ｶﾅ名称")	'企業食材ｶﾅ名称
			aglngHanseihin	= objRS("半製品区分")		'半製品区分

			
			if (objRS("新仕入先開始日") > agstrSysDate) then
				aglngShokuzaiID	= objRS("旧食材ID")			'旧食材ID
			else
				aglngShokuzaiID	= objRS("新食材ID")			'新食材ID
			end if
	
			aglngDaiCd		= objRS("大分類CD")			'大分類CD
			aglngChuCd		= objRS("中分類CD")			'中分類CD
			aglngHaisoCd	= objRS("配送部門CD")		'配送部門CD
				
			aglngChotani	= objRS("調理単位CD")		'調理単位CD
			agdblChoritu	= Formatnumber(cfSetZero(objRS("調理倍率")),3,-1,0,0)		'調理倍率
			agdblHaiki		= Formatnumber(cfSetZero(objRS("廃棄率")),1,-1,0,0)			'廃棄率
			aglngShiireKbn	= objRS("仕入区分")			'仕入区分
			aglngKeihiKbn	= objRS("経費区分")			'経費区分
			aglngTana		= objRS("棚番CD")			'棚番CD 
			
			'---Rev 10.8.2-------s
			agstrPbNbKbn	= objRS("商品区分")			'PB/NB区分
			'---Rev 10.8.2-------e
			
			aglngZaiko		= objRS("本部在庫単位")		'本部在庫単位
			aglngHacchu		= objRS("本部発注単位")		'本部発注単位
			agdblIrisu		= Formatnumber(cfSetZero(objRS("本部入数")),3,-1,0,0)		'本部入数
			agdbcHurikae	= Formatnumber(cfSetZero(objRS("振替単価")),2,-1,0,0)		'振替単価
			
			agdblGenka		= Formatnumber(cfSetZero(objRS("半製品原価")),2,-1,0,0)		'半製品原価
'∞∞∞ 項目追加 05/02/17 ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞
			aglngHaisoKbn	= objRS("配送区分")						'配送区分
			agstrNewHurikaeDt		= objRS("新振替単価開始日")		'新振替単価開始日
				agstrNewHurikaeDtY	= Left(agstrNewHurikaeDt,4)		'新振替単価開始日(年)
				agstrNewHurikaeDtM	= Mid(agstrNewHurikaeDt,6,2)	'新振替単価開始日(月)
				agstrNewHurikaeDtD	= Right(agstrNewHurikaeDt,2)	'新振替単価開始日(日)
			aglngHurikaeKbn			= objRS("振替単価適用区分")		'振替単価適用区分
			aglngNewHurikaeKbn		= objRS("新振替単価適用区分")	'新振替単価適用区分
			aglngNewHurikae			= Formatnumber(cfSetZero(objRS("新振替単価")),2,-1,0,0)		'新振替単価
'∞∞∞ 項目追加 05/02/17 ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞
			'if apintTokusyuFlg = 1 then
			if (apintTokusyuFlg = 1 or apintTokusyuFlg = 2) then
				agstrJisyakanri = objRS("自社管理項目")		'自社管理項目
				if (agstrJisyakanri = "") or isnull(agstrJisyakanri) then
					agstrJisyakanri = "　"
				end if
				
			else
				agstrJisyakanri = ""
			end if

			'2013/06/06 add --
			if (apintTokusyuFlg = 2) then
				apintLossKbn = objRS("ロス管理対象区分")	'ロス管理対象区分
			else
				apintLossKbn = ""
			end if
						
			agstrHanseihinFrom = objRS("新半製品開始日")		'新半製品開始日
			if (agstrHanseihinFrom = "") or isnull(agstrHanseihinFrom) then
				agstrHanseihinFrom = "9999/99/99"
			end if
			
			agdblHanseihinGenka = Formatnumber(cfSetZero(objRS("新半製品原価")),2,-1,0,0)		'新半製品原価		
			'2013/06/06 add --			
						
			
			objRS.Close
			
			'マスタの存在チェック
			'★大分類★
			if not (afMDataChk(aglngDaiCd,"select 大分類CD from M_大分類 where 企業CD = " & aglngKigyoCd & " and 大分類CD = " & aglngDaiCd &"",7)) then exit function
			
			'★中分類★
			if (aglngDaiCd <> "0" and aglngChuCd <> "0") then
				if not (afMDataChk(aglngChuCd,"SELECT 中分類CD from M_中分類 where 企業CD = " & aglngKigyoCd & " and 大分類CD = " & aglngDaiCd &" and 中分類CD = " & aglngChuCd &"",8)) then exit function
			end if
			
			'★配送部門★
			if not (afMDataChk(aglngHaisoCd,"SELECT 店舗CD from M_店舗 where 店舗区分 = 2 and 企業CD = " & aglngKigyoCd & " and 店舗CD =" & aglngHaisoCd & "",9)) then exit function

			'★調理単位★
			if not (afMDataChk(aglngChotani,"select 単位CD from M_単位 where 単位CD = " & aglngChotani & "",10)) then exit function

			'★棚番★
			if not (afMDataChk(aglngTana,"select 棚番CD from M_棚番 where 企業CD = " & aglngKigyoCd & " and 棚番CD = " & aglngTana &"",11)) then exit function


			'情報パターン（1:半製品 2:本部発注＆半製品 3:業者 4:本部発注＆業者）
			if (aglngHanseihin = "1") then
			'●半製品
				if (aglngHaisoCd = "0") And (aglngHaisoKbn="0") then
				'○配送部門選択なし
					aglngInfoPtn = 1
				else
				'○配送部門選択あり
					aglngInfoPtn = 2
				end if
			else'**** Else部分は使用していない ****
			'●食材
				if (aglngHaisoCd = "0") then
				'○配送部門選択なし
					aglngInfoPtn = 3
				else
				'○配送部門選択あり
					aglngInfoPtn = 4
				end if
				
				'★在庫単位★
				if not (afMDataChk(aglngZaiko,"select 単位CD from M_単位 where 単位CD = " & aglngZaiko & "",13)) then exit function
				
				'★発注単位★
				if not (afMDataChk(aglngHacchu,"select 単位CD from M_単位 where 単位CD = " & aglngHacchu & "",14)) then exit function
				
			End If
		End If
	End If

	if (aglngInfoPtn >= 3) then
		'SQL文作成
		agstrSql = "select * from M_業者企業食材 where 食材ID = " & aglngShokuzaiID

		objRS.Open agstrSql,objConn

		if objRS.EOF then
			'データがすでに削除されている時の処理
			%>
			<body>
				<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
				<tr align="center">
					<td NOWRAP align="center">
					<center>
						<font color="red" ><strong>業者食材マスタの企業食材コード「<% = agstrKShokuCd %>」は、他のユーザにより<br>
						データが削除されています</strong></font></center></td></tr>
				</table>
			</body>
			</html>
			<%
			Call cfCloseDatabase
			Exit Function
		Else
			If agintPhase>=P_UGUPD Then
				agstrKShokuNm	= objRS("企業食材名称")		'企業食材名称
				agstrKShokuNmK	= objRS("企業食材ｶﾅ名称")	'企業食材ｶﾅ名称
				aglngDaiCd		= objRS("大分類CD")			'大分類CD
				aglngChuCd		= objRS("中分類CD")			'中分類CD
			End If
			agselGyoshaCd	= objRS("業者CD")			'業者コード
			agstrGShokuCd	= objRS("業者食材CD")		'業者食材コード
			agstrGShokuNm	= objRS("業者食材名称")		'業者食材名称
			agstrGShokuNmK	= objRS("業者食材ｶﾅ名称")	'業者食材カナ名称
			agstrKikaku		= objRS("規格")				'規格
			agstrKikakuK	= objRS("規格ｶﾅ名称")		'規格カナ名称
			agstrToriFrom	= objRS("取扱開始日")		'取扱開始日
			agstrToriTo		= objRS("取扱終了日")		'取扱終了日
			'add sta Rev 11.1.17
			apstrGToriFrom	= objRS("業者取扱開始日")	'業者取扱開始日
			apstrGToriTo	= objRS("業者取扱終了日")	'業者取扱終了日
			'add end Rev 11.1.17
			agstrSTan		= objRS("新単価開始日")		'新単価開始日
			agdblHTanka		= Formatnumber(cfSetZero(objRS("本部旧売価")),2,-1,0,0)		'本部旧売価
			agdblHSTanka	= Formatnumber(cfSetZero(objRS("本部新売価")),2,-1,0,0)		'本部新売価
			agdblTTanka		= Formatnumber(cfSetZero(objRS("店舗旧売価")),2,-1,0,0)		'店舗旧売価
			agdblTSTanka	= Formatnumber(cfSetZero(objRS("店舗新売価")),2,-1,0,0)		'店舗新売価
		
			aglngTanTani	= objRS("単価単位")			'単価単位
			agdblHacchuIrisu	= Formatnumber(cfSetZero(objRS("発注入数")),3,-1,0,0)	'発注入数
			aglngHaTani		= objRS("発注単位")			'発注単位
			aglngShohiKbn	= objRS("消費税区分")		'消費税区分
			aglngHacchuKbn	= objRS("発注区分")			'発注区分
			aglngButuKbn	= objRS("物流区分")			'物流区分
			
		
			'追加 Rev 1.1.0 by yamamura -------s
			agintSyokutiKbn	= objRS("諸口区分")			'諸口区分
			agintSoubahinKbn= objRS("相場品区分")		'業者相場品区分
			'追加 Rev 1.1.0 by yamamura -------e
	        
	        agintShohinInfoKanriKbn = objRS("商品情報管理区分")			'商品情報管理区分
	        
			objRS.close

				
			'★業者名称★
			if not (afMDataChk(agselGyoshaCd,"select 仕入先CD from M_企業仕入先 where 企業CD = " & aglngKigyoCd & " and 仕入先CD = " & agselGyoshaCd & "",12)) then exit function

			'★単価単位★
			if not (afMDataChk(aglngTanTani,"select 単位CD from M_単位 where 単位CD = " & aglngTanTani & "",15)) then exit function
				
			'★発注単位★
			if not (afMDataChk(aglngHaTani,"select 単位CD from M_単位 where 単位CD = " & aglngHaTani & "",16)) then exit function

		end if
	end if

	call cfCloseDatabase
		
	if agintPhase = P_SGADD then	
		call asClearData
	end if

	call asMakeHTML
	
	asGetMeisai = true
end function
%>

<%
function afMDataChk(apintCd,apstrSql,apintMsgCd)
'************************************************************************
'*  関数名　　: function afSetNoselect() 
'*  機能概要　: 
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　	 : 2001/03/16 Ver 001 版数を001とする  by 大谷
'************************************************************************
	
	afMDataChk = false
	
	if (apintCd <> "0") then
		objRS.Open apstrSql,objConn
	
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			call asDisplayMsg(99,0)
			call csOutputLogTxt(err.number & err.Description, "afMDataChk[" & apintMsgCd & "](meisai.asp)【SQL】" & agstrSql , "Error","gmf470")
			call cfCloseDatabase
			exit function
		else
			if objRS.EOF then
				call asDisplayMsg(apintMsgCd,0)
				call csOutputLogTxt(err.number, "afMDataChk[" & apintMsgCd & "](meisai.asp):DATA_NONE【SQL】" & agstrSql, "Error","gmf470")
				call cfCloseDatabase
				exit function
			end if
		end if
		objRS.close
	end if

	afMDataChk = true

End function
%>

<%
Sub asShinkiHTML()
'************************************************************************
'*  関数名　　: Sub asShinkiHTML() 
'*  機能概要　: 新規・複写登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/16 Ver 001 版数を001とする  by 大谷
'*  更新履歴　: 2006/08/14 Ver 002 バグ修正  by 山村
'************************************************************************
Dim apstrEnable

	
	'HTML作成
	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if

%>

	<body OnLoad="afInfoSet(<%= aglngHaisoPatternCd%>);
			if (frmMeisai.selHanseihin.value==0){afChangeTenpoTankaKbn(<%=aglngTenpoTankaKbn%>,0);afChangeTenpoTankaKbn(<%=aglngShinTenpoTankaKbn%>,1);};
			csChgSecondListValue(frmMeisai.selChu,frmMeisai.selDai.selectedIndex,'<%=aglngChuCd%>',true,true,valChu,txtChu,cntChu);
			if (frmMeisai.selHanseihin.value==0){csChgSecondListValue(frmMeisai.selHaisoPattern,frmMeisai.selGyosha.selectedIndex,<%= aglngHaisoPatternCd%>,false,false,valHaisoPattern,txtHaisoPattern,cntHaisoPattern)};
				frmMeisai.txtKShokuCd.focus();
				frmMeisai.hidTenpoTankaKbn.value=<%=aglngTenpoTankaKbn%>;frmMeisai.hidShinTenpoTankaKbn.value=<%=aglngShinTenpoTankaKbn%>;">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">			
			<form action="kakunin.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
				<tr align="center">
					<td>
						<input type="button" value="登録" name="txt" style="HEIGHT: 25px; WIDTH: 100px" onclick="frmMeisai.hidPhase.value=9;
								 if (afChkShinki()){afSetData();frmMeisai.hidPhase.value=<%=P_KADD%>;frmMeisai.submit();}"></td>
					<td>
						<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 100px" name="reset1"
						onclick="reset();afInfoSet(<%= aglngHaisoPatternCd%>);
								csChgSecondListValue(frmMeisai.selChu,frmMeisai.selDai.selectedIndex,'<%=aglngChuCd%>',true,true,valChu,txtChu,cntChu);
								if (frmMeisai.selHanseihin.value==0){csChgSecondListValue(frmMeisai.selHaisoPattern,frmMeisai.selGyosha.selectedIndex,<%= aglngHaisoPatternCd%>,false,false,valHaisoPattern,txtHaisoPattern,cntHaisoPattern)};
								frmMeisai.txtKShokuCd.focus();">
						</td></tr>
				</table>
				<table WIDTH="600px"  ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				
				<!--企業食材コード-->
 				<tr height="24px">
					<td width="25%" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">企業食材コード</font>
					</td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="txtKShokuCd" maxlength="13" value="<%=agstrKShokuCd%>" style="HEIGHT: 22px; WIDTH: 100px">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
					</td>
				</tr>				

				<% call asKyotuHTML %>
			
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
				<tr align="center">
					<td>
						<input type="button" value="登録" name="txt" style="HEIGHT: 25px; WIDTH: 100px" onclick="frmMeisai.hidPhase.value=9;
								 if (afChkShinki()){afSetData();frmMeisai.hidPhase.value=<%=P_KADD%>;frmMeisai.submit();}"></td>
					<td>
						<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 100px" name="reset1"
						onclick="reset();afInfoSet(<%= aglngHaisoPatternCd%>);
								csChgSecondListValue(frmMeisai.selChu,frmMeisai.selDai.selectedIndex,'<%=aglngChuCd%>',true,true,valChu,txtChu,cntChu);
								if (frmMeisai.selHanseihin.value==0){csChgSecondListValue(frmMeisai.selHaisoPattern,frmMeisai.selGyosha.selectedIndex,<%= aglngHaisoPatternCd%>,false,false,valHaisoPattern,txtHaisoPattern,cntHaisoPattern)};
								frmMeisai.txtKShokuCd.focus();">
						</td></tr>
				</table>
				
				<!--隠し項目-->
				<input type="hidden" name="hidPhase">
				<% call asHiddenHTML %>
				
			</form></td></tr>
		</table>
	</body>
	</html> 

<%
End sub
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 2006年8月現在、半製品の更新時のみこの関数使用
'*  更新履歴　: 2001/03/16 Ver 001 版数を001とする  by 大谷
'*  更新履歴　: 2006/08/14 Ver 002 バグ修正  by 山村
'************************************************************************
Dim apstrEnable
Dim apstrKigyoNm
Dim apstrWork
	
	'HTML作成
	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if
%>

<body OnLoad="afInfoSet(0);csChgSecondListValue(frmMeisai.selChu,frmMeisai.selDai.selectedIndex,'<%=aglngChuCd%>',true,true,valChu,txtChu,cntChu);">

	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">		
		<form action="kakunin.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
				
			<table align="center" border="0" cellPadding="0" cellSpacing="2" >
			<tr align="center"><td>
<%	select case agintPhase
	case P_GNUPD,P_CNUPD %>	
				<input type="button" value="更新" name="txt" style="HEIGHT: 25px; WIDTH: 100px"
				onclick="if (afChkKakunin()){afSetData();frmMeisai.hidPhase.value=<%=P_CUPD%>;frmMeisai.submit();}"></td>
<%	case else %>
				<input type="button" value="更新" name="txt" style="HEIGHT: 25px; WIDTH: 100px"
				onclick="if (afChkKakunin()){afSetData();frmMeisai.hidPhase.value=<%=P_KUPD%>;frmMeisai.submit();}"></td>
<%	end select %>
				<td>
				<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 100px" name="reset1"
				onclick="reset();afReset(<%=aglngInfoPtn%>,<%=aglngChuCd%>);"></td>
				<td>
<%	select case agintPhase
	case P_UKUPD,P_CKUPD %>	
				<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 100px" name="button2" <%=apstrEnable%>
				onclick="reset();afReset(<%=aglngInfoPtn%>,<%=aglngChuCd%>);afSetData();frmMeisai.hidPhase.value=<%=P_ADEL%>;frmMeisai.submit();"></td>
<%	case P_CNUPD,P_GNUPD %>	
				<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 100px" name="button2" <%=apstrEnable%>
				onclick="reset();afReset(<%=aglngInfoPtn%>,<%=aglngChuCd%>);afSetData();frmMeisai.hidPhase.value=<%=P_KDEL%>;frmMeisai.submit();"></td>
<%	end select %>
<%	if agstrProgId <> "GMF480" then%>					
				<td align="center">
				<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 100px" name="btnCopyAdd"
				 onclick="reset();afReset(<%=aglngInfoPtn%>,<%=aglngChuCd%>);afSetData();frmMeisai.action='meisai.asp';frmMeisai.hidPhase.value=<%=P_FKADD%>;frmMeisai.submit();"></td>
<%					
'追加 2001/06/27 by yamamura---s
		if cint(aglngHanseihin)=0 then %>	
				<td>
				<input type="button" value="業者食材登録" name="txt" style="HEIGHT: 25px; WIDTH: 100px"
				onclick="reset();afReset(<%=aglngInfoPtn%>,<%=aglngChuCd%>);afSetData();frmMeisai.action='meisai.asp';frmMeisai.hidPhase.value=<%=P_SGADD%>;frmMeisai.submit();"></td>
<%		end if	
'--- 2001/06/27 by yamamura---e
	end if	%>						
			</tr></table>

			<table WIDTH="600px"  ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">

			<!--企業食材コード-->
 			<tr height="24px">
				<td width="25%" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">企業食材コード</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = agstrKShokuCd %></td></tr>				

				<% call asKyotuHTML %>

			<table align="center" border="0" cellPadding="0" cellSpacing="2" >
			<tr align="center"><td>
<%	select case agintPhase
	case P_GNUPD,P_CNUPD %>	
				<input type="button" value="更新" name="txt" style="HEIGHT: 25px; WIDTH: 100px"
				onclick="if (afChkKakunin()){afSetData();frmMeisai.hidPhase.value=<%=P_CUPD%>;frmMeisai.submit();}"></td>
<%	case else %>
				<input type="button" value="更新" name="txt" style="HEIGHT: 25px; WIDTH: 100px"
				onclick="if (afChkKakunin()){afSetData();frmMeisai.hidPhase.value=<%=P_KUPD%>;frmMeisai.submit();}"></td>
<%	end select %>
				<td>
				<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 100px" name="reset1"
				onclick="reset();afReset(<%=aglngInfoPtn%>,<%=aglngChuCd%>);"></td>
				<td>
<%	select case agintPhase
	case P_UKUPD,P_CKUPD %>	
				<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 100px" name="button2" <%=apstrEnable%>
				onclick="reset();afReset(<%=aglngInfoPtn%>,<%=aglngChuCd%>);afSetData();frmMeisai.hidPhase.value=<%=P_ADEL%>;frmMeisai.submit();"></td>
<%	case P_CNUPD,P_GNUPD %>	
				<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 100px" name="button2" <%=apstrEnable%>
				onclick="reset();afReset(<%=aglngInfoPtn%>,<%=aglngChuCd%>);afSetData();frmMeisai.hidPhase.value=<%=P_KDEL%>;frmMeisai.submit();"></td>
<%	end select %>
<%	if agstrProgId <> "GMF480" then%>					
				<td align="center">
				<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 100px" name="btnCopyAdd"
				 onclick="reset();afReset(<%=aglngInfoPtn%>,<%=aglngChuCd%>);afSetData();frmMeisai.action='meisai.asp';frmMeisai.hidPhase.value=<%=P_FKADD%>;frmMeisai.submit();"></td>
<%					
'追加 2001/06/27 by yamamura---s
		if cint(aglngHanseihin)=0 then %>	
				<td>
				<input type="button" value="業者食材登録" name="txt" style="HEIGHT: 25px; WIDTH: 100px"
				onclick="reset();afReset(<%=aglngInfoPtn%>,<%=aglngChuCd%>);afSetData();frmMeisai.action='meisai.asp';frmMeisai.hidPhase.value=<%=P_SGADD%>;frmMeisai.submit();"></td>
<%		end if	
'--- 2001/06/27 by yamamura---e
	end if	%>						
			</tr></table>
				
				<!--隠し項目-->
				<input type="hidden" name="hidPhase">
				<input type="hidden" name="txtKShokuCd"		value="<%=agstrKShokuCd%>">
				<input type="hidden" name="hidShokuzaiID"	value="<%=aglngShokuzaiID%>">
				<input type="hidden" name="selHanseihin"	value="<%=aglngHanseihin%>">

<%	call asHiddenHTML %>
				
		</form></td></tr>
	</table>
	
</body>
</html> 
<%

End sub
%>

<%
Sub asKyotuHTML()
'************************************************************************
'*  関数名　　: Sub asKyotuHTML() 
'*  機能概要　: 共通部のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/16 Ver 001 版数を001とする  by 大谷
'*			  : 2010/08/02 Rev 10.8.2 PB/NB区分を追加　by 神田 
'*　        　: 2013/02/07 Rev 13.2.7  項目『自社管理項目』追加 by 渡邉
'*　        　: 2013/06/06 Rev 13.6.6  項目『ロス管理対象区分』追加 by 佐藤
'*            : Rev 14.6.17 項目『商品情報管理区分』メンテナンスを可能とする by 森川
'************************************************************************
%>

	<%'商品情報登録からの情報が存在する場合
	If Request("hidMakerNm") <> "" Then
		agstrKShokuNm	= Request("hidMakerNm") & Request("hidShohinNmCho")
		agstrKShokuNmK	= Request("hidShohinNmKana")
	End If
	%>



	<!--企業食材名称-->
	<tr height="24px">
		<td  width="25%" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">企業食材名称</font>
		</td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtKShokuNm" maxlength="50" value="<%=agstrKShokuNm%>" style="text-align:left; HEIGHT: 20px; WIDTH: 280px" 
				onBlur="if (frmMeisai.selHanseihin.value == '0'){asDataMove1();}">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
		</td>
	</tr>
	<!--企業食材カナ名称-->
	<tr height="24px">
		<td WIDTH="25%" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">企業食材カナ名称</font>
		</td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtKShokuNmK" maxlength="30" value="<%=agstrKShokuNmK%>" style="text-align:left; HEIGHT: 20px; WIDTH: 280px"
				 onBlur="if (frmMeisai.selHanseihin.value == '0'){asDataMove2();}">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
		</td>
	</tr>
	<!--半製品区分-->
	<tr height="24px">
		<td WIDTH="25%" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">半製品区分</font>
		</td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<% if (agintPhase>P_FKADD) then %>
				<% if (clng(aglngHanseihin)=0) then %>
					&nbsp;<LABEL>食材</LABEL>
				<% else %>
					&nbsp;<LABEL>半製品</LABEL>
				<% end if %>
				
			<% else %>
				<select size="1" name="selHanseihin" style="HEIGHT: 22px; WIDTH: 160px"
				 onchange="afInfoSet(<%= aglngHaisoPatternCd%>);if(this.value==0){afChangeTenpoTankaKbn(<%=aglngTenpoTankaKbn%>,0);afChangeTenpoTankaKbn(<%=aglngShinTenpoTankaKbn%>,1);}">
					
					<% select case clng(aglngHanseihin) %>
					<% case 0 %>
							<option value="0" selected>食材</option>
							<option value="1">半製品</option>
					<% case 1 %>
							<option value="0">食材</option>
							<option value="1" selected>半製品</option>
					<% end select %>
				</select>
			<% end if %>
		
		</td>
	</tr>
	<!--大分類-->
	<tr height="24px">
		<td WIDTH="25%" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">大分類</font>
		</td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" name="selDai" style="HEIGHT: 22px; WIDTH: 160px" 
				onchange="csChgSecondListValue(frmMeisai.selChu,frmMeisai.selDai.selectedIndex,
							null,true,true,valChu,txtChu,cntChu);">
				<OPTION VALUE="NOSELECT">選択なし</OPTION>
							
				<% for aglngIdx = 0 to agintDaiCnt -1 %>
						<% if (cint(aglngDaiCd) = cint(agstrDaiData(0,aglngIdx))) then %>
							<option value=<% = agstrDaiData(0,aglngIdx) %> selected><% = agstrDaiData(1,aglngIdx) %></option>
						<% else %>
							<option value=<% = agstrDaiData(0,aglngIdx) %>><% = agstrDaiData(1,aglngIdx) %></option>
						<% end if %>
				<% next %>

			</select>
		</td>
	</tr>
	<!--中分類-->
	<tr height="24px">
		<td WIDTH="25%" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">中分類</font>
		</td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" name="selChu" style="HEIGHT: 22px; WIDTH: 160px">
			</select>
		</td>
	</tr>
	<!--配送部門-->
	<tr height="24px">
		<td WIDTH="25%" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">配送部門</font>
		</td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" name="selHaiso" style="HEIGHT: 22px; WIDTH: 280px" onchange="afInfoSet(<%= aglngHaisoPatternCd%>);">
				<OPTION VALUE="NOSELECT">選択なし</OPTION>
				<%Dim xSelected

					if aglngHaisoKbn= "1" then
						xSelected="Selected"
					else
						xSelected=""
					end if	

					for aglngIdx = 0 to agintHaisoCnt -1 %>
						<% if (clng(aglngHaisoCd) = clng(agstrHaisoData(0,aglngIdx))) then %>
							<option value=<% = agstrHaisoData(0,aglngIdx) %> selected><% = agstrHaisoData(1,aglngIdx) %></option>
						<% else %>
							<option value=<% = agstrHaisoData(0,aglngIdx) %>><% = agstrHaisoData(1,aglngIdx) %></option>
						<% end if %>
				<% next %>
				<option value="99999" <%=xSelected%>>配送部門(店舗設定)</option>
			</select>
		</td>
	</tr>
	<!--調理単位-->
	<tr height="24px">
		<td WIDTH="25%" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">調理単位</font>
		</td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" name="selChoTani" style="HEIGHT: 20px; WIDTH: 160px">
				<OPTION VALUE="0">選択なし</OPTION>
				<% for aglngIdx = 0 to agintTaniCnt -1 %>
						<% if (cint(aglngChotani) = cint(agstrTaniData(0,aglngIdx))) then %>
							<option value=<% = agstrTaniData(0,aglngIdx) %> selected><% = agstrTaniData(1,aglngIdx) %></option>
						<% else %>
							<option value=<% = agstrTaniData(0,aglngIdx) %>><% = agstrTaniData(1,aglngIdx) %></option>
						<% end if %>
				<% next %>
						
			</select>
		</td>
	</tr>
	<!--調理倍率-->
	<tr height="24px">
		<td WIDTH="25%" align="left" bgcolor=<% = MASTER_TABLE_TITLE %>>
			<font color="white">調理倍率</font>
		</td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="text" name="txtChoritu" size="12" style="text-align:right" maxlength="10" value="<% = agdblChoritu %>">
			<img src='../../common/images/necessary.gif' WIDTH='41' HEIGHT='17'>
		</td>
	</tr>
	<!--廃棄率-->
	<tr height="24px">
		<td WIDTH="25%" align="left" bgcolor=<% = MASTER_TABLE_TITLE %>>
			<font color="white">廃棄率</font>
		</td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="text" name="txtHaiki" size="12" style="text-align:right" maxlength="4" value="<% = agdblHaiki %>">
			<img src='../../common/images/necessary.gif' WIDTH='41' HEIGHT='17'>
		</td>
	</tr>
	<!--仕入区分-->
	<tr height="24px">
		<td WIDTH="25%" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">仕入区分</font>
		</td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" name="selShiireKbn" style="HEIGHT: 20px; WIDTH: 160px">
				<% select case clng(aglngShiireKbn) %>
				<% case 0 %>
						<option value="0" selected>仕入</option>
						<option value="1">本部出庫</option>
				<% case 1 %>
						<option value="0">仕入</option>
						<option value="1" selected>本部出庫</option>
				<% end select %>
							
			</select>
		</td>
	</tr>
	<!--経費区分-->
	<tr height="24px">
		<td WIDTH="25%" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">経費区分</font>
		</td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" name="selKeihiKbn" style="HEIGHT: 20px; WIDTH: 160px">
				<% select case clng(aglngKeihiKbn) %>
				<% case 0 %>
						<option value="0" selected>仕入</option>
						<option value="1">消耗品</option>
				<% case 1 %>
						<option value="0">仕入</option>
						<option value="1" selected>消耗品</option>
				<% end select %>
			</select>
		</td>
	</tr> 
    <!--商品情報管理区分-->
	<% If (apintShohinInfoKanriDispFlg = "1") then 
	'--*食の安心情報ｻｰﾋﾞｽを使用する場合 のみ表示する
	%>
		<tr id = "tr_ShohinInfoKanrikbn" height="24px">
			<td  width="25%" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">商品情報管理区分</font>
			</td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="radio" value="1" name="rdoShohinInfoKanriKbn" id="rdoShohinInfoKanriKbn1" <%If (agintShohinInfoKanriKbn = "1") Then Response.Write("checked") End If%>><label for="rdoShohinInfoKanriKbn1">対象外</label>
				<input type="radio" value="0" name="rdoShohinInfoKanriKbn" id="rdoShohinInfoKanriKbn0" <%If (agintShohinInfoKanriKbn = "" or agintShohinInfoKanriKbn = "0") Then Response.Write("checked") End If%>><label for="rdoShohinInfoKanriKbn0">対象</label>
			</td>
		</tr>
	<% End if %>
	<!--棚番-->
	<tr height="24px">
		<td WIDTH="25%" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">棚番</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" name="selTana" style="HEIGHT: 20px; WIDTH: 160px">
				<OPTION VALUE="NOSELECT">選択なし</OPTION>
		<% for aglngIdx = 0 to agintTanaCnt -1 %>
			<% if (cint(aglngTana) = cint(agstrTanaData(0,aglngIdx))) then %>
				<option value=<% = agstrTanaData(0,aglngIdx) %> selected><% = agstrTanaData(1,aglngIdx) %></option>
			<% else %>
				<option value=<% = agstrTanaData(0,aglngIdx) %>><% = agstrTanaData(1,aglngIdx) %></option>
			<% end if %>
		<% next %>
			</select>
		</td> 
	</tr>

<%'---Rev 10.8.2----------s%>
	<!--PB/NB区分-->
	<tr height="24px">
		<td WIDTH="25%" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">PB/NB区分</font>
		</td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" name="selPbNbKbn" style="HEIGHT: 20px; WIDTH: 160px">
				<% select case CStr(agstrPbNbKbn) %>
				<% case "1" %>
						<option value="1" selected>NB商品</option>
						<option value="2">PB商品</option>
				<% case "2" %>
						<option value="1">NB商品</option>
						<option value="2" selected>PB商品</option>
				<% case else %>
						<option value="1" selected>NB商品</option>
						<option value="2">PB商品</option>
				<% end select %>
			</select>
		</td>
	</tr> 
<%'---Rev 10.8.2----------e%>
<%'---Rev 13.2.7----------s%>
	<!--自社管理項目-->
<% If apintTokusyuFlg = 1 or apintTokusyuFlg = 2 then %>
	<tr height="24px">
		<td  width="25%" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">自社管理項目</font>
		</td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtJisyakanri" maxlength="50" value="<%=agstrJisyakanri%>" style="text-align:left; HEIGHT: 20px; WIDTH: 440px">
		</td>
	</tr>
<% End if %>
<%'---Rev 13.2.7----------e%>
<%'---Rev 13.6.6----------s%>
	<!--ロス管理対象区分-->
	<% If (apintTokusyuFlg = 2) then %>
		<tr height="24px">
			<td  width="25%" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">ロス管理対象区分</font>
			</td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="radio" value="1" name="rdoLossKbn" id="rdoLossKbn0" <%If (apintLossKbn = "" or apintLossKbn = "1") Then Response.Write("checked") End If%>><label for="rdoLossKbn0">対象(棚ロス、廃棄ロス)</label>
				<input type="radio" value="2" name="rdoLossKbn" id="rdoLossKbn1" <%If (apintLossKbn = "2") Then Response.Write("checked") End If%>><label for="rdoLossKbn1">対象(廃棄ロスのみ)</label>
				<input type="radio" value="0" name="rdoLossKbn" id="rdoLossKbn2" <%If (apintLossKbn = "0") Then Response.Write("checked") End If%>><label for="rdoLossKbn2">対象外</label>
			</td>
		</tr>
	<% End if %>
<%'---Rev 13.6.6----------e%>

	</table>

	<!--本部情報-->
	<font id="selHonbu"></font>
	
	<!--業者情報 / 半製品情報-->
	<font id="selInfo"></font>
			
	<p>

<%
End sub
%>
<%
Sub asKoushinHTML()
'************************************************************************
'*  関数名　　: Sub asKoushinHTML() 
'*  機能概要　: データ更新時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/16 Ver 001 版数を001とする  by 大谷
'*          　: 2005/02/22 Rev 5.2.16 配送区分等の追加　by Motono 
'*　        　: 2013/02/07 Rev 13.2.7  項目『自社管理項目』追加 by 渡邉
'*　        　: 2013/06/06 Rev 13.6.6  項目『ロス管理対象区分』追加 by 佐藤
'************************************************************************

on error resume next
Dim rsHanseihinKaishibi '新半製品開始日
Dim rsHaisoBumonCd		'配送部門CD
Dim rsHaisoKbn			'配送区分
Dim rsLosKanriKbn		'ロス管理対象区分
Dim rsChoriBairitsu		'調理倍率
Dim rsHaikiRitsu		'廃棄率
Dim xCmd
Dim xErrorCd
Dim xSysDate
Dim xRecipeFlg



	'データベース接続
	call cfConnectDatabase
	
	if (agstrGShokuCd<>"") then
		if agstrGShokuCd <> "" then
	
			xStr = "select 業者CD from M_業者企業食材 " _
			     & "where 業者CD = " & agselGyoshaCd & " and 業者食材CD  = '" & agstrGShokuCd & "' " & _
			       "and 企業CD = " & aglngKigyoCd & " and 食材ID <> " & aglngShokuzaiID
			
			objRS.Open xStr,objConn
			if not(objRS.EOF) then
				%>
				<BODY>
					<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%><TR align=center><TD NOWRAP align=center>
					<CENTER><FONT color=red ><STRONG>
						業者食材マスタの<br>
						業者コード「<% = agselGyoshaCd %>」・業者食材コード「<% = agstrGShokuCd  %>」・企業コード「<% = aglngKigyoCd  %>」は、<br>
						登録済みです</strong></font>
					<P>
					<form action="meisai.asp" method="post" target="fraMeisai" name=form2>
					
						<INPUT type="hidden" name="hidPhase" value="<%=P_CKUPD%>">
					<%if cint(request("hidXphase")) <> "" then%>
						<input type="hidden" name="hidXphase" value="<%=request("hidXphase")%>">
					<%end if%>
						<%
							call asTourokuZumiHTML
							call asHiddenHTML
						%>
						
						
					</FORM></CENTER></TD></TR>
					</TABLE>
				</BODY>
				</HTML>
				<%
				'データベース接続解除
				call cfCloseDatabase
				exit sub
			end if
			objRS.close	

		end if
	
		agstrSql = "select 業者CD from M_業者企業食材 " _
		         & "where 食材ID = " & aglngShokuzaiID
	
		objRS.Open agstrSql,objConn,3,3
		
		if (objRS.EOF) then
			'データがすでに削除されている時の処理
			%>
			<body>
				<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
				<tr align="center">
					<td NOWRAP align="center">
					<center><font color="red" ><strong>
					業者食材マスタの<br>
					業者コード「<% = agselGyoshaCd %>」・業者食材コード「<% = agstrGShokuCd  %>」・企業コード「<% = aglngKigyoCd  %>」は、<br>
					他のユーザーによりデータが削除されています
					</strong></font></center></td></tr>
				</table>
			</body>
			</html>
			<%
		
			'データベース接続解除
			call cfCloseDatabase
			exit sub
		
		end if
		
		objRS.close
		
	end if
	
	if cint(agintSyokutiKbn) = 0 then
		if cint(agintSoubahinKbn) = 2 then
			if asSoubahinShiyou() = false then
						%>
						<BODY>
							<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%><TR align=center><TD NOWRAP align=center>
							<CENTER><FONT color=red ><STRONG><% = agstrGSM%></strong></font>
							</CENTER></td></tr>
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
	
	
	if agintPhase <> P_GUPD then
	
		rsHanseihinKaishibi = ""
		xRecipeFlg = False
		
'		agstrSql = "select 企業CD from M_企業食材 where 企業CD = " & aglngKigyoCd & " and 企業食材CD = '" & agstrKShokuCd & "'"
'		agstrSql = "select 企業CD,新半製品開始日 from M_企業食材 where 企業CD = " & aglngKigyoCd & " and 企業食材CD = '" & agstrKShokuCd & "'"

		agstrSql = "select 企業CD, 新半製品開始日, CASE WHEN 配送区分 = 1 THEN 99999 ELSE 配送部門CD END 配送部門CD, "
		agstrSql = agstrSql & "配送区分, ロス管理対象区分, 調理倍率, 廃棄率 "
		agstrSql = agstrSql & "from M_企業食材 where 企業CD = " & aglngKigyoCd & " and 企業食材CD = '" & agstrKShokuCd & "'"
		objRS.Open agstrSql,objConn,3,3
	
		if objRS.EOF then
			'データがすでに削除されている時の処理
			%>
			<body>
				<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
				<tr align="center">
					<td NOWRAP align="center">
					<center><font color="red" ><strong>
					企業食材マスタの<br>
					企業コード「<% = aglngKigyoCd %>」・企業食材コード「<% = agstrKShokuCd  %>」は、<br>
					他のユーザーによりデータが削除されています
					</strong></font></center></td></tr>
				</table>
			</body>
			</html>
			<%
			'データベース接続解除
			call cfCloseDatabase
			exit sub
		else
			rsHanseihinKaishibi = objRS("新半製品開始日")
			rsHaisoBumonCd = objRS("配送部門CD")
			rsHaisoKbn = objRS("配送区分")
			rsLosKanriKbn = objRS("ロス管理対象区分")
			rsChoriBairitsu = objRS("調理倍率")
			rsHaikiRitsu = objRS("廃棄率")
		end if

	end if 
	
	'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	objConn.BeginTrans			

	'食材
	if aglngHanseihin = 0 then
		
		agstrSql = " UPDATE M_業者企業食材 SET"
		agstrSql = agstrSql & " 業者CD =" & agselGyoshaCd & ",業者食材CD ='" & agstrGShokuCd & "',企業CD =" & aglngKigyoCd
		agstrSql = agstrSql & ",企業食材CD ='" & agstrKShokuCd & "',業者食材名称 ='" & agstrGShokuNm & "'"
		agstrSql = agstrSql & ",業者食材ｶﾅ名称 ='" & agstrGShokuNmK & "' ,企業食材名称 ='" & agstrKShokuNm & "'"
		agstrSql = agstrSql & ",企業食材ｶﾅ名称 = '" & agstrKShokuNmK & "',規格 ='" & agstrKikaku & "',規格ｶﾅ名称 ='" & agstrKikakuK & "'"
		agstrSql = agstrSql & ",取扱開始日 ='" & right("0000" & agstrToriFrom,10) & "',取扱終了日 ='" & right("0000" & agstrToriTo,10) & "'"
		agstrSql = agstrSql & ",新単価開始日 ='" & right("0000" & agstrSTan,10) & "'"
		agstrSql = agstrSql & ",本部旧売価 =" & agdblHTanka & ",本部新売価 =" & agdblHSTanka
		agstrSql = agstrSql & ",店舗旧売価 =" & agdblTTanka & ",店舗新売価 =" & agdblTSTanka
		agstrSql = agstrSql & ",単価単位 =" & aglngTanTani & ",発注入数 =" & agdblHacchuIrisu & ",発注単位 =" & aglngHaTani
		agstrSql = agstrSql & ",消費税区分 =" & aglngShohiKbn & ",発注区分 =" & aglngHacchuKbn & ",物流区分 =" & aglngButuKbn
		agstrSql = agstrSql & ",諸口区分 = " & agintSyokutiKbn 
		agstrSql = agstrSql & ", 店舗旧単価適用区分 = " & aglngTenpoTankaKbn
		agstrSql = agstrSql & ", 店舗新単価適用区分 = " & aglngShinTenpoTankaKbn

		'01/12/12 miyagi
		if agintSyokutiKbn = 1 then
			agstrSql = agstrSql & ",相場品区分 = 2"
		else
			agstrSql = agstrSql & ",相場品区分 = " & agintSoubahinKbn
		end if
		
		'業者食材更新可能時は業者食材マスタの企業情報を業者情報にコピー
		if cint(request("hidXphase")) = P_UGUPD then
			agstrSql = agstrSql & ",業者新単価開始日 ='" & right("0000" & agstrSTan,10) & "'"
			agstrSql = agstrSql & ",業者本部旧売価 =" & agdblHTanka & ",業者本部新売価 =" & agdblHSTanka
			agstrSql = agstrSql & ",業者店舗旧売価 =" & agdblTTanka & ",業者店舗新売価 =" & agdblTSTanka
			agstrSql = agstrSql & ",業者単価単位 =" & aglngTanTani & ",業者発注入数 =" & agdblHacchuIrisu & ",業者発注単位 =" & aglngHaTani
			agstrSql = agstrSql & ",業者消費税区分 =" & aglngShohiKbn & ",業者発注区分 =" & aglngHacchuKbn & ",業者物流区分 =" & aglngButuKbn 
			agstrSql = agstrSql & ", 業者店舗旧単価適用区分 = " & aglngTenpoTankaKbn
			agstrSql = agstrSql & ", 業者店舗新単価適用区分 = " & aglngShinTenpoTankaKbn
			if agintSyokutiKbn = 1 then
				agstrSql = agstrSql & ",業者相場品区分 = 2"
			else
				agstrSql = agstrSql & ",業者相場品区分 = " & agintSoubahinKbn
			end if
		end if
		
		agstrSql = agstrSql & ",大分類CD = " & aglngDaiCd & ",中分類CD = " & aglngChuCd
		agstrSql = agstrSql & ",企業反映ﾕｰｻﾞID ='" & Session("LogonID") & "',企業反映日付 ='" & cfSetdatetime() & "'"
		agstrSql = agstrSql & " WHERE 食材ID = " & aglngShokuzaiID
		
		
		objConn.EXECUTE agstrSql,agintRecCont

		'HTML作成
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
			call csInsLog(1,agstrSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			'エラーログをテキストでも出力
			call csOutputLogTxt(err.number & err.Description, "asKoushinHTML(meisai.asp)【SQL】" & agstrSql , "Error","gmf470")
			call asDisplayMsg(99,0)
			call cfCloseDatabase	'データベース接続解除
			exit sub
		else
			call csInsLog(1,agstrSql,agintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
	end if

	if agintPhase <> P_GUPD then

		xSysDate = cfSetdatetime()
		'データ更新
		agstrSql = "UPDATE M_企業食材 SET " _
				 & "企業食材名称   = '" & agstrKShokuNm & "', " _
				 & "企業食材ｶﾅ名称 = '" & agstrKShokuNmK & "', " _
				 & "半製品区分     = " & aglngHanseihin & ", " _
				 & "大分類CD	   = " & aglngDaiCd & ",  " _
				 & "中分類CD       = " & aglngChuCd & ", " _
				 & "配送部門CD = CASE WHEN " & aglngHaisoKbn & "=1 Then 0 Else " & aglngHaisoCd & " END, " _
				 & "調理単位CD     = " & aglngChotani & ",  " _
				 & "調理倍率       = " & agdblChoritu & ", " _
				 & "廃棄率         = " & agdblHaiki & ",  " _
				 & "仕入区分       = " & aglngShiireKbn & ",  " _
				 & "経費区分       = " & aglngKeihiKbn & ", " _
				 & "棚番CD         = " & aglngTana & ",  " _
				 & "商品区分       = '" & agstrPbNbKbn & "',  " _
				 & "本部在庫単位   = " & aglngZaiko & ",  " _
				 & "本部発注単位   = " & aglngHacchu & ", " _
				 & "本部入数       = " & agdblIrisu & ",  " _
				 & "振替単価       = " & agdbcHurikae & ", " _
				 & "半製品原価     = " & agdblGenka & ", " _
				 & "配送区分 = " & aglngHaisoKbn & ", " _
				 & "新振替単価開始日 = '" & agstrNewHurikaeDt & "', " _
				 & "振替単価適用区分 = " & aglngHurikaeKbn & ", " _
				 & "新振替単価適用区分 = " & aglngNewHurikaeKbn & ", " _
				 & "新振替単価 = " & aglngNewHurikae & ", " 	
		'---Rev 13.2.7--------s
		'if apintTokusyuFlg = 1 then
		if (apintTokusyuFlg = 1 or apintTokusyuFlg = 2) then
			agstrSql = agstrSql _
					 & "自社管理項目   = '" & agstrJisyakanri & "', " 
		end if
		'---Rev 13.2.7--------e
	
		'---Rev 13.6.6--------s
		if (apintTokusyuFlg = 2) then
			agstrSql = agstrSql _
					 & "ロス管理対象区分   =" & apintLossKbn & ", " 
		end if
	
		agstrSql = agstrSql _	 
				 & "新半製品開始日 = '" & agstrHanseihinFrom & "', " _
				 & "新半製品原価   = " & agdblHanseihinGenka & ", "
	
		'---Rev 13.6.6--------e	
	
		agstrSql = agstrSql _	 
				 & "ﾕｰｻﾞID         = '" & Session("LogonID") & "', " _
				 & "更新日付       = '" & xSysDate & "' " _
				 & "where 企業CD = " & aglngKigyoCd & " and 企業食材CD = '" & agstrKShokuCd & "'"
			
		objConn.EXECUTE agstrSql,agintRecCont

		'HTML作成
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
			call csInsLog(1,agstrSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			'エラーログをテキストでも出力
			call csOutputLogTxt(err.number & err.Description, "asKoushinHTML(meisai.asp)【SQL】" & agstrSql , "Error","gmf470")
			call asDisplayMsg(99,0)
			call cfCloseDatabase	'データベース接続解除
			exit sub
		else
			call csInsLog(1,agstrSql,agintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if

			
		'2013/06/06 add ---
		'半製品区分が「半製品」で「新半製品開始日」が変更されたときｽﾄｱﾄﾞ実行
        If (aglngHanseihin = 1 And (agstrHanseihinFrom <> rsHanseihinKaishibi)) Then
            xRecipeFlg = True
        End If

        '配送部門CDが変更された場合
        If (Clng(aglngHaisoCd) <> Clng(rsHaisoBumonCd)) Then
            xRecipeFlg = True
        End If

        '配送区分が変更された場合
        If (Cint(aglngHaisoKbn) <> Cint(rsHaisoKbn)) Then
            xRecipeFlg = True
        End If

		if (apintTokusyuFlg = 2) then
			'ロス管理対象区分が変更された場合
			If (Cint(apintLossKbn) <> Cint(rsLosKanriKbn)) Then
			    xRecipeFlg = True
			End If
        End If

        '調理倍率が変更された場合
        If (CCur(agdblChoritu) <> CCur(rsChoriBairitsu)) Then
            xRecipeFlg = True
        End If

        '廃棄率が変更された場合
        If (CCur(agdblHaiki) <> CCur(rsHaikiRitsu)) Then
            xRecipeFlg = True
        End If
			
		
		if (xRecipeFlg) then
		
			'ストアドプロシージャ「PM_レシピ関連食材設定変更」を呼び出し
			'=========================================================
				
			'オブジェクト生成
			Set xCmd = Server.CreateObject ("ADODB.Command")

			With xCmd
			    'ｺﾈｸﾄ
			    Set .ActiveConnection = objConn
			    'TimeOut時間の設定
			    .CommandTimeout = SQL_TIMEOUT
			    'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
			    .CommandType = 4
			    'ｽﾄｱﾄﾞ名設定
			    .CommandText = "PM_レシピ関連食材設定変更"

                'ﾊﾟﾗﾒｰﾀ設定
                .Parameters.Append .CreateParameter("R_value", 3, 4)                                    '実行結果
                .Parameters.Append .CreateParameter("strSessionID", 200, 1, 20, agstrSessionId)         'セッションID
                .Parameters.Append .CreateParameter("numKigyoCd", 3, 1, , aglngKigyoCd)					'企業CD
                .Parameters.Append .CreateParameter("numTenpoCd", 3, 1, , 0)                            '店舗CD(固定0)
                .Parameters.Append .CreateParameter("strKigyoFoodCd", 200, 1, 13, agstrKShokuCd)		'半製品企業食材CD
                .Parameters.Append .CreateParameter("numHanseihinKubun", 3, 1, , aglngHanseihin)        '半製品区分(0:食材 1:半製品)
                .Parameters.Append .CreateParameter("strMstChgDateTime", 200, 1, 19, xSysDate)			'マスタ変更日時(yyyy/mm/dd hh:nn:ss)
                .Parameters.Append .CreateParameter("numChgKubun", 3, 1, , 0)                           '変更区分(固定0)
                

                    '実行
                    .Execute

                    'ｴﾗｰｺｰﾄﾞｾｯﾄ
                    If .Parameters("R_Value").Value = "" Then
                        xErrorCd = 99
                    Else
                        xErrorCd = .Parameters("R_Value").Value
                    End If

                    If xErrorCd <> 0 Then
                        'ロールバック
                        objConn.RollbackTrans
                        'ｵﾌﾞｼﾞｪｸﾄ解放
                        Set xCmd = Nothing
                        Call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp)" & Err.Description, "Error", "gmf470")
                        Call asDisplayMsg(99, 0)
                        Call cfCloseDatabase    'データベース接続解除
                        Exit Sub
                    Else
                        'ｵﾌﾞｼﾞｪｸﾄ解放
                        Set xCmd = Nothing
                    End If

			End With
			'=========================================================
		end if
		'2013/06/06 add ---
		
	else
		Dim aplngTempTenpo
		Dim aplngTempTiku
		
		aplngTempTiku=Split(Request("selTikuList"),",")
		aplngTempTenpo=Split(Request("selTenpoList"),",")
		
		call asPersonalSet("地区",aplngTempTiku,aglngShokuzaiID)
		call asPersonalSet("店舗",aplngTempTenpo,aglngShokuzaiID)
	end if 
	
	agstrSql = " UPDATE M_業者企業食材 SET" & _
			   " 企業更新ﾌﾗｸﾞ = 1 " & _
			   ",企業反映ﾕｰｻﾞID = '" & Session("LogonID") & "'" & _
			   ",企業反映日付 = '" & cfSetdatetime() & "'" & _
		       " FROM M_業者企業食材 INNER JOIN M_企業食材 ON " & _
		       " M_業者企業食材.食材ID = M_企業食材.新食材ID OR " & _
		       " M_業者企業食材.食材ID = M_企業食材.旧食材ID " & _
		       " INNER JOIN VM_企業仕入先 ON " & _
		       " M_業者企業食材.企業CD = VM_企業仕入先.企業CD AND " & _
		       " M_業者企業食材.業者CD = VM_企業仕入先.仕入先CD " & _
		       " WHERE (M_企業食材.大分類CD <> M_業者企業食材.大分類CD " & _
		       " OR M_企業食材.中分類CD <> M_業者企業食材.中分類CD " & _
		       " OR M_企業食材.企業食材名称 <> M_業者企業食材.企業食材名称 " & _
		       " OR M_企業食材.企業食材ｶﾅ名称 <> M_業者企業食材.企業食材ｶﾅ名称) " & _
		       " AND M_企業食材.企業CD = " & aglngKigyoCd & _
		       " AND M_企業食材.企業食材CD = '" & agstrKShokuCd & "'" & _
		       " AND VM_企業仕入先.業者委任ﾌﾗｸﾞ = 1"

	objConn.EXECUTE agstrSql,agintRecCont
	
		       
	'HTML作成
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
		call csInsLog(1,agstrSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		'エラーログをテキストでも出力
		call csOutputLogTxt(err.number & err.Description, "asKoushinHTML(meisai.asp)【SQL】" & agstrSql , "Error","gmf470")
		call asDisplayMsg(99,0)
		call cfCloseDatabase	'データベース接続解除
		exit sub
	else
		call csInsLog(1,agstrSql,agintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
		

	objConn.CommitTrans		'ｺﾐｯﾄ
	call asDisplayMsg(6,0)
		
	
	'データベース接続解除
	call cfCloseDatabase
	
End sub
%>
<%
Sub asTourokuHTML()
'************************************************************************
'*  関数名　　: Sub asTourokuHTML() 
'*  機能概要　: データ登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/16 Ver 001 版数を001とする  by 大谷
'*          　: 2005/02/22 Rev 5.2.16 配送区分等の追加　by Motono 
'*            : 2005/08/05 Rev5.8.4 配送パターン追加対応 by 安倍
'*			  : 2010/08/02 Rev 10.8.2 PB/NB区分を追加・商品情報登録からの登録を追加　by 神田
'*　　　　　　: 2010/11/11 Rev 10.11.11 対象仕入先が食の安心加入の場合、商品情報管理区分を0:対象にｾｯﾄ　by 神田
'*　        　: 2013/02/07 Rev 13.2.7  項目『自社管理項目』追加 by 渡邉
'*            : Rev 14.6.17 項目『商品情報管理区分』メンテナンスを可能とする by 森川
'************************************************************************
Dim apstrIniDate
Dim apstrNow
Dim aplngID
	
	apstrIniDate = "9999/99/99"
	aplngID		 = 0
	on error resume next

	'データベース接続
	call cfConnectDatabase
	
	if (agstrGShokuCd<>"") then
		
		agstrSql = "select 業者CD from M_業者企業食材 " _
		         & "where 業者CD = " & agselGyoshaCd & " and 業者食材CD  = '" & agstrGShokuCd & "' and 企業CD = " & aglngKigyoCd
	
		objRS.Open agstrSql,objConn
		
		if not (objRS.EOF) then
			%>
			<body>
				<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
				<tr align="center">
					<td NOWRAP align="center">
					<center><font color="red" ><strong>
					業者食材マスタの<br>業者コード「<% = agselGyoshaCd %>」・業者食材コード「<% = agstrGShokuCd  %>」・企業コード「<% = aglngKigyoCd  %>」は、
					<br>登録済みです</strong></font>
					<form action="meisai.asp" method="post" target="fraMeisai" name=form2>
						<INPUT type="hidden" name="hidPhase" value="<%=P_CKADD%>">
			<%
			call asTourokuZumiHTML
			'データベース接続解除
			call cfCloseDatabase
			exit sub
		end if
		
		objRS.close

	end if

	
	if cint(agintSyokutiKbn) = 1 then
		if asChkSyokuchi() = false then
				%>
					<BODY>
						<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%><TR align=center><TD NOWRAP align=center>
						<CENTER><FONT color=red ><STRONG>業者食材名称「<% = agstrGSM  %>」が既に諸口として登録済みです</strong></font>
						</CENTER>
						<form action="meisai.asp" method="post" target="fraMeisai" name=form2>
							<INPUT type="hidden" name="hidPhase" value="<%=P_CKADD%>">
					<%
				call asTourokuZumiHTML
			'データベース接続解除
			call cfCloseDatabase
			exit sub
		end if
	else
		if cint(agintSoubahinKbn) = 2 then
			if asSoubahinShiyou() = false then
						%>
						<BODY>
							<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%><TR align=center><TD NOWRAP align=center>
							<CENTER><FONT color=red ><STRONG><% = agstrGSM  %></strong></font>
							</CENTER>
							<form action="meisai.asp" method="post" target="fraMeisai" name=form2>
								<INPUT type="hidden" name="hidPhase" value="<%=P_CKADD%>">
						<%
					call asTourokuZumiHTML
				'データベース接続解除
				call cfCloseDatabase
				exit sub
			end if
		end if
	end if
	
	
	if agintPhase <> P_GADD then
		'データ重複チェック
		agstrSql = "select 企業CD from M_企業食材 where 企業CD = " & aglngKigyoCd & " and 企業食材CD = '" & agstrKShokuCd & "'"
		objRS.Open agstrSql,objConn
	
		if not (objRS.EOF) then
			%>
			<body>
				<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
				<tr align="center">
					<td NOWRAP align="center">
					<center><font color="red" ><strong>
					企業食材マスタの<br>
					企業コード「<% = aglngKigyoCd %>」・企業食材コード「<% = agstrKShokuCd  %>」は登録済みです</strong></font>
					<form action="meisai.asp" method="post" target="fraMeisai" name=form2>

						<INPUT type="hidden" name="hidPhase" value="<%=P_CKADD%>">
			<%
			call asTourokuZumiHTML
			'データベース接続解除
			call cfCloseDatabase
			exit sub
		end if
	
		objRS.Close
	end if
	
	apstrNow	 = cfSetdatetime()

	'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	objConn.BeginTrans			
	
	'▼▼半製品区分が食材の場合(業者と関連付ける場合)▼▼
	if (aglngHanseihin = 0) then
		'データ登録
		'①業者企業食材マスタ
		agstrSql = " INSERT INTO M_業者企業食材 (業者CD, 業者食材CD, 企業CD, " 
		agstrSql = agstrSql & " 企業食材CD, 業者食材名称, 業者食材ｶﾅ名称, " 
		agstrSql = agstrSql & " 企業食材名称, 企業食材ｶﾅ名称, 規格, " 
		agstrSql = agstrSql & " 規格ｶﾅ名称, 取扱開始日, 取扱終了日,"
		agstrSql = agstrSql & " 業者新単価開始日, 業者本部旧売価, 業者本部新売価, " 
		agstrSql = agstrSql & " 業者店舗旧売価, 業者店舗新売価, 業者前回新単価開始日, "
		agstrSql = agstrSql & " 新単価開始日, 本部旧売価, 本部新売価, "
		agstrSql = agstrSql & " 店舗旧売価, 店舗新売価, 前回新単価開始日, "
		agstrSql = agstrSql & " 単価単位, 発注入数, 発注単位, 消費税区分, 発注区分, "
		agstrSql = agstrSql & " 物流区分,諸口区分,"
		agstrSql = agstrSql & " 業者単価単位,業者発注入数,業者発注単位,業者消費税区分,業者発注区分, "
		agstrSql = agstrSql & " 業者物流区分,業者新二次店開始日," 
		agstrSql = agstrSql & " 業者店舗旧単価適用区分, 業者店舗新単価適用区分, "
		agstrSql = agstrSql & " 店舗旧単価適用区分, 店舗新単価適用区分, "
		agstrSql = agstrSql & " 相場品区分,業者相場品区分,"
		'add sta Rev 10.11.11
		agstrSql = agstrSql & " 商品情報管理区分,"
		'add end Rev 10.11.11
		'add sta Rev 11.1.17
		agstrSql = agstrSql & " 業者取扱開始日,"
		agstrSql = agstrSql & " 業者取扱終了日,"
		'add end Rev 11.1.17
		agstrSql = agstrSql & " 大分類CD,中分類CD,"
		agstrSql = agstrSql & " 新二次店開始日, 企業反映ﾕｰｻﾞID, "
		agstrSql = agstrSql & " 企業反映日付,企業更新ﾌﾗｸﾞ,SESSIONID,新規作成日時) "
		agstrSql = agstrSql & " SELECT "
		agstrSql = agstrSql & agselGyoshaCd & ",'" & agstrGShokuCd & "'," & aglngKigyoCd 
		agstrSql = agstrSql & ",'" & agstrKShokuCd & "','" & agstrGShokuNm & "','" & agstrGShokuNmK & "'"
		agstrSql = agstrSql & ",'" & agstrKShokuNm & "','" & agstrKShokuNmK & "','" & agstrKikaku & "'"
		agstrSql = agstrSql & ",'" & agstrKikakuK & "','" & right("0000" & agstrToriFrom,10) & "','" & right("0000" & agstrToriTo,10) & "'"
		agstrSql = agstrSql & ",'" & right("0000" & agstrSTan,10) & "'," & agdblHTanka & "," & agdblHSTanka
		agstrSql = agstrSql & "," & agdblTTanka & "," & agdblTSTanka & ",'" & apstrIniDate & "'"
		agstrSql = agstrSql & ",'" & right("0000" & agstrSTan,10) & "'," & agdblHTanka & "," & agdblHSTanka
		agstrSql = agstrSql & "," & agdblTTanka & "," & agdblTSTanka & ",'" & apstrIniDate & "'"
		agstrSql = agstrSql & "," & aglngTanTani & "," & agdblHacchuIrisu & "," & aglngHaTani & "," & aglngShohiKbn & "," & aglngHacchuKbn
		agstrSql = agstrSql & "," & aglngButuKbn & "," & agintSyokutiKbn
		agstrSql = agstrSql & "," & aglngTanTani & "," & agdblHacchuIrisu & "," & aglngHaTani & "," & aglngShohiKbn & "," & aglngHacchuKbn
		agstrSql = agstrSql & "," & aglngButuKbn & ",'" & apstrIniDate & "'"
		agstrSql = agstrSql & "," & aglngTenpoTankaKbn & "," & aglngShinTenpoTankaKbn
		agstrSql = agstrSql & "," & aglngTenpoTankaKbn & "," & aglngShinTenpoTankaKbn
		       
		'01/12/12 miyagi
		if agintSyokutiKbn = 1 then
			agstrSql = agstrSql & ",2,2"
		else
			agstrSql = agstrSql & "," & agintSoubahinKbn & "," & agintSoubahinKbn 
		end if
		'add sta Rev 10.11.11
		'agstrSql = agstrSql & ",CASE WHEN FDB使用区分 = 1 THEN 0 ELSE 1 END AS 商品情報管理区分"
		'add end Rev 10.11.11
		'**Rev 14.6.17 変更
		if apintShohinInfoKanriDispFlg = "1" Then		
		    agstrSql = agstrSql & "," & agintShohinInfoKanriKbn & " AS 商品情報管理区分"
		else
		    agstrSql = agstrSql & ",0 AS 商品情報管理区分"
		end if
		agstrSql = agstrSql & ",'" & right("0000" & agstrToriFrom,10) & "','" & right("0000" & agstrToriTo,10) & "'"
		agstrSql = agstrSql & "," & aglngDaiCd & "," & aglngChuCd & ",'" & apstrIniDate & "','" & Session("LogonID") & "'"
		agstrSql = agstrSql & ",'" & cfSetdatetime() & "',CASE WHEN 発注区分=3 OR 発注区分=4 THEN 0 ELSE 1 END "
		agstrSql = agstrSql & ",'" & agstrSessionId & "','" & apstrNow & "' "
		agstrSql = agstrSql & " FROM M_仕入先 WHERE 仕入先CD = " & agselGyoshaCd
			
		'SQL実行
		objConn.EXECUTE agstrSql,agintRecCont
			
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
			CALL csInsLog(1,agstrSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			'エラーログをテキストでも出力
			call csOutputLogTxt(err.number & err.Description, "asTourokuHTML(meisai.asp)【SQL】" & agstrSql , "Error","gmf470")
			call asDisplayMsg(99,0)
			call cfCloseDatabase	'データベース接続解除
			exit sub
		else
			CALL csInsLog(1,agstrSql,agintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if


		'②業者企業食材マスタから食材ID取得
		agstrSql = "select 食材ID from M_業者企業食材 " _
				 & "where SESSIONID = '" & agstrSessionId & "' and 新規作成日時 = '" & apstrNow & "'"
				 
		select case cfGetSearchData(agstrSql,aplngID,false)
		case SQL_NG
		'エラー
			objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
			call csOutputLogTxt(err.number & err.Description, "asTourokuHTML(meisai.asp)【SQL】" & agstrSql , "Error","gmf470")
			call asDisplayMsg(99,0)
			call cfCloseDatabase	'データベース接続解除
			exit sub
		case SQL_DATA_NONE
		'検索データ無し
			objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
			call csOutputLogTxt(err.number, "asTourokuHTML(meisai.asp):DATA_NONE【SQL】" & agstrSql, "Error","gmf470")
			call asDisplayMsg(99,0)
			call cfCloseDatabase	'データベース接続解除
			exit sub
		end select
	
'---Rev 10.8.2---------s
		'▽▽商品情報登録からの遷移時処理▽▽
		If Request("hidMakerCD") <> "" Then
			
			'ﾃﾞｰﾀ存在ﾁｪｯｸSQL文
			agstrSql = ""
			agstrSql = agstrSql & " SELECT * FROM M_FDB商品関連_企業"
			agstrSql = agstrSql & " WHERE	業者CD = " & agselGyoshaCd
			agstrSql = agstrSql & " AND		企業CD = " & SESSION("Wk_ComCd")
			agstrSql = agstrSql & " AND		業者食材CD = '" & agstrGShokuCd & "'"
			objRS.Open agstrSql,objConn
			
			If err<>0 Then
			'ﾒｯｾｰｼﾞ表示
				objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
				Call csInsLog(1,agstrSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				'エラーログをテキストでも出力
			    call csOutputLogTxt(err.number & err.Description, "asTourokuHTML(meisai.asp)【SQL】" & agstrSql , "Error","gmf470")
				Call asDisplayMsg(99,0)
				Call cfCloseDatabase	'データベース接続解除
				Exit Sub
			End If 
			
			'ﾃﾞｰﾀ存在ﾁｪｯｸ
			If Not (objRS.EOF) Then
				'ﾃﾞｰﾀ有		
				agstrSql = ""
				agstrSql = agstrSql & " DELETE FROM M_FDB商品関連_企業"
				agstrSql = agstrSql & " WHERE	業者CD = " & agselGyoshaCd
				agstrSql = agstrSql & " AND		企業CD = " & SESSION("Wk_ComCd")
				agstrSql = agstrSql & " AND		業者食材CD = '" & agstrGShokuCd & "'"
				objConn.EXECUTE agstrSql,agintRecCont	'SQL実行
					
				If err<>0 Then
				'ﾒｯｾｰｼﾞ表示
					objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
					Call csInsLog(1,agstrSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					'エラーログをテキストでも出力
			        call csOutputLogTxt(err.number & err.Description, "asTourokuHTML(meisai.asp)【SQL】" & agstrSql , "Error","gmf470")
					Call asDisplayMsg(99,0)
					Call cfCloseDatabase	'データベース接続解除
					Exit Sub
				Else
					Call csInsLog(1,agstrSql,agintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				End If		
			End If
			
			objRS.Close
			
			'INSERT
			agstrSql = ""
			agstrSql = agstrSql & " INSERT INTO M_FDB商品関連_企業"
			agstrSql = agstrSql & " (業者CD "
			agstrSql = agstrSql & ", 企業CD "
			agstrSql = agstrSql & ", 業者食材CD "
			agstrSql = agstrSql & ", メーカーコード "
			agstrSql = agstrSql & ", メーカープライベートコード "
			agstrSql = agstrSql & ", 共通商品コード "
			agstrSql = agstrSql & ", ITFコード "
			agstrSql = agstrSql & ", FDBFLG "
			agstrSql = agstrSql & ", TBLFLG "
			agstrSql = agstrSql & ", ﾕｰｻﾞID "
			agstrSql = agstrSql & ", 更新日付"
			agstrSql = agstrSql & " ) VALUES "
			agstrSql = agstrSql	& "("	& agselGyoshaCd
			agstrSql = agstrSql & ","	& SESSION("Wk_ComCd")
			agstrSql = agstrSql & ",'"	& agstrGShokuCd & "'"
			agstrSql = agstrSql & ",'"	& Request("hidMakerCD") & "'"
			agstrSql = agstrSql & ",'"	& Request("hidMakerPCd") & "'"
			agstrSql = agstrSql & ",'"	& Request("hidKyotuShohinCD") & "'"
			agstrSql = agstrSql & ",''"
			agstrSql = agstrSql & ","	& Request("hidFDBFLG")
			agstrSql = agstrSql & ","   & Request("hidTBLFLG")
			agstrSql = agstrSql & ",'"	& SESSION("LogonID") & "'"
			agstrSql = agstrSql & ",'"	& cfSetdatetime() & "')"
			
			objConn.EXECUTE agstrSql,agintRecCont	'SQL実行
					
			If err<>0 Then
			'ﾒｯｾｰｼﾞ表示
				objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
				Call csInsLog(1,agstrSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				'エラーログをテキストでも出力
			    call csOutputLogTxt(err.number & err.Description, "asTourokuHTML(meisai.asp)【SQL】" & agstrSql , "Error","gmf470")
				Call asDisplayMsg(99,0)
				Call cfCloseDatabase	'データベース接続解除
				Exit Sub
			Else
				Call csInsLog(1,agstrSql,agintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			End If
		End If
'---Rev 10.8.2---------e
		
	end if
	
	if request("hidProgId") <> "GMF430" then
		if agintPhase <> P_GADD then
			'②企業食材マスタ
			agstrSql = " INSERT INTO M_企業食材 (" 
			agstrSql = agstrSql & " 企業CD" 
			agstrSql = agstrSql & ",企業食材CD"
			agstrSql = agstrSql & ",企業食材名称"
			agstrSql = agstrSql & ",企業食材ｶﾅ名称"
			agstrSql = agstrSql & ",半製品区分"
			agstrSql = agstrSql & ",新仕入先開始日"
			agstrSql = agstrSql & ",旧食材ID"
			agstrSql = agstrSql & ",新食材ID"
			agstrSql = agstrSql & ",大分類CD"
			agstrSql = agstrSql & ",中分類CD"
			agstrSql = agstrSql & ",配送部門CD"
			agstrSql = agstrSql & ",調理単位CD"
			agstrSql = agstrSql & ",調理倍率"
			agstrSql = agstrSql & ",廃棄率"
			agstrSql = agstrSql & ",仕入区分"
			agstrSql = agstrSql & ",経費区分"
			agstrSql = agstrSql & ",棚番CD"
			'---Rev 10.8.2--------s
			agstrSql = agstrSql & ",商品区分"
			'---Rev 10.8.2--------e
			agstrSql = agstrSql & ",本部在庫単位"
			agstrSql = agstrSql & ",本部発注単位"
			agstrSql = agstrSql & ",本部入数"
			agstrSql = agstrSql & ",振替単価"
			agstrSql = agstrSql & ",半製品原価"
			agstrSql = agstrSql & ",配送区分"
			agstrSql = agstrSql & ",新振替単価開始日"
			agstrSql = agstrSql & ",振替単価適用区分"
			agstrSql = agstrSql & ",新振替単価適用区分"
			agstrSql = agstrSql & ",新振替単価"
		'---Rev 13.2.7--------s
		'if apintTokusyuFlg = 1 then
		if (apintTokusyuFlg = 1 or apintTokusyuFlg = 2) then
			agstrSql = agstrSql & ",自社管理項目"
		end if
		'---Rev 13.2.7--------e
		'---Rev 13.6.6--------s
		if (apintTokusyuFlg = 2) then
			agstrSql = agstrSql & ",ロス管理対象区分"
		end if
		
			agstrSql = agstrSql & ",新半製品開始日"
			agstrSql = agstrSql & ",新半製品原価"
		
		'---Rev 13.6.6--------e		
		
			agstrSql = agstrSql & ",ﾕｰｻﾞID"
			agstrSql = agstrSql & ",更新日付)"
			agstrSql = agstrSql & " VALUES "
			agstrSql = agstrSql & "(" & aglngKigyoCd
			agstrSql = agstrSql & ",'" & agstrKShokuCd & "'"
			agstrSql = agstrSql & ",'" & agstrKShokuNm & "'"
			agstrSql = agstrSql & ",'" & agstrKShokuNmK & "'"
			agstrSql = agstrSql & "," & aglngHanseihin
			agstrSql = agstrSql & ",'" & apstrIniDate & "'"
			agstrSql = agstrSql & "," & aplngID
			agstrSql = agstrSql & ",0"
			agstrSql = agstrSql & "," & aglngDaiCd
			agstrSql = agstrSql & "," & aglngChuCd
			agstrSql = agstrSql & ",CASE WHEN " & aglngHaisoKbn & "=1 Then 0 Else " & aglngHaisoCd & " END"
			agstrSql = agstrSql & "," & aglngChotani
			agstrSql = agstrSql & "," & agdblChoritu
			agstrSql = agstrSql & "," & agdblHaiki
			agstrSql = agstrSql & "," & aglngShiireKbn
			agstrSql = agstrSql & "," & aglngKeihiKbn
			agstrSql = agstrSql & "," & aglngTana
			'---Rev 10.8.2--------s
			agstrSql = agstrSql & ",'" & agstrPbNbKbn & "'"
			'---Rev 10.8.2--------e
			agstrSql = agstrSql & "," & aglngZaiko
			agstrSql = agstrSql & "," & aglngHacchu
			agstrSql = agstrSql & "," & agdblIrisu
			agstrSql = agstrSql & "," & agdbcHurikae
			agstrSql = agstrSql & "," & agdblGenka
			agstrSql = agstrSql & "," & aglngHaisoKbn
			agstrSql = agstrSql & ",'" & agstrNewHurikaeDt & "'"
			agstrSql = agstrSql & "," & aglngHurikaeKbn
			agstrSql = agstrSql & "," & aglngNewHurikaeKbn
			agstrSql = agstrSql & "," & aglngNewHurikae
		'---Rev 13.2.7--------s
		'if apintTokusyuFlg = 1 then
		if (apintTokusyuFlg = 1 or apintTokusyuFlg = 2) then
			agstrSql = agstrSql & ",'" & agstrJisyakanri & "'"
		end if
		
		'---Rev 13.6.6--------s
		if (apintTokusyuFlg = 2) then
			agstrSql = agstrSql & "," & apintLossKbn
		end if
		
			agstrSql = agstrSql & ",'" & agstrHanseihinFrom & "'"
			agstrSql = agstrSql & "," & agdblHanseihinGenka
		
		'---Rev 13.6.6--------e
		
			agstrSql = agstrSql & ",'" & Session("LogonID") & "'"
			agstrSql = agstrSql & ",'" & cfSetdatetime() & "')"
				
			'SQL実行
			objConn.EXECUTE agstrSql,agintRecCont
				
			if err<>0 then
			'ﾒｯｾｰｼﾞ表示
				objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
				call csInsLog(1,agstrSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				'エラーログをテキストでも出力
			    call csOutputLogTxt(err.number & err.Description, "asTourokuHTML(meisai.asp)【SQL】" & agstrSql , "Error","gmf470")
				call asDisplayMsg(99,0)
				call cfCloseDatabase	'データベース接続解除
				exit sub
			else
				CALL csInsLog(1,agstrSql,agintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			end if
		else
			if cint(agintSinShiire)=1 then
				'②企業食材マスタ
				agstrSql = "UPDATE M_企業食材 SET " _
						 & "新仕入先開始日 = '" & agstrToriFrom & "'," _
						 & "新食材ID = " & aplngID & "," _
						 & "ﾕｰｻﾞID = '" & Session("LogonID") & "'," _
						 & "更新日付 = '" & cfSetdatetime() & "'" _
						 & " WHERE 企業CD = " & aglngKigyoCd _
						 & " AND 企業食材CD = '" & agstrKShokuCd & "'"
					
				'SQL実行
				objConn.EXECUTE agstrSql,agintRecCont
					
				if err<>0 then
				'ﾒｯｾｰｼﾞ表示
					objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
					call csInsLog(1,agstrSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					'エラーログをテキストでも出力
			        call csOutputLogTxt(err.number & err.Description, "asTourokuHTML(meisai.asp)【SQL】" & agstrSql , "Error","gmf470")
					call asDisplayMsg(99,0)
					call cfCloseDatabase	'データベース接続解除
					exit sub
				else
					CALL csInsLog(1,agstrSql,agintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				end if
			end if
			
			Dim aplngTempTenpo
			Dim aplngTempTiku
			
			aplngTempTiku=Split(Request("selTikuList"),",")
			aplngTempTenpo=Split(Request("selTenpoList"),",")
			
			call asPersonalSet("地区",aplngTempTiku,aplngID)
			call asPersonalSet("店舗",aplngTempTenpo,aplngID)

		end if
	end if

	
	'ｺﾐｯﾄ
	objConn.CommitTrans		
	call asDisplayMsg(4,aplngID)
  
	'データベース接続解除
	call cfCloseDatabase
	

End sub
%>
<%
Sub asPersonalSet(apstrKey,aplngData,aplngID)
Dim apintIdx
Dim apTemp

	apintIdx=0
	Do until apintIdx > ubound(aplngData)
		agstrSql = "SELECT 企業CD FROM M_食材" & apstrKey & "単価 WHERE 企業CD = " & aglngKigyoCd _
				 & " AND 企業食材CD = '" & agstrKShokuCd & "'" _
				 & " AND " & apstrKey & "CD = " & clng(aplngData(apintIdx))
		select case cfGetSearchData(agstrSql,apTemp,false)
		case SQL_NG
		'エラー
			objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
			call csOutputLogTxt(err.number & err.Description, "asTourokuHTML(meisai.asp)【SQL】" & agstrSql , "Error","gmf470")
			call asDisplayMsg(99,0)
			call cfCloseDatabase	'データベース接続解除
			exit sub
		case SQL_DATA_NONE,SQL_DATA_DEL
		'検索データ無し
			agstrSql = "INSERT INTO M_食材" & apstrKey & "単価 (" _
					 & "企業CD, 企業食材CD, " & apstrKey & "CD, " _
					 & "旧食材ID,新食材ID,新仕入先開始日,ﾕｰｻﾞID, 更新日付) " _
					 & "VALUES ( " _
					 & "" & aglngKigyoCd & ",'" & agstrKShokuCd & "'," & clng(aplngData(apintIdx)) & "," _
 					 & "" & aplngID & ",0,'9999/99/99','" & Session("LogonID") & "','" & cfSetdatetime() & "')"
		case SQL_SUCCESS
			agstrSql = "UPDATE M_食材" & apstrKey & "単価 SET " _
					 & "新仕入先開始日 = '" & agstrToriFrom & "'," _
					 & "新食材ID = " & aplngID & "," _
					 & "ﾕｰｻﾞID = '" & Session("LogonID") & "'," _
					 & "更新日付 = '" & cfSetdatetime() & "'" _
					 & " WHERE 企業CD = " & aglngKigyoCd _
					 & " AND 企業食材CD = '" & agstrKShokuCd & "'" _
					 & " AND " & apstrKey & "CD = " & clng(aplngData(apintIdx))
		end select
			
		'SQL実行
		objConn.EXECUTE agstrSql,agintRecCont
					
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
			call csInsLog(1,agstrSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			'エラーログをテキストでも出力
			call csOutputLogTxt(err.number & err.Description, "asTourokuHTML(meisai.asp)【SQL】" & agstrSql , "Error","gmf470")
			call asDisplayMsg(99,0)
			call cfCloseDatabase	'データベース接続解除
			exit sub
		else
			CALL csInsLog(1,agstrSql,agintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
			
		apintIdx = apintIdx + 1
	loop
end sub
%>
<%
Sub asTourokuZumiHTML()
'************************************************************************
'*  関数名　　: Sub asTourokuZumiHTML() 
'*  機能概要　: 
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/16 Ver 001 版数を001とする  by 大谷
'*			  : 2010/08/02 Rev 10.8.2 PB/NB区分を追加　by 神田
'*　　　　　　: 2011/01/17 Rev 11.1.17 業者取扱開始日・終了日を追加　by 神田
'*　        　: 2013/06/06 Rev 13.6.6  項目『ロス管理対象区分』『新半製品開始日』『新半製品原価』追加 by 佐藤
'*            : Rev 14.6.17 項目『商品情報管理区分』メンテナンスを可能とする by 森川
'************************************************************************
%>
			<p>
				
			<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 100px" name="reset">

			<!--共通情報-->
			<input type="hidden" name="txtKShokuCd"		value="<%=agstrKShokuCd%>">
			<input type="hidden" name="txtKShokuNm"		value="<%=agstrKShokuNm%>">
			<input type="hidden" name="txtKShokuNmK"	value="<%=agstrKShokuNmK%>">
			<input type="hidden" name="selHanseihin"	value="<%=aglngHanseihin%>">
			<input type="hidden" name="selDai"			value="<%=aglngDaiCd%>">
			<input type="hidden" name="selChu"			value="<%=aglngChuCd%>">
			<input type="hidden" name="selHaiso"		value="<%=aglngHaisoCd%>">
			<input type="hidden" name="selChoTani"		value="<%=aglngChotani%>">
			<input type="hidden" name="txtChoritu"		value="<%=agdblChoritu%>">
			<input type="hidden" name="txtHaiki"		value="<%=agdblHaiki%>">
			<input type="hidden" name="selShiireKbn"	value="<%=aglngShiireKbn%>">
			<input type="hidden" name="selKeihiKbn"		value="<%=aglngKeihiKbn%>">
			<input type="hidden" name="selTana"			value="<%=aglngTana%>">
			<%'---Rev 10.8.2---------s%>
			<input type="hidden" name="selPbNbKbn"		value="<%=aglngPbNbKbn%>">
			<%'---Rev 10.8.2---------e%>
			<input type="hidden" name="hidTokusyuFlg"	value="<%=apintTokusyuFlg%>">
			<input type="hidden" name="hidJisyakanri"	value="<%=agstrJisyakanri%>">
			<input type="hidden" name="hidShokuzaiID"	value="<%=aglngShokuzaiID%>">
			
			<!--2013/06/06 add-->
			<input type="hidden" name="rdoLossKbn"		value="<%=apintLossKbn%>">
			
			<input type="hidden" name="rdoShohinInfoKanriKbn" value="<%=agintShohinInfoKanriKbn%>">
				
			<!--業者情報-->
			<input type="hidden" name="selGyosha"		value="<%=agselGyoshaCd%>">
			<input type="hidden" name="txtGShokuCd"		value="<%=agstrGShokuCd%>">
			<input type="hidden" name="txtGShokuNm"		value="<%=agstrGShokuNm%>">
			<input type="hidden" name="txtGShokuNmK"	value="<%=agstrGShokuNmK%>">
			<input type="hidden" name="txtKikaku"		value="<%=agstrKikaku%>">
			<input type="hidden" name="txtKikakuK"		value="<%=agstrKikakuK%>">
			<input type="hidden" name="selToriFromYear"	value="<%=left(agstrToriFrom,4)%>">
			<input type="hidden" name="selToriFromMonth"value="<%=mid(agstrToriFrom,6,2)%>">
			<input type="hidden" name="selToriFromDay"	value="<%=right(agstrToriFrom,2)%>">
			<input type="hidden" name="selToriToYear"	value="<%=left(agstrToriTo,4)%>">
			<input type="hidden" name="selToriToMonth"	value="<%=mid(agstrToriTo,6,2)%>">
			<input type="hidden" name="selToriToDay"	value="<%=right(agstrToriTo,2)%>">
			<%'add sta Rev 11.1.17	業者取扱開始日・終了日%>
			<input type="hidden" name="selGToriFromYear"value="<%=left(apstrGToriFrom,4)%>">
			<input type="hidden" name="selGToriFromMonth"value="<%=mid(apstrGToriFrom,6,2)%>">
			<input type="hidden" name="selGToriFromDay"	value="<%=right(apstrGToriFrom,2)%>">
			<input type="hidden" name="selGToriToYear"	value="<%=left(apstrGToriTo,4)%>">
			<input type="hidden" name="selGToriToMonth"	value="<%=mid(apstrGToriTo,6,2)%>">
			<input type="hidden" name="selGToriToDay"	value="<%=right(apstrGToriTo,2)%>">
			<%'add end Rev 11.1.17%>
			<input type="hidden" name="selSTanYear"		value="<%=left(agstrSTan,4)%>">
			<input type="hidden" name="selSTanMonth"	value="<%=mid(agstrSTan,6,2)%>">
			<input type="hidden" name="selSTanDay"		value="<%=right(agstrSTan,2)%>">
			<input type="hidden" name="txtHTanka"		value="<%=agdblHTanka%>">
			<input type="hidden" name="txtTTanka"		value="<%=agdblTTanka%>">
			<input type="hidden" name="txtHSTanka"		value="<%=agdblHSTanka%>">
			<input type="hidden" name="txtTSTanka"		value="<%=agdblTSTanka%>">
			<input type="hidden" name="selTanTani"		value="<%=aglngTanTani%>">
			<input type="hidden" name="selHaTani"		value="<%=aglngHaTani%>">
			<input type="hidden" name="txtHacchu"		value="<%=agdblHacchuIrisu%>">
			<input type="hidden" name="selShohiKbn"		value="<%=aglngShohiKbn%>">
			<input type="hidden" name="selHacchuKbn"	value="<%=aglngHacchuKbn%>">
			<input type="hidden" name="selButuKbn"		value="<%=aglngButuKbn%>">
			<input type="hidden" name="selSyokutiKbn"	value="<%=agintSyokutiKbn%>">
			<input type="hidden" name="selSoubahinKbn"	value="<%=agintSoubahinKbn%>">

				
			<!--本部情報-->
			<input type="hidden" name="selZaiko"		value="<%=aglngZaiko%>">
			<input type="hidden" name="selHacchu"		value="<%=aglngHacchu%>">
			<input type="hidden" name="txtIrisu"		value="<%=agdblIrisu%>">
			<input type="hidden" name="txtHurikae"		value="<%=agdbcHurikae%>">

			<INPUT type="hidden" name="hidHaisoKbn" value="<%=aglngHaisoKbn%>">
			<input type="hidden" name="hidZaikoTaniNm">
			
			<!--半製品情報-->
			<input type="hidden" name="txtGenka"				value="<%=agdblGenka%>">
			
			<!--2013/06/06 add-->
			<input type="hidden" name="txtHanseihinGenka"		value="<%=agdblHanseihinGenka%>">
			<input type="hidden" name="selHanseihinFromYear"	value="<%=left(agstrHanseihinFrom,4)%>">
			<input type="hidden" name="selHanseihinFromMonth"	value="<%=mid(agstrHanseihinFrom,6,2)%>">
			<input type="hidden" name="selHanseihinFromDay"		value="<%=right(agstrHanseihinFrom,2)%>">				
			<% call asHiddenHTML %>

		</form></center></td></tr>
		</table>
	</body>
	</html>


<%
End sub
%>



<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  機能概要　: データ削除時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/16 Ver 001 版数を001とする  by 大谷
'*　        　: 削除時にｽﾄｱﾄﾞ処理追加 by 佐藤
'************************************************************************
on error resume next
Dim xCmd
Dim xErrorCd

	'データベース接続
	call cfConnectDatabase

	'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	objConn.BeginTrans			
	
	if agintPhase <> P_GDEL then
	
		agstrSql ="DELETE from M_企業食材 where 企業CD = " & aglngKigyoCd & " and 企業食材CD = '" & agstrKShokuCd & "'"
		objConn.execute agstrSql
	
		'HTML作成
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
			call csOutputLogTxt(err.number & err.Description, "asDelHTML(meisai.asp)【SQL】" & agstrSql , "Error","gmf470")
			call asDisplayMsg(99,0)
			call cfCloseDatabase	'データベース接続解除
			exit sub
		end if
	
		'オブジェクト生成
		Set xCmd = Server.CreateObject ("ADODB.Command")

		With xCmd
		
		    'ｺﾈｸﾄ
		    Set .ActiveConnection = objConn
		    'TimeOut時間の設定
		    .CommandTimeout = SQL_TIMEOUT
		    'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
		    .CommandType = 4
		    'ｽﾄｱﾄﾞ名設定
		    .CommandText = "PM_レシピ関連食材設定変更"

		    'ﾊﾟﾗﾒｰﾀ設定
		    .Parameters.Append .CreateParameter("R_value", 3, 4)                                    '実行結果
		    .Parameters.Append .CreateParameter("strSessionID", 200, 1, 20, agstrSessionId)         'セッションID
		    .Parameters.Append .CreateParameter("numKigyoCd", 3, 1, , aglngKigyoCd)					'企業CD
		    .Parameters.Append .CreateParameter("numTenpoCd", 3, 1, , 0)                            '店舗CD(固定0)
		    .Parameters.Append .CreateParameter("strKigyoFoodCd", 200, 1, 13, agstrKShokuCd)		'半製品企業食材CD
		    .Parameters.Append .CreateParameter("numHanseihinKubun", 3, 1, , aglngHanseihin)        '半製品区分(0:食材 1:半製品)
		    .Parameters.Append .CreateParameter("strMstChgDateTime", 200, 1, 19, cfSetdatetime())	'マスタ変更日時(yyyy/mm/dd hh:nn:ss)
		    .Parameters.Append .CreateParameter("numChgKubun", 3, 1, , 0)                           '変更区分(固定0)
		    

		    '実行
		    .Execute
		            
		    'ｴﾗｰｺｰﾄﾞｾｯﾄ
		    If .Parameters("R_Value").Value = "" Then
		        xErrorCd = 99
		    Else
		        xErrorCd = .Parameters("R_Value").Value
		    End If
		    If xErrorCd <> 0 Then
		        'ロールバック
		        objConn.RollbackTrans
		        'ｵﾌﾞｼﾞｪｸﾄ解放
		        Set xCmd = Nothing
		        Call csOutputLogTxt(Err.Number, "asDelHTML(meisai.asp)" & Err.Description, "Error", "gmf470")
		        Call asDisplayMsg(99, 0)
		        Call cfCloseDatabase    'データベース接続解除
		        Exit Sub
		    Else
		        'ｵﾌﾞｼﾞｪｸﾄ解放
		        Set xCmd = Nothing
		    End If

		End With
		'=========================================================		
	
	end if
	
	
	if agintPhase <> P_KDEL then
	
		agstrSql ="DELETE from M_業者企業食材 WHERE 食材ID = " & aglngShokuzaiID
		objConn.execute agstrSql

		'HTML作成
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
			call csOutputLogTxt(err.number & err.Description, "asDelHTML(meisai.asp)【SQL】" & agstrSql , "Error","gmf470")
			call asDisplayMsg(99,0)
			call cfCloseDatabase	'データベース接続解除
			exit sub
		end if
	
	end if

	'ｺﾐｯﾄ
	objConn.CommitTrans		

	'データベース接続解除
	call cfCloseDatabase

	call asDisplayMsg(5,0)

End sub
%>

<%
Sub asHiddenHTML()
'************************************************************************
'*  関数名　　: Sub asHiddenHTML() 
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/16 Ver 001 版数を001とする  by 大谷
'*          　: 2005/02/22 Rev 5.2.16 配送区分等の追加　by Motono 
'*            : 2005/08/04 Rev 5.8.4 配送パターン追加対応 by 安倍
'*			  : 2010/08/02 Rev 10.8.2 PB/NB区分・商品情報を追加　by 神田
'*            : Rev 14.6.17 項目『商品情報管理区分』メンテナンスを可能とする by 森川
'************************************************************************
%>

	<!--共通情報-->
	<input type="hidden" name="hidKigyoCd" value="<%=aglngKigyoCd%>">
	<input type="hidden" name="hidInfoPtn" value="<%=aglngInfoPtn%>">
	<input type="hidden" name="hidProgId"  value="<%=agstrProgId%>">
				
	<input type="hidden" name="hidHanseihinNm" value="<%=Request("hidHanseihinNm")%>">
	<input type="hidden" name="hidDaiNm" value="<%=Request("hidDaiNm")%>">
	<input type="hidden" name="hidChuNm" value="<%=Request("hidChuNm")%>">
	<input type="hidden" name="hidHaisoNm" value="<%=Request("hidHaisoNm")%>">
	<input type="hidden" name="hidChoTaniNm" value="<%=Request("hidChoTaniNm")%>">
	<input type="hidden" name="hidShiireKbnNm" value="<%=Request("hidShiireKbnNm")%>">
	<input type="hidden" name="hidKeihiKbnNm" value="<%=Request("hidKeihiKbnNm")%>">
	<input type="hidden" name="hidTanaNm" value="<%=Request("hidTanaNm")%>">
	
<%'---Rev 10.8.2--------s%>
	<input type="hidden" name="hidPbNbKbnNm" value="<%=Request("hidPbNbKbnNm")%>">
<%'---Rev 10.8.2--------e%>
	<input type="hidden" name="hidTokusyuFlg"	value="<%=apintTokusyuFlg%>">
	<input type="hidden" name="hidJisyakanri"	value="<%=Request("hidJisyakanri")%>">
	
	<input type="hidden" name="hidShohinInfoKanriDispFlg"	value="<%=apintShohinInfoKanriDispFlg%>">
						
<%'∞∞∞ 項目追加 05/02/17 S ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
	<INPUT type="hidden" name="hidHaisoKbn" value="<%=aglngHaisoKbn%>">
	<INPUT type="hidden" name="NewHurikaeDt" value="<%=agstrNewHurikaeDt%>">
		<INPUT type="hidden" name="hidNewHurikaeDtY" value="<%=Left(request("NewHurikaeDt"),4)%>">
		<INPUT type="hidden" name="hidNewHurikaeDtM" value="<%=Mid(request("NewHurikaeDt"),6,2)%>">
		<INPUT type="hidden" name="hidNewHurikaeDtD" value="<%=Right(request("NewHurikaeDt"),2)%>">
<%'∞∞∞ 項目追加 05/02/17 E ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
	<input type="hidden" name="hidHurikaeKbn" value="<%=aglngHurikaeKbn%>">
	<input type="hidden" name="hidNewHurikaeKbn" value="<%=aglngNewHurikaeKbn%>">
	<input type="hidden" name="hidTenpoTankaKbn" value="<%= Request("rdTenpoTankaKbn")%>">
	<input type="hidden" name="hidShinTenpoTankaKbn" value="<%= Request("rdShinTenpoTankaKbn")%>">
	<input type="hidden" name="hidHaisoPatternNm" value="">
	
	<%'---Rev 10.8.2------s%>
	<!--商品情報-->
	<input type="hidden" name="hidMakerCD"		value="<%=Request("hidMakerCD")%>">
	<input type="hidden" name="hidMakerPCd"		value="<%=Request("hidMakerPCd")%>">
	<input type="hidden" name="hidKyotuShohinCD"value="<%=Request("hidKyotuShohinCD")%>">
	<input type="hidden" name="hidFDBFLG"		value="<%=Request("hidFDBFLG")%>">
	<input type="hidden" name="hidTBLFLG"		value="<%=Request("hidTBLFLG")%>">
	<%'---Rev 10.8.2------e%>
	
	
	
<%
End sub
%>

<%
Sub asDisplayMsg(apintMsgCd,xID)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/13 Ver 001 版数を001とする  by 大谷
'*            : Rev 14.6.17 項目『商品情報管理区分』メンテナンスを可能とする by 森川
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 4
		apstrMsg = "登録が終了しました"
	case 5
		apstrMsg = "削除が終了しました"
	case 6
		apstrMsg = "更新が終了しました"
	case 7
		apstrMsg = "大分類コード「" & aglngDaiCd & "」は、他のユーザによりデータが削除されています"
	case 8
		apstrMsg = "中分類コード「" & aglngChuCd & "」は、他のユーザによりデータが削除されています"
	case 9
		apstrMsg = "配送部門コード「" & aglngHaisoCd & "」は、他のユーザによりデータが削除されています"
	case 10
		apstrMsg = "調理単位コード「" & aglngChotani & "」は、他のユーザによりデータが削除されています"
	case 11
		apstrMsg = "棚番コード「" & aglngTana & "」は、他のユーザによりデータが削除されています"
	case 12
		apstrMsg = "業者コード「" & agselGyoshaCd & "」は、他のユーザによりデータが削除されています"
	case 13
		apstrMsg = "在庫単位コード「" & aglngZaiko & "」は、他のユーザによりデータが削除されています"
	case 14
		apstrMsg = "発注単位コード「" & aglngHacchu & "」は、他のユーザによりデータが削除されています"
	case 15
		apstrMsg = "単価単位コード「" & aglngTanTani & "」は、他のユーザによりデータが削除されています"
	case 16
		apstrMsg = "発注単位コード「" & aglngHaTani & "」は、他のユーザによりデータが削除されています"
	case 17
		apstrMsg = "企業仕入先マスタが設定されていません"
	case 18
		apstrMsg = "配送パターンが設定されていません"
	case 19
	    apstrMsg = "マスタにデータがありませんでした"   'M_企業修正が存在しない時
	case 99
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select	
	
	if agstrProgId = "GMF430" and  apintMsgCd = 4 then%>
		<script language="javascript">
		<!--
		var TankaWin;
		function asOpenWin_TikuTenpo(xKigyoCD,xSyokuzaiCD,xID)
		{
		    TankaWin = window.open("../gmf910/default.asp?hidSyokuzaiID=" + xID + 
		    "&hidSyokuzaiCd=" + xSyokuzaiCD
		    ,"TankaWin"
		    ,"toolbar=no,menubar=no,scrollbar=no,status=no,location=no,resizable=yes");
		}
		//ウインドウを閉じる
		function asWindowChk()
		{
			if (TankaWin==null){
				return true;
			}
			if (TankaWin.closed){
				return true;
			}else{
				TankaWin.close();
			}
		}
		-->
		</script>
		<body onload="asWindowChk();asOpenWin_TikuTenpo(<%=aglngKigyoCd%>,'<%=agstrKShokuCd%>',<%=xID%>);">
<%	else%>
		<body>
<%	end if%>	
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
				</center></td></tr>
		</table>
	</body>
	
	</html>
	<% 

End sub
%>


<%
sub asMakeHTML()
'************************************************************************
'*  関数名　　: asMakeHTML() 
'*  機能概要　: HTML文作成
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/13 Ver 001 版数を001とする  by 大谷
'*          　: 2005/02/22 Rev 5.2.16 配送区分等の追加　by Motono 
'*            : 2005/08/03 Rev 5.8.4 配送パターン追加対応 by 安倍
'*　　　　　　: 2011/01/17 Rev 11.1.17 業者取扱開始日・終了日を追加/相場品区分の変更 by 神田
'************************************************************************
Dim apstrChk
Dim xRdoName(2)
Dim agintIndx 
Dim xCheckd(2)
Dim xDisabled

	'HTML作成
	if agintSinShiire="0" then
		apstrChk=""
	else
		apstrChk="checked"
	end if
	
'∞∞∞ 項目追加 05/02/17 S ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞
	if	isnull(aglngHurikaeKbn) or aglngHurikaeKbn="" then aglngHurikaeKbn=2
	if	isnull(aglngNewHurikaeKbn) or aglngNewHurikaeKbn ="" then aglngNewHurikaeKbn=2
	
	xRdoName(0)="UP率(%)"
	xRdoName(1)="UP金額"
	xRdoName(2)="固定金額"
'∞∞∞ 項目追加 05/02/17 E ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞
%>
<script Language="JavaScript">
<!--
//------------------//
//	①半製品情報	//
//------------------//
var agstrHTML_Hanseihin;

	agstrHTML_Hanseihin="<table WIDTH='600px' ALIGN='center' BORDER='1' CELLSPACING='1' CELLPADDING='2' bordercolor='<% = MASTER_TABLE_BORDERCOLOR %>' bordercolordark='<% = MASTER_TABLE_BORDERCOLORDARK %>' bordercolorlight='<% = MASTER_TABLE_BORDERCOLORLIGHT %>'>";
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "<tr height='24px'>";
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "<td bgcolor='<% = MASTER_TABLE_TITLE %>' align='center' COLSPAN='3'>";
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "<font color='white'>半製品情報</font>";
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "</td></tr>";

	//新半製品開始日
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "<tr height='24px'>";
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "<font color='white'>新半製品開始日</font></td>";
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan=2>";
	<%if cint(left(agstrHanseihinFrom,4)) = 9999 then%>
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "<input type=text maxlength=4 name='selHanseihinFromYear' style='HEIGHT: 20px; WIDTH: 45px; text-align:right' value=''>";
	<%else%>
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "<input type=text maxlength=4 name='selHanseihinFromYear' style='HEIGHT: 20px; WIDTH: 45px; text-align:right' value='<%=cint(left(agstrHanseihinFrom,4))%>'>";
	<%end if%>
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "年";
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "<select size='1' name='selHanseihinFromMonth' style='HEIGHT: 20px; WIDTH: 40px'>";
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "<option value='99' <% if (agintPhase = 2) then %> selected <% end if %>>　</option>";
	<% for aglngIdx = 1 to 12 %>
		<% if (cint(aglngIdx) = cint(mid(agstrHanseihinFrom,6,2))) then %>
			agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "<option value='<%=aglngIdx%>' selected><%=aglngIdx%></option>";
		<% else %>
			agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "<option value='<%=aglngIdx%>'><%=aglngIdx%></option>";
		<% end if %>
	<% next %>
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "</select>月";
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "<select size='1' name='selHanseihinFromDay' style='HEIGHT: 20px; WIDTH: 40px'>";
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "<option value='99' <% if (agintPhase = 2) then %> selected <% end if %>>　</option>";
	<% for aglngIdx = 1 to 31 %>
		<% if (cint(aglngIdx) = cint(right(agstrHanseihinFrom,2))) then %>
			agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "<option value='<%=aglngIdx%>' selected><%=aglngIdx%></option>";
		<% else %>
			agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "<option value='<%=aglngIdx%>'><%=aglngIdx%></option>";
		<% end if %>
	<% next %>
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "</select>日";
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "</td></tr>";
	
	
	//原価
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "<tr height='24px'>";
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "<font color='white'>原価</font></td>";
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan=2>";
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "<input name='txtGenka' style='text-align:right' maxlength='11' size='13' value='<% = agdblGenka %>'>";
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "</td></tr>";

	//新半製品原価
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "<tr height='24px'>";
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "<font color='white'>新半製品原価</font></td>";
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan=2>";
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "<input name='txtHanseihinGenka' style='text-align:right' maxlength='11' size='13' value='<% = agdblHanseihinGenka %>'>";
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "</td></tr>";
	
	
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "<input type='hidden' name='selToriFromYear' value='<%= left(agstrToriFrom,4) %>'>";
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "<input type='hidden' name='selToriFromMonth' value='<%= mid(agstrToriFrom,6,2) %>'>";
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "<input type='hidden' name='selToriFromDay' value='<%= right(agstrToriFrom,2) %>'>";
	
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "<input type='hidden' name='selToriToYear' value='<%= left(agstrToriTo,4) %>'>";
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "<input type='hidden' name='selToriToMonth' value='<%= mid(agstrToriTo,6,2) %>'>";
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "<input type='hidden' name='selToriToDay' value='<%= right(agstrToriTo,2) %>'>";
//add sta Rev 11.1.17
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "<input type='hidden' name='selGToriFromYear' value='<%= left(apstrGToriFrom,4) %>'>";
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "<input type='hidden' name='selGToriFromMonth' value='<%= mid(apstrGToriFrom,6,2) %>'>";
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "<input type='hidden' name='selGToriFromDay' value='<%= right(apstrGToriFrom,2) %>'>";
	
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "<input type='hidden' name='selGToriToYear' value='<%= left(apstrGToriTo,4) %>'>";
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "<input type='hidden' name='selGToriToMonth' value='<%= mid(apstrGToriTo,6,2) %>'>";
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "<input type='hidden' name='selGToriToDay' value='<%= right(apstrGToriTo,2) %>'>";
//add end Rev 11.1.17
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "<input type='hidden' name='selSTanYear' value='<%= left(agstrSTan,4) %>'>";
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "<input type='hidden' name='selSTanMonth' value='<%= mid(agstrSTan,6,2) %>'>";
	agstrHTML_Hanseihin=agstrHTML_Hanseihin+ "<input type='hidden' name='selSTanDay' value='<%= right(agstrSTan,2) %>'>";

	
//------------------//
//	②本部情報		//
//------------------//

var agstrHTML_Haiso_Top;
var agstrHTML_Haiso;
var agstrZaikoTani_Haiso;

	agstrHTML_Haiso_Top="<table WIDTH='600px' ALIGN='center' BORDER='1' CELLSPACING='1' CELLPADDING='2' bordercolor='<% = MASTER_TABLE_BORDERCOLOR %>' bordercolordark='<% = MASTER_TABLE_BORDERCOLORDARK %>' bordercolorlight='<% = MASTER_TABLE_BORDERCOLORLIGHT %>'>";
	agstrHTML_Haiso_Top=agstrHTML_Haiso_Top+ "<tr height='24px'>";
	agstrHTML_Haiso_Top=agstrHTML_Haiso_Top+ "<td bgcolor='<% = MASTER_TABLE_TITLE %>' align='center' COLSPAN='3'>";
	agstrHTML_Haiso_Top=agstrHTML_Haiso_Top+ "<font color='white'>本部発注情報</font>";
	agstrHTML_Haiso_Top=agstrHTML_Haiso_Top+ "</td></tr>";

<% if agintPhase < P_SGADD then %>

	//在庫単位
	agstrZaikoTani_Haiso="<tr height='24px'>";
	agstrZaikoTani_Haiso=agstrZaikoTani_Haiso+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrZaikoTani_Haiso=agstrZaikoTani_Haiso+ "<font color='white'>在庫単位</font></td>";
	agstrZaikoTani_Haiso=agstrZaikoTani_Haiso+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan=2>";
	agstrZaikoTani_Haiso=agstrZaikoTani_Haiso+ "<select size='1' name='selZaiko' style='HEIGHT: 22px; WIDTH: 160px'>";
	<% for aglngIdx = 0 to agintTaniCnt-1 %>
		<% if (cint(aglngZaiko) = cint(agstrTaniData(0,aglngIdx))) then %>
			agstrZaikoTani_Haiso=agstrZaikoTani_Haiso+ "<option value=<% = agstrTaniData(0,aglngIdx) %> selected><% = agstrTaniData(1,aglngIdx) %></option>";
		<% else %>
			agstrZaikoTani_Haiso=agstrZaikoTani_Haiso+ "<option value=<% = agstrTaniData(0,aglngIdx) %>><% = agstrTaniData(1,aglngIdx) %></option>";
		<% end if %>
	<% next %>
	agstrZaikoTani_Haiso=agstrZaikoTani_Haiso+ "</select><input type='hidden' name='hidZaikoTaniNm' value='<%=Request("hidZaikoTaniNm")%>'></td></tr>";
//	agstrHTML_Haiso=agstrHTML_Haiso+agstrZaikoTani_Haiso;
	// 在庫単位単体の時のために
//	agstrZaikoTani_Haiso="<table WIDTH='500px' ALIGN='center' BORDER='1' CELLSPACING='1' CELLPADDING='2' bordercolor='<% = MASTER_TABLE_BORDERCOLOR %>' bordercolordark='<% = MASTER_TABLE_BORDERCOLORDARK %>' bordercolorlight='<% = MASTER_TABLE_BORDERCOLORLIGHT %>'>" + agstrZaikoTani_Haiso + "</table>";
	//発注単位
	agstrHTML_Haiso="<tr height='24px'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<font color='white'>発注単位</font></td>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan=2>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<select size='1' name='selHacchu' style='HEIGHT: 22px; WIDTH: 160px'>";
	<% for aglngIdx = 0 to agintTaniCnt-1 %>
		<% if (cint(aglngHacchu) = cint(agstrTaniData(0,aglngIdx))) then %>
			agstrHTML_Haiso=agstrHTML_Haiso+ "<option value=<% = agstrTaniData(0,aglngIdx) %> selected><% = agstrTaniData(1,aglngIdx) %></option>";
		<% else %>
			agstrHTML_Haiso=agstrHTML_Haiso+ "<option value=<% = agstrTaniData(0,aglngIdx) %>><% = agstrTaniData(1,aglngIdx) %></option>";
		<% end if %>
	<% next %>
	agstrHTML_Haiso=agstrHTML_Haiso+ "</select><input type='hidden' name='hidHHaTaniNm' value='<%=Request("hidHHaTaniNm")%>'></td></tr>";
	//入数
	agstrHTML_Haiso=agstrHTML_Haiso+ "<tr height='24px'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<font color='white'>入数</font></td>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan=2>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<input name='txtIrisu' style='text-align:right' maxlength='10' size='13' value='<% = agdblIrisu %>'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<img src='../../common/images/necessary.gif' WIDTH='41' HEIGHT='17'></td></tr>";
<%'∞∞∞ 項目追加 05/02/17 S ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
	//新振替単価開始日
	agstrHTML_Haiso=agstrHTML_Haiso+ "<tr height='24px'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<font color='white'>新振替単価開始日</font></td>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td nowrap bgcolor='<% = MASTER_TABLE_FIELD %>' align='left' colspan='6'>";
<%	if agstrNewHurikaeDt = "9999/99/99" or isNull(agstrNewHurikaeDt) or agstrNewHurikaeDt="" then
		agstrNewHurikaeDtY = ""
		agstrNewHurikaeDtM = 99
		agstrNewHurikaeDtD = 99
	end if %>
	agstrHTML_Haiso=agstrHTML_Haiso+ "<!--年セット-->";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<input type='text' maxlength='4' name='NewHurikaeDtY' style='width:45px; text-align:right;' onfocus='this.select();'";
	agstrHTML_Haiso=agstrHTML_Haiso+ "value='<%=cstr(agstrNewHurikaeDtY)%>' onblur='ajFuriInner()'>年";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<!--月セット-->";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<select size='1' name='NewHurikaeDtM' style='HEIGHT:22px;WIDTH:40px' onchange='ajFuriInner()'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<OPTION value='99'></OPTION>";
<%	for agintIndx = 1 to 12 
		if cint(agintIndx) = cint(agstrNewHurikaeDtM) then %>
			agstrHTML_Haiso=agstrHTML_Haiso+ "<option selected value='<%=Right("0" & agintIndx,2)%>'><%=agintIndx%></option>";
<%		else %>
			agstrHTML_Haiso=agstrHTML_Haiso+ "<option value='<%=Right("0" & agintIndx,2)%>'><%=agintIndx%></option>";
<%		end if 
	next %>
	agstrHTML_Haiso=agstrHTML_Haiso+ "</select>月";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<!--日セット-->";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<select size='1' name='NewHurikaeDtD' style='HEIGHT:22px;WIDTH:40px' onchange='ajFuriInner()'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<OPTION value='99'></OPTION>";
<%	for agintIndx = 1 to 31
		if cint(agintIndx) = cint(agstrNewHurikaeDtD) then %>
			agstrHTML_Haiso=agstrHTML_Haiso+ "<option selected value='<%=Right("0" & agintIndx,2)%>'><%=agintIndx%></option>";
<%		else %>
			agstrHTML_Haiso=agstrHTML_Haiso+ "<option value='<%=Right("0" & agintIndx,2)%>'><%=agintIndx%></option>";
<%		end if 
	next %>
	agstrHTML_Haiso=agstrHTML_Haiso+ "</select>日</td></tr>";
<%'∞∞∞ 項目追加 05/02/17 E ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
	//振替単価
	agstrHTML_Haiso=agstrHTML_Haiso+ "<tr height='24px'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<font color='white'><div id='divHurikaeTanka'></div></font></td>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<input name='txtHurikae' style='text-align:right' maxlength='11' size='13' value='<% = agdbcHurikae %>'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<img src='../../common/images/necessary.gif' WIDTH='41' HEIGHT='17'></td>";
<%'∞∞∞ 項目追加 05/02/17 S ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
	//振替単価適用区分
<%	erase xCheckd
	if aglngHurikaeKbn="" or isNull(aglngHurikaeKbn) then
		xCheckd(2)="checked"
	else	
		xCheckd(aglngHurikaeKbn)="checked"
	end if	%>
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<input type='radio' name='rdotanka' value='0' <%=xCheckd(0)%> <%= xDisabled %>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "	onclick='afChangeHurikaeTankaKbn(0,0);'>UP率(%)";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<input type='radio' name='rdotanka' value='1' <%=xCheckd(1)%> <%= xDisabled %>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "	onclick='afChangeHurikaeTankaKbn(1,0);'>UP金額";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<input type='radio' name='rdotanka' value='2' <%=xCheckd(2)%>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "	onclick='afChangeHurikaeTankaKbn(2,0);'>固定金額";
	agstrHTML_Haiso=agstrHTML_Haiso+ "</td>";
	//新振替単価
	agstrHTML_Haiso=agstrHTML_Haiso+ "<tr height='24px'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<font color='white'><div id='divShinHurikaeTanka'></div></font></td>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<input name='txtNewHurikae' style='text-align:right' maxlength='11' size='13' value='<%=aglngNewHurikae%>'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<Label id='NewHurikae'>";	
<%	if agstrNewHurikaeDt = "9999/99/99" or isNull(agstrNewHurikaeDt) or agstrNewHurikaeDt="" then
	else %>
		agstrHTML_Haiso=agstrHTML_Haiso+ "<img src='../../common/images/necessary.gif' WIDTH='41' HEIGHT='17'>";
<%	end if %>
	agstrHTML_Haiso=agstrHTML_Haiso+ "</Label></td>";
	//新振替単価適用区分
<%	erase xCheckd
	if aglngNewHurikaeKbn="" or isNull(aglngNewHurikaeKbn) then
		xCheckd(2)="checked"
	else	
		xCheckd(aglngNewHurikaeKbn)="checked"
	end if	%>
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<input type='radio' name='rdoNewtanka' value='0' <%=xCheckd(0)%> <%= xDisabled %>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "	onclick='afChangeHurikaeTankaKbn(0,1);'>UP率(%)";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<input type='radio' name='rdoNewtanka' value='1' <%=xCheckd(1)%> <%= xDisabled %>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "	onclick='afChangeHurikaeTankaKbn(1,1);'>UP金額";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<input type='radio' name='rdoNewtanka' value='2' <%=xCheckd(2)%>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "	onclick='afChangeHurikaeTankaKbn(2,1);'>固定金額";
	agstrHTML_Haiso=agstrHTML_Haiso+ "</td>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "</table>";
<%'∞∞∞ 項目追加 05/02/17 E ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
<% else %>

	//在庫単位
	agstrZaikoTani_Haiso="<tr height='24px'>";
	agstrZaikoTani_Haiso=agstrZaikoTani_Haiso+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrZaikoTani_Haiso=agstrZaikoTani_Haiso+ "<font color='white'>在庫単位</font></td>";
	agstrZaikoTani_Haiso=agstrZaikoTani_Haiso+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan='2'>";
	<% for aglngIdx = 0 to agintTaniCnt-1 %>
		<% if (clng(aglngZaiko) = clng(agstrTaniData(0,aglngIdx))) then %>
			agstrZaikoTani_Haiso=agstrZaikoTani_Haiso+ "<input type=hidden name=selZaiko value=<% = agstrTaniData(0,aglngIdx) %>><input type='hidden' name='hidZaikoTaniNm' value='<% = agstrTaniData(1,aglngIdx) %>'><% = agstrTaniData(1,aglngIdx) %></td></tr>";
		<%	exit for
		   end if %>
	<% next %>
//	agstrHTML_Haiso=agstrHTML_Haiso+agstrZaikoTani_Haiso;
	// 在庫単位単体の時のために
//	agstrZaikoTani_Haiso="<table WIDTH='500px' ALIGN='center' BORDER='1' CELLSPACING='1' CELLPADDING='2' bordercolor='<% = MASTER_TABLE_BORDERCOLOR %>' bordercolordark='<% = MASTER_TABLE_BORDERCOLORDARK %>' bordercolorlight='<% = MASTER_TABLE_BORDERCOLORLIGHT %>'>" + agstrZaikoTani_Haiso + "</table>";
	//発注単位
	agstrHTML_Haiso="<tr height='24px'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<font color='white'>発注単位</font></td>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan='2'>";
	<% for aglngIdx = 0 to agintTaniCnt-1 %>
		<% if (clng(aglngHacchu) = clng(agstrTaniData(0,aglngIdx))) then %>
			agstrHTML_Haiso=agstrHTML_Haiso+ "<input type=hidden name=selHacchu value=<% = agstrTaniData(0,aglngIdx) %>><input type='hidden' name='hidHHaTaniNm' value='<% = agstrTaniData(1,aglngIdx) %>'><% = agstrTaniData(1,aglngIdx) %></td></tr>";
		<%	exit for
		   end if %>
	<% next %>
	//入数
	agstrHTML_Haiso=agstrHTML_Haiso+ "<tr height='24px'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<font color='white'>入数</font></td>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan='2'><% = agdblIrisu %>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<input name='txtIrisu' type='hidden' value='<% = agdblIrisu %>'></td></tr>";
<%'∞∞∞ 項目追加 05/02/17 S ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
	//新振替単価開始日
	<%	if agstrNewHurikaeDt ="9999/99/99" or IsNull(agstrNewHurikaeDt) = true then
			agstrNewHurikaeDt="&nbsp;"
		end if%>
	agstrHTML_Haiso=agstrHTML_Haiso+ "<tr height='24px'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<font color='white'>新振替単価開始日</font></td>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan='2'><% = agstrNewHurikaeDt %>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<input name='NewHurikaeDt' type='hidden' value='<% = agstrNewHurikaeDt %>'></td></tr>";
<%'∞∞∞ 項目追加 05/02/17 E ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
	//振替単価
	agstrHTML_Haiso=agstrHTML_Haiso+ "<tr height='24px'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<font color='white'>振替単価</font></td>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td width='40%' noWrap bgcolor='<% = MASTER_TABLE_FIELD %>'><% = agdbcHurikae %>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<input name='txtHurikae' type='hidden' value='<% = agdbcHurikae %>'></td>";
<%'∞∞∞ 項目追加 05/02/17 S ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
	//振替単価適用区分
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>'><%=xRdoName(aglngHurikaeKbn)%>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<input name='hidHurikaeKbn' type='hidden' value='<% = aglngHurikaeKbn %>'></td></tr>";
	//新振替単価
	agstrHTML_Haiso=agstrHTML_Haiso+ "<tr height='24px'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<font color='white'>新振替単価</font></td>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td width='40%' noWrap bgcolor='<% = MASTER_TABLE_FIELD %>'><% = aglngNewHurikae %>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<input name='txtNewHurikae' type='hidden' value='<% = aglngNewHurikae %>'></td>";
	//新振替単価適用区分
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>'><%=xRdoName(aglngNewHurikaeKbn)%></td>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<input name='hidNewHurikaeKbn' type='hidden' value='<% = aglngNewHurikaeKbn %>'></td></tr></table>";
<%'∞∞∞ 項目追加 05/02/17 E ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
<% end if %>


//------------------//
//	業者情報		//
//------------------//
var agstrHTML_Gyosya;

	agstrHTML_Gyosya="<table WIDTH='600px' ALIGN='center' BORDER='1' CELLSPACING='1' CELLPADDING='2' bordercolor='<% = MASTER_TABLE_BORDERCOLOR %>' bordercolordark='<% = MASTER_TABLE_BORDERCOLORDARK %>' bordercolorlight='<% = MASTER_TABLE_BORDERCOLORLIGHT %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr height='24px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td bgcolor='<% = MASTER_TABLE_TITLE %>' align='center' COLSPAN='4'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<font color='white'>業者情報</font>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "</td></tr>";
	
<% if agintPhase <> P_GNUPD and agintPhase <> P_CNUPD and agintPhase <> P_DGDSP and request("hidXphase") = "" then %>
	//業者名称
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr height='24px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<font color='white'>業者名称</font></td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan=3>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<select size='1' name='selGyosha' style='HEIGHT: 22px; WIDTH: 280px'";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ " onChange='csChgSecondListValue(frmMeisai.selHaisoPattern,frmMeisai.selGyosha.selectedIndex,"
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<%= aglngHaisoPatternCd%>,false,false,valHaisoPattern,txtHaisoPattern,cntHaisoPattern);'>";
	<% for aglngIdx = 0 to agintGyoshaCnt-1 %>
		<% if (clng(agselGyoshaCd) = clng(agstrGyoshaData(0,aglngIdx))) then %>
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value=<% = agstrGyoshaData(0,aglngIdx) %> selected><% = agstrGyoshaData(1,aglngIdx) %></option>";
		<% else %>
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value=<% = agstrGyoshaData(0,aglngIdx) %>><% = agstrGyoshaData(1,aglngIdx) %></option>";
		<% end if %>
	<% next %>
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "</select><input type=hidden name=hidGyoshaNm></td></tr>";
	//業者食材コード
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr height='24px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<font color='white'>業者食材コード</font></td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan=3>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input name='txtGShokuCd' maxlength='13' value='<%=agstrGShokuCd%>' style='HEIGHT: 22px; WIDTH: 100px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<img src='../../common/images/necessary.gif' WIDTH='41' HEIGHT='17'>"
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "</td></tr>";
	//業者食材名称
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr height='24px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<font color='white'>業者食材名称</font></td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan=3>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input name='txtGShokuNm' maxlength='50' value='<%=agstrGShokuNm%>' style='text-align:left; HEIGHT: 22px; WIDTH: 280px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<img src='../../common/images/necessary.gif' WIDTH='41' HEIGHT='17'>"
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "</td></tr>";
	//業者食材カナ名称
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr height='24px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<font color='white'>業者食材カナ名称</font></td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan=3>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input name='txtGShokuNmK' maxlength='30' value='<%=agstrGShokuNmK%>' style='text-align:left; HEIGHT: 22px; WIDTH: 280px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<img src='../../common/images/necessary.gif' WIDTH='41' HEIGHT='17'>"
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "</td></tr>";
	//規格
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr height='24px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<font color='white'>規格</font></td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan=3>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input name='txtKikaku' maxlength='20' value='<%=agstrKikaku%>'	style='text-align:left; HEIGHT: 20px; WIDTH: 280px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "</td></tr>";
	//規格カナ名称
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr height='24px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<font color='white'>規格カナ名称</font></td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan=3>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input name='txtKikakuK' maxlength='20' value='<%=agstrKikakuK%>' style='text-align:left; HEIGHT: 20px; WIDTH: 280px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "</td></tr>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr height='24px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "	<td width='25%' bgcolor='<%= MASTER_TABLE_TITLE %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "		<font color='white'>配送パターン</font>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "	</td>"
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "	<td nowrap bgcolor='<%= MASTER_TABLE_FIELD %>' colspan=3>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "		<select size='1' name='selHaisoPattern' style='HEIGHT: 22px; WIDTH: 200px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "		</select>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "	</td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "</tr>";
	//取扱開始日
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr height='24px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<font color='white'>取扱開始日</font></td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan=3>";
	<%if cint(left(agstrToriFrom,4)) = 9999 then%>
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input type=text maxlength=4 name='selToriFromYear' style='HEIGHT: 20px; WIDTH: 45px; text-align:right' value=''>";
	<%else%>
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input type=text maxlength=4 name='selToriFromYear' style='HEIGHT: 20px; WIDTH: 45px; text-align:right' value='<%=cint(left(agstrToriFrom,4))%>'>";
	<%end if%>
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "年";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<select size='1' name='selToriFromMonth' style='HEIGHT: 20px; WIDTH: 40px'>";
	<% for aglngIdx = 1 to 12 %>
		<% if cint(aglngIdx) = cint(mid(agstrToriFrom,6,2)) then %>
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='<%=aglngIdx%>' selected><%=aglngIdx%></option>";
		<% else %>
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='<%=aglngIdx%>'><%=aglngIdx%></option>";
		<% end if %>
	<% next %>
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "</select>月";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<select size='1' name='selToriFromDay' style='HEIGHT: 20px; WIDTH: 40px'>";
	<% for aglngIdx = 1 to 31 %>
		<% if cint(aglngIdx) = cint(right(agstrToriFrom,2)) then %>
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='<%=aglngIdx%>' selected><%=aglngIdx%></option>";
		<% else %>
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='<%=aglngIdx%>'><%=aglngIdx%></option>";
		<% end if %>
	<% next %>
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "</select>日";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "</td></tr>";
	//取扱終了日
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr height='24px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<font color='white'>取扱終了日</font></td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan=3>";
	<%if cint(left(agstrToriTo,4)) = 9999 then%>
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input type=text maxlength=4 name='selToriToYear' style='HEIGHT: 20px; WIDTH: 45px; text-align:right' value=''>";
	<%else%>
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input type=text maxlength=4 name='selToriToYear' style='HEIGHT: 20px; WIDTH: 45px; text-align:right' value='<%=cint(left(agstrToriTo,4))%>'>";
	<%end if%>
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "年";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<select size='1' name='selToriToMonth' style='HEIGHT: 20px; WIDTH: 40px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='99' <% if (agintPhase = 2) then %> selected <% end if %>>　</option>";
	<% for aglngIdx = 1 to 12 %>
		<% if (cint(aglngIdx) = cint(mid(agstrToriTo,6,2))) then %>
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='<%=aglngIdx%>' selected><%=aglngIdx%></option>";
		<% else %>
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='<%=aglngIdx%>'><%=aglngIdx%></option>";
		<% end if %>
	<% next %>
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "</select>月";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<select size='1' name='selToriToDay' style='HEIGHT: 20px; WIDTH: 40px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='99' <% if (agintPhase = 2) then %> selected <% end if %>>　</option>";
	<% for aglngIdx = 1 to 31 %>
		<% if (cint(aglngIdx) = cint(right(agstrToriTo,2))) then %>
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='<%=aglngIdx%>' selected><%=aglngIdx%></option>";
		<% else %>
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='<%=aglngIdx%>'><%=aglngIdx%></option>";
		<% end if %>
	<% next %>
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "</select>日";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "</td></tr>";
	//新単価開始日 
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr height='24px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<font color='white'>新単価開始日</font></td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan=3>";
	<%if cint(left(agstrSTan,4)) = 9999 then%>
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input type=text maxlength=4 name='selSTanYear' style='HEIGHT: 20px; WIDTH: 45px; text-align:right' value='' onblur='afSetImage();'>";
	<%else%>
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input type=text maxlength=4 name='selSTanYear' style='HEIGHT: 20px; WIDTH: 45px; text-align:right' value='<%=cint(left(agstrSTan,4))%>' onblur='afSetImage();'>";
	<%end if%>
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "年";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<select size='1' name='selSTanMonth' style='HEIGHT: 20px; WIDTH: 40px' onchange='afSetImage();'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='99' <% if (agintPhase = 2) then %> selected <% end if %>>　</option>";
	<% for aglngIdx = 1 to 12 %>
		<% if (cint(aglngIdx) = cint(mid(agstrSTan,6,2))) then %>
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='<%=aglngIdx%>' selected><%=aglngIdx%></option>";
		<% else %>
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='<%=aglngIdx%>'><%=aglngIdx%></option>";
		<% end if %>
	<% next %>
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "</select>月";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<select size='1' name='selSTanDay' style='HEIGHT: 20px; WIDTH: 40px' onchange='afSetImage();'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='99' <% if (agintPhase = 2) then %> selected <% end if %>>　</option>";
	<% for aglngIdx = 1 to 31 %>
		<% if (cint(aglngIdx) = cint(right(agstrSTan,2))) then %>
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='<%=aglngIdx%>' selected><%=aglngIdx%></option>";
		<% else %>
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='<%=aglngIdx%>'><%=aglngIdx%></option>";
		<% end if %>
	<% next %>
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "</select>日";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "</td></tr>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr height='24px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "	<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "		<font color='white'>本部単価</font></td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "	<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan='3'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "		<input name='txtHTanka' maxlength='10' value='<%=agdblHTanka%>'";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "			size='13' style='text-align:right' onBlur='asDataMove3();asChangeBaika(this,0,0);'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "		<img src='../../common/images/necessary.gif' WIDTH='41' HEIGHT='17'></td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "</tr>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "	<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "		<font color='white'>本部新単価</font></td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "	<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan='3'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "		<input name='txtHSTanka' maxlength='10' value='<%=agdblHSTanka%>'";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "			size='13' style='text-align:right' onBlur='asDataMove4();asChangeBaika(this,1,1);'>";
<%	if agdblHSTanka = 0 or agdblHSTanka = "" then%>
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "	<a id='HSbaika'></a>";
<%	else%>
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "	<a id='HSbaika'><img src='../../common/images/necessary.gif' WIDTH='41' HEIGHT='17'></a>";
<%	end if%>
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "	</td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "</tr>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr height='24px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "	<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>' rowspan='2'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "		<font color='white'><div id='divTenpoTanka'></div></font></td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "	<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan='2'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "		<input name='txtTTanka' maxlength='10' value='<%=agdblTTanka%>'";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "			size='13' style='text-align:right' onChange='asChangeBaika(this,2,2);'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "		<img src='../../common/images/necessary.gif' WIDTH='41' HEIGHT='17'></td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "	<td nowrap align='right' bgcolor='<% = MASTER_TABLE_FIELD %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "		<div id='divBaika'></div>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "	</td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "</tr>";
<%	Erase xCheckd
	If aglngTenpoTankaKbn = "" Or IsNull(aglngTenpoTankaKbn) Then
		xCheckd(2) = "checked"
	Else
		xCheckd(aglngTenpoTankaKbn) = "checked"
	End If %>
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr height='24px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "	<td nowrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan='3'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "		<input type='radio' name='rdTenpoTankaKbn' value='0' <%=xCheckd(0)%>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "			onclick='frmMeisai.hidTenpoTankaKbn.value=this.value;afChangeTenpoTankaKbn(0,0);'>UP率(%)";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "		<input type='radio' name='rdTenpoTankaKbn' value='1' <%=xCheckd(1)%>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "			onclick='frmMeisai.hidTenpoTankaKbn.value=this.value;afChangeTenpoTankaKbn(1,0);'>UP金額";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "		<input type='radio' name='rdTenpoTankaKbn' value='2' <%=xCheckd(2)%>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "			onclick='frmMeisai.hidTenpoTankaKbn.value=this.value;afChangeTenpoTankaKbn(2,0);'>固定金額";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "	</td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "</tr>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "	<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>' rowspan='2'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "		<font color='white'><div id='divShinTenpoTanka'></div></font></td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "	<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan='2'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "		<input name='txtTSTanka' maxlength='10' value='<%=agdblTSTanka%>'";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "			size='13' style='text-align:right' onChange='asChangeBaika(this,3,3);'>";
<%	if agdblTSTanka = 0 or agdblTSTanka = "" then%>
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "	<a id='TSbaika'></a>";
<%	else%>
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "	<a id='TSbaika'><img src='../../common/images/necessary.gif' WIDTH='41' HEIGHT='17'></a>";
<%	end if%>
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "	</td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "	<td nowrap align='right' bgcolor='<% = MASTER_TABLE_FIELD %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "		<div id='divShinBaika'></div>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "	</td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "</tr>";
<%	Erase xCheckd
	If aglngShinTenpoTankaKbn = "" Or IsNull(aglngShinTenpoTankaKbn) Then
		xCheckd(2) = "checked"
	Else
		xCheckd(aglngShinTenpoTankaKbn) = "checked"
	End If %>
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr height='24px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "	<td nowrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan='3'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "		<input type='radio' name='rdShinTenpoTankaKbn' value='0' <%=xCheckd(0)%>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "			onclick='frmMeisai.hidShinTenpoTankaKbn.value=this.value;afChangeTenpoTankaKbn(0,1);'>UP率(%)";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "		<input type='radio' name='rdShinTenpoTankaKbn' value='1' <%=xCheckd(1)%>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "			onclick='frmMeisai.hidShinTenpoTankaKbn.value=this.value;afChangeTenpoTankaKbn(1,1);'>UP金額";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "		<input type='radio' name='rdShinTenpoTankaKbn' value='2' <%=xCheckd(2)%>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "			onclick='frmMeisai.hidShinTenpoTankaKbn.value=this.value;afChangeTenpoTankaKbn(2,1);'>固定金額";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "	</td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "</tr>";
	//単価単位
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr height='24px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<font color='white'>単価単位</font></td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan=3>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<select size='1' name='selTanTani' style='HEIGHT: 20px; WIDTH: 160px'>";
	<% for aglngIdx = 0 to agintTaniCnt-1 %>
		<% if (cint(aglngTanTani) = cint(agstrTaniData(0,aglngIdx))) then %>
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value=<% = agstrTaniData(0,aglngIdx) %> selected><% = agstrTaniData(1,aglngIdx) %></option>";
		<% else %>
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value=<% = agstrTaniData(0,aglngIdx) %>><% = agstrTaniData(1,aglngIdx) %></option>";
		<% end if %>
	<% next %>
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "</select><input type=hidden name=hidTanTaniNm></td></tr>";
	//発注単位
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr height='24px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<font color='white'>発注単位</font></td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan=3>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<select size='1' name='selHaTani' style='HEIGHT: 20px; WIDTH: 160px'>";
	<% for aglngIdx = 0 to agintTaniCnt-1 %>
		<% if (cint(aglngHaTani) = cint(agstrTaniData(0,aglngIdx))) then %>
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value=<% = agstrTaniData(0,aglngIdx) %> selected><% = agstrTaniData(1,aglngIdx) %></option>";
		<% else %>
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value=<% = agstrTaniData(0,aglngIdx) %>><% = agstrTaniData(1,aglngIdx) %></option>";
		<% end if %>
	<% next %>
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "</select><input type=hidden name=hidHaTaniNm></td></tr>";
	//発注入数
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr height='24px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<font color='white'>発注入数</font></td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan=3>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input name='txtHacchu' maxlength='10' value='<%=agdblHacchuIrisu%>' size='13' style='text-align:right'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<img src='../../common/images/necessary.gif' WIDTH='41' HEIGHT='17'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "</td></tr>";
	//消費税区分
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr height='24px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<font color='white'>消費税区分</font></td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan=3>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<select size='1' name='selShohiKbn' style='HEIGHT: 20px; WIDTH: 160px'>";
	<% if (cint(aglngShohiKbn)=0) then %>
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='0' selected>外税</option>";
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='1'>内税</option>";
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='2'>非課税</option>";
	<% elseif (cint(aglngShohiKbn)=1) then %>
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='0'>外税</option>";
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='1' selected>内税</option>";
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='2'>非課税</option>";
	<% else %>
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='0'>外税</option>";
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='1'>内税</option>";
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='2' selected>非課税</option>";
	<% end if %>
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "</select><input type=hidden name=hidShohiKbnNm></td></tr>";
	//発注区分
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr height='24px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<font color='white'>発注区分</font></td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan=3>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<select size='1' name='selHacchuKbn' style='HEIGHT: 20px; WIDTH: 160px'>";
	<% if (cint(aglngHacchuKbn)=0) then %>
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='0' selected>通常</option>";
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='1'>二次店発注</option>";
	<% else %>
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='0'>通常</option>";
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='1' selected>二次店発注</option>";
	<% end if %>
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "</select><input type=hidden name=hidHacchuKbnNm></td></tr>";
	//物流区分
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr height='24px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<font color='white'>物流区分</font></td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan=3>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<select size='1' name='selButuKbn' style='HEIGHT: 20px; WIDTH: 160px'>";
	<% if (cint(aglngButuKbn)=0) then %>
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='0' selected>直送</option>";
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='1'>一括物流</option>";
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='2'>共同配送</option>";
	<% elseif (cint(aglngButuKbn) =1) then %>
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='0'>直送</option>";
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='1' selected>一括物流</option>";
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='2'>共同配送</option>";
	<% else %>
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='0'>直送</option>";
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='1'>一括物流</option>";
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='2' selected>共同配送</option>";
	<% end if %>
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "</select><input type=hidden name=hidButuKbnNm></td></tr>";
	//諸口区分
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr height='24px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<font color='white'>諸口区分</font></td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan=3>";
	<%if agintPhase = P_UKUPD or agintPhase = P_CKUPD or agintPhase = P_UGUPD then%>
		<% if (cint(agintSyokutiKbn)=0) then %>
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<font>　</font>";
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input type=hidden name=hidSyokutiKbnNm value='　'>";
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input type=hidden name=selSyokutiKbn value=0></td></tr>";
		<% else %>
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "諸口";
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input type=hidden name=hidSyokutiKbnNm value='諸口'>";
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input type=hidden name=selSyokutiKbn value=1></td></tr>";
		<% end if %>
	<%else%>
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<select size='1' name='selSyokutiKbn' style='HEIGHT: 20px; WIDTH: 160px'";
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "onchange='if (this.value==1){frmMeisai.selSoubahinKbn.selectedIndex=0;";
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "selSoubahinKbn.disabled=true;frmMeisai.hidSyokutiKbnNm.value=frmMeisai.hidSN.value;}else{selSoubahinKbn.disabled=false;frmMeisai.hidSyokutiKbnNm.value=frmMeisai.hidNN.value;}'>";
		<% if (cint(agintSyokutiKbn)=0) then %>
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='0' selected></option>";
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='1'>諸口</option>";
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "</select><input type=hidden name=hidSyokutiKbnNm value='　'></td></tr>";
		<% else %>
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='0'></option>";
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='1' selected>諸口</option>";
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "</select><input type=hidden name=hidSyokutiKbnNm value='諸口'></td></tr>";
		<% end if %>
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input type='hidden' value='諸口' name='hidSN'>"
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input type='hidden' value='　' name='hidNN'>"
	<%end if%>
	
	//相場品区分
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr height='24px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td width='25%'bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<font color='white'>相場品区分</font></td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan=3>";
	<% if (cint(agintSyokutiKbn)=0) then %>
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<select size='1' name='selSoubahinKbn' style='HEIGHT: 20px; WIDTH: 160px'>";
//chg sta Rev 11.1.17
		<% select case cint(agintSoubahinKbn) %>
		<% case 2 %>
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='0'></option>";
//			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='1'>相場品(通常)</option>";
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='2' selected>相場品</option>";
		<% case else %>
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='0' selected></option>";
//			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='1'>相場品(通常)</option>";
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='2'>相場品</option>";
		<% end select %>
	<%else%>
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<select size='1' name='selSoubahinKbn' style='HEIGHT: 20px; WIDTH: 160px' disabled>";
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='0' selected></option>";
//		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='1'>相場品(通常)</option>";
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='2'>相場品</option>";
//chg end Rev 11.1.17
	<%end if%>
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "</select><input type=hidden name=hidSoubahinKbnNm></td></tr></table>";

<% '追加 2001/06/28 by yamamura-------s %>
<% else %>

	//業者名称
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr height='24px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<font color='white'>業者名称</font></td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan=3>&nbsp;";
	<% for aglngIdx = 0 to agintGyoshaCnt-1 %>
		<% if (clng(agselGyoshaCd) = clng(agstrGyoshaData(0,aglngIdx))) then %>
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input type=hidden name=selGyosha value=<% = agstrGyoshaData(0,aglngIdx) %>><input type='hidden' name='hidGyoshaNm' value='<% = agstrGyoshaData(1,aglngIdx) %>'><% = agstrGyoshaData(1,aglngIdx) %></td></tr>";
		<%	exit for
		   end if %>
	<% next %>
	//業者食材コード
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr height='24px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<font color='white'>業者食材コード</font></td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan=3>&nbsp;<%=agstrGShokuCd%>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input name='txtGShokuCd' type='hidden' value='<%=agstrGShokuCd%>'></td></tr>";
	//業者食材名称
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr height='24px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<font color='white'>業者食材名称</font></td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan=3>&nbsp;<%=agstrGShokuNm%>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input name='txtGShokuNm' type='hidden' value='<%=agstrGShokuNm%>'></td></tr>";
	//業者食材カナ名称
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr height='24px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<font color='white'>業者食材カナ名称</font></td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan=3>&nbsp;<%=agstrGShokuNmK%>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input name='txtGShokuNmK' type='hidden' value='<%=agstrGShokuNmK%>'></td></tr>";
	//規格
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr height='24px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<font color='white'>規格</font></td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan=3>&nbsp;<%=agstrKikaku%>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input name='txtKikaku' type='hidden' value='<%=agstrKikaku%>'></td></tr>";
	//規格カナ名称
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr height='24px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<font color='white'>規格カナ名称</font></td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan=3>&nbsp;<%=agstrKikakuK%>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input name='txtKikakuK' type='hidden' value='<%=agstrKikakuK%>'></td></tr>";
	//取扱開始日
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr height='24px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<font color='white'>取扱開始日</font></td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan=3>&nbsp;<%=agstrToriFrom%>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input name='selToriFromYear' type='hidden' value='<%=left(agstrToriFrom,4)%>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input name='selToriFromMonth' type='hidden' value='<%=mid(agstrToriFrom,6,2)%>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input name='selToriFromDay' type='hidden' value='<%=right(agstrToriFrom,2)%>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input name='selToriFrom' type='hidden' value='<%=agstrToriFrom%>'></td></tr>";
	//取扱終了日
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr height='24px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<font color='white'>取扱終了日</font></td>";
<% if agstrToriTo="9999/99/99" then %>
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan=3>&nbsp;";
<% else %>
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan=3>&nbsp;<%=agstrToriTo%>";
<% end if %>
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input name='selToriToYear' type='hidden' value='<%=left(agstrToriTo,4)%>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input name='selToriToMonth' type='hidden' value='<%=mid(agstrToriTo,6,2)%>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input name='selToriToDay' type='hidden' value='<%=right(agstrToriTo,2)%>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input name='selToriTo' type='hidden' value='<%=agstrToriTo%>'></td></tr>";
	//新単価開始日 
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr height='24px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<font color='white'>新単価開始日</font></td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan=3>";
	<%if cint(left(agstrSTan,4)) = 9999 then%>
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input type=text maxlength=4 name='selSTanYear' style='HEIGHT: 20px; WIDTH: 45px; text-align:right' value='' onblur='afSetImage();'>";
	<%else%>
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input type=text maxlength=4 name='selSTanYear' style='HEIGHT: 20px; WIDTH: 45px; text-align:right' value='<%=cint(left(agstrSTan,4))%>' onblur='afSetImage();'>";
	<%end if%>
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "年";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<select size='1' name='selSTanMonth' style='HEIGHT: 20px; WIDTH: 40px' onchange='afSetImage();'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='99' <% if (agintPhase = 2) then %> selected <% end if %>>　</option>";
	<% for aglngIdx = 1 to 12 %>
		<% if (cint(aglngIdx) = cint(mid(agstrSTan,6,2))) then %>
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='<%=aglngIdx%>' selected><%=aglngIdx%></option>";
		<% else %>
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='<%=aglngIdx%>'><%=aglngIdx%></option>";
		<% end if %>
	<% next %>
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "</select>月";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<select size='1' name='selSTanDay' style='HEIGHT: 20px; WIDTH: 40px' onchange='afSetImage();'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='99' <% if (agintPhase = 2) then %> selected <% end if %>>　</option>";
	<% for aglngIdx = 1 to 31 %>
		<% if (cint(aglngIdx) = cint(right(agstrSTan,2))) then %>
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='<%=aglngIdx%>' selected><%=aglngIdx%></option>";
		<% else %>
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='<%=aglngIdx%>'><%=aglngIdx%></option>";
		<% end if %>
	<% next %>
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "</select>日";

	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input name='selSTan' type='hidden' value='<%=agstrSTan%>'></td></tr>";

	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr height='24px'>";
	
	//本部単価
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<font color='white'>本部単価</font></td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input name='txtHTanka' maxlength='10' value='<%=agdblHTanka%>'	size='13' style='text-align:right' onBlur='asDataMove3();'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<img src='../../common/images/necessary.gif' WIDTH='41' HEIGHT='17'></td>";
	//店舗単価
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<font color='white'>店舗単価</font></td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input name='txtTTanka' maxlength='10' value='<%=agdblTTanka%>'	size='13' style='text-align:right'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<img src='../../common/images/necessary.gif' WIDTH='41' HEIGHT='17'></td></tr>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr height='24px'>";
	//本部新単価
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<font color='white'>本部新単価</font></td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>'>";
	<%if agdblHSTanka = 0 or agdblHSTanka = "" then%>
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input name='txtHSTanka' maxlength='10' value='<%=agdblHSTanka%>' size='13' style='text-align:right' onBlur='asDataMove4();'>";
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<a id='HSbaika'></a></td>";
	<%else%>
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input name='txtHSTanka' maxlength='10' value='<%=agdblHSTanka%>' size='13' style='text-align:right' onBlur='asDataMove4();'>";
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<a id='HSbaika'><img src='../../common/images/necessary.gif' WIDTH='41' HEIGHT='17'></a></td>";
	<%end if%>
	//店舗新単価
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<font color='white'>店舗新単価</font></td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>'>";
	<%'if txtTSTanka = 0 or txtTSTanka = "" then%>
	<%if agdblTSTanka = 0 or agdblTSTanka = "" then%>
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input name='txtTSTanka' maxlength='10' value='<%=agdblTSTanka%>' size='13' style='text-align:right'>";
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<a id='TSbaika'></a>";
	<%else%>
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input name='txtTSTanka' maxlength='10' value='<%=agdblTSTanka%>' size='13' style='text-align:right'>";
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<a id='TSbaika'><img src='../../common/images/necessary.gif' WIDTH='41' HEIGHT='17'></a>";
	<%end if%>
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "</td></tr>";
		//単価単位
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr height='24px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<font color='white'>単価単位</font></td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan=3>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<select size='1' name='selTanTani' style='HEIGHT: 20px; WIDTH: 160px'>";
	<% for aglngIdx = 0 to agintTaniCnt-1 %>
		<% if (cint(aglngTanTani) = cint(agstrTaniData(0,aglngIdx))) then %>
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value=<% = agstrTaniData(0,aglngIdx) %> selected><% = agstrTaniData(1,aglngIdx) %></option>";
		<% else %>
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value=<% = agstrTaniData(0,aglngIdx) %>><% = agstrTaniData(1,aglngIdx) %></option>";
		<% end if %>
	<% next %>
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "</select><input type=hidden name=hidTanTaniNm></td></tr>";
	//発注単位
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr height='24px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<font color='white'>発注単位</font></td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan=3>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<select size='1' name='selHaTani' style='HEIGHT: 20px; WIDTH: 160px'>";
	<% for aglngIdx = 0 to agintTaniCnt-1 %>
		<% if (cint(aglngHaTani) = cint(agstrTaniData(0,aglngIdx))) then %>
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value=<% = agstrTaniData(0,aglngIdx) %> selected><% = agstrTaniData(1,aglngIdx) %></option>";
		<% else %>
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value=<% = agstrTaniData(0,aglngIdx) %>><% = agstrTaniData(1,aglngIdx) %></option>";
		<% end if %>
	<% next %>
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "</select><input type=hidden name=hidHaTaniNm></td></tr>";
	//発注入数
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr height='24px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<font color='white'>発注入数</font></td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan=3>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input name='txtHacchu' maxlength='10' value='<%=agdblHacchuIrisu%>' size='13' style='text-align:right'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<img src='../../common/images/necessary.gif' WIDTH='41' HEIGHT='17'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "</td></tr>";
	//消費税区分
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr height='24px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<font color='white'>消費税区分</font></td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan=3>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<select size='1' name='selShohiKbn' style='HEIGHT: 20px; WIDTH: 160px'>";
	<% if (cint(aglngShohiKbn)=0) then %>
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='0' selected>外税</option>";
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='1'>内税</option>";
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='2'>非課税</option>";
	<% elseif (cint(aglngShohiKbn)=1) then %>
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='0'>外税</option>";
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='1' selected>内税</option>";
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='2'>非課税</option>";
	<% else %>
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='0'>外税</option>";
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='1'>内税</option>";
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='2' selected>非課税</option>";
	<% end if %>
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "</select><input type=hidden name=hidShohiKbnNm></td></tr>";
	//発注区分
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr height='24px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<font color='white'>発注区分</font></td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan=3>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<select size='1' name='selHacchuKbn' style='HEIGHT: 20px; WIDTH: 160px'>";
	<% if (cint(aglngHacchuKbn)=0) then %>
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='0' selected>通常</option>";
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='1'>二次店発注</option>";
	<% else %>
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='0'>通常</option>";
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='1' selected>二次店発注</option>";
	<% end if %>
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "</select><input type=hidden name=hidHacchuKbnNm></td></tr>";
	//物流区分
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr height='24px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<font color='white'>物流区分</font></td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan=3>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<select size='1' name='selButuKbn' style='HEIGHT: 20px; WIDTH: 160px'>";
	<% if (cint(aglngButuKbn)=0) then %>
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='0' selected>直送</option>";
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='1'>一括物流</option>";
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='2'>共同配送</option>";
	<% elseif (cint(aglngButuKbn) =1) then %>
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='0'>直送</option>";
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='1' selected>一括物流</option>";
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='2'>共同配送</option>";
	<% else %>
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='0'>直送</option>";
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='1'>一括物流</option>";
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='2' selected>共同配送</option>";
	<% end if %>
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "</select><input type=hidden name=hidButuKbnNm></td></tr>";
	//諸口区分
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr height='24px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<font color='white'>諸口区分</font></td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan=3>&nbsp;";
	<%if (cint(agintSyokutiKbn)=0) then %>
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<font color='black'>　</font>";
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input type=hidden name=hidSyokutiKbnNm value='　'>";
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input type=hidden name=selSyokutiKbn value=0></td></tr>";
	<% else %>
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<font color='black'>諸口</font>";
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input type=hidden name=hidSyokutiKbnNm value='諸口'>";
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<input type=hidden name=selSyokutiKbn value=1></td></tr>";
	<% end if %>
	//相場品区分
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<tr height='24px'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td width='25%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<font color='white'>相場品区分</font></td>";
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan=3>";
	<% if (cint(agintSyokutiKbn)=0) then %>
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<select size='1' name='selSoubahinKbn' style='HEIGHT: 20px; WIDTH: 160px'>";
		<% select case cint(agintSoubahinKbn) %>
		<% case 0 %>
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='0' selected></option>";
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='1'>相場品(通常)</option>";
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='2'>相場品</option>";
		<% case 1 %>
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='0'></option>";
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='1' selected>相場品(通常)</option>";
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='2'>相場品</option>";
		<% case 2 %>
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='0'></option>";
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='1'>相場品(通常)</option>";
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='2' selected>相場品</option>";
		<% case else %>
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='0' selected></option>";
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='1'>相場品(通常)</option>";
			agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='2'>相場品</option>";
		<% end select %>
	<%else%>
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<select size='1' name='selSoubahinKbn' style='HEIGHT: 20px; WIDTH: 160px' disabled>";
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='0' selected></option>";
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='1'>相場品(通常)</option>";
		agstrHTML_Gyosya=agstrHTML_Gyosya+ "<option value='2'>相場品</option>";
	<%end if%>
	agstrHTML_Gyosya=agstrHTML_Gyosya+ "</select><input type=hidden name=hidSoubahinKbnNm></td></tr></table>";
<% '追加 2001/06/28 by yamamura-------e %>

<% end if %>
<% '追加 2005/02/18 by motono-------a %>
function ajFuriInner()
{
	if (frmMeisai.NewHurikaeDtY.value!=""||frmMeisai.NewHurikaeDtM.value!="99"||frmMeisai.NewHurikaeDtD.value!="99"){
		NewHurikae.innerHTML="<img src='../../common/images/necessary.gif' WIDTH=41 HEIGHT=17>"}
	else{
		NewHurikae.innerHTML=""}
		
}
<% '追加 2005/02/18 by motono-------e %>
//-->
</script>
<%
end sub
%>

<%
function afSetNoselect(apstrValue)
'************************************************************************
'*  関数名　　: function afSetNoselect() 
'*  機能概要　: 
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　	 : 2001/03/16 Ver 001 版数を001とする  by 大谷
'************************************************************************

	if (apstrValue = "NOSELECT") then
		afSetNoselect = 0
	else
		afSetNoselect = apstrValue
	end if

End function
%>

<%
Sub asGyosyaOnlyHTML
'************************************************************************
'*  関数名　　: Sub asGyosyaOnlyHTML() 
'*  機能概要　: 業者食材登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/06/27 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrEnable
Dim apintTikuCnt		'地区数
Dim apstrTikuData()		'地区ﾃﾞｰﾀ
Dim apintTenpoCnt		'店舗数
Dim apstrTenpoData()	'店舗ﾃﾞｰﾀ
Dim apintResultFlg		'検索結果
Dim apintindex
Dim xTemp()
Dim xTempCnt
Dim apstrTiku
Dim apstrTenpo
Dim apXphase

	'地区ﾃﾞｰﾀ取得
	xStr = "SELECT 地区CD,地区名称 FROM M_地区 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd 
	apintResultFlg = cfMkArraySearchData(xStr,apintTikuCnt,apstrTikuData,True)
	select case agintResultFlg
	case SQL_NG
	'Dbエラー時処理
	    call csOutputLogTxt(err.number & err.Description, "asGyosyaOnlyHTML(meisai.asp)【SQL】" & xStr , "Error","gmf470")
		call asDisplayMsg(99,0)
		exit sub
	end select
	
	if Request("selTikuList") = "" then
		xStr = "select 地区CD from M_食材地区単価 inner join M_業者企業食材 on "
		xStr = xStr & "M_食材地区単価.企業CD = M_業者企業食材.企業CD "
		xStr = xStr & "and M_食材地区単価.企業食材CD = M_業者企業食材.企業食材CD "
		xStr = xStr & "and (M_食材地区単価.旧食材ID = M_業者企業食材.食材ID "
		xStr = xStr & "or M_食材地区単価.新食材ID = M_業者企業食材.食材ID) "
		xStr = xStr & "where M_業者企業食材.企業CD = " & aglngKigyoCd & " "
		xStr = xStr & "and M_業者企業食材.企業食材CD = '" & agstrKShokuCd & "' "
		xStr = xStr & "and M_業者企業食材.業者食材CD = '" & agstrGShokuCd & "'"
		select case cfMkArraySearchData(xStr,xTempCnt,xTemp,True)
		case SQL_SUCCESS
			apstrTiku = xTemp(0,0)
			for apintindex = 1 to ubound(xTemp,2)
				apstrTiku = apstrTiku & "," & xTemp(0,apintindex)
			next		
		case SQL_NG
		'Dbエラー時処理
		    call csOutputLogTxt(err.number & err.Description, "asGyosyaOnlyHTML(meisai.asp)【SQL】" & xStr , "Error","gmf470")
			call asDisplayMsg(99,0)
			exit sub
		end select
	else
		apstrTiku = Request("selTikuList")
	end if
	
	'店舗ﾃﾞｰﾀ取得
	xStr = "SELECT 店舗CD,店舗名称 FROM M_店舗 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd
	apintResultFlg = cfMkArraySearchData(xStr,apintTenpoCnt,apstrTenpoData,True)
	select case agintResultFlg
	case SQL_NG
	'Dbエラー時処理
	    call csOutputLogTxt(err.number & err.Description, "asGyosyaOnlyHTML(meisai.asp)【SQL】" & xStr , "Error","gmf470")
		call asDisplayMsg(99,0)
		exit sub
	end select
	
	if Request("selTenpoList") = "" then
		xStr = "select 店舗CD from M_食材店舗単価 inner join M_業者企業食材 on "
		xStr = xStr & "M_食材店舗単価.企業CD = M_業者企業食材.企業CD "
		xStr = xStr & "and M_食材店舗単価.企業食材CD = M_業者企業食材.企業食材CD "
		xStr = xStr & "and (M_食材店舗単価.旧食材ID = M_業者企業食材.食材ID "
		xStr = xStr & "or M_食材店舗単価.新食材ID = M_業者企業食材.食材ID) "
		xStr = xStr & "where M_業者企業食材.企業CD = " & aglngKigyoCd & " "
		xStr = xStr & "and M_業者企業食材.企業食材CD = '" & agstrKShokuCd & "' "
		xStr = xStr & "and M_業者企業食材.業者食材CD = '" & agstrGShokuCd & "'"
		select case cfMkArraySearchData(xStr,xTempCnt,xTemp,True)
		case SQL_SUCCESS
			apstrTenpo = xTemp(0,0)
			for apintindex = 1 to ubound(xTemp,2)
				apstrTenpo = apstrTenpo & "," & xTemp(0,apintindex)
			next		
		case SQL_NG
		'Dbエラー時処理
		    call csOutputLogTxt(err.number & err.Description, "asGyosyaOnlyHTML(meisai.asp)【SQL】" & xStr , "Error","gmf470")
			call asDisplayMsg(99,0)
			exit sub
		end select
	else
		apstrTenpo = Request("selTenpoList")
	end if
	
	'HTML作成
	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if	
	
	if request("hidXphase") = "" then
		apXphase = agintPhase
	else
		apXphase = request("hidXphase")
	end if
%>

<body OnLoad="afInfoSet(3);
	afChangeTenpoTankaKbn(<%=aglngTenpoTankaKbn%>,0);afChangeTenpoTankaKbn(<%=aglngShinTenpoTankaKbn%>,1);
	if(selHonbu.innerHTML != ''){afChangeHurikaeTankaKbn(<%=aglngHurikaeKbn%>,0);afChangeHurikaeTankaKbn(<%=aglngNewHurikaeKbn%>,1);}
	csChgSecondListValue(frmMeisai.selHaisoPattern,frmMeisai.selGyosha.selectedIndex,<%= aglngHaisoPatternCd%>,
	false,false,valHaisoPattern,txtHaisoPattern,cntHaisoPattern);">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">			
		<form action="kakunin.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
			<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
			<tr align="center">
				<td>
					<input type="button" value="更新" name="txt" style="HEIGHT: 25px; WIDTH: 100px" onclick="frmMeisai.hidPhase.value=9;
							 if (afChkShinki()){afSetData();frmMeisai.hidPhase.value=<%=P_GUPD%>;frmMeisai.submit();}"></td>
				<td>
					<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 100px" name="button2" 
					onclick="afSetData();frmMeisai.hidPhase.value=<%=P_GDEL%>;frmMeisai.submit();" <%=apstrEnable%>></td>
				<td>
					<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 100px" name="reset1"
					onclick="reset();afInfoSet(3);">
					</td></tr>
			</table>

			<table WIDTH="600px"  ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<!--企業食材コード-->
			<tr height="24px">
				<td width="25%" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">企業食材コード</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"><%=agstrKShokuCd%>
					<input type="hidden" name="txtKShokuCd" value="<%=agstrKShokuCd%>"></td></tr>				
			<!--企業食材名称-->
			<tr height="24px">
				<td  width="25%" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">企業食材名称</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"><%=agstrKShokuNm%>
					<input name="txtKShokuNm" type="hidden" value="<%=agstrKShokuNm%>"></td></tr>
			<!--企業食材カナ名称-->
			<tr height="24px">
				<td width="25%" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">企業食材カナ名称</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"><%=agstrKShokuNmK%>
					<input name="txtKShokuNmK" type="hidden" value="<%=agstrKShokuNmK%>"></td></tr>
					<input type="hidden" name="selDai"			value="<%=aglngDaiCd%>">
					<input type="hidden" name="selChu"			value="<%=aglngChuCd%>">
			</table>

	<!--本部情報-->
	<font id="selHonbu"></font>
	<!--業者情報 / 半製品情報-->
	<font id="selInfo"></font>
			
	<%'if agintPhase <> P_DGDSP then %>		
			<p>
			<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
			<tr align="center">
				<td>
					<input type="button" value="更新" name="txt" style="HEIGHT: 25px; WIDTH: 100px" onclick="frmMeisai.hidPhase.value=9;
							 if (afChkShinki()){afSetData();frmMeisai.hidPhase.value=<%=P_GUPD%>;frmMeisai.submit();}"></td>
				<td>
					<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 100px" name="button2" 
					onclick="afSetData();frmMeisai.hidPhase.value=<%=P_GDEL%>;frmMeisai.submit();" <%=apstrEnable%>></td>
				<td>
					<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 100px" name="reset1"
					onclick="reset();afInfoSet(3);">
					</td></tr>
			</table>
				
			<!--隠し項目-->
			<input type="hidden" name="hidPhase">
			<input type="hidden" name="hidXphase" value="<%=apXphase%>">
			<input type="hidden" name="hidShokuzaiID"	value="<%=aglngShokuzaiID%>">

			<% call asHiddenHTML %>
	<%' end if %>
				
		</form></td></tr>
	</table>
</body>
</html> 

<%
End sub
%>

<%
Sub asGyosyaHTML
'************************************************************************
'*  関数名　　: Sub asGyosyaHTML() 
'*  機能概要　: 業者食材登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/06/27 Ver 001 版数を001とする  by 山村
'*			  : 2010/08/02 Rev 10.8.2 PB/NB区分を追加　by 神田
'*            : Rev 14.6.17 項目『商品情報管理区分』メンテナンスを可能とする by 森川
'************************************************************************
Dim apstrEnable
Dim apintTikuCnt		'地区数
Dim apstrTikuData()		'地区ﾃﾞｰﾀ
Dim apintTenpoCnt		'店舗数
Dim apstrTenpoData()	'店舗ﾃﾞｰﾀ
Dim apintResultFlg		'検索結果
Dim apstrHanseihinNM
Dim apstrShiireNM
Dim apstrDaibunruiNM
Dim apstrCyubunruiNM
Dim apstrHaisoNM
Dim apstrCyoriNM
Dim apstrKeihiNM
Dim apstrTanabanNM
Dim Temp

Dim apstrPbNbNM
Dim xLossNm
Dim xShohinInfoNm   '商品情報管理区分ラベル

	if request("hidProgID") = "GMF430" then
		if aglngHanseihin = "0" then
			apstrHanseihinNM = "食材"
		else
			apstrHanseihinNM = "半製品"
		end if
		
		if aglngDaiCd = "0" then
			apstrDaibunruiNM = "選択なし"
		else 
			xStr = "select 大分類名称 from M_大分類 where 企業CD = " & aglngKigyoCd & " and 大分類CD = " & aglngDaiCd
			select case cfGetSearchData(xStr,apstrDaibunruiNM,true)
			case SQL_NG
			'Dbエラー時処理
			    call csOutputLogTxt(err.number & err.Description, "asGyosyaHTML(meisai.asp)【SQL】" & xStr , "Error","gmf470")
				call asDisplayMsg(99,0)
				exit sub
			end select
		end if
		
		if aglngChuCd = "0" then
			apstrCyubunruiNM = "選択なし"
		else 
			xStr = "select 中分類名称 from M_中分類 where 企業CD = " & aglngKigyoCd & " and 大分類CD = " & aglngDaiCd & " and 中分類CD = " & aglngChuCd
			select case cfGetSearchData(xStr,apstrCyubunruiNM,true)
			case SQL_NG
			'Dbエラー時処理
				call csOutputLogTxt(err.number & err.Description, "asGyosyaHTML(meisai.asp)【SQL】" & xStr , "Error","gmf470")
				call asDisplayMsg(99,0)
				exit sub
			end select
		end if
		
		if aglngHaisoCd = "0" then
			if aglngHaisoKbn = "0" then
				apstrHaisoNM = "選択なし"
			else
				apstrHaisoNM = "配送部門(店舗設定)"
			end if
		else 
			xStr = "select 店舗名称 from M_店舗 where 企業CD = " & aglngKigyoCd & " and 店舗区分 = 2 and 店舗CD = " & aglngHaisoCd
			select case cfGetSearchData(xStr,apstrHaisoNM,true)
			case SQL_NG
			'Dbエラー時処理
				call csOutputLogTxt(err.number & err.Description, "asGyosyaHTML(meisai.asp)【SQL】" & xStr , "Error","gmf470")
				call asDisplayMsg(99,0)
				exit sub
			end select
		end if
		
		xStr = "select 単位名称 from M_単位 where 単位CD = " & aglngChotani
		select case cfGetSearchData(xStr,apstrCyoriNM,true)
		case SQL_NG
		'Dbエラー時処理
			call csOutputLogTxt(err.number & err.Description, "asGyosyaHTML(meisai.asp)【SQL】" & xStr , "Error","gmf470")
			call asDisplayMsg(99,0)
			exit sub
		end select
		
		if aglngShiireKbn = "0" then
			apstrShiireNM = "仕入"
		else
			apstrShiireNM = "本部出庫"
		end if
	
		if aglngKeihiKbn = "0" then
			apstrKeihiNM = "仕入"
		else
			apstrKeihiNM = "消耗品"
		end if
		
		if aglngTana = "0" then
			apstrTanabanNM = "選択なし"
		else
			xStr = "select 棚番名称 from M_棚番 where 企業CD = " & aglngKigyoCd & " and 棚番CD = " & aglngTana
			select case cfGetSearchData(xStr,apstrTanabanNM,true)
			case SQL_NG
			'Dbエラー時処理
				call csOutputLogTxt(err.number & err.Description, "asGyosyaHTML(meisai.asp)【SQL】" & xStr , "Error","gmf470")
				call asDisplayMsg(99,0)
				exit sub
			end select
		end if
		
		'---Rev 10.8.2-------s
		if agstrPbNbKbn = "1" then
			apstrPbNbNM = "NB商品"
		else
			apstrPbNbNM = "PB商品"
		end if
		'---Rev 10.8.2-------e
		
	else
		apstrHanseihinNM = Request("hidHanseihinNm")
		apstrDaibunruiNM = Request("hidDaiNm")
		apstrCyubunruiNM = Request("hidChuNm")
		apstrHaisoNM = Request("hidHaisoNm")
		apstrCyoriNM = Request("hidChoTaniNm")
		apstrShiireNM = Request("hidShiireKbnNm")
		apstrKeihiNM = Request("hidKeihiKbnNm")
		apstrTanabanNM = Request("hidTanaNm")
		'---Rev 10.8.2-------s
		apstrPbNbNM = Request("hidPbNbKbnNm")
		'---Rev 10.8.2-------e
		apintTokusyuFlg = Request("hidTokusyuFlg")
		apstrJisyakanri = Request("hidJisyakanri")
	end if
	'地区ﾃﾞｰﾀ取得
	xStr = "SELECT 地区CD,地区名称 FROM M_地区 WHERE 企業CD = " & aglngKigyoCd
	apintResultFlg = cfMkArraySearchData(xStr,apintTikuCnt,apstrTikuData,True)
	select case agintResultFlg
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number & err.Description, "asGyosyaHTML(meisai.asp)【SQL】" & xStr , "Error","gmf470")
		call asDisplayMsg(99,0)
		exit sub
	end select

	'店舗ﾃﾞｰﾀ取得
	xStr = "SELECT 店舗CD,店舗名称 FROM M_店舗 WHERE 企業CD = " & aglngKigyoCd
	apintResultFlg = cfMkArraySearchData(xStr,apintTenpoCnt,apstrTenpoData,True)
	select case agintResultFlg
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number & err.Description, "asGyosyaHTML(meisai.asp)【SQL】" & xStr , "Error","gmf470")
		call asDisplayMsg(99,0)
		exit sub
	end select

	'HTML作成
	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if

%>

<body OnLoad="afInfoSet(<%= aglngHaisoPatternCd%>);">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">			
		<form action="kakunin.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	
			<p>
			<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
			<tr align="center">
				<td>
					<input type="button" value="登録" name="txt" style="HEIGHT: 25px; WIDTH: 100px" onclick="frmMeisai.hidPhase.value=9;
							 if (afChkShinki()){afSetData();frmMeisai.hidPhase.value=<%=P_GADD%>;frmMeisai.submit();}"></td>
				<td>
					<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 100px" name="reset1"
					onclick="reset();afInfoSet(<%= aglngHaisoPatternCd%>);">
					</td></tr>
			</table>

			<table WIDTH="600px"  ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<!--企業食材コード-->
			<tr height="24px">
				<td width="25%" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">企業食材コード</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"><%=agstrKShokuCd%>
					<input type="hidden" name="txtKShokuCd" value="<%=agstrKShokuCd%>"></td></tr>				
			<!--企業食材名称-->
			<tr height="24px">
				<td  width="25%" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">企業食材名称</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"><%=agstrKShokuNm%>
					<input name="txtKShokuNm" type="hidden" value="<%=agstrKShokuNm%>"></td></tr>
			<!--企業食材カナ名称-->
			<tr height="24px">
				<td width="25%" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">企業食材カナ名称</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"><%=agstrKShokuNmK%>
					<input name="txtKShokuNmK" type="hidden" value="<%=agstrKShokuNmK%>"></td></tr>
			<!--半製品区分-->
			<tr height="24px">
				<td width="25%" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">半製品区分</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"><%=apstrHanseihinNM%>
					<input name="selHanseihin" type="hidden" value="<%=aglngHanseihin%>"></td></tr>
			<!--大分類-->
			<tr height="24px">
				<td width="25%" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">大分類</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"><%=apstrDaibunruiNM%>
					<input name="selDai" type="hidden" value="<%=aglngDaiCd%>"></td></tr>
			<!--中分類-->
			<tr height="24px">
				<td width="25%" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">中分類</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"><%=apstrCyubunruiNM%>
					<input name="selChu" type="hidden" value="<%=aglngChuCd%>"></td></tr>
			<!--配送部門-->
			<tr height="24px">
				<td width="25%" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">配送部門</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"><%=apstrHaisoNM%>
					<input name="selHaiso" type="hidden" value="<%=aglngHaisoCd%>"></td></tr>
			<!--調理単位-->
			<tr height="24px">
				<td width="25%" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">調理単位</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"><%=apstrCyoriNM%>
					<input name="selChoTani" type="hidden" value="<%=aglngChotani%>"></td></tr>
			<!--調理倍率-->
			<tr height="24px">
				<td width="25%" align="left" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">調理倍率</font></td>
				<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>"><% = agdblChoritu %>
					<input type="hidden" name="txtChoritu" value="<% = agdblChoritu %>"></td></tr>
			<!--廃棄率-->
			<tr height="24px">
				<td width="25%" align="left" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">廃棄率</font></td>
				<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>"><% = agdblHaiki %>
					<input type="hidden" name="txtHaiki" value="<% = agdblHaiki %>"></td></tr>
			<!--仕入区分-->
			<tr height="24px">
				<td width="25%" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">仕入区分</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"><%=apstrShiireNM%>
					<input name="selShiireKbn" type="hidden" value="<%=aglngShiireKbn%>"></td></tr>
			<!--経費区分-->
			<tr height="24px">
				<td width="25%" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">経費区分</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"><%=apstrKeihiNM%>
					<input name="selKeihiKbn" type="hidden" value="<%=aglngKeihiKbn%>"></td></tr>
			<!--商品情報管理区分-->
        <%if apintShohinInfoKanriDispFlg = "1" Then
            If agintShohinInfoKanriKbn = "1" Then
                xShohinInfoNm = "対象外"
            Else
                xShohinInfoNm = "対象"
            End If
        %>
            <tr height="24px">
				<td  width="25%" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">商品情報管理区分</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"><%=xShohinInfoNm%>
					<input name="rdoShohinInfoKanriKbn" type="hidden" value="<%=agintShohinInfoKanriKbn%>"></td></tr>	
        
        <%end if %>
			
			<!--棚番-->
			<tr height="24px">
				<td width="25%" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">棚番</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"><%=apstrTanabanNM%>
					<input name="selTana" type="hidden" value="<%=aglngTana%>"></td></tr>
<%'---Rev 10.8.2--------s%>					
			<!--PB/NB区分-->
			<tr height="24px">
				<td width="25%" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">PB/NB区分</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"><%=apstrPbNbNM%>
					<input name="selPbNbKbn" type="hidden" value="<%=agstrPbNbKbn%>"></td></tr>
<%'---Rev 10.8.2--------e%>	
<%'---Rev 13.2.7--------s%>	
			<!--自社管理項目-->
		<%if (apintTokusyuFlg = 1 or apintTokusyuFlg = 2) then%>
			<tr height="24px">
				<td  width="25%" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">自社管理項目</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"><%=agstrJisyakanri%>
					<input name="txtJisyakanri" type="hidden" value="<%=agstrJisyakanri%>"></td></tr>	
		<% end if %>			
			
			
<%'---Rev 13.2.7--------e%>	
<%'---Rev 13.6.6---------s%>
			<!--ロス管理対象区分-->
		<%if (apintTokusyuFlg = 2) then
			select case apintLossKbn
			case "0"
				xLossNm = "対象外"
			case "1"
				xLossNm = "対象(棚ロス、廃棄ロス)"
			case "2"
				xLossNm = "対象(廃棄ロスのみ)"
			end select		
		
		%>
			<tr height="24px">
				<td  width="25%" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ロス管理対象区分</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"><%=xLossNm%>
					<input name="rdoLossKbn" type="hidden" value="<%=apintLossKbn%>"></td></tr>	
		<% end if %>			
			
			
<%'---Rev 13.6.6---------e%>
	</table>

	<!--本部情報-->
	<font id="selHonbu"></font>
		
	<!--業者情報 / 半製品情報-->
	<font id="selInfo"></font>
	<%if request("hidProgID") <> "GMF430" then%>
			<table WIDTH="600px"  ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr height="24px">
				<td width="100%" align=center colspan=2 bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">地区・店舗設定</font></td></tr>
			<!--地区選択-->
			<tr>
				<td width="25%" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">地区選択</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
					<select size="3" id="TikuList" name="selTikuList" style="WIDTH: 75%" multiple>
				<%
					call csMakeList2(apstrTikuData,0,1,Request("selTikuList"),false,apintTikuCnt)
				%>						
				</td></tr>	
			<!--店舗選択-->
			<tr >
				<td width="25%" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗選択</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
					<select size="3" id="TenpoList" name="selTenpoList" style="WIDTH: 75%" multiple>
				<%
					call csMakeList2(apstrTenpoData,0,1,Request("selTenpoList"),false,apintTenpoCnt)
				%>						
				</td></tr>				
			</table>
	<%end if%>
			<p>
			<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
			<tr align="center">
				<td>
					<input type="button" value="登録" name="txt" style="HEIGHT: 25px; WIDTH: 100px" onclick="frmMeisai.hidPhase.value=9;
							 if (afChkShinki()){afSetData();frmMeisai.hidPhase.value=<%=P_GADD%>;frmMeisai.submit();}"></td>
				<td>
					<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 100px" name="reset1"
					onclick="reset();afInfoSet(<%= aglngHaisoPatternCd%>);">
					</td></tr>
			</table>
				
			<!--隠し項目-->
			<input type="hidden" name="hidPhase">
	<%if request("hidProgID") = "GMF430" then%>
		<!--共通情報-->
		<input type="hidden" name="hidKigyoCd" value="<%=aglngKigyoCd%>">
		<input type="hidden" name="hidInfoPtn" value="<%=aglngInfoPtn%>">
		<input type="hidden" name="hidProgId"  value="<%=agstrProgId%>">
					
		<input type="hidden" name="hidHanseihinNm" value="<%=apstrHanseihinNM%>">
		<input type="hidden" name="hidDaiNm" value="<%=apstrDaibunruiNM%>">
		<input type="hidden" name="hidChuNm" value="<%=apstrCyubunruiNM%>">
		<input type="hidden" name="hidHaisoNm" value="<%=apstrHaisoNM%>">
		<input type="hidden" name="hidChoTaniNm" value="<%=apstrCyoriNM%>">
		<input type="hidden" name="hidShiireKbnNm" value="<%=apstrShiireNM%>">
		<input type="hidden" name="hidKeihiKbnNm" value="<%=apstrKeihiNM%>">
		<input type="hidden" name="hidTanaNm" value="<%=apstrTanabanNM%>">
		<%'---Rev 10.8.2-------s%>
		<input type="hidden" name="hidPbNbKbnNm" value="<%=apstrPbNbNM%>">
		<%'---Rev 10.8.2-------e%>
		<%'---Rev 13.2.7-------s%>
		<input type="hidden" name="hidTokusyuFlg"	value="<%=apintTokusyuFlg%>">
		<input type="hidden" name="hidJisyakanri" value="<%=agstrJisyakanri%>">
		<%'---Rev 13.2.7-------e%>
		
		<input type="hidden" name="hidTenpoTankaKbn" value="<%= Request("rdTenpoTankaKbn")%>">
		<input type="hidden" name="hidShinTenpoTankaKbn" value="<%= Request("rdShinTenpoTankaKbn")%>">
		<input type="hidden" name="hidHaisoPatternNm" value="">
		<INPUT type="hidden" name="hidHaisoKbn" value="<%=aglngHaisoKbn%>">
		<input type="hidden" name="hidShohinInfoKanriDispFlg"	value="<%=apintShohinInfoKanriDispFlg%>">
	<%else%>
			<% call asHiddenHTML %>
	<%end if%>
			<p>
		</form></td></tr>
	</table>
</body>
</html> 

<%
End sub
%>

<%
Sub asClearData()
'************************************************************************
'*  関数名　　: Sub asClearData() 
'*  機能概要　: データクリア
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/06/27 Ver 001 版数を001とする  by 山村
'*　　　　　　: 2011/01/17 Rev 11.1.17 業者取扱開始日・終了日を追加　by 神田
'************************************************************************

	agselGyoshaCd	= 0					'業者コード
	agstrGShokuCd	= ""				'業者食材コード
	agstrGShokuNm	= agstrKShokuNm		'業者食材名称
	agstrGShokuNmK	= agstrKShokuNmK	'業者食材カナ名称
	agstrKikaku		= ""				'規格
	agstrKikakuK	= ""				'規格カナ名称
	
	agstrToriFrom	= cfFormatDate(agintYear,agintMonth,agintDate)	'取扱開始日
	agstrToriTo		= "9999/99/99"	'取扱終了日
'add sta Rev 11.1.17
	apstrGToriFrom	= cfFormatDate(agintYear,agintMonth,agintDate)	'業者取扱開始日
	apstrGToriTo	= "9999/99/99"	'業者取扱終了日
'add end Rev 11.1.17
	agstrSTan = "9999/99/99"	'新単価開始日
	agdblHTanka		= "0.00"	'本部単価
	agdblTTanka		= "0.00"	'店舗単価
	agdblHSTanka	= "0.00"	'本部新単価
	agdblTSTanka	= "0.00"	'店舗新単価
	aglngTanTani	= 0			'単価単位
	aglngHaTani		= 0			'発注単位
	agdblHacchuIrisu = "1.000"	'発注入数
	aglngShohiKbn	= 0			'消費税区分
	aglngHacchuKbn	= 0			'発注区分
	aglngButuKbn	= 0			'物流区分
	agintSyokutiKbn	= 0			'諸口区分
	agintSoubahinKbn= 0			'相場品区分
	agintSinShiire  = 1
end sub
%>

<%
Sub csMakeList2(ByVal apvalTblData(), _
				ByVal apintValIdx,ByVal apintDispIdx, _
				ByVal apstrSelValue,ByVal apbolNoSelect, _
				ByVal apintRecCnt)
'************************************************************************
'*  関数名　　: Sub csMakeList()
'*  機能概要　: リストボックス作成関数
'*  引数　　　: ByVal apvalTblData()	リストボックス格納配列名	
'*  　　　　　: ByVal apintValIdx		リストボックスVALUE値テーブル指定添え字
'*  　　　　　: ByVal apintDispIdx		リストボックス表示項目テーブル添え字
'*  　　　　　: ByVal apstrSelValue		リストボックス初期選択行VALUE値
'*  　　　　　: ByVal apbolNoSelect		TRUE=「選択無し」表示あり,FALSE=「選択無し」表示無し
'*  　　　　　: ByVal apintRecCnt		取得レコード件数
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/22 Ver 001 版数を001とする  by yamamura
'************************************************************************
DIM apintIdx	'繰り返し処理用添え字
Dim apintIdx2
Dim apstrHTML	'HTML文格納変数
Dim apstrValue	'Value値
Dim apintVCnt

	'「選択無し」表示あり
	If apbolNoSelect Then
		if apstrSelValue="NOSELECT" then
			Response.Write "<OPTION VALUE=NOSELECT selected>選択なし</OPTION>"
		else
			Response.Write "<OPTION VALUE=NOSELECT>選択なし</OPTION>"
		end if
	End If

	If apintRecCnt = 0 Then
		Exit Sub
	End If
	
	apintIdx = 0
	
	Do until apintIdx > ubound(apvalTblData,2)

		apstrHTML =  "<OPTION VALUE=" & apvalTblData(apintValIdx,apintIdx)
		
		'選択行のVALUE値が設定してある場合、その行を選択行にする。
		'NULL値の場合は選択行は先頭行となる。
		If IsNull(apstrSelValue) Then
			apstrHTML = apstrHTML &  ">"
		ELSE
			apstrValue=Split(apstrSelValue,",")
			apintIdx2 = 0
			Do until apintIdx2 > ubound(apstrValue)
				If Clng(apstrValue(apintIdx2)) = Clng(apvalTblData(apintValIdx,apintIdx)) Then
					apstrHTML = apstrHTML &  " SELECTED>"
					exit do
				Else
					apintIdx2 = apintIdx2 + 1
				End If
			loop
			if apintIdx2 > ubound(apstrValue) then
				apstrHTML = apstrHTML &  ">"
			end if
		end if
		apstrHTML = apstrHTML & apvalTblData(apintDispIdx,apintIdx) & "</OPTION>" & Chr(13)
		Response.Write apstrHTML
		apintIdx = apintIdx + 1
	loop


End sub

function asChkSyokuchi()
'************************************************************************
'*  関数名　　: function asChkSyokuchi() 
'*  機能概要　: 諸口の重複チェック
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: データベース接続後のみ有効
'*  更新履歴　: 2001/12/12 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apstrsql 

	agstrGSM = ""
	asChkSyokuchi = false
	asChkSyokuchi = true

	exit function
	
	apstrsql = "select 企業CD,業者食材名称 from M_業者企業食材"
	apstrsql = apstrsql & " where 業者CD = " & agselGyoshaCd & ""
	apstrsql = apstrsql & " AND 企業CD = " & aglngKigyoCd & ""
	apstrsql = apstrsql & " AND 諸口区分 = 1"
	objRS.Open apstrsql,objConn
	if objRS.EOF = false then
		agstrGSM = objRS("業者食材名称")
		objRS.close
		exit function
	end if
	objRS.close
	asChkSyokuchi = true
end function

function asSoubahinShiyou()
'************************************************************************
'*  関数名　　: function asSoubahinShiyou() 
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
	apstrsql = apstrsql & " where 仕入先CD = " & agselGyoshaCd & ""
	apstrsql = apstrsql & " AND 企業CD = " & aglngKigyoCd 
	
	objRS.Open apstrsql,objConn
	if objRS.EOF then
		agstrGSM = "企業仕入先マスタが他のユーザにより削除されています"
		objRS.close
		exit function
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
Function afGetHaisoPatternData()
'************************************************************************
'*  関数名　　: Function afGetHaisoPatternData() 
'*  機能概要　: 配送パターンデータ取得
'*  引数　　　: 無し
'*  戻り値　　: true: 正常, false: 異常
'*  備考　　　:
'*  更新履歴　: 2005/08/03 Rev5.8.4 新規作成 by 安倍
'************************************************************************
	Dim xSql

	afGetHaisoPatternData = false

	' データ取得クエリを作成
	xSql = xSql & " SELECT M_仕入先配送パターン.仕入先CD "
	xSql = xSql & " , M_仕入先配送パターン.配送パターンCD "
	xSql = xSql & " , M_仕入先配送パターン.配送パターン名称 "
	xSql = xSql & " FROM M_仕入先配送パターン "
	xSql = xSql & " INNER JOIN M_仕入先 ON "
	xSql = xSql & " M_仕入先配送パターン.仕入先CD = M_仕入先.仕入先CD "
	xSql = xSql & " WHERE M_仕入先配送パターン.企業CD = " & aglngKigyoCd
	xSql = xSql & " UNION ( "
	xSql = xSql & " SELECT 仕入先CD, 0, '基本配送' "
	xSql = xSql & " FROM M_企業選択 "
	xSql = xSql & " WHERE M_企業選択.企業CD = " & aglngKigyoCd & ") "
	xSql = xSql & " ORDER BY M_仕入先配送パターン.仕入先CD ASC, M_仕入先配送パターン.配送パターンCD ASC "

	' 検索データを取得
	agintHaisoPatternResult = cfMkArraySearchData(xSql, aglngHaisoPatternCnt, agstrHaisoPatternTbl, true)

	Select Case agintHaisoPatternResult
		Case SQL_DATA_NONE, SQL_DATA_DEL
			' データ無し時
			call csOutputLogTxt(err.number, "afGetHaisoPatternData(meisai.asp):DATA_NONE【SQL】" & xSql, "Error","gmf470")
			Call asDisplayMsg(18)
			Exit Function
		Case SQL_NG
			' DBエラー時
			call csOutputLogTxt(err.number & err.Description, "afGetHaisoPatternData(meisai.asp)【SQL】" & xSql , "Error","gmf470")
			Call asDisplayMsg(99)
			Exit Function
	End Select

	' 業者セレクトボックスを親として関連づけられるセレクトボックスを作成
	' 子リストボックスVALUE JavaScript格納配列名を設定
	cgstrSecondValueNm = "valHaisoPattern"
	' 子リストボックスTEXT JavaScript格納配列名を設定
	cgstrSecondTextNm  = "txtHaisoPattern"
	' 子リストボックスCOUNT JavaScript格納配列名を設定
	cgstrSecondCountNm = "cntHaisoPattern"

	Call csChgSecondListValue

	' 業者セレクトボックスを親として設定
	Call csMoveArray(agstrGyoshaData, cgintFirst)
	' 配送パターンセレクトボックスを子として設定
	Call csMoveArray(agstrHaisoPatternTbl, cgintSecond)
	' セレクトボックスの親子関係を作成
	Call csMakeSecondArray(agintHaisoPatternResult, agintGyoshaCnt, 0, 0, 1, 2)

	afGetHaisoPatternData = true
End Function
%>

<%
Function afGetHKihonDate()
'************************************************************************
'*  関数名		: Function afGetHKihonDate()
'*  機能概要	: 発注基本データ取得
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		: 
'*　更新履歴　　: 2013/02/07 Rev 13.2.7  項目『自社管理項目』追加 by 渡邉
'************************************************************************
	Dim xSql
	Dim xCount
	Dim xKigyoArr()
	
	afGetHKihonDate = False
	
	'データベース接続
	if cfConnectDatabase = false then
		call csOutputLogTxt(err.number, "DB接続ｴﾗｰ(meisai.asp)" & err.Description, "Error","gmf470")
		exit Function
	else
	
		'M_発注基本
		xSql = ""
		xSql = xSql & "SELECT ISNULL(食材特殊フォーマット使用フラグ,0)"
		xSql = xSql & "  FROM M_発注基本"
		xSql = xSql & " WHERE 企業CD=" & SESSION("WK_ComCD")
	
		'SQL実行
		agintResultFlg = cfMkArraySearchData(xSql,xCount,xKigyoArr,false)

		select case  agintResultFlg
		case SQL_DATA_NONE
			apintTokusyuFlg = 0
		case SQL_NG
			Call asDisplayMsg(99,0)
			call csOutputLogTxt(err.number & err.Description, "afGetHKihonDate(meisai.asp)【SQL】" & xSql , "Error","gmf470")
			exit Function
		Case SQL_SUCCESS
			apintTokusyuFlg = Cint(xKigyoArr(0,0))
		end select
	
		'データベース接続解除
		Call cfCloseDatabase
	end if
		
	'正常終了
	afGetHKihonDate = True
	
End Function
%>