<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
const NAME_MAXLENGTH=24
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: メイン画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/07/12 Ver 001 版数を001とする  by 志藤
'*  更新履歴　　　: 2001/08/23 Ver 002 項目追加 by ヤマムラ
'************************************************************************

	'ﾌｨｰﾙﾄﾞ用変数
	Dim aglngSyainCd		'社員コード
	Dim agintPhase			'ﾌｪｰｽﾞ
	Dim agDataTbl()			'社員マスタ配列
	Dim agNengoTbl()		'年号配列
	Dim agNengoTbl_B()		'年号配列(生年月日並び順)
	Dim agTenpoTbl()		'店舗配列
	DIm agBusyoTbl()		'部署配列

	Dim agstrSyainKbnNm()		'社員区分名称
	Dim agstrSeibetuNm(1,1)		'性別名称
	Dim agstrKikonKbnNm(1,1)	'既婚区分名称
	Dim agstrKojoKbnNm(1,1)		'控除区分名称
	Dim agstrShiftRankNm(1,2)	'ｼﾌﾄﾗﾝｸ名称
	Dim agstrOuenKbnNm(1,1)		'応援区分名称
	Dim agstrKyuyoKbnNm(1,2)	'給与区分名称
	Dim agstrKotuhiKbnNm(1,1)	'交通費区分名称
	
'追加　Rev2.0.0 by yamamura 2001/10/15 ----s	
	Dim agintKbn			'店舗区分
'追加　Rev2.0.0 by yamamura 2001/10/15 ----e	

'追加　Rev2.1.0 by hayashida 2001/11/21 ----S	
	Dim agstrLastShime		'締日TO
	Dim agstrLastShimePA	'締日PATO
	Dim aglngKigyoCd
'追加　Rev2.1.0 by hayashida 2001/11/21 ----E	

	Const COL_BKINM_S_SUN = 59
	Const COL_BKINM_O_SUN = 60
	Const COL_BKINM_S_MON = 61
	Const COL_BKINM_O_MON = 62
	Const COL_BKINM_S_TUE = 63
	Const COL_BKINM_O_TUE = 64
	Const COL_BKINM_S_WED = 65
	Const COL_BKINM_O_WED = 66
	Const COL_BKINM_S_THU = 67
	Const COL_BKINM_O_THU = 68
	Const COL_BKINM_S_FRI = 69
	Const COL_BKINM_O_FRI = 70
	Const COL_BKINM_S_SAT = 71
	Const COL_BKINM_O_SAT = 72
	Const COL_BKINM_S_SYU = 73
	Const COL_BKINM_O_SYU = 74
	
	Const COL_LAST = 74
	
	'メイン
	call asMain
	
sub asMain()
Dim xTempData()
Dim xTemp

'追加　Rev2.1.0 by hayashida 2001/11/21 ----S	
Dim apstrTempDay
'追加　Rev2.1.0 by hayashida 2001/11/21 ----E	

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'ﾌｨｰﾙﾄﾞ設定
	aglngSyainCd = Request("hidSyainCd")		'社員コード
	aglngKigyoCd = Session("WK_ComCD")

'追加　Rev2.0.0 by yamamura 2001/10/15 ----s	
	xStr = "SELECT 店舗区分 FROM M_店舗 WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & Session("WK_BrcCD")
	select case cfMkArraySearchData(xStr,xTemp,xTempData,true)
	case SQL_SUCCESS
		agintKbn = xTempData(0,0)
	case SQL_DATA_NONE
		call asDisplayMsg(1)
		exit sub
	case SQL_NG
		call asDisplayMsg(99)
		exit sub
	end select
'追加　Rev2.0.0 by yamamura 2001/10/15 ----e	

	'フェイズ設定
	agintPhase = Request("hidPhase")
	call asSetName()

'追加　Rev2.1.0 by hayashida 2001/11/21 ----S	
'新単価開始日に締日以前を入力させないために、社員コードの締日の最終日を抽出する	

	'勤怠締F取得
	if not asGetShimeF() then exit sub

'追加　Rev2.1.0 by hayashida 2001/11/21 ----E	
	
	select Case agintPhase
	Case 0
	'明細表示
		call asGetMeisai
	Case 1,2,3,4
	'更新キャンセル時表示,新規登録,登録キャンセル時表示,複写登録
		call asMeisaiHTML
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
Sub asHTML_HEADDER()
'************************************************************************
'*  関数名　　: asHTML_HEADDER
'*  版数　　　: 001
'*  機能概要　: HTML文(ﾍｯﾀﾞｰ部)作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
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

function cfChkNum(txtBox)
{
var xValue;
var xDotChk=0;
	xValue = txtBox.value;
	csFuncToHankaku(txtBox);
	for (i=0; i<xValue.length; i++){
		if ("0123456789.".indexOf(xValue.charAt(i),0) < 0){
			return false;
		}
		if (xValue.charAt(i)=="."){
			xDotChk = xDotChk + 1;
		}
		if (xDotChk==2){
			return false;
		}
	}
	return true;
}
//日付をセットする
function SetDate(xChkDate,xYear,xMonth,xDay)
{
	if (xChkDate.length == 0 || xYear.length == 0 || xMonth.length == 0 || xDay.length == 0){return('');}
	
	var xAddYear=eval(xChkDate.slice(0,4)) - 1;
	xYear = eval(xYear) + eval(xAddYear);
	if (xMonth.length == 1){xMonth = '0' + xMonth;}
	if (xDay.length == 1){xDay = '0' + xDay;}
	return(xYear + '/' + xMonth + '/' + xDay);
}
//日付チェック
function ChkDate(xDate,xChkDate,xFlg)
{
	if (xDate.length == 0){return(0);}
	
	var xNumDate=xDate.replace('/','').replace('/','');
	var xChkFrom=xChkDate.value.slice(0,10).replace('/','').replace('/','');
	var xChkTo=xChkDate.value.slice(10,21).replace('/','').replace('/','');
	
	//妥当性チェック
	var xYear=xNumDate.slice(0,4);
	var xMonth=xNumDate.slice(4,6);
	var xDay=xNumDate.slice(6,8);
	var xDate = new Date(xYear,xMonth - 1,xDay);
	var chkMonth
	if (xYear==''){
		if (xFlg==true){
			alert("日付の設定が誤っています");
			if(xChkDate.disabled == false){
				xChkDate.focus();
			}}
		return (99);
	}
	chkMonth = xDate.getMonth();
	if (xMonth - 1 != chkMonth){
		if (xFlg==true){
			alert("日付の設定が誤っています");
			if(xChkDate.disabled == false){
				xChkDate.focus();
			}}
		return (99);
	}
	//年号チェック
	if ((eval(xNumDate) >= eval(xChkFrom)) && (eval(xNumDate) <= eval(xChkTo))){
		return (1);
	}else{
		if (xFlg==true){
			alert("年号が誤っています");
			if(xChkDate.disabled == false){
				xChkDate.focus();
			}}
		return (99);
	}
}


//入力項目をチェックする
function ChkKoumoku(){
	//新店舗開始日
	if (frmKakunin.selNengo3.value == ''){
		frmKakunin.selTenpo_N.disabled = true;
		frmKakunin.selBusyo_N.disabled = true;
	}else{
		frmKakunin.selTenpo_N.disabled = false;
		frmKakunin.selBusyo_N.disabled = false;
	}
	//新単価開始日
	if (frmKakunin.selNengo4.value == ''){
		frmKakunin.hidTanka1_N.disabled = true;
		frmKakunin.hidTanka2_N.disabled = true;
		frmKakunin.hidTanka3_N.disabled = true;
		frmKakunin.hidTanka4_N.disabled = true;
	}else{
		frmKakunin.hidTanka1_N.disabled = false;
		frmKakunin.hidTanka2_N.disabled = false;
		frmKakunin.hidTanka3_N.disabled = false;
		frmKakunin.hidTanka4_N.disabled = false;
	}

}

function ajSetDate()
{

	frmKakunin.hidBirthday.value=SetDate(frmKakunin.selNengo.value,frmKakunin.selYear.value,frmKakunin.selMonth.value,frmKakunin.selDay.value);
	frmKakunin.hidNyusyabi.value=SetDate(frmKakunin.selNengo1.value,frmKakunin.selYear1.value,frmKakunin.selMonth1.value,frmKakunin.selDay1.value);
	frmKakunin.hidTaisyabi.value=SetDate(frmKakunin.selNengo2.value,frmKakunin.selYear2.value,frmKakunin.selMonth2.value,frmKakunin.selDay2.value);
	frmKakunin.selTenpoKaishi.value=SetDate(frmKakunin.selNengo3.value,frmKakunin.selYear3.value,frmKakunin.selMonth3.value,frmKakunin.selDay3.value);
	frmKakunin.hidTankaKaishi.value=SetDate(frmKakunin.selNengo4.value,frmKakunin.selYear4.value,frmKakunin.selMonth4.value,frmKakunin.selDay4.value);
	if (ChkDate(document.frmKakunin.hidBirthday.value,frmKakunin.selNengo,false)==1){
		frmKakunin.hidBirthdayNm.value = frmKakunin.selNengo.options[frmKakunin.selNengo.selectedIndex].text;
		frmKakunin.hidBirthdayNm.value = frmKakunin.hidBirthdayNm.value + frmKakunin.selYear.value + '年';
		frmKakunin.hidBirthdayNm.value = frmKakunin.hidBirthdayNm.value + frmKakunin.selMonth.value + '月';
		frmKakunin.hidBirthdayNm.value = frmKakunin.hidBirthdayNm.value + frmKakunin.selDay.value + '日';}
	if (ChkDate(document.frmKakunin.hidNyusyabi.value,frmKakunin.selNengo1,false)==1){
		frmKakunin.hidNyusyabiNm.value = frmKakunin.selNengo1.options[frmKakunin.selNengo1.selectedIndex].text;
		frmKakunin.hidNyusyabiNm.value = frmKakunin.hidNyusyabiNm.value + frmKakunin.selYear1.value + '年';
		frmKakunin.hidNyusyabiNm.value = frmKakunin.hidNyusyabiNm.value + frmKakunin.selMonth1.value + '月';
		frmKakunin.hidNyusyabiNm.value = frmKakunin.hidNyusyabiNm.value + frmKakunin.selDay1.value + '日';}
	if (ChkDate(document.frmKakunin.hidTaisyabi.value,frmKakunin.selNengo2,false)==1){
		frmKakunin.hidTaisyabiNm.value = frmKakunin.selNengo2.options[frmKakunin.selNengo2.selectedIndex].text;
		frmKakunin.hidTaisyabiNm.value = frmKakunin.hidTaisyabiNm.value + frmKakunin.selYear2.value + '年';
		frmKakunin.hidTaisyabiNm.value = frmKakunin.hidTaisyabiNm.value + frmKakunin.selMonth2.value + '月';
		frmKakunin.hidTaisyabiNm.value = frmKakunin.hidTaisyabiNm.value + frmKakunin.selDay2.value + '日';}
	if (ChkDate(document.frmKakunin.selTenpoKaishi.value,frmKakunin.selNengo3,false)==1){
		frmKakunin.selTenpoKaishiNm.value = frmKakunin.selNengo3.options[frmKakunin.selNengo3.selectedIndex].text;
		frmKakunin.selTenpoKaishiNm.value = frmKakunin.selTenpoKaishiNm.value + frmKakunin.selYear3.value + '年';
		frmKakunin.selTenpoKaishiNm.value = frmKakunin.selTenpoKaishiNm.value + frmKakunin.selMonth3.value + '月';
		frmKakunin.selTenpoKaishiNm.value = frmKakunin.selTenpoKaishiNm.value + frmKakunin.selDay3.value + '日';}
	if (ChkDate(document.frmKakunin.hidTankaKaishi.value,frmKakunin.selNengo4,false)==1){
		frmKakunin.hidTankaKaishiNm.value = frmKakunin.selNengo4.options[frmKakunin.selNengo4.selectedIndex].text;
		frmKakunin.hidTankaKaishiNm.value = frmKakunin.hidTankaKaishiNm.value + frmKakunin.selYear4.value + '年';
		frmKakunin.hidTankaKaishiNm.value = frmKakunin.hidTankaKaishiNm.value + frmKakunin.selMonth4.value + '月';
		frmKakunin.hidTankaKaishiNm.value = frmKakunin.hidTankaKaishiNm.value + frmKakunin.selDay4.value + '日';}

}
function ajSubmit(xPhase)
{
	if (xPhase==4){
		frmKakunin.action="meisai.asp";}
	else{
		if (xPhase==7 || xPhase==8 || xPhase==9){
			frmKakunin.action="kakunin.asp";}
		else{
			frmKakunin.action="shift.asp";}
	}		
	frmKakunin.hidPhase.value=xPhase;
	frmKakunin.submit();
}


//データの矯正
function CorrectData(){
	//新店舗,新部署
	if (frmKakunin.selTenpo_N.disabled == true){
		frmKakunin.hidTenpoNm_N.value = '';
		frmKakunin.hidBusyoNm_N.value = '';}
}
//新規登録＆複写登録データチェック
function afChkShinki()
{
	//社員CDブランクチェック
	if (csFuncIsBlank(document.frmKakunin.hidSyainCd,"従業員コード")==false){return false;}
	//社員CDを全角から半角へ変換
	if (csFuncToHankaku(document.frmKakunin.hidSyainCd)==false){return false;}
	//社員CD数値チェック
	<% csIsCode "document.frmKakunin.hidSyainCd" %>
	//その他の項目チェック
	if (afChkKakunin()==false){return false};
	return true;
}
//更新データチェック
function afChkKakunin()
{
	//社員名チェック
	if (csFuncIsBlank(document.frmKakunin.hidSyainNm,"氏名")==false){return false;}
	if (csFuncChkLength(document.frmKakunin.hidSyainNm,20)==false){return false;}
	//ｶﾅ氏名チェック
	if (csFuncIsBlank(document.frmKakunin.hidKana,"ｶﾅ氏名")==false){return false;}
	if (csFuncChkZenkaku(document.frmKakunin.hidKana)==false){return false;}
	if (csFuncChkLength(document.frmKakunin.hidKana,20)==false){return false;}
	//生年月日チェック
	if (csFuncToHankaku(frmKakunin.selYear)==false){return false;}
	if (csFuncToHankaku(frmKakunin.selMonth)==false){return false;}
	if (csFuncToHankaku(frmKakunin.selDay)==false){return false;}
	if (csFuncIsNumeric(frmKakunin.selYear)==false){return false}
	if (csFuncIsNumeric(frmKakunin.selMonth)==false){return false}
	if (csFuncIsNumeric(frmKakunin.selDay)==false){return false}
	frmKakunin.hidBirthday.value=SetDate(frmKakunin.selNengo.value,frmKakunin.selYear.value,frmKakunin.selMonth.value,frmKakunin.selDay.value);
	switch(ChkDate(document.frmKakunin.hidBirthday.value,frmKakunin.selNengo,true)){
		case 0: if (frmKakunin.selNengo.value=='' && frmKakunin.selYear.value=='' && frmKakunin.selMonth.value=='' && frmKakunin.selDay.value==''){
					break;
				}else{
					alert("生年月日の入力に誤りがあります");
					frmKakunin.selNengo.focus();return false;break;}
		case 99: return false;break;
		case 1: 
		frmKakunin.hidBirthdayNm.value = frmKakunin.selNengo.options[frmKakunin.selNengo.selectedIndex].text;
		frmKakunin.hidBirthdayNm.value = frmKakunin.hidBirthdayNm.value + frmKakunin.selYear.value + '年';
		frmKakunin.hidBirthdayNm.value = frmKakunin.hidBirthdayNm.value + frmKakunin.selMonth.value + '月';
		frmKakunin.hidBirthdayNm.value = frmKakunin.hidBirthdayNm.value + frmKakunin.selDay.value + '日';
	}
	//郵便番号チェック
	if (csFuncToHankaku(document.frmKakunin.hidYubin)==false){return false;}
	if (csFuncChkLength(document.frmKakunin.hidYubin,8)==false){return false;}
	//住所1チェック
	if (csFuncChkLength(document.frmKakunin.hidAddress1,50)==false){return false;}
	//住所2チェック
	if (csFuncChkLength(document.frmKakunin.hidAddress2,50)==false){return false;}
	//電話番号チェック
	if (csFuncToHankaku(document.frmKakunin.hidTel)==false){return false;}
	if (csFuncChkLength(document.frmKakunin.hidTel,12)==false){return false;}
	//携帯電話番号チェック
	if (csFuncToHankaku(document.frmKakunin.hidKeitai)==false){return false;}
	if (csFuncChkLength(document.frmKakunin.hidKeitai,13)==false){return false;}
	//メールアドレスチェック
	if (csFuncToHankaku(document.frmKakunin.hidMail)==false){return false;}
	if (csFuncChkLength(document.frmKakunin.hidMail,50)==false){return false;}
	//入社年月日チェック
	if (csFuncToHankaku(frmKakunin.selYear1)==false){return false;}
	if (csFuncToHankaku(frmKakunin.selMonth1)==false){return false;}
	if (csFuncToHankaku(frmKakunin.selDay1)==false){return false;}
	if (csFuncIsNumeric(frmKakunin.selYear1)==false){return false}
	if (csFuncIsNumeric(frmKakunin.selMonth1)==false){return false}
	if (csFuncIsNumeric(frmKakunin.selDay1)==false){return false}
	frmKakunin.hidNyusyabi.value=SetDate(frmKakunin.selNengo1.value,frmKakunin.selYear1.value,frmKakunin.selMonth1.value,frmKakunin.selDay1.value);
	switch(ChkDate(document.frmKakunin.hidNyusyabi.value,frmKakunin.selNengo1,true)){
		case 0: alert("入社年月日を入力してください");
				frmKakunin.selNengo1.focus();return false;break;
		case 99: return false;break;
	}
	//生年月日＆入社年月日チェック
	if (frmKakunin.hidBirthday.value >= frmKakunin.hidNyusyabi.value){
		alert("生年月日は入社年月日より過去日付で入力してください");
		frmKakunin.selNengo.focus();return false;}
	frmKakunin.hidNyusyabiNm.value = frmKakunin.selNengo1.options[frmKakunin.selNengo1.selectedIndex].text;
	frmKakunin.hidNyusyabiNm.value = frmKakunin.hidNyusyabiNm.value + frmKakunin.selYear1.value + '年';
	frmKakunin.hidNyusyabiNm.value = frmKakunin.hidNyusyabiNm.value + frmKakunin.selMonth1.value + '月';
	frmKakunin.hidNyusyabiNm.value = frmKakunin.hidNyusyabiNm.value + frmKakunin.selDay1.value + '日';
	
	//退社年月日チェック
	if (csFuncToHankaku(frmKakunin.selYear2)==false){return false;}
	if (csFuncToHankaku(frmKakunin.selMonth2)==false){return false;}
	if (csFuncToHankaku(frmKakunin.selDay2)==false){return false;}
	if (csFuncIsNumeric(frmKakunin.selYear2)==false){return false}
	if (csFuncIsNumeric(frmKakunin.selMonth2)==false){return false}
	if (csFuncIsNumeric(frmKakunin.selDay2)==false){return false}
	frmKakunin.hidTaisyabi.value=SetDate(frmKakunin.selNengo2.value,frmKakunin.selYear2.value,frmKakunin.selMonth2.value,frmKakunin.selDay2.value);
	switch(ChkDate(document.frmKakunin.hidTaisyabi.value,frmKakunin.selNengo2,true)){
		case 0: if (frmKakunin.selNengo2.value=='' && frmKakunin.selYear2.value=='' && frmKakunin.selMonth2.value=='' && frmKakunin.selDay2.value==''){
					break;
				}else{
					alert("退社年月日の入力に誤りがあります");
					frmKakunin.selNengo2.focus();return false;break;}
		case 99: return false;break;
		case 1: 
		//入社年月日＆退社年月日チェック
		if (frmKakunin.hidNyusyabi.value > frmKakunin.hidTaisyabi.value){
			alert("入社年月日は退社年月日より過去日付で入力してください");
			frmKakunin.selNengo1.focus();return false;}
		frmKakunin.hidTaisyabiNm.value = frmKakunin.selNengo2.options[frmKakunin.selNengo2.selectedIndex].text;
		frmKakunin.hidTaisyabiNm.value = frmKakunin.hidTaisyabiNm.value + frmKakunin.selYear2.value + '年';
		frmKakunin.hidTaisyabiNm.value = frmKakunin.hidTaisyabiNm.value + frmKakunin.selMonth2.value + '月';
		frmKakunin.hidTaisyabiNm.value = frmKakunin.hidTaisyabiNm.value + frmKakunin.selDay2.value + '日';
		break;
	}
	//新店舗開始日チェック
	if (csFuncToHankaku(frmKakunin.selYear3)==false){return false;}
	if (csFuncToHankaku(frmKakunin.selMonth3)==false){return false;}
	if (csFuncToHankaku(frmKakunin.selDay3)==false){return false;}
	if (csFuncIsNumeric(frmKakunin.selYear3)==false){return false}
	if (csFuncIsNumeric(frmKakunin.selMonth3)==false){return false}
	if (csFuncIsNumeric(frmKakunin.selDay3)==false){return false}
	frmKakunin.selTenpoKaishi.value=SetDate(frmKakunin.selNengo3.value,frmKakunin.selYear3.value,frmKakunin.selMonth3.value,frmKakunin.selDay3.value);
	switch(ChkDate(document.frmKakunin.selTenpoKaishi.value,frmKakunin.selNengo3,true)){
		case 0: if (frmKakunin.selNengo3.value=='' && frmKakunin.selYear3.value=='' && frmKakunin.selMonth3.value=='' && frmKakunin.selDay3.value==''){
					break;
				}else{
					alert("新店舗開始日の入力に誤りがあります");
					frmKakunin.selNengo3.focus();return false;break;}
		case 99: return false;break;
		case 1: 
		//入社年月日＆新店舗開始日チェック
		if (frmKakunin.hidNyusyabi.value >= frmKakunin.selTenpoKaishi.value){
			alert("入社年月日は新店舗開始日より過去日付で入力してください");
			frmKakunin.selNengo1.focus();return false;}
		//退社年月日＆新店舗開始日チェック
		if (frmKakunin.hidTaisyabi.value != ''){
			if (frmKakunin.hidTaisyabi.value <= frmKakunin.selTenpoKaishi.value){
				alert("新店舗開始日は退社年月日より過去日付で入力してください");
				frmKakunin.selNengo3.focus();return false;}}
		//店舗部署＆新店舗新部署チェック
		if (frmKakunin.selTenpo.value == frmKakunin.selTenpo_N.value && frmKakunin.selBusyo.value == frmKakunin.selBusyo_N.value){
			alert("店舗,部署と新店舗,新部署が同じものは入力できません");
			frmKakunin.selTenpo_N.focus();return false;}
		frmKakunin.selTenpoKaishiNm.value = frmKakunin.selNengo3.options[frmKakunin.selNengo3.selectedIndex].text;
		frmKakunin.selTenpoKaishiNm.value = frmKakunin.selTenpoKaishiNm.value + frmKakunin.selYear3.value + '年';
		frmKakunin.selTenpoKaishiNm.value = frmKakunin.selTenpoKaishiNm.value + frmKakunin.selMonth3.value + '月';
		frmKakunin.selTenpoKaishiNm.value = frmKakunin.selTenpoKaishiNm.value + frmKakunin.selDay3.value + '日';
		break;
	}
	//店舗名称チェック
<%	if cint(agintKbn)=1 then	%>
	frmKakunin.hidTenpoNm.value = frmKakunin.selTenpo.options[frmKakunin.selTenpo.selectedIndex].text;
<%	end if	%>
	//部署名称チェック
	frmKakunin.hidBusyoNm.value = frmKakunin.selBusyo.options[frmKakunin.selBusyo.selectedIndex].text;
	//新店舗名称チェック
	if (frmKakunin.selTenpo_N.disabled == false){
		if (frmKakunin.selTenpo_N.value == '' || frmKakunin.selTenpo_N.value == 0){
			alert("新店舗を選択してください");
			frmKakunin.selTenpo_N.focus();
			return false;}
		frmKakunin.hidTenpoNm_N.value = frmKakunin.selTenpo_N.options[frmKakunin.selTenpo_N.selectedIndex].text;
	}
	//新部署名称チェック
	if (frmKakunin.selBusyo_N.disabled == false){
		if (frmKakunin.selBusyo_N.value == '' || frmKakunin.selBusyo_N.value == 0){
			alert("新部署を選択してください");
			frmKakunin.selBusyo_N.focus();
			return false;}
		frmKakunin.hidBusyoNm_N.value = frmKakunin.selBusyo_N.options[frmKakunin.selBusyo_N.selectedIndex].text;
	}
	//新単価開始日チェック
	if (csFuncToHankaku(frmKakunin.selYear4)==false){return false;}
	if (csFuncToHankaku(frmKakunin.selMonth4)==false){return false;}
	if (csFuncToHankaku(frmKakunin.selDay4)==false){return false;}
	if (csFuncIsNumeric(frmKakunin.selYear4)==false){return false}
	if (csFuncIsNumeric(frmKakunin.selMonth4)==false){return false}
	if (csFuncIsNumeric(frmKakunin.selDay4)==false){return false}
	frmKakunin.hidTankaKaishi.value=SetDate(frmKakunin.selNengo4.value,frmKakunin.selYear4.value,frmKakunin.selMonth4.value,frmKakunin.selDay4.value);
	switch(ChkDate(document.frmKakunin.hidTankaKaishi.value,frmKakunin.selNengo4,true)){
		case 0: if (frmKakunin.selNengo4.value=='' && frmKakunin.selYear4.value=='' && frmKakunin.selMonth4.value=='' && frmKakunin.selDay4.value==''){
					break;
				}else{
					alert("新単価開始日の入力に誤りがあります");
					frmKakunin.selNengo4.focus();return false;break;}
		case 99: return false;break;
		case 1: 
		//入社年月日＆新単価開始日チェック
		if (frmKakunin.hidNyusyabi.value >= frmKakunin.hidTankaKaishi.value){
			alert("入社年月日は新単価開始日より過去日付で入力してください");
			frmKakunin.selNengo1.focus();return false;}
		//退社年月日＆新単価開始日チェック
		if (frmKakunin.hidTaisyabi.value != ''){
			if (frmKakunin.hidTaisyabi.value <= frmKakunin.hidTankaKaishi.value){
				alert("新単価開始日は退社年月日より過去日付で入力してください");
				frmKakunin.selNengo4.focus();return false;}}
		frmKakunin.hidTankaKaishiNm.value = frmKakunin.selNengo4.options[frmKakunin.selNengo4.selectedIndex].text;
		frmKakunin.hidTankaKaishiNm.value = frmKakunin.hidTankaKaishiNm.value + frmKakunin.selYear4.value + '年';
		frmKakunin.hidTankaKaishiNm.value = frmKakunin.hidTankaKaishiNm.value + frmKakunin.selMonth4.value + '月';
		frmKakunin.hidTankaKaishiNm.value = frmKakunin.hidTankaKaishiNm.value + frmKakunin.selDay4.value + '日';
		break;
	}
	
	//追加　Rev1.1.1 by hayashida 2001/11/21 ----S
		var apstrShime;
		if (frmKakunin.selKubun.value > 0){
			//パート・アルバイト
			apstrShime='<%=agstrLastShimePA%>'
		}else{
			//社員
			apstrShime='<%=agstrLastShime%>'
		}
			
		if (frmKakunin.hidTankaKaishi.value != ''){
			if (frmKakunin.hidTankaKaishi.value <= apstrShime){
				alert("締日以前の日付は設定できません");
				frmKakunin.selNengo4.focus();return false;}}
	//追加　Rev1.1.1 by hayashida 2001/11/21 ----E
	
	//単価1チェック
	if (frmKakunin.hidTanka1.value == ''){frmKakunin.hidTanka1.value = 0;}
	if (csFuncIsBlank(document.frmKakunin.hidTanka1,"単価1")==false){return false;}
	if (csFuncToHankaku(document.frmKakunin.hidTanka1)==false){return false;}
	if (csFuncIsNumeric2(document.frmKakunin.hidTanka1,5,0)==false){return false;}
	//単価2チェック
	if (frmKakunin.hidTanka2.value == ''){frmKakunin.hidTanka2.value = 0;}
	if (csFuncIsBlank(document.frmKakunin.hidTanka2,"単価2")==false){return false;}
	if (csFuncToHankaku(document.frmKakunin.hidTanka2)==false){return false;}
	if (csFuncIsNumeric2(document.frmKakunin.hidTanka2,5,0)==false){return false;}
	//単価3チェック
	if (frmKakunin.hidTanka3.value == ''){frmKakunin.hidTanka3.value = 0;}
	if (csFuncIsBlank(document.frmKakunin.hidTanka3,"単価3")==false){return false;}
	if (csFuncToHankaku(document.frmKakunin.hidTanka3)==false){return false;}
	if (csFuncIsNumeric2(document.frmKakunin.hidTanka3,5,0)==false){return false;}
	//単価3チェック
	if (frmKakunin.hidTanka4.value == ''){frmKakunin.hidTanka4.value = 0;}
	if (csFuncIsBlank(document.frmKakunin.hidTanka4,"単価4")==false){return false;}
	if (csFuncToHankaku(document.frmKakunin.hidTanka4)==false){return false;}
	if (csFuncIsNumeric2(document.frmKakunin.hidTanka4,5,0)==false){return false;}
	if (frmKakunin.hidTanka1_N.disabled == false){
		//新単価1チェック
		if (frmKakunin.hidTanka1_N.value == ''){frmKakunin.hidTanka1_N.value = 0;}
		if (csFuncIsBlank(document.frmKakunin.hidTanka1_N,"新単価1")==false){return false;}
		if (csFuncToHankaku(document.frmKakunin.hidTanka1_N)==false){return false;}
		if (csFuncIsNumeric2(document.frmKakunin.hidTanka1_N,5,0)==false){return false;}
		//新単価2チェック
		if (frmKakunin.hidTanka2_N.value == ''){frmKakunin.hidTanka2_N.value = 0;}
		if (csFuncIsBlank(document.frmKakunin.hidTanka2_N,"新単価2")==false){return false;}
		if (csFuncToHankaku(document.frmKakunin.hidTanka2_N)==false){return false;}
		if (csFuncIsNumeric2(document.frmKakunin.hidTanka2_N,5,0)==false){return false;}
		//新単価3チェック
		if (frmKakunin.hidTanka3_N.value == ''){frmKakunin.hidTanka3_N.value = 0;}
		if (csFuncIsBlank(document.frmKakunin.hidTanka3_N,"新単価3")==false){return false;}
		if (csFuncToHankaku(document.frmKakunin.hidTanka3_N)==false){return false;}
		if (csFuncIsNumeric2(document.frmKakunin.hidTanka3_N,5,0)==false){return false;}
		//新単価4チェック
		if (frmKakunin.hidTanka4_N.value == ''){frmKakunin.hidTanka4_N.value = 0;}
		if (csFuncIsBlank(document.frmKakunin.hidTanka4_N,"新単価4")==false){return false;}
		if (csFuncToHankaku(document.frmKakunin.hidTanka4_N)==false){return false;}
		if (csFuncIsNumeric2(document.frmKakunin.hidTanka4_N,5,0)==false){return false;}
	}
	//交通費チェック
	if (frmKakunin.hidKoutsuhi.value == ''){frmKakunin.hidKoutsuhi.value = 0;}
	if (csFuncIsBlank(document.frmKakunin.hidKoutsuhi,"交通費")==false){return false;}
	if (csFuncToHankaku(document.frmKakunin.hidKoutsuhi)==false){return false;}
	if (csFuncIsNumeric2(document.frmKakunin.hidKoutsuhi,5,0)==false){return false;}
	//データの矯正&出勤可能曜日の時間帯チェック
	if (CorrectData()==false){return false;}
	return true;
}
<% call csFuncChkLength %>
<% call csFuncIsBlank %>
<% call csFuncToHankaku %>
<% call csFuncIsNumeric2 %>
<% call csFuncChkZenkaku %>
<% call csFuncIsNumeric %>
//-->
</script>
<%
end sub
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
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
'*  更新履歴　: 2001/08/23 Ver 2.0.0 項目追加  by ヤマムラ
'************************************************************************
Dim xTemp

	'SQL文作成
	xStr = "SELECT "
	xStr = xStr & "社員区分,ID番号,氏名,ｶﾅ氏名,性別,生年月日,郵便番号,住所1,住所2,電話番号,携帯電話番号,"
	xStr = xStr & "ﾒｰﾙｱﾄﾞﾚｽ,入社年月日,退社年月日,新店舗開始日,店舗CD,部署CD,新店舗CD,新部署CD,"
	xStr = xStr & "給与区分,新単価開始日,単価1,単価2,単価3,新単価1,新単価2,新単価3,交通費区分,交通費,"
	xStr = xStr & "出勤区分0,出勤時間開始0,出勤時間終了0,"
	xStr = xStr & "出勤区分1,出勤時間開始1,出勤時間終了1,"
	xStr = xStr & "出勤区分2,出勤時間開始2,出勤時間終了2,"
	xStr = xStr & "出勤区分3,出勤時間開始3,出勤時間終了3,"
	xStr = xStr & "出勤区分4,出勤時間開始4,出勤時間終了4,"
	xStr = xStr & "出勤区分5,出勤時間開始5,出勤時間終了5,"
	xStr = xStr & "出勤区分6,出勤時間開始6,出勤時間終了6,"
	xStr = xStr & "出勤区分7,出勤時間開始7,出勤時間終了7,"
'項目追加 Ver 2.0.0 by yamamura---s
	xStr = xStr & "既婚情報,控除,ｼﾌﾄ用ﾗﾝｸ,応援区分,単価4,新単価4,"
'--------------------------------e
'項目追加 Ver 1.4.4 by yamamura---s
	xStr = xStr & "基本開始時間0,基本終了時間0,"
	xStr = xStr & "基本開始時間1,基本終了時間1,"
	xStr = xStr & "基本開始時間2,基本終了時間2,"
	xStr = xStr & "基本開始時間3,基本終了時間3,"
	xStr = xStr & "基本開始時間4,基本終了時間4,"
	xStr = xStr & "基本開始時間5,基本終了時間5,"
	xStr = xStr & "基本開始時間6,基本終了時間6,"
	xStr = xStr & "基本開始時間7,基本終了時間7"
'--------------------------------e
	xStr = xStr & " FROM M_社員 WHERE 企業CD = " & aglngKigyoCd & " AND 社員CD = " & aglngSyainCd
	select case cfMkArraySearchData(xStr,xTemp,agDataTbl,true)
	case SQL_SUCCESS
		if agDataTbl(13,0)="9999/99/99" then
			agDataTbl(13,0)=""
		end if
		if agDataTbl(14,0)="9999/99/99" then
			agDataTbl(14,0)=""
		end if
		if agDataTbl(20,0)="9999/99/99" then
			agDataTbl(20,0)=""
		end if
		if agDataTbl(5,0)="9999/99/99" then
			agDataTbl(5,0)=""
		end if
		
		call asMeisaiHTML
	case SQL_DATA_NONE
		%>
		<html><head>
		<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
		<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
		<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
		</head><body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
		<td NOWRAP align="center"><center>
			<font color="red"><strong>従業員コード「<% = aglngSyainCd %>」は、他のユーザにより<br>
			データが削除されています</strong></font></center></td></tr>
		</table></body></html>
		<%
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
	end select
end sub
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/13 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************
Dim apstrEnable
Dim i
Dim xTemp
Dim xTemp2
dim apstrDefNengo		'デフォルト年Go!
dim apstrDefYear		'デフォルト年
dim apstrDefMonth		'デフォルト月
dim apstrDefDay			'デフォルト日

	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if	
	'年号取得
	if afGetNengo = false then exit sub
	'店舗,部署取得
	if afGetTenpoBusyo = false then exit sub
	
	'デフォルト設定
	call afGetDefault()
	
'HTML作成
	call asHTML_HEADDER
	
	if agintPhase = "0" or agintPhase = "1" then
	'更新、更新キャンセル時%>
		<body OnLoad="frmKakunin.hidSyainNm.focus();ChkKoumoku();">
	<%else%>
		<body OnLoad="frmKakunin.hidSyainCd.focus();ChkKoumoku();">
	<%end if%>
	<table align="center" border="0" cellPadding="0" cellSpacing="2">
	<tr><td>
		<form action="shift.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
	<%'更新
	select case agintPhase
	case "0","1"%>
		<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
		<tr>
		<td>
			<input type="button" value="更新" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="if(afChkKakunin()){ajSubmit(9);}" id="button1" name="button1"></td>
		<td>
			<input type="button" value="勤務設定" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="if(afChkKakunin()){ajSubmit(<%=agintPhase%>);}"></td>
		<td>
			<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></td>
		<td>
			<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" onclick="ajSetDate();ajSubmit(7);" id="button2" name="button2" <% = apstrEnable %>></td>
		<td align="center">
			<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="ajSubmit(4);" id="button2" name="btnCopyAdd"></td>
		</table>
	<%case "2","3","4"
		if agintPhase="4" then
			xTemp = 2
		else
			xTemp = agintPhase
		end if
	'新規登録%>
		<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
		<tr align="center">
		<td>
			<input type="button" value="登録" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="if(afChkShinki()){ajSubmit(8);}"></td>
		<td>
			<input type="button" value="勤務設定" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="if(afChkShinki()){ajSubmit(<%=xTemp%>);}"></td>
		<td>
			<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></td></tr>
		</table>
	<%end select%>
		<br>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">			
				<input type="hidden" name="hidPhase">
				<table WIDTH="480px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="110px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2">
					<font color="white">従業員コード</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<% if agintPhase = "0" or agintPhase = "1" then
				'更新、更新キャンセル時%>
					　<% = aglngSyainCd %><input type="hidden" name="hidSyainCd" value="<% = aglngSyainCd %>">
				<%else%>
					<input maxlength="8" type="text" name="hidSyainCd" value="<% = aglngSyainCd %>" style="HEIGHT: 21px; WIDTH: 70px;text-align:right">
					<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
				<%end if%>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">氏名</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidSyainNm" value="<% = agDataTbl(2,0) %>" style="HEIGHT: 21px; WIDTH: 260px" maxlength="20">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>   
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">ｶﾅ氏名</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidKana" value="<% = agDataTbl(3,0) %>" style="HEIGHT: 21px; WIDTH: 260px;" maxlength="20">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">従業員区分</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
					<SELECT name="selKubun" style="HEIGHT: 21px;WIDTH: 90px;">
					<%	if cint(agintKbn) = 1 then
							call csMakeList(agstrSyainKbnNm,0,1,agDataTbl(0,0),false,3)
						else
							call csMakeList(agstrSyainKbnNm,0,1,agDataTbl(0,0),false,2)
						end if
					%>	
					</SELECT>
					<input name="hidID" value="<% = agDataTbl(1,0) %>" type="hidden" ></td></tr>   
	<!--			<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">ID番号</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						
						</td></tr>    -->
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">性別</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
					<SELECT name="selSeibetsu" style="HEIGHT: 21px;WIDTH:60px;">
					<%
						call csMakeList(agstrSeibetuNm,0,1,agDataTbl(4,0),false,2)
					%>	
					</SELECT></td></tr>
<%'項目追加 2001/08/23 by yamamura----s%>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">既婚情報</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
					<SELECT name="selKikon" style="HEIGHT: 21px;WIDTH:60px;">
					<%
						call csMakeList(agstrKikonKbnNm,0,1,agDataTbl(53,0),false,2)
					%>	
					</SELECT></td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">控除</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
					<SELECT name="selKoujo" style="HEIGHT: 21px;WIDTH:60px;">
					<%
						call csMakeList(agstrKojoKbnNm,0,1,agDataTbl(54,0),false,2)
					%>	
					</SELECT></td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">ｼﾌﾄ用ﾗﾝｸ</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
					<SELECT name="selShift" style="HEIGHT: 21px;WIDTH:60px;">
					<%
						call csMakeList(agstrShiftRankNm,0,1,agDataTbl(55,0),false,3)
					%>	
					</SELECT></td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">応援区分</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
					<SELECT name="selOuen" style="HEIGHT: 21px;WIDTH:60px;">
					<%
						call csMakeList(agstrOuenKbnNm,0,1,agDataTbl(56,0),false,2)
					%>	
					</SELECT></td></tr>
<%'項目追加 2001/08/23 by yamamura----e%>
<%'未入力可に修正 2001/10/15 by yamamura----s%>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">生年月日</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
					<SELECT name="selNengo" style="HEIGHT: 21px;WIDTH: 55px;">
					<OPTION value=""></OPTION>
					<%call afSeekNengo(agDataTbl(5,0),apstrDefNengo,apstrDefYear,apstrDefMonth,apstrDefDay)
					for i=0 to ubound(agNengoTbl_B,2)
						if agNengoTbl_B(0,i) = apstrDefNengo then%>
							<OPTION SELECTED value="<%=agNengoTbl_B(1,i) & agNengoTbl_B(2,i)%>"><%=agNengoTbl_B(0,i)%></OPTION>
						<%else%>
							<OPTION value="<%=agNengoTbl_B(1,i) & agNengoTbl_B(2,i)%>"><%=agNengoTbl_B(0,i)%></OPTION>
						<%end if
					next%></SELECT>
<%'変更 Rev 1.1.1 2001/11/26 by yamamura ----s	%>
					<input type="text" name="selYear" style="text-align:right;HEIGHT: 20px;WIDTH: 30px;" value="<%=cstr(apstrDefYear)%>" maxlength="2">年
					<input type="text" name="selMonth" style="text-align:right;HEIGHT: 20px;WIDTH: 30px;" value="<%=cstr(apstrDefMonth)%>" maxlength="2">月
					<input type="text" name="selDay" style="text-align:right;HEIGHT: 20px;WIDTH: 30px;" value="<%=cstr(apstrDefDay)%>" maxlength="2">日
<%'変更 Rev 1.1.1 2001/11/26 by yamamura ----e	%>
					<input type="hidden" name="hidBirthday" value="<%=agDataTbl(5,0)%>">
					<input type="hidden" name="hidBirthdayNm" value="">
<%'未入力可に修正 2001/10/15 by yamamura----e%>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">郵便番号</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidYubin" value="<% = agDataTbl(6,0) %>" style="HEIGHT: 21px; WIDTH: 75px;" maxlength="8">
						(例) 999-9999</td></tr>    
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">住所1</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidAddress1" value="<% = agDataTbl(7,0) %>" style="HEIGHT: 21px; WIDTH: 250px;" maxlength="50">
						</td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">住所2</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidAddress2" value="<% = agDataTbl(8,0) %>" style="HEIGHT: 21px; WIDTH: 250px;" maxlength="50">
						</td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">電話番号</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidTel" value="<% = agDataTbl(9,0) %>" style="HEIGHT: 21px; WIDTH: 100px;" maxlength="12">
						(例) 999-999-9999</td></tr>    
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">携帯電話番号</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidKeitai" value="<% = agDataTbl(10,0) %>" style="HEIGHT: 21px; WIDTH: 105px;" maxlength="13">
						(例) 999-9999-9999</td></tr>    
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">ﾒｰﾙｱﾄﾞﾚｽ</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidMail" value="<% = agDataTbl(11,0) %>" style="HEIGHT: 21px; WIDTH: 300px;" maxlength="50">
						</td></tr>    
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">入社年月日</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
					<SELECT name="selNengo1" style="HEIGHT: 21px;WIDTH: 55px;" >
					<%call afSeekNengo(agDataTbl(12,0),apstrDefNengo,apstrDefYear,apstrDefMonth,apstrDefDay)
					for i=0 to ubound(agNengoTbl,2)
						if agNengoTbl(0,i) = apstrDefNengo then%>
							<OPTION SELECTED value="<%=agNengoTbl(1,i) & agNengoTbl(2,i)%>"><%=agNengoTbl(0,i)%></OPTION>
						<%else%>
							<OPTION value="<%=agNengoTbl(1,i) & agNengoTbl(2,i)%>"><%=agNengoTbl(0,i)%></OPTION>
						<%end if
					next%></SELECT>
<%'変更 Rev 1.1.1 2001/11/26 by yamamura ----s	%>
					<input type="text" name="selYear1" style="text-align:right;HEIGHT: 20px;WIDTH: 30px;" value="<%=cstr(apstrDefYear)%>" maxlength="2">年
					<input type="text" name="selMonth1" style="text-align:right;HEIGHT: 20px;WIDTH: 30px;" value="<%=cstr(apstrDefMonth)%>" maxlength="2">月
					<input type="text" name="selDay1" style="text-align:right;HEIGHT: 20px;WIDTH: 30px;" value="<%=cstr(apstrDefDay)%>" maxlength="2">日
<%'変更 Rev 1.1.1 2001/11/26 by yamamura ----e	%>
					<input type="hidden" name="hidNyusyabi" value="<%=agDataTbl(12,0)%>">
					<input type="hidden" name="hidNyusyabiNm" value="">
					<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">退社年月日</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
					<SELECT name="selNengo2" style="HEIGHT: 21px;WIDTH: 55px;" >
					<OPTION value=""></OPTION>
					<%call afSeekNengo(agDataTbl(13,0),apstrDefNengo,apstrDefYear,apstrDefMonth,apstrDefDay)
					for i=0 to ubound(agNengoTbl,2)
						if cstr(agNengoTbl(0,i)) = cstr(apstrDefNengo) then%>
							<OPTION SELECTED value="<%=agNengoTbl(1,i) & agNengoTbl(2,i)%>"><%=agNengoTbl(0,i)%></OPTION>
						<%else%>
							<OPTION value="<%=agNengoTbl(1,i) & agNengoTbl(2,i)%>"><%=agNengoTbl(0,i)%></OPTION>
						<%end if
					next%></SELECT>
<%'変更 Rev 1.1.1 2001/11/26 by yamamura ----s	%>
					<input type="text" name="selYear2" style="text-align:right;HEIGHT: 20px;WIDTH: 30px;" value="<%=cstr(apstrDefYear)%>" maxlength="2">年
					<input type="text" name="selMonth2" style="text-align:right;HEIGHT: 20px;WIDTH: 30px;" value="<%=cstr(apstrDefMonth)%>" maxlength="2">月
					<input type="text" name="selDay2" style="text-align:right;HEIGHT: 20px;WIDTH: 30px;" value="<%=cstr(apstrDefDay)%>" maxlength="2">日
<%'変更 Rev 1.1.1 2001/11/26 by yamamura ----e	%>
					<input type="hidden" name="hidTaisyabi" value="<%=agDataTbl(13,0)%>">
					<input type="hidden" name="hidTaisyabiNm" value="">
					</td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">新店舗開始日</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
					<SELECT name="selNengo3" style="HEIGHT: 21px;WIDTH: 55px;" 
					onchange="ChkKoumoku();">
					<OPTION value=""></OPTION>
					<%call afSeekNengo(agDataTbl(14,0),apstrDefNengo,apstrDefYear,apstrDefMonth,apstrDefDay)
					for i=0 to ubound(agNengoTbl,2)
						if cstr(agNengoTbl(0,i)) = cstr(apstrDefNengo) then%>
							<OPTION SELECTED value="<%=agNengoTbl(1,i) & agNengoTbl(2,i)%>"><%=agNengoTbl(0,i)%></OPTION>
						<%else%>
							<OPTION value="<%=agNengoTbl(1,i) & agNengoTbl(2,i)%>"><%=agNengoTbl(0,i)%></OPTION>
						<%end if
					next%></SELECT>
<%'変更 Rev 1.1.1 2001/11/26 by yamamura ----s	%>
					<input type="text" name="selYear3" style="text-align:right;HEIGHT: 20px;WIDTH: 30px;" value="<%=cstr(apstrDefYear)%>" maxlength="2">年
					<input type="text" name="selMonth3" style="text-align:right;HEIGHT: 20px;WIDTH: 30px;" value="<%=cstr(apstrDefMonth)%>" maxlength="2">月
					<input type="text" name="selDay3" style="text-align:right;HEIGHT: 20px;WIDTH: 30px;" value="<%=cstr(apstrDefDay)%>" maxlength="2">日
<%'変更 Rev 1.1.1 2001/11/26 by yamamura ----e	%>
					<input type="hidden" name="selTenpoKaishi" value="<%=agDataTbl(14,0)%>">
					<input type="hidden" name="selTenpoKaishiNm" value="">
					</td></tr>
				<tr height="22px">
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">店舗名称</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
<%
	if cint(agintKbn) = 1 then
%>					<SELECT name="selTenpo" style="HEIGHT: 21px;WIDTH: 200px;">
					<%
					xTemp=""
					for i=0 to ubound(agTenpoTbl,2)
						if cstr(agDataTbl(15,0)) = cstr(agTenpoTbl(0,i)) then
							xTemp = agTenpoTbl(1,i)%>
							<OPTION value="<%=agTenpoTbl(0,i)%>" SELECTED><%=agTenpoTbl(1,i)%></OPTION>
						<%else%>
							<OPTION value="<%=agTenpoTbl(0,i)%>"><%=agTenpoTbl(1,i)%></OPTION>
						<%end if
					next%>
					</SELECT>
<%
	else
%>					<input type="hidden" name="selTenpo" value="<% = agDataTbl(15,0) %>"><%
					for i=0 to ubound(agTenpoTbl,2)
						if cstr(agDataTbl(15,0)) = cstr(agTenpoTbl(0,i)) then
							xTemp = agTenpoTbl(1,i)%>
							<%=agTenpoTbl(1,i)%>
						<%end if
					next
	end if
%>
					<input type="hidden" name="hidTenpoNm" value="<%=xTemp%>"></td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">部署名称</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
					<SELECT name="selBusyo" style="HEIGHT: 21px;WIDTH: 200px;">
					<%
					xTemp=""
					for i=0 to ubound(agBusyoTbl,2)
						if cstr(agDataTbl(16,0)) = cstr(agBusyoTbl(0,i)) then
							xTemp = agBusyoTbl(1,i)%>
							<OPTION value="<%=agBusyoTbl(0,i)%>" SELECTED><%=agBusyoTbl(1,i)%></OPTION>
						<%else%>
							<OPTION value="<%=agBusyoTbl(0,i)%>"><%=agBusyoTbl(1,i)%></OPTION>
						<%end if
					next%>
					</SELECT>
					<input type="hidden" name="hidBusyoNm" value="<%=xTemp%>"></td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">新店舗名称</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
					<SELECT name="selTenpo_N" style="HEIGHT: 21px;WIDTH: 200px;">
					<OPTION value=""></OPTION>
					<%
					xTemp=""
					for i=0 to ubound(agTenpoTbl,2)
						if cstr(agDataTbl(17,0)) = cstr(agTenpoTbl(0,i)) then
							xTemp = agTenpoTbl(1,i)%>
							<OPTION value="<%=agTenpoTbl(0,i)%>" SELECTED><%=agTenpoTbl(1,i)%></OPTION>
						<%else%>
							<OPTION value="<%=agTenpoTbl(0,i)%>"><%=agTenpoTbl(1,i)%></OPTION>
						<%end if
					next%>
					</SELECT>
					<input type="hidden" name="hidTenpoNm_N" value="<%=xTemp%>"></td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">新部署名称</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
					<SELECT name="selBusyo_N" style="HEIGHT: 21px;WIDTH: 200px;">
					<OPTION value=""></OPTION>				
					<%
					xTemp=""
					for i=0 to ubound(agBusyoTbl,2)
						if cstr(agDataTbl(18,0)) = cstr(agBusyoTbl(0,i)) then
							xTemp = agBusyoTbl(1,i)%>
							<OPTION value="<%=agBusyoTbl(0,i)%>" SELECTED><%=agBusyoTbl(1,i)%></OPTION>
						<%else%>
							<OPTION value="<%=agBusyoTbl(0,i)%>"><%=agBusyoTbl(1,i)%></OPTION>
						<%end if
					next%>
					</SELECT>
					<input type="hidden" name="hidBusyoNm_N" value="<%=xTemp%>"></td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">給与区分</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
					<SELECT name="selKyuyo" style="HEIGHT: 21px;WIDTH: 90px;">
					<%
						call csMakeList(agstrKyuyoKbnNm,0,1,agDataTbl(19,0),false,3)
					%>	
					</SELECT></td></tr> 
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">新単価開始日</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
					<SELECT name="selNengo4" style="HEIGHT: 21px;WIDTH: 55px;" onchange="ChkKoumoku();">
					<OPTION value=""></OPTION>
					<%call afSeekNengo(agDataTbl(20,0),apstrDefNengo,apstrDefYear,apstrDefMonth,apstrDefDay)
					for i=0 to ubound(agNengoTbl,2)
						if cstr(agNengoTbl(0,i)) = cstr(apstrDefNengo) then%>
							<OPTION SELECTED value="<%=agNengoTbl(1,i) & agNengoTbl(2,i)%>"><%=agNengoTbl(0,i)%></OPTION>
						<%else%>
							<OPTION value="<%=agNengoTbl(1,i) & agNengoTbl(2,i)%>"><%=agNengoTbl(0,i)%></OPTION>
						<%end if
					next%></SELECT>
<%'変更 Rev 1.1.1 2001/11/26 by yamamura ----s	%>
					<input type="text" name="selYear4" style="text-align:right;HEIGHT: 20px;WIDTH: 30px;" value="<%=cstr(apstrDefYear)%>" maxlength="2">年
					<input type="text" name="selMonth4" style="text-align:right;HEIGHT: 20px;WIDTH: 30px;" value="<%=cstr(apstrDefMonth)%>" maxlength="2">月
					<input type="text" name="selDay4" style="text-align:right;HEIGHT: 20px;WIDTH: 30px;" value="<%=cstr(apstrDefDay)%>" maxlength="2">日
<%'変更 Rev 1.1.1 2001/11/26 by yamamura ----e	%>
					<input type="hidden" name="hidTankaKaishi" value="<%=agDataTbl(20,0)%>">
					<input type="hidden" name="hidTankaKaishiNm" value="">
					</td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">単価1</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidTanka1" value="<% = agDataTbl(21,0) %>" style="HEIGHT: 21px; WIDTH: 50px;text-align:right" maxlength="5">
						</td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">単価2</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidTanka2" value="<% = agDataTbl(22,0) %>" style="HEIGHT: 21px; WIDTH: 50px;text-align:right" maxlength="5">
						</td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">単価3</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidTanka3" value="<% = agDataTbl(23,0) %>" style="HEIGHT: 21px; WIDTH: 50px;text-align:right" maxlength="5">
						</td></tr>
<%'項目追加 2001/08/23 by yamamura----s%>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">単価4</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidTanka4" value="<% = agDataTbl(57,0) %>" style="HEIGHT: 21px; WIDTH: 50px;text-align:right" maxlength="5">
						</td></tr>
<%'項目追加 2001/08/23 by yamamura----e%>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">新単価1</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidTanka1_N" value="<% = agDataTbl(24,0) %>" style="HEIGHT: 21px; WIDTH: 50px;text-align:right" maxlength="5">
						</td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">新単価2</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidTanka2_N" value="<% = agDataTbl(25,0) %>" style="HEIGHT: 21px; WIDTH: 50px;text-align:right" maxlength="5">
						</td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">新単価3</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidTanka3_N" value="<% = agDataTbl(26,0) %>" style="HEIGHT: 21px; WIDTH: 50px;text-align:right" maxlength="5">
						</td></tr>
<%'項目追加 2001/08/23 by yamamura----s%>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">新単価4</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidTanka4_N" value="<% = agDataTbl(58,0) %>" style="HEIGHT: 21px; WIDTH: 50px;text-align:right" maxlength="5">
						</td></tr>
<%'項目追加 2001/08/23 by yamamura----e%>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">交通費区分</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
					<SELECT name="selKoutsuKubun" style="HEIGHT: 21px;WIDTH: 90px;">
					<%
						call csMakeList(agstrKotuhiKbnNm,0,1,agDataTbl(27,0),false,2)
					%>	
					</SELECT></td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">交通費</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidKoutsuhi" value="<% = agDataTbl(28,0) %>" style="HEIGHT: 21px; WIDTH: 50px;text-align:right" maxlength="5">
						
						<input type="hidden" name="hidSunday" value="<% = agDataTbl(29,0) %>">
						<input type="hidden" name="hidKaishi_Sun" value="<% = agDataTbl(30,0) %>">
						<input type="hidden" name="hidOwari_Sun" value="<% = agDataTbl(31,0) %>">
						<input type="hidden" name="hidMonday" value="<% = agDataTbl(32,0) %>">
						<input type="hidden" name="hidKaishi_Mon" value="<% = agDataTbl(33,0) %>">
						<input type="hidden" name="hidOwari_Mon" value="<% = agDataTbl(34,0) %>">
						<input type="hidden" name="hidTuesday" value="<% = agDataTbl(35,0) %>">
						<input type="hidden" name="hidKaishi_Tue" value="<% = agDataTbl(36,0) %>">
						<input type="hidden" name="hidOwari_Tue" value="<% = agDataTbl(37,0) %>">
						<input type="hidden" name="hidWednesday" value="<% = agDataTbl(38,0) %>">
						<input type="hidden" name="hidKaishi_Wed" value="<% = agDataTbl(39,0) %>">
						<input type="hidden" name="hidOwari_Wed" value="<% = agDataTbl(40,0) %>">
						<input type="hidden" name="hidThursday" value="<% = agDataTbl(41,0) %>">
						<input type="hidden" name="hidKaishi_Thu" value="<% = agDataTbl(42,0) %>">
						<input type="hidden" name="hidOwari_Thu" value="<% = agDataTbl(43,0) %>">
						<input type="hidden" name="hidFriday" value="<% = agDataTbl(44,0) %>">
						<input type="hidden" name="hidKaishi_Fri" value="<% = agDataTbl(45,0) %>">
						<input type="hidden" name="hidOwari_Fri" value="<% = agDataTbl(46,0) %>">
						<input type="hidden" name="hidSaturday" value="<% = agDataTbl(47,0) %>">
						<input type="hidden" name="hidKaishi_Sat" value="<% = agDataTbl(48,0) %>">
						<input type="hidden" name="hidOwari_Sat" value="<% = agDataTbl(49,0) %>">
						<input type="hidden" name="hidSyukusai" value="<% = agDataTbl(50,0) %>">
						<input type="hidden" name="hidKaishi_Syu" value="<% = agDataTbl(51,0) %>">
						<input type="hidden" name="hidOwari_Syu" value="<% = agDataTbl(52,0) %>">
						
						<input type="hidden" name="hidBKaishi_Sun" value="<% = agDataTbl(COL_BKINM_S_SUN,0) %>">
						<input type="hidden" name="hidBOwari_Sun" value="<% = agDataTbl(COL_BKINM_O_SUN,0) %>">
						<input type="hidden" name="hidBKaishi_Mon" value="<% = agDataTbl(COL_BKINM_S_MON,0) %>">
						<input type="hidden" name="hidBOwari_Mon" value="<% = agDataTbl(COL_BKINM_O_MON,0) %>">
						<input type="hidden" name="hidBKaishi_Tue" value="<% = agDataTbl(COL_BKINM_S_TUE,0) %>">
						<input type="hidden" name="hidBOwari_Tue" value="<% = agDataTbl(COL_BKINM_O_TUE,0) %>">
						<input type="hidden" name="hidBKaishi_Wed" value="<% = agDataTbl(COL_BKINM_S_WED,0) %>">
						<input type="hidden" name="hidBOwari_Wed" value="<% = agDataTbl(COL_BKINM_O_WED,0) %>">
						<input type="hidden" name="hidBKaishi_Thu" value="<% = agDataTbl(COL_BKINM_S_THU,0) %>">
						<input type="hidden" name="hidBOwari_Thu" value="<% = agDataTbl(COL_BKINM_O_THU,0) %>">
						<input type="hidden" name="hidBKaishi_Fri" value="<% = agDataTbl(COL_BKINM_S_FRI,0) %>">
						<input type="hidden" name="hidBOwari_Fri" value="<% = agDataTbl(COL_BKINM_O_FRI,0) %>">
						<input type="hidden" name="hidBKaishi_Sat" value="<% = agDataTbl(COL_BKINM_S_SAT,0) %>">
						<input type="hidden" name="hidBOwari_Sat" value="<% = agDataTbl(COL_BKINM_O_SAT,0) %>">
						<input type="hidden" name="hidBKaishi_Syu" value="<% = agDataTbl(COL_BKINM_S_SYU,0) %>">
						<input type="hidden" name="hidBOwari_Syu" value="<% = agDataTbl(COL_BKINM_O_SYU,0) %>">
						</td></tr>
		</table>
				<p>
				<%'更新
				select case agintPhase
				case "0","1"%>
					<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
					<tr>
					<td>
						<input type="button" value="更新" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="if(afChkKakunin()){ajSubmit(9);}" id="button1" name="button1"></td>
					<td>
						<input type="button" value="勤務設定" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="if(afChkKakunin()){ajSubmit(<%=agintPhase%>);}"></td>
					<td>
						<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></td>
					<td>
						<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" onclick="ajSetDate();ajSubmit(7);" id="button2" name="button2" <% = apstrEnable %>></td>
					<td align="center">
						<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="ajSubmit(4);" id="button2" name="btnCopyAdd"></td>
					</table>
				<%case "2","3","4"
					if agintPhase="4" then
						xTemp = 2
					else
						xTemp = agintPhase
					end if
				'新規登録%>
					<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
					<tr align="center">
					<td>
						<input type="button" value="登録" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="if(afChkShinki()){ajSubmit(8);}"></td>
					<td>
						<input type="button" value="勤務設定" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="if(afChkShinki()){ajSubmit(<%=xTemp%>);}"></td>
					<td>
						<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></td></tr>
					</table>
				<%end select%>
			</td></tr>
		</table></form></td></tr>
	</body>
	</html>
<%
end sub
%>

<%
function afGetDefault()
'************************************************************************
'*  関数名　　: function afGetDefault() 
'*  版数　　　: 001
'*  機能概要　: 初期表示の値を取得する
'*  引数　　　: xDate:9999/99/99,xNengo:年号,xYear:年,xMonth:月,xDay:日
'*  戻り値　　: xNengo:年号,xYear:年,xMonth:月,xDay:日
'*  備考　　　:
'*  更新履歴　: 2001/07/13 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************
dim xTemp
dim xDate
dim i

	xDate = left(cfSetDatetime(),10)
	select case agintPhase
	case "0"
	'更新
		for i=30 to COL_BKINM_O_SYU
			if isnull(agDataTbl(i,0)) or agDataTbl(i,0) ="" then
				agDataTbl(i,0) = "00:00"
			end if
		next
	case "1","3","4"
	'更新キャンセル,新規登録キャンセル
		redim agDataTbl(COL_LAST,0)
		agDataTbl(0,0) = Request("selKubun")
		agDataTbl(1,0) = Request("hidID")
		agDataTbl(2,0) = Request("hidSyainNm")
		agDataTbl(3,0) = Request("hidKana")
		agDataTbl(4,0) = Request("selSeibetsu")
		agDataTbl(5,0) = Request("hidBirthday")
		agDataTbl(6,0) = Request("hidYubin")
		agDataTbl(7,0) = Request("hidAddress1")
		agDataTbl(8,0) = Request("hidAddress2")
		agDataTbl(9,0) = Request("hidTel")
		agDataTbl(10,0) = Request("hidKeitai")
		agDataTbl(11,0) = Request("hidMail")
		agDataTbl(12,0) = Request("hidNyusyabi")
		agDataTbl(13,0) = Request("hidTaisyabi")
		agDataTbl(14,0) = Request("selTenpoKaishi")
		agDataTbl(15,0) = Request("selTenpo")
		agDataTbl(16,0) = Request("selBusyo")
		agDataTbl(17,0) = Request("selTenpo_N")
		agDataTbl(18,0) = Request("selBusyo_N")
		agDataTbl(19,0) = Request("selKyuyo")
		agDataTbl(20,0) = Request("hidTankakaishi")
		agDataTbl(21,0) = Request("hidTanka1")
		agDataTbl(22,0) = Request("hidTanka2")
		agDataTbl(23,0) = Request("hidTanka3")
		agDataTbl(24,0) = Request("hidTanka1_N")
		agDataTbl(25,0) = Request("hidTanka2_N")
		agDataTbl(26,0) = Request("hidTanka3_N")
		agDataTbl(27,0) = Request("selKoutsuKubun")
		agDataTbl(28,0) = Request("hidKoutsuhi")
		agDataTbl(29,0) = Request("hidSunday")
'修正 2001/09/05 by yamamura---s
		if Request("hidKaishi_Sun")="" then
			agDataTbl(30,0) = "00:00"
			agDataTbl(31,0) = "00:00"
		else	
			agDataTbl(30,0) = Request("hidKaishi_Sun")
			agDataTbl(31,0) = Request("hidOwari_Sun")
		end if
		agDataTbl(32,0) = Request("hidMonday")
		if Request("hidKaishi_Mon")="" then
			agDataTbl(33,0) = "00:00"
			agDataTbl(34,0) = "00:00"
		else	
			agDataTbl(33,0) = Request("hidKaishi_Mon")
			agDataTbl(34,0) = Request("hidOwari_Mon")
		end if
		agDataTbl(35,0) = Request("hidTuesday")
		if Request("hidKaishi_Tue")="" then
			agDataTbl(36,0) = "00:00"
			agDataTbl(37,0) = "00:00"
		else	
			agDataTbl(36,0) = Request("hidKaishi_Tue")
			agDataTbl(37,0) = Request("hidOwari_Tue")
		end if
		agDataTbl(38,0) = Request("hidWednesday")
		if Request("hidKaishi_Wed")="" then
			agDataTbl(39,0) = "00:00"
			agDataTbl(40,0) = "00:00"
		else	
			agDataTbl(39,0) = Request("hidKaishi_Wed")
			agDataTbl(40,0) = Request("hidOwari_Wed")
		end if
		agDataTbl(41,0) = Request("hidThursday")
		if Request("hidKaishi_Thu")="" then
			agDataTbl(42,0) = "00:00"
			agDataTbl(43,0) = "00:00"
		else	
			agDataTbl(42,0) = Request("hidKaishi_Thu")
			agDataTbl(43,0) = Request("hidOwari_Thu")
		end if
		agDataTbl(44,0) = Request("hidFriday")
		if Request("hidKaishi_Fri")="" then
			agDataTbl(45,0) = "00:00"
			agDataTbl(46,0) = "00:00"
		else	
			agDataTbl(45,0) = Request("hidKaishi_Fri")
			agDataTbl(46,0) = Request("hidOwari_Fri")
		end if
		agDataTbl(47,0) = Request("hidSaturday")
		if Request("hidKaishi_Sat")="" then
			agDataTbl(48,0) = "00:00"
			agDataTbl(49,0) = "00:00"
		else	
			agDataTbl(48,0) = Request("hidKaishi_Sat")
			agDataTbl(49,0) = Request("hidOwari_Sat")
		end if
		agDataTbl(50,0) = Request("hidSyukusai")
		if Request("hidKaishi_Syu")="" then
			agDataTbl(51,0) = "00:00"
			agDataTbl(52,0) = "00:00"
		else	
			agDataTbl(51,0) = Request("hidKaishi_Syu")
			agDataTbl(52,0) = Request("hidOwari_Syu")
		end if
'修正 2001/09/05 by yamamura---e
		agDataTbl(53,0) = Request("selKikon")
		agDataTbl(54,0) = Request("selKoujo")
		agDataTbl(55,0) = Request("selShift")
		agDataTbl(56,0) = Request("selOuen")
		agDataTbl(57,0) = Request("hidTanka4")
		agDataTbl(58,0) = Request("hidTanka4_N")
		
'追加 2002/04/03 by yamamura ---s
		agDataTbl(COL_BKINM_S_SUN,0) = Request("hidBKaishi_Sun")
		agDataTbl(COL_BKINM_O_SUN,0) = Request("hidBOwari_Sun")
		agDataTbl(COL_BKINM_S_MON,0) = Request("hidBKaishi_Mon")
		agDataTbl(COL_BKINM_O_MON,0) = Request("hidBOwari_Mon")
		agDataTbl(COL_BKINM_S_TUE,0) = Request("hidBKaishi_Tue")
		agDataTbl(COL_BKINM_O_TUE,0) = Request("hidBOwari_Tue")
		agDataTbl(COL_BKINM_S_WED,0) = Request("hidBKaishi_Wed")
		agDataTbl(COL_BKINM_O_WED,0) = Request("hidBOwari_Wed")
		agDataTbl(COL_BKINM_S_THU,0) = Request("hidBKaishi_Thu")
		agDataTbl(COL_BKINM_O_THU,0) = Request("hidBOwari_Thu")
		agDataTbl(COL_BKINM_S_FRI,0) = Request("hidBKaishi_Fri")
		agDataTbl(COL_BKINM_O_FRI,0) = Request("hidBOwari_Fri")
		agDataTbl(COL_BKINM_S_SAT,0) = Request("hidBKaishi_Sat")
		agDataTbl(COL_BKINM_O_SAT,0) = Request("hidBOwari_Sat")
		agDataTbl(COL_BKINM_S_SYU,0) = Request("hidBKaishi_Syu")
		agDataTbl(COL_BKINM_O_SYU,0) = Request("hidBOwari_Syu")
'追加 2002/04/03 by yamamura ---e
		
	case "2"
	'新規登録
		redim agDataTbl(COL_LAST,0)
		if cint(agintKbn) <> 1 then 
			agDataTbl(0,0) = "1"
		else
			agDataTbl(0,0) = "0"
		end if
		agDataTbl(1,0) = "0"
		agDataTbl(4,0) = "0"
		agDataTbl(5,0) = ""
		agDataTbl(12,0) = xDate
'		agDataTbl(15,0) = agTenpoTbl(0,0)
		agDataTbl(15,0) = Session("WK_BrcCD")
		agDataTbl(16,0) = agBusyoTbl(0,0)
'		agDataTbl(19,0) = "3"
		agDataTbl(19,0) = "2"
		agDataTbl(21,0) = "0"
		agDataTbl(22,0) = "0"
		agDataTbl(23,0) = "0"
		agDataTbl(24,0) = "0"
		agDataTbl(25,0) = "0"
		agDataTbl(26,0) = "0"
		agDataTbl(27,0) = "0"
		agDataTbl(28,0) = "0"
		agDataTbl(29,0) = "1"
		agDataTbl(30,0) = "00:00"
		agDataTbl(31,0) = "00:00"
		agDataTbl(32,0) = "1"
		agDataTbl(33,0) = "00:00"
		agDataTbl(34,0) = "00:00"
		agDataTbl(35,0) = "1"
		agDataTbl(36,0) = "00:00"
		agDataTbl(37,0) = "00:00"
		agDataTbl(38,0) = "1"
		agDataTbl(39,0) = "00:00"
		agDataTbl(40,0) = "00:00"
		agDataTbl(41,0) = "1"
		agDataTbl(42,0) = "00:00"
		agDataTbl(43,0) = "00:00"
		agDataTbl(44,0) = "1"
		agDataTbl(45,0) = "00:00"
		agDataTbl(46,0) = "00:00"
		agDataTbl(47,0) = "1"
		agDataTbl(48,0) = "00:00"
		agDataTbl(49,0) = "00:00"
		agDataTbl(50,0) = "1"
		agDataTbl(51,0) = "00:00"
		agDataTbl(52,0) = "00:00"
		agDataTbl(53,0) = "0"
		agDataTbl(54,0) = "0"
		agDataTbl(55,0) = "0"
		agDataTbl(56,0) = "0"
		agDataTbl(57,0) = "0"
		agDataTbl(58,0) = "0"

'追加 2002/04/03 by yamamura ---s
		agDataTbl(COL_BKINM_S_SUN,0) = "00:00"
		agDataTbl(COL_BKINM_O_SUN,0) = "00:00"
		agDataTbl(COL_BKINM_S_MON,0) = "00:00"
		agDataTbl(COL_BKINM_O_MON,0) = "00:00"
		agDataTbl(COL_BKINM_S_TUE,0) = "00:00"
		agDataTbl(COL_BKINM_O_TUE,0) = "00:00"
		agDataTbl(COL_BKINM_S_WED,0) = "00:00"
		agDataTbl(COL_BKINM_O_WED,0) = "00:00"
		agDataTbl(COL_BKINM_S_THU,0) = "00:00"
		agDataTbl(COL_BKINM_O_THU,0) = "00:00"
		agDataTbl(COL_BKINM_S_FRI,0) = "00:00"
		agDataTbl(COL_BKINM_O_FRI,0) = "00:00"
		agDataTbl(COL_BKINM_S_SAT,0) = "00:00"
		agDataTbl(COL_BKINM_O_SAT,0) = "00:00"
		agDataTbl(COL_BKINM_S_SYU,0) = "00:00"
		agDataTbl(COL_BKINM_O_SYU,0) = "00:00"
'追加 2002/04/03 by yamamura ---e

	end select
End function
%>

<%
function afSeekNengo(xDate,ByRef xNengo,ByRef xYear,ByRef xMonth,ByRef xDay)
'************************************************************************
'*  関数名　　: function afSeekNengo() 
'*  版数　　　: 001
'*  機能概要　: 西暦から和暦のデータを得る
'*  引数　　　: xDate:9999/99/99,xNengo:年号,xYear:年,xMonth:月,xDay:日
'*  戻り値　　: xNengo:年号,xYear:年,xMonth:月,xDay:日
'*  備考　　　:
'*  更新履歴　: 2001/07/13 Ver 1.0.0 版数を001とする  by 志藤
'*  更新履歴　: 2001/08/24 Ver 2.0.0 和暦換算を年月日から判断するように修正 by 山村
'************************************************************************
dim xTemp
dim i

	xNengo = ""
	xYear = ""
	xMonth = ""
	xDay = ""
	
	if isnull(xDate) then exit function
	if cstr(xDate) = "" then exit function
	
	xYear = left(xDate,4)
	xMonth = cint(mid(xDate,6,2))
	xDay = cint(right(xDate,2))
	'年号検索
	for i=0 to ubound(agNengoTbl,2)
'		if cint(xYear) >= cint(left(agNengoTbl(1,i),4)) and cint(xYear) <= cint(left(agNengoTbl(2,i),4)) then
'			xYear = cint(xYear) - cint(left(agNengoTbl(1,i),4)) + 1
'			xNengo = agNengoTbl(0,i)
'			exit for
'		end if
		if xDate >= agNengoTbl(1,i) and xDate <= agNengoTbl(2,i) then
			xYear = cint(xYear) - cint(left(agNengoTbl(1,i),4)) + 1
			xNengo = agNengoTbl(0,i)
			exit for
		end if
	next

End function
%>

<%
function afGetNengo()
'************************************************************************
'*  関数名　　: function afGetNengo() 
'*  版数　　　: 001
'*  機能概要　: 年号を取得する
'*  引数　　　: 無し
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/07/12 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************
dim xTemp

on error resume next

	afGetNengo = false
	
	xStr = "SELECT 元号名称,開始年月日,終了年月日 FROM M_元号 ORDER BY 並び順"
	select case cfMkArraySearchData(xStr,xTemp,agNengoTbl,true)
	case SQL_DATA_NONE
	'新規画面表示
		call asDisplayMsg(7)
		exit function
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		exit function	
	end select
	
	xStr = "SELECT 元号名称,開始年月日,終了年月日 FROM M_元号 ORDER BY 生年月日並び順"
	select case cfMkArraySearchData(xStr,xTemp,agNengoTbl_B,true)
	case SQL_DATA_NONE
	'新規画面表示
		call asDisplayMsg(7)
		exit function
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		exit function	
	end select

	afGetNengo = true
	
End function
%>

<%
function afGetTenpoBusyo()
'************************************************************************
'*  関数名　　: function afGetTenpoBusyo() 
'*  版数　　　: 001
'*  機能概要　: 店舗名称,部署名称を取得する
'*  引数　　　: 無し
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/07/12 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************
dim xTemp

on error resume next

	afGetTenpoBusyo = false
	
	'データベース接続
	call cfConnectDatabase
	
	xStr = "SELECT 店舗CD,店舗名称 FROM M_店舗 WHERE 企業CD = " & aglngKigyoCd	 & " ORDER BY 店舗CD"
	select case cfMkArraySearchData(xStr,xTemp,agTenpoTbl,false)
	case SQL_DATA_NONE
		call asDisplayMsg(8)
		'データベース接続解除
		call cfCloseDatabase
		exit function
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		'データベース接続解除
		call cfCloseDatabase
		exit function	
	end select
	
	xStr = "SELECT 部署CD,部署名称 FROM M_部署 WHERE 企業CD = " & aglngKigyoCd	 & " ORDER BY 部署CD"
	select case cfMkArraySearchData(xStr,xTemp,agBusyoTbl,false)
	case SQL_DATA_NONE
		call asDisplayMsg(9)
		'データベース接続解除
		call cfCloseDatabase
		exit function
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		'データベース接続解除
		call cfCloseDatabase
		exit function	
	end select

	'データベース接続解除
	call cfCloseDatabase
	
	afGetTenpoBusyo = true
End function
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
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************
	Dim apintRecCont	'更新レコード件数
on error resume next
	'データベース接続
	call cfConnectDatabase
	
	xStr ="Select 社員CD from M_社員 where 社員CD = " & aglngSyainCd 
	xStr = xStr & " and 企業CD = " & aglngKigyoCd	
	objRS.Open xStr,objConn,3,3

	if objRS.EOF then
		'データがすでに削除されている時の処理
		%>
		<html><head>
		<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
		<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
		<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
		</head><body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center><font color="red"><strong>従業員コード「<% = aglngSyainCd %>」は、他のユーザにより<br>
			データが削除されています</strong></font></center></td></tr>
			</table>
		</body>
		</html>
		<%
	else
		'データ更新
		xStr = "UPDATE M_社員 SET "
		xStr = xStr & "社員区分 = " & Request("selKubun") & ","
		xStr = xStr & "ID番号 = " & Request("hidID") & ","
		xStr = xStr & "氏名 = '" & Request("hidSyainNm") & "',"
		xStr = xStr & "ｶﾅ氏名 = '" & Request("hidKana") & "',"
		xStr = xStr & "性別 = " & Request("selSeibetsu") & ","
'項目追加 2001/08/23 by yamamura----e
		xStr = xStr & "既婚情報 = " & Request("selKikon") & ","
		xStr = xStr & "控除 = " & Request("selKoujo") & ","
		xStr = xStr & "ｼﾌﾄ用ﾗﾝｸ = " & Request("selShift") & ","
		xStr = xStr & "応援区分 = " & Request("selOuen") & ","
'項目追加 2001/08/23 by yamamura----e
		if Request("hidBirthday") = "" then
			xStr = xStr & "生年月日 = '9999/99/99',"
		else
			xStr = xStr & "生年月日 = '" & Request("hidBirthday") & "',"
		end if
		xStr = xStr & "郵便番号 = '" & Request("hidYubin") & "',"
		xStr = xStr & "住所1 = '" & Request("hidAddress1") & "',"
'		if Request("hidAddress2") = "" then
'			xStr = xStr & "住所2 = Null,"
'		else
			xStr = xStr & "住所2 = '" & Request("hidAddress2") & "',"
'		end if
		xStr = xStr & "電話番号 = '" & Request("hidTel") & "',"
'		if Request("hidKeitai") = "" then
'			xStr = xStr & "携帯電話番号 = Null,"
'		else
			xStr = xStr & "携帯電話番号 = '" & Request("hidKeitai") & "',"
'		end if
'		if Request("hidMail") = "" then
'			xStr = xStr & "ﾒｰﾙｱﾄﾞﾚｽ = Null,"
'		else
			xStr = xStr & "ﾒｰﾙｱﾄﾞﾚｽ = '" & Request("hidMail") & "',"
'		end if
		xStr = xStr & "入社年月日 = '" & Request("hidNyusyabi") & "',"
		if Request("hidTaisyabi") = "" then
			xStr = xStr & "退社年月日 = '9999/99/99',"
		else
			xStr = xStr & "退社年月日 = '" & Request("hidTaisyabi") & "',"
		end if
		if Request("selTenpoKaishi") = "" then
			xStr = xStr & "新店舗開始日 = '9999/99/99',"
		else
			xStr = xStr & "新店舗開始日 = '" & Request("selTenpoKaishi") & "',"
		end if
		xStr = xStr & "店舗CD = " & Request("selTenpo") & ","
		xStr = xStr & "部署CD = " & Request("selBusyo") & ","
		if Request("selTenpo_N") = "" then
			xStr = xStr & "新店舗CD = 0,"
		else
			xStr = xStr & "新店舗CD = " & Request("selTenpo_N") & ","
		end if
		if Request("selBusyo_N") = "" then
			xStr = xStr & "新部署CD = 0,"
		else
			xStr = xStr & "新部署CD = " & Request("selBusyo_N") & ","
		end if
		xStr = xStr & "給与区分 = " & Request("selKyuyo") & ","
		if Request("hidTankaKaishi") = "" then
			xStr = xStr & "新単価開始日 = '9999/99/99',"
		else
			xStr = xStr & "新単価開始日 = '" & Request("hidTankaKaishi") & "',"
		end if
		xStr = xStr & "単価1 = " & Request("hidTanka1") & ","
		xStr = xStr & "単価2 = " & Request("hidTanka2") & ","
		xStr = xStr & "単価3 = " & Request("hidTanka3") & ","
'項目追加 2001/08/23 by yamamura----e
		xStr = xStr & "単価4 = " & Request("hidTanka4") & ","
		xStr = xStr & "新単価4 = " & Request("hidTanka4_N") & ","
'項目追加 2001/08/23 by yamamura----e
		xStr = xStr & "新単価1 = " & Request("hidTanka1_N") & ","
		xStr = xStr & "新単価2 = " & Request("hidTanka2_N") & ","
		xStr = xStr & "新単価3 = " & Request("hidTanka3_N") & ","
		xStr = xStr & "交通費区分 = " & Request("selKoutsuKubun") & ","
		xStr = xStr & "交通費 = " & Request("hidKoutsuhi") & ","
		xStr = xStr & "出勤区分0 = " & Request("hidSunday") & ","
'		if Request("hidKaishi_Sun") = "" then
'			xStr = xStr & "出勤時間開始0 = Null,"
'			xStr = xStr & "出勤時間終了0 = Null,"
'		else
			xStr = xStr & "出勤時間開始0 = '" & afSetTime(Request("hidKaishi_Sun"),Request("hidSunday")) & "',"
			xStr = xStr & "出勤時間終了0 = '" & afSetTime(Request("hidOwari_Sun"),Request("hidSunday")) & "',"
'		end if
		xStr = xStr & "出勤区分1 = " & Request("hidMonday") & ","
'		if Request("hidKaishi_Mon") = "" then
'			xStr = xStr & "出勤時間開始1 = Null,"
'			xStr = xStr & "出勤時間終了1 = Null,"
'		else
			xStr = xStr & "出勤時間開始1 = '" & afSetTime(Request("hidKaishi_Mon"),Request("hidMonday")) & "',"
			xStr = xStr & "出勤時間終了1 = '" & afSetTime(Request("hidOwari_Mon"),Request("hidMonday")) & "',"
'		end if
		xStr = xStr & "出勤区分2 = " & Request("hidTuesday") & ","
'		if Request("hidKaishi_Tue") = "" then
'			xStr = xStr & "出勤時間開始2 = Null,"
'			xStr = xStr & "出勤時間終了2 = Null,"
'		else
			xStr = xStr & "出勤時間開始2 = '" & afSetTime(Request("hidKaishi_Tue"),Request("hidTuesday")) & "',"
			xStr = xStr & "出勤時間終了2 = '" & afSetTime(Request("hidOwari_Tue"),Request("hidTuesday")) & "',"
'		end if
		xStr = xStr & "出勤区分3 = " & Request("hidWednesday") & ","
'		if Request("hidKaishi_Wed") = "" then
'			xStr = xStr & "出勤時間開始3 = Null,"
'		else
			xStr = xStr & "出勤時間開始3 = '" & afSetTime(Request("hidKaishi_Wed"),Request("hidWednesday")) & "',"
			xStr = xStr & "出勤時間終了3 = '" & afSetTime(Request("hidOwari_Wed"),Request("hidWednesday")) & "',"
'		end if
		xStr = xStr & "出勤区分4 = " & Request("hidThursday") & ","
'		if Request("hidKaishi_Thu") = "" then
'			xStr = xStr & "出勤時間開始4 = Null,"
'			xStr = xStr & "出勤時間終了4 = Null,"
'		else
			xStr = xStr & "出勤時間開始4 = '" & afSetTime(Request("hidKaishi_Thu"),Request("hidThursday")) & "',"
			xStr = xStr & "出勤時間終了4 = '" & afSetTime(Request("hidOwari_Thu"),Request("hidThursday")) & "',"
'		end if
		xStr = xStr & "出勤区分5 = " & Request("hidFriday") & ","
'		if Request("hidKaishi_Fri") = "" then
'			xStr = xStr & "出勤時間開始5 = Null,"
'			xStr = xStr & "出勤時間終了5 = Null,"
'		else
			xStr = xStr & "出勤時間開始5 = '" & afSetTime(Request("hidKaishi_Fri"),Request("hidFriday")) & "',"
			xStr = xStr & "出勤時間終了5 = '" & afSetTime(Request("hidOwari_Fri"),Request("hidFriday")) & "',"
'		end if
		xStr = xStr & "出勤区分6 = " & Request("hidSaturday") & ","
'		if Request("hidKaishi_Sat") = "" then
'			xStr = xStr & "出勤時間開始6 = Null,"
'			xStr = xStr & "出勤時間終了6 = Null,"
'		else
			xStr = xStr & "出勤時間開始6 = '" & afSetTime(Request("hidKaishi_Sat"),Request("hidSaturday")) & "',"
			xStr = xStr & "出勤時間終了6 = '" & afSetTime(Request("hidOwari_Sat"),Request("hidSaturday")) & "',"
'		end if
		xStr = xStr & "出勤区分7 = " & Request("hidSyukusai") & ","
'		if Request("hidKaishi_Syu") = "" then
'			xStr = xStr & "出勤時間開始7 = Null,"
'			xStr = xStr & "出勤時間終了7 = Null,"
'		else
			xStr = xStr & "出勤時間開始7 = '" & afSetTime(Request("hidKaishi_Syu"),Request("hidSyukusai")) & "',"
			xStr = xStr & "出勤時間終了7 = '" & afSetTime(Request("hidOwari_Syu"),Request("hidSyukusai")) & "',"
'		end if

'追加 2002/04/03 Rev 1.4.4 by yamamura ---s
		xStr = xStr & "基本開始時間0 = '" & Request("hidBKaishi_Sun") & "',"
		xStr = xStr & "基本終了時間0 = '" & Request("hidBOwari_Sun") & "',"
		xStr = xStr & "基本開始時間1 = '" & Request("hidBKaishi_Mon") & "',"
		xStr = xStr & "基本終了時間1 = '" & Request("hidBOwari_Mon") & "',"
		xStr = xStr & "基本開始時間2 = '" & Request("hidBKaishi_Tue") & "',"
		xStr = xStr & "基本終了時間2 = '" & Request("hidBOwari_Tue") & "',"
		xStr = xStr & "基本開始時間3 = '" & Request("hidBKaishi_Wed") & "',"
		xStr = xStr & "基本終了時間3 = '" & Request("hidBOwari_Wed") & "',"
		xStr = xStr & "基本開始時間4 = '" & Request("hidBKaishi_Thu") & "',"
		xStr = xStr & "基本終了時間4 = '" & Request("hidBOwari_Thu") & "',"
		xStr = xStr & "基本開始時間5 = '" & Request("hidBKaishi_Fri") & "',"
		xStr = xStr & "基本終了時間5 = '" & Request("hidBOwari_Fri") & "',"
		xStr = xStr & "基本開始時間6 = '" & Request("hidBKaishi_Sat") & "',"
		xStr = xStr & "基本終了時間6 = '" & Request("hidBOwari_Sat") & "',"
		xStr = xStr & "基本開始時間7 = '" & Request("hidBKaishi_Syu") & "',"
		xStr = xStr & "基本終了時間7 = '" & Request("hidBOwari_Syu") & "',"
'追加 2002/04/03 Rev 1.4.4 by yamamura ---e


		xStr = xStr & "ﾕｰｻﾞID = '" & Session("LogonID") & "',"
		xStr = xStr & "更新日付 = '" & cfSetDatetime() & "'"
		xStr = xStr & " where 社員CD = " & aglngSyainCd  & " "
		xStr = xStr & "and 企業CD = " & aglngKigyoCd	
		
		objConn.EXECUTE xStr,apintRecCont
'		agintPhase = ERR.DESCRIPTION & xStr
		'HTML作成
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(6)
		end if
	end if
	'データベース接続解除
	call cfCloseDatabase
End sub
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
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************
	Dim apintRecCont	'更新レコード件数

on error resume next
	'データベース接続
	call cfConnectDatabase
	
	xStr ="DELETE from M_社員 where 社員CD = " & aglngSyainCd
	xStr = xStr & " and 企業CD = " & aglngKigyoCd	
	
	objConn.execute xStr,apintRecCont
	if err<>0 then
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(99)
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(5)
	end if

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
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************
Dim apintRecCont	'更新レコード件数
on error resume next
	
	'データベース接続
	call cfConnectDatabase
	
	'データ重複チェック
	xStr ="Select 社員CD from M_社員 where 社員CD = " & aglngSyainCd 
	xStr = xStr & " and 企業CD = " & aglngKigyoCd	
	objRS.Open xStr,objConn
	
	if objRS.EOF=false then
		%>
		<html><head>
		<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
		<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
		<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
		</head><body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center><font color="red"><strong>従業員コード「<% = aglngSyainCd %>」は登録済みです</strong></font>
				<p>
			<form action="meisai.asp" method="post" target="fraMeisai">
				<input type="hidden" name="hidPhase" value="3">
				<input type="hidden" name="hidSyainCd" value="<% = aglngSyainCd %>">
				<INPUT type="hidden" name="selKubun" value="<% = Request("selKubun") %>">
				<INPUT type="hidden" name="hidID" value="<% = Request("hidID") %>">
				<INPUT type="hidden" name="hidSyainNm" value="<% = Request("hidSyainNm") %>">
				<INPUT type="hidden" name="hidKana" value="<% = Request("hidKana") %>">
				<INPUT type="hidden" name="selSeibetsu" value="<% = Request("selSeibetsu") %>">
				<INPUT type="hidden" name="selKikon" value="<% = Request("selKikon") %>">
				<INPUT type="hidden" name="selKoujo" value="<% = Request("selKoujo") %>">
				<INPUT type="hidden" name="selShift" value="<% = Request("selShift") %>">
				<INPUT type="hidden" name="selOuen" value="<% = Request("selOuen") %>">
				<INPUT type="hidden" name="hidBirthday" value="<% = Request("hidBirthday") %>">
				<INPUT type="hidden" name="hidYubin" value="<% = Request("hidYubin") %>">
				<INPUT type="hidden" name="hidAddress1" value="<% = Request("hidAddress1") %>">
				<INPUT type="hidden" name="hidAddress2" value="<% = Request("hidAddress2") %>">
				<INPUT type="hidden" name="hidTel" value="<% = Request("hidTel") %>">
				<INPUT type="hidden" name="hidKeitai" value="<% = Request("hidKeitai") %>">
				<INPUT type="hidden" name="hidMail" value="<% = Request("hidMail") %>">
				<INPUT type="hidden" name="hidNyusyabi" value="<% = Request("hidNyusyabi") %>">
				<INPUT type="hidden" name="hidTaisyabi" value="<% = Request("hidTaisyabi") %>">
				<INPUT type="hidden" name="selTenpoKaishi" value="<% = Request("selTenpoKaishi") %>">
				<INPUT type="hidden" name="selTenpo" value="<% = Request("selTenpo") %>">
				<INPUT type="hidden" name="selBusyo" value="<% = Request("selBusyo") %>">
				<INPUT type="hidden" name="selTenpo_N" value="<% = Request("selTenpo_N") %>">
				<INPUT type="hidden" name="selBusyo_N" value="<% = Request("selBusyo_N") %>">
				<INPUT type="hidden" name="selKyuyo" value="<% = Request("selKyuyo") %>">
				<INPUT type="hidden" name="hidTankakaishi" value="<% = Request("hidTankakaishi") %>">
				<INPUT type="hidden" name="hidTanka1" value="<% = Request("hidTanka1") %>">
				<INPUT type="hidden" name="hidTanka2" value="<% = Request("hidTanka2") %>">
				<INPUT type="hidden" name="hidTanka3" value="<% = Request("hidTanka3") %>">
				<INPUT type="hidden" name="hidTanka4" value="<% = Request("hidTanka4") %>">
				<INPUT type="hidden" name="hidTanka1_N" value="<% = Request("hidTanka1_N") %>">
				<INPUT type="hidden" name="hidTanka2_N" value="<% = Request("hidTanka2_N") %>">
				<INPUT type="hidden" name="hidTanka3_N" value="<% = Request("hidTanka3_N") %>">
				<INPUT type="hidden" name="hidTanka4_N" value="<% = Request("hidTanka4_N") %>">
				<INPUT type="hidden" name="selKoutsuKubun" value="<% = Request("selKoutsuKubun") %>">
				<INPUT type="hidden" name="hidKoutsuhi" value="<% = Request("hidKoutsuhi") %>">
				<INPUT type="hidden" name="hidSunday" value="<% = Request("hidSunday") %>">
				<INPUT type="hidden" name="hidKaishi_Sun" value="<% = Request("hidKaishi_Sun") %>">
				<INPUT type="hidden" name="hidOwari_Sun" value="<% = Request("hidOwari_Sun") %>">
				<INPUT type="hidden" name="hidMonday" value="<% = Request("hidMonday") %>">
				<INPUT type="hidden" name="hidKaishi_Mon" value="<% = Request("hidKaishi_Mon") %>">
				<INPUT type="hidden" name="hidOwari_Mon" value="<% = Request("hidOwari_Mon") %>">
				<INPUT type="hidden" name="hidTuesday" value="<% = Request("hidTuesday") %>">
				<INPUT type="hidden" name="hidKaishi_Tue" value="<% = Request("hidKaishi_Tue") %>">
				<INPUT type="hidden" name="hidOwari_Tue" value="<% = Request("hidOwari_Tue") %>">
				<INPUT type="hidden" name="hidWednesday" value="<% = Request("hidWednesday") %>">
				<INPUT type="hidden" name="hidKaishi_Wed" value="<% = Request("hidKaishi_Wed") %>">
				<INPUT type="hidden" name="hidOwari_Wed" value="<% = Request("hidOwari_Wed") %>">
				<INPUT type="hidden" name="hidThursday" value="<% = Request("hidThursday") %>">
				<INPUT type="hidden" name="hidKaishi_Thu" value="<% = Request("hidKaishi_Thu") %>">
				<INPUT type="hidden" name="hidOwari_Thu" value="<% = Request("hidOwari_Thu") %>">
				<INPUT type="hidden" name="hidFriday" value="<% = Request("hidFriday") %>">
				<INPUT type="hidden" name="hidKaishi_Fri" value="<% = Request("hidKaishi_Fri") %>">
				<INPUT type="hidden" name="hidOwari_Fri" value="<% = Request("hidOwari_Fri") %>">
				<INPUT type="hidden" name="hidSaturday" value="<% = Request("hidSaturday") %>">
				<INPUT type="hidden" name="hidKaishi_Sat" value="<% = Request("hidKaishi_Sat") %>">
				<INPUT type="hidden" name="hidOwari_Sat" value="<% = Request("hidOwari_Sat") %>">
				<INPUT type="hidden" name="hidSyukusai" value="<% = Request("hidSyukusai") %>">
				<INPUT type="hidden" name="hidKaishi_Syu" value="<% = Request("hidKaishi_Syu") %>">
				<INPUT type="hidden" name="hidOwari_Syu" value="<% = Request("hidOwari_Syu") %>">
			
				<INPUT type="hidden" name="hidBKaishi_Sun" value="<% = Request("hidBKaishi_Sun") %>">
				<INPUT type="hidden" name="hidBOwari_Sun" value="<% = Request("hidBOwari_Sun") %>">
				<INPUT type="hidden" name="hidBKaishi_Mon" value="<% = Request("hidBKaishi_Mon") %>">
				<INPUT type="hidden" name="hidBOwari_Mon" value="<% = Request("hidBOwari_Mon") %>">
				<INPUT type="hidden" name="hidBKaishi_Tue" value="<% = Request("hidBKaishi_Tue") %>">
				<INPUT type="hidden" name="hidBOwari_Tue" value="<% = Request("hidBOwari_Tue") %>">
				<INPUT type="hidden" name="hidBKaishi_Wed" value="<% = Request("hidBKaishi_Wed") %>">
				<INPUT type="hidden" name="hidBOwari_Wed" value="<% = Request("hidBOwari_Wed") %>">
				<INPUT type="hidden" name="hidBKaishi_Thu" value="<% = Request("hidBKaishi_Thu") %>">
				<INPUT type="hidden" name="hidBOwari_Thu" value="<% = Request("hidBOwari_Thu") %>">
				<INPUT type="hidden" name="hidBKaishi_Fri" value="<% = Request("hidBKaishi_Fri") %>">
				<INPUT type="hidden" name="hidBOwari_Fri" value="<% = Request("hidBOwari_Fri") %>">
				<INPUT type="hidden" name="hidBKaishi_Sat" value="<% = Request("hidBKaishi_Sat") %>">
				<INPUT type="hidden" name="hidBOwari_Sat" value="<% = Request("hidBOwari_Sat") %>">
				<INPUT type="hidden" name="hidBKaishi_Syu" value="<% = Request("hidBKaishi_Syu") %>">
				<INPUT type="hidden" name="hidBOwari_Syu" value="<% = Request("hidBOwari_Syu") %>">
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
	
	'データ登録
	xStr = "INSERT INTO M_社員 ("
	xStr = xStr & "企業CD,社員CD,社員区分,ID番号,氏名,ｶﾅ氏名,性別,生年月日,郵便番号,住所1,住所2,"
	xStr = xStr & "電話番号,携帯電話番号,ﾒｰﾙｱﾄﾞﾚｽ,入社年月日,退社年月日,新店舗開始日,店舗CD,部署CD,"
	xStr = xStr & "新店舗CD,新部署CD,給与区分,新単価開始日,単価1,単価2,単価3,新単価1,新単価2,新単価3,交通費区分,交通費,"
	xStr = xStr & "出勤区分0,出勤時間開始0,出勤時間終了0,"
	xStr = xStr & "出勤区分1,出勤時間開始1,出勤時間終了1,"
	xStr = xStr & "出勤区分2,出勤時間開始2,出勤時間終了2,"
	xStr = xStr & "出勤区分3,出勤時間開始3,出勤時間終了3,"
	xStr = xStr & "出勤区分4,出勤時間開始4,出勤時間終了4,"
	xStr = xStr & "出勤区分5,出勤時間開始5,出勤時間終了5,"
	xStr = xStr & "出勤区分6,出勤時間開始6,出勤時間終了6,"
	xStr = xStr & "出勤区分7,出勤時間開始7,出勤時間終了7," 
'追加 2002/04/03 Rev 1.4.4 by yamamura ---s
	xStr = xStr & "基本開始時間0,基本終了時間0,"
	xStr = xStr & "基本開始時間1,基本終了時間1,"
	xStr = xStr & "基本開始時間2,基本終了時間2,"
	xStr = xStr & "基本開始時間3,基本終了時間3,"
	xStr = xStr & "基本開始時間4,基本終了時間4,"
	xStr = xStr & "基本開始時間5,基本終了時間5,"
	xStr = xStr & "基本開始時間6,基本終了時間6,"
	xStr = xStr & "基本開始時間7,基本終了時間7," 
'追加 2002/04/03 Rev 1.4.4 by yamamura ---e

'項目追加 2001/08/23 by yamamura----s
	xStr = xStr & "既婚情報,控除,ｼﾌﾄ用ﾗﾝｸ,応援区分," 
	xStr = xStr & "単価4,新単価4," 
'項目追加 2001/08/23 by yamamura----e
	xStr = xStr & "ﾕｰｻﾞID,更新日付"
	xStr = xStr & ") VALUES ("
	xStr = xStr & aglngKigyoCd & ","
	xStr = xStr & aglngSyainCd & ","
	xStr = xStr & Request("selKubun") & ","
	xStr = xStr & Request("hidID") & ","
	xStr = xStr & "'" & Request("hidSyainNm") & "',"
	xStr = xStr & "'" & Request("hidKana") & "',"
	xStr = xStr & Request("selSeibetsu") & ","
'	if Request("hidBirthday") = "" then
'		xStr = xStr & "'9999/99/99',"
'	else
		xStr = xStr & "'" & afSetDate(Request("hidBirthday")) & "',"
'	end if
	xStr = xStr & "'" & Request("hidYubin") & "',"
	xStr = xStr & "'" & Request("hidAddress1") & "',"
'	if Request("hidAddress2") = "" then
'		xStr = xStr & "Null,"
'	else
		xStr = xStr & "'" & Request("hidAddress2") & "',"
'	end if
	xStr = xStr & "'" & Request("hidTel") & "',"
'	if Request("hidKeitai") = "" then
'		xStr = xStr & "Null,"
'	else
		xStr = xStr & "'" & Request("hidKeitai") & "',"
'	end if
'	if Request("hidMail") = "" then
'		xStr = xStr & "Null,"
'	else
		xStr = xStr & "'" & Request("hidMail") & "',"
'	end if
	xStr = xStr & "'" & Request("hidNyusyabi") & "',"
'	if Request("hidTaisyabi") = "" then
'		xStr = xStr & "'9999/99/99',"
'	else
		xStr = xStr & "'" & afSetDate(Request("hidTaisyabi")) & "',"
'	end if
'	if Request("selTenpoKaishi") = "" then
'		xStr = xStr & "'9999/99/99',"
'	else
		xStr = xStr & "'" & afSetDate(Request("selTenpoKaishi")) & "',"
'	end if
	xStr = xStr & Request("selTenpo") & ","
	xStr = xStr & Request("selBusyo") & ","
	if Request("selTenpo_N") = "" then
		xStr = xStr & "0,"
	else
		xStr = xStr & Request("selTenpo_N") & ","
	end if
	if Request("selBusyo_N") = "" then
		xStr = xStr & "0,"
	else
		xStr = xStr & Request("selBusyo_N") & ","
	end if
	xStr = xStr & Request("selKyuyo") & ","
'	if Request("hidTankaKaishi") = "" then
'		xStr = xStr & "'9999/99/99',"
'	else
		xStr = xStr & "'" & afSetDate(Request("hidTankaKaishi")) & "',"
'	end if
	xStr = xStr & Request("hidTanka1") & ","
	xStr = xStr & Request("hidTanka2") & ","
	xStr = xStr & Request("hidTanka3") & ","
	xStr = xStr & Request("hidTanka1_N") & ","
	xStr = xStr & Request("hidTanka2_N") & ","
	xStr = xStr & Request("hidTanka3_N") & ","
	xStr = xStr & Request("selKoutsuKubun") & ","
	xStr = xStr & Request("hidKoutsuhi") & ","
	xStr = xStr & Request("hidSunday") & ","
'	if Request("hidKaishi_Sun") = "" then
'		xStr = xStr & "Null,Null,"
'	else
		xStr = xStr & "'" & afSetTime(Request("hidKaishi_Sun"),Request("hidSunday")) & "',"
		xStr = xStr & "'" & afSetTime(Request("hidOwari_Sun"),Request("hidSunday")) & "',"
'	end if
	xStr = xStr & Request("hidMonday") & ","
'	if Request("hidKaishi_Mon") = "" then
'		xStr = xStr & "Null,Null,"
'	else
		xStr = xStr & "'" & afSetTime(Request("hidKaishi_Mon"),Request("hidMonday")) & "',"
		xStr = xStr & "'" & afSetTime(Request("hidOwari_Mon"),Request("hidMonday")) & "',"
'	end if
	xStr = xStr & Request("hidTuesday") & ","
'	if Request("hidKaishi_Tue") = "" then
'		xStr = xStr & "Null,Null,"
'	else
		xStr = xStr & "'" & afSetTime(Request("hidKaishi_Tue"),Request("hidTuesday")) & "',"
		xStr = xStr & "'" & afSetTime(Request("hidOwari_Tue"),Request("hidTuesday")) & "',"
'	end if
	xStr = xStr & Request("hidWednesday") & ","
'	if Request("hidKaishi_Wed") = "" then
'		xStr = xStr & "Null,Null,"
'	else
		xStr = xStr & "'" & afSetTime(Request("hidKaishi_Wed"),Request("hidWednesday")) & "',"
		xStr = xStr & "'" & afSetTime(Request("hidOwari_Wed"),Request("hidWednesday")) & "',"
'	end if
	xStr = xStr & Request("hidThursday") & ","
'	if Request("hidKaishi_Thu") = "" then
'		xStr = xStr & "Null,Null,"
'	else
		xStr = xStr & "'" & afSetTime(Request("hidKaishi_Thu"),Request("hidThursday")) & "',"
		xStr = xStr & "'" & afSetTime(Request("hidOwari_Thu"),Request("hidThursday")) & "',"
'	end if
	xStr = xStr & Request("hidFriday") & ","
'	if Request("hidKaishi_Fri") = "" then
'		xStr = xStr & "Null,Null,"
'	else
		xStr = xStr & "'" & afSetTime(Request("hidKaishi_Fri"),Request("hidFriday")) & "',"
		xStr = xStr & "'" & afSetTime(Request("hidOwari_Fri"),Request("hidFriday")) & "',"
'	end if
	xStr = xStr & Request("hidSaturday") & ","
'	if Request("hidKaishi_Sat") = "" then
'		xStr = xStr & "Null,Null,"
'	else
		xStr = xStr & "'" & afSetTime(Request("hidKaishi_Sat"),Request("hidSaturday")) & "',"
		xStr = xStr & "'" & afSetTime(Request("hidOwari_Sat"),Request("hidSaturday")) & "',"
'	end if
	xStr = xStr & Request("hidSyukusai") & ","
'	if Request("hidKaishi_Syu") = "" then
'		xStr = xStr & "Null,Null,"
'	else
		xStr = xStr & "'" & afSetTime(Request("hidKaishi_Syu"),Request("hidSyukusai")) & "',"
		xStr = xStr & "'" & afSetTime(Request("hidOwari_Syu"),Request("hidSyukusai")) & "',"
'	end if

'追加 2002/04/03 Rev 1.4.4 by yamamura ---s
		xStr = xStr & "'" & Request("hidBKaishi_Sun") & "',"
		xStr = xStr & "'" & Request("hidBOwari_Sun") & "',"
		xStr = xStr & "'" & Request("hidBKaishi_Mon") & "',"
		xStr = xStr & "'" & Request("hidBOwari_Mon") & "',"
		xStr = xStr & "'" & Request("hidBKaishi_Tue") & "',"
		xStr = xStr & "'" & Request("hidBOwari_Tue") & "',"
		xStr = xStr & "'" & Request("hidBKaishi_Wed") & "',"
		xStr = xStr & "'" & Request("hidBOwari_Wed") & "',"
		xStr = xStr & "'" & Request("hidBKaishi_Thu") & "',"
		xStr = xStr & "'" & Request("hidBOwari_Thu") & "',"
		xStr = xStr & "'" & Request("hidBKaishi_Fri") & "',"
		xStr = xStr & "'" & Request("hidBOwari_Fri") & "',"
		xStr = xStr & "'" & Request("hidBKaishi_Sat") & "',"
		xStr = xStr & "'" & Request("hidBOwari_Sat") & "',"
		xStr = xStr & "'" & Request("hidBKaishi_Syu") & "',"
		xStr = xStr & "'" & Request("hidBOwari_Syu") & "',"
'追加 2002/04/03 Rev 1.4.4 by yamamura ---e


'項目追加 2001/08/23 by yamamura----s
	xStr = xStr & Request("selKikon") & ","
	xStr = xStr & Request("selKoujo") & ","
	xStr = xStr & Request("selShift") & ","
	xStr = xStr & Request("selOuen") & ","
	xStr = xStr & Request("hidTanka4") & ","
	xStr = xStr & Request("hidTanka4_N") & ","
'項目追加 2001/08/23 by yamamura----e
	xStr = xStr & "'" & Session("LogonID") & "',"
	xStr = xStr & "'" & cfSetDateTime() & "')"

'	Response.Write xstr
	objConn.EXECUTE xStr,apintRecCont
	'HTML作成
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(4)
	end if
	
	'データベース接続解除
	call cfCloseDatabase
	
End sub
%>

<%
Sub asSetName()
'************************************************************************
'*  関数名　　: asSetName() 
'*  版数　　　: 001
'*  機能概要　: 区分名等のセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/04/02 Ver 1.0.0 版数を001とする  by 山村
'************************************************************************
	
	'社員区分名称
	if cint(agintKbn)=1 then
		redim agstrSyainKbnNm(1,2)
		agstrSyainKbnNm(0,0) = 0  
		agstrSyainKbnNm(0,1) = 1  
		agstrSyainKbnNm(0,2) = 2  
		agstrSyainKbnNm(1,0) = "社員"  
		agstrSyainKbnNm(1,1) = "パート"  
		agstrSyainKbnNm(1,2) = "アルバイト"  
	else
		redim agstrSyainKbnNm(1,1)
		agstrSyainKbnNm(0,0) = 1  
		agstrSyainKbnNm(0,1) = 2  
		agstrSyainKbnNm(1,0) = "パート"  
		agstrSyainKbnNm(1,1) = "アルバイト"  
	end if	
	'性別名称
	agstrSeibetuNm(0,0) = 0 
	agstrSeibetuNm(0,1) = 1
	agstrSeibetuNm(1,0) = "男" 
	agstrSeibetuNm(1,1) = "女" 
	'既婚区分名称
	agstrKikonKbnNm(0,0) = 0
	agstrKikonKbnNm(0,1) = 1
	agstrKikonKbnNm(1,0) = "未婚"
	agstrKikonKbnNm(1,1) = "既婚"
	'控除区分名称  
	agstrKojoKbnNm(0,0) = 0
	agstrKojoKbnNm(0,1) = 1
	agstrKojoKbnNm(1,0) = "無"
	agstrKojoKbnNm(1,1) = "有"
	'ｼﾌﾄﾗﾝｸ名称
	agstrShiftRankNm(0,0) = 0
	agstrShiftRankNm(0,1) = 1 
	agstrShiftRankNm(0,2) = 2
	agstrShiftRankNm(1,0) = "Ａ" 
	agstrShiftRankNm(1,1) = "Ｂ" 
	agstrShiftRankNm(1,2) = "Ｃ" 
	'応援区分名称
	agstrOuenKbnNm(0,0) = 0	
	agstrOuenKbnNm(0,1) = 1	
	agstrOuenKbnNm(1,0) = "無"	
	agstrOuenKbnNm(1,1) = "有"	
	'給与区分名称
	agstrKyuyoKbnNm(0,0) = 0
	agstrKyuyoKbnNm(0,1) = 1
	agstrKyuyoKbnNm(0,2) = 2
	agstrKyuyoKbnNm(1,0) = "月給"
	agstrKyuyoKbnNm(1,1) = "日給"
	agstrKyuyoKbnNm(1,2) = "時給"
	'交通費区分名称	
	agstrKotuhiKbnNm(0,0) = 0
	agstrKotuhiKbnNm(0,1) = 1
	agstrKotuhiKbnNm(1,0) = "月単位"
	agstrKotuhiKbnNm(1,1) = "日単位"
	
end Sub
%>

<%
function asGetShimeF() 
'************************************************************************
'*  関数名　　: Sub asGetShimeF()
'*  版数　　　: 001
'*  機能概要　: 締ファイル取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/10/04 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xStr 
Dim xTempData()
Dim xTemp
Dim apstrTempDay
Dim	apstrShimeDay
Dim	apintGetudoFlg
Dim	apstrShimeDayPA
Dim	apintGetudoFlgPA
	
	asGetShimeF = false	'初期化
	
	xStr = "SELECT "
	xStr = xStr & "CASE "
	xStr = xStr & "WHEN B_勤怠締F.締年月度 IS NULL OR B_勤怠締F.締年月度='' THEN '0' "
	xStr = xStr & "ELSE B_勤怠締F.締年月度 "
	xStr = xStr & "END, "
	xStr = xStr & "CASE "
	xStr = xStr & "WHEN B_勤怠締F.締年月度PA IS NULL OR B_勤怠締F.締年月度PA='' THEN '0' "
	xStr = xStr & "ELSE B_勤怠締F.締年月度PA "
	xStr = xStr & "END, "
	xStr = xStr & "M_勤怠基本.締日, "
	xStr = xStr & "M_勤怠基本.締日PA, "
	xStr = xStr & "M_勤怠基本.月度ﾌﾗｸﾞ, "
	xStr = xStr & "M_勤怠基本.月度ﾌﾗｸﾞPA "
	xStr = xStr & "FROM M_勤怠基本 LEFT JOIN B_勤怠締F ON M_勤怠基本.企業CD = B_勤怠締F.企業CD "
	xStr = xStr & "WHERE M_勤怠基本.企業CD=" & aglngKigyoCd

	select case cfMkArraySearchData(xStr,xTemp,xTempData,true)
	case SQL_SUCCESS
	case SQL_DATA_NONE
		'call asDisplayMsg(2)
		agstrLastShime = ""
		agstrLastShimePA = ""
		asGetShimeF = true	'戻値ｾｯﾄ
		exit function
	case SQL_NG
		call asDisplayMsg(99)
		exit function
	end select

	'締日より、締日の範囲を探す
	if xTempData(0,0)="0" then
		agstrLastShime = ""
	else
		call csGetGetudoDate(xTempData(0,0),cint(xTempData(2,0)),cint(xTempData(4,0)),apstrTempDay,agstrLastShime)			'月度開始日･終了日取得
'		call csGetGetudoDate(xTempData(0,0),cint(xTempData(2,0)),cint(xTempData(3,0)),apstrTempDay,agstrLastShime)			'月度開始日･終了日取得
	end if
	
	if xTempData(1,0)="0" then
		agstrLastShimePA = ""
	else
		call csGetGetudoDate(xTempData(1,0),cint(xTempData(3,0)),cint(xTempData(5,0)),apstrTempDay,agstrLastShimePA)			'月度開始日･終了日取得
'		call csGetGetudoDate(xTempData(1,0),cint(xTempData(4,0)),cint(xTempData(5,0)),apstrTempDay,agstrLastShimePA)			'月度開始日･終了日取得
	end if

	asGetShimeF = true	'戻値ｾｯﾄ
			
end function
%>

<%
function afSetTime(xTime,xFlg)
'************************************************************************
'*  関数名　　: afSetTime() 
'*  版数　　　: 001
'*  機能概要　: 時間の再セット
'*  引数　　　: xTime:時間 xFlg:出勤区分
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/04/02 Ver 1.0.0 版数を001とする  by 山村
'************************************************************************

	if cint(xFlg)=1 then
		afSetTime = ""
	else
		afSetTime = xTime
	end if
	
end function
%>

<%
function afSetDate(xDate)
'************************************************************************
'*  関数名　　: afSetDate() 
'*  版数　　　: 001
'*  機能概要　: 日付の再セット
'*  引数　　　: xDate:日付 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/04/02 Ver 1.0.0 版数を001とする  by 山村
'************************************************************************

	if xDate="" then
		afSetDate = "9999/99/99"
	else
		afSetDate = xDate
	end if
	
end function
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "店舗が他のユーザにより削除されています"
	'Ins Hayashida 2001/11/21 -S-
	case 2
		apstrMsg = "締情報の取得に失敗しました"
	'Ins Hayashida 2001/11/21 -E-
	case 4
		apstrMsg = "登録が終了しました"
	case 5
		apstrMsg = "削除が終了しました"
	case 6
		apstrMsg = "更新が終了しました"
	case 7
		apstrMsg = "年号が取得できませんでした"
	case 8
		apstrMsg = "店舗が登録されていません"
	case 9
		apstrMsg = "部署が登録されていません"
	case 99
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select	
	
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
				<font color="red"><strong><%=apstrMsg%></strong></font>
				</center></td></tr>
		</table>
	</body>
	</html>
	<% 

End sub
%>




