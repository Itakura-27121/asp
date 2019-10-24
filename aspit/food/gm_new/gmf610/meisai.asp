<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: メイン画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/07/12 Ver 001 版数を001とする  by 志藤
'*  更新履歴　　　: 2001/08/23 Ver 002 項目追加 by ヤマムラ
'*                : 2005/03/16 Ver 5.3.16 項目追加 by 後藤
'*                : 2005/04/25 Ver 5.4.25 FC対応。
'*                                        勤怠締チェックにB_勤怠締集計FとB_勤怠締Fの
'*                                        店舗指定のファイルを使用するように修正
'*                                                                by 後藤
'*                : 2006/05/17 Ver 6.5.18 管理区分の項目追加
'*                                        従業員承認機能の実装
'*                                        改造部分のFC対応 by T.Yoshimura
'*                : 2007/01/25 Ver 7.1.25 項目追加(単価UP適用区分,新単価UP適用区分,日給,新日給)
'*																				by 姫原
'*                : 2007/11/29 Rev 7.11.29 シフトパターンでのシフト時間選択機能追加 by 安倍
'*                : 2009/12/15 Rev 9.12.15 休憩自動打刻対応 by Seike
'*				  : 2010/07/22 Rev 10.7.22 選択社員店舗情報取得時バグ修正(新規は処理不要) by M.Iiduka
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
const NAME_MAXLENGTH=24
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%


	'ﾌｨｰﾙﾄﾞ用変数
	Dim aglngSyainCd		'社員コード
	Dim agintPhase			'ﾌｪｰｽﾞ
	Dim agDataTbl()			'社員マスタ配列
	Dim agNengoTbl()		'年号配列
	Dim agNengoTbl_B()		'年号配列(生年月日並び順)
	Dim agTenpoTbl()		'店舗配列
	DIm agBusyoTbl()		'部署配列
	Dim agKanriKbnTbl()		'管理区分配列
	Dim agKigyoTbl()		'企業配列
	Dim agstrSyainKbnNm()	'社員区分名称
	Dim agstrSeibetuNm(1,1)		'性別名称
	Dim agstrKikonKbnNm(1,1)	'既婚区分名称
	Dim agstrKojoKbnNm(1,1)		'控除区分名称
	Dim agstrShiftRankNm(1,2)	'ｼﾌﾄﾗﾝｸ名称
	Dim agstrOuenKbnNm(1,1)		'応援区分名称
	Dim agstrKyuyoKbnNm(1,2)	'給与区分名称
	Dim agstrKotuhiKbnNm(1,1)	'交通費区分名称
	Dim agstrKanriKbnNm	'管理区分名称
	Dim agintKbn			'店舗区分
	Dim agintShoninKbn		'本部承認区分
	Dim agstrLastShime		'締日TO
	Dim agstrLastShimePA	'締日PATO
	Dim aglngKigyoCd
	Dim agstrTankaGatudo			'新単価開始日の月度
	Dim aglngTenpoCd				'店舗CD
	Dim agstrShime()				'勤怠締配列
	Dim aglngShimeCnt				'検索勤怠締数
	Dim agstrShimeShukei()			'勤怠締集計配列
	Dim aglngShimeShukeiCnt			'検索勤怠締集計数
	Dim agstrKintaiK()				'勤怠基本マスタ
	Dim agstrShuttaikinKbn(1,1)		'出退勤管理区分
	Dim aglngFcOwnerKigyoCd			'FCｵｰﾅｰ企業CD
	Dim aglngKigyoCnt				'検索企業数
	Dim aglngTenpoCnt				'検索店舗数
	Dim aglngBusyoCnt				'検索部署数
	Dim aglngKanriKbnCnt			'検索管理区分数
	'▼Rev 9.12.15	add▼
	Dim agstrHeitenTenpoName		'■閉店した店舗名称■
	Dim agstrNewHeitenTenpoName		'■閉店した店舗名称■
	'▲by Seike		end▲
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
	Const COL_BKINM_T_SUN = 78
	Const COL_BKINM_T_MON = 79
	Const COL_BKINM_T_TUE = 80
	Const COL_BKINM_T_WED = 81
	Const COL_BKINM_T_THU = 82
	Const COL_BKINM_T_FRI = 83
	Const COL_BKINM_T_SAT = 84
	Const COL_BKINM_T_SYU = 85
	'▼Rev 9.12.15	upd▼
	'Const COL_LAST = 91
	Const COL_LAST = 107
	'▲by Seike		end▲
	Const COL_KIGYO_CD = 86

	'▼Rev 9.12.15	add▼
	Const COL_AUTOKYUKEI_S_SUN = 92
	Const COL_AUTOKYUKEI_T_SUN = 93
	Const COL_AUTOKYUKEI_S_MON = 94
	Const COL_AUTOKYUKEI_T_MON = 95
	Const COL_AUTOKYUKEI_S_TUE = 96
	Const COL_AUTOKYUKEI_T_TUE = 97
	Const COL_AUTOKYUKEI_S_WED = 98
	Const COL_AUTOKYUKEI_T_WED = 99
	Const COL_AUTOKYUKEI_S_THU = 100
	Const COL_AUTOKYUKEI_T_THU = 101
	Const COL_AUTOKYUKEI_S_FRI = 102
	Const COL_AUTOKYUKEI_T_FRI = 103
	Const COL_AUTOKYUKEI_S_SAT = 104
	Const COL_AUTOKYUKEI_T_SAT = 105
	Const COL_AUTOKYUKEI_S_SYU = 106
	Const COL_AUTOKYUKEI_T_SYU = 107
	'▲by Seike		end▲
	
	'メイン
	call asMain
	
sub asMain()
Dim xTempData()
Dim xTemp
Dim apstrTempDay

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'ﾌｨｰﾙﾄﾞ設定
	aglngSyainCd = Request("hidSyainCd")		'社員コード

	if Request("hidFcOwnerKigyoCd") <> "" then
		aglngKigyoCd = Request("selKigyo")
		aglngFcOwnerKigyoCd = Request("hidFcOwnerKigyoCd")
	else
		aglngKigyoCd = Session("WK_ComCD")
		aglngFcOwnerKigyoCd = ""
	end if
	
	if aglngFcOwnerKigyoCd = "" then
		xStr = "SELECT 店舗区分 FROM M_店舗 WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & Session("WK_BrcCD")
	else
		xStr = "SELECT 店舗区分 FROM M_店舗 WHERE 企業CD = " & aglngFcOwnerKigyoCd & " AND 店舗CD = " & Session("WK_BrcCD")
	end if

	select case cfMkArraySearchData(xStr,xTemp,xTempData,true)
	case SQL_SUCCESS
		agintKbn = xTempData(0,0)
	case SQL_DATA_NONE
		call asDisplayMsg(1)
		exit sub
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "asMain(meisai.asp):" & Err.Description & ":" & xStr, "Error", "gmf610")
		call asDisplayMsg(99)
		exit sub
	end select

	if aglngFcOwnerKigyoCd = "" then
		xStr = "SELECT 本部承認区分 FROM M_勤怠基本 WHERE 企業CD=" & aglngKigyoCd
	else
		if aglngKigyoCd <> "" then
			xStr = "SELECT 本部承認区分 FROM M_勤怠基本 WHERE 企業CD=" & aglngKigyoCd
		else
			'SQL文作成(本部承認区分取得)
			xStr = "SELECT SUM(本部承認区分) FROM M_勤怠基本"
			xStr = xStr & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & aglngFcOwnerKigyoCd
			xStr = xStr & " GROUP BY 企業CD) FC_店舗 ON M_勤怠基本.企業CD=FC_店舗.企業CD"
		end if
	end if
	select case cfMkArraySearchData(xStr,xTemp,xTempData,true)
	case SQL_SUCCESS
		if isNull(xTempData(0,0)) = false then
			if cint(xTempData(0,0)) > 0 then
				agintShoninKbn = 1
			else
				agintShoninKbn = 0
			end if
		else
			agintShoninKbn = 0
		end if
	case SQL_DATA_NONE
		call asDisplayMsg(10)
		exit sub
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "asMain(meisai.asp):" & Err.Description & ":" & xStr, "Error", "gmf610")
		call asDisplayMsg(99)
		exit sub
	end select

	'フェイズ設定
	agintPhase = Request("hidPhase")
	If afSetName = False Then
		Exit Sub
	End If

	'勤怠締F取得
	if Request("hidTankaKaishi") <> "" then
		if agintPhase = 8 or agintPhase = 9 then
			if not afChkShime() then 
				call asShimeNGHTML
				exit sub
			end if
		end if
	end if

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
'*            : 2005/03/16 Ver 5.3.16 項目追加 by 後藤
'*            : 2005/04/25 Ver 5.4.25 FC対応。
'*                                    勤怠締チェックにB_勤怠締集計FとB_勤怠締Fの
'*                                    店舗指定のファイルを使用するように修正
'*                                                            by 後藤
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
		frmKakunin.hidKihonTanka_N.disabled = true;
		frmKakunin.hidTanka1_N.disabled = true;
		frmKakunin.hidTanka2_N.disabled = true;
		frmKakunin.hidTanka3_N.disabled = true;
		frmKakunin.hidTanka4_N.disabled = true;
		frmKakunin.hidDaily_N.disabled = true;
		frmKakunin.hidUpKbn_N[0].disabled = true;
		frmKakunin.hidUpKbn_N[1].disabled = true;
		frmKakunin.hidUpKbn_N[2].disabled = true;
	}else{
		frmKakunin.hidKihonTanka_N.disabled = false;
		frmKakunin.hidTanka1_N.disabled = false;
		frmKakunin.hidTanka2_N.disabled = false;
		frmKakunin.hidTanka3_N.disabled = false;
		frmKakunin.hidTanka4_N.disabled = false;
		frmKakunin.hidDaily_N.disabled = false;
		frmKakunin.hidUpKbn_N[0].disabled = false;
		frmKakunin.hidUpKbn_N[1].disabled = false;
		frmKakunin.hidUpKbn_N[2].disabled = false;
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

	//企業名称チェック
<%	if agintPhase <> 0 and agintPhase <> 1 and aglngFcOwnerKigyoCd <> "" then %>
	frmKakunin.hidKigyoNm.value = frmKakunin.selKigyo.options[frmKakunin.selKigyo.selectedIndex].text;
<%	end if	%>


	//店舗名称チェック
<%	if cint(agintKbn)=1 then	%>
<%	else %>
<%		If Trim(CStr(aglngFcOwnerKigyoCd)) = "" Then %>
	if (frmKakunin.selTenpo.value != <% = Session("WK_BrcCD") %>){
		if (frmKakunin.selTenpo_N.value != <% = Session("WK_BrcCD") %>){
			alert("店舗、新店舗のいずれかに自店舗を設定してください");
			frmKakunin.selTenpo.focus();
			return false;
		}
	}
<%		End If %>
<%	end if %>

	frmKakunin.hidTenpoNm.value = frmKakunin.selTenpo.options[frmKakunin.selTenpo.selectedIndex].text;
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

	//基本単価チェック
	if (frmKakunin.hidKihonTanka.value == ''){frmKakunin.hidKihonTanka.value = 0;}
	if (csFuncIsBlank(document.frmKakunin.hidKihonTanka,"基本単価")==false){return false;}
	if (csFuncToHankaku(document.frmKakunin.hidKihonTanka)==false){return false;}
	if (csFuncIsNumeric2(document.frmKakunin.hidKihonTanka,5,0)==false){return false;}
	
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
	//単価4チェック
	if (frmKakunin.hidTanka4.value == ''){frmKakunin.hidTanka4.value = 0;}
	if (csFuncIsBlank(document.frmKakunin.hidTanka4,"単価4")==false){return false;}
	if (csFuncToHankaku(document.frmKakunin.hidTanka4)==false){return false;}
	if (csFuncIsNumeric2(document.frmKakunin.hidTanka4,5,0)==false){return false;}
	
	//日給チェック
	if (frmKakunin.hidDaily.value == ''){frmKakunin.hidDaily.value = 0;}
	if (csFuncIsBlank(document.frmKakunin.hidDaily,"日給")==false){return false;}
	if (csFuncToHankaku(document.frmKakunin.hidDaily)==false){return false;}
	if (csFuncIsNumeric2(document.frmKakunin.hidDaily,5,0)==false){return false;}

	if (frmKakunin.hidTanka1_N.disabled == false){

		//新基本単価チェック
		if (frmKakunin.hidKihonTanka_N.value == ''){frmKakunin.hidKihonTanka_N.value = 0;}
		if (csFuncIsBlank(document.frmKakunin.hidKihonTanka_N,"新基本単価")==false){return false;}
		if (csFuncToHankaku(document.frmKakunin.hidKihonTanka_N)==false){return false;}
		if (csFuncIsNumeric2(document.frmKakunin.hidKihonTanka_N,5,0)==false){return false;}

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

		//新日給チェック
		if (frmKakunin.hidDaily_N.value == ''){frmKakunin.hidDaily_N.value = 0;}
		if (csFuncIsBlank(document.frmKakunin.hidDaily_N,"新日給")==false){return false;}
		if (csFuncToHankaku(document.frmKakunin.hidDaily_N)==false){return false;}
		if (csFuncIsNumeric2(document.frmKakunin.hidDaily_N,5,0)==false){return false;}}
	else {
		document.frmKakunin.hidKihonTanka_N.value = 0;
		document.frmKakunin.hidTanka1_N.value = 0;
		document.frmKakunin.hidTanka2_N.value = 0;	
		document.frmKakunin.hidTanka3_N.value = 0;
		document.frmKakunin.hidTanka4_N.value = 0;	
		document.frmKakunin.hidDaily_N.value = 0;
		document.frmKakunin.hidUpKbn_N.value = 0;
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
//▽▼ Rev9.12.16 ▼▽
function ajKyukeiTime(){
	
	if (document.frmKakunin.selShuttaikin.value == 1){
		//配列化
		var jKinmuKaishiTime = new Array(7);
		var jKinmuOwariTime = new Array(7);
		var jKyukeiKaishiTime = new Array(7);
		var jKyukeiTime = new Array(7);
		var jKyukeiOwariTime = new Array(7);
		var jYoubimei = new Array(7);
		//□■　基本勤務開始時間　■□
		jKinmuKaishiTime[0] = ajLeft(document.frmKakunin.hidBKaishi_Sun.value) + ajRight(document.frmKakunin.hidBKaishi_Sun.value)
		jKinmuKaishiTime[1] = ajLeft(document.frmKakunin.hidBKaishi_Mon.value) + ajRight(document.frmKakunin.hidBKaishi_Mon.value)
		jKinmuKaishiTime[2] = ajLeft(document.frmKakunin.hidBKaishi_Tue.value) + ajRight(document.frmKakunin.hidBKaishi_Tue.value)
		jKinmuKaishiTime[3] = ajLeft(document.frmKakunin.hidBKaishi_Wed.value) + ajRight(document.frmKakunin.hidBKaishi_Wed.value)
		jKinmuKaishiTime[4] = ajLeft(document.frmKakunin.hidBKaishi_Thu.value) + ajRight(document.frmKakunin.hidBKaishi_Thu.value)
		jKinmuKaishiTime[5] = ajLeft(document.frmKakunin.hidBKaishi_Fri.value) + ajRight(document.frmKakunin.hidBKaishi_Fri.value)
		jKinmuKaishiTime[6] = ajLeft(document.frmKakunin.hidBKaishi_Sat.value) + ajRight(document.frmKakunin.hidBKaishi_Sat.value)
		jKinmuKaishiTime[7] = ajLeft(document.frmKakunin.hidBKaishi_Syu.value) + ajRight(document.frmKakunin.hidBKaishi_Syu.value)
		//□■　基本勤務終了時間　■□
		jKinmuOwariTime[0] = ajLeft(document.frmKakunin.hidBOwari_Sun.value) + ajRight(document.frmKakunin.hidBOwari_Sun.value)
		jKinmuOwariTime[1] = ajLeft(document.frmKakunin.hidBOwari_Mon.value) + ajRight(document.frmKakunin.hidBOwari_Mon.value)
		jKinmuOwariTime[2] = ajLeft(document.frmKakunin.hidBOwari_Tue.value) + ajRight(document.frmKakunin.hidBOwari_Tue.value)
		jKinmuOwariTime[3] = ajLeft(document.frmKakunin.hidBOwari_Wed.value) + ajRight(document.frmKakunin.hidBOwari_Wed.value)
		jKinmuOwariTime[4] = ajLeft(document.frmKakunin.hidBOwari_Thu.value) + ajRight(document.frmKakunin.hidBOwari_Thu.value)
		jKinmuOwariTime[5] = ajLeft(document.frmKakunin.hidBOwari_Fri.value) + ajRight(document.frmKakunin.hidBOwari_Fri.value)
		jKinmuOwariTime[6] = ajLeft(document.frmKakunin.hidBOwari_Sat.value) + ajRight(document.frmKakunin.hidBOwari_Sat.value)
		jKinmuOwariTime[7] = ajLeft(document.frmKakunin.hidBOwari_Syu.value) + ajRight(document.frmKakunin.hidBOwari_Syu.value)
		//□■　休憩開始時間　■□
		jKyukeiKaishiTime[0] = ajLeft(document.frmKakunin.hidAKaishi_Sun.value) + ajRight(document.frmKakunin.hidAKaishi_Sun.value)
		jKyukeiKaishiTime[1] = ajLeft(document.frmKakunin.hidAKaishi_Mon.value) + ajRight(document.frmKakunin.hidAKaishi_Mon.value)
		jKyukeiKaishiTime[2] = ajLeft(document.frmKakunin.hidAKaishi_Tue.value) + ajRight(document.frmKakunin.hidAKaishi_Tue.value)
		jKyukeiKaishiTime[3] = ajLeft(document.frmKakunin.hidAKaishi_Wed.value) + ajRight(document.frmKakunin.hidAKaishi_Wed.value)
		jKyukeiKaishiTime[4] = ajLeft(document.frmKakunin.hidAKaishi_Thu.value) + ajRight(document.frmKakunin.hidAKaishi_Thu.value)
		jKyukeiKaishiTime[5] = ajLeft(document.frmKakunin.hidAKaishi_Fri.value) + ajRight(document.frmKakunin.hidAKaishi_Fri.value)
		jKyukeiKaishiTime[6] = ajLeft(document.frmKakunin.hidAKaishi_Sat.value) + ajRight(document.frmKakunin.hidAKaishi_Sat.value)
		jKyukeiKaishiTime[7] = ajLeft(document.frmKakunin.hidAKaishi_Syu.value) + ajRight(document.frmKakunin.hidAKaishi_Syu.value)
		//□■　休憩時間Check配列　■□
		jKyukeiTime[0] = document.frmKakunin.hidAKaishi_Sun.value
		jKyukeiTime[1] = document.frmKakunin.hidAKaishi_Mon.value
		jKyukeiTime[2] = document.frmKakunin.hidAKaishi_Tue.value
		jKyukeiTime[3] = document.frmKakunin.hidAKaishi_Wed.value
		jKyukeiTime[4] = document.frmKakunin.hidAKaishi_Thu.value
		jKyukeiTime[5] = document.frmKakunin.hidAKaishi_Fri.value
		jKyukeiTime[6] = document.frmKakunin.hidAKaishi_Sat.value
		jKyukeiTime[7] = document.frmKakunin.hidAKaishi_Syu.value
		//□■　休憩終了時間　■□
		jKyukeiOwariTime[0] = ajLeft(document.frmKakunin.hidAOwari_Sun.value) + ajRight(document.frmKakunin.hidAOwari_Sun.value)
		jKyukeiOwariTime[1] = ajLeft(document.frmKakunin.hidAOwari_Mon.value) + ajRight(document.frmKakunin.hidAOwari_Mon.value)
		jKyukeiOwariTime[2] = ajLeft(document.frmKakunin.hidAOwari_Tue.value) + ajRight(document.frmKakunin.hidAOwari_Tue.value)
		jKyukeiOwariTime[3] = ajLeft(document.frmKakunin.hidAOwari_Wed.value) + ajRight(document.frmKakunin.hidAOwari_Wed.value)
		jKyukeiOwariTime[4] = ajLeft(document.frmKakunin.hidAOwari_Thu.value) + ajRight(document.frmKakunin.hidAOwari_Thu.value)
		jKyukeiOwariTime[5] = ajLeft(document.frmKakunin.hidAOwari_Fri.value) + ajRight(document.frmKakunin.hidAOwari_Fri.value)
		jKyukeiOwariTime[6] = ajLeft(document.frmKakunin.hidAOwari_Sat.value) + ajRight(document.frmKakunin.hidAOwari_Sat.value)
		jKyukeiOwariTime[7] = ajLeft(document.frmKakunin.hidAOwari_Syu.value) + ajRight(document.frmKakunin.hidAOwari_Syu.value)
		
		//▼Loop - Sta▼
		for(xCnt = 0 ; xCnt < 8 ; xCnt++) {
		
		
			//休憩開始時間が無しではない時(開始時間が入った時点で終了時間は入っている)
			if (jKyukeiTime[xCnt] != '' ){
				//勤務時間が無しではない時(00時00分～00時00分)
				if (jKinmuKaishiTime[xCnt] + jKinmuOwariTime[xCnt] != 0){
					
					//休憩開始時間と休憩終了時間が同じ
					if (jKyukeiOwariTime[xCnt] == jKyukeiKaishiTime[xCnt]){
						alert('出勤管理の場合、基本勤務時間内に休憩時間をおさめて下さい。')
						document.frmKakunin.selShuttaikin.focus();
						return	false;
					}
					//勤務時間が日をまたぐ時
					if (jKinmuKaishiTime[xCnt] > jKinmuOwariTime[xCnt]) {
						jKinmuOwariTime[xCnt]		=	jKinmuOwariTime[xCnt]		+	2400
						if (jKyukeiKaishiTime[xCnt] < jKinmuKaishiTime[xCnt]){
							jKyukeiKaishiTime[xCnt]	=	jKyukeiKaishiTime[xCnt]	+	2400
						}
						if (jKyukeiOwariTime[xCnt] < jKinmuKaishiTime[xCnt]){
							jKyukeiOwariTime[xCnt]	=	jKyukeiOwariTime[xCnt]	+	2400
						}
					}
					//休憩開始時間が休憩終了時間より遅い→NG
					if (jKyukeiOwariTime[xCnt] < jKyukeiKaishiTime[xCnt]){
						alert('出勤管理の場合、基本勤務時間内に休憩時間をおさめて下さい。')
						document.frmKakunin.selShuttaikin.focus();
						return	false;
					}
					//休憩開始時間が出勤より早い→NG
					if (jKyukeiKaishiTime[xCnt] < jKinmuKaishiTime[xCnt]){
						alert('出勤管理の場合、基本勤務時間内に休憩時間をおさめて下さい。')
						document.frmKakunin.selShuttaikin.focus();
						return	false;
					}
					//休憩開始時間が退勤より遅い→NG
					if (jKyukeiKaishiTime[xCnt] > jKinmuOwariTime[xCnt]){
						alert('出勤管理の場合、基本勤務時間内に休憩時間をおさめて下さい。')
						document.frmKakunin.selShuttaikin.focus();
						return	false;
					}
					//休憩終了時間が時間が出勤より早い→NG
					if (jKyukeiOwariTime[xCnt] < jKinmuKaishiTime[xCnt]){
						alert('出勤管理の場合、基本勤務時間内に休憩時間をおさめて下さい。')
						document.frmKakunin.selShuttaikin.focus();
						return	false;
					}
					//休憩終了時間が退勤より遅い→NG
					if (jKyukeiOwariTime[xCnt] > jKinmuOwariTime[xCnt]){
						alert('出勤管理の場合、基本勤務時間内に休憩時間をおさめて下さい。')
						document.frmKakunin.selShuttaikin.focus();
						return	false;
					}
				//勤務基本時間無の時→NG
				}else{
					alert('出勤管理の場合、基本勤務時間内に休憩時間をおさめて下さい。')
					document.frmKakunin.selShuttaikin.focus();
					return	false;
				}
			}
		}
		//▲Loop - End▲	
	}
	return true;
}
//簡易版Left
function ajLeft(jStr){
	if (jStr != ''){
		jStr = jStr.substr(0,2)
		if (jStr.substr(0,1) != '0'){
			jStr = parseInt(jStr) * 100
		}else{
			jStr = jStr.substr(1,1)
			jStr = parseInt(jStr) * 100
		}
	}
	return jStr;
}
//簡易版Right
function ajRight(jStr){
	if (jStr != ''){
		jStr = jStr.substr(3,2)
		if (jStr != '00'){
			jStr = parseInt(jStr) * 1
		}else{
			jStr = 0;
		}
	}
	return jStr;
}
//▲△by Seike end△▲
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
'*            : 2005/03/16 Ver 5.3.16 項目追加 by 後藤
'*            : 2005/04/25 Ver 5.4.25 FC対応。 by 後藤
'*            : 2006/05/12 Ver 6.5.18 管理区分の項目追加 by T.Yoshimura
'*            : 2009/12/15 Rev 9.12.15 休憩自動打刻対応 by Seike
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
	xStr = xStr & "既婚情報,控除,ｼﾌﾄ用ﾗﾝｸ,応援区分,単価4,新単価4,"
	xStr = xStr & "基本開始時間0,基本終了時間0,"
	xStr = xStr & "基本開始時間1,基本終了時間1,"
	xStr = xStr & "基本開始時間2,基本終了時間2,"
	xStr = xStr & "基本開始時間3,基本終了時間3,"
	xStr = xStr & "基本開始時間4,基本終了時間4,"
	xStr = xStr & "基本開始時間5,基本終了時間5,"
	xStr = xStr & "基本開始時間6,基本終了時間6,"
	xStr = xStr & "基本開始時間7,基本終了時間7,"
	xStr = xStr & "出退勤管理区分,"
	xStr = xStr & "基本単価,"
	xStr = xStr & "新基本単価,"
	xStr = xStr & "基本勤務時間0,"
	xStr = xStr & "基本勤務時間1,"
	xStr = xStr & "基本勤務時間2,"
	xStr = xStr & "基本勤務時間3,"
	xStr = xStr & "基本勤務時間4,"
	xStr = xStr & "基本勤務時間5,"
	xStr = xStr & "基本勤務時間6,"
	xStr = xStr & "基本勤務時間7,"
	xStr = xStr & "企業CD"
	xStr = xStr & ",管理区分,"
	xStr = xStr & "日給,新日給,単価UP適用区分,新単価UP適用区分,"
	'▼Rev 9.12.14	add▼
	xStr = xStr & "休憩開始時間0,休憩終了時間0,"
	xStr = xStr & "休憩開始時間1,休憩終了時間1,"
	xStr = xStr & "休憩開始時間2,休憩終了時間2,"
	xStr = xStr & "休憩開始時間3,休憩終了時間3,"
	xStr = xStr & "休憩開始時間4,休憩終了時間4,"
	xStr = xStr & "休憩開始時間5,休憩終了時間5,"
	xStr = xStr & "休憩開始時間6,休憩終了時間6,"
	xStr = xStr & "休憩開始時間7,休憩終了時間7"
	'▲by Seike		end▲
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
		Call csOutputLogTxt(Err.Number, "asGetMeisai(meisai.asp):" & Err.Description & ":" & xStr, "Error", "gmf610")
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
'*            : 2005/03/16 Ver 5.3.16 項目追加 by 後藤
'*            : 2005/04/25 Ver 5.4.25 FC対応。 by 後藤
'*            : 2006/05/15 Ver 6.5.18 管理区分の項目追加 by T.Yoshimura
'*            : 2009/12/15 Rev 9.12.15 休憩自動打刻対応 by Seike
'*            : 2010/07/22 Rev 10.7.22 選択社員店舗情報取得時バグ修正(新規は処理不要) by M.Iiduka
'************************************************************************
Dim apstrEnable
Dim i
Dim xTemp
Dim xTemp2
dim apstrDefNengo		'デフォルト年Go!
dim apstrDefYear		'デフォルト年
dim apstrDefMonth		'デフォルト月
dim apstrDefDay			'デフォルト日
dim xTempListValue		'csChgSecondListValue文字列
'▼Rev 9.12.15	add▼
Dim xTenpoflg	'■閉店店舗フラグ■
'▲by Seike		end▲

	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if	
	'年号取得
	if afGetNengo = false then exit sub
	'店舗,部署取得
	if aglngFcOwnerKigyoCd = "" then
		if afGetTenpoBusyo = false then exit sub
	else
		if afGetKigyoTenpoBusyoFC = false then exit sub
		
		call afSetMakeSecondArray()

	end if

	'デフォルト設定
	call afGetDefault()

	if CStr(agintPhase)<>"2" then '新規は↓処理不要
		'■閉店店舗情報■
		if afGetHeitenTenpoInfo = false then exit sub
	end if
'HTML作成
	call asHTML_HEADDER

	if aglngFcOwnerKigyoCd <> "" then
		'更新、更新キャンセル時
		if agintPhase = "0" or agintPhase = "1" then
			xTempListValue = "csChgSecondListValue(frmKakunin.selTenpo,0," & agDataTbl(15,0) & ",false,false,valTenpo,txtTenpo,cntTenpo);"& _
				    "csChgSecondListValue(frmKakunin.selBusyo,0," & agDataTbl(16,0) & ",false,false,valBusyo,txtBusyo,cntBusyo);" & _
					"csChgSecondListValue(frmKakunin.selTenpo_N,0," & agDataTbl(17,0) & ",false,false,valTenpo_N,txtTenpo_N,cntTenpo_N);" & _
					"csChgSecondListValue(frmKakunin.selBusyo_N,0," & agDataTbl(18,0) & ",false,false,valBusyo_N,txtBusyo_N,cntBusyo_N);"
			xTempListValue = xTempListValue & "csChgSecondListValue(frmKakunin.selKanriKubun,0," & agDataTbl(87,0) & ",false,false,valKanriKbn,txtKanriKbn,cntKanriKbn);"
		%>
			<body OnLoad="frmKakunin.hidSyainNm.focus();ChkKoumoku();<%=xTempListValue%>">
		<% else 
			xTempListValue = "csChgSecondListValue(frmKakunin.selTenpo,frmKakunin.selKigyo.selectedIndex," & agDataTbl(15,0) & ",false,false,valTenpo,txtTenpo,cntTenpo);"& _
				    "csChgSecondListValue(frmKakunin.selBusyo,frmKakunin.selKigyo.selectedIndex," & agDataTbl(16,0) & ",false,false,valBusyo,txtBusyo,cntBusyo);" & _
					"csChgSecondListValue(frmKakunin.selTenpo_N,frmKakunin.selKigyo.selectedIndex," & agDataTbl(17,0) & ",false,false,valTenpo_N,txtTenpo_N,cntTenpo_N);" & _
					"csChgSecondListValue(frmKakunin.selBusyo_N,frmKakunin.selKigyo.selectedIndex," & agDataTbl(18,0) & ",false,false,valBusyo_N,txtBusyo_N,cntBusyo_N);"
			xTempListValue = xTempListValue & "csChgSecondListValue(frmKakunin.selKanriKubun,frmKakunin.selKigyo.selectedIndex," & agDataTbl(87,0) & ",false,false,valKanriKbn,txtKanriKbn,cntKanriKbn);"
		%>
			<body OnLoad="frmKakunin.hidSyainCd.focus();ChkKoumoku();<%=xTempListValue%>">
		<%end if %>
	<% else
		if agintPhase = "0" or agintPhase = "1" then
		'更新、更新キャンセル時%>
			<body OnLoad="frmKakunin.hidSyainNm.focus();ChkKoumoku();">
		<%else%>
			<body OnLoad="frmKakunin.hidSyainCd.focus();ChkKoumoku();">
		<%end if%>
	<%end if %>
	<table align="center" border="0" cellPadding="0" cellSpacing="2">
	<tr><td>
		<form action="shift.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
	<%'更新
	select case agintPhase
	case "0","1"%>
		<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px">
		<tr>
		<td>
		<%'▽▼ Rev9.12.16 ▼▽--upd(ajKyukeiTime追加)%>
			<input type="button" value="更新" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="if(afChkKakunin()){if(ajKyukeiTime()==true){ajSubmit(9);}}" id="button1" name="button1"></td>
		<%'▲△by Seike end△▲%>
		<td>
			<input type="button" value="勤務設定" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="if(afChkKakunin()){ajSubmit(<%=agintPhase%>);}"></td>
		<td>
		<%if aglngFcOwnerKigyoCd <> "" then%>
			<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1" onclick = "frmKakunin.reset();<%=xTempListValue%>;ChkKoumoku()"></td>
		<%else%>
			<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1" onclick="frmKakunin.reset();ChkKoumoku()"></td>
		<%end if%>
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
		<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px">
		<tr align="center">
		<td>
		<%'▽▼ Rev9.12.16 ▼▽--upd(ajKyukeiTime追加)%>
			<input type="button" value="登録" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="if(afChkShinki()){if(ajKyukeiTime()==true){ajSubmit(8);}}"></td>
		<%'▲△by Seike end△▲%>
		<td>
			<input type="button" value="勤務設定" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="if(afChkShinki()){ajSubmit(<%=xTemp%>);}"></td>
		<td>
		<%if aglngFcOwnerKigyoCd <> "" then%>
			<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset2" name="reset2" onclick = "frmKakunin.reset();<%=xTempListValue%>;ChkKoumoku()"></td></tr>
		<%else%>
			<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1" onclick="frmKakunin.reset();ChkKoumoku()"></td></tr>
		<%end if%>
		</table>
	<%end select%>
		<br>

		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">			
				<input type="hidden" name="hidPhase">
				<table WIDTH="530px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<% if aglngFcOwnerKigyoCd <> "" then%>
					<tr>
						<td width="34%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">企業名称</font></td>
						<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
					<% if agintPhase = "0" or agintPhase = "1" then
					'更新、更新キャンセル時%>
						<% =agKigyoTbl(1,0) %><input type="hidden" name="selKigyo" value="<% = agKigyoTbl(0,0) %>">
						<% xTemp = agKigyoTbl(1,0) %>
					<%else%>
						<select size="1" id="KigyoCdList" name="selKigyo" style="WIDTH:215px" align="left"
						onchange="csChgSecondListValue(frmKakunin.selTenpo,frmKakunin.selKigyo.selectedIndex,null,false,false,valTenpo,txtTenpo,cntTenpo);
						csChgSecondListValue(frmKakunin.selBusyo,frmKakunin.selKigyo.selectedIndex,null,false,false,valBusyo,txtBusyo,cntBusyo);
						csChgSecondListValue(frmKakunin.selTenpo_N,frmKakunin.selKigyo.selectedIndex,null,false,false,valTenpo_N,txtTenpo_N,cntTenpo_N);
						csChgSecondListValue(frmKakunin.selBusyo_N,frmKakunin.selKigyo.selectedIndex,null,false,false,valBusyo_N,txtBusyo_N,cntBusyo_N);<%
						%>csChgSecondListValue(frmKakunin.selKanriKubun,frmKakunin.selKigyo.selectedIndex,null,false,false,valKanriKbn,txtKanriKbn,cntKanriKbn);<%
						%>">

						<%
						call csMakeList(agKigyoTbl,0,1,agDataTbl(COL_KIGYO_CD,0),false,aglngKigyoCnt)

						xTemp=""
						for i=0 to ubound(agKigyoTbl,2)
							if cstr(agDataTbl(COL_KIGYO_CD,0)) = cstr(agKigyoTbl(0,i)) then
								xTemp = agKigyoTbl(1,i)
							end if
						next%>
						</select>
					<%end if%>
					<input type="hidden" name="hidKigyoNm" value="<%=xTemp%>"></td></tr>
				<%end if%>

				<tr>
					<td width="33%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">従業員コード</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<% if agintPhase = "0" or agintPhase = "1" then
				'更新、更新キャンセル時%>
					　<% = aglngSyainCd %><input type="hidden" name="hidSyainCd" value="<% = aglngSyainCd %>">
				<%else%>
					<input maxlength="8" type="text" name="hidSyainCd" value="<% = aglngSyainCd %>" style="HEIGHT: 21px; WIDTH: 70px;text-align:right">
					<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
				<%end if%>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">氏名</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
						<input name="hidSyainNm" value="<% = agDataTbl(2,0) %>" style="HEIGHT: 21px; WIDTH: 260px" maxlength="20">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>   
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ｶﾅ氏名</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
						<input name="hidKana" value="<% = agDataTbl(3,0) %>" style="HEIGHT: 21px; WIDTH: 260px;" maxlength="20">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">従業員区分</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
					<SELECT name="selKubun" style="HEIGHT: 21px;WIDTH: 90px;">
					<%	if cint(agintKbn) = 1 then
							call csMakeList(agstrSyainKbnNm,0,1,agDataTbl(0,0),false,3)
						else
							call csMakeList(agstrSyainKbnNm,0,1,agDataTbl(0,0),false,2)
						end if
					%>	
					</SELECT>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">管理区分</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
					<SELECT name="selKanriKubun" style="HEIGHT: 21px;WIDTH: 260px;">
<%
						Dim xKanriKbnSelected
						xKanriKbnSelected = agDataTbl(87,0)
						if (IsNull(xKanriKbnSelected) OR IsEmpty(xKanriKbnSelected) OR xKanriKbnSelected = "0") then
							xKanriKbnSelected = "NOSELECT"
						end if
						if IsArray(agstrKanriKbnNm) then
							Dim agintKanriKbnCnt
							agintKanriKbnCnt = UBound(agstrKanriKbnNm, 2) - LBound(agstrKanriKbnNm, 2) + 1
							call csMakeList(agstrKanriKbnNm,0,1,xKanriKbnSelected,true,agintKanriKbnCnt)
						else
%>						<OPTION VALUE=NOSELECT selected>選択なし</OPTION><%
						end if
%>
					</SELECT></td></tr>
					<input name="hidID" value="<% = agDataTbl(1,0) %>" type="hidden" ></td></tr>   
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">性別</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
					<SELECT name="selSeibetsu" style="HEIGHT: 21px;WIDTH:60px;">
					<%
						call csMakeList(agstrSeibetuNm,0,1,agDataTbl(4,0),false,2)
					%>	
					</SELECT></td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">既婚情報</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
					<SELECT name="selKikon" style="HEIGHT: 21px;WIDTH:60px;">
					<%
						call csMakeList(agstrKikonKbnNm,0,1,agDataTbl(53,0),false,2)
					%>	
					</SELECT></td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">控除</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
					<SELECT name="selKoujo" style="HEIGHT: 21px;WIDTH:60px;">
					<%
						call csMakeList(agstrKojoKbnNm,0,1,agDataTbl(54,0),false,2)
					%>	
					</SELECT></td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ｼﾌﾄ用ﾗﾝｸ</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
					<SELECT name="selShift" style="HEIGHT: 21px;WIDTH:60px;">
					<%
						call csMakeList(agstrShiftRankNm,0,1,agDataTbl(55,0),false,3)
					%>	
					</SELECT></td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">応援区分</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
					<SELECT name="selOuen" style="HEIGHT: 21px;WIDTH:60px;">
					<%
						call csMakeList(agstrOuenKbnNm,0,1,agDataTbl(56,0),false,2)
					%>	
					</SELECT></td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">出勤管理区分</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
					<SELECT name="selShuttaikin" style="HEIGHT: 21px;WIDTH:90px;">
					<%
						call csMakeList(agstrShuttaikinKbn,0,1,agDataTbl(75,0),false,2)
					%>	
					</SELECT></td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">生年月日</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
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
					<input type="text" name="selYear" style="text-align:right;HEIGHT: 20px;WIDTH: 30px;" value="<%=cstr(apstrDefYear)%>" maxlength="2">年
					<input type="text" name="selMonth" style="text-align:right;HEIGHT: 20px;WIDTH: 30px;" value="<%=cstr(apstrDefMonth)%>" maxlength="2">月
					<input type="text" name="selDay" style="text-align:right;HEIGHT: 20px;WIDTH: 30px;" value="<%=cstr(apstrDefDay)%>" maxlength="2">日
					<input type="hidden" name="hidBirthday" value="<%=agDataTbl(5,0)%>">
					<input type="hidden" name="hidBirthdayNm" value="">
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">郵便番号</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
						<input name="hidYubin" value="<% = agDataTbl(6,0) %>" style="HEIGHT: 21px; WIDTH: 75px;" maxlength="8">
						(例) 999-9999</td></tr>    
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">住所1</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
						<input name="hidAddress1" value="<% = agDataTbl(7,0) %>" style="HEIGHT: 21px; WIDTH: 250px;" maxlength="50">
						</td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">住所2</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
						<input name="hidAddress2" value="<% = agDataTbl(8,0) %>" style="HEIGHT: 21px; WIDTH: 250px;" maxlength="50">
						</td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">電話番号</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
						<input name="hidTel" value="<% = agDataTbl(9,0) %>" style="HEIGHT: 21px; WIDTH: 100px;" maxlength="12">
						(例) 999-999-9999</td></tr>    
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">携帯電話番号</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
						<input name="hidKeitai" value="<% = agDataTbl(10,0) %>" style="HEIGHT: 21px; WIDTH: 105px;" maxlength="13">
						(例) 999-9999-9999</td></tr>    
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒｰﾙｱﾄﾞﾚｽ</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
						<input name="hidMail" value="<% = agDataTbl(11,0) %>" style="HEIGHT: 21px; WIDTH: 300px;" maxlength="50">
						</td></tr>    
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">入社年月日</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
					<SELECT name="selNengo1" style="HEIGHT: 21px;WIDTH: 55px;" >
					<%call afSeekNengo(agDataTbl(12,0),apstrDefNengo,apstrDefYear,apstrDefMonth,apstrDefDay)
					for i=0 to ubound(agNengoTbl,2)
						if agNengoTbl(0,i) = apstrDefNengo then%>
							<OPTION SELECTED value="<%=agNengoTbl(1,i) & agNengoTbl(2,i)%>"><%=agNengoTbl(0,i)%></OPTION>
						<%else%>
							<OPTION value="<%=agNengoTbl(1,i) & agNengoTbl(2,i)%>"><%=agNengoTbl(0,i)%></OPTION>
						<%end if
					next%></SELECT>
					<input type="text" name="selYear1" style="text-align:right;HEIGHT: 20px;WIDTH: 30px;" value="<%=cstr(apstrDefYear)%>" maxlength="2">年
					<input type="text" name="selMonth1" style="text-align:right;HEIGHT: 20px;WIDTH: 30px;" value="<%=cstr(apstrDefMonth)%>" maxlength="2">月
					<input type="text" name="selDay1" style="text-align:right;HEIGHT: 20px;WIDTH: 30px;" value="<%=cstr(apstrDefDay)%>" maxlength="2">日
					<input type="hidden" name="hidNyusyabi" value="<%=agDataTbl(12,0)%>">
					<input type="hidden" name="hidNyusyabiNm" value="">
					<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">退社年月日</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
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
					<input type="text" name="selYear2" style="text-align:right;HEIGHT: 20px;WIDTH: 30px;" value="<%=cstr(apstrDefYear)%>" maxlength="2">年
					<input type="text" name="selMonth2" style="text-align:right;HEIGHT: 20px;WIDTH: 30px;" value="<%=cstr(apstrDefMonth)%>" maxlength="2">月
					<input type="text" name="selDay2" style="text-align:right;HEIGHT: 20px;WIDTH: 30px;" value="<%=cstr(apstrDefDay)%>" maxlength="2">日
					<input type="hidden" name="hidTaisyabi" value="<%=agDataTbl(13,0)%>">
					<input type="hidden" name="hidTaisyabiNm" value="">
					</td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">新店舗開始日</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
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
					<input type="text" name="selYear3" style="text-align:right;HEIGHT: 20px;WIDTH: 30px;" value="<%=cstr(apstrDefYear)%>" maxlength="2">年
					<input type="text" name="selMonth3" style="text-align:right;HEIGHT: 20px;WIDTH: 30px;" value="<%=cstr(apstrDefMonth)%>" maxlength="2">月
					<input type="text" name="selDay3" style="text-align:right;HEIGHT: 20px;WIDTH: 30px;" value="<%=cstr(apstrDefDay)%>" maxlength="2">日
					<input type="hidden" name="selTenpoKaishi" value="<%=agDataTbl(14,0)%>">
					<input type="hidden" name="selTenpoKaishiNm" value="">
					</td></tr>
				<tr height="22px">
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗名称</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">

					<SELECT name="selTenpo" style="HEIGHT: 21px;WIDTH: 200px;">
					<%
					'▼Rev 9.12.15	upd▼　'■以前データが閉店店舗だった時は店舗を追加するように変更■
					xTenpoflg = 1	'■閉店店舗フラグOn■
					xTemp=""
					for i=0 to ubound(agTenpoTbl,2)
						if cstr(agDataTbl(15,0)) = cstr(agTenpoTbl(0,i)) then
							xTenpoflg = 0	'■閉店店舗フラグOff■
							xTemp = agTenpoTbl(1,i)%>
							<OPTION value="<%=agTenpoTbl(0,i)%>" SELECTED><%=agTenpoTbl(1,i)%></OPTION>
						<%else%>
							<OPTION value="<%=agTenpoTbl(0,i)%>"><%=agTenpoTbl(1,i)%></OPTION>
						<%end if
					next
					'■閉店店舗の時は店舗追加■
					if xTenpoflg = 1 then%>
						<OPTION value="<%=cstr(agDataTbl(15,0))%>" SELECTED><%=agstrHeitenTenpoName%></OPTION>
					<%end if
					'▲by Seike		end▲
					%>
					</SELECT>

					<input type="hidden" name="hidTenpoNm" value="<%=xTemp%>"></td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">部署名称</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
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
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">新店舗名称</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
					<SELECT name="selTenpo_N" style="HEIGHT: 21px;WIDTH: 200px;">
					<OPTION value=""></OPTION>
					<%
					'▼Rev 9.12.15	upd▼　'■以前データが閉店店舗だった時は店舗を追加するように変更■
					'■新店舗設定がある時のみ■
					if clng(agDataTbl(17,0)) <> 0 then
						xTenpoflg = 1	'■閉店店舗フラグOn■
					else
						xTenpoflg = 0	'■閉店店舗フラグOff■
					end if
					xTemp=""
					for i=0 to ubound(agTenpoTbl,2)
						if cstr(agDataTbl(17,0)) = cstr(agTenpoTbl(0,i)) then
							xTenpoflg = 0	'■閉店店舗フラグOff■
							xTemp = agTenpoTbl(1,i)%>
							<OPTION value="<%=agTenpoTbl(0,i)%>" SELECTED><%=agTenpoTbl(1,i)%></OPTION>
						<%else%>
							<OPTION value="<%=agTenpoTbl(0,i)%>"><%=agTenpoTbl(1,i)%></OPTION>
						<%end if
					next
					'■閉店店舗の時は店舗追加■
					if xTenpoflg = 1 then%>
						<OPTION value="<%=cstr(agDataTbl(17,0))%>" SELECTED><%=agstrNewHeitenTenpoName%></OPTION>
					<%end if
					'▲by Seike		end▲
					%>
					</SELECT>
					<input type="hidden" name="hidTenpoNm_N" value="<%=xTemp%>"></td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">新部署名称</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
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
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">給与区分</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
					<SELECT name="selKyuyo" style="HEIGHT: 21px;WIDTH: 90px;">
					<%
						call csMakeList(agstrKyuyoKbnNm,0,1,agDataTbl(19,0),false,3)
					%>	
					</SELECT></td></tr> 
				<tr>
					<td noWrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">新単価開始日</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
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
					<input type="text" name="selYear4" style="text-align:right;HEIGHT: 20px;WIDTH: 30px;" value="<%=cstr(apstrDefYear)%>" maxlength="2">年
					<input type="text" name="selMonth4" style="text-align:right;HEIGHT: 20px;WIDTH: 30px;" value="<%=cstr(apstrDefMonth)%>" maxlength="2">月
					<input type="text" name="selDay4" style="text-align:right;HEIGHT: 20px;WIDTH: 30px;" value="<%=cstr(apstrDefDay)%>" maxlength="2">日
					<input type="hidden" name="hidTankaKaishi" value="<%=agDataTbl(20,0)%>">
					<input type="hidden" name="hidTankaKaishiNm" value="">
					</td></tr>
				<tr>
					<td noWrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">基本単価</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidKihonTanka" value="<% = agDataTbl(76,0) %>" style="HEIGHT: 21px; WIDTH: 50px;text-align:right" maxlength="5">
						</td>
					<td noWrap bgcolor="Coral" align="center" width="33%"><font color="white">単価UP適用区分</font></td>
				</tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">単価1</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidTanka1" value="<% = agDataTbl(21,0) %>" style="HEIGHT: 21px; WIDTH: 50px;text-align:right" maxlength="5">
						</td>
					<%dim UPTemp(2) 
					  UPTemp(agDataTbl(90,0)) = "checked" %>
						<td noWrap bgcolor="Moccasin" rowspan=4 width="33%">
						<input type="radio" name="hidUpKbn" value="0" <% = UPTemp(0)%>>基本設定に準拠<br>
						<input type="radio" name="hidUpKbn" value="1" <% = UPTemp(1)%>>単価UP適用する<br>
						<input type="radio" name="hidUpKbn" value="2" <% = UPTemp(2)%>>単価UP適用しない
						</td>	
				</tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">単価2</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidTanka2" value="<% = agDataTbl(22,0) %>" style="HEIGHT: 21px; WIDTH: 50px;text-align:right" maxlength="5">
						</td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">単価3</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidTanka3" value="<% = agDataTbl(23,0) %>" style="HEIGHT: 21px; WIDTH: 50px;text-align:right" maxlength="5">
						</td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">単価4</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidTanka4" value="<% = agDataTbl(57,0) %>" style="HEIGHT: 21px; WIDTH: 50px;text-align:right" maxlength="5">
						</td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">日給</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
						<input name="hidDaily" value="<% = agDataTbl(88,0) %>" style="HEIGHT: 21px; WIDTH: 50px;text-align:right" maxlength="5">
						</td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">新基本単価</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidKihonTanka_N" value="<% = agDataTbl(77,0) %>" style="HEIGHT: 21px; WIDTH: 50px;text-align:right" maxlength="5">
						</td>
					<td noWrap bgcolor="Coral" align="center" width="33%"><font color="white">新単価UP適用区分</font></td>
				</tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">新単価1</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidTanka1_N" value="<% = agDataTbl(24,0) %>" style="HEIGHT: 21px; WIDTH: 50px;text-align:right" maxlength="5">
						</td>
					<%dim UPNTemp(2)
						UPNTemp(agDataTbl(91,0)) = "checked"%>
					<td bgcolor="Moccasin" rowspan=4 width="33%">
						<input type="radio" name="hidUpKbn_N" value="0" <% = UPNTemp(0)%> >基本設定に準拠<br>
						<input type="radio" name="hidUpKbn_N" value="1" <% = UPNTemp(1)%> >単価UP適用する<br>
						<input type="radio" name="hidUpKbn_N" value="2" <% = UPNTemp(2)%> >単価UP適用しない
						</td>	
				</tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">新単価2</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidTanka2_N" value="<% = agDataTbl(25,0) %>" style="HEIGHT: 21px; WIDTH: 50px;text-align:right" maxlength="5">
						</td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">新単価3</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidTanka3_N" value="<% = agDataTbl(26,0) %>" style="HEIGHT: 21px; WIDTH: 50px;text-align:right" maxlength="5">
						</td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">新単価4</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidTanka4_N" value="<% = agDataTbl(58,0) %>" style="HEIGHT: 21px; WIDTH: 50px;text-align:right" maxlength="5">
						</td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">新日給</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
						<input name="hidDaily_N" value="<% = agDataTbl(89,0) %>" style="HEIGHT: 21px; WIDTH: 50px;text-align:right" maxlength="5">
						</td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">交通費区分</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
					<SELECT name="selKoutsuKubun" style="HEIGHT: 21px;WIDTH: 90px;">
					<%
						call csMakeList(agstrKotuhiKbnNm,0,1,agDataTbl(27,0),false,2)
					%>	
					</SELECT></td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">交通費</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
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

						<input type="hidden" name="hidBKinmu_Sun" value="<% = agDataTbl(COL_BKINM_T_SUN,0) %>">
						<input type="hidden" name="hidBKinmu_Mon" value="<% = agDataTbl(COL_BKINM_T_MON,0) %>">
						<input type="hidden" name="hidBKinmu_Tue" value="<% = agDataTbl(COL_BKINM_T_TUE,0) %>">
						<input type="hidden" name="hidBKinmu_Wed" value="<% = agDataTbl(COL_BKINM_T_WED,0) %>">
						<input type="hidden" name="hidBKinmu_Thu" value="<% = agDataTbl(COL_BKINM_T_THU,0) %>">
						<input type="hidden" name="hidBKinmu_Fri" value="<% = agDataTbl(COL_BKINM_T_FRI,0) %>">
						<input type="hidden" name="hidBKinmu_Sat" value="<% = agDataTbl(COL_BKINM_T_SAT,0) %>">
						<input type="hidden" name="hidBKinmu_Syu" value="<% = agDataTbl(COL_BKINM_T_SYU,0) %>">
						<input type="hidden" name="hidFcOwnerKigyoCd" value="<% = aglngFcOwnerKigyoCd %>">
						<% if aglngFcOwnerKigyoCd = "" then %>
							<input type="hidden" name="selKigyo" value="<% = aglngKigyoCd %>">
							<input type="hidden" name="hidKigyoNm" value="">
						<% end if %>					
						<%'▼Rev 9.12.15	add▼%>
						<input type="hidden" name="hidAKaishi_Sun"	value="<% = agDataTbl(COL_AUTOKYUKEI_S_SUN,0) %>">
						<input type="hidden" name="hidAOwari_Sun"	value="<% = agDataTbl(COL_AUTOKYUKEI_T_SUN,0) %>">
						<input type="hidden" name="hidAKaishi_Mon"	value="<% = agDataTbl(COL_AUTOKYUKEI_S_MON,0) %>">
						<input type="hidden" name="hidAOwari_Mon"	value="<% = agDataTbl(COL_AUTOKYUKEI_T_MON,0) %>">
						<input type="hidden" name="hidAKaishi_Tue"	value="<% = agDataTbl(COL_AUTOKYUKEI_S_TUE,0) %>">
						<input type="hidden" name="hidAOwari_Tue"	value="<% = agDataTbl(COL_AUTOKYUKEI_T_TUE,0) %>">
						<input type="hidden" name="hidAKaishi_Wed"	value="<% = agDataTbl(COL_AUTOKYUKEI_S_WED,0) %>">
						<input type="hidden" name="hidAOwari_Wed"	value="<% = agDataTbl(COL_AUTOKYUKEI_T_WED,0) %>">
						<input type="hidden" name="hidAKaishi_Thu"	value="<% = agDataTbl(COL_AUTOKYUKEI_S_THU,0) %>">
						<input type="hidden" name="hidAOwari_Thu"	value="<% = agDataTbl(COL_AUTOKYUKEI_T_THU,0) %>">
						<input type="hidden" name="hidAKaishi_Fri"	value="<% = agDataTbl(COL_AUTOKYUKEI_S_FRI,0) %>">
						<input type="hidden" name="hidAOwari_Fri"	value="<% = agDataTbl(COL_AUTOKYUKEI_T_FRI,0) %>">
						<input type="hidden" name="hidAKaishi_Sat"	value="<% = agDataTbl(COL_AUTOKYUKEI_S_SAT,0) %>">
						<input type="hidden" name="hidAOwari_Sat"	value="<% = agDataTbl(COL_AUTOKYUKEI_T_SAT,0) %>">
						<input type="hidden" name="hidAKaishi_Syu"	value="<% = agDataTbl(COL_AUTOKYUKEI_S_SYU,0) %>">
						<input type="hidden" name="hidAOwari_Syu"	value="<% = agDataTbl(COL_AUTOKYUKEI_T_SYU,0) %>">
						<%'▲by Seike		end▲%>
						</td></tr>
		</table>
				<p>
				<%'更新
				select case agintPhase
				case "0","1"%>
					<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
					<tr>
					<td>
					<%'▽▼ Rev9.12.16 ▼▽--upd(ajKyukeiTime追加)%>
						<input type="button" value="更新" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="if(afChkKakunin()){if(ajKyukeiTime()==true){ajSubmit(9);}}" id="button1" name="button1"></td>
					<%'▲△by Seike end△▲%>
					<td>
						<input type="button" value="勤務設定" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="if(afChkKakunin()){ajSubmit(<%=agintPhase%>);}"></td>
					<td>
						<%if aglngFcOwnerKigyoCd <> "" then%>
						<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1" onclick = "frmKakunin.reset();<%=xTempListValue%>;ChkKoumoku()"></td>
						<%else%>
						<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1" onclick="frmKakunin.reset();ChkKoumoku()"></td>
						<%end if%>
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
					<%'▽▼ Rev9.12.16 ▼▽--upd(ajKyukeiTime追加)%>
						<input type="button" value="登録" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="if(afChkShinki()){if(ajKyukeiTime()==true){ajSubmit(8);}}"></td>
					<%'▲△by Seike end△▲%>
					<td>
						<input type="button" value="勤務設定" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="if(afChkShinki()){ajSubmit(<%=xTemp%>);}"></td>
					<td>
						<%if aglngFcOwnerKigyoCd <> "" then%>
						<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset2" name="reset2" onclick = "frmKakunin.reset();<%=xTempListValue%>;ChkKoumoku()"></td></tr>
						<%else%>
						<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1" onclick="frmKakunin.reset();ChkKoumoku()"></td></tr>
						<%end if%>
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
'*            : 2005/03/16 Ver 5.3.16 項目追加 by 後藤
'*            : 2005/04/25 Ver 5.4.25 FC対応。by 後藤
'*            : 2006/05/15 Ver 6.5.18 管理区分の項目追加 by T.Yoshimura
'*            : 2009/12/15 Rev 9.12.15 休憩自動打刻対応 by Seike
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
		if Request("selTenpo_N") = "" then
			agDataTbl(17,0) = "0"
		end if
		if Request("selBusyo_N")="" then
			agDataTbl(18,0) = "0"
		end if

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

		agDataTbl(53,0) = Request("selKikon")
		agDataTbl(54,0) = Request("selKoujo")
		agDataTbl(55,0) = Request("selShift")
		agDataTbl(56,0) = Request("selOuen")
		agDataTbl(57,0) = Request("hidTanka4")
		agDataTbl(58,0) = Request("hidTanka4_N")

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

		agDataTbl(75,0) = Request("selShuttaikin")
		agDataTbl(76,0) = Request("hidKihonTanka")
		agDataTbl(77,0) = Request("hidKihonTanka_N")

		Dim xKanriKbnSelected
		xKanriKbnSelected = Request("selKanriKubun")
  		if (IsNull(xKanriKbnSelected) OR IsEmpty(xKanriKbnSelected) OR xKanriKbnSelected = "NOSELECT") then
			xKanriKbnSelected = "0"
		end if
		agDataTbl(87,0) = xKanriKbnSelected

		agDataTbl(88,0) = Request("hidDaily")
		agDataTbl(89,0) = Request("hidDaily_N")
		agDataTbl(90,0) = Request("hidUpKbn")
		
		if Request("hidUpKbn_N") ="" then
			agDataTbl(91,0) = 0
		else
			agDataTbl(91,0) = Request("hidUpKbn_N")
		end if
		
		'▼Rev 9.12.15	add▼
		agDataTbl(COL_AUTOKYUKEI_S_SUN,0)	=	Request("hidAKaishi_Sun")
		agDataTbl(COL_AUTOKYUKEI_T_SUN,0)	=	Request("hidAOwari_Sun")
		agDataTbl(COL_AUTOKYUKEI_S_MON,0)	=	Request("hidAKaishi_Mon")
		agDataTbl(COL_AUTOKYUKEI_T_MON,0)	=	Request("hidAOwari_Mon")
		agDataTbl(COL_AUTOKYUKEI_S_TUE,0)	=	Request("hidAKaishi_Tue")
		agDataTbl(COL_AUTOKYUKEI_T_TUE,0)	=	Request("hidAOwari_Tue")
		agDataTbl(COL_AUTOKYUKEI_S_WED,0)	=	Request("hidAKaishi_Wed")
		agDataTbl(COL_AUTOKYUKEI_T_WED,0)	=	Request("hidAOwari_Wed")
		agDataTbl(COL_AUTOKYUKEI_S_THU,0)	=	Request("hidAKaishi_Thu")
		agDataTbl(COL_AUTOKYUKEI_T_THU,0)	=	Request("hidAOwari_Thu")
		agDataTbl(COL_AUTOKYUKEI_S_FRI,0)	=	Request("hidAKaishi_Fri")
		agDataTbl(COL_AUTOKYUKEI_T_FRI,0)	=	Request("hidAOwari_Fri")
		agDataTbl(COL_AUTOKYUKEI_S_SAT,0)	=	Request("hidAKaishi_Sat")
		agDataTbl(COL_AUTOKYUKEI_T_SAT,0)	=	Request("hidAOwari_Sat")
		agDataTbl(COL_AUTOKYUKEI_S_SYU,0)	=	Request("hidAKaishi_Syu")
		agDataTbl(COL_AUTOKYUKEI_T_SYU,0)	=	Request("hidAOwari_Syu")
		'▲by Seike		end▲
		
		'基本勤務時間取得開始
		if Request("hidBKinmu_Sun")="" then
			agDataTbl(COL_BKINM_T_SUN,0) = "8"
		else	
			agDataTbl(COL_BKINM_T_SUN,0) = Request("hidBKinmu_Sun")
		end if

		if Request("hidBKinmu_Mon")="" then
			agDataTbl(COL_BKINM_T_MON,0) = "8"
		else	
			agDataTbl(COL_BKINM_T_MON,0) = Request("hidBKinmu_Mon")
		end if

		if Request("hidBKinmu_Tue")="" then
			agDataTbl(COL_BKINM_T_TUE,0) = "8"
		else	
			agDataTbl(COL_BKINM_T_TUE,0) = Request("hidBKinmu_Tue")
		end if

		if Request("hidBKinmu_Wed")="" then
			agDataTbl(COL_BKINM_T_WED,0) = "8"
		else	
			agDataTbl(COL_BKINM_T_WED,0) = Request("hidBKinmu_Wed")
		end if

		if Request("hidBKinmu_Thu")="" then
			agDataTbl(COL_BKINM_T_THU,0) = "8"
		else	
			agDataTbl(COL_BKINM_T_THU,0) = Request("hidBKinmu_Thu")
		end if

		if Request("hidBKinmu_Fri")="" then
			agDataTbl(COL_BKINM_T_FRI,0) = "8"
		else	
			agDataTbl(COL_BKINM_T_FRI,0) = Request("hidBKinmu_Fri")
		end if

		if Request("hidBKinmu_Sat")="" then
			agDataTbl(COL_BKINM_T_SAT,0) = "8"
		else	
			agDataTbl(COL_BKINM_T_SAT,0) = Request("hidBKinmu_Sat")
		end if

		if Request("hidBKinmu_Syu")="" then
			agDataTbl(COL_BKINM_T_SYU,0) = "8"
		else	
			agDataTbl(COL_BKINM_T_SYU,0) = Request("hidBKinmu_Syu")
		end if
		'基本勤務時間取得終了
		agDataTbl(COL_KIGYO_CD,0)=Request("selKigyo")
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
		agDataTbl(15,0) = Session("WK_BrcCD")
		agDataTbl(16,0) = agBusyoTbl(0,0)
		agDataTbl(17,0) = "0"
		agDataTbl(18,0) = "0"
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

		agDataTbl(75,0) = "0"
		agDataTbl(76,0) = "0"
		agDataTbl(77,0) = "0"

		agDataTbl(88,0) = "0"
		agDataTbl(89,0) = "0"
		agDataTbl(90,0) = "0"
		agDataTbl(91,0) = "0"

		agDataTbl(COL_BKINM_T_SUN,0) = "8"
		agDataTbl(COL_BKINM_T_MON,0) = "8"
		agDataTbl(COL_BKINM_T_TUE,0) = "8"
		agDataTbl(COL_BKINM_T_WED,0) = "8"
		agDataTbl(COL_BKINM_T_THU,0) = "8"
		agDataTbl(COL_BKINM_T_FRI,0) = "8"
		agDataTbl(COL_BKINM_T_SAT,0) = "8"
		agDataTbl(COL_BKINM_T_SYU,0) = "8"
		agDataTbl(87,0) = "0"

		'▼Rev 9.12.15	add▼
		agDataTbl(COL_AUTOKYUKEI_S_SUN,0)	=	""
		agDataTbl(COL_AUTOKYUKEI_T_SUN,0)	=	""
		agDataTbl(COL_AUTOKYUKEI_S_MON,0)	=	""
		agDataTbl(COL_AUTOKYUKEI_T_MON,0)	=	""
		agDataTbl(COL_AUTOKYUKEI_S_TUE,0)	=	""
		agDataTbl(COL_AUTOKYUKEI_T_TUE,0)	=	""
		agDataTbl(COL_AUTOKYUKEI_S_WED,0)	=	""
		agDataTbl(COL_AUTOKYUKEI_T_WED,0)	=	""
		agDataTbl(COL_AUTOKYUKEI_S_THU,0)	=	""
		agDataTbl(COL_AUTOKYUKEI_T_THU,0)	=	""
		agDataTbl(COL_AUTOKYUKEI_S_FRI,0)	=	""
		agDataTbl(COL_AUTOKYUKEI_T_FRI,0)	=	""
		agDataTbl(COL_AUTOKYUKEI_S_SAT,0)	=	""
		agDataTbl(COL_AUTOKYUKEI_T_SAT,0)	=	""
		agDataTbl(COL_AUTOKYUKEI_S_SYU,0)	=	""
		agDataTbl(COL_AUTOKYUKEI_T_SYU,0)	=	""
		'▲by Seike		end▲

		if aglngFcOwnerKigyoCd <> "" then
			agDataTbl(COL_KIGYO_CD,0)=agKigyoTbl(0,0)
		else
			agDataTbl(COL_KIGYO_CD,0)=aglngKigyoCd
		end if			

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
		Call csOutputLogTxt(Err.Number, "afGetNengo(meisai.asp):" & Err.Description & ":" & xStr, "Error", "gmf610")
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
		Call csOutputLogTxt(Err.Number, "afGetNengo(meisai.asp):" & Err.Description & ":" & xStr, "Error", "gmf610")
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
'*            : 2009/12/15 Rev 9.12.15 閉店店舗対応 by Seike
'************************************************************************
dim xTemp
'▼Rev 9.12.15	add▼
Dim xTempData()
dim agstrSysDate
dim xTempGatsudo
dim agstrBaseDate
dim xTempDay
'▲by Seike		end▲
on error resume next

	afGetTenpoBusyo = false
	
	'データベース接続
	call cfConnectDatabase
	
	xStr = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & aglngKigyoCd
	select case cfMkArraySearchData(xStr,xTemp,xTempData,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & xStr, "Error","gmf610")
		agintError = SQL_NG
		exit function
	end select
	agstrSysDate=left(cfSetDatetime(),10)
	call csGetGetudo(agstrSysDate,xTempData(0,0),xTempData(1,0),xTempGatsudo)				'月度取得
	call csGetGetudoDate(xTempGatsudo,xTempData(0,0),xTempData(1,0),agstrBaseDate,xTempDay) '月度開始日取得
	xStr = "SELECT M_店舗.店舗CD,M_店舗.店舗名称,業態CD FROM M_店舗"
	xStr = xStr & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xStr = xStr & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	xStr = xStr & " WHERE M_店舗.企業CD = " & aglngKigyoCd
	xStr = xStr & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xStr = xStr & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xStr = xStr & " ELSE '9999/99/99' END)>='" & agstrBaseDate & "'"
	xStr = xStr & " ORDER BY M_店舗.企業CD,M_店舗.店舗CD"
	'xStr = "SELECT 店舗CD,店舗名称 FROM M_店舗 WHERE 企業CD = " & aglngKigyoCd	 & " ORDER BY 店舗CD"
	'▲by Seike	end▲
	select case cfMkArraySearchData(xStr,xTemp,agTenpoTbl,false)
	case SQL_DATA_NONE
		call asDisplayMsg(8)
		'データベース接続解除
		call cfCloseDatabase
		exit function
	case SQL_NG
	'エラー
		Call csOutputLogTxt(Err.Number, "afGetTenpoBusyo(meisai.asp):" & Err.Description & ":" & xStr, "Error", "gmf610")
		call asDisplayMsg(99)
		'データベース接続解除
		call cfCloseDatabase
		exit function	
	end select
	
	'■部署CD取得■
	xStr = "SELECT 部署CD,部署名称 FROM M_部署 WHERE 企業CD = " & aglngKigyoCd	 & " ORDER BY 部署CD"
	select case cfMkArraySearchData(xStr,xTemp,agBusyoTbl,false)
	case SQL_DATA_NONE
		call asDisplayMsg(9)
		'データベース接続解除
		call cfCloseDatabase
		exit function
	case SQL_NG
	'エラー
		Call csOutputLogTxt(Err.Number, "afGetTenpoBusyo(meisai.asp):" & Err.Description & ":" & xStr, "Error", "gmf610")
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
'FC対応 2005/04/25 by goto ------------s
function afGetKigyoTenpoBusyoFC()
'************************************************************************
'*  関数名　　: function afGetKigyoTenpoBusyoFC() 
'*  版数　　　: 001
'*  機能概要　: 企業リスト,店舗リスト,部署リストを取得する(FCオーナ企業指定でリスト取得)
'*              管理区分リストも取得する
'*  引数　　　: 無し
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: 2005/04/25 Ver 1.0.0 版数を001とする  by 後藤
'*            : 2006/05/18 Ver 6.5.18 管理区分リスト取得追加 by T.Yoshimura
'************************************************************************
dim xTemp
dim i
dim j
Dim xKigyoResult
Dim xTenpoResult
Dim xBusyoResult
Dim xKanriKbnResult

on error resume next

	afGetKigyoTenpoBusyoFC = false
	
	'データベース接続
	call cfConnectDatabase

	'"更新、更新キャンセル時は企業CDは取得済み"
	If agintPhase = "0" or agintPhase = "1" Then
		'SQL文作成(企業取得)
		xStr = "SELECT M_企業.企業CD,M_企業.企業略称 FROM M_企業"
		xStr = xStr & " WHERE M_企業.企業CD=" & aglngKigyoCd
	else
		'SQL文作成(企業取得)
		xStr = "SELECT M_企業.企業CD,M_企業.企業略称 FROM M_企業"
		xStr = xStr & " INNER JOIN (SELECT 企業CD FROM M_店舗 "
		xStr = xStr & " WHERE FCｵｰﾅｰ企業CD=" & Session("WK_ComCD")& ") FC_店舗"
		xStr = xStr & " ON M_企業.企業CD=FC_店舗.企業CD"
		xStr = xStr & " GROUP BY M_企業.企業CD,M_企業.企業略称" 
		xStr = xStr & " ORDER BY M_企業.企業CD"
	end if
		
	xKigyoResult = cfMkArraySearchData(xStr,aglngKigyoCnt,agKigyoTbl,false)
	select case xKigyoResult
	case SQL_DATA_NONE
		call asDisplayMsg(10)
		'データベース接続解除
		call cfCloseDatabase
		exit function
	case SQL_NG
	'エラー
		Call csOutputLogTxt(Err.Number, "afGetKigyoTenpoBusyoFC(meisai.asp):" & Err.Description & ":" & xStr, "Error", "gmf610")
		call asDisplayMsg(99)
		'データベース接続解除
		call cfCloseDatabase
		exit function	
	end select

	'SQL文作成(店舗取得)
	'"更新、更新キャンセル時は企業CDで絞り込む"
	If agintPhase = "0" or agintPhase = "1" Then
		xStr = "SELECT 企業CD,店舗CD,店舗名称 FROM M_店舗 "
		xStr = xStr & " WHERE FCｵｰﾅｰ企業CD=" & Session("WK_ComCD") 
		xStr = xStr & " AND 企業CD=" & agKigyoTbl(0,0)
		xStr = xStr & " ORDER BY 企業CD,店舗CD"
	else
		xStr = "SELECT 企業CD,店舗CD,店舗名称 FROM M_店舗 "
		xStr = xStr & " WHERE FCｵｰﾅｰ企業CD=" & Session("WK_ComCD") 
		xStr = xStr & " ORDER BY 企業CD,店舗CD"
	end if

	xTenpoResult = cfMkArraySearchData(xStr,aglngTenpoCnt,agTenpoTbl,false)
	select case xTenpoResult
	case SQL_DATA_NONE
		call asDisplayMsg(10)
		'データベース接続解除
		call cfCloseDatabase
		exit function
	case SQL_NG
	'エラー
		Call csOutputLogTxt(Err.Number, "afGetKigyoTenpoBusyoFC(meisai.asp):" & Err.Description & ":" & xStr, "Error", "gmf610")
		call asDisplayMsg(99)
		'データベース接続解除
		call cfCloseDatabase
		exit function	
	end select

	'SQL文作成(部署取得)	
	xStr = " SELECT 企業CD,部署CD,部署名称 FROM M_部署 WHERE "
	For i = 0 To aglngKigyoCnt - 1
		xStr = xStr & "企業CD=" & agKigyoTbl(0,i)
		If i <> aglngKigyoCnt - 1 Then
			xStr = xStr & " OR " 		
		End If
	Next
	xStr = xStr & " ORDER BY 企業CD,部署CD"
	
	xBusyoResult = cfMkArraySearchData(xStr,aglngBusyoCnt,agBusyoTbl,false)
	select case xBusyoResult
	case SQL_DATA_NONE
		call asDisplayMsg(9)
		'データベース接続解除
		call cfCloseDatabase
		exit function
	case SQL_NG
	'エラー
		Call csOutputLogTxt(Err.Number, "afGetKigyoTenpoBusyoFC(meisai.asp):" & Err.Description & ":" & xStr, "Error", "gmf610")
		call asDisplayMsg(99)
		'データベース接続解除
		call cfCloseDatabase
		exit function	
	end select

	'SQL文作成(管理区分取得)	
	xStr = "SELECT 企業CD,管理区分CD,管理区分名称 FROM M_管理区分 WHERE "
	For i = 0 To aglngKigyoCnt - 1
		xStr = xStr & "企業CD=" & agKigyoTbl(0,i)
		If i <> aglngKigyoCnt - 1 Then
			xStr = xStr & " OR " 		
		End If
	Next
	xStr = xStr & " ORDER BY 企業CD,管理区分CD"
	
	xKanriKbnResult = cfMkArraySearchData(xStr,aglngKanriKbnCnt,agKanriKbnTbl,false)
	select case xKanriKbnResult
	case SQL_DATA_NONE
		'管理区分未定義（「選択無し」のみ）
	case SQL_NG
	'エラー
		Call csOutputLogTxt(Err.Number, "afGetKigyoTenpoBusyoFC(meisai.asp):" & Err.Description & ":" & xStr, "Error", "gmf610")
		call asDisplayMsg(99)
		'データベース接続解除
		call cfCloseDatabase
		exit function	
	end select

	'データベース接続解除
	call cfCloseDatabase

	afGetKigyoTenpoBusyoFC = true

end function
%>

<%
function afSetMakeSecondArray()
'************************************************************************
'*  関数名　　: function afSetMakeSecondArray() 
'*  版数　　　: 001
'*  機能概要　: 企業リスト,店舗リスト,部署リストの動的リストボックス作成用配列セット
'*              管理区分リスト用もセットする
'*  引数　　　: 無し
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: 2005/04/25 Ver 1.0.0 版数を001とする  by 後藤
'*            : 2006/05/18 Ver 6.5.18 管理区分リスト用追加 by T.Yoshimura
'************************************************************************
Dim apTenpoTbl_N() '新店舗リスト
Dim apBusyoTbl_N() '新部署リスト
Dim apKanriKbnTbl() '管理区分リスト（登録用）
Dim xTemp


	'新店舗,新部署表示用配列作成
	'リストボックスの先頭が空白になるように作成
	call afSetHairetu(agTenpoTbl,apTenpoTbl_N)
	call afSetHairetu(agBusyoTbl,apBusyoTbl_N)
	'リストボックスの先頭がNOSELECT,選択なしになるように作成
	call afSetHairetu2(agKanriKbnTbl,apKanriKbnTbl)

	xTemp = SQL_SUCCESS

	'動的リストボックス用の配列作成	
	cgstrSecondValueNm	= "valTenpo"							'店舗リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTenpo"								'店舗リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"							'店舗リストカウント JAVA格納配列名
	call csMoveArray(agKigyoTbl,cgintFirst)						'配列セット(企業)
	call csMoveArray(agTenpoTbl,cgintSecond)					'配列セット(店舗)
	call csMakeSecondArray(xTemp,aglngKigyoCnt,0,0,1,2)	'Java配列セット

	cgstrSecondValueNm	= "valBusyo"							'ﾒﾆｭｰｸﾞﾙｰﾌﾟリストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtBusyo"								'ﾒﾆｭｰｸﾞﾙｰﾌﾟリストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntBusyo"							'ﾒﾆｭｰｸﾞﾙｰﾌﾟリストカウント JAVA格納配列名
	call csMoveArray(agBusyoTbl,cgintSecond)					'配列セット(部署)
	call csMakeSecondArray(xTemp,aglngKigyoCnt,0,0,1,2)	'Java配列セット

	cgstrSecondValueNm	= "valKanriKbn"						'ﾒﾆｭｰｸﾞﾙｰﾌﾟリストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtKanriKbn"						'ﾒﾆｭｰｸﾞﾙｰﾌﾟリストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntKanriKbn"						'ﾒﾆｭｰｸﾞﾙｰﾌﾟリストカウント JAVA格納配列名
	call csMoveArray(apKanriKbnTbl,cgintSecond)				'配列セット(管理区分)
	call csMakeSecondArray(xTemp,aglngKigyoCnt,0,0,1,2)	'Java配列セット

	cgstrSecondValueNm	= "valTenpo_N"							'店舗リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTenpo_N"								'店舗リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo_N"							'店舗リストカウント JAVA格納配列名
	call csMoveArray(agKigyoTbl,cgintFirst)						'配列セット(企業)
	call csMoveArray(apTenpoTbl_N,cgintSecond)					'配列セット(店舗)
	call csMakeSecondArray(xTemp,aglngKigyoCnt,0,0,1,2)	'Java配列セット

	cgstrSecondValueNm	= "valBusyo_N"							'ﾒﾆｭｰｸﾞﾙｰﾌﾟリストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtBusyo_N"								'ﾒﾆｭｰｸﾞﾙｰﾌﾟリストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntBusyo_N"							'ﾒﾆｭｰｸﾞﾙｰﾌﾟリストカウント JAVA格納配列名
	call csMoveArray(apBusyoTbl_N,cgintSecond)					'配列セット(部署)
	call csMakeSecondArray(xTemp,aglngKigyoCnt,0,0,1,2)	'Java配列セット

	call csChgSecondListValue


end function
%>

<%
function afSetHairetu(inHairetu(),ByRef outHairetu() )
'************************************************************************
'*  関数名　　: function afSetHairetu() 
'*  版数　　　: 001
'*  機能概要　: リストボックスの先頭が空白になるように作成
'*  引数　　　: inHairetu : 空白挿入前配列
'*              outHairetu: 空白挿入後配列
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: 2005/04/25 Ver 1.0.0 版数を001とする  by 後藤
'*  更新履歴　: 2006/05/31 Ver 6.5.18 バグ修正 by T.Yoshimura
'************************************************************************
on error resume next
	Dim idxKigyoTbl
	Dim idxInHairetu
	idxInHairetu=0
	For idxKigyoTbl = 0 To UBound(agKigyoTbl,2)
		ReDim preserve outHairetu(2,idxKigyoTbl + idxInHairetu)
		outHairetu(0,idxKigyoTbl + idxInHairetu)=agKigyoTbl(0,idxKigyoTbl)
		outHairetu(1,idxKigyoTbl + idxInHairetu)=0
		outHairetu(2,idxKigyoTbl + idxInHairetu)=""
		' inHairetuの未投入INDEXの企業CD と OUT投入済みの企業CDを比較し、等しい間ループ
		Do While StrComp(cstr(inHairetu(0,idxInHairetu)),cstr(agKigyoTbl(0,idxKigyoTbl))) = 0
			if idxInHairetu > UBound(inHairetu,2) then
				Exit Do
			end if
			Redim preserve outHairetu(2,idxKigyoTbl + idxInHairetu + 1)
			outHairetu(0,idxKigyoTbl + idxInHairetu + 1)=inHairetu(0,idxInHairetu)
			outHairetu(1,idxKigyoTbl + idxInHairetu + 1)=inHairetu(1,idxInHairetu)
			outHairetu(2,idxKigyoTbl + idxInHairetu + 1)=inHairetu(2,idxInHairetu)
			idxInHairetu = idxInHairetu + 1
		Loop
	Next
	
end function
%>
<%
function afSetHairetu2(inHairetu(),ByRef outHairetu() )
'************************************************************************
'*  関数名　　: function afSetHairetu2() 
'*  版数　　　: 001
'*  機能概要　: リストボックスの先頭がNOSELECT,選択なしになるように作成
'*  引数　　　: inHairetu : NOSELECT,選択なし挿入前配列
'*              outHairetu: NOSELECT,選択なし挿入後配列
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: 2006/05/18 Ver 6.5.18 版数を001とする by T.Yoshimura
'************************************************************************
Dim idxKigyoTbl
Dim idxInHairetu

on error resume next

	idxInHairetu=0
	For idxKigyoTbl = 0 To UBound(agKigyoTbl,2)
		ReDim preserve outHairetu(2,idxKigyoTbl + idxInHairetu)
		outHairetu(0,idxKigyoTbl + idxInHairetu)=agKigyoTbl(0,idxKigyoTbl)
		outHairetu(1,idxKigyoTbl + idxInHairetu)="NOSELECT"
		outHairetu(2,idxKigyoTbl + idxInHairetu)="選択なし"
		
		' inHairetuの未投入INDEXの企業CD と OUT投入済みの企業CDを比較し、等しい間ループ
		Do While StrComp(cstr(inHairetu(0,idxInHairetu)),cstr(agKigyoTbl(0,idxKigyoTbl))) = 0
			if idxInHairetu > UBound(inHairetu,2) then
				Exit Do
			end if
			Redim preserve outHairetu(2,idxKigyoTbl + idxInHairetu + 1)
			outHairetu(0,idxKigyoTbl + idxInHairetu + 1)=inHairetu(0,idxInHairetu)
			outHairetu(1,idxKigyoTbl + idxInHairetu + 1)=inHairetu(1,idxInHairetu)
			outHairetu(2,idxKigyoTbl + idxInHairetu + 1)=inHairetu(2,idxInHairetu)
			idxInHairetu = idxInHairetu + 1
		Loop
	Next

end function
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
'*            : 2005/03/16 Ver 5.3.16 項目追加 by 後藤
'*            : 2009/12/15 Rev 9.12.15 休憩自動打刻対応 by Seike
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
		xStr = xStr & "既婚情報 = " & Request("selKikon") & ","
		xStr = xStr & "控除 = " & Request("selKoujo") & ","
		xStr = xStr & "ｼﾌﾄ用ﾗﾝｸ = " & Request("selShift") & ","
		xStr = xStr & "応援区分 = " & Request("selOuen") & ","
		xStr = xStr & "出退勤管理区分 = " & Request("selShuttaikin") & ","

		if Request("hidBirthday") = "" then
			xStr = xStr & "生年月日 = '9999/99/99',"
		else
			xStr = xStr & "生年月日 = '" & Request("hidBirthday") & "',"
		end if
		xStr = xStr & "郵便番号 = '" & Request("hidYubin") & "',"
		xStr = xStr & "住所1 = '" & Request("hidAddress1") & "',"
		xStr = xStr & "住所2 = '" & Request("hidAddress2") & "',"
		xStr = xStr & "電話番号 = '" & Request("hidTel") & "',"
		xStr = xStr & "携帯電話番号 = '" & Request("hidKeitai") & "',"
		xStr = xStr & "ﾒｰﾙｱﾄﾞﾚｽ = '" & Request("hidMail") & "',"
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
		xStr = xStr & "基本単価 = " & Request("hidKihonTanka") & ","
		if Request("hidTanka1") = "" then
			xStr = xStr & "単価1 = 0,"
		else
			xStr = xStr & "単価1 = " & Request("hidTanka1") & ","
		end if
			
		if Request("hidTanka2") = "" then
			xStr = xStr & "単価2 = 0,"
		else
			xStr = xStr & "単価2 = " & Request("hidTanka2") & ","
		end if
		
		if Request("hidTanka3") = "" then
			xStr = xStr & "単価3 = 0,"
		else
			xStr = xStr & "単価3 = " & Request("hidTanka3") & ","
		end if	
		if Request("hidTanka4") = "" then
			xStr = xStr & "単価4 = 0,"
		else
			xStr = xStr & "単価4 = " & Request("hidTanka4") & ","
		end if
		
		if Request("hidTanka4_N") = "" then
			xStr = xStr & "新単価4 = 0,"
		else
			xStr = xStr & "新単価4 = " & Request("hidTanka4_N") & ","
		end if
		if Request("hidKihonTanka_N") = "" then
			xStr = xStr & "新基本単価 = 0,"
		else
			xStr = xStr & "新基本単価 = " & Request("hidKihonTanka_N") & ","
		end if	
		if Request("hidTanka1_N") = "" then
			xStr = xStr & "新単価1 = 0,"
		else	
			xStr = xStr & "新単価1 = " & Request("hidTanka1_N") & ","
		end if
		
		if Request("hidTanka2_N") = "" then
			xStr = xStr & "新単価2 = 0,"
		else	
			xStr = xStr & "新単価2 = " & Request("hidTanka2_N") & ","
		end if	

		if Request("hidTanka3_N") = "" then
			xStr = xStr & "新単価3 = 0,"
		else	
			xStr = xStr & "新単価3 = " & Request("hidTanka3_N") & ","
		end if

		xStr = xStr & "交通費区分 = " & Request("selKoutsuKubun") & ","
		xStr = xStr & "交通費 = " & Request("hidKoutsuhi") & ","
		xStr = xStr & "出勤区分0 = " & Request("hidSunday") & ","

		if Request("hidDaily") = "" then
			xStr = xStr & "日給 = 0,"
		else
			xStr = xStr & "日給 = " & Request("hidDaily") & ","
		end if
			
		if Request("hidDaily_N") = "" then
			xStr = xStr & "新日給 = 0,"
		else	
			xStr = xStr & "新日給 = " & Request("hidDaily_N") & ","
		end if
		
		if Request("hidUpKbn") = "" then
			xStr = xStr & "単価UP適用区分 = 0,"
		else
			xStr = xStr & "単価UP適用区分 = " & Request("hidUpKbn") & ","
		end if
			
		if Request("hidUpKbn_N") = "" then
			xStr = xStr & "新単価UP適用区分 = 0,"
		else	
			xStr = xStr & "新単価UP適用区分 = " & Request("hidUpKbn_N") & ","
		end if	

		xStr = xStr & "出勤時間開始0 = '" & afSetTime(Request("hidKaishi_Sun"),Request("hidSunday")) & "',"
		xStr = xStr & "出勤時間終了0 = '" & afSetTime(Request("hidOwari_Sun"),Request("hidSunday")) & "',"
		xStr = xStr & "出勤区分1 = " & Request("hidMonday") & ","
		xStr = xStr & "出勤時間開始1 = '" & afSetTime(Request("hidKaishi_Mon"),Request("hidMonday")) & "',"
		xStr = xStr & "出勤時間終了1 = '" & afSetTime(Request("hidOwari_Mon"),Request("hidMonday")) & "',"
		xStr = xStr & "出勤区分2 = " & Request("hidTuesday") & ","
		xStr = xStr & "出勤時間開始2 = '" & afSetTime(Request("hidKaishi_Tue"),Request("hidTuesday")) & "',"
		xStr = xStr & "出勤時間終了2 = '" & afSetTime(Request("hidOwari_Tue"),Request("hidTuesday")) & "',"
		xStr = xStr & "出勤区分3 = " & Request("hidWednesday") & ","
		xStr = xStr & "出勤時間開始3 = '" & afSetTime(Request("hidKaishi_Wed"),Request("hidWednesday")) & "',"
		xStr = xStr & "出勤時間終了3 = '" & afSetTime(Request("hidOwari_Wed"),Request("hidWednesday")) & "',"
		xStr = xStr & "出勤区分4 = " & Request("hidThursday") & ","
		xStr = xStr & "出勤時間開始4 = '" & afSetTime(Request("hidKaishi_Thu"),Request("hidThursday")) & "',"
		xStr = xStr & "出勤時間終了4 = '" & afSetTime(Request("hidOwari_Thu"),Request("hidThursday")) & "',"
		xStr = xStr & "出勤区分5 = " & Request("hidFriday") & ","
		xStr = xStr & "出勤時間開始5 = '" & afSetTime(Request("hidKaishi_Fri"),Request("hidFriday")) & "',"
		xStr = xStr & "出勤時間終了5 = '" & afSetTime(Request("hidOwari_Fri"),Request("hidFriday")) & "',"
		xStr = xStr & "出勤区分6 = " & Request("hidSaturday") & ","
		xStr = xStr & "出勤時間開始6 = '" & afSetTime(Request("hidKaishi_Sat"),Request("hidSaturday")) & "',"
		xStr = xStr & "出勤時間終了6 = '" & afSetTime(Request("hidOwari_Sat"),Request("hidSaturday")) & "',"
		xStr = xStr & "出勤区分7 = " & Request("hidSyukusai") & ","
		xStr = xStr & "出勤時間開始7 = '" & afSetTime(Request("hidKaishi_Syu"),Request("hidSyukusai")) & "',"
		xStr = xStr & "出勤時間終了7 = '" & afSetTime(Request("hidOwari_Syu"),Request("hidSyukusai")) & "',"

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

		xStr = xStr & "基本勤務時間0 = " & Request("hidBKinmu_Sun") & ","
		xStr = xStr & "基本勤務時間1 = " & Request("hidBKinmu_Mon") & ","
		xStr = xStr & "基本勤務時間2 = " & Request("hidBKinmu_Tue") & ","
		xStr = xStr & "基本勤務時間3 = " & Request("hidBKinmu_Wed") & ","
		xStr = xStr & "基本勤務時間4 = " & Request("hidBKinmu_Thu") & ","
		xStr = xStr & "基本勤務時間5 = " & Request("hidBKinmu_Fri") & ","
		xStr = xStr & "基本勤務時間6 = " & Request("hidBKinmu_Sat") & ","
		xStr = xStr & "基本勤務時間7 = " & Request("hidBKinmu_Syu") & ","
		'▼Rev 9.12.15	add▼
		xStr = xStr & "休憩開始時間0 = '" & Request("hidAKaishi_Sun") & "',"
		xStr = xStr & "休憩終了時間0 = '" & Request("hidAOwari_Sun") & "',"
		xStr = xStr & "休憩開始時間1 = '" & Request("hidAKaishi_Mon") & "',"
		xStr = xStr & "休憩終了時間1 = '" & Request("hidAOwari_Mon") & "',"
		xStr = xStr & "休憩開始時間2 = '" & Request("hidAKaishi_Tue") & "',"
		xStr = xStr & "休憩終了時間2 = '" & Request("hidAOwari_Tue") & "',"
		xStr = xStr & "休憩開始時間3 = '" & Request("hidAKaishi_Wed") & "',"
		xStr = xStr & "休憩終了時間3 = '" & Request("hidAOwari_Wed") & "',"
		xStr = xStr & "休憩開始時間4 = '" & Request("hidAKaishi_Thu") & "',"
		xStr = xStr & "休憩終了時間4 = '" & Request("hidAOwari_Thu") & "',"
		xStr = xStr & "休憩開始時間5 = '" & Request("hidAKaishi_Fri") & "',"
		xStr = xStr & "休憩終了時間5 = '" & Request("hidAOwari_Fri") & "',"
		xStr = xStr & "休憩開始時間6 = '" & Request("hidAKaishi_Sat") & "',"
		xStr = xStr & "休憩終了時間6 = '" & Request("hidAOwari_Sat") & "',"
		xStr = xStr & "休憩開始時間7 = '" & Request("hidAKaishi_Syu") & "',"
		xStr = xStr & "休憩終了時間7 = '" & Request("hidAOwari_Syu") & "',"
		'▲by Seike		end▲
		' 承認機能有効の場合、本部起動ならば"1"。店舗ならば"0"のまま。無効の場合、常に"1"。
		if cint(agintShoninKbn) = 1 then
			if cint(agintKbn) = 1 then
				xStr = xStr & "本部承認区分 = 1,"
			end if
		else
			xStr = xStr & "本部承認区分 = 1,"
		end if
		Dim xKanriKbnSelected
		xKanriKbnSelected = Request("selKanriKubun")
		if (IsNull(xKanriKbnSelected) OR IsEmpty(xKanriKbnSelected) OR xKanriKbnSelected = "NOSELECT") then
			xKanriKbnSelected = "0"
		end if
		xStr = xStr & "管理区分 = " & xKanriKbnSelected & ","

		xStr = xStr & "ﾕｰｻﾞID = '" & Session("LogonID") & "',"
		xStr = xStr & "更新日付 = '" & cfSetDatetime() & "'"
		xStr = xStr & " where 社員CD = " & aglngSyainCd  & " "
		xStr = xStr & "and 企業CD = " & aglngKigyoCd	

		Dim xErrorNumber
		Dim xErrorDecription
		objConn.EXECUTE xStr,apintRecCont
		'HTML作成
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			xErrorNumber = Err.Number
			xErrorDecription = Err.Description
			Call csOutputLogTxt(xErrorNumber, "asKoushinHTML(meisai.asp):" & xErrorDecription & ":" & xStr, "Error", "gmf610")
			CALL csInsLog(1,xStr,0,xErrorNumber,xErrorDecription,FALSE)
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
	Dim xErrorNumber
	Dim xErrorDecription

on error resume next
	'データベース接続
	call cfConnectDatabase
	
	xStr ="DELETE from M_社員 where 社員CD = " & aglngSyainCd
	xStr = xStr & " and 企業CD = " & aglngKigyoCd	
	
	objConn.execute xStr,apintRecCont
	if err<>0 then
		xErrorNumber = Err.Number
		xErrorDecription = Err.Description
		Call csOutputLogTxt(xErrorNumber, "asDelHTML(meisai.asp):" & xErrorDecription & ":" & xStr, "Error", "gmf610")
		CALL csInsLog(1,xStr,0,xErrorNumber,xErrorDecription,FALSE)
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
'*            : 2005/03/16 Ver 5.3.16 項目追加 by 後藤
'*              2005/04/25 Ver 5.4.25 FC対応 by 後藤
'*            : 2006/05/15 Ver 6.5.18 管理区分の項目追加
'*                                    従業員承認機能の実装 by T.Yoshimura
'*            : 2009/12/15 Rev 9.12.15 休憩自動打刻対応 by Seike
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
				<INPUT type="hidden" name="selKanriKubun" value="<% = Request("selKanriKubun") %>">
				<INPUT type="hidden" name="hidID" value="<% = Request("hidID") %>">
				<INPUT type="hidden" name="hidSyainNm" value="<% = Request("hidSyainNm") %>">
				<INPUT type="hidden" name="hidKana" value="<% = Request("hidKana") %>">
				<INPUT type="hidden" name="selSeibetsu" value="<% = Request("selSeibetsu") %>">
				<INPUT type="hidden" name="selKikon" value="<% = Request("selKikon") %>">
				<INPUT type="hidden" name="selKoujo" value="<% = Request("selKoujo") %>">
				<INPUT type="hidden" name="selShift" value="<% = Request("selShift") %>">
				<INPUT type="hidden" name="selOuen" value="<% = Request("selOuen") %>">
				<INPUT type="hidden" name="selShuttaikin" value="<% = Request("selShuttaikin") %>">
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
				<INPUT type="hidden" name="hidKihonTanka" value="<% = Request("hidKihonTanka") %>">
				<INPUT type="hidden" name="hidTanka1" value="<% = Request("hidTanka1") %>">
				<INPUT type="hidden" name="hidTanka2" value="<% = Request("hidTanka2") %>">
				<INPUT type="hidden" name="hidTanka3" value="<% = Request("hidTanka3") %>">
				<INPUT type="hidden" name="hidTanka4" value="<% = Request("hidTanka4") %>">
				<INPUT type="hidden" name="hidKihonTanka_N" value="<% = Request("hidKihonTanka_N") %>">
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

				<INPUT type="hidden" name="hidBKinmu_Sun" value="<% = Request("hidBKinmu_Sun") %>">
				<INPUT type="hidden" name="hidBKinmu_Mon" value="<% = Request("hidBKinmu_Mon") %>">
				<INPUT type="hidden" name="hidBKinmu_Tue" value="<% = Request("hidBKinmu_Tue") %>">
				<INPUT type="hidden" name="hidBKinmu_Wed" value="<% = Request("hidBKinmu_Wed") %>">
				<INPUT type="hidden" name="hidBKinmu_Thu" value="<% = Request("hidBKinmu_Thu") %>">
				<INPUT type="hidden" name="hidBKinmu_Fri" value="<% = Request("hidBKinmu_Fri") %>">
				<INPUT type="hidden" name="hidBKinmu_Sat" value="<% = Request("hidBKinmu_Sat") %>">
				<INPUT type="hidden" name="hidBKinmu_Syu" value="<% = Request("hidBKinmu_Syu") %>">
				<input type="hidden" name="hidFcOwnerKigyoCd" value="<% = Request("hidFcOwnerKigyoCd") %>">
				<input type="hidden" name="selKigyo" value="<% = Request("selKigyo") %>">
				<input type="hidden" name="hidKigyoNm" value="<% = Request("hidKigyoNm") %>">
				<%'▼Rev 9.12.15	add▼%>
				<INPUT type="hidden" name="hidAKaishi_Sun"	value="<% = Request("hidAKaishi_Sun") %>">
				<INPUT type="hidden" name="hidAOwari_Sun"	value="<% = Request("hidAOwari_Sun") %>">
				<INPUT type="hidden" name="hidAKaishi_Mon"	value="<% = Request("hidAKaishi_Mon") %>">
				<INPUT type="hidden" name="hidAOwari_Mon"	value="<% = Request("hidAOwari_Mon") %>">
				<INPUT type="hidden" name="hidAKaishi_Tue"	value="<% = Request("hidAKaishi_Tue") %>">
				<INPUT type="hidden" name="hidAOwari_Tue"	value="<% = Request("hidAOwari_Tue") %>">
				<INPUT type="hidden" name="hidAKaishi_Wed"	value="<% = Request("hidAKaishi_Wed") %>">
				<INPUT type="hidden" name="hidAOwari_Wed"	value="<% = Request("hidAOwari_Wed") %>">
				<INPUT type="hidden" name="hidAKaishi_Thu"	value="<% = Request("hidAKaishi_Thu") %>">
				<INPUT type="hidden" name="hidAOwari_Thu"	value="<% = Request("hidAOwari_Thu") %>">
				<INPUT type="hidden" name="hidAKaishi_Fri"	value="<% = Request("hidAKaishi_Fri") %>">
				<INPUT type="hidden" name="hidAOwari_Fri"	value="<% = Request("hidAOwari_Fri") %>">
				<INPUT type="hidden" name="hidAKaishi_Sat"	value="<% = Request("hidAKaishi_Sat") %>">
				<INPUT type="hidden" name="hidAOwari_Sat"	value="<% = Request("hidAOwari_Sat") %>">
				<INPUT type="hidden" name="hidAKaishi_Syu"	value="<% = Request("hidAKaishi_Syu") %>">
				<INPUT type="hidden" name="hidAOwari_Syu"	value="<% = Request("hidAOwari_Syu") %>">
				<%'▲by Seike		end▲%>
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
	xStr = xStr & "基本開始時間0,基本終了時間0,"
	xStr = xStr & "基本開始時間1,基本終了時間1,"
	xStr = xStr & "基本開始時間2,基本終了時間2,"
	xStr = xStr & "基本開始時間3,基本終了時間3,"
	xStr = xStr & "基本開始時間4,基本終了時間4,"
	xStr = xStr & "基本開始時間5,基本終了時間5,"
	xStr = xStr & "基本開始時間6,基本終了時間6,"
	xStr = xStr & "基本開始時間7,基本終了時間7," 
	xStr = xStr & "既婚情報,控除,ｼﾌﾄ用ﾗﾝｸ,応援区分," 
	xStr = xStr & "単価4,新単価4," 
	xStr = xStr & "日給,新日給,単価UP適用区分,新単価UP適用区分,"
	xStr = xStr & "出退勤管理区分,"
	xStr = xStr & "基本単価,"
	xStr = xStr & "新基本単価,"
	xStr = xStr & "基本勤務時間0,"
	xStr = xStr & "基本勤務時間1,"
	xStr = xStr & "基本勤務時間2,"
	xStr = xStr & "基本勤務時間3,"
	xStr = xStr & "基本勤務時間4,"
	xStr = xStr & "基本勤務時間5,"
	xStr = xStr & "基本勤務時間6,"
	xStr = xStr & "基本勤務時間7," 
	'▼Rev 9.12.14	add▼
	xStr = xStr & "休憩開始時間0,休憩終了時間0,"
	xStr = xStr & "休憩開始時間1,休憩終了時間1,"
	xStr = xStr & "休憩開始時間2,休憩終了時間2,"
	xStr = xStr & "休憩開始時間3,休憩終了時間3,"
	xStr = xStr & "休憩開始時間4,休憩終了時間4,"
	xStr = xStr & "休憩開始時間5,休憩終了時間5,"
	xStr = xStr & "休憩開始時間6,休憩終了時間6,"
	xStr = xStr & "休憩開始時間7,休憩終了時間7,"
	'▲by Seike		end▲
	xStr = xStr & "本部承認区分,管理区分,"
	xStr = xStr & "ﾕｰｻﾞID,更新日付"
	xStr = xStr & ") VALUES ("
	xStr = xStr & aglngKigyoCd & ","
	xStr = xStr & aglngSyainCd & ","
	xStr = xStr & Request("selKubun") & ","
	xStr = xStr & Request("hidID") & ","
	xStr = xStr & "'" & Request("hidSyainNm") & "',"
	xStr = xStr & "'" & Request("hidKana") & "',"
	xStr = xStr & Request("selSeibetsu") & ","
	xStr = xStr & "'" & afSetDate(Request("hidBirthday")) & "',"
	xStr = xStr & "'" & Request("hidYubin") & "',"
	xStr = xStr & "'" & Request("hidAddress1") & "',"
	xStr = xStr & "'" & Request("hidAddress2") & "',"
	xStr = xStr & "'" & Request("hidTel") & "',"
	xStr = xStr & "'" & Request("hidKeitai") & "',"
	xStr = xStr & "'" & Request("hidMail") & "',"
	xStr = xStr & "'" & Request("hidNyusyabi") & "',"
	xStr = xStr & "'" & afSetDate(Request("hidTaisyabi")) & "',"
	xStr = xStr & "'" & afSetDate(Request("selTenpoKaishi")) & "',"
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
	xStr = xStr & "'" & afSetDate(Request("hidTankaKaishi")) & "',"
	xStr = xStr & Request("hidTanka1") & ","
	xStr = xStr & Request("hidTanka2") & ","
	xStr = xStr & Request("hidTanka3") & ","
	xStr = xStr & Request("hidTanka1_N") & ","
	xStr = xStr & Request("hidTanka2_N") & ","
	xStr = xStr & Request("hidTanka3_N") & ","
	xStr = xStr & Request("selKoutsuKubun") & ","
	xStr = xStr & Request("hidKoutsuhi") & ","
	xStr = xStr & Request("hidSunday") & ","
	xStr = xStr & "'" & afSetTime(Request("hidKaishi_Sun"),Request("hidSunday")) & "',"
	xStr = xStr & "'" & afSetTime(Request("hidOwari_Sun"),Request("hidSunday")) & "',"
	xStr = xStr & Request("hidMonday") & ","
	xStr = xStr & "'" & afSetTime(Request("hidKaishi_Mon"),Request("hidMonday")) & "',"
	xStr = xStr & "'" & afSetTime(Request("hidOwari_Mon"),Request("hidMonday")) & "',"
	xStr = xStr & Request("hidTuesday") & ","
	xStr = xStr & "'" & afSetTime(Request("hidKaishi_Tue"),Request("hidTuesday")) & "',"
	xStr = xStr & "'" & afSetTime(Request("hidOwari_Tue"),Request("hidTuesday")) & "',"
	xStr = xStr & Request("hidWednesday") & ","
	xStr = xStr & "'" & afSetTime(Request("hidKaishi_Wed"),Request("hidWednesday")) & "',"
	xStr = xStr & "'" & afSetTime(Request("hidOwari_Wed"),Request("hidWednesday")) & "',"
	xStr = xStr & Request("hidThursday") & ","
	xStr = xStr & "'" & afSetTime(Request("hidKaishi_Thu"),Request("hidThursday")) & "',"
	xStr = xStr & "'" & afSetTime(Request("hidOwari_Thu"),Request("hidThursday")) & "',"
	xStr = xStr & Request("hidFriday") & ","
	xStr = xStr & "'" & afSetTime(Request("hidKaishi_Fri"),Request("hidFriday")) & "',"
	xStr = xStr & "'" & afSetTime(Request("hidOwari_Fri"),Request("hidFriday")) & "',"
	xStr = xStr & Request("hidSaturday") & ","
	xStr = xStr & "'" & afSetTime(Request("hidKaishi_Sat"),Request("hidSaturday")) & "',"
	xStr = xStr & "'" & afSetTime(Request("hidOwari_Sat"),Request("hidSaturday")) & "',"
	xStr = xStr & Request("hidSyukusai") & ","
	xStr = xStr & "'" & afSetTime(Request("hidKaishi_Syu"),Request("hidSyukusai")) & "',"
	xStr = xStr & "'" & afSetTime(Request("hidOwari_Syu"),Request("hidSyukusai")) & "',"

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

	xStr = xStr & Request("selKikon") & ","
	xStr = xStr & Request("selKoujo") & ","
	xStr = xStr & Request("selShift") & ","
	xStr = xStr & Request("selOuen") & ","
	xStr = xStr & Request("hidTanka4") & ","
	xStr = xStr & Request("hidTanka4_N") & ","

	xStr = xStr & Request("hidDaily") & ","
	xStr = xStr & Request("hidDaily_N") & ","
	xStr = xStr & Request("hidUpKbn") & ","
	xStr = xStr & Request("hidUpKbn_N") & ","

	xStr = xStr & Request("selShuttaikin") & ","
	xStr = xStr & Request("hidKihonTanka") & ","
	xStr = xStr & Request("hidKihonTanka_N") & ","

	xStr = xStr & Request("hidBKinmu_Sun") & ","
	xStr = xStr & Request("hidBKinmu_Mon") & ","
	xStr = xStr & Request("hidBKinmu_Tue") & ","
	xStr = xStr & Request("hidBKinmu_Wed") & ","
	xStr = xStr & Request("hidBKinmu_Thu") & ","
	xStr = xStr & Request("hidBKinmu_Fri") & ","
	xStr = xStr & Request("hidBKinmu_Sat") & ","
	xStr = xStr & Request("hidBKinmu_Syu") & ","
'▼Rev 9.12.15	add▼
	xStr = xStr & "'" & Request("hidAKaishi_Sun") & "',"
	xStr = xStr & "'" & Request("hidAOwari_Sun") & "',"
	xStr = xStr & "'" & Request("hidAKaishi_Mon") & "',"
	xStr = xStr & "'" & Request("hidAOwari_Mon") & "',"
	xStr = xStr & "'" & Request("hidAKaishi_Tue") & "',"
	xStr = xStr & "'" & Request("hidAOwari_Tue") & "',"
	xStr = xStr & "'" & Request("hidAKaishi_Wed") & "',"
	xStr = xStr & "'" & Request("hidAOwari_Wed") & "',"
	xStr = xStr & "'" & Request("hidAKaishi_Thu") & "',"
	xStr = xStr & "'" & Request("hidAOwari_Thu") & "',"
	xStr = xStr & "'" & Request("hidAKaishi_Fri") & "',"
	xStr = xStr & "'" & Request("hidAOwari_Fri") & "',"
	xStr = xStr & "'" & Request("hidAKaishi_Sat") & "',"
	xStr = xStr & "'" & Request("hidAOwari_Sat") & "',"
	xStr = xStr & "'" & Request("hidAKaishi_Syu") & "',"
	xStr = xStr & "'" & Request("hidAOwari_Syu") & "',"
'▲by Seike		end▲
	' 承認機能有効の場合、本部起動ならば"1"。店舗ならば"0"。無効の場合、常に"1"。
	if cint(agintShoninKbn) = 1 then
		if cint(agintKbn) = 1 then
			xStr = xStr & "1,"
		else
			xStr = xStr & "0,"
		end if
	else
		xStr = xStr & "1,"
	end if
	Dim xKanriKbnSelected
	xKanriKbnSelected = Request("selKanriKubun")
	if (IsNull(xKanriKbnSelected) OR IsEmpty(xKanriKbnSelected) OR xKanriKbnSelected = "NOSELECT") then
		xKanriKbnSelected = "0"
	end if
	xStr = xStr & xKanriKbnSelected & ","
	xStr = xStr & "'" & Session("LogonID") & "',"
	xStr = xStr & "'" & cfSetDateTime() & "')"

	Dim xErrorNumber
	Dim xErrorDecription
'	Response.Write xstr
	objConn.EXECUTE xStr,apintRecCont
	'HTML作成
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		xErrorNumber = Err.Number
		xErrorDecription = Err.Description
		Call csOutputLogTxt(xErrorNumber, "asTourokuHTML(meisai.asp):" & xErrorDecription & ":" & xStr, "Error", "gmf610")
		CALL csInsLog(1,xStr,0,xErrorNumber,xErrorDecription,FALSE)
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
Sub asShimeNGHTML()
'************************************************************************
'*  関数名　　: Sub asShimeNGHTML() 
'*  版数　　　: 001
'*  機能概要　: 勤怠締めチェックNG時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/04/25 Ver 100 100版とする by 後藤
'*            : 2006/05/15 Ver 6.5.18 管理区分の項目追加 by T.Yoshimura
'*            : 2009/12/15 Rev 9.12.15 休憩自動打刻対応 by Seike
'************************************************************************
%>
<html><head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head><body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center">
	<td NOWRAP align="center">
	<center><font color="red"><strong>新単価開始日は締日以前の日付には設定できません</strong></font>
	<p>
<form action="meisai.asp" method="post" target="fraMeisai" id=form1 name=form1>
	<%if agintPhase = 8 then %>
		<% '新規登録エラー %>
		<input type="hidden" name="hidPhase" value="3">
	<%else %>
		<% '更新エラー %>
		<input type="hidden" name="hidPhase" value="1">
	<%end if %>
	<input type="hidden" name="hidSyainCd" value="<% = aglngSyainCd %>">
	<INPUT type="hidden" name="selKubun" value="<% = Request("selKubun") %>">
	<INPUT type="hidden" name="selKanriKubun" value="<% = Request("selKanriKubun") %>">
	<INPUT type="hidden" name="hidID" value="<% = Request("hidID") %>">
	<INPUT type="hidden" name="hidSyainNm" value="<% = Request("hidSyainNm") %>">
	<INPUT type="hidden" name="hidKana" value="<% = Request("hidKana") %>">
	<INPUT type="hidden" name="selSeibetsu" value="<% = Request("selSeibetsu") %>">
	<INPUT type="hidden" name="selKikon" value="<% = Request("selKikon") %>">
	<INPUT type="hidden" name="selKoujo" value="<% = Request("selKoujo") %>">
	<INPUT type="hidden" name="selShift" value="<% = Request("selShift") %>">
	<INPUT type="hidden" name="selOuen" value="<% = Request("selOuen") %>">
	<INPUT type="hidden" name="selShuttaikin" value="<% = Request("selShuttaikin") %>">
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
	<INPUT type="hidden" name="hidKihonTanka" value="<% = Request("hidKihonTanka") %>">
	<INPUT type="hidden" name="hidTanka1" value="<% = Request("hidTanka1") %>">
	<INPUT type="hidden" name="hidTanka2" value="<% = Request("hidTanka2") %>">
	<INPUT type="hidden" name="hidTanka3" value="<% = Request("hidTanka3") %>">
	<INPUT type="hidden" name="hidTanka4" value="<% = Request("hidTanka4") %>">
	<INPUT type="hidden" name="hidKihonTanka_N" value="<% = Request("hidKihonTanka_N") %>">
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

	<INPUT type="hidden" name="hidBKinmu_Sun" value="<% = Request("hidBKinmu_Sun") %>">
	<INPUT type="hidden" name="hidBKinmu_Mon" value="<% = Request("hidBKinmu_Mon") %>">
	<INPUT type="hidden" name="hidBKinmu_Tue" value="<% = Request("hidBKinmu_Tue") %>">
	<INPUT type="hidden" name="hidBKinmu_Wed" value="<% = Request("hidBKinmu_Wed") %>">
	<INPUT type="hidden" name="hidBKinmu_Thu" value="<% = Request("hidBKinmu_Thu") %>">
	<INPUT type="hidden" name="hidBKinmu_Fri" value="<% = Request("hidBKinmu_Fri") %>">
	<INPUT type="hidden" name="hidBKinmu_Sat" value="<% = Request("hidBKinmu_Sat") %>">
	<INPUT type="hidden" name="hidBKinmu_Syu" value="<% = Request("hidBKinmu_Syu") %>">
	<input type="hidden" name="hidFcOwnerKigyoCd" value="<% = Request("hidFcOwnerKigyoCd") %>">
	<input type="hidden" name="selKigyo" value="<% = Request("selKigyo") %>">
	<input type="hidden" name="hidKigyoNm" value="<% = Request("hidKigyoNm") %>">
<%'▼Rev 9.12.15	add▼%>
	<INPUT type="hidden" name="hidAKaishi_Sun"	value="<% = Request("hidAKaishi_Sun") %>">
	<INPUT type="hidden" name="hidAOwari_Sun"	value="<% = Request("hidAOwari_Sun") %>">
	<INPUT type="hidden" name="hidAKaishi_Mon"	value="<% = Request("hidAKaishi_Mon") %>">
	<INPUT type="hidden" name="hidAOwari_Mon"	value="<% = Request("hidAOwari_Mon") %>">
	<INPUT type="hidden" name="hidAKaishi_Tue"	value="<% = Request("hidAKaishi_Tue") %>">
	<INPUT type="hidden" name="hidAOwari_Tue"	value="<% = Request("hidAOwari_Tue") %>">
	<INPUT type="hidden" name="hidAKaishi_Wed"	value="<% = Request("hidAKaishi_Wed") %>">
	<INPUT type="hidden" name="hidAOwari_Wed"	value="<% = Request("hidAOwari_Wed") %>">
	<INPUT type="hidden" name="hidAKaishi_Thu"	value="<% = Request("hidAKaishi_Thu") %>">
	<INPUT type="hidden" name="hidAOwari_Thu"	value="<% = Request("hidAOwari_Thu") %>">
	<INPUT type="hidden" name="hidAKaishi_Fri"	value="<% = Request("hidAKaishi_Fri") %>">
	<INPUT type="hidden" name="hidAOwari_Fri"	value="<% = Request("hidAOwari_Fri") %>">
	<INPUT type="hidden" name="hidAKaishi_Sat"	value="<% = Request("hidAKaishi_Sat") %>">
	<INPUT type="hidden" name="hidAOwari_Sat"	value="<% = Request("hidAOwari_Sat") %>">
	<INPUT type="hidden" name="hidAKaishi_Syu"	value="<% = Request("hidAKaishi_Syu") %>">
	<INPUT type="hidden" name="hidAOwari_Syu"	value="<% = Request("hidAOwari_Syu") %>">
<%'▲by Seike		end▲%>
	<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></form></center></td></tr>
</table>
</body>
</html>
<%
end sub
%>

<%
Function afSetName()
'************************************************************************
'*  関数名　　: afSetName() 
'*  版数　　　: 001
'*  機能概要　: 区分名等のセット
'*  引数　　　: 無し
'*  戻り値　　: True:正常、False:異常
'*  備考　　　:
'*  更新履歴　: 2002/04/02 Ver 1.0.0 版数を001とする  by 山村
'*            : 2005/03/16 Ver 5.3.16 項目追加 by 後藤
'*            : 2006/05/12 Ver 6.5.18 管理区分の項目追加 by T.Yoshimura
'*            : 2006/05/17 Ver 6.5.18 Ver 6.5.18改造部分のFC対応 by T.Yoshimura
'************************************************************************
	afSetName = True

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
	'出退勤管理区分
	agstrShuttaikinKbn(0,0) = 0	
	agstrShuttaikinKbn(0,1) = 1	
	agstrShuttaikinKbn(1,0) = "出退勤管理"	
	agstrShuttaikinKbn(1,1) = "出勤管理"	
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
	'管理区分名称
	Dim xTempData()
	Dim xTemp
	Dim xKanriKbnIdx
	if aglngKigyoCd <> "" then
		xStr = "select 管理区分CD,管理区分名称 from M_管理区分 where 企業CD = " & aglngKigyoCd
		xStr = xStr & " order by 管理区分CD"
	
		'検索データの取得
		Select Case cfMkArraySearchData(xStr, xTemp, xTempData, True)
			Case SQL_SUCCESS
				redim agstrKanriKbnNm(1,xTemp-1)
				for xKanriKbnIdx = 0 to xTemp-1
					agstrKanriKbnNm(0,xKanriKbnIdx) = xTempData(0, xKanriKbnIdx)
					agstrKanriKbnNm(1,xKanriKbnIdx) = xTempData(1, xKanriKbnIdx)
				next
			Case SQL_DATA_NONE
			Case Else
				Call csOutputLogTxt(Err.Number, "afSetName(meisai.asp):" & Err.Description & ":" & xStr, "Error", "gmf610")
				Call asDisplayMsg(99)
				afSetName = False
				Exit Function
		End Select
	end if
end Function
%>

<%
function afChkShime() 
'************************************************************************
'*  関数名　　: Sub afChkShime()
'*  版数　　　: 001
'*  機能概要　: 締日チェック
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2005/04/25 Ver 001 版数を001とする  by 後藤
'************************************************************************
Dim xStr 
Dim apstrTenpoKaishi
Dim apstrTankaKaishi
Dim apstrTankaGatudo
Dim apstrTankaGatudoPA
Dim	apstrShimeDay
Dim apstrTempDay
Dim i

	afChkShime = false	'初期化

	apstrTenpoKaishi = Request("selTenpoKaishi")
	apstrTankaKaishi = Request("hidTankaKaishi")

	if apstrTenpoKaishi = "" then
		apstrTenpoKaishi = "9999/01/01"
	end if

	'新単価開始日の店舗を取得
	if cDate(apstrTankaKaishi) >= cDate(apstrTenpoKaishi) then
		aglngTenpoCd = Request("selTenpo_N")
	else
		aglngTenpoCd = Request("selTenpo")
	end if	

	'締ファイル取得
	if not asGetShimeF() then exit function

	'M_勤怠基本取得
	if not asGetKintaiK() then exit function

	'締日,月度取得
	'企業、店舗で遅いほうの締日を取得する。新単価開始日の月度を同時に取得
	agstrLastShime = "0001/01/01"

	for i = 0 to cint(aglngShimeCnt) - 1
		if agstrShime(0,i) <> "0" then
			call csGetGetudoDate(agstrShime(0,i),cint(agstrKintaiK(0,0)),cint(agstrKintaiK(1,0)),apstrTempDay,apstrShimeDay)		'月度開始日･終了日取得
			if cDate(apstrShimeDay) > cDate(agstrLastShime) then
				agstrLastShime = apstrShimeDay
			end if
		end if
	next

	'月度取得
	call csGetGetudo(apstrTankaKaishi,cint(agstrKintaiK(0,0)),cint(agstrKintaiK(1,0)),agstrTankaGatudo)

	'締集計ファイル取得
	if not asGetShimeShukeiF() then exit function
	
	'社員の勤怠締集計ファイルが存在する場合はエラー
	if aglngShimeShukeiCnt > 0 then
		exit function
	end if

	'新単価開始日がB_勤怠締Fの締日以前はエラー
	if agstrLastShime <> "0001/01/01" then
		if cDate(agstrLastShime) >= cDate(apstrTankaKaishi) then
			exit function
		end if
	end if
	
	afChkShime = true
end function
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
'*              2005/04/25 Ver 5.4.25 勤怠締めチェックの変更に伴う修正 by 後藤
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
	'社員を選択した場合
	if Request("selKubun") = "0" then
		xStr = xStr & "CASE "
		xStr = xStr & "WHEN B_勤怠締F.締年月度 IS NULL OR B_勤怠締F.締年月度='' THEN '0' "
		xStr = xStr & "ELSE B_勤怠締F.締年月度 "
		xStr = xStr & "END "
		xStr = xStr & "FROM B_勤怠締F "
	'パート、アルバイトを選択した場合
	else
		xStr = xStr & "CASE "
		xStr = xStr & "WHEN B_勤怠締F.締年月度PA IS NULL OR B_勤怠締F.締年月度PA='' THEN '0' "
		xStr = xStr & "ELSE B_勤怠締F.締年月度PA "
		xStr = xStr & "END "
		xStr = xStr & "FROM B_勤怠締F "
	end if

	'店舗指定でチェックするように変更
	xStr = xStr & "WHERE B_勤怠締F.企業CD=" & aglngKigyoCd & "and B_勤怠締F.店舗CD in(0," & aglngTenpoCd & ") "
	xStr = xStr & "order by B_勤怠締F.店舗CD" 

	select case cfMkArraySearchData(xStr,aglngShimeCnt,agstrShime,true)
	case SQL_SUCCESS
	case SQL_DATA_NONE
		'call asDisplayMsg(2)
		agstrLastShime = ""
		agstrLastShimePA = ""
		asGetShimeF = true	'戻値ｾｯﾄ
		exit function
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "asGetShimeF(meisai.asp):" & Err.Description & ":" & xStr, "Error", "gmf610")
		call asDisplayMsg(99)
		exit function
	end select

	asGetShimeF = true	'戻値ｾｯﾄ
end function
%>

<%
function asGetShimeShukeiF() 
'************************************************************************
'*  関数名　　: Sub asGetShimeShukeiF()
'*  版数　　　: 001
'*  機能概要　: 勤怠締集計ファイル取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2005/04/25 Ver 001 版数を001とする  by 後藤
'************************************************************************
Dim xStr 

	asGetShimeShukeiF = false
	
	xStr = "SELECT "
	xStr = xStr & "企業CD,年月,社員CD FROM B_勤怠締集計F "
	xStr = xStr & "WHERE 年月 >= '" & agstrTankaGatudo & "' AND 社員CD=" & aglngSyainCd & " AND 企業CD=" & aglngKigyoCd

	select case cfMkArraySearchData(xStr,aglngShimeShukeiCnt,agstrShimeShukei,true)
	case SQL_SUCCESS
	case SQL_DATA_NONE
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "asGetShimeF(meisai.asp):" & Err.Description & ":" & xStr, "Error", "gmf610")
		call asDisplayMsg(99)
		exit function
	end select

	asGetShimeShukeiF = true
end function
%>

<%
function asGetKintaiK() 
'************************************************************************
'*  関数名　　: Sub asGetKintaiK()
'*  版数　　　: 001
'*  機能概要　: 勤怠基本マスタ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2005/04/25 Ver 001 版数を001とする  by 後藤
'************************************************************************
Dim xStr 
Dim xTemp

	asGetKintaiK = false
	
	xStr = "SELECT "
	'社員を選択した場合
	if Request("selKubun") = "0" then
		xStr = xStr & "M_勤怠基本.締日,M_勤怠基本.月度ﾌﾗｸﾞ "
	'パート、アルバイトを選択した場合
	else
		xStr = xStr & "M_勤怠基本.締日PA,M_勤怠基本.月度ﾌﾗｸﾞPA "
	end if
	xStr = xStr & "FROM M_勤怠基本 WHERE M_勤怠基本.企業CD=" & aglngKigyoCd

	select case cfMkArraySearchData(xStr,xTemp,agstrKintaiK,true)
	case SQL_SUCCESS
	case SQL_DATA_NONE
		call asDisplayMsg(10)
		exit function
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "asGetKintaiK(meisai.asp):" & Err.Description & ":" & xStr, "Error", "gmf610")
		call asDisplayMsg(99)
		exit function
	end select

	asGetKintaiK = true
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
'*            : 2005/04/25 Ver 5.4.25 メッセージ追加 by 後藤
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "店舗が他のユーザにより削除されています"
	case 2
		apstrMsg = "締情報の取得に失敗しました"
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
	case 10
		apstrMsg = "勤怠基本マスタが登録されていません"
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

<%
function afGetHeitenTenpoInfo()
'************************************************************************
'*  関数名　　: function afGetHeitenTenpoInfo() 
'*  版数　　　: 001
'*  機能概要　: 閉店店舗名称を保持する
'*  引数　　　: 無し
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: 2009/12/15 Ver 1.0.0 版数を001とする  by Seike
'************************************************************************
dim xTemp
dim xTempData()

on error resume next

	afGetHeitenTenpoInfo = false
	
	'データベース接続
	call cfConnectDatabase
	
	'■選択された社員の店舗名称を取得する■
	xStr = "SELECT M_店舗.店舗CD,M_店舗.店舗名称,業態CD FROM M_店舗 WHERE 企業CD = " & aglngKigyoCd	 & " and 店舗CD = " & clng(agDataTbl(15,0))
	select case cfMkArraySearchData(xStr,xTemp,xTempData,false)
	case SQL_DATA_NONE
		call asDisplayMsg(8)
		'データベース接続解除
		call cfCloseDatabase
		exit function
	case SQL_NG
	'エラー
		Call csOutputLogTxt(Err.Number, "afGetHeitenTenpoInfo(meisai.asp):" & Err.Description & ":" & xStr, "Error", "gmf610")
		call asDisplayMsg(99)
		'データベース接続解除
		call cfCloseDatabase
		exit function	
	end select
	'■店舗名称保持■
	agstrHeitenTenpoName = xTempData(1,0)
	
	'■選択された社員の新店舗名称を取得する■
	'■新店舗の設定がある時■
	if clng(agDataTbl(17,0)) <> 0 then
		xStr = "SELECT M_店舗.店舗CD,M_店舗.店舗名称,業態CD FROM M_店舗 WHERE 企業CD = " & aglngKigyoCd	 & " and 店舗CD = " & clng(agDataTbl(17,0))
		select case cfMkArraySearchData(xStr,xTemp,xTempData,false)
		case SQL_DATA_NONE
			call asDisplayMsg(8)
			'データベース接続解除
			call cfCloseDatabase
			exit function
		case SQL_NG
		'エラー
			Call csOutputLogTxt(Err.Number, "afGetHeitenTenpoInfo(meisai.asp):" & Err.Description & ":" & xStr, "Error", "gmf610")
			call asDisplayMsg(99)
			'データベース接続解除
			call cfCloseDatabase
			exit function	
		end select
		'■新店舗名称保持■
		agstrNewHeitenTenpoName = xTempData(1,0)
	end if
	
	'データベース接続解除
	call cfCloseDatabase
	
	afGetHeitenTenpoInfo = true
End function
%>