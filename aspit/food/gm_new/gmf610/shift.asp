<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/cTime.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<%
'************************************************************************
'*  ファイル名  : shift.asp
'*  機能概要    : シフト時間の入力画面
'*  備考        :
'*  更新履歴    : 2002/04/02 Ver 001 版数を001とする  by 山村
'*              : 2005/03/16 Ver 5.3.16 項目追加 by 後藤
'*              : 2005/04/21 Ver.5.4.21 障害対応(No.19) 0時間を選択できるように修正 
'*              :                       下側のボタンクリック時に登録チェックするように修正。 by 後藤
'*              : 2005/04/25 Ver.5.4.25 FC対応 
'*              :                       障害対応(No.104) 戻るボタンクリック時に超過時間の入力チェックを
'*              :                       行うように修正 by 後藤
'*              : 2006/05/18 Ver 6.5.18 管理区分の項目追加
'*              : 2007/01/25 Ver 7.1.25 項目追加(単価UP適用区分,新単価UP適用区分,日給,新日給) by 姫原
'*              : 2007/11/29 Rev 7.11.29 シフトパターンでのシフト時間選択機能追加 by 安倍
'*              : 2009/12/15 Rev 9.12.15 休憩自動打刻対応 by Seike
'*              : Rev 21.12.22 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
:'************************************************************************
%>
<%
Dim agintPhase

Dim aglngSyainCd		'社員ｺｰﾄﾞ
Dim agintKbn			'従業員区分
Dim agstrSyainNm		'社員名称
Dim agstrSyainKanaNm	'社員かな名称
Dim agintSeibetu		'性別
Dim agintKikon			'既婚情報
Dim agintKoujo			'控除区分
Dim agintShiftRank		'ｼﾌﾄﾗﾝｸ  
Dim agintOuenKbn		'応援区分
Dim agintShuttaikinKbn  '出退勤管理区分
Dim agstrBirthday		'生年月日
Dim agstrYubinNo		'郵便番号
Dim agstrAddress1		'住所1
Dim agstrAddress2		'住所2
Dim agstrTel			'電話番号
Dim agstrHandyPhone		'携帯電話
Dim agstrMail			'ﾒｰﾙｱﾄﾞﾚｽ
Dim agstrNyusya			'入社年月日
Dim agstrTaisya			'退社年月日
Dim agstrTenpoStart		'新店開始日
Dim aglngOldTenpo		'所属店舗
Dim agstrOldTenpoNm		'所属店舗名称
Dim aglngOldBusyo		'所属部署
Dim agstrOldBusyoNm		'所属部署名称
Dim aglngNewTenpo		'新所属店舗
Dim agstrNewTenpoNm		'新所属店舗名称
Dim aglngNewBusyo		'新所属部署  
Dim agstrNewBusyoNm		'新所属部署名称  
Dim agintKyuyoKbn		'給与区分
Dim agstrTankaStart		'新単価開始日
Dim agcurKihonTanka		'基本単価
Dim agcurTanka1			'単価1
Dim agcurTanka2			'単価2
Dim agcurTanka3			'単価3
Dim agcurTanka4			'単価4
Dim agcurNewKihonTanka	'新基本単価
Dim agcurNewTanka1		'新単価1
Dim agcurNewTanka2		'新単価2
Dim agcurNewTanka3		'新単価3
Dim agcurNewTanka4		'新単価4
Dim agcurDaily			'日給
Dim agcurDailyNew		'新日給
Dim agintUpKbn			'単価UP適用区分
Dim agintUpKbnNew		'新単価UP適用区分
Dim agintKoutuhiKbn		'交通費区分
Dim aglngKoutuhi		'交通費
Dim agintSunday			'出勤区分(日曜)
Dim agstrSunday_S		'出勤時間(日曜)
Dim agstrSunday_T		'退社時間(日曜)
Dim agintMonday			'出勤区分(月曜)
Dim agstrMonday_S		'出勤時間(月曜)
Dim agstrMonday_T		'退社時間(月曜)
Dim agintTuesDay		'出勤区分(火曜)
Dim agstrTuesDay_S		'出勤時間(火曜)
Dim agstrTuesDay_T		'退社時間(火曜)
Dim agintWednesday		'出勤区分(水曜)
Dim agstrWednesday_S	'出勤時間(水曜)
Dim agstrWednesday_T	'退社時間(水曜)
Dim agintThursday		'出勤区分(木曜)
Dim agstrThursday_S		'出勤時間(木曜)
Dim agstrThursday_T		'退社時間(木曜)
Dim agintFriday			'出勤区分(金曜)
Dim agstrFriday_S		'出勤時間(金曜)
Dim agstrFriday_T		'退社時間(金曜)
Dim agintSaturday		'出勤区分(土曜)
Dim agstrSaturday_S		'出勤時間(土曜)
Dim agstrSaturday_T		'退社時間(土曜)
Dim agintSyukujitu		'出勤区分(祝祭)
Dim agstrSyukujitu_S	'出勤時間(祝祭)
Dim agstrSyukujitu_T	'退社時間(祝祭)
Dim agstrSunday_BS		'基本出勤時間(日曜)
Dim agstrSunday_BT		'基本退社時間(日曜)
Dim agstrMonday_BS		'基本出勤時間(月曜)
Dim agstrMonday_BT		'基本退社時間(月曜)
Dim agstrTuesDay_BS		'基本出勤時間(火曜)
Dim agstrTuesDay_BT		'基本退社時間(火曜)
Dim agstrWednesday_BS	'基本出勤時間(水曜)
Dim agstrWednesday_BT	'基本退社時間(水曜)
Dim agstrThursday_BS	'基本出勤時間(木曜)
Dim agstrThursday_BT	'基本退社時間(木曜)
Dim agstrFriday_BS		'基本出勤時間(金曜)
Dim agstrFriday_BT		'基本退社時間(金曜)
Dim agstrSaturday_BS	'基本出勤時間(土曜)
Dim agstrSaturday_BT	'基本退社時間(土曜)
Dim agstrSyukujitu_BS	'基本出勤時間(祝祭)
Dim agstrSyukujitu_BT	'基本退社時間(祝祭)
Dim agstrSunday_BK		'超過時間(日曜)
Dim agstrMonday_BK		'超過時間(月曜)
Dim agstrTuesDay_BK		'超過時間(火曜)
Dim agstrWednesday_BK	'超過時間(水曜)
Dim agstrThursday_BK	'超過時間(木曜)
Dim agstrFriday_BK		'超過時間(金曜)
Dim agstrSaturday_BK	'超過時間(土曜)
Dim agstrSyukujitu_BK	'超過時間(祝祭)
'▼Rev 9.12.15 ▼
Dim agstrSunday_AS		'自動休憩時間(日曜)
Dim agstrSunday_AT		'自動休憩時間(日曜)
Dim agstrMonday_AS		'自動休憩時間(月曜)
Dim agstrMonday_AT		'自動休憩時間(月曜)
Dim agstrTuesDay_AS		'自動休憩時間(火曜)
Dim agstrTuesDay_AT		'自動休憩時間(火曜)
Dim agstrWednesday_AS	'自動休憩時間(水曜)
Dim agstrWednesday_AT	'自動休憩時間(水曜)
Dim agstrThursday_AS	'自動休憩時間(木曜)
Dim agstrThursday_AT	'自動休憩時間(木曜)
Dim agstrFriday_AS		'自動休憩時間(金曜)
Dim agstrFriday_AT		'自動休憩時間(金曜)
Dim agstrSaturday_AS	'自動休憩時間(土曜)
Dim agstrSaturday_AT	'自動休憩時間(土曜)
Dim agstrSyukujitu_AS	'自動休憩時間(祝祭)
Dim agstrSyukujitu_AT	'自動休憩時間(祝祭)
'▲by Seikeend▲
Dim agstSyainKbnNm(2)	'従業員区分名
Dim agstrSyukkinKbn(1)	'出勤区分
Dim agstrDisabled(1)	'出勤時間制御

Dim aglngShiftPatternCnt	'シフトパターン件数
Dim agstrShiftPatternTbl()	'シフトパターン配列
	'メイン
	call asMain
	
Sub asMain()

	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub

	' シフトパターンマスタからデータ取得
	Dim xSql
	xSql = "select パターンCD, パターン名称, 開始時刻, 終了時刻 from M_シフトパターン "
	If Request("hidFcOwnerKigyoCd") <> "" Then
		xSql = xSql & " where 企業CD = " & Request("hidFcOwnerKigyoCd")
	Else
		xSql = xSql & " where 企業CD = " & Request("selKigyo")
	End If
	xSql = xSql & " order by ﾊﾟﾀｰﾝCD "

	Select Case cfMkArraySearchData(xSql, aglngShiftPatternCnt, agstrShiftPatternTbl, True)
		Case SQL_SUCCESS
		Case SQL_DATA_NONE
		Case Else
			Call csOutputLogTxt(Err.Number, "asMain(shift.asp):" & Err.Description & ":" & xSql, "Error", "gmf610")
			Call asDisplayMsg(99)
			Exit Sub
	End Select

	call asDataSet()	'引継情報のｾｯﾄ
	call asEditHTML()	'HTML文作成
	
End sub
%>

<%
Sub asDataSet()
'************************************************************************
'*  関数名　　: asDataSet
'*  版数　　　: 001
'*  機能概要　: 引継情報のｾｯﾄ
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/04/02 Ver 1.0.0 版数を001とする  by 山村
'*            : 2005/03/16 Ver 5.3.16 項目追加 by 後藤
'*            : 2009/12/15 Rev 9.12.15 休憩自動打刻対応 by Seike
'************************************************************************

	agintPhase			= Request("hidPhase")		'ﾌｪｰｽﾞ
 
	aglngSyainCd		= Request("hidSyainCd")		'社員ｺｰﾄﾞ
	agintKbn			= Request("selKubun")		'従業員区分
	agstrSyainNm		= Request("hidSyainNm")		'社員名称
	agstrSyainKanaNm	= Request("hidKana")		'社員かな名称
	agintSeibetu		= Request("selSeibetsu")	'性別
	agintKikon			= Request("selKikon")		'既婚情報
	agintKoujo			= Request("selKoujo")		'控除区分
	agintShiftRank		= Request("selShift")		'ｼﾌﾄﾗﾝｸ  
	agintOuenKbn		= Request("selOuen")		'応援区分
	agintShuttaikinKbn	= Request("selShuttaikin")	'出退勤管理区分
	agstrBirthday		= Request("hidBirthday")	'生年月日
	agstrYubinNo		= Request("hidYubin")		'郵便番号
	agstrAddress1		= Request("hidAddress1")	'住所1
	agstrAddress2		= Request("hidAddress2")	'住所2
	agstrTel			= Request("hidTel")			'電話番号
	agstrHandyPhone		= Request("hidKeitai")		'携帯電話
	agstrMail			= Request("hidMail")		'ﾒｰﾙｱﾄﾞﾚｽ
	agstrNyusya			= Request("hidNyusyabi")	'入社年月日
	agstrTaisya			= Request("hidTaisyabi")	'退社年月日
	agstrTenpoStart		= Request("selTenpoKaishi")	'新店開始日
	aglngOldTenpo		= Request("selTenpo")		'所属店舗
	agstrOldTenpoNm		= Request("hidTenpoNm")		'所属店舗名称
	aglngOldBusyo		= Request("selBusyo")		'所属部署
	agstrOldBusyoNm		= Request("hidBusyoNm")		'所属部署名称
	aglngNewTenpo		= Request("selTenpo_N")		'新所属店舗
	agstrNewTenpoNm		= Request("hidTenpoNm_N")	'新所属店舗名称
	aglngNewBusyo		= Request("selBusyo_N")		'新所属部署  
	agstrNewBusyoNm		= Request("hidBusyoNm_N")	'新所属部署名称  
	agintKyuyoKbn		= Request("selKyuyo")		'給与区分
	agstrTankaStart		= Request("hidTankakaishi")	'新単価開始日
	agcurKihonTanka		= Request("hidKihonTanka")	'基本単価
	agcurTanka1			= Request("hidTanka1")		'単価1
	agcurTanka2			= Request("hidTanka2")		'単価2
	agcurTanka3			= Request("hidTanka3")		'単価3
	agcurTanka4			= Request("hidTanka4")		'単価4
	agcurNewKihonTanka	= Request("hidKihonTanka_N")'新基本単価
	agcurNewTanka1		= Request("hidTanka1_N")	'新単価1
	agcurNewTanka2		= Request("hidTanka2_N")	'新単価2
	agcurNewTanka3		= Request("hidTanka3_N")	'新単価3
	agcurNewTanka4		= Request("hidTanka4_N")	'新単価4
	agintKoutuhiKbn		= Request("selKoutsuKubun")	'交通費区分
	aglngKoutuhi		= Request("hidKoutsuhi")	'交通費

	agcurDaily			= Request("hidDaily")		'日給
	agcurDailyNew		= Request("hidDaily_N")		'新日給
	agintUpKbn			= Request("hidUpKbn")		'単価UP適用区分
	agintUpKbnNew		= Request("hidUpKbn_N")		'新単価UP適用区分

	agintSunday			= Request("hidSunday")		'出勤区分(日曜)
	agstrSunday_S		= Request("hidKaishi_Sun")	'出勤時間(日曜)
	agstrSunday_T		= Request("hidOwari_Sun")	'退社時間(日曜)
	agintMonday			= Request("hidMonday")		'出勤区分(月曜)
	agstrMonday_S		= Request("hidKaishi_Mon")	'出勤時間(月曜)
	agstrMonday_T		= Request("hidOwari_Mon")	'退社時間(月曜)
	agintTuesDay		= Request("hidTuesday")		'出勤区分(火曜)
	agstrTuesDay_S		= Request("hidKaishi_Tue")	'出勤時間(火曜)
	agstrTuesDay_T		= Request("hidOwari_Tue")	'退社時間(火曜)
	agintWednesday		= Request("hidWednesday")	'出勤区分(水曜)
	agstrWednesday_S	= Request("hidKaishi_Wed")	'出勤時間(水曜)
	agstrWednesday_T	= Request("hidOwari_Wed")	'退社時間(水曜)
	agintThursday		= Request("hidThursday")	'出勤区分(木曜)
	agstrThursday_S		= Request("hidKaishi_Thu")	'出勤時間(木曜)
	agstrThursday_T		= Request("hidOwari_Thu")	'退社時間(木曜)
	agintFriday			= Request("hidFriday")		'出勤区分(金曜)
	agstrFriday_S		= Request("hidKaishi_Fri")	'出勤時間(金曜)
	agstrFriday_T		= Request("hidOwari_Fri")	'退社時間(金曜)
	agintSaturday		= Request("hidSaturday")	'出勤区分(土曜)
	agstrSaturday_S		= Request("hidKaishi_Sat")	'出勤時間(土曜)
	agstrSaturday_T		= Request("hidOwari_Sat")	'退社時間(土曜)
	agintSyukujitu		= Request("hidSyukusai")	'出勤区分(祝祭)
	agstrSyukujitu_S	= Request("hidKaishi_Syu")	'出勤時間(祝祭)
	agstrSyukujitu_T	= Request("hidOwari_Syu")	'退社時間(祝祭)
 
	agstrSunday_BS		= Request("hidBKaishi_Sun")	'基本出勤時間(日曜)
	agstrSunday_BT		= Request("hidBOwari_Sun")	'基本退社時間(日曜)
	agstrMonday_BS		= Request("hidBKaishi_Mon")	'基本出勤時間(月曜)
	agstrMonday_BT		= Request("hidBOwari_Mon")	'基本退社時間(月曜)
	agstrTuesDay_BS		= Request("hidBKaishi_Tue")	'基本出勤時間(火曜)
	agstrTuesDay_BT		= Request("hidBOwari_Tue")	'基本退社時間(火曜)
	agstrWednesday_BS	= Request("hidBKaishi_Wed")	'基本出勤時間(水曜)
	agstrWednesday_BT	= Request("hidBOwari_Wed")	'基本退社時間(水曜)
	agstrThursday_BS	= Request("hidBKaishi_Thu")	'基本出勤時間(木曜)
	agstrThursday_BT	= Request("hidBOwari_Thu")	'基本退社時間(木曜)
	agstrFriday_BS		= Request("hidBKaishi_Fri")	'基本出勤時間(金曜)
	agstrFriday_BT		= Request("hidBOwari_Fri")	'基本退社時間(金曜)
	agstrSaturday_BS	= Request("hidBKaishi_Sat")	'基本出勤時間(土曜)
	agstrSaturday_BT	= Request("hidBOwari_Sat")	'基本退社時間(土曜)
	agstrSyukujitu_BS	= Request("hidBKaishi_Syu")	'基本出勤時間(祝祭)
	agstrSyukujitu_BT	= Request("hidBOwari_Syu")	'基本退社時間(祝祭)

	agstrSunday_BK		= Request("hidBKinmu_Sun")	'基本勤務時間(日曜)
	agstrMonday_BK		= Request("hidBKinmu_Mon")	'基本勤務時間(月曜)
	agstrTuesDay_BK		= Request("hidBKinmu_Tue")	'基本勤務時間(火曜)
	agstrWednesday_BK	= Request("hidBKinmu_Wed")	'基本勤務時間(水曜)
	agstrThursday_BK	= Request("hidBKinmu_Thu")	'基本勤務時間(木曜)
	agstrFriday_BK		= Request("hidBKinmu_Fri")	'基本勤務時間(金曜)
	agstrSaturday_BK	= Request("hidBKinmu_Sat")	'基本勤務時間(土曜)
	agstrSyukujitu_BK	= Request("hidBKinmu_Syu")	'基本勤務時間(祝祭)

	'▼Rev 9.12.15	add▼
	agstrSunday_AS		= Request("hidAKaishi_Sun")	'自動休憩時間(日曜)
	agstrSunday_AT		= Request("hidAOwari_Sun")	'自動休憩時間(日曜)
	agstrMonday_AS		= Request("hidAKaishi_Mon")	'自動休憩時間(月曜)
	agstrMonday_AT		= Request("hidAOwari_Mon")	'自動休憩時間(月曜)
	agstrTuesDay_AS		= Request("hidAKaishi_Tue")	'自動休憩時間(火曜)
	agstrTuesDay_AT		= Request("hidAOwari_Tue")	'自動休憩時間(火曜)
	agstrWednesday_AS	= Request("hidAKaishi_Wed")	'自動休憩時間(水曜)
	agstrWednesday_AT	= Request("hidAOwari_Wed")	'自動休憩時間(水曜)
	agstrThursday_AS	= Request("hidAKaishi_Thu")	'自動休憩時間(木曜)
	agstrThursday_AT	= Request("hidAOwari_Thu")	'自動休憩時間(木曜)
	agstrFriday_AS		= Request("hidAKaishi_Fri")	'自動休憩時間(金曜)
	agstrFriday_AT		= Request("hidAOwari_Fri")	'自動休憩時間(金曜)
	agstrSaturday_AS	= Request("hidAKaishi_Sat")	'自動休憩時間(土曜)
	agstrSaturday_AT	= Request("hidAOwari_Sat")	'自動休憩時間(土曜)
	agstrSyukujitu_AS	= Request("hidAKaishi_Syu")	'自動休憩時間(祝祭)
	agstrSyukujitu_AT	= Request("hidAOwari_Syu")	'自動休憩時間(祝祭)
	'▲by Seike		end▲
	agstSyainKbnNm(0)	= "社員"
	agstSyainKbnNm(1)	= "パート"
	agstSyainKbnNm(2)	= "アルバイト"

	agstrSyukkinKbn(0)	= "checked"
	agstrSyukkinKbn(1)	= ""

	agstrDisabled(0)	= ""
	agstrDisabled(1)	= "disabled"

end sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名      : asEditHTML
'*  機能概要    : HTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2002/04/02 Ver 1.0.0 版数を001とする  by 山村
'*              : 2005/03/16 Ver 5.3.16 項目追加 by 後藤
'*              : 2005/04/21 Ver.5.4.21 障害対応(No.19) 0時間を選択できるように修正 by 後藤
'*              :                       障害対応(No.76) 下側のボタンクリック時に登録チェックするように修正
'*              : 2005/04/25 Ver.5.4.25 FC対応 by 後藤
'*              : 2009/12/15 Rev 9.12.15 休憩自動打刻対応 by Seike
'*              : Rev 21.12.22 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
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

function ajChkDisable(xCtlNm,xSetCtlNm,xIdx)
{
	if(xCtlNm.checked){
		xSetCtlNm.value=0;
		frmKakunin.selHourS[xIdx].disabled=false;
		frmKakunin.selMinS[xIdx].disabled=false;
		frmKakunin.selHourT[xIdx].disabled=false;
		frmKakunin.selMinT[xIdx].disabled=false;
		frmKakunin.selShiftPattern[xIdx].disabled = false;
	} else {
		xSetCtlNm.value=1;
		frmKakunin.selHourS[xIdx].disabled=true;
		frmKakunin.selMinS[xIdx].disabled=true;
		frmKakunin.selHourT[xIdx].disabled=true;
		frmKakunin.selMinT[xIdx].disabled=true;
		frmKakunin.selShiftPattern[xIdx].disabled = true;
	}
}

function ajReset()
{
	ajChkDisable(frmKakunin.chkSunday,frmKakunin.hidSunday,0);
	ajChkDisable(frmKakunin.chkMonday,frmKakunin.hidMonday,1);
	ajChkDisable(frmKakunin.chkTuesday,frmKakunin.hidTuesday,2);
	ajChkDisable(frmKakunin.chkWednesday,frmKakunin.hidWednesday,3);
	ajChkDisable(frmKakunin.chkThursday,frmKakunin.hidThursday,4);
	ajChkDisable(frmKakunin.chkFriday,frmKakunin.hidFriday,5);
	ajChkDisable(frmKakunin.chkSaturday,frmKakunin.hidSaturday,6);
	ajChkDisable(frmKakunin.chkSyukusai,frmKakunin.hidSyukusai,7);
}
function ajSubmit(xPhase)
{
	ajSetTime();
	if (xPhase==1 || xPhase==3){
		frmKakunin.action="meisai.asp"}
	else{
		frmKakunin.action="kakunin.asp"}
	frmKakunin.hidPhase.value=xPhase;
	frmKakunin.submit();
}

function ajSetTime()
{
	frmKakunin.hidKaishi_Sun.value = frmKakunin.selHourS[0].value + ":" + frmKakunin.selMinS[0].value;
	frmKakunin.hidOwari_Sun.value = frmKakunin.selHourT[0].value + ":" + frmKakunin.selMinT[0].value;
	frmKakunin.hidKaishi_Mon.value = frmKakunin.selHourS[1].value + ":" + frmKakunin.selMinS[1].value;
	frmKakunin.hidOwari_Mon.value = frmKakunin.selHourT[1].value + ":" + frmKakunin.selMinT[1].value;
	frmKakunin.hidKaishi_Tue.value = frmKakunin.selHourS[2].value + ":" + frmKakunin.selMinS[2].value;
	frmKakunin.hidOwari_Tue.value = frmKakunin.selHourT[2].value + ":" + frmKakunin.selMinT[2].value;
	frmKakunin.hidKaishi_Wed.value = frmKakunin.selHourS[3].value + ":" + frmKakunin.selMinS[3].value;
	frmKakunin.hidOwari_Wed.value = frmKakunin.selHourT[3].value + ":" + frmKakunin.selMinT[3].value;
	frmKakunin.hidKaishi_Thu.value = frmKakunin.selHourS[4].value + ":" + frmKakunin.selMinS[4].value;
	frmKakunin.hidOwari_Thu.value = frmKakunin.selHourT[4].value + ":" + frmKakunin.selMinT[4].value;
	frmKakunin.hidKaishi_Fri.value = frmKakunin.selHourS[5].value + ":" + frmKakunin.selMinS[5].value;
	frmKakunin.hidOwari_Fri.value = frmKakunin.selHourT[5].value + ":" + frmKakunin.selMinT[5].value;
	frmKakunin.hidKaishi_Sat.value = frmKakunin.selHourS[6].value + ":" + frmKakunin.selMinS[6].value;
	frmKakunin.hidOwari_Sat.value = frmKakunin.selHourT[6].value + ":" + frmKakunin.selMinT[6].value;
	frmKakunin.hidKaishi_Syu.value = frmKakunin.selHourS[7].value + ":" + frmKakunin.selMinS[7].value;
	frmKakunin.hidOwari_Syu.value = frmKakunin.selHourT[7].value + ":" + frmKakunin.selMinT[7].value;

	frmKakunin.hidBKaishi_Sun.value = frmKakunin.selHourBS[0].value + ":" + frmKakunin.selMinBS[0].value;
	frmKakunin.hidBOwari_Sun.value = frmKakunin.selHourBT[0].value + ":" + frmKakunin.selMinBT[0].value;
	frmKakunin.hidBKaishi_Mon.value = frmKakunin.selHourBS[1].value + ":" + frmKakunin.selMinBS[1].value;
	frmKakunin.hidBOwari_Mon.value = frmKakunin.selHourBT[1].value + ":" + frmKakunin.selMinBT[1].value;
	frmKakunin.hidBKaishi_Tue.value = frmKakunin.selHourBS[2].value + ":" + frmKakunin.selMinBS[2].value;
	frmKakunin.hidBOwari_Tue.value = frmKakunin.selHourBT[2].value + ":" + frmKakunin.selMinBT[2].value;
	frmKakunin.hidBKaishi_Wed.value = frmKakunin.selHourBS[3].value + ":" + frmKakunin.selMinBS[3].value;
	frmKakunin.hidBOwari_Wed.value = frmKakunin.selHourBT[3].value + ":" + frmKakunin.selMinBT[3].value;
	frmKakunin.hidBKaishi_Thu.value = frmKakunin.selHourBS[4].value + ":" + frmKakunin.selMinBS[4].value;
	frmKakunin.hidBOwari_Thu.value = frmKakunin.selHourBT[4].value + ":" + frmKakunin.selMinBT[4].value;
	frmKakunin.hidBKaishi_Fri.value = frmKakunin.selHourBS[5].value + ":" + frmKakunin.selMinBS[5].value;
	frmKakunin.hidBOwari_Fri.value = frmKakunin.selHourBT[5].value + ":" + frmKakunin.selMinBT[5].value;
	frmKakunin.hidBKaishi_Sat.value = frmKakunin.selHourBS[6].value + ":" + frmKakunin.selMinBS[6].value;
	frmKakunin.hidBOwari_Sat.value = frmKakunin.selHourBT[6].value + ":" + frmKakunin.selMinBT[6].value;
	frmKakunin.hidBKaishi_Syu.value = frmKakunin.selHourBS[7].value + ":" + frmKakunin.selMinBS[7].value;
	frmKakunin.hidBOwari_Syu.value = frmKakunin.selHourBT[7].value + ":" + frmKakunin.selMinBT[7].value;

	frmKakunin.hidBKinmu_Sun.value = eval(frmKakunin.selHourBK[0].value) + eval(frmKakunin.selMinBK[0].value)/60;
	frmKakunin.hidBKinmu_Mon.value = eval(frmKakunin.selHourBK[1].value) + eval(frmKakunin.selMinBK[1].value)/60;
	frmKakunin.hidBKinmu_Tue.value = eval(frmKakunin.selHourBK[2].value) + eval(frmKakunin.selMinBK[2].value)/60;
	frmKakunin.hidBKinmu_Wed.value = eval(frmKakunin.selHourBK[3].value) + eval(frmKakunin.selMinBK[3].value)/60;
	frmKakunin.hidBKinmu_Thu.value = eval(frmKakunin.selHourBK[4].value) + eval(frmKakunin.selMinBK[4].value)/60;
	frmKakunin.hidBKinmu_Fri.value = eval(frmKakunin.selHourBK[5].value) + eval(frmKakunin.selMinBK[5].value)/60;
	frmKakunin.hidBKinmu_Sat.value = eval(frmKakunin.selHourBK[6].value) + eval(frmKakunin.selMinBK[6].value)/60;
	frmKakunin.hidBKinmu_Syu.value = eval(frmKakunin.selHourBK[7].value) + eval(frmKakunin.selMinBK[7].value)/60;
	
	//▼Rev 9.12.15	add▼
	if(frmKakunin.selHourAS[0].value==''){
		frmKakunin.hidAKaishi_Sun.value = "";
		frmKakunin.hidAOwari_Sun.value	= "";
	}else{
		frmKakunin.hidAKaishi_Sun.value = frmKakunin.selHourAS[0].value + ":" + frmKakunin.selMinAS[0].value;
		frmKakunin.hidAOwari_Sun.value	= frmKakunin.selHourAT[0].value + ":" + frmKakunin.selMinAT[0].value;
	}
	if(frmKakunin.selHourAS[1].value==''){
		frmKakunin.hidAKaishi_Mon.value = "";
		frmKakunin.hidAOwari_Mon.value	= "";
	}else{
		frmKakunin.hidAKaishi_Mon.value = frmKakunin.selHourAS[1].value + ":" + frmKakunin.selMinAS[1].value;
		frmKakunin.hidAOwari_Mon.value	= frmKakunin.selHourAT[1].value + ":" + frmKakunin.selMinAT[1].value;
	}
	if(frmKakunin.selHourAS[2].value==''){
		frmKakunin.hidAKaishi_Tue.value = "";
		frmKakunin.hidAOwari_Tue.value	= "";
	}else{
		frmKakunin.hidAKaishi_Tue.value = frmKakunin.selHourAS[2].value + ":" + frmKakunin.selMinAS[2].value;
		frmKakunin.hidAOwari_Tue.value	= frmKakunin.selHourAT[2].value + ":" + frmKakunin.selMinAT[2].value;
	}
	if(frmKakunin.selHourAS[3].value==''){
		frmKakunin.hidAKaishi_Wed.value = "";
		frmKakunin.hidAOwari_Wed.value	= "";
	}else{
		frmKakunin.hidAKaishi_Wed.value = frmKakunin.selHourAS[3].value + ":" + frmKakunin.selMinAS[3].value;
		frmKakunin.hidAOwari_Wed.value	= frmKakunin.selHourAT[3].value + ":" + frmKakunin.selMinAT[3].value;
	}
	if(frmKakunin.selHourAS[4].value==''){
		frmKakunin.hidAKaishi_Thu.value = "";
		frmKakunin.hidAOwari_Thu.value	= "";
	}else{
		frmKakunin.hidAKaishi_Thu.value = frmKakunin.selHourAS[4].value + ":" + frmKakunin.selMinAS[4].value;
		frmKakunin.hidAOwari_Thu.value	= frmKakunin.selHourAT[4].value + ":" + frmKakunin.selMinAT[4].value;
	}
	if(frmKakunin.selHourAS[5].value==''){
		frmKakunin.hidAKaishi_Fri.value = "";
		frmKakunin.hidAOwari_Fri.value	= "";
	}else{
		frmKakunin.hidAKaishi_Fri.value = frmKakunin.selHourAS[5].value + ":" + frmKakunin.selMinAS[5].value;
		frmKakunin.hidAOwari_Fri.value	= frmKakunin.selHourAT[5].value + ":" + frmKakunin.selMinAT[5].value;
	}
	if(frmKakunin.selHourAS[6].value==''){
		frmKakunin.hidAKaishi_Sat.value = "";
		frmKakunin.hidAOwari_Sat.value	= "";
	}else{
		frmKakunin.hidAKaishi_Sat.value = frmKakunin.selHourAS[6].value + ":" + frmKakunin.selMinAS[6].value;
		frmKakunin.hidAOwari_Sat.value	= frmKakunin.selHourAT[6].value + ":" + frmKakunin.selMinAT[6].value;
	}
	if(frmKakunin.selHourAS[7].value==''){
		frmKakunin.hidAKaishi_Syu.value = "";
		frmKakunin.hidAOwari_Syu.value	= "";
	}else{
		frmKakunin.hidAKaishi_Syu.value = frmKakunin.selHourAS[7].value + ":" + frmKakunin.selMinAS[7].value;
		frmKakunin.hidAOwari_Syu.value	= frmKakunin.selHourAT[7].value + ":" + frmKakunin.selMinAT[7].value;
	}
	//'▲by Seike	end▲
	
}
//-->
//更新データチェック
function afChkKakunin()
{
	//int i = 0;
	//long iTmp = 0;

	for(i=0;i < 8;i++){
		iTemp = eval(frmKakunin.selHourBK[i].value) + eval(frmKakunin.selMinBK[i].value)/60;
		if(	iTemp == 0 || iTemp > 24 ){
			alert("超過時間は00時間15分～24時間00分の範囲で入力してください。");
			return false;
		}
	}
	//▽▼ Rev9.12.15 ▼▽
	if(ajHissuChkAutoSetKyukeiTime()==false){return false;}
	//'▲△by Seike end△▲
	return true;
}

function ajChangeShiftPattern(apIdx) {
	var apCnt;
	if(frmKakunin.selShiftPattern[apIdx].value.substr(0, 2) != "00") {
		// シフトパターンが選択なし以外が選択された場合はそのシフトパターンの開始・終了時刻をセット
		for(apCnt = 0 ; apCnt < 24 ; apCnt++) {
			// 開始時刻：時
			if(apCnt == Number(frmKakunin.selShiftPattern[apIdx].value.substr(2, 2))) {
				frmKakunin.selHourS[apIdx].options[apCnt].selected = true;
			}
			// 終了時刻：時
			if(apCnt == Number(frmKakunin.selShiftPattern[apIdx].value.substr(7, 2))) {
				frmKakunin.selHourT[apIdx].options[apCnt].selected = true;
			}
		}

		for(apCnt = 0 ; apCnt < 4 ; apCnt++) {
			// 開始時刻：分
			if((apCnt * 15) == Number(frmKakunin.selShiftPattern[apIdx].value.substr(5, 2))) {
				frmKakunin.selMinS[apIdx].options[apCnt].selected = true;
			}
			// 終了時刻：分
			if((apCnt * 15) == Number(frmKakunin.selShiftPattern[apIdx].value.substr(10, 2))) {
				frmKakunin.selMinT[apIdx].options[apCnt].selected = true;
			}
		}
	}
}
//▼Rev 9.12.15	add▼
//休憩時間の自動セットを行う
function ajAutoSetKyukeiTime(){

var xKaishiHour	=	document.frmKakunin.selAutoKaishiHour.value	//開始時間
var xKaishiMin	=	document.frmKakunin.selAutoKaishiMin.value	//開始分
var xOwariHour	=	document.frmKakunin.selAutoOwariHour.value	//終了時間
var xOwariMin	=	document.frmKakunin.selAutoOwariMin.value	//終了分
var xCnt;	//ループ用カウント変数
	if (confirm('休憩時間の一括設定を行いますか？')==true){
		//日～祝日セットを8回繰り返す
		for(xCnt = 0 ; xCnt < 8 ; xCnt++) {
			frmKakunin.selHourAS[xCnt].value	=	xKaishiHour
			frmKakunin.selMinAS[xCnt].value		=	xKaishiMin
			frmKakunin.selHourAT[xCnt].value	=	xOwariHour
			frmKakunin.selMinAT[xCnt].value		=	xOwariMin
		}
	}
}
//自動設定休憩時間の必須入力チェック
function ajHissuChkAutoSetKyukeiTime(){

var	xKinmuKaishiTime	//勤務開始時間
var xKinmuOwariTime		//勤務終了時間
var	xKyukeiKaishiTime	//休憩開始時間
var xKyukeiOwariTime	//休憩終了時間

	//■ひとつでも入力がある場合、全て入力■
	//▼Loop - Sta▼
	for(xCnt = 0 ; xCnt < 8 ; xCnt++) {
		//入力有→全部入力がないとNG
		if(frmKakunin.selHourAS[xCnt].value!=''){
			if(frmKakunin.selMinAS[xCnt].value==''){
				alert('休憩時間を入力する際は開始時間と終了時間を全て入力してください。')
				frmKakunin.selMinAS[xCnt].focus();
				return false;
			}
			if(frmKakunin.selHourAT[xCnt].value==''){
				alert('休憩時間を入力する際は開始時間と終了時間を全て入力してください。')
				frmKakunin.selHourAT[xCnt].focus();
				return false;
			}
			if(frmKakunin.selMinAT[xCnt].value==''){
				alert('休憩時間を入力する際は開始時間と終了時間を全て入力してください。')
				frmKakunin.selMinAT[xCnt].focus();
				return false;
			}
		//入力無→ひとつでも入力があるとNG
		}else if(frmKakunin.selMinAS[xCnt].value!=''){
			alert('休憩時間を入力する際は開始時間と終了時間を全て入力してください。')
			frmKakunin.selHourAS[xCnt].focus();
			return false;
		}else if(frmKakunin.selHourAT[xCnt].value!=''){
			alert('休憩時間を入力する際は開始時間と終了時間を全て入力してください。')
			frmKakunin.selHourAS[xCnt].focus();
			return false;
		}else if(frmKakunin.selMinAT[xCnt].value!=''){
			alert('休憩時間を入力する際は開始時間と終了時間を全て入力してください。')
			frmKakunin.selHourAS[xCnt].focus();
			return false;
		}
	}
	//▲Loop - End▲
	return true;
}
//自動設定休憩時間のチェック
function ajChkAutoSetKyukeiTime(){

var	xKinmuKaishiTime	//勤務開始時間
var xKinmuOwariTime		//勤務終了時間

var	xKyukeiKaishiTime	//休憩開始時間
var xKyukeiOwariTime	//休憩終了時間
	//■出勤管理区分が出勤管理の場合、基本勤務時間内に休憩はおさまらなければならない■
	if (document.frmKakunin.selShuttaikin.value == 1){
		//▼Loop - Sta▼
		for(xCnt = 0 ; xCnt < 8 ; xCnt++) {
			//勤務時間取得
			xKinmuKaishiTime	=	ajDateToInt(frmKakunin.selHourBS[xCnt].value,frmKakunin.selMinBS[xCnt].value)
			xKinmuOwariTime		=	ajDateToInt(frmKakunin.selHourBT[xCnt].value,frmKakunin.selMinBT[xCnt].value)
			//休憩時間取得
			xKyukeiKaishiTime	=	ajDateToInt(frmKakunin.selHourAS[xCnt].value,frmKakunin.selMinAS[xCnt].value)
			xKyukeiOwariTime	=	ajDateToInt(frmKakunin.selHourAT[xCnt].value,frmKakunin.selMinAT[xCnt].value)
			
			//休憩開始時間が無しではない時(開始時間が入った時点で終了時間は入っている)
			if (frmKakunin.selHourAS[xCnt].value !=''){
				//同じ時間は不可
				if (xKyukeiOwariTime == xKyukeiKaishiTime){
					alert('出勤管理の場合、基本勤務時間内に休憩時間をおさめて下さい。')
					frmKakunin.selHourAS[xCnt].focus();
					return	false;
				}
				//勤務時間が日をまたぐ時
				if (xKinmuKaishiTime > xKinmuOwariTime) {
					xKinmuOwariTime		=	xKinmuOwariTime		+	2400
					if (xKyukeiKaishiTime < xKinmuKaishiTime){
						xKyukeiKaishiTime	=	xKyukeiKaishiTime	+	2400
					}
					if (xKyukeiOwariTime < xKinmuKaishiTime){
						xKyukeiOwariTime	=	xKyukeiOwariTime	+	2400
					}
				}
				//休憩開始時間が休憩終了時間より遅い→NG
				if (xKyukeiOwariTime < xKyukeiKaishiTime){
					alert('出勤管理の場合、基本勤務時間内に休憩時間をおさめて下さい。')
					frmKakunin.selHourAS[xCnt].focus();
					return	false;
				}
				//勤務時間が無しではない時(00時00分～00時00分)
				if (xKinmuKaishiTime + xKinmuOwariTime != 0){
					//休憩開始時間が出勤より早い→NG
					if (xKyukeiKaishiTime < xKinmuKaishiTime){
						alert('出勤管理の場合、基本勤務時間内に休憩時間をおさめて下さい。')
						frmKakunin.selHourAS[xCnt].focus();
						return	false;
					}
					//休憩開始時間が退勤より遅い→NG
					if (xKyukeiKaishiTime > xKinmuOwariTime){
						alert('出勤管理の場合、基本勤務時間内に休憩時間をおさめて下さい。')
						frmKakunin.selHourAS[xCnt].focus();
						return	false;
					}
					//休憩終了時間が時間が出勤より早い→NG
					if (xKyukeiOwariTime < xKinmuKaishiTime){
						alert('出勤管理の場合、基本勤務時間内に休憩時間をおさめて下さい。')
						frmKakunin.selHourAT[xCnt].focus();
						return	false;
					}
					//休憩終了時間が退勤より遅い→NG
					if (xKyukeiOwariTime > xKinmuOwariTime){
						alert('出勤管理の場合、基本勤務時間内に休憩時間をおさめて下さい。')
						frmKakunin.selHourAT[xCnt].focus();
						return	false;
					}
				//勤務基本時間無の時→NG
				}else{
					alert('出勤管理の場合、基本勤務時間内に休憩時間をおさめて下さい。')
					frmKakunin.selHourBS[xCnt].focus();
					return	false;
				}
			}
		}
		//▲Loop - End▲
	}
	//成功
	return true;
}
//時間をInt化
function ajDateToInt(jHour,jMin){
	if(jHour != 0){
		jHour = jHour * 100
	}else{
		jHour = 0;
		return jHour
	}
	if(jMin != 0){
		jMin = jMin * 1
	}else{
		jMin = 0
	}
	return jHour + jMin;
}

//▲by Seike	end▲
</script>

<body OnLoad="frmKakunin.chkSunday.focus();">
			<input type="hidden" name="hidPhase">
	<center>
	<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" >
	<tr><td>
	<%'更新
	select case agintPhase
	case "0","1"%>
			<%'▽▼ Rev9.12.16 ▼▽---upd(ajChkAutoSetKyukeiTime()追加)%>
			<input type="button" value="更新" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="if(afChkKakunin()){if(ajChkAutoSetKyukeiTime()==true){ajSubmit(9);}}" id="button1" name="button1"></td>
			<%'▲△by Seike end△▲%>
		<td>
			<input type="button" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" onclick="if(afChkKakunin()){ajSubmit(1);}" id="button2" name="button2" ></td>
		<td>
			<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" onclick="reset();ajReset();" id="button12" name="button12"></td>
		</table>
	<%case "2","3","4"
	'新規登録%>
			<%'▽▼ Rev9.12.16 ▼▽---upd(ajChkAutoSetKyukeiTime()追加)%>
			<input type="button" value="登録" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="if(afChkKakunin()){if(ajChkAutoSetKyukeiTime()==true){ajSubmit(8);}}"></td>
			<%'▲△by Seike end△▲%>
		<td>
			<input type="button" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" onclick="if(afChkKakunin()){ajSubmit(3);}" id="button2" name="button2" ></td>
		<td>
			<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" onclick="reset();ajReset();" id="button12" name="button12"></td>
		</table>
	<%end select%>
	<br>
	<table WIDTH="600px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr height="26px">
			<td width="35%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3">
				<font color="white">従業員コード</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="3">&nbsp;<% = aglngSyainCd %></td></tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3">
				<font color="white">氏名</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="3">&nbsp;<% = agstrSyainNm %></td></tr>   
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3">
				<font color="white">従業員区分</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="3">&nbsp;<% = agstSyainKbnNm(agintKbn) %></td></tr> 
		<%'▼Rev 9.12.15	add▼%>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3">
				<font color="white">自動設定休憩時間</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="3">
			<select name="selAutoKaishiHour" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_timeKyukei(0,00)%></select>時
			<select name="selAutoKaishiMin" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_timeKyukei(1,00)%></select>分&nbsp;～&nbsp;
			<select name="selAutoOwariHour" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_timeKyukei(0,00)%></select>時
			<select name="selAutoOwariMin" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_timeKyukei(1,00)%></select>分
			<input type="button" name="chk" value="設定" onclick="ajAutoSetKyukeiTime();">
				</td></tr> 
		<%'▲by Seike		end▲%>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3" align="center" height="22">
				<font color="white">出勤可能曜日</font></td>
			<td width="34%" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="22">
				<font color="white">シフト時間</font></td>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="22">
				<font color="white">基本勤務時間</font></td>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="22">
				<font color="white">自動休憩時間</font></td></tr>   
	<!--日曜日-->
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="8%" rowspan="3" align="center">
				<font color="white">日</font></td>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">区分</font></td>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">超過時間</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="checkbox" name="chkSunday" <%=agstrSyukkinKbn(agintSunday)%>
				 onclick="ajChkDisable(frmKakunin.chkSunday,frmKakunin.hidSunday,0);">&nbsp;
<%			If aglngShiftPatternCnt > 0 Then %>
				 <select name="selShiftPattern" style="width:160px; height:22px;" <%=agstrDisabled(agintSunday)%> onchange="ajChangeShiftPattern(0);">
<%					Call asDropbox_ShiftPattern %>
				 </select></td>
<%			Else %>
				<input type="hidden" name="selShiftPattern">
<%			End If %>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourBK" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_time_Choka(0,afTime(agstrSunday_BK),0,24)%></select>時間
				<select name="selMinBK" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_time_Choka(1,afTime(agstrSunday_BK),0,0)%></select>分</td>
			<%'▼Rev 9.12.15	add▼%>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;</td></tr>
			<%'▲by Seike		end▲%>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">開始時間</font></td>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourS" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintSunday)%>>
				<%call asDropbox_time(0,agstrSunday_S)%></select>時
				<select name="selMinS" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintSunday)%>>
				<%call asDropbox_time(1,agstrSunday_S)%></select>分</td> 
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourBS" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(0,agstrSunday_BS)%></select>時
				<select name="selMinBS" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(1,agstrSunday_BS)%></select>分</td>
			<%'▼Rev 9.12.15	add▼%>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourAS" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_timeKyukei(0,agstrSunday_AS)%></select>時
				<select name="selMinAS" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_timeKyukei(1,agstrSunday_AS)%></select>分</td></tr>
			<%'▲by Seike		end▲%>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">終了時間</font></td>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourT" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintSunday)%>>
				<%call asDropbox_time(0,agstrSunday_T)%></select>時
				<select name="selMinT" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintSunday)%>>
				<%call asDropbox_time(1,agstrSunday_T)%></select>分</td> 
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourBT" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(0,agstrSunday_BT)%></select>時
				<select name="selMinBT" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(1,agstrSunday_BT)%></select>分</td>
			<%'▼Rev 9.12.15	add▼%>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourAT" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_timeKyukei(0,agstrSunday_AT)%></select>時
				<select name="selMinAT" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_timeKyukei(1,agstrSunday_AT)%></select>分</td></tr>
			<%'▲by Seike		end▲%>
	<!--月曜日-->
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="50px" rowspan="3" align="center">
				<font color="white">月</font></td>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">区分</font></td>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">超過時間</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="checkbox" name="chkMonday" <%=agstrSyukkinKbn(agintMonday)%>
				 onclick="ajChkDisable(frmKakunin.chkMonday,frmKakunin.hidMonday,1);">&nbsp;
<%			If aglngShiftPatternCnt > 0 Then %>
				 <select name="selShiftPattern" style="width:160px; height:22px;" <%=agstrDisabled(agintMonday)%> onchange="ajChangeShiftPattern(1);">
<%					Call asDropbox_ShiftPattern %>
				 </select></td>
<%			Else %>
				<input type="hidden" name="selShiftPattern">
<%			End If %>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourBK" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_time_Choka(0,afTime(agstrMonday_BK),0,24)%></select>時間
				<select name="selMinBK" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_time_Choka(1,afTime(agstrMonday_BK),0,0)%></select>分</td>
			<%'▼Rev 9.12.15	add▼%>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;</td></tr>
			<%'▲by Seike		end▲%>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">開始時間</font></td>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourS" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintMonday)%>>
				<%call asDropbox_time(0,agstrMonday_S)%></select>時
				<select name="selMinS" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintMonday)%>>
				<%call asDropbox_time(1,agstrMonday_S)%></select>分</td>  
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourBS" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(0,agstrMonday_BS)%></select>時
				<select name="selMinBS" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(1,agstrMonday_BS)%></select>分</td>
			<%'▼Rev 9.12.15	add▼%>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourAS" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_timeKyukei(0,agstrMonday_AS)%></select>時
				<select name="selMinAS" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_timeKyukei(1,agstrMonday_AS)%></select>分</td></tr>
			<%'▲by Seike		end▲%>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">終了時間</font></td>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourT" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintMonday)%>>
				<%call asDropbox_time(0,agstrMonday_T)%></select>時
				<select name="selMinT" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintMonday)%>>
				<%call asDropbox_time(1,agstrMonday_T)%></select>分</td> 
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourBT" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(0,agstrMonday_BT)%></select>時
				<select name="selMinBT" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(1,agstrMonday_BT)%></select>分</td>
			<%'▼Rev 9.12.15	add▼%>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourAT" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_timeKyukei(0,agstrMonday_AT)%></select>時
				<select name="selMinAT" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_timeKyukei(1,agstrMonday_AT)%></select>分</td></tr>
			<%'▲by Seike		end▲%>
	<!--火曜日-->
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="50px" rowspan="3" align="center">
				<font color="white">火</font></td>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">区分</font></td>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">超過時間</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="checkbox" name="chkTuesday" <%=agstrSyukkinKbn(agintTuesDay)%>
				 onclick="ajChkDisable(frmKakunin.chkTuesday,frmKakunin.hidTuesday,2);">&nbsp;
<%			If aglngShiftPatternCnt > 0 Then %>
				 <select name="selShiftPattern" style="width:160px; height:22px;" <%=agstrDisabled(agintTuesDay)%> onchange="ajChangeShiftPattern(2);">
<%					Call asDropbox_ShiftPattern %>
				 </select></td>
<%			Else %>
				<input type="hidden" name="selShiftPattern">
<%			End If %>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourBK" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_time_Choka(0,afTime(agstrTuesday_BK),0,24)%></select>時間
				<select name="selMinBK" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_time_Choka(1,afTime(agstrTuesday_BK),0,0)%></select>分</td>
			<%'▼Rev 9.12.15	add▼%>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;</td></tr>
			<%'▲by Seike		end▲%>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">開始時間</font></td>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourS" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintTuesDay)%>>
				<%call asDropbox_time(0,agstrTuesDay_S)%></select>時
				<select name="selMinS" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintTuesDay)%>>
				<%call asDropbox_time(1,agstrTuesDay_S)%></select>分</td> 
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourBS" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(0,agstrTuesDay_BS)%></select>時
				<select name="selMinBS" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(1,agstrTuesDay_BS)%></select>分</td>
			<%'▼Rev 9.12.15	add▼%>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourAS" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_timeKyukei(0,agstrTuesDay_AS)%></select>時
				<select name="selMinAS" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_timeKyukei(1,agstrTuesDay_AS)%></select>分</td></tr>
			<%'▲by Seike		end▲%>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">終了時間</font></td>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourT" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintTuesDay)%>>
				<%call asDropbox_time(0,agstrTuesDay_T)%></select>時
				<select name="selMinT" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintTuesDay)%>>
				<%call asDropbox_time(1,agstrTuesDay_T)%></select>分</td>  
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourBT" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(0,agstrTuesDay_BT)%></select>時
				<select name="selMinBT" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(1,agstrTuesDay_BT)%></select>分</td>
			<%'▼Rev 9.12.15	add▼%>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourAT" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_timeKyukei(0,agstrTuesDay_AT)%></select>時
				<select name="selMinAT" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_timeKyukei(1,agstrTuesDay_AT)%></select>分</td></tr>
			<%'▲by Seike		end▲%>
	<!--水曜日-->
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="50px" rowspan="3" align="center">
				<font color="white">水</font></td>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">区分</font></td>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">超過時間</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="checkbox" name="chkWednesday" <%=agstrSyukkinKbn(agintWednesday)%>
				 onclick="ajChkDisable(frmKakunin.chkWednesday,frmKakunin.hidWednesday,3);">&nbsp;
<%			If aglngShiftPatternCnt > 0 Then %>
				 <select name="selShiftPattern" style="width:160px; height:22px;" <%=agstrDisabled(agintWednesday)%> onchange="ajChangeShiftPattern(3);">
<%					Call asDropbox_ShiftPattern %>
				 </select></td>
<%			Else %>
				<input type="hidden" name="selShiftPattern">
<%			End If %>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourBK" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_time_Choka(0,afTime(agstrWednesday_BK),0,24)%></select>時間
				<select name="selMinBK" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_time_Choka(1,afTime(agstrWednesday_BK),0,0)%></select>分</td>
			<%'▼Rev 9.12.15	add▼%>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;</td></tr>
			<%'▲by Seike		end▲%>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">開始時間</font></td>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourS" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintWednesday)%>>
				<%call asDropbox_time(0,agstrWednesday_S)%></select>時
				<select name="selMinS" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintWednesday)%>>
				<%call asDropbox_time(1,agstrWednesday_S)%></select>分</td>  
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourBS" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(0,agstrWednesday_BS)%></select>時
				<select name="selMinBS" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(1,agstrWednesday_BS)%></select>分</td>
			<%'▼Rev 9.12.15	add▼%>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourAS" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_timeKyukei(0,agstrWednesday_AS)%></select>時
				<select name="selMinAS" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_timeKyukei(1,agstrWednesday_AS)%></select>分</td></tr>
			<%'▲by Seike		end▲%>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">終了時間</font></td>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourT" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintWednesday)%>>
				<%call asDropbox_time(0,agstrWednesday_T)%></select>時
				<select name="selMinT" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintWednesday)%>>
				<%call asDropbox_time(1,agstrWednesday_T)%></select>分</td>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourBT" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(0,agstrWednesday_BT)%></select>時
				<select name="selMinBT" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(1,agstrWednesday_BT)%></select>分</td>
			<%'▼Rev 9.12.15	add▼%>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourAT" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_timeKyukei(0,agstrWednesday_AT)%></select>時
				<select name="selMinAT" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_timeKyukei(1,agstrWednesday_AT)%></select>分</td></tr>
			<%'▲by Seike		end▲%>
	<!--木曜日-->
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="50px" rowspan="3" align="center">
				<font color="white">木</font></td>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">区分</font></td>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">超過時間</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="checkbox" name="chkThursday" <%=agstrSyukkinKbn(agintThursday)%>
				 onclick="ajChkDisable(frmKakunin.chkThursday,frmKakunin.hidThursday,4);">&nbsp;
<%			If aglngShiftPatternCnt > 0 Then %>
				 <select name="selShiftPattern" style="width:160px; height:22px;" <%=agstrDisabled(agintThursday)%> onchange="ajChangeShiftPattern(4);">
<%					Call asDropbox_ShiftPattern %>
				 </select></td>
<%			Else %>
				<input type="hidden" name="selShiftPattern">
<%			End If %>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourBK" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_time_Choka(0,afTime(agstrThursday_BK),0,24)%></select>時間
				<select name="selMinBK" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_time_Choka(1,afTime(agstrThursday_BK),0,0)%></select>分</td>
			<%'▼Rev 9.12.15	add▼%>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;</td></tr>
			<%'▲by Seike		end▲%>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">開始時間</font></td>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourS" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintThursday)%>>
				<%call asDropbox_time(0,agstrThursday_S)%></select>時
				<select name="selMinS" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintThursday)%>>
				<%call asDropbox_time(1,agstrThursday_S)%></select>分</td> 
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourBS" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(0,agstrThursday_BS)%></select>時
				<select name="selMinBS" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(1,agstrThursday_BS)%></select>分</td>
			<%'▼Rev 9.12.15	add▼%>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourAS" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_timeKyukei(0,agstrThursday_AS)%></select>時
				<select name="selMinAS" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_timeKyukei(1,agstrThursday_AS)%></select>分</td></tr>
			<%'▲by Seike		end▲%>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">終了時間</font></td>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourT" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintThursday)%>>
				<%call asDropbox_time(0,agstrThursday_T)%></select>時
				<select name="selMinT" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintThursday)%>>
				<%call asDropbox_time(1,agstrThursday_T)%></select>分</td>  
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourBT" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(0,agstrThursday_BT)%></select>時
				<select name="selMinBT" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(1,agstrThursday_BT)%></select>分</td>
			<%'▼Rev 9.12.15	add▼%>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourAT" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_timeKyukei(0,agstrThursday_AT)%></select>時
				<select name="selMinAT" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_timeKyukei(1,agstrThursday_AT)%></select>分</td></tr>
			<%'▲by Seike		end▲%>
	<!--金曜日-->
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="50px" rowspan="3" align="center">
				<font color="white">金</font></td>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">区分</font></td>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">超過時間</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="checkbox" name="chkFriday" <%=agstrSyukkinKbn(agintFriday)%>
				 onclick="ajChkDisable(frmKakunin.chkFriday,frmKakunin.hidFriday,5);">&nbsp;
<%			If aglngShiftPatternCnt > 0 Then %>
				 <select name="selShiftPattern" style="width:160px; height:22px;" <%=agstrDisabled(agintFriday)%> onchange="ajChangeShiftPattern(5);">
<%					Call asDropbox_ShiftPattern %>
				 </select></td>
<%			Else %>
				<input type="hidden" name="selShiftPattern">
<%			End If %>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourBK" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_time_Choka(0,afTime(agstrFriday_BK),0,24)%></select>時間
				<select name="selMinBK" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_time_Choka(1,afTime(agstrFriday_BK),0,0)%></select>分</td>
			<%'▼Rev 9.12.15	add▼%>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;</td></tr>
			<%'▲by Seike		end▲%>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">開始時間</font></td>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourS" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintFriday)%>>
				<%call asDropbox_time(0,agstrFriday_S)%></select>時
				<select name="selMinS" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintFriday)%>>
				<%call asDropbox_time(1,agstrFriday_S)%></select>分</td> 
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourBS" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(0,agstrFriday_BS)%></select>時
				<select name="selMinBS" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(1,agstrFriday_BS)%></select>分</td>
			<%'▼Rev 9.12.15	add▼%>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourAS" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_timeKyukei(0,agstrFriday_AS)%></select>時
				<select name="selMinAS" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_timeKyukei(1,agstrFriday_AS)%></select>分</td></tr>
			<%'▲by Seike		end▲%>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">終了時間</font></td>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourT" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintFriday)%>>
				<%call asDropbox_time(0,agstrFriday_T)%></select>時
				<select name="selMinT" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintFriday)%>>
				<%call asDropbox_time(1,agstrFriday_T)%></select>分</td>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourBT" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(0,agstrFriday_BT)%></select>時
				<select name="selMinBT" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(1,agstrFriday_BT)%></select>分</td>
			<%'▼Rev 9.12.15	add▼%>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourAT" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_timeKyukei(0,agstrFriday_AT)%></select>時
				<select name="selMinAT" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_timeKyukei(1,agstrFriday_AT)%></select>分</td></tr>
			<%'▲by Seike		end▲%>
	<!--土曜日-->
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="50px" rowspan="3" align="center">
				<font color="white">土</font></td>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">区分</font></td>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">超過時間</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="checkbox" name="chkSaturday" <%=agstrSyukkinKbn(agintSaturday)%>
				 onclick="ajChkDisable(frmKakunin.chkSaturday,frmKakunin.hidSaturday,6);">&nbsp;
<%			If aglngShiftPatternCnt > 0 Then %>
				 <select name="selShiftPattern" style="width:160px; height:22px;" <%=agstrDisabled(agintSaturday)%> onchange="ajChangeShiftPattern(6);">
<%					Call asDropbox_ShiftPattern %>
				 </select></td>
<%			Else %>
				<input type="hidden" name="selShiftPattern">
<%			End If %>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourBK" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_time_Choka(0,afTime(agstrSaturday_BK),0,24)%></select>時間
				<select name="selMinBK" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_time_Choka(1,afTime(agstrSaturday_BK),0,0)%></select>分</td>
			<%'▼Rev 9.12.15	add▼%>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;</td></tr>
			<%'▲by Seike		end▲%>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">開始時間</font></td>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourS" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintSaturday)%>>
				<%call asDropbox_time(0,agstrSaturday_S)%></select>時
				<select name="selMinS" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintSaturday)%>>
				<%call asDropbox_time(1,agstrSaturday_S)%></select>分</td> 
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourBS" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(0,agstrSaturday_BS)%></select>時
				<select name="selMinBS" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(1,agstrSaturday_BS)%></select>分</td>
			<%'▼Rev 9.12.15	add▼%>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourAS" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_timeKyukei(0,agstrSaturday_AS)%></select>時
				<select name="selMinAS" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_timeKyukei(1,agstrSaturday_AS)%></select>分</td></tr>
			<%'▲by Seike		end▲%>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">終了時間</font></td>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourT" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintSaturday)%>>
				<%call asDropbox_time(0,agstrSaturday_T)%></select>時
				<select name="selMinT" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintSaturday)%>>
				<%call asDropbox_time(1,agstrSaturday_T)%></select>分</td>  
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourBT" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(0,agstrSaturday_BT)%></select>時
				<select name="selMinBT" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(1,agstrSaturday_BT)%></select>分</td>
			<%'▼Rev 9.12.15	add▼%>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourAT" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_timeKyukei(0,agstrSaturday_AT)%></select>時
				<select name="selMinAT" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_timeKyukei(1,agstrSaturday_AT)%></select>分</td></tr>
			<%'▲by Seike		end▲%>
	<!--祝祭日-->
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="50px" rowspan="3" align="center">
				<font color="white">祝祭</font></td>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">区分</font></td>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">超過時間</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="checkbox" name="chkSyukusai" <%=agstrSyukkinKbn(agintSyukujitu)%>
				 onclick="ajChkDisable(frmKakunin.chkSyukusai,frmKakunin.hidSyukusai,7);">&nbsp;
<%			If aglngShiftPatternCnt > 0 Then %>
				 <select name="selShiftPattern" style="width:160px; height:22px;" <%=agstrDisabled(agintSyukujitu)%> onchange="ajChangeShiftPattern(7);">
<%					Call asDropbox_ShiftPattern %>
				 </select></td>
<%			Else %>
				<input type="hidden" name="selShiftPattern">
<%			End If %>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourBK" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_time_Choka(0,afTime(agstrSyukujitu_BK),0,24)%></select>時間
				<select name="selMinBK" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_time_Choka(1,afTime(agstrSyukujitu_BK),0,0)%></select>分</td>
			<%'▼Rev 9.12.15	add▼%>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;</td></tr>
			<%'▲by Seike		end▲%>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">開始時間</font></td>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourS" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintSyukujitu)%>>
				<%call asDropbox_time(0,agstrSyukujitu_S)%></select>時
				<select name="selMinS" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintSyukujitu)%>>
				<%call asDropbox_time(1,agstrSyukujitu_S)%></select>分</td> 
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourBS" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(0,agstrSyukujitu_BS)%></select>時
				<select name="selMinBS" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(1,agstrSyukujitu_BS)%></select>分</td>
			<%'▼Rev 9.12.15	add▼%>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourAS" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_timeKyukei(0,agstrSyukujitu_AS)%></select>時
				<select name="selMinAS" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_timeKyukei(1,agstrSyukujitu_AS)%></select>分</td></tr>
			<%'▲by Seike		end▲%>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">終了時間</font></td>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourT" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintSyukujitu)%>>
				<%call asDropbox_time(0,agstrSyukujitu_T)%></select>時
				<select name="selMinT" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintSyukujitu)%>>
				<%call asDropbox_time(1,agstrSyukujitu_T)%></select>分</td>  
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourBT" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(0,agstrSyukujitu_BT)%></select>時
				<select name="selMinBT" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(1,agstrSyukujitu_BT)%></select>分</td>
			<%'▼Rev 9.12.15	add▼%>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourAT" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_timeKyukei(0,agstrSyukujitu_AT)%></select>時
				<select name="selMinAT" style="HEIGHT: 22px;WIDTH: 40px;" >
				<%call asDropbox_timeKyukei(1,agstrSyukujitu_AT)%></select>分</td></tr>
			<%'▲by Seike		end▲%>
		</table>
		<p>
		<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
		<tr align="center">
			<td>
				<input type="hidden" name="hidPhase" value="<% = agintPhase %>">
				
				<input type="hidden" name="hidSyainCd" value="<% = aglngSyainCd %>">
				<input type="hidden" name="selKubun" value="<% = agintKbn %>">
				<input type="hidden" name="selKanriKubun" value="<% = Request("selKanriKubun") %>">
				<input type="hidden" name="hidID" value="0">
				<input type="hidden" name="hidSyainNm" value="<% = agstrSyainNm %>">
				<input type="hidden" name="hidKana" value="<% = agstrSyainKanaNm %>">
				<input type="hidden" name="selSeibetsu" value="<% = agintSeibetu %>">
				<input type="hidden" name="selKikon" value="<% = agintKikon %>">
				<input type="hidden" name="selKoujo" value="<% = agintKoujo %>">
				<input type="hidden" name="selShift" value="<% = agintShiftRank %>">
				<input type="hidden" name="selOuen" value="<% = agintOuenKbn %>">
				<input type="hidden" name="selShuttaikin" value="<% = agintShuttaikinKbn %>">
				<input type="hidden" name="hidBirthday" value="<% = agstrBirthday %>">
				<input type="hidden" name="hidBirthdayNm" value="<% = Request("hidBirthdayNm") %>">
				<input type="hidden" name="hidYubin" value="<% = agstrYubinNo %>">
				<input type="hidden" name="hidAddress1" value="<% = agstrAddress1 %>">
				<input type="hidden" name="hidAddress2" value="<% = agstrAddress2 %>">
				<input type="hidden" name="hidTel" value="<% = agstrTel %>">
				<input type="hidden" name="hidKeitai" value="<% = agstrHandyPhone %>">
				<input type="hidden" name="hidMail" value="<% = agstrMail %>">
				<input type="hidden" name="hidNyusyabi" value="<% = agstrNyusya %>">
				<input type="hidden" name="hidNyusyabiNm" value="<% = Request("hidNyusyabiNm") %>">
				<input type="hidden" name="hidTaisyabi" value="<% = agstrTaisya %>">
				<input type="hidden" name="hidTaisyabiNm" value="<% = Request("hidTaisyabiNm") %>">
				<input type="hidden" name="selTenpoKaishi" value="<% = agstrTenpoStart %>">
				<input type="hidden" name="selTenpoKaishiNm" value="<% = Request("selTenpoKaishiNm") %>">
				<input type="hidden" name="selTenpo" value="<% = aglngOldTenpo %>">
				<input type="hidden" name="hidTenpoNm" value="<% = agstrOldTenpoNm %>">
				<input type="hidden" name="selBusyo" value="<% = aglngOldBusyo %>">
				<input type="hidden" name="hidBusyoNm" value="<% = agstrOldBusyoNm %>">
				<input type="hidden" name="selTenpo_N" value="<% = aglngNewTenpo %>">
				<input type="hidden" name="hidTenpoNm_N" value="<% = agstrNewTenpoNm %>">
				<input type="hidden" name="selBusyo_N" value="<% = aglngNewBusyo %>">
				<input type="hidden" name="hidBusyoNm_N" value="<% = agstrNewBusyoNm %>">
				<input type="hidden" name="selKyuyo" value="<% = agintKyuyoKbn %>">
				<input type="hidden" name="hidTankakaishi" value="<% = agstrTankaStart %>">
				<input type="hidden" name="hidTankakaishiNm" value="<% = Request("hidTankakaishiNm") %>">
				<input type="hidden" name="hidKihonTanka" value="<% = agcurKihonTanka %>">
				<input type="hidden" name="hidTanka1" value="<% = agcurTanka1 %>">
				<input type="hidden" name="hidTanka2" value="<% = agcurTanka2 %>">
				<input type="hidden" name="hidTanka3" value="<% = agcurTanka3 %>">
				<input type="hidden" name="hidTanka4" value="<% = agcurTanka4 %>">
				<input type="hidden" name="hidKihonTanka_N" value="<% = agcurNewKihonTanka %>">
				<input type="hidden" name="hidTanka1_N" value="<% = agcurNewTanka1 %>">
				<input type="hidden" name="hidTanka2_N" value="<% = agcurNewTanka2 %>">
				<input type="hidden" name="hidTanka3_N" value="<% = agcurNewTanka3 %>">
				<input type="hidden" name="hidTanka4_N" value="<% = agcurNewTanka4 %>">
				<input type="hidden" name="hidDaily" value="<% = agcurDaily %>">
				<input type="hidden" name="hidDaily_N" value="<% = agcurDailyNew %>">
				<input type="hidden" name="hidUpKbn" value="<% = agintUpKbn %>">
				<input type="hidden" name="hidUpKbn_N" value="<% = agintUpKbnNew %>">
				<input type="hidden" name="selKoutsuKubun" value="<% = agintKoutuhiKbn %>">
				<input type="hidden" name="hidKoutsuhi" value="<% = aglngKoutuhi %>">
				<input type="hidden" name="hidSunday" value="<% = agintSunday %>">
				<input type="hidden" name="hidKaishi_Sun" value="<% = agstrSunday_S %>">
				<input type="hidden" name="hidOwari_Sun" value="<% = agstrSunday_T %>">
				<input type="hidden" name="hidMonday" value="<% = agintMonday %>">
				<input type="hidden" name="hidKaishi_Mon" value="<% = agstrMonday_S %>">
				<input type="hidden" name="hidOwari_Mon" value="<% = agstrMonday_T %>">
				<input type="hidden" name="hidTuesday" value="<% = agintTuesDay %>">
				<input type="hidden" name="hidKaishi_Tue" value="<% = agstrTuesDay_S %>">
				<input type="hidden" name="hidOwari_Tue" value="<% = agstrTuesDay_T %>">
				<input type="hidden" name="hidWednesday" value="<% = agintWednesday %>">
				<input type="hidden" name="hidKaishi_Wed" value="<% = agstrWednesday_S %>">
				<input type="hidden" name="hidOwari_Wed" value="<% = agstrWednesday_T %>">
				<input type="hidden" name="hidThursday" value="<% = agintThursday %>">
				<input type="hidden" name="hidKaishi_Thu" value="<% = agstrThursday_S %>">
				<input type="hidden" name="hidOwari_Thu" value="<% = agstrThursday_T %>">
				<input type="hidden" name="hidFriday" value="<% = agintFriday %>">
				<input type="hidden" name="hidKaishi_Fri" value="<% = agstrFriday_S %>">
				<input type="hidden" name="hidOwari_Fri" value="<% = agstrFriday_T %>">
				<input type="hidden" name="hidSaturday" value="<% = agintSaturday %>">
				<input type="hidden" name="hidKaishi_Sat" value="<% = agstrSaturday_S %>">
				<input type="hidden" name="hidOwari_Sat" value="<% = agstrSaturday_T %>">
				<input type="hidden" name="hidSyukusai" value="<% = agintSyukujitu %>">
				<input type="hidden" name="hidKaishi_Syu" value="<% = agstrSyukujitu_S %>">
				<input type="hidden" name="hidOwari_Syu" value="<% = agstrSyukujitu_T %>">
				<input type="hidden" name="hidBKaishi_Sun" value="<% = agstrSunday_BS %>">
				<input type="hidden" name="hidBOwari_Sun" value="<% = agstrSunday_BT %>">
				<input type="hidden" name="hidBKaishi_Mon" value="<% = agstrMonday_BS %>">
				<input type="hidden" name="hidBOwari_Mon" value="<% = agstrMonday_BT %>">
				<input type="hidden" name="hidBKaishi_Tue" value="<% = agstrTuesDay_BS %>">
				<input type="hidden" name="hidBOwari_Tue" value="<% = agstrTuesDay_BT %>">
				<input type="hidden" name="hidBKaishi_Wed" value="<% = agstrWednesday_BS %>">
				<input type="hidden" name="hidBOwari_Wed" value="<% = agstrWednesday_BT %>">
				<input type="hidden" name="hidBKaishi_Thu" value="<% = agstrThursday_BS %>">
				<input type="hidden" name="hidBOwari_Thu" value="<% = agstrThursday_BT %>">
				<input type="hidden" name="hidBKaishi_Fri" value="<% = agstrFriday_BS %>">
				<input type="hidden" name="hidBOwari_Fri" value="<% = agstrFriday_BT %>">
				<input type="hidden" name="hidBKaishi_Sat" value="<% = agstrSaturday_BS %>">
				<input type="hidden" name="hidBOwari_Sat" value="<% = agstrSaturday_BT %>">
				<input type="hidden" name="hidBKaishi_Syu" value="<% = agstrSyukujitu_BS %>">
				<input type="hidden" name="hidBOwari_Syu" value="<% = agstrSyukujitu_BT %>">
				<input type="hidden" name="hidBKinmu_Sun" value="<% = agstrSunday_BK %>">
				<input type="hidden" name="hidBKinmu_Mon" value="<% = agstrMonday_BK %>">
				<input type="hidden" name="hidBKinmu_Tue" value="<% = agstrTuesDay_BK %>">
				<input type="hidden" name="hidBKinmu_Wed" value="<% = agstrWednesday_BK %>">
				<input type="hidden" name="hidBKinmu_Thu" value="<% = agstrThursday_BK %>">
				<input type="hidden" name="hidBKinmu_Fri" value="<% = agstrFriday_BK %>">
				<input type="hidden" name="hidBKinmu_Sat" value="<% = agstrSaturday_BK %>">
				<input type="hidden" name="hidBKinmu_Syu" value="<% = agstrSyukujitu_BK %>">
				<%'▼Rev 9.12.15	add▼%>
				<input type="hidden" name="hidAKaishi_Sun"	value="<% = agstrSunday_AS %>">
				<input type="hidden" name="hidAOwari_Sun"	value="<% = agstrSunday_AT %>">
				<input type="hidden" name="hidAKaishi_Mon"	value="<% = agstrMonday_AS %>">
				<input type="hidden" name="hidAOwari_Mon"	value="<% = agstrMonday_AT %>">
				<input type="hidden" name="hidAKaishi_Tue"	value="<% = agstrTuesDay_AS %>">
				<input type="hidden" name="hidAOwari_Tue"	value="<% = agstrTuesDay_AT %>">
				<input type="hidden" name="hidAKaishi_Wed"	value="<% = agstrWednesday_AS %>">
				<input type="hidden" name="hidAOwari_Wed"	value="<% = agstrWednesday_AT %>">
				<input type="hidden" name="hidAKaishi_Thu"	value="<% = agstrThursday_AS %>">
				<input type="hidden" name="hidAOwari_Thu"	value="<% = agstrThursday_AT %>">
				<input type="hidden" name="hidAKaishi_Fri"	value="<% = agstrFriday_AS %>">
				<input type="hidden" name="hidAOwari_Fri"	value="<% = agstrFriday_AT %>">
				<input type="hidden" name="hidAKaishi_Sat"	value="<% = agstrSaturday_AS %>">
				<input type="hidden" name="hidAOwari_Sat"	value="<% = agstrSaturday_AT %>">
				<input type="hidden" name="hidAKaishi_Syu"	value="<% = agstrSyukujitu_AS %>">
				<input type="hidden" name="hidAOwari_Syu"	value="<% = agstrSyukujitu_AT %>">
				<%'▲by Seike		end▲%>
				<input type="hidden" name="hidFcOwnerKigyoCd" value="<% = Request("hidFcOwnerKigyoCd") %>">
				<input type="hidden" name="selKigyo" value="<% = Request("selKigyo") %>">
				<input type="hidden" name="hidKigyoNm" value="<% = Request("hidKigyoNm") %>">
				<%'更新
				select case agintPhase
				case "0","1"%>
						<%'▽▼ Rev9.12.16 ▼▽---upd(ajChkAutoSetKyukeiTime()追加)%>
						<input type="button" value="更新" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="if(afChkKakunin()){if(ajChkAutoSetKyukeiTime()==true){ajSubmit(9);}}" id="button1" name="button1"></td>
						<%'▲△by Seike end△▲%>
					<td>
						<input type="button" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" onclick="if(afChkKakunin()){ajSubmit(1);}" id="button2" name="button2" ></td>
					<td>
						<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" onclick="reset();ajReset();" id="button12" name="button12"></td>
					</table>
				<%case "2","3","4"
				'新規登録%>
						<%'▽▼ Rev9.12.16 ▼▽---upd(ajChkAutoSetKyukeiTime()追加)%>
						<input type="button" value="登録" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="if(afChkKakunin()){if(ajChkAutoSetKyukeiTime()==true){ajSubmit(8);}}"></td>
						<%'▲△by Seike end△▲%>
					<td>
						<input type="button" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" onclick="if(afChkKakunin()){ajSubmit(3);}" id="button2" name="button2" ></td>
					<td>
						<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="button12" name="button12" onclick="reset();ajReset();"></td></tr>
					</table>
				<%end select%>
			</td></tr>
		</table>
		</td>
		</tr>
		</table>
		</form>
	</body>
	</html>
<%
end sub
%>

<%
Sub asDropbox_time(xselect,xDefTime)
'************************************************************************
'*  関数名　　: asDropbox_time() 
'*  版数　　　: 001
'*  機能概要　: ドロップボックス作成(00:00～23:45)
'*  引数　　　: xselect:時間(=0)or分(=1)選択フラグ,xDefTime:デフォルト時刻
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/04/02 Ver 1.0.0 版数を001とする  by 山村
'************************************************************************
Dim xIdx

	if isnull(xDefTime) or xDefTime ="" then
		xDefTime = "00:00"
	end if
	
	select case xselect
	case 0
		for xIdx=0 to 23
			if cstr(Right("0" & xIdx,2)) = cstr(left(xDefTime,2)) then%>
				<OPTION selectED value="<%=Right("0" & xIdx,2)%>"><%=Right("0" & xIdx,2)%></OPTION><%
			else
%>				<OPTION value="<%=Right("0" & xIdx,2)%>"><%=Right("0" & xIdx,2)%></OPTION><%
			end if
		next
	case 1
		for xIdx=0 to 45 step 15
			if cstr(Right("0" & xIdx,2)) = cstr(right(xDefTime,2)) then%>
				<OPTION selectED value="<%=Right("0" & xIdx,2)%>"><%=Right("0" & xIdx,2)%></OPTION><%
			else
%>				<OPTION value="<%=Right("0" & xIdx,2)%>"><%=Right("0" & xIdx,2)%></OPTION><%
			end if
		next
	end select
End sub
%>

<%
Sub asDropbox_time_Choka(xselect,xDefTime,xstartH,xendH)
'************************************************************************
'*  関数名　　: asDropbox_time_Choka() 
'*  版数　　　: 001
'*  機能概要　: ドロップボックス作成(00:00～23:45)
'*  引数　　　: xselect:時間(=0)or分(=1)選択フラグ,xDefTime:デフォルト時刻
'*            : xstartH(リスト選択開始時間),xendH(リスト選択終了時間)
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/03/31 Ver 5.3.31 asDropbox_timeを超過時間のリストボックス用に改造
'                                      (引数にstart時間,end時間を追加) by 後藤
'************************************************************************
Dim xIdx

	if isnull(xDefTime) or xDefTime ="" then
		xDefTime = "00:00"
	end if
	
	select case xselect
	case 0
		for xIdx=xstartH to xendH
			if cstr(Right("0" & xIdx,2)) = cstr(left(xDefTime,2)) then%>
				<OPTION selectED value="<%=Right("0" & xIdx,2)%>"><%=Right("0" & xIdx,2)%></OPTION><%
			else
%>				<OPTION value="<%=Right("0" & xIdx,2)%>"><%=Right("0" & xIdx,2)%></OPTION><%
			end if
		next
	case 1
		for xIdx=0 to 45 step 15
			if cstr(Right("0" & xIdx,2)) = cstr(right(xDefTime,2)) then%>
				<OPTION selectED value="<%=Right("0" & xIdx,2)%>"><%=Right("0" & xIdx,2)%></OPTION><%
			else
%>				<OPTION value="<%=Right("0" & xIdx,2)%>"><%=Right("0" & xIdx,2)%></OPTION><%
			end if
		next
	end select
End sub
%>

<%
Sub asDropbox_ShiftPattern()
'************************************************************************
'*  関数名　　: asDropbox_ShiftPattern() 
'*  版数　　　: 001
'*  機能概要　: シフトパターンドロップボックスHTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/11/30 Rev 7.11.29 新規作成 by 安倍
'************************************************************************
	Dim xIdx

	' 項目には選択なしを含む
%>	<option value="0000:0000:00">選択なし</option>
<%	For xIdx = 0 To aglngShiftPatternCnt - 1 %>
		<option value="<%=Right("00" & agstrShiftPatternTbl(0, xIdx), 2) & agstrShiftPatternTbl(2, xIdx) & agstrShiftPatternTbl(3, xIdx)%>">
			<%=agstrShiftPatternTbl(1, xIdx)%>
		</option>
<%	Next

	Exit Sub
End Sub
%>

<%
'▼Rev 9.12.15		add▼
Sub asDropbox_timeKyukei(xselect,xDefTime)
'************************************************************************
'*  関数名　　: asDropbox_time() 
'*  版数　　　: 001
'*  機能概要　: ドロップボックス作成(00:00～23:45) & NULL
'*  引数　　　: xselect:時間(=0)or分(=1)選択フラグ,xDefTime:デフォルト時刻
'*  戻り値　　: 無し
'*  備考　　　: 休憩時間用に空白項目を追加
'*  更新履歴　: 2009/12/15 Ver 1.0.0 版数を001とする  by Seike
'************************************************************************
Dim xIdx
	if isnull(xDefTime) or xDefTime ="" then
		xDefTime = ""
		%><OPTION selectED value=""></OPTION><%
	else
		%><OPTION value=""></OPTION><%
	end if
	
	select case xselect
	case 0
		for xIdx=0 to 23
			if cstr(Right("0" & xIdx,2)) = cstr(left(xDefTime,2)) then%>
				<OPTION selectED value="<%=Right("0" & xIdx,2)%>"><%=Right("0" & xIdx,2)%></OPTION><%
			else
%>				<OPTION value="<%=Right("0" & xIdx,2)%>"><%=Right("0" & xIdx,2)%></OPTION><%
			end if
		next
	case 1
		for xIdx=0 to 45 step 15
			if cstr(Right("0" & xIdx,2)) = cstr(right(xDefTime,2)) then%>
				<OPTION selectED value="<%=Right("0" & xIdx,2)%>"><%=Right("0" & xIdx,2)%></OPTION><%
			else
%>				<OPTION value="<%=Right("0" & xIdx,2)%>"><%=Right("0" & xIdx,2)%></OPTION><%
			end if
		next
	end select
End sub
'▲by Seike		end▲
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
'*  更新履歴　: 2007/11/30 Rev 7.11.30 新規作成 by 安倍
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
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
