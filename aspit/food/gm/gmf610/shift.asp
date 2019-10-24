<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : shift.asp
'*  版数　　　　　: 001
'*  機能概要　　　: シフト時間の入力画面
'*  備考　　　　　:
'*  更新履歴　　　: 2002/04/02 Ver 001 版数を001とする  by 山村
'************************************************************************
%>


<%
Dim agintPhase

'☆☆☆☆　ﾌｨｰﾙﾄﾞ用変数定義　☆☆☆☆
Dim aglngSyainCd		'社員ｺｰﾄﾞ
Dim agintKbn			'従業員区分
Dim agstrSyainNm		'社員名称
Dim agstrSyainKanaNm	'社員かな名称
Dim agintSeibetu		'性別
Dim agintKikon			'既婚情報
Dim agintKoujo			'控除区分
Dim agintShiftRank		'ｼﾌﾄﾗﾝｸ  
Dim agintOuenKbn		'応援区分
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
Dim agcurTanka1			'単価1
Dim agcurTanka2			'単価2
Dim agcurTanka3			'単価3
Dim agcurTanka4			'単価4
Dim agcurNewTanka1		'新単価1
Dim agcurNewTanka2		'新単価2
Dim agcurNewTanka3		'新単価3
Dim agcurNewTanka4		'新単価4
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

Dim agstSyainKbnNm(2)	'従業員区分名
Dim agstrSyukkinKbn(1)	'出勤区分
Dim agstrDisabled(1)	'出勤時間制御

	'メイン
	call asMain
	
Sub asMain()

	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub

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
	agcurTanka1			= Request("hidTanka1")		'単価1
	agcurTanka2			= Request("hidTanka2")		'単価2
	agcurTanka3			= Request("hidTanka3")		'単価3
	agcurTanka4			= Request("hidTanka4")		'単価4
	agcurNewTanka1		= Request("hidTanka1_N")	'新単価1
	agcurNewTanka2		= Request("hidTanka2_N")	'新単価2
	agcurNewTanka3		= Request("hidTanka3_N")	'新単価3
	agcurNewTanka4		= Request("hidTanka4_N")	'新単価4
	agintKoutuhiKbn		= Request("selKoutsuKubun")	'交通費区分
	aglngKoutuhi		= Request("hidKoutsuhi")	'交通費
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
'*  関数名　　: asEditHTML
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/04/02 Ver 1.0.0 版数を001とする  by 山村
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
		frmKakunin.selMinT[xIdx].disabled=false;}
	else{
		xSetCtlNm.value=1;
		frmKakunin.selHourS[xIdx].disabled=true;
		frmKakunin.selMinS[xIdx].disabled=true;
		frmKakunin.selHourT[xIdx].disabled=true;
		frmKakunin.selMinT[xIdx].disabled=true;}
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
}
//-->
</script>

<body OnLoad="frmKakunin.chkSunday.focus();">
			<input type="hidden" name="hidPhase">
	<center>
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" >
	<tr><td>
	<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
	<%'更新
	select case agintPhase
	case "0","1"%>
			<input type="button" value="更新" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="ajSubmit(9);" id="button1" name="button1"></td>
		<td>
			<input type="button" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" onclick="ajSubmit(1);" id="button2" name="button2" ></td>
		<td>
			<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" onclick="reset();ajReset();" id="button12" name="button12"></td>
		</table>
	<%case "2","3","4"
	'新規登録%>
			<input type="button" value="登録" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="ajSubmit(8);"></td>
		<td>
			<input type="button" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" onclick="ajSubmit(3);" id="button2" name="button2" ></td>
		<td>
			<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" onclick="reset();ajReset();" id="button12" name="button12"></td>
		</table>
	<%end select%>
	<br>
	<table WIDTH="480px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr height="26px">
			<td width="35%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2">
				<font color="white">従業員コード</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">&nbsp;<% = aglngSyainCd %></td></tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2">
				<font color="white">氏名</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">&nbsp;<% = agstrSyainNm %></td></tr>   
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2">
				<font color="white">従業員区分</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">&nbsp;<% = agstSyainKbnNm(agintKbn) %></td></tr>   
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2" align="center" height="22">
				<font color="white">出勤可能曜日</font></td>
			<td width="34%" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="22">
				<font color="white">シフト時間</font></td>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="22">
				<font color="white">基本勤務時間</font></td></tr>   
	<!--日曜日-->
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="8%" rowspan="3" align="center">
				<font color="white">日</font></td>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">区分</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="checkbox" name="chkSunday" <%=agstrSyukkinKbn(agintSunday)%>
				 onclick="ajChkDisable(frmKakunin.chkSunday,frmKakunin.hidSunday,0);"></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;</td></tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">開始時間</font></td>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourS" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintSunday)%>>
				<%call asDropbox_time(0,agstrSunday_S)%></select>時
				<select name="selMinS" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintSunday)%>>
				<%call asDropbox_time(1,agstrSunday_S)%></select>分</td> 
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourBS" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(0,agstrSunday_BS)%></select>時
				<select name="selMinBS" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(1,agstrSunday_BS)%></select>分</td></tr>  
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">終了時間</font></td>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourT" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintSunday)%>>
				<%call asDropbox_time(0,agstrSunday_T)%></select>時
				<select name="selMinT" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintSunday)%>>
				<%call asDropbox_time(1,agstrSunday_T)%></select>分</td> 
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourBT" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(0,agstrSunday_BT)%></select>時
				<select name="selMinBT" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(1,agstrSunday_BT)%></select>分</td></tr>  
	<!--月曜日-->
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="50px" rowspan="3" align="center">
				<font color="white">月</font></td>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">区分</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="checkbox" name="chkMonday" <%=agstrSyukkinKbn(agintMonday)%>
				 onclick="ajChkDisable(frmKakunin.chkMonday,frmKakunin.hidMonday,1);"></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;</td></tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">開始時間</font></td>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourS" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintMonday)%>>
				<%call asDropbox_time(0,agstrMonday_S)%></select>時
				<select name="selMinS" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintMonday)%>>
				<%call asDropbox_time(1,agstrMonday_S)%></select>分</td>  
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourBS" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(0,agstrMonday_BS)%></select>時
				<select name="selMinBS" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(1,agstrMonday_BS)%></select>分</td></tr>  
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">終了時間</font></td>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourT" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintMonday)%>>
				<%call asDropbox_time(0,agstrMonday_T)%></select>時
				<select name="selMinT" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintMonday)%>>
				<%call asDropbox_time(1,agstrMonday_T)%></select>分</td> 
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourBT" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(0,agstrMonday_BT)%></select>時
				<select name="selMinBT" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(1,agstrMonday_BT)%></select>分</td></tr>  
	<!--火曜日-->
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="50px" rowspan="3" align="center">
				<font color="white">火</font></td>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">区分</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="checkbox" name="chkTuesday" <%=agstrSyukkinKbn(agintTuesDay)%>
				 onclick="ajChkDisable(frmKakunin.chkTuesday,frmKakunin.hidTuesday,2);"></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;</td></tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">開始時間</font></td>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourS" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintTuesDay)%>>
				<%call asDropbox_time(0,agstrTuesDay_S)%></select>時
				<select name="selMinS" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintTuesDay)%>>
				<%call asDropbox_time(1,agstrTuesDay_S)%></select>分</td> 
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourBS" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(0,agstrTuesDay_BS)%></select>時
				<select name="selMinBS" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(1,agstrTuesDay_BS)%></select>分</td></tr>  
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">終了時間</font></td>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourT" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintTuesDay)%>>
				<%call asDropbox_time(0,agstrTuesDay_T)%></select>時
				<select name="selMinT" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintTuesDay)%>>
				<%call asDropbox_time(1,agstrTuesDay_T)%></select>分</td>  
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourBT" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(0,agstrTuesDay_BT)%></select>時
				<select name="selMinBT" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(1,agstrTuesDay_BT)%></select>分</td></tr>  
	<!--水曜日-->
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="50px" rowspan="3" align="center">
				<font color="white">水</font></td>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">区分</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="checkbox" name="chkWednesday" <%=agstrSyukkinKbn(agintWednesday)%>
				 onclick="ajChkDisable(frmKakunin.chkWednesday,frmKakunin.hidWednesday,3);"></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;</td></tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">開始時間</font></td>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourS" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintWednesday)%>>
				<%call asDropbox_time(0,agstrWednesday_S)%></select>時
				<select name="selMinS" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintWednesday)%>>
				<%call asDropbox_time(1,agstrWednesday_S)%></select>分</td>  
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourBS" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(0,agstrWednesday_BS)%></select>時
				<select name="selMinBS" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(1,agstrWednesday_BS)%></select>分</td></tr>  
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">終了時間</font></td>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourT" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintWednesday)%>>
				<%call asDropbox_time(0,agstrWednesday_T)%></select>時
				<select name="selMinT" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintWednesday)%>>
				<%call asDropbox_time(1,agstrWednesday_T)%></select>分</td>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourBT" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(0,agstrWednesday_BT)%></select>時
				<select name="selMinBT" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(1,agstrWednesday_BT)%></select>分</td></tr>  
	<!--木曜日-->
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="50px" rowspan="3" align="center">
				<font color="white">木</font></td>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">区分</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="checkbox" name="chkThursday" <%=agstrSyukkinKbn(agintThursday)%>
				 onclick="ajChkDisable(frmKakunin.chkThursday,frmKakunin.hidThursday,4);"></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;</td></tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">開始時間</font></td>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourS" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintThursday)%>>
				<%call asDropbox_time(0,agstrThursday_S)%></select>時
				<select name="selMinS" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintThursday)%>>
				<%call asDropbox_time(1,agstrThursday_S)%></select>分</td> 
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourBS" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(0,agstrThursday_BS)%></select>時
				<select name="selMinBS" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(1,agstrThursday_BS)%></select>分</td></tr>  
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">終了時間</font></td>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourT" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintThursday)%>>
				<%call asDropbox_time(0,agstrThursday_T)%></select>時
				<select name="selMinT" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintThursday)%>>
				<%call asDropbox_time(1,agstrThursday_T)%></select>分</td>  
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourBT" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(0,agstrThursday_BT)%></select>時
				<select name="selMinBT" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(1,agstrThursday_BT)%></select>分</td></tr>  
	<!--金曜日-->
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="50px" rowspan="3" align="center">
				<font color="white">金</font></td>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">区分</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="checkbox" name="chkFriday" <%=agstrSyukkinKbn(agintFriday)%>
				 onclick="ajChkDisable(frmKakunin.chkFriday,frmKakunin.hidFriday,5);"></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;</td></tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">開始時間</font></td>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourS" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintFriday)%>>
				<%call asDropbox_time(0,agstrFriday_S)%></select>時
				<select name="selMinS" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintFriday)%>>
				<%call asDropbox_time(1,agstrFriday_S)%></select>分</td> 
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourBS" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(0,agstrFriday_BS)%></select>時
				<select name="selMinBS" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(1,agstrFriday_BS)%></select>分</td></tr>  
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">終了時間</font></td>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourT" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintFriday)%>>
				<%call asDropbox_time(0,agstrFriday_T)%></select>時
				<select name="selMinT" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintFriday)%>>
				<%call asDropbox_time(1,agstrFriday_T)%></select>分</td>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourBT" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(0,agstrFriday_BT)%></select>時
				<select name="selMinBT" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(1,agstrFriday_BT)%></select>分</td></tr>  
	<!--土曜日-->
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="50px" rowspan="3" align="center">
				<font color="white">土</font></td>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">区分</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="checkbox" name="chkSaturday" <%=agstrSyukkinKbn(agintSaturday)%>
				 onclick="ajChkDisable(frmKakunin.chkSaturday,frmKakunin.hidSaturday,6);"></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;</td></tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">開始時間</font></td>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourS" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintSaturday)%>>
				<%call asDropbox_time(0,agstrSaturday_S)%></select>時
				<select name="selMinS" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintSaturday)%>>
				<%call asDropbox_time(1,agstrSaturday_S)%></select>分</td> 
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourBS" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(0,agstrSaturday_BS)%></select>時
				<select name="selMinBS" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(1,agstrSaturday_BS)%></select>分</td></tr>  
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">終了時間</font></td>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourT" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintSaturday)%>>
				<%call asDropbox_time(0,agstrSaturday_T)%></select>時
				<select name="selMinT" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintSaturday)%>>
				<%call asDropbox_time(1,agstrSaturday_T)%></select>分</td>  
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourBT" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(0,agstrSaturday_BT)%></select>時
				<select name="selMinBT" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(1,agstrSaturday_BT)%></select>分</td></tr>  
	<!--祝祭日-->
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="50px" rowspan="3" align="center">
				<font color="white">祝祭</font></td>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">区分</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="checkbox" name="chkSyukusai" <%=agstrSyukkinKbn(agintSyukujitu)%>
				 onclick="ajChkDisable(frmKakunin.chkSyukusai,frmKakunin.hidSyukusai,7);"></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;</td></tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">開始時間</font></td>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourS" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintSyukujitu)%>>
				<%call asDropbox_time(0,agstrSyukujitu_S)%></select>時
				<select name="selMinS" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintSyukujitu)%>>
				<%call asDropbox_time(1,agstrSyukujitu_S)%></select>分</td> 
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourBS" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(0,agstrSyukujitu_BS)%></select>時
				<select name="selMinBS" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(1,agstrSyukujitu_BS)%></select>分</td></tr>  
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">終了時間</font></td>
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourT" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintSyukujitu)%>>
				<%call asDropbox_time(0,agstrSyukujitu_T)%></select>時
				<select name="selMinT" style="HEIGHT: 22px;WIDTH: 40px;" <%=agstrDisabled(agintSyukujitu)%>>
				<%call asDropbox_time(1,agstrSyukujitu_T)%></select>分</td>  
			<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selHourBT" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(0,agstrSyukujitu_BT)%></select>時
				<select name="selMinBT" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(1,agstrSyukujitu_BT)%></select>分</td></tr>  
		</table>
		<p>
		<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
		<tr align="center">
			<td>
				<input type="hidden" name="hidPhase" value="<% = agintPhase %>">
				
				<input type="hidden" name="hidSyainCd" value="<% = aglngSyainCd %>">
				<input type="hidden" name="selKubun" value="<% = agintKbn %>">
				<input type="hidden" name="hidID" value="0">
				<input type="hidden" name="hidSyainNm" value="<% = agstrSyainNm %>">
				<input type="hidden" name="hidKana" value="<% = agstrSyainKanaNm %>">
				<input type="hidden" name="selSeibetsu" value="<% = agintSeibetu %>">
				<input type="hidden" name="selKikon" value="<% = agintKikon %>">
				<input type="hidden" name="selKoujo" value="<% = agintKoujo %>">
				<input type="hidden" name="selShift" value="<% = agintShiftRank %>">
				<input type="hidden" name="selOuen" value="<% = agintOuenKbn %>">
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
				<input type="hidden" name="hidTanka1" value="<% = agcurTanka1 %>">
				<input type="hidden" name="hidTanka2" value="<% = agcurTanka2 %>">
				<input type="hidden" name="hidTanka3" value="<% = agcurTanka3 %>">
				<input type="hidden" name="hidTanka4" value="<% = agcurTanka4 %>">
				<input type="hidden" name="hidTanka1_N" value="<% = agcurNewTanka1 %>">
				<input type="hidden" name="hidTanka2_N" value="<% = agcurNewTanka2 %>">
				<input type="hidden" name="hidTanka3_N" value="<% = agcurNewTanka3 %>">
				<input type="hidden" name="hidTanka4_N" value="<% = agcurNewTanka4 %>">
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
				<%'更新
				select case agintPhase
				case "0","1"%>
						<input type="button" value="更新" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="ajSubmit(9);" id="button1" name="button1"></td>
					<td>
						<input type="button" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" onclick="ajSubmit(1);" id="button2" name="button2" ></td>
					<td>
						<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" onclick="reset();ajReset();" id="button12" name="button12"></td>
					</table>
				<%case "2","3","4"
				'新規登録%>
						<input type="button" value="登録" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="ajSubmit(8);"></td>
					<td>
						<input type="button" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" onclick="ajSubmit(3);" id="button2" name="button2" ></td>
					<td>
						<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="button12" name="button12" onclick="reset();ajReset();"></td></tr>
					</table>
				<%end select%>
			</td></tr>
		</table></form></td></tr>
		</table>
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





