<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名	: list.asp
'*  版数			: 001
'*  機能概要　　	: 売上更新処理表示
'*  備考　　　	:
'*  更新履歴		: 2003/03/06 Ver 001 版数を001とする  by 不老
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>

<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
var Win;

//検索方向、ﾌｪｰｽﾞのセット
function asChgKensakuhoukou(apintKey)
{
	document.frmList.hidKensakuHoukou.value=apintKey
	document.frmList.hidPhase.value=1
}

//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawOK()
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=1";
}

//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=0";
}

//曜日名表示
function afGetYoubi(ix)
{
	switch (ix){
		case 0:
			<% csGetDayname "document.frmList.selYY0", "document.frmList.selMM0", "document.frmList.selDD0", "Youbi0" %>;
			break;	
		case 1:
			<% csGetDayname "document.frmList.selYY1", "document.frmList.selMM1", "document.frmList.selDD1", "Youbi1" %>;
			break;
		case 2:
			<% csGetDayname "document.frmList.selYY2", "document.frmList.selMM2", "document.frmList.selDD2", "Youbi2" %>;
			break;	
		case 3:
			<% csGetDayname "document.frmList.selYY3", "document.frmList.selMM3", "document.frmList.selDD3", "Youbi3" %>;
			break;	
		case 4:
			<% csGetDayname "document.frmList.selYY4", "document.frmList.selMM4", "document.frmList.selDD4", "Youbi4" %>;
			break;	
		case 5:
			<% csGetDayname "document.frmList.selYY5", "document.frmList.selMM5", "document.frmList.selDD5", "Youbi5" %>;
			break;	
		case 6:
			<% csGetDayname "document.frmList.selYY6", "document.frmList.selMM6", "document.frmList.selDD6", "Youbi6" %>;
			break;	
		case 7:
			<% csGetDayname "document.frmList.selYY7", "document.frmList.selMM7", "document.frmList.selDD7", "Youbi7" %>;
			break;	
		case 8:
			<% csGetDayname "document.frmList.selYY8", "document.frmList.selMM8", "document.frmList.selDD8", "Youbi8" %>;
			break;	
		case 9:
			<% csGetDayname "document.frmList.selYY9", "document.frmList.selMM9", "document.frmList.selDD9", "Youbi9" %>;
			break;	
		case 10:
			<% csGetDayname "document.frmList.selYY10", "document.frmList.selMM10", "document.frmList.selDD10", "Youbi10" %>;
			break;	
		case 11:
			<% csGetDayname "document.frmList.selYY11", "document.frmList.selMM11", "document.frmList.selDD11", "Youbi11" %>;
			break;
		case 12:
			<% csGetDayname "document.frmList.selYY12", "document.frmList.selMM12", "document.frmList.selDD12", "Youbi12" %>;
			break;	
		case 13:
			<% csGetDayname "document.frmList.selYY13", "document.frmList.selMM13", "document.frmList.selDD13", "Youbi13" %>;
			break;	
		case 14:
			<% csGetDayname "document.frmList.selYY14", "document.frmList.selMM14", "document.frmList.selDD14", "Youbi14" %>;
			break;	
		case 15:
			<% csGetDayname "document.frmList.selYY15", "document.frmList.selMM15", "document.frmList.selDD15", "Youbi15" %>;
			break;	
		case 16:
			<% csGetDayname "document.frmList.selYY16", "document.frmList.selMM16", "document.frmList.selDD16", "Youbi16" %>;
			break;	
		case 17:
			<% csGetDayname "document.frmList.selYY17", "document.frmList.selMM17", "document.frmList.selDD17", "Youbi17" %>;
			break;	
		case 18:
			<% csGetDayname "document.frmList.selYY18", "document.frmList.selMM18", "document.frmList.selDD18", "Youbi18" %>;
			break;	
		case 19:
			<% csGetDayname "document.frmList.selYY19", "document.frmList.selMM19", "document.frmList.selDD19", "Youbi19" %>;
			break;	
		case 20:
			<% csGetDayname "document.frmList.selYY20", "document.frmList.selMM20", "document.frmList.selDD20", "Youbi20" %>;
			break;	
		case 21:
			<% csGetDayname "document.frmList.selYY21", "document.frmList.selMM21", "document.frmList.selDD21", "Youbi21" %>;
			break;
		case 22:
			<% csGetDayname "document.frmList.selYY22", "document.frmList.selMM22", "document.frmList.selDD22", "Youbi22" %>;
			break;	
		case 23:
			<% csGetDayname "document.frmList.selYY23", "document.frmList.selMM23", "document.frmList.selDD23", "Youbi23" %>;
			break;	
		case 24:
			<% csGetDayname "document.frmList.selYY24", "document.frmList.selMM24", "document.frmList.selDD24", "Youbi24" %>;
	}
	return true;
}
	
//日付の妥当性チェック
function afChkYmd()
{
	var i
	
	for (i=0; i<document.frmList.hidKoushinCnt.value; i++){
		switch (i){
			case 0:
				if (document.frmList.selYY0.value != "0000" || document.frmList.selMM0.value != "00" || document.frmList.selDD0.value != "00"){
					<% csChkDate "document.frmList.selYY0","document.frmList.selMM0","document.frmList.selDD0" %>}
				break;	
			case 1:
				if (document.frmList.selYY1.value != "0000" || document.frmList.selMM1.value != "00" || document.frmList.selDD1.value != "00") {
					<% csChkDate "document.frmList.selYY1","document.frmList.selMM1","document.frmList.selDD1" %>};
				break;	
			case 2:
				if (document.frmList.selYY2.value != "0000" || document.frmList.selMM2.value != "00" || document.frmList.selDD2.value != "00") {
					<% csChkDate "document.frmList.selYY2","document.frmList.selMM2","document.frmList.selDD2" %>};
				break;	
			case 3:
				if (document.frmList.selYY3.value != "0000" || document.frmList.selMM3.value != "00" || document.frmList.selDD3.value != "00") {
					<% csChkDate "document.frmList.selYY3","document.frmList.selMM3","document.frmList.selDD3" %>};
				break;	
			case 4:
				if (document.frmList.selYY4.value != "0000" || document.frmList.selMM4.value != "00" || document.frmList.selDD4.value != "00") {
					<% csChkDate "document.frmList.selYY4","document.frmList.selMM4","document.frmList.selDD4" %>};
				break;	
			case 5:
				if (document.frmList.selYY5.value != "0000" || document.frmList.selMM5.value != "00" || document.frmList.selDD5.value != "00") {
					<% csChkDate "document.frmList.selYY5","document.frmList.selMM5","document.frmList.selDD5" %>};
				break;	
			case 6:
				if (document.frmList.selYY6.value != "0000" || document.frmList.selMM6.value != "00" || document.frmList.selDD6.value != "00") {
					<% csChkDate "document.frmList.selYY6","document.frmList.selMM6","document.frmList.selDD6" %>};
				break;	
			case 7:
				if (document.frmList.selYY7.value != "0000" || document.frmList.selMM7.value != "00" || document.frmList.selDD7.value != "00") {
					<% csChkDate "document.frmList.selYY7","document.frmList.selMM7","document.frmList.selDD7" %>};
				break;	
			case 8:
				if (document.frmList.selYY8.value != "0000" || document.frmList.selMM8.value != "00" || document.frmList.selDD8.value != "00") {
					<% csChkDate "document.frmList.selYY8","document.frmList.selMM8","document.frmList.selDD8" %>};
				break;	
			case 9:
				if (document.frmList.selYY9.value != "0000" || document.frmList.selMM9.value != "00" || document.frmList.selDD9.value != "00") {
					<% csChkDate "document.frmList.selYY9","document.frmList.selMM9","document.frmList.selDD9" %>};
				break;	
			case 10:
				if (document.frmList.selYY10.value != "0000" || document.frmList.selMM10.value != "00" || document.frmList.selDD10.value != "00"){
					<% csChkDate "document.frmList.selYY10","document.frmList.selMM10","document.frmList.selDD10" %>}
				break;	
			case 11:
				if (document.frmList.selYY11.value != "0000" || document.frmList.selMM11.value != "00" || document.frmList.selDD11.value != "00") {
					<% csChkDate "document.frmList.selYY11","document.frmList.selMM11","document.frmList.selDD11" %>};
				break;	
			case 12:
				if (document.frmList.selYY12.value != "0000" || document.frmList.selMM12.value != "00" || document.frmList.selDD12.value != "00") {
					<% csChkDate "document.frmList.selYY12","document.frmList.selMM12","document.frmList.selDD12" %>};
				break;	
			case 13:
				if (document.frmList.selYY13.value != "0000" || document.frmList.selMM13.value != "00" || document.frmList.selDD13.value != "00") {
					<% csChkDate "document.frmList.selYY13","document.frmList.selMM13","document.frmList.selDD13" %>};
				break;	
			case 14:
				if (document.frmList.selYY14.value != "0000" || document.frmList.selMM14.value != "00" || document.frmList.selDD14.value != "00") {
					<% csChkDate "document.frmList.selYY14","document.frmList.selMM14","document.frmList.selDD14" %>};
				break;	
			case 15:
				if (document.frmList.selYY15.value != "0000" || document.frmList.selMM15.value != "00" || document.frmList.selDD15.value != "00") {
					<% csChkDate "document.frmList.selYY15","document.frmList.selMM15","document.frmList.selDD15" %>};
				break;	
			case 16:
				if (document.frmList.selYY16.value != "0000" || document.frmList.selMM16.value != "00" || document.frmList.selDD16.value != "00") {
					<% csChkDate "document.frmList.selYY16","document.frmList.selMM16","document.frmList.selDD16" %>};
				break;	
			case 17:
				if (document.frmList.selYY17.value != "0000" || document.frmList.selMM17.value != "00" || document.frmList.selDD17.value != "00") {
					<% csChkDate "document.frmList.selYY17","document.frmList.selMM17","document.frmList.selDD17" %>};
				break;	
			case 18:
				if (document.frmList.selYY18.value != "0000" || document.frmList.selMM18.value != "00" || document.frmList.selDD18.value != "00") {
					<% csChkDate "document.frmList.selYY18","document.frmList.selMM18","document.frmList.selDD18" %>};
				break;	
			case 19:
				if (document.frmList.selYY19.value != "0000" || document.frmList.selMM19.value != "00" || document.frmList.selDD19.value != "00") {
					<% csChkDate "document.frmList.selYY19","document.frmList.selMM19","document.frmList.selDD19" %>};
				break;	
			case 20:
				if (document.frmList.selYY20.value != "0000" || document.frmList.selMM20.value != "00" || document.frmList.selDD20.value != "00"){
					<% csChkDate "document.frmList.selYY20","document.frmList.selMM20","document.frmList.selDD20" %>}
				break;	
			case 21:
				if (document.frmList.selYY21.value != "0000" || document.frmList.selMM21.value != "00" || document.frmList.selDD21.value != "00") {
					<% csChkDate "document.frmList.selYY21","document.frmList.selMM21","document.frmList.selDD21" %>};
				break;	
			case 22:
				if (document.frmList.selYY22.value != "0000" || document.frmList.selMM22.value != "00" || document.frmList.selDD22.value != "00") {
					<% csChkDate "document.frmList.selYY22","document.frmList.selMM22","document.frmList.selDD22" %>};
				break;	
			case 23:
				if (document.frmList.selYY23.value != "0000" || document.frmList.selMM23.value != "00" || document.frmList.selDD23.value != "00") {
					<% csChkDate "document.frmList.selYY23","document.frmList.selMM23","document.frmList.selDD23" %>};
				break;	
			case 24:
				if (document.frmList.selYY24.value != "0000" || document.frmList.selMM24.value != "00" || document.frmList.selDD24.value != "00") {
					<% csChkDate "document.frmList.selYY24","document.frmList.selMM24","document.frmList.selDD24" %>};
				break;	
		}
	}
	return true;
}


//-->
</script>

<%
'変数宣言
Dim agintRcdNum			'ﾚｺｰﾄﾞNo
dim agintKoushinCnt		'画面ﾚｺｰﾄﾞ件数
Dim agstrTblData()		'検索結果
Dim agintTblCnt			'検索結果数
Dim agblnResultFlg		'結果ﾌﾗｸﾞ
Dim agintError			'ｴﾗｰｺｰﾄﾞ
Dim agintKensakuHoukou	'検索方向
Dim agstrUserId			'ﾕｰｻﾞID
Dim agintPhase			'ﾌｪｰｽﾞ
Dim agintUpdt			'更新ﾌﾗｸﾞ
dim agstrKigyo			'企業CD
dim agstrTenpo			'店舗CD	
dim agstrYearF			'開始年
dim agstrMonthF			'開始月
dim agstrDayF			'開始日
dim agstrYearT			'終了年
dim agstrMonthT			'終了月
dim agstrDayT			'終了日
dim agstrYmdF			'開始年月日
dim agstrYmdT			'終了年月日
dim agblnErr			'エラー有無

'定数宣言
Dim HYOUJI_KENSU
	
	'メイン
	call asMain

Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	agintPhase  = cint(Request("hidPhase"))	'ﾌｪｰｽﾞ
	if Request("hidKoushinCnt")="" then	'画面ﾚｺｰﾄﾞ件数
		agintKoushinCnt = 0	
	else
		agintKoushinCnt = cint(Request("hidKoushinCnt"))
	end if	
	agintRcdNum = Request("hidRcdNumber")	'ﾚｺｰﾄﾞ番号
	HYOUJI_KENSU = request("selKensu")		'表示件数
	if Request("hidKensakuHoukou")="" then
		agintKensakuHoukou = 0	
	else
		agintKensakuHoukou = Request("hidKensakuHoukou")
	end if
	agstrUserId = Session("LogonID")		'ﾕｰｻﾞID
	agintUpdt = Request("hidUpdt")			'更新ﾌﾗｸﾞ
	agstrKigyo = Request("selKigyo")		'企業CD
	agstrtenpo = Request("selTenpo")		'店舗CD
	agstrYearF = Request("selYearF")		'開始年
	agstrMonthF = Request("selMonthF")		'開始月
	agstrDayF = Request("selDayF")			'開始日
	agstrYearT = Request("selYearT")		'終了年
	agstrMonthT = Request("selMonthT")		'終了月
	agstrDayT = Request("selDayT")			'終了日
	agstrYmdF = right("0000" & agstrYearF,4) & "/" & right("00" & agstrMonthF,2) & "/" & right("00" & agstrDayF,2)	'開始年月日
	agstrYmdT = right("0000" & agstrYearT,4) & "/" & right("00" & agstrMonthT,2) & "/" & right("00" & agstrDayT,2)	'終了年月日
	agblnErr = false
	
	Select case agintPhase
		case 0	'初回
			call Del_WK				'作業データ削除
			
		case 1	'次･前データ移動時
			call Edit_WK			'入力作業データ編集
			
		case 2	'データ更新
			call Edit_WK			'入力作業データ編集
			select case afKoushin
				case 0	'更新正常終了
					call Del_WK				'作業データ削除
					agintPhase=0			'ﾌｪｰｽﾞの初期化
					agintRcdNum=0			'ﾚｺｰﾄﾞ番号初期化
					agintKensakuHoukou=0	'検索方向初期化
					agintUpdt=0				'更新ﾌﾗｸﾞ初期化
				case 1	'売上日重複
					agblnErr = true
					agintKensakuHoukou=0	'検索方向初期化
					agintRcdNum=0			'ﾚｺｰﾄﾞ番号初期化
				case 2	'エラー
					agintError="99"
					call asErrorHTML
					exit sub
			end select
		case 3	'終了
			call Del_WK				'作業データ削除
			exit sub	
	end select

	on error resume next
	
	xStr = "SELECT A_日別売上F.企業CD, 企業略称, A_日別売上F.店舗CD, 店舗名称, 売上日, 純売上, ISNULL(AK_履歴F.新売上日,'')"
	xStr = xStr & " FROM A_日別売上F"
	xStr = xStr & " LEFT JOIN M_企業 ON M_企業.企業CD = A_日別売上F.企業CD"
	xStr = xStr & " LEFT JOIN M_店舗 ON M_店舗.企業CD = A_日別売上F.企業CD AND M_店舗.店舗CD = A_日別売上F.店舗CD"
	xStr = xStr & " LEFT JOIN (SELECT * FROM AK_履歴F WHERE AK_履歴F.ﾕｰｻﾞｰID = '" & agstrUserId & "'AND AK_履歴F.更新日付 = '*" & left(session.SessionID,18) & "') AS AK_履歴F ON AK_履歴F.企業CD = A_日別売上F.企業CD AND AK_履歴F.店舗CD = A_日別売上F.店舗CD AND AK_履歴F.旧売上日 = A_日別売上F.売上日"
	xStr = xStr & " WHERE A_日別売上F.企業CD = " & agstrKigyo
	xStr = xStr & " AND   A_日別売上F.店舗CD = " & agstrTenpo
	xStr = xStr & " AND   A_日別売上F.売上日 BETWEEN '" & agstrYmdF & "' AND '" & agstrYmdT & "'"
    agblnResultFlg=cfMkSearchTbl(xStr,agintKensakuHoukou,HYOUJI_KENSU,agintRcdNum,agintTblCnt,agstrTblData,true)

	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL 'データ無し処理
		agintError = SQL_DATA_NONE
		call asErrorHTML
		exit sub
	case SQL_NG
		agintError = SQL_NG			'エラー処理
		call asErrorHTML
		exit sub
	case else						'HTML文作成
		call asEditHTML
	end select
		
end sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/02/25 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim apstrBackHtml	'HTML作成用
Dim apstrNextHtml	'HTML作成用

'HTML作成
	'ページ判定処理
	select case agblnResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
		apstrBackHtml=""
		apstrNextHtml=""
	case BUTTON_BACK
	'最後のページのときの処理
		apstrBackHtml=" <input type='button' value='前のデータ' id='button1' name='btnBack' onclick='if (afChkYmd()){asChgKensakuhoukou(2);frmList.submit();}'>"
		apstrNextHtml=""
	case BUTTON_BOTH
	'途中のページのときの処理
		apstrBackHtml=" <input type='button' value='前のデータ' id='button1' name='btnBack' onclick='if (afChkYmd()){asChgKensakuhoukou(2);frmList.submit();}'>"
		apstrNextHtml=" <input type='button' value='次のデータ' id='button2' name='btnNext' onclick='if (afChkYmd()){asChgKensakuhoukou(1);frmList.submit();}'>"
	case BUTTON_NEXT
		apstrBackHtml=""
		apstrNextHtml=" <input type='button' value='次のデータ' id='button2' name='btnNext' onclick='if (afChkYmd()){asChgKensakuhoukou(1);frmList.submit();}'>"
	end select
	
		%>
<body onload="CommandRedrawOK();">
	<table WIDTH="500px" height="30px" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td WIDTH="100px" align="center" height="25px" valign="center">
			<%=apstrBackHtml%></td>
		<td>
			<table WIDTH="300px" ALIGN="center" height="25px" BORDER="1" CELLSPACING="0" CELLPADDING="0">
			<tr><td NOWRAP bgcolor="<% = PURCHASE_TABLE_TITLE %>" ALIGN="center">
				<font color="white">件数：</font>
				<font color="white"><strong><% = agintTblCnt %></strong></font>
				<font color="white">
				件（<% = clng(agintRcdNum)/HYOUJI_KENSU+1%> / <% = (clng(agintTblCnt)+HYOUJI_KENSU-1)\HYOUJI_KENSU %>ページ）
				</font></td></tr>
		</table></td>
		<td WIDTH="100px" align="center" height="25px" valign="center">
			<%=apstrNextHtml%></td>
	</tr>
	</table>
	<%
	'検索結果データ表示
	call asKekkaTbl
	%>
</body>
</html>

<%
end sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: asKekkaTbl 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/02/25 Ver 001 版数を001とする  by 不老
'************************************************************************
dim apintIndx 
dim apstrColor
dim apstrDisabled
dim xIdx
dim xNewYY
dim xNewMM
dim xNewDD
dim xNewDEL
 
	%>
	<center>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="910px" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = PURCHASE_TABLE_BORDERCOLOR %>" bordercolordark="<% = PURCHASE_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td width="60px" align="center" bgcolor="<% = PURCHASE_TABLE_TITLE %>"><font color="white">CD</font></td>
		<td width="200px" align="center" bgcolor="<% = PURCHASE_TABLE_TITLE %>"><font color="white">企業名称</font></td>
		<td width="30px" align="center" bgcolor="<% = PURCHASE_TABLE_TITLE %>"><font color="white">CD</font></td>
		<td width="200px" align="center" bgcolor="<% = PURCHASE_TABLE_TITLE %>"><font color="white">店舗名称</font></td>
		<td width="90px" align="center" bgcolor="<% = PURCHASE_TABLE_TITLE %>"><font color="white">売上日</font></td>
		<td width="70px" align="center" bgcolor="<% = PURCHASE_TABLE_TITLE %>"><font color="white">金額</font></td>
		<td width="230px" align="center" bgcolor="<% = PURCHASE_TABLE_TITLE %>"><font color="white">新売上日</font></td>
		<td width="30px" align="center" bgcolor="<% = PURCHASE_TABLE_TITLE %>"><font color="white">削除</font></td>
	</tr>
	<form action="list.asp" method="post" name="frmList" target="fraList" onsubmit="return false">
	<%
	apintIndx = 0
	Do until apintIndx > ubound(agstrTblData,2)
	%>
		<tr bgcolor="<% = PURCHASE_TABLE_FIELD %>">

			<td align="right"><% = cfsetspace(agstrTblData(0,apintIndx)) %></td>
			<td align="left"><% = cfsetspace(agstrTblData(1,apintIndx)) %></td>
			<td align="right"><% = cfsetspace(agstrTblData(2,apintIndx)) %></td>
			<td align="left"><% = cfsetspace(agstrTblData(3,apintIndx)) %></td>
			<td align="center"><% = cfsetspace(agstrTblData(4,apintIndx)) %></td>
			<td align="right"><% = FormatNumber(agstrTblData(5,apintIndx),0,-1,0,-1) %></td>
			
			<%
			if agstrTblData(6,apintIndx) = "" then
				xNewYY = "0000"
				xNewMM = "00"
				xNewDD = "00"
				xNewDEL = "0"
			else
				xNewYY = left(agstrTblData(6,apintIndx),4)
				xNewMM = mid(agstrTblData(6,apintIndx),6,2)
				xNewDD = right(agstrTblData(6,apintIndx),2)
				if agstrTblData(6,apintIndx) = "9999/99/99" then
					xNewDEL = "1"
				else
					xNewDEL = "0"
				end if	
			end if
			%>

			<td align="left" >
			<font id="sp">　</font>
			<select size="1" id="selKensu" name="selYY<%=apintIndx%>" style="HEIGHT: 22px; WIDTH: 50x" onchange="frmList.hidUpdt.value=1;afGetYoubi(<%=apintIndx%>);">
				<% if xNewYY = "0000" then %>
					<option value="0000" selected></option>
				<% else	%>
					<option value="0000"></option>
				<% end if%>
				<% for xIdx = DatePart("yyyy",now) - 1 to DatePart("yyyy",now) %>
					<% if cint(xNewYY) = xIdx then %>
						<option value="<% = xIdx %>" selected><%=xIdx%></option>
					<% else	%>
						<option value="<% = xIdx %>"><%=xIdx%></option>
					<% end if%>
				<% next %>	
			</select><font color="black">年</font>
			<select size="1" id="selKensu" name="selMM<%=apintIndx%>" style="HEIGHT: 22px; WIDTH: 50x" onchange="frmList.hidUpdt.value=1;afGetYoubi(<%=apintIndx%>);">
				<% if xNewMM = "00" then %>
					<option value="00" selected></option>
				<% else	%>
					<option value="00"></option>
				<% end if%>
				<% for xIdx = 1 to 12 %>
					<% if cint(xNewMM) = xIdx then %>
						<option value="<% = right("00" & xIdx,2) %>" selected><%=xIdx%></option>
					<% else	%>
						<option value="<% = right("00" & xIdx,2) %>"><%=xIdx%></option>
					<% end if%>
				<% next %>	
			</select><font color="black">月</font>
			<select size="1" id="selKensu" name="selDD<%=apintIndx%>" style="HEIGHT: 22px; WIDTH: 50x" onchange="frmList.hidUpdt.value=1;afGetYoubi(<%=apintIndx%>);">
				<% if xNewDD = "00" then %>
					<option value="00" selected></option>
				<% else	%>
					<option value="00"></option>
				<% end if%>
				<% for xIdx = 1 to 31 %>
					<% if cint(xNewDD) = xIdx then %>
						<option value="<% = right("00" & xIdx,2) %>" selected><%=xIdx%></option>
					<% else	%>
						<option value="<% = right("00" & xIdx,2) %>"><%=xIdx%></option>
					<% end if%>
				<% next %>	
			</select><font color="black">日</font>
			<font id="Youbi<%=apintIndx%>"></font></td>
			<% if xNewDEL = "1" then %>
				<td align="center" ><input type="checkbox" value="1" name="chkDel<%=apintIndx%>" style="height:15px" checked onclick="frmList.hidUpdt.value=1"></td>
			<% else %>
				<td align="center" ><input type="checkbox" value="1" name="chkDel<%=apintIndx%>" style="height:15px" onclick="frmList.hidUpdt.value=1"></td>
			<% end if%>
		</tr>
		<%	
		 apintIndx = apintIndx + 1
	Loop
	%>
	<input type="hidden" name="hidPhase" value="<%= agintPhase %>">
	<input type="hidden" name="hidKoushinCnt" value="<%= apintIndx %>">
	<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
	<input type="hidden" name="selKensu" value="<%=request("selKensu")%>">
	<input type="hidden" name="hidKensakuHoukou" value="<%= agintKensakuHoukou%>">
	<input type="hidden" name="hidUpdt" value="<%= agintUpdt %>">
	<input type="hidden" name="selKigyo" value="<%= agstrKigyo %>">
	<input type="hidden" name="selTenpo" value="<%= agstrTenpo %>">
	<input type="hidden" name="selYearF" value="<%= agstrYearF %>">
	<input type="hidden" name="selMonthF" value="<%= agstrMonthF %>">
	<input type="hidden" name="selDayF" value="<%= agstrDayF %>">
	<input type="hidden" name="selYearT" value="<%= agstrYearT %>">
	<input type="hidden" name="selMonthT" value="<%= agstrMonthT %>">
	<input type="hidden" name="selDayT" value="<%= agstrDayT %>">
	<%
	for apintIndx=0 to ubound(agstrTblData,2)
	%>
		<INPUT type="hidden" name="hidKigyoCd<%=apintIndx%>" value=<% = agstrTblData(0,apintIndx) %>>
		<INPUT type="hidden" name="hidTenpoCd<%=apintIndx%>" value=<% = agstrTblData(2,apintIndx) %>>
		<INPUT type="hidden" name="hidUriYmd<%=apintIndx%>" value=<% = agstrTblData(4,apintIndx) %>>
		<INPUT type="hidden" name="hidUriage<%=apintIndx%>" value=<% = agstrTblData(5,apintIndx) %>>
	<%
	next
	%>
	</form>
	</table></center>
	<%
	if agblnErr = true then
	%>
		<table width=100%>
		<tr><td align=center valign=center>
			<strong><font color="red">売上日が重複しています</font></strong>
		</td></tr></table>
		</form>
	<%
	end if
	%>

<%
end sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/25 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrMsg  'エラーメッセージ
	
	select case agintError
	case SQL_DATA_NONE
		apstrMsg = "条件に該当するデータはありません"
	case SQL_NG,"99"
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	case SQL_DATA_DEL
		apstrMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
	case else
		apstrMsg = "処理中にエラーが発生しました(管理者に問い合わせてください)"
	end select

	'HTML作成
	%>
	<body onload="CommandRedrawNone();">
	<table width=100% height=100%>
	<tr><td align=center valign=center>
		<strong><font color="red"><%=apstrMsg%></font></strong>
	</td></tr></table>
	<form name="frmList">
	<input type="hidden" name="hidChkKensu" value="0">
	<input type="hidden" name="hidKensu" value="-1">
	<input type="hidden" name="hidUpdt" value="0">
	<input type="hidden" name="hidPhase" value="0">
	</form>
</body>
</html>
	
<%
End Sub
%>

<%
Sub Edit_WK()
'************************************************************************
'*  関数名　　: Sub Edit_WK() 
'*  版数　　　: 001
'*  機能概要　: 入力情報ﾃｰﾌﾞﾙ編集
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/26 Ver 001 版数を001とする  by 不老
'************************************************************************
dim xIdx
dim xFlg
dim xNew
dim xTbl()
dim xStr

	'データベース接続・トランザクション開始
	call cfConnectDatabase
	objConn.BeginTrans

	'表示行数分繰り返し
	for xIdx = 0 to agintKoushinCnt - 1 
	
		'入力値取得
		xFlg = false
		if Request("chkDel" & xIdx) = 1 then
			xFlg = true
			xNew = "9999/99/99"
		else
			if isdate(Request("selYY" & xIdx) & "/" & Request("selMM" & xIdx) & "/" & Request("selDD" & xIdx)) = true then
				xFlg = True
				xNew = Request("selYY" & xIdx) & "/" & Request("selMM" & xIdx) & "/" & Request("selDD" & xIdx)
			end if		
		end if
		redim preserve xTbl(4, xIdx) 
		xTbl(0, xIdx) = Request("hidKigyoCd" & xIdx)
		xTbl(1, xIdx) = Request("hidTenpoCd" & xIdx)
		xTbl(2, xIdx) = Request("hidUriYmd" & xIdx)
		if xFlg = true then
			xTbl(3, xIdx) = xNew
		else
			xTbl(3, xIdx) = ""	
		end if
		xTbl(4, xIdx) = Request("hidUriage" & xIdx)

		'既存(UPDATE)・新規(INSERT)判定
		xStr = "SELECT COUNT(*) as 件数 FROM AK_履歴F"
		xStr = xStr & " WHERE 企業CD = " & clng(xTbl(0, xIdx)) & " AND 店舗CD = " & cint(xTbl(1, xIdx)) & " AND 旧売上日 = '" & xTbl(2, xIdx) & "'"
		objRS.Open xStr,objConn
		if objRs.EOF = true then
			call asErrorHTML()
		else
			if objRS("件数") = 0 then
				xStr = "INSERT INTO AK_履歴F VALUES( "
				xStr = xStr & clng(xTbl(0, xIdx)) & ", " & cint(xTbl(1, xIdx)) & ", '" & xTbl(2, xIdx) & "'"
				xStr = xStr & ", '" & xTbl(3, xIdx) & "', " & ccur(xTbl(4, xIdx)) & ",'" & agstrUserId & "', '*" & left(session.SessionID,18) & "')"
				objConn.execute(xStr)
			else
				xStr = "UPDATE AK_履歴F SET 新売上日 = '" & xTbl(3, xIdx) & "', ﾕｰｻﾞｰID = '" & agstrUserId & "', 更新日付 = '*" & left(session.SessionID,18) & "'"
				xStr = xStr & " WHERE 企業CD = " & clng(xTbl(0, xIdx)) & " AND 店舗CD = " & cint(xTbl(1, xIdx)) & " AND 旧売上日 = '" & xTbl(2, xIdx) & "'"
				objConn.execute(xStr)
			end if
		end if
		objRS.close
	next
	
	'データベース接続解除・トランザクション終了
	if err=0 then
		objConn.CommitTrans		'コミット
	else
		objConn.RollbackTrans	'ロールバック
	end if
	call cfCloseDatabase

End Sub
%>

<%
function afKoushin()
'************************************************************************
'*  関数名　　: Sub afKoushin() 
'*  版数　　　: 001
'*  機能概要　: データ更新
'*  引数　　　: 無し
'*  戻り値　　: 0:正常 1:売上日重複 2:エラー 
'*  備考　　　:
'*  更新履歴　: 2002/02/26 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim xCmd

	on error resume next
	
	afKoushin=2

	'データベース接続
	call cfConnectDatabase

    'オブジェクト生成
    Set xCmd = Server.CreateObject ("ADODB.Command")

    'ワーク作成
    With xCmd
        'ｺﾈｸﾄ
        Set .ActiveConnection = objConn
        'TimeOut時間の設定
        .CommandTimeout = SQL_TIMEOUT
        'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
        .CommandType = 4
        'ｽﾄｱﾄﾞ名設定
        .CommandText = "PZ_売上更新処理"
        'ﾊﾟﾗﾒｰﾀ設定
        .Parameters.Append .CreateParameter("Return_Value",3,4)										'結果戻り値
        .Parameters.Append .CreateParameter("UserID",200,1,8,agstrUserId)							'ﾕｰｻﾞｰID
        .Parameters.Append .CreateParameter("UserID",200,1,19,"*" & left(session.SessionID,18))		'更新日付

        Err.number = 0

        '実行
        .Execute

        If Err.number <> 0 or .Parameters("Return_Value").value <> 0 Then 
			If .Parameters("Return_Value").value = 1 Then
				afKoushin=1
			else 
				afKoushin=2
			end if
		else
			afKoushin=0	
        End If

    End With

    'ｵﾌﾞｼﾞｪｸﾄ解放
    Set xCmd = Nothing

	'データベース接続解除
	call cfCloseDatabase

End function
%>

<%
Sub Del_WK()
'************************************************************************
'*  関数名　　: Sub Del_WK() 
'*  版数　　　: 001
'*  機能概要　: 作業データ削除
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/26 Ver 001 版数を001とする  by 不老
'************************************************************************
dim xStr

	'データベース接続・トランザクション開始
	call cfConnectDatabase
	objConn.BeginTrans

	xStr = "DELETE FROM AK_履歴F"
	xStr = xStr & " WHERE ﾕｰｻﾞｰID = '" & agstrUserId & "'AND 更新日付 = '*" & left(session.SessionID,18) & "'"
	objConn.execute(xStr)

	'データベース接続解除・トランザクション終了
	if err=0 then
		objConn.CommitTrans		'コミット
	else
		objConn.RollbackTrans	'ロールバック
	end if
	call cfCloseDatabase

End Sub
%>

<%
Sub asOkHTML()
'************************************************************************
'*  関数名　　: Sub asOkHTML() 
'*  版数　　　: 001
'*  機能概要　: 正常HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/02/28 Ver 001 版数を001とする  by 不老
'************************************************************************
	'HTML作成
	%>
	<body onload="CommandRedrawNone();">
	<table width=100% height=100%>
	<tr><td align=center valign=center>
		<strong><font color="red">更新しました</font></strong>
	</td></tr></table>
	<form name="frmList">
	<input type="hidden" name="hidChkKensu" value="0">
	<input type="hidden" name="hidKensu" value="-1">
	<input type="hidden" name="hidUpdt" value="0">
	<input type="hidden" name="hidPhase" value="0">
	</form>
</body>
</html>
	
<%
End Sub
%>
