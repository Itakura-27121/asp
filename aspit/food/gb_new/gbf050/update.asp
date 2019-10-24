
<%@ Language=VBScript %>
<% Option Explicit 
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/cKintai.asp" -->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="tankatime.asp" -->
<!--#INCLUDE FILE="ouenjinkenhi.asp" -->
<%
'************************************************************************
'*  ファイル名　  : update.asp
'*  版数　　　　　: 001
'*  機能概要　　　: データ更新
'*  備考　　　　　:
'*  更新履歴　　　: 2001/08/09 Ver 001 版数を001とする  by 山村
'*  　　　　　　　: 2006/02/07 Ver 002 単価0の場合、UP計算をしない by toho大森
'*  　　　　　　　: 2007/02/13 Rev 7.2.13 日給,単価1～4UP対応 by 山村
'*  　　　　　　　: 2010/11/22 Rev 10.11.22 B_勤怠修正FへのInsert処理追加 by 土井
'*　　　　　　    : 2011/02/18 Rev 11.2.18 新規レコードの場合、祝祭日情報が取得できていなかったバグ修正 by 土井
'*　　　　　　    : 2011/05/17 Rev 11.5.17 ﾌﾟﾛｼｰｼﾞｬ[PB_勤怠ｻﾌﾞ更新]の追加 by 神田
'*　　　　　　    : 2011/09/05 Rev 11.9.5 勤怠応援先人件費対応 by 橋本
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = WORK_STYLESHEET %>">
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
</head>

<%

'□□□□□□□□□□□　引継情報　□□□□□□□□□□□
	Dim aglngInTenpoCd		'入力店舗CD
	Dim aglngSyainCd		'社員CD
	Dim agintSyainKbn		'社員区分
	Dim aglngTenpoCd		'店舗CD
	Dim aglngBusyoCd		'部署CD
	Dim agstrDate			'日付
	Dim agintKinmKbn		'勤務区分
	Dim aghidKinmKbn		'勤務区分(元データ)
	Dim agstrSyukkin		'出勤時間
	Dim aghidSyukkin		'出勤時間(元データ)
	Dim agstrTaisya			'退社時間
	Dim aghidTaisya			'退社時間(元データ)
	Dim agstrRest1S			'休憩1開始時間
	Dim aghidRest1S			'休憩1開始時間(元データ)
	Dim agstrRest1E			'休憩1終了時間
	Dim aghidRest1E			'休憩1終了時間(元データ)
	Dim agstrRest2S			'休憩2開始時間
	Dim aghidRest2S			'休憩2開始時間(元データ)
	Dim agstrRest2E			'休憩2終了時間
	Dim aghidRest2E			'休憩2終了時間(元データ)
	Dim agstrRest3S			'休憩3開始時間
	Dim aghidRest3S			'休憩3開始時間(元データ)
	Dim agstrRest3E			'休憩3終了時間
	Dim aghidRest3E			'休憩3終了時間(元データ)
	Dim agcurTan1			'単価1時間
	Dim agcurTan2			'単価2時間
	Dim agcurTan3			'単価3時間
	Dim agcurTan4			'単価3時間
	Dim agcurWork			'実労働時間
	Dim agcurRest1			'休憩1時間
	Dim agcurRest2			'休憩2時間
	Dim agcurRest3			'休憩3時間

	Dim agstrShimeM			'締年月度
	Dim agstrShimeMPA		'締年月度PA
	Dim agstrGetudoSDay		'月度開始日
	Dim agstrGetudoSDayPA	'月度開始日PA
	Dim agstrGetudoEDay		'月度最終日
	Dim agstrGetudoEDayPA	'月度最終日PA
	
	'ins-sta Rev 5.3.9 by nishimura
	Dim agstrCnt1			'ｶｳﾝﾄ１
	Dim agstrCnt2			'ｶｳﾝﾄ２
	Dim agstrCnt3			'ｶｳﾝﾄ３
	Dim aghidCnt1			'ｶｳﾝﾄ１(元データ)
	Dim aghidCnt2			'ｶｳﾝﾄ２(元データ)
	Dim aghidCnt3			'ｶｳﾝﾄ３(元データ)
	Dim aghidTimeIdx1		'単価時間ｲﾝﾃﾞｯｸｽ1
	Dim aghidTimeIdx2		'単価時間ｲﾝﾃﾞｯｸｽ2
	Dim aghidTimeIdx3		'単価時間ｲﾝﾃﾞｯｸｽ3
	Dim aghidTimeIdx4		'単価時間ｲﾝﾃﾞｯｸｽ4
	Dim aghidTime1			'単価時間1
	Dim aghidTime2			'単価時間2
	Dim aghidTime3			'単価時間3
	Dim aghidTime4			'単価時間4
'	Dim aghidTimeKbn1		'単価時間区分1
'	Dim aghidTimeKbn2		'単価時間区分2
'	Dim aghidTimeKbn3		'単価時間区分3
'	Dim aghidTimeKbn4		'単価時間区分4
'	Dim aghidTimeUp1		'単価時間Up幅1
'	Dim aghidTimeUp2		'単価時間Up幅2
'	Dim aghidTimeUp3		'単価時間Up幅3
'	Dim aghidTimeUp4		'単価時間Up幅4
'	Dim aghidSinyaKbn1		'深夜区分1
'	Dim aghidSinyaKbn2		'深夜区分2
'	Dim aghidSinyaKbn3		'深夜区分3
'	Dim aghidSinyaKbn4		'深夜区分4
'	Dim aghidZanKbn			'残業時間区分
'	Dim aghidZanUp			'残業時間Up幅
'	Dim aghidBaseKbn		'基本単価区分
'	Dim aghidBaseUp			'基本単価Up幅
	
	Dim apGatudo			'入力日付の月度
	Dim apGatudoPA			'入力日付の月度(ﾊﾟｰﾄ/ｱﾙﾊﾞｲﾄ)
	Dim agHasuKbn			'金額端数処理
	Dim agDate_Sta			'日付切替時刻
	Dim agJinkenhiMarume	'人件費まるめ区分
	Dim apShimeDay(1)		'月度ﾌﾗｸﾞ(0:社員,1:PA/A)
	Dim apGatsudoFlg(1)		'勤怠締日(0:社員,1:PA/A)

Dim apReqUpdCtrl		'強制更新ﾌﾗｸﾞ
Dim apTankaSettei()		'単価時間設定

Dim agArrOuenTbl()				'B_応援Fデータ
Dim agblnOuenExistFlg			'B_応援Fデータ存在フラグ
Dim apOuenTankaSettei()			'応援他店舗単価設定情報
Dim apOuenSelfTankaSettei()		'応援自店舗単価設定情報
Dim apSelfTenpoJinkenhi			'勤怠自店舗人件費
Dim apOuenSelfTenpoJinkenhi		'応援自店舗人件費
Dim apOuenOtherTenpoJinkenHi	'応援他店舗人件費
Dim apShiftHaneiFlg				'シフトデータ反映済フラグ
Dim apJitudo					'実働時間(小数4桁)
Dim apOuenUpdTankaTime()		
Dim apOuenUpdTanka()
	
'人件費計算・締チェック用配列ｲﾝﾃﾞｯｸｽ
Const COL_KINF = 0
Const COL_SYAIN_KBN = 4
Const COL_KIHON = 6
Const COL_TANKA1 = 7
Const COL_TANKA2 = 8
Const COL_TANKA3 = 9
Const COL_TANKA4 = 10
Const COL_TIMES = 11
Const COL_TIME_STA = 12
Const COL_TIME_END = 13
Const COL_TIME_S_STA = 14
Const COL_SIME_CHK = 15
Const COL_OEN_KBN = 18
Const COL_TENP_CD = 5
Const COL_BUSYO_CD = 19
Const COL_TANKAUPKBN = 20
Const COL_KYUYOKBN = 21
Const COL_SYUKUKBN = 22
Const COL_NIKKYU = 23
Const COL_OEN_S = 0
Const COL_OEN_E = 1
	
'□□□□□□□□□□□　変数宣言　□□□□□□□□□□□
Dim agintCnt		'データ件数
Dim aglngKigyoCd	'企業CD
Dim agstrUserId		'ﾛｸﾞｲﾝID
	
	call Main
	
Sub Main()
Dim xTemp 
	'セッションチェック
	if not cfSessionChk then exit sub

	'データベース接続
	if not(cfConnectDatabase) then 
		call csOutputLogTxt(err.number, "cfConnectDatabase(update.asp):" & err.Description , "Error", "gbf050")
		call asDisplayMsg(99)	'接続エラー
		exit sub
	end if
	aglngKigyoCd = Request("selKigyoList")	
	agstrUserId = Session("LogonID")	'ﾛｸﾞｲﾝID
	
	aglngSyainCd = split(Request("hidSyainCd"),",")				'社員CD
	agintSyainKbn = split(Request("hidSyainKbn"),",")			'社員区分
	aglngTenpoCd = split(Request("hidTenpoCd"),",")				'店舗CD
	aglngBusyoCd = split(Request("hidBusyoCd"),",")				'部署CD
	agstrDate = split(Request("hidWorkDate"),",")				'日付
	agintKinmKbn = split(Request("txtKinmKbn"),",")				'勤務区分
	aghidKinmKbn = split(Request("hidKinmKbn"),",")				'勤務区分(元データ)
	agstrSyukkin = split(cfSetSpace(Request("txtSyukkin")),",")	'出勤時間
	aghidSyukkin = split(cfSetSpace(Request("hidSyukkin")),",")	'出勤時間(元データ)
	agstrTaisya = split(cfSetSpace(Request("txtTaikin")),",")	'退社時間
	aghidTaisya = split(cfSetSpace(Request("hidTaikin")),",")	'退社時間(元データ)
	agstrRest1S = split(cfSetSpace(Request("txtRest1S")),",")	'休憩1開始時間
	aghidRest1S = split(cfSetSpace(Request("hidRest1S")),",")	'休憩1開始時間(元データ)
	agstrRest1E = split(cfSetSpace(Request("txtRest1E")),",")	'休憩1終了時間
	aghidRest1E = split(cfSetSpace(Request("hidRest1E")),",")	'休憩1終了時間(元データ)
	agstrRest2S = split(cfSetSpace(Request("txtRest2S")),",")	'休憩2開始時間
	aghidRest2S = split(cfSetSpace(Request("hidRest2S")),",")	'休憩2開始時間(元データ)
	agstrRest2E = split(cfSetSpace(Request("txtRest2E")),",")	'休憩2終了時間
	aghidRest2E = split(cfSetSpace(Request("hidRest2E")),",")	'休憩2終了時間(元データ)
	agstrRest3S = split(cfSetSpace(Request("txtRest3S")),",")	'休憩3開始時間
	aghidRest3S = split(cfSetSpace(Request("hidRest3S")),",")	'休憩3開始時間(元データ)
	agstrRest3E = split(cfSetSpace(Request("txtRest3E")),",")	'休憩3終了時間
	aghidRest3E = split(cfSetSpace(Request("hidRest3E")),",")	'休憩3終了時間(元データ)
	agcurWork = split(Request("hidWork"),",")					'実労働時間
	
	agcurTan1 = split(Request("hidTanFull1"),",")				'単価1時間
	agcurTan2 = split(Request("hidTanFull2"),",")				'単価2時間
	agcurTan3 = split(Request("hidTanFull3"),",")				'単価3時間
	agcurTan4 = split(Request("hidTanFull4"),",")				'単価4時間

	agStrCnt1 = split(cfSetSpace(Request("txtCnt1")),",")		'ｶｳﾝﾄ１
	agStrCnt2 = split(cfSetSpace(Request("txtCnt2")),",")		'ｶｳﾝﾄ２
	agStrCnt3 = split(cfSetSpace(Request("txtCnt3")),",")		'ｶｳﾝﾄ３
	aghidCnt1 = split(Request("hidCnt1"),",")					'ｶｳﾝﾄ１(元データ)
	aghidCnt2 = split(Request("hidCnt2"),",")					'ｶｳﾝﾄ２(元データ)
	aghidCnt3 = split(Request("hidCnt3"),",")					'ｶｳﾝﾄ３(元データ)
	aghidTimeIdx1 = split(Request("hidTimeIdx1"),",")			'単価時間ｲﾝﾃﾞｯｸｽ1
	aghidTimeIdx2 = split(Request("hidTimeIdx2"),",")			'単価時間ｲﾝﾃﾞｯｸｽ2
	aghidTimeIdx3 = split(Request("hidTimeIdx3"),",")			'単価時間ｲﾝﾃﾞｯｸｽ3
	aghidTimeIdx4 = split(Request("hidTimeIdx4"),",")			'単価時間ｲﾝﾃﾞｯｸｽ4
	xTemp=" "
	if Request("hidTime1")<>"" then
		aghidTime1 = split(Request("hidTime1"),",")				'単価時間1
	else
		aghidTime1 = split(xTemp,",")							'単価時間1
	end if
	if Request("hidTime2")<>"" then
		aghidTime2 = split(Request("hidTime2"),",")				'単価時間2
	else
		aghidTime2 = split(xTemp,",")							'単価時間2
	end if
	if Request("hidTime3")<>"" then
		aghidTime3 = split(Request("hidTime3"),",")				'単価時間3
	else
		aghidTime3 = split(xTemp,",")							'単価時間3
	end if
	if Request("hidTime4")<>"" then
		aghidTime4 = split(Request("hidTime4"),",")				'単価時間4
	else
		aghidTime4 = split(xTemp,",")							'単価時間4
	end if
'	aghidTimeKbn1 = split(Request("hidTimeKbn1"),",")			'単価時間区分1
'	aghidTimeKbn2 = split(Request("hidTimeKbn2"),",")			'単価時間区分2
'	aghidTimeKbn3 = split(Request("hidTimeKbn3"),",")			'単価時間区分3
'	aghidTimeKbn4 = split(Request("hidTimeKbn4"),",")			'単価時間区分4
'	aghidTimeUp1 = split(Request("hidTimeUp1"),",")				'単価時間Up幅1
'	aghidTimeUp2 = split(Request("hidTimeUp2"),",")				'単価時間Up幅2
'	aghidTimeUp3 = split(Request("hidTimeUp3"),",")				'単価時間Up幅3
'	aghidTimeUp4 = split(Request("hidTimeUp4"),",")				'単価時間Up幅4
'	aghidSinyaKbn1 = split(Request("hidSinyaKbn1"),",")			'深夜区分1
'	aghidSinyaKbn2 = split(Request("hidSinyaKbn2"),",")			'深夜区分2
'	aghidSinyaKbn3 = split(Request("hidSinyaKbn3"),",")			'深夜区分3
'	aghidSinyaKbn4 = split(Request("hidSinyaKbn4"),",")			'深夜区分4
'	aghidZanKbn = split(Request("hidZanKbn"),",")				'残業時間区分
'	aghidZanUp = split(Request("hidZanUp"),",")					'残業時間Up幅

'	aghidBaseKbn = split(Request("hidBaseKbn"),",")				'基本単価区分
'	aghidBaseUp = split(Request("hidBaseUp"),",")				'基本単価Up幅
	apReqUpdCtrl = split(Request("hidUpCtrl"),",")				'強制更新ﾌﾗｸﾞ
	
	apShiftHaneiFlg = Split(Request("hidShiftHaneiFlg"),",")	'シフト反映済フラグ
	
	agintCnt = ubound(aglngSyainCd)					'データ件数
	
	call afUpdateChk	'更新ﾁｪｯｸ
	
	'データベース接続解除
	call cfCloseDatabase
	
end sub
%>

<%
sub afUpdateChk
'************************************************************************
'*  関数名　　: afUpdateChk()
'*  版数　　　: 001
'*  機能概要　: 表示ﾃﾞｰﾀ取得(社員別)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/08/09 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx		'ﾙｰﾌﾟｶｳﾝﾀ
Dim xSql		'SQL
Dim xCnt		'ｲﾝﾃﾞｯｸｽ
Dim xTemp()		'検索結果一時格納配列

	'SELECT
	xSql = "SELECT"
	xSql = xSql & " Null AS 締年月度"
	xSql = xSql & ",締日"
	xSql = xSql & ",月度ﾌﾗｸﾞ"
	xSql = xSql & ",Null AS 締年月度PA"
	xSql = xSql & ",締日PA"
	xSql = xSql & ",月度ﾌﾗｸﾞPA"
	xSql = xSql & ",金額計算端数"
	xSql = xSql & ",日付切替時刻"
	xSql = xSql & ",人件費まるめ区分"
	'FROM
	xSql = xSql & " FROM M_勤怠基本 " 
	'WHERE
	xSql = xSql & " WHERE M_勤怠基本.企業CD = " & aglngKigyoCd
	
	select case cfMkArraySearchData(xSql,xCnt,xTemp,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afUpdateChk(update.asp):" & err.Description & "【SQL】:" & xSql, "Error", "gbf050")
		call asDisplayMsg(99)
		exit sub
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(2)
		exit sub	
	case SQL_SUCCESS
		apShimeDay(0) = cint(xTemp(1,0))		'勤怠締日(0:社員,1:PA/A)
		apShimeDay(1) = cint(xTemp(4,0))		'勤怠締日(0:社員,1:PA/A)	
		apGatsudoFlg(0) = cint(xTemp(2,0))		'月度ﾌﾗｸﾞ(0:社員,1:PA/A)
		apGatsudoFlg(1) = cint(xTemp(5,0))		'月度ﾌﾗｸﾞ(0:社員,1:PA/A)
		agHasuKbn = cint(xTemp(6,0))			'金額計算端数		
		agDate_Sta = xTemp(7,0)					'日付切替時刻
		agJinkenhiMarume  = cint(xTemp(8,0))	'人件費まるめ区分
	end select
	
	xCnt = 0

	objConn.BeginTrans		'ﾄﾗﾝｻﾞｸｼｮﾝ
	
	for xIdx=0 to agintCnt
		
		'ｶｳﾝﾄ1～3が""の場合に0セット
		if Trim(agstrCnt1(xIdx)) = "" then
			agstrCnt1(xIdx) = 0
		end if
		if Trim(agstrCnt2(xIdx)) = "" then
			agstrCnt2(xIdx) = 0
		end if
		if Trim(agstrCnt3(xIdx)) = "" then
			agstrCnt3(xIdx) = 0
		end if
		
		'ﾃﾞｰﾀ更新ﾁｪｯｸ	
		if Trim(agintKinmKbn(xIdx)) <> Trim(aghidKinmKbn(xIdx)) or _
		   Trim(agstrSyukkin(xIdx)) <> Trim(aghidSyukkin(xIdx)) or _
		   Trim(agstrTaisya(xIdx)) <> Trim(aghidTaisya(xIdx)) or _
		   Trim(agstrRest1S(xIdx)) <> Trim(aghidRest1S(xIdx)) or _
		   Trim(agstrRest1E(xIdx)) <> Trim(aghidRest1E(xIdx)) or _
		   Trim(agstrRest2S(xIdx)) <> Trim(aghidRest2S(xIdx)) or _
		   Trim(agstrRest2E(xIdx)) <> Trim(aghidRest2E(xIdx)) or _
		   Trim(agstrRest3S(xIdx)) <> Trim(aghidRest3S(xIdx)) or _
		   Trim(agstrRest3E(xIdx)) <> Trim(aghidRest3E(xIdx)) or _
		   Trim(agstrCnt1(xIdx)) <> Trim(aghidCnt1(xIdx)) or _
		   Trim(agstrCnt2(xIdx)) <> Trim(aghidCnt2(xIdx)) or _
		   Trim(agstrCnt3(xIdx)) <> Trim(aghidCnt3(xIdx)) or _
		   Trim(apReqUpdCtrl(xidx))="1" then
			
			if not(afUpdate(xIdx)) then 
				objConn.RollbackTrans
				exit sub	'ﾃﾞｰﾀ更新
			end if
			xCnt = xCnt +1
		ElseIf Trim(apShiftHaneiFlg(xIdx)) Then
			if not(afUpdate(xIdx)) then 
				objConn.RollbackTrans
				exit sub	'ﾃﾞｰﾀ更新
			end if
			xCnt = xCnt +1
		end if
	next
	
	objConn.CommitTrans		'ｺﾐｯﾄ
	
	if xCnt = 0 then
		call asDisplayMsg(7)	'更新データなし
	else
		call asDisplayMsg(1)	'正常終了
	end if
	
end sub

function afUpdate(apIdx)
'************************************************************************
'*  関数名　　: afUpdate()
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ更新
'*  引数　　　: apIdx:添え字
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/08/09 Ver 001 版数を001とする  by 山村
'*  　　　　　: 2006/02/07 Ver 002 単価0の場合、UP計算をしない by toho大森
'*  　　　　　: 2007/02/13 Ver 7.2.13 日給,特定単価UP対応 by yamamura
'*　　　　　　: 2010/10/06 Rev 10.10.6 L_ﾛｸﾞの追加　by 神田
'*　　　　　　: 2011/02/18 Rev 11.2.18 新規レコードの場合、祝祭日情報が取得できていなかったバグ修正 by 土井
'*　　　　　　: 2011/09/05 Rev 11.9.5 勤怠応援先人件費対応 by 橋本
'************************************************************************
Dim apintIdx			'ﾙｰﾌﾟｶｳﾝﾀ
Dim apTemp				'Temp
Dim apintRecCont		'更新件数
Dim apintTemp
Dim apstrTemp()
Dim apJinkenhi			'人件費
Dim apTanka(4)			'単価1～4
Dim apTankaTime(4)		'単価時間1～4
'Dim apTankaKbn(4)		'単価区分1～4
'Dim apTankaUp(4)		'単価UP幅1～4
'Dim apSinyaKbn(4)		'深夜区分1～4
Dim apZanTime(4)		'単価時間帯毎の残業時間
Dim apHayade			'早出時間
'Dim apJitudo			'実働時間(小数4桁)
Dim apZanTimes			'残業時間(小数4桁)
Dim apSinyaTimes		'深夜時間
Dim apSinyaZanTimes		'深夜残業時間
Dim apZanTanka			'残業時間単価
Dim apRestTimes(2)		'休憩時間1～3
Dim apTanka2(4)			'単価1～4,残業単価
Dim apTankaStaTime2(3)	'単価開始時間1～4

Dim xKihon				'基本単価
Dim xSumTanka			'単価1～単価4SUM
Dim xCol				'INDEX
Dim xCnt				'INDEX
Dim xSelRow				'単価時間設定選択行

'add sta Rev 10.10.6
Dim xRecCount				'SQL実行結果件数
'add end Rev 10.10.6

Const TAN_TANTIME1=0	'単価1開始時間
Const TAN_TANTIME2=1	'単価2開始時間
Const TAN_TANTIME3=2	'単価3開始時間
Const TAN_TANTIME4=3	'単価4開始時間
Const TAN_SINYA1=4		'深夜区分1
Const TAN_SINYA2=5		'深夜区分2
Const TAN_SINYA3=6		'深夜区分3
Const TAN_SINYA4=7		'深夜区分4
Const TAN_TANKAUP0=8	'基本単価1UP設定
Const TAN_TANKAUP1=9	'単価1UP設定
Const TAN_TANKAUP2=10	'単価2UP設定
Const TAN_TANKAUP3=11	'単価3UP設定
Const TAN_TANKAUP4=12	'単価4UP設定
Const TAN_ZANGYOAUP=13	'残業UP設定
Const TAN_UP0_KBN=14	'基本単価1UP設定区分
Const TAN_UP1_KBN=15	'単価1UP設定区分
Const TAN_UP2_KBN=16	'単価2UP設定区分
Const TAN_UP3_KBN=17	'単価3UP設定区分
Const TAN_UP4_KBN=18	'単価4UP設定区分
Const TAN_ZANUP_KBN=19	'残業UP設定区分
Const TAN_DAYFROM=20	'特殊日付FROM
Const TAN_DAYTO=21		'特殊日付TO
Const TAN_TOKUTANUP=22	'特定単価(単価1～4)UP区分
Const TAN_TEKIYO=23		'適用区分
Const TAN_TENPOCD=24	'店舗CD
Const TAN_DATE=25		'日付

Dim xArrKinmuTime(1)		'出退勤時間
Dim xArrOuenTime(7)			'応援開始終了時間、応援時間休憩開始終了時間
Dim xArrOuenTankaTime(3)	'応援単価時間1～4
Dim apOuenOtherWorkTime(4)	'単価時間1～4の実労働時間(応援他店舗)
Dim apOuenSelfWorkTime(4)	'単価時間1～4の実労働時間(応援自店舗)
Dim apOuenOtherZanTime(4)	'単価時間1～4の残業時間(応援他店舗)
Dim apOuenSelfZanTime(4)	'単価時間1～4の残業時間(応援自店舗)
Dim apOuenSelfShinyaTime	'深夜時間(応援自店舗)
Dim apOuenOtherShinyaTime	'深夜時間(応援他店舗)
Dim apOuenSelfShinyaZan		'深夜残業時間(応援自店舗)
Dim apOuenOtherShinyaZan	'深夜時間(応援他店舗)
Dim xOuenSelfTenpoJinkenhi	'応援自店舗人件費(ループ内で使用)
Dim xOuenOtherTenpoJinkenhi	'応援他店舗人件費(ループ内で使用)
Dim xOuenSelfWorkTime(4)	'単価時間1～4の実労働時間の一時格納用(応援自店舗)
Dim xOuenOtherWorkTime(4)	'単価時間1～4の実労働時間の一時格納用(応援他店舗)
Dim xIdx					'カウンタ
Dim xIdxTenpo				'カウンタ(店舗数)
Dim apOtherTanka(4)			'他店舗単価1～4
Dim xTankaStaTime(3)		'単価開始時間1～4
Dim xTime(7)				'応援開始終了時間、休憩開始終了時間1～3(cfGetJinkenhi()用)
Dim xTime_ST(1)				'出退勤時間(cfGetJinkenhi()用)
Dim xZanTimes				'残業時間(cfGetJinkenhi()用)
Dim xJinkenhi				'人件費(cfGetJinkenhi()用)
Dim xTmpTanka(4)

on error resume next

	afUpdate = false	'戻値初期化
	
	if Request("selTenpo")="NOSELECT" then
		aglngInTenpoCd = Trim(aglngTenpoCd(apIdx))
	else
		select case Right(Trim(CStr(SESSION("PROCID"))), 1)
		case 0
			aglngInTenpoCd = Request("selTenpo")
		case else
			aglngInTenpoCd = right(Request("selTenpo"),4)		
		end select 	end if
	
	'ins-sta Rev 5.3.9 by nishimura
	if isNumeric(Trim(agstrCnt1(apIdx))) = false then
		agstrCnt1(apIdx) = "0"
	end if
	if isNumeric(Trim(agstrCnt2(apIdx))) = false then
		agstrCnt2(apIdx) = "0"
	end if
	if isNumeric(Trim(agstrCnt3(apIdx))) = false then
		agstrCnt3(apIdx) = "0"
	end if
	'ins-end Rev 5.3.9	    
	
	'SELECT(社員ﾃﾞｰﾀ取得)
	xStr = "SELECT"
	xStr = xStr & " B_勤怠F2.社員CD"
	xStr = xStr & ",B_勤怠F2.店舗CD"
	xStr = xStr & ",B_勤怠F2.年月日"
	xStr = xStr & ",M_社員.社員CD"
	xStr = xStr & ",M_社員.社員区分"
	xStr = xStr & ",(CASE WHEN M_社員.新店舗開始日<='" & Trim(agstrDate(apIdx)) & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END) AS 店舗CD"
	xStr = xStr & ",(CASE WHEN 新単価開始日<='" & Trim(agstrDate(apIdx)) & "' THEN 新基本単価 ELSE M_社員.基本単価 END) AS 基本単価"
	xStr = xStr & ",(CASE WHEN 新単価開始日<='" & Trim(agstrDate(apIdx)) & "' THEN 新単価1 ELSE M_社員.単価1 END) AS 単価1"
	xStr = xStr & ",(CASE WHEN 新単価開始日<='" & Trim(agstrDate(apIdx)) & "' THEN 新単価2 ELSE M_社員.単価2 END) AS 単価2"
	xStr = xStr & ",(CASE WHEN 新単価開始日<='" & Trim(agstrDate(apIdx)) & "' THEN 新単価3 ELSE M_社員.単価3 END) AS 単価3"
	xStr = xStr & ",(CASE WHEN 新単価開始日<='" & Trim(agstrDate(apIdx)) & "' THEN 新単価4 ELSE M_社員.単価4 END) AS 単価4"
	xStr = xStr & ",(CASE WHEN TMP_祝祭日.年月日 IS NOT NULL THEN 基本勤務時間7 ELSE"
	xStr = xStr &  " CASE WHEN DATEPART(WEEKDAY,'" & Trim(agstrDate(apIdx)) & "') = 1 THEN 基本勤務時間0 ELSE"
	xStr = xStr &  " CASE WHEN DATEPART(WEEKDAY,'" & Trim(agstrDate(apIdx)) & "') = 2 THEN 基本勤務時間1 ELSE"
	xStr = xStr &  " CASE WHEN DATEPART(WEEKDAY,'" & Trim(agstrDate(apIdx)) & "') = 3 THEN 基本勤務時間2 ELSE"
	xStr = xStr &  " CASE WHEN DATEPART(WEEKDAY,'" & Trim(agstrDate(apIdx)) & "') = 4 THEN 基本勤務時間3 ELSE"
	xStr = xStr &  " CASE WHEN DATEPART(WEEKDAY,'" & Trim(agstrDate(apIdx)) & "') = 5 THEN 基本勤務時間4 ELSE"
	xStr = xStr &  " CASE WHEN DATEPART(WEEKDAY,'" & Trim(agstrDate(apIdx)) & "') = 6 THEN 基本勤務時間5 ELSE 基本勤務時間6"
	xStr = xStr &  " END END END END END END END"
	xStr = xStr & ") AS 基本勤務時間"
	xStr = xStr & ",(CASE WHEN TMP_祝祭日.年月日 IS NOT NULL THEN 基本開始時間7 ELSE"
	xStr = xStr &  " CASE WHEN DATEPART(WEEKDAY,'" & Trim(agstrDate(apIdx)) & "') = 1 THEN 基本開始時間0 ELSE"
	xStr = xStr &  " CASE WHEN DATEPART(WEEKDAY,'" & Trim(agstrDate(apIdx)) & "') = 2 THEN 基本開始時間1 ELSE"
	xStr = xStr &  " CASE WHEN DATEPART(WEEKDAY,'" & Trim(agstrDate(apIdx)) & "') = 3 THEN 基本開始時間2 ELSE"
	xStr = xStr &  " CASE WHEN DATEPART(WEEKDAY,'" & Trim(agstrDate(apIdx)) & "') = 4 THEN 基本開始時間3 ELSE"
	xStr = xStr &  " CASE WHEN DATEPART(WEEKDAY,'" & Trim(agstrDate(apIdx)) & "') = 5 THEN 基本開始時間4 ELSE"
	xStr = xStr &  " CASE WHEN DATEPART(WEEKDAY,'" & Trim(agstrDate(apIdx)) & "') = 6 THEN 基本開始時間5 ELSE 基本開始時間6"
	xStr = xStr &  " END END END END END END END"
	xStr = xStr & ") AS 基本開始時間"
	xStr = xStr & ",(CASE WHEN TMP_祝祭日.年月日 IS NOT NULL THEN 基本終了時間7 ELSE"
	xStr = xStr &  " CASE WHEN DATEPART(WEEKDAY,'" & Trim(agstrDate(apIdx)) & "') = 1 THEN 基本終了時間0 ELSE"
	xStr = xStr &  " CASE WHEN DATEPART(WEEKDAY,'" & Trim(agstrDate(apIdx)) & "') = 2 THEN 基本終了時間1 ELSE"
	xStr = xStr &  " CASE WHEN DATEPART(WEEKDAY,'" & Trim(agstrDate(apIdx)) & "') = 3 THEN 基本終了時間2 ELSE"
	xStr = xStr &  " CASE WHEN DATEPART(WEEKDAY,'" & Trim(agstrDate(apIdx)) & "') = 4 THEN 基本終了時間3 ELSE"
	xStr = xStr &  " CASE WHEN DATEPART(WEEKDAY,'" & Trim(agstrDate(apIdx)) & "') = 5 THEN 基本終了時間4 ELSE"
	xStr = xStr &  " CASE WHEN DATEPART(WEEKDAY,'" & Trim(agstrDate(apIdx)) & "') = 6 THEN 基本終了時間5 ELSE 基本終了時間6"
	xStr = xStr &  " END END END END END END END"
	xStr = xStr & ") AS 基本終了時間"
	xStr = xStr & ",E_人員配置F2.出勤時間 AS ｼﾌﾄ出勤時間"		
	xStr = xStr & ",勤怠締集計CHK.年月 AS 店舗締年月"
	xStr = xStr & ",勤怠締店舗CHK.締年月度SPA AS 所属店舗締年月"
	xStr = xStr & ",勤怠締企業CHK.締年月度SPA AS 企業締年月"
	xStr = xStr & ",応援区分"
	xStr = xStr & ",(CASE WHEN M_社員.新店舗開始日<='" & Trim(agstrDate(apIdx)) & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END) AS 部署CD"
	xStr = xStr & ",(CASE WHEN 新単価開始日<='" & Trim(agstrDate(apIdx)) & "' THEN 新単価UP適用区分 ELSE M_社員.単価UP適用区分 END) AS 単価UP適用区分"
	xStr = xStr & ",給与区分"
	xStr = xStr & ",IsNull(TMP_祝祭日.年月日,'')"
	xStr = xStr & ",(CASE WHEN 新単価開始日<='" & Trim(agstrDate(apIdx)) & "' THEN 新日給 ELSE 日給 END) AS 日給"
			
	'FROM(M_社員)
	xStr = xStr & " FROM (SELECT * FROM M_社員 WHERE M_社員.企業CD = " & aglngKigyoCd & " AND M_社員.社員CD =" & Trim(aglngSyainCd(apIdx)) & ") M_社員"
	'JOIN(B_勤怠F)
	xStr = xStr & " LEFT JOIN (SELECT 企業CD,B_勤怠F.社員CD,店舗CD,年月日"
	xStr = xStr &            " FROM B_勤怠F"
	xStr = xStr &            " WHERE 年月日 = '" & Trim(agstrDate(apIdx)) & "'"
	xStr = xStr &            ") AS B_勤怠F2"
	xStr = xStr &   " ON B_勤怠F2.企業CD = M_社員.企業CD"
	xStr = xStr &  " AND B_勤怠F2.社員CD = M_社員.社員CD"
	'JOIN(M_祝祭日)
	xStr = xStr & " LEFT JOIN (SELECT 年月日 FROM M_祝祭日) AS TMP_祝祭日"
	'Rev 11.2.18 start edit 新規レコードの場合、祝祭日情報が取得できていなかったバグ修正
	'xStr = xStr &   " ON B_勤怠F2.年月日 = TMP_祝祭日.年月日"
	xStr = xStr &   " ON TMP_祝祭日.年月日 = '" & Format(Trim(agstrDate(apIdx)), "yyyy/mm/dd") & "'"
	'Rev 11.2.18 end
	'JOIN(B_勤怠締集計F)
	xStr = xStr & " LEFT JOIN (SELECT 社員CD,企業CD,Max(年月) AS 年月 FROM B_勤怠締集計F GROUP BY 社員CD,企業CD) AS 勤怠締集計CHK"
	xStr = xStr &   " ON M_社員.企業CD = 勤怠締集計CHK.企業CD"
	xStr = xStr &  " AND M_社員.社員CD = 勤怠締集計CHK.社員CD"
	'JOIN(B_勤怠締F(店舗))
	xStr = xStr & " LEFT JOIN (SELECT B_勤怠締F.企業CD,M_社員2.社員CD"
	xStr = xStr &                   ",(CASE WHEN M_社員2.新店舗開始日<= '" & Trim(agstrDate(apIdx)) & "' THEN M_社員2.新店舗CD ELSE M_社員2.店舗CD END) AS 店舗CD"
	xStr = xStr &                   ",(CASE WHEN M_社員2.社員区分 = 0 THEN B_勤怠締F.締年月度 ELSE B_勤怠締F.締年月度PA END) AS 締年月度SPA "
	xStr = xStr &            " FROM B_勤怠締F"
	xStr = xStr &            " LEFT JOIN (SELECT * FROM M_社員) AS M_社員2"
	xStr = xStr &             " ON B_勤怠締F.企業CD = M_社員2.企業CD"
	xStr = xStr &            " AND B_勤怠締F.店舗CD = M_社員2.店舗CD"
	xStr = xStr &            ") AS 勤怠締店舗CHK"
	xStr = xStr &   " ON M_社員.企業CD = 勤怠締店舗CHK.企業CD"
	xStr = xStr &  " AND M_社員.社員CD = 勤怠締店舗CHK.社員CD"
	'B_勤怠締F(企業)
	xStr = xStr & " LEFT JOIN (SELECT B_勤怠締F.企業CD,M_社員2.社員CD"
	xStr = xStr &                   ",(CASE WHEN M_社員2.社員区分 = 0 THEN B_勤怠締F.締年月度 ELSE B_勤怠締F.締年月度PA END) AS 締年月度SPA"
	xStr = xStr &            " FROM B_勤怠締F"
	xStr = xStr &            " LEFT JOIN (SELECT * FROM M_社員) AS M_社員2"
	xStr = xStr &              " ON B_勤怠締F.企業CD = M_社員2.企業CD"
	xStr = xStr &            " WHERE B_勤怠締F.店舗CD = 0"
	xStr = xStr &            ") AS 勤怠締企業CHK"
	xStr = xStr &   " ON M_社員.企業CD = 勤怠締企業CHK.企業CD"
	xStr = xStr &  " AND M_社員.社員CD = 勤怠締企業CHK.社員CD"
	'E_人員配置F
	xStr = xStr & " LEFT JOIN (SELECT 企業CD,年月日,社員CD,出勤時間 FROM E_人員配置F WHERE 年月日 = '" & Trim(agstrDate(apIdx)) & "') AS E_人員配置F2"
	xStr = xStr &   " ON E_人員配置F2.社員CD = M_社員.社員CD"
	xStr = xStr &  " AND E_人員配置F2.企業CD = M_社員.企業CD"		
			
	'データ存在チェック
	select case cfMkArraySearchData(xStr,apintTemp,apstrTemp,false)
	case SQL_SUCCESS
		'-------------------------------------------------------------
		'勤怠締チェック
		'-------------------------------------------------------------
		for xCol = 0 to 2
			if not IsNull(apstrTemp(COL_SIME_CHK + xCol,0)) then
				'社員
				if apstrTemp(COL_SYAIN_KBN,0) = "0" then
					'入力日付の月度を取得(xDate:入力日付, xShime:締日, xFlg:月度ﾌﾗｸﾞ)
					call csGetGetudo(Format(Trim(agstrDate(apIdx)), "yyyy/mm/dd"),apShimeDay(0),apGatsudoFlg(0),apGatudo)
					'勤怠締されている場合
					if apGatudo <= apstrTemp(COL_SIME_CHK + xCol,0) then
						'月度範囲を取得
						call csGetGetudoDate(apGatudo,apGatsudoFlg(0),apShimeDay(0),agstrGetudoSDay,agstrGetudoEDay)
						'ｴﾗｰﾒｯｾｰｼﾞ
						call asDisplayMsg(3)
						exit function
					end if
				'ﾊﾟｰﾄ・ｱﾙﾊﾞｲﾄ
				else
					'入力日付の月度を取得(xDate:入力日付, xShime:締日, xFlg:月度ﾌﾗｸﾞ)
					call csGetGetudo(Format(Trim(agstrDate(apIdx)), "yyyy/mm/dd"),apShimeDay(1),apGatsudoFlg(1),apGatudoPA)					
					'勤怠締されている場合
					if apGatudoPA <= apstrTemp(COL_SIME_CHK + xCol,0) then
						'月度範囲を取得
						call csGetGetudoDate(apGatudoPA,apGatsudoFlg(1),apShimeDay(1),agstrGetudoSDay,agstrGetudoEDayPA)
						'ｴﾗｰﾒｯｾｰｼﾞ
						call asDisplayMsg(4)
						exit function
					end if
				end if					
			end if
		next 
				
		'-------------------------------------------------------------
		'エラーデータでない場合に人件費を計算
		'-------------------------------------------------------------
		apJitudo = 0
		apZanTimes = 0
		apJinkenhi = 0
		apSinyaTimes = 0
		apSinyaZanTimes = 0
		apZanTanka = 0

		for xCol = 0 to 3
			apZanTime(xCol+1) = 0
		next

		'基本単価取得
		xKihon = ccur(apstrTemp(COL_KIHON,0))
		'応援データ存在チェック
		If Not afIsExistOuenData(apIdx) Then
			Exit Function
		End If
		
		'人件費適用区分=1、かつ、応援Fデータが存在する場合
		If Request("hidJinkenhiTekiyou") = 1 And agblnOuenExistFlg Then
			Erase apTankaSettei
			Select Case afGetTankaJikan(aglngKigyoCd,apstrTemp(5,0),Trim(agstrDate(apIdx)),apstrTemp(COL_SYUKUKBN,0),apTankaSettei)
			Case SQL_NG	
				Call asDisplayMsg(99)
				Exit Function
			Case SQL_DATA_NONE
				Call asDisplayMsg(2)
				Exit function
			End Select
		Else
			'設定ﾁｪｯｸ(配列に無ければ取得する)
			xCnt=cfArrayCount(apTankaSettei,2)
			for xSelRow=0 to xCnt-1
				if clng(apTankaSettei(TAN_TENPOCD,xSelRow))=clng(apstrTemp(5,0)) and Trim(agstrDate(apIdx))=apTankaSettei(TAN_DATE,xSelRow) then exit for
			next
			if xSelRow>=xCnt then
				xSelRow=xCnt
				select case afGetTankaJikan(aglngKigyoCd,apstrTemp(5,0),Trim(agstrDate(apIdx)),apstrTemp(COL_SYUKUKBN,0),apTankaSettei)
				case SQL_NG	
					call asDisplayMsg(99)
					exit function
				case SQL_DATA_NONE
					call asDisplayMsg(2)
					exit function
				end select
			end if
		End If
		
		'初期化
		apTankaTime(0) = 0
		apTankaTime(1) = 0
		apTankaTime(2) = 0
		apTankaTime(3) = 0
		apTankaTime(4) = 0
				
		'実働時間が計算されている場合(エラーデータや休み以外)
		if ccur(agcurWork(apIdx)) > 0 then
		
			xKihon=ccur(apstrTemp(COL_KIHON,0))
			
			'人件費適用区分=1、かつ、応援Fデータが存在する場合
			If Request("hidJinkenhiTekiyou") = 1 And agblnOuenExistFlg Then
				If Cint(apTankaSettei(TAN_UP0_KBN,0)) = 1 Then
				'UP率
					xKihon = xKihon * (1 + Ccur(apTankaSettei(TAN_TANKAUP0,0)))
				Else
					'単価が0の場合、UP金額を加算しない 
					If Ccur(apstrTemp(COL_KIHON,0)) <> 0 Then
						xKihon = xKihon + Ccur(apTankaSettei(TAN_TANKAUP0,0))
					End If
				End If
			Else
				if cint(apTankaSettei(TAN_UP0_KBN,xSelRow))=1 then
				'UP率
					xKihon = xKihon * (1 + ccur(apTankaSettei(TAN_TANKAUP0,xSelRow)))
				else
					'単価が0の場合、UP金額を加算しない 
					if ccur(apstrTemp(COL_KIHON,0)) <> 0 then
						xKihon = xKihon + ccur(apTankaSettei(TAN_TANKAUP0,xSelRow))
					end if
				end if
			End If
			'初期化
			xTmpTanka(0) = apstrTemp(COL_TANKA1,0)
			xTmpTanka(1) = apstrTemp(COL_TANKA2,0)
			xTmpTanka(2) = apstrTemp(COL_TANKA3,0)
			xTmpTanka(3) = apstrTemp(COL_TANKA4,0)
			xTmpTanka(4) = 0
			
			'単価1～4合計(基本単価or単価1～4適用判断用)
			xSumTanka = ccur(apstrTemp(COL_TANKA1,0))+ccur(apstrTemp(COL_TANKA2,0))+ccur(apstrTemp(COL_TANKA3,0))+ccur(apstrTemp(COL_TANKA4,0))
			'(単価1～4決定)
			for xCol = 0 to 3
				apTanka(xCol + 1) = 0	'初期化
				'人件費適用区分=1、かつ、応援Fデータが存在する場合
				If Request("hidJinkenhiTekiyou") = 1 And agblnOuenExistFlg Then
					xTankaStaTime(0) = apTankaSettei(0,0)
					xTankaStaTime(1) = apTankaSettei(1,0)
					xTankaStaTime(2) = apTankaSettei(2,0)
					xTankaStaTime(3) = apTankaSettei(3,0)
					xTime(0) = Trim(agstrSyukkin(apIdx))			'出勤時間
					xTime(1) = Trim(agstrTaisya(apIdx))				'退勤時間
					xTime(2) = Trim(agstrRest1S(apIdx))				'休憩開始時間1
					xTime(3) = Trim(agstrRest1E(apIdx))				'休憩終了時間1
					xTime(4) = Trim(agstrRest2S(apIdx))				'休憩開始時間2
					xTime(5) = Trim(agstrRest2E(apIdx))				'休憩終了時間2
					xTime(6) = Trim(agstrRest3S(apIdx))				'休憩開始時間3
					xTime(7) = Trim(agstrRest3E(apIdx))				'休憩終了時間3
					xTime_ST(0) = Trim(agstrSyukkin(apIdx))			'出勤時間
					xTime_ST(1) = Trim(agstrTaisya(apIdx))			'退勤時間
					
					'単価1～4時間を取得
					If cfGetJinkenhi(xTime_ST,xTime,apTanka,xTankaStaTime,apstrTemp(COL_TIMES,0),agJinkenhiMarume,agHasuKbn,xJinkenhi,xZanTimes,apTankaTime) Then 
						Call asDisplayMsg(98)
						Exit Function
					End If
				Else
					call asGetTankaJikan(apIdx,xCol+1,apTankaTime(xCol+1))
				End If

				if cint(apstrTemp(COL_KYUYOKBN,0))=1 then
				'日給
					apTanka(xCol+1)=ccur(apstrTemp(COL_NIKKYU,0))/ccur(agcurWork(apIdx))
					xKihon=0
				else
				'日給以外
				'人件費適用区分=1、かつ、応援Fデータが存在する場合
				If Request("hidJinkenhiTekiyou") = 1 And agblnOuenExistFlg Then
					If Cint(apTankaSettei(TAN_UP0_KBN,0)) = 1 Then
					'UP率
						If Cint(apstrTemp(COL_TANKAUPKBN,0)) = 1 Or (Cint(apstrTemp(COL_TANKAUPKBN,0)) = 0 And Cint(apTankaSettei(TAN_TOKUTANUP,0)) = 1) Then
						'M_社員.単価UP適用(適用する) or (M_社員.単価UP適用(基本に準拠) and M_単価時間設定.単価UP) の場合、単価1～4もUP
							xTmpTanka(xCol) = Ccur(xTmpTanka(xCol)) * (1 + Ccur(apTankaSettei(TAN_TANKAUP0,0)))
						End If
					Else
						'単価が0の場合、UP金額を加算しない 
						If Cint(apstrTemp(COL_TANKAUPKBN,0))=1 Or (Cint(apstrTemp(COL_TANKAUPKBN,0)) = 0 And Cint(apTankaSettei(TAN_TOKUTANUP,0)) = 1) Then
						'M_社員.単価UP適用(適用する) or (M_社員.単価UP適用(基本に準拠) and M_単価時間設定.単価UP) の場合、単価1～4もUP
							If Ccur(apstrTemp(COL_TANKA1+xCol,0))<>0 Then
								xTmpTanka(xCol) = Ccur(xTmpTanka(xCol)) + Ccur(apTankaSettei(TAN_TANKAUP0,0))
							End If
						End If
					End If
				Else
					if cint(apTankaSettei(TAN_UP0_KBN,xSelRow))=1 then
					'UP率
						if cint(apstrTemp(COL_TANKAUPKBN,0))=1 or (cint(apstrTemp(COL_TANKAUPKBN,0))=0 and cint(apTankaSettei(TAN_TOKUTANUP,xSelRow))=1) then
						'M_社員.単価UP適用(適用する) or (M_社員.単価UP適用(基本に準拠) and M_単価時間設定.単価UP) の場合、単価1～4もUP
							apstrTemp(COL_TANKA1+xCol,0)=ccur(apstrTemp(COL_TANKA1+xCol,0)) * (1 + ccur(apTankaSettei(TAN_TANKAUP0,xSelRow)))
						end if
					else
						'単価が0の場合、UP金額を加算しない 
						if cint(apstrTemp(COL_TANKAUPKBN,0))=1 or (cint(apstrTemp(COL_TANKAUPKBN,0))=0 and cint(apTankaSettei(TAN_TOKUTANUP,xSelRow))=1) then
						'M_社員.単価UP適用(適用する) or (M_社員.単価UP適用(基本に準拠) and M_単価時間設定.単価UP) の場合、単価1～4もUP
							if ccur(apstrTemp(COL_TANKA1+xCol,0))<>0 then
								apstrTemp(COL_TANKA1+xCol,0)=ccur(apstrTemp(COL_TANKA1+xCol,0)) + ccur(apTankaSettei(TAN_TANKAUP0,xSelRow))
							end if
						end if
					end if
				End If
					'単価1～4を取得
					if ccur(xSumTanka) > 0 then
						If Request("hidJinkenhiTekiyou") = 1 And agblnOuenExistFlg Then
							apTanka(xCol+1) = Ccur(xTmpTanka(xCol))
						Else
						'単価が設定されている場合
							apTanka(xCol+1) = ccur(apstrTemp(COL_TANKA1+xCol,0))
						End If
					else
					'基本単価から算出する場合
						'人件費適用区分=1、かつ、応援Fデータが存在する場合
						If Request("hidJinkenhiTekiyou") = 1 And agblnOuenExistFlg Then
							select case ccur(apTankaSettei(TAN_UP1_KBN+xCol,0))
							case 1	'Up率					
								'単価 = 基本単価 * (1+Up率)
								apTanka(xCol+1) = Ccur(xKihon) * (1 + Ccur(apTankaSettei(TAN_TANKAUP1+xCol,0)))
							case 0	'Up額
								'単価 = 基本単価 + Up額(単価が0の場合、UP金額を加算しない)
								If Ccur(xKihon) <> 0 Then
									apTanka(xCol+1) = Ccur(xKihon) + Ccur(apTankaSettei(TAN_TANKAUP1+xCol,0))
								End If
							End Select
						Else
							select case ccur(apTankaSettei(TAN_UP1_KBN+xCol,xSelRow)) 
							case 1	'Up率
								'単価 = 基本単価 * (1+Up率)
								apTanka(xCol+1) = Ccur(xKihon) * (1 + Ccur(apTankaSettei(TAN_TANKAUP1+xCol,xSelRow)))
							case 0	'Up額
								'単価 = 基本単価 + Up額(単価が0の場合、UP金額を加算しない)
								if ccur(xKihon) <> 0 then
									apTanka(xCol+1) = ccur(xKihon) + ccur(apTankaSettei(TAN_TANKAUP1+xCol,xSelRow))
								end if
							end select
						End If
					end if
				end if
			next
			apTanka(0)=ccur(xKihon)
			'(人件費計算)
			for xCol = 0 to 3
				'人件費 = 単価 * 時間数
				apJinkenhi = apJinkenhi + apTanka(xCol + 1) * apTankaTime(xCol+1)
				'実働時間(小数4位)取得
				apJitudo = apJitudo + apTankaTime(xCol+1)
			next
			if cint(apstrTemp(COL_KYUYOKBN,0))=1 then
			'日給
				apJinkenhi=ccur(apstrTemp(COL_NIKKYU,0))
			end if	
			'(残業代計算)
			'変数ｾｯﾄ(配列の添え字をずらす)
			for xCol = 0 to 3
'				apTankaStaTime2(xCol) = apTankaStaTime(xCol+1))
				apTankaStaTime2(xCol) = apTankaSettei(TAN_TANTIME1+xCol,xSelRow)
			next
			'労働時間が超過時間を超えた場合
			if apJitudo > apstrTemp(COL_TIMES,0) then				
				'(単価1～4残業時間)
				if apTankaSettei(TAN_TANTIME2,xSelRow) = "" then
					apZanTime(1) = apJitudo - apstrTemp(COL_TIMES,0)
				else
					apZanTime(1) = cfGetZangyo(apTankaSettei(TAN_TANTIME1,xSelRow),apTankaSettei(TAN_TANTIME2,xSelRow),trim(agstrRest1S(apIdx)),trim(agstrRest1E(apIdx)),trim(agstrRest2S(apIdx)),trim(agstrRest2E(apIdx)),trim(agstrRest3S(apIdx)),trim(agstrRest3E(apIdx)),trim(agstrSyukkin(apIdx)),trim(agstrTaisya(apIdx)),apstrTemp(COL_TIMES,0),0,apTankaStaTime2)
					if apTankaSettei(TAN_TANTIME3,xSelRow) = "" then
						apZanTime(2) = cfGetZangyo(apTankaSettei(TAN_TANTIME2,xSelRow),apTankaSettei(TAN_TANTIME1,xSelRow),trim(agstrRest1S(apIdx)),trim(agstrRest1E(apIdx)),trim(agstrRest2S(apIdx)),trim(agstrRest2E(apIdx)),trim(agstrRest3S(apIdx)),trim(agstrRest3E(apIdx)),trim(agstrSyukkin(apIdx)),trim(agstrTaisya(apIdx)),apstrTemp(COL_TIMES,0),0,apTankaStaTime2)
					else
						apZanTime(2) = cfGetZangyo(apTankaSettei(TAN_TANTIME2,xSelRow),apTankaSettei(TAN_TANTIME3,xSelRow),trim(agstrRest1S(apIdx)),trim(agstrRest1E(apIdx)),trim(agstrRest2S(apIdx)),trim(agstrRest2E(apIdx)),trim(agstrRest3S(apIdx)),trim(agstrRest3E(apIdx)),trim(agstrSyukkin(apIdx)),trim(agstrTaisya(apIdx)),apstrTemp(COL_TIMES,0),0,apTankaStaTime2)
						if apTankaSettei(TAN_TANTIME4,xSelRow) = "" then
							apZanTime(3) = cfGetZangyo(apTankaSettei(TAN_TANTIME3,xSelRow),apTankaSettei(TAN_TANTIME1,xSelRow),trim(agstrRest1S(apIdx)),trim(agstrRest1E(apIdx)),trim(agstrRest2S(apIdx)),trim(agstrRest2E(apIdx)),trim(agstrRest3S(apIdx)),trim(agstrRest3E(apIdx)),trim(agstrSyukkin(apIdx)),trim(agstrTaisya(apIdx)),apstrTemp(COL_TIMES,0),0,apTankaStaTime2)
						else
							apZanTime(3) = cfGetZangyo(apTankaSettei(TAN_TANTIME3,xSelRow),apTankaSettei(TAN_TANTIME4,xSelRow),trim(agstrRest1S(apIdx)),trim(agstrRest1E(apIdx)),trim(agstrRest2S(apIdx)),trim(agstrRest2E(apIdx)),trim(agstrRest3S(apIdx)),trim(agstrRest3E(apIdx)),trim(agstrSyukkin(apIdx)),trim(agstrTaisya(apIdx)),apstrTemp(COL_TIMES,0),0,apTankaStaTime2)
							apZanTime(4) = cfGetZangyo(apTankaSettei(TAN_TANTIME4,xSelRow),apTankaSettei(TAN_TANTIME1,xSelRow),trim(agstrRest1S(apIdx)),trim(agstrRest1E(apIdx)),trim(agstrRest2S(apIdx)),trim(agstrRest2E(apIdx)),trim(agstrRest3S(apIdx)),trim(agstrRest3E(apIdx)),trim(agstrSyukkin(apIdx)),trim(agstrTaisya(apIdx)),apstrTemp(COL_TIMES,0),0,apTankaStaTime2)
						end if
					end if
				end if
				'残業時間(小数4位)取得
				apZanTimes = apZanTime(1) + apZanTime(2) + apZanTime(3) + apZanTime(4)
				'Up率
				if cint(apTankaSettei(TAN_ZANUP_KBN,xSelRow)) = 1 then
					'残業代 = 基本単価 * (1+Up率)
					apZanTanka = ccur(xKihon) * ccur(apTankaSettei(TAN_ZANGYOAUP,xSelRow))
					apJinkenhi = apJinkenhi + apZanTanka * apZanTimes
				'Up額
				else
					'残業代 = 基本単価 + Up額
					'単価が0の場合、UP金額を加算しない
					apZanTanka = ccur(apTankaSettei(TAN_ZANGYOAUP,xSelRow))
					if ccur(xKihon) = 0 then
						apJinkenhi = apJinkenhi
					else
						apJinkenhi = apJinkenhi + apZanTanka * apZanTimes
					end if
				end if
			end if
				
			'(端数処理)
			if agJinkenhiMarume = 0 then
				apJinkenhi = cfRoundNumber(agHasuKbn,apJinkenhi)
			end if

			for xCol = 0 to 3
				if cint(apTankaSettei(TAN_SINYA1+xCol,xSelRow))=1 then
					'(深夜時間)
					apSinyaTimes = apSinyaTimes + apTankaTime(xCol+1)
					'(深夜残業時間)
					apSinyaZanTimes = apSinyaZanTimes + apZanTime(xCol+1)
				end if
			next					
		end if
		
		'人件費適用区分=1、かつ、応援Fデータが存在する場合
		If Request("hidJinkenhiTekiyou") = 1 And agblnOuenExistFlg Then
			
			'応援先は複数の可能性あり
			For xIdxTenpo = 0 To Ubound(agArrOuenTbl,2)
				'単価設定、単価金額配列クリア
				Erase apOuenTankaSettei
				Erase apOtherTanka
				'初期化
				xTmpTanka(0) = apstrTemp(COL_TANKA1,0)
				xTmpTanka(1) = apstrTemp(COL_TANKA2,0)
				xTmpTanka(2) = apstrTemp(COL_TANKA3,0)
				xTmpTanka(3) = apstrTemp(COL_TANKA4,0)
				xTmpTanka(4) = 0
				
				'単価設定情報取得
				Select Case afGetTankaJikan(aglngKigyoCd,agArrOuenTbl(0,xIdxTenpo),Trim(agstrDate(apIdx)),apstrTemp(COL_SYUKUKBN,0),apOuenTankaSettei)
				Case SQL_NG	
					Call asDisplayMsg(99)
					Exit Function
				Case SQL_DATA_NONE
					Call asDisplayMsg(2)
					Exit Function
				End Select
			
				'出退勤時間
				xArrKinmuTime(0) = Trim(agstrSyukkin(apIdx))
				xArrKinmuTime(1) = Trim(agstrTaisya(apIdx))
		
				'応援開始終了時間、応援時間休憩開始終了時間
				xArrOuenTime(0) = agArrOuenTbl(1,xIdxTenpo)
				xArrOuenTime(1) = agArrOuenTbl(2,xIdxTenpo)
				'休憩開始終了時間1～3
				xArrOuenTime(2) = Trim(agstrRest1S(apIdx))
				xArrOuenTime(3) = Trim(agstrRest1E(apIdx))
				xArrOuenTime(4) = Trim(agstrRest2S(apIdx))
				xArrOuenTime(5) = Trim(agstrRest2E(apIdx))
				xArrOuenTime(6) = Trim(agstrRest3S(apIdx))
				xArrOuenTime(7) = Trim(agstrRest3E(apIdx))
			
				If xIdxTenpo = 0 Then
					'単価時間1～4の残業時間(応援他店舗)
					apOuenOtherZanTime(0) = 0
					apOuenOtherZanTime(1) = 0
					apOuenOtherZanTime(2) = 0
					apOuenOtherZanTime(3) = 0
					'単価時間1～4の残業時間(応援自店舗)
					apOuenSelfZanTime(0) = 0
					apOuenSelfZanTime(1) = 0
					apOuenSelfZanTime(2) = 0
					apOuenSelfZanTime(3) = 0
					'単価金額
					apOtherTanka(0) = 0
					apOtherTanka(1) = 0
					apOtherTanka(2) = 0
					apOtherTanka(3) = 0
					apOtherTanka(4) = 0
					'応援人件費
					apOuenOtherTenpoJinkenhi = 0
					apOuenSelfTenpoJinkenhi = 0
				End If
				
				xKihon = Ccur(apstrTemp(COL_KIHON,0))
				
				If Cint(apOuenTankaSettei(TAN_UP0_KBN,0)) = 1 Then
				'UP率
					xKihon = xKihon * (1 + ccur(apOuenTankaSettei(TAN_TANKAUP0,0)))
				else
					'単価が0の場合、UP金額を加算しない 
					if ccur(apstrTemp(COL_KIHON,0)) <> 0 then
						xKihon = xKihon + ccur(apOuenTankaSettei(TAN_TANKAUP0,0))
					end if
				end if
				
				'単価金額決定
				For xIdx = 0 To 3
					If Cint(apOuenTankaSettei(TAN_UP0_KBN,0)) = 1 Then
						'UP率
						If Cint(apstrTemp(COL_TANKAUPKBN,0)) = 1 Or (Cint(apstrTemp(COL_TANKAUPKBN,0)) = 0 And Cint(apOuenTankaSettei(TAN_TOKUTANUP,0)) = 1) Then
							'M_社員.単価UP適用(適用する) or (M_社員.単価UP適用(基本に準拠) and M_単価時間設定.単価UP) の場合、単価1～4もUP
							apOtherTanka(xIdx+1) = Ccur(xTmpTanka(xIdx)) * (1 + Ccur(apOuenTankaSettei(TAN_TANKAUP0,0)))
						End If
					Else
						'単価が0の場合、UP金額を加算しない 
						If Cint(apstrTemp(COL_TANKAUPKBN,0)) = 1 Or (Cint(apstrTemp(COL_TANKAUPKBN,0)) = 0 And Cint(apOuenTankaSettei(TAN_TOKUTANUP,0)) = 1) Then
							'M_社員.単価UP適用(適用する) or (M_社員.単価UP適用(基本に準拠) and M_単価時間設定.単価UP) の場合、単価1～4もUP
							If Ccur(apstrTemp(COL_TANKA1+xIdx,0)) <> 0 Then
								apOtherTanka(xIdx+1) = Ccur(xTmpTanka(xIdx)) + Ccur(apOuenTankaSettei(TAN_TANKAUP0,0))
							End If
						End If
					End If
							
					'単価1～4を取得
					If Ccur(xSumTanka) > 0 Then
						If apOtherTanka(xIdx+1) = 0 Then
							'単価UP設定されていない場合
							apOtherTanka(xIdx+1) = Ccur(xTmpTanka(xIdx))
						End If				
					Else
						'基本単価から算出する場合
						Select Case Ccur(apOuenTankaSettei(TAN_UP1_KBN+xIdx,0)) 
						Case 1	'Up率
							'単価 = 基本単価 * (1+Up率)
							apOtherTanka(xIdx+1) = Ccur(xKihon) * (1 + Ccur(apOuenTankaSettei(TAN_TANKAUP1+xIdx,0)))
						Case 0	'Up額
							'単価 = 基本単価 + Up額(単価が0の場合、UP金額を加算しない)
							If Ccur(xKihon) <> 0 Then
								apOtherTanka(xIdx+1) = Ccur(xKihon) + Ccur(apOuenTankaSettei(TAN_TANKAUP1+xIdx,0))
							End If
						End Select
					End If
					apOtherTanka(xIdx) = apOtherTanka(xIdx+1)			
				Next
					
				'残業計算用
				If Cint(apOuenTankaSettei(TAN_ZANUP_KBN,0)) = 1 Then
					apOtherTanka(4) = Ccur(xKihon) * Ccur(apOuenTankaSettei(TAN_ZANGYOAUP,0))
				Else
					If Ccur(xKihon) <> 0 Then
						apOtherTanka(4) = Ccur(apOuenTankaSettei(TAN_ZANGYOAUP,0))
					End If
				End If
				
				'If xIdxTenpo <> 0 Then
					'応援データ更新用(単価時間帯設定、単価金額)
					Redim Preserve apOuenUpdTankaTime(4,xIdxTenpo)
					Redim Preserve apOuenUpdTanka(5,xIdxTenpo)
				'End If
				
				For xIdx = 0 To  3
					apOuenUpdTankaTime(xIdx,xIdxTenpo) = apOuenTankaSettei(xIdx,0)
				Next
				For xIdx = 0 To  4
					apOuenUpdTanka(xIdx,xIdxTenpo) = apOtherTanka(xIdx)
				Next
				'応援開始時間
				apOuenUpdTankaTime(4,xIdxTenpo) = xArrOuenTime(0)
				apOuenUpdTanka(5,xIdxTenpo) = xArrOuenTime(0)
				
				'深夜時間(応援自店舗)
				apOuenSelfShinyaTime = 0
				'深夜時間(応援他店舗)
				apOuenOtherShinyaTime = 0
				'深夜残業時間(応援自店舗)
				apOuenSelfShinyaZan = 0
				'深夜時間(応援他店舗)
				apOuenOtherShinyaZan = 0
				
				Dim dateStart
				Dim dateEnd
				Dim dateOStart
				Dim dateOEnd
			
				'(出勤時間)
				dateStart = CDate(DatePart("yyyy", Now) & "/" & DatePart("m", Now) & "/" & DatePart("d", Now) & " " & xArrKinmuTime(0))
				'(退勤時間)
				dateEnd = CDate(DatePart("yyyy", Now) & "/" & DatePart("m", Now) & "/" & DatePart("d", Now) & " " & xArrKinmuTime(1))
				If Cdate(xArrKinmuTime(1)) < Cdate(xArrKinmuTime(0)) Then
					'日付を跨ぐ場合+1日
				    dateEnd = DateAdd("d", 1, dateEnd)
				End If
				'(応援開始時間)
				dateOStart = CDate(DatePart("yyyy", dateStart) & "/" & DatePart("m", dateStart) & "/" & DatePart("d", dateStart) & " " & xArrOuenTime(0))
				If Cdate(xArrKinmuTime(0)) <= CDate(xArrOuenTime(0)) Then
				Else
				    '日付を跨ぐ場合+1日
				    dateOStart = DateAdd("d", 1, dateOStart)
				End If
				'If xArrOuenTime(0) = "00:00" Then
				'	dateOStart = dateOStart & " " & xArrOuenTime(0)
				'End If
				'(応援終了時間)
				dateOEnd = CDate(DatePart("yyyy", dateOStart) & "/" & DatePart("m", dateOStart) & "/" & DatePart("d", dateOStart) & " " & xArrOuenTime(1))
				If Cdate(xArrOuenTime(0)) <= Cdate(xArrOuenTime(1)) Then
				Else
				    '日付を跨ぐ場合+1日
				    dateOEnd = DateAdd("d", 1, dateOEnd)
				End If
				'If xArrOuenTime(1) = "00:00" Then
				'	dateOEnd = dateOEnd & " " & xArrOuenTime(1)
				'End If
    
				'応援時間が勤務時間内の場合のみ計算
				If dateStart <= dateOStart And  dateOEnd <= dateEnd Then
					'応援先店舗(他店舗)情報で応援分の人件費計算
					If Not afGetOuenJinkenhi(xarrKinmuTime,xArrOuenTime,apOtherTanka,apOuenTankaSettei,apstrTemp(COL_TIMES,0), _
											agJinkenhiMarume,agHasuKbn,apJitudo,xKihon,xOuenOtherTenpoJinkenhi,xOuenOtherWorkTime,apOuenOtherZanTime) Then
						Call asDisplayMsg(99)
						Exit Function
					End If
					
					'給与区分が日給の場合、人件費＝日給
					If Cint(apstrTemp(COL_KYUYOKBN,0)) = 1 Then
						apOuenOtherTenpoJinkenhi = apJinkenhi
					Else
						apOuenOtherTenpoJinkenhi = Ccur(apOuenOtherTenpoJinkenhi) + Ccur(xOuenOtherTenpoJinkenhi)
					End If
					apOuenOtherWorkTime(1) = apOuenOtherWorkTime(1) + xOuenOtherWorkTime(1)
					apOuenOtherWorkTime(2) = apOuenOtherWorkTime(2) + xOuenOtherWorkTime(2)
					apOuenOtherWorkTime(3) = apOuenOtherWorkTime(3) + xOuenOtherWorkTime(3)
					apOuenOtherWorkTime(4) = apOuenOtherWorkTime(4) + xOuenOtherWorkTime(4)
					
					'初期化
					xTmpTanka(0) = apstrTemp(COL_TANKA1,0)
					xTmpTanka(1) = apstrTemp(COL_TANKA2,0)
					xTmpTanka(2) = apstrTemp(COL_TANKA3,0)
					xTmpTanka(3) = apstrTemp(COL_TANKA4,0)
					xTmpTanka(4) = 0
			
					'単価設定情報配列クリア
					Erase apOuenSelfTankaSettei
					Erase apTanka
					'単価設定情報取得
					Select Case afGetTankaJikan(aglngKigyoCd,apstrTemp(5,0),Trim(agstrDate(apIdx)),apstrTemp(COL_SYUKUKBN,0),apOuenSelfTankaSettei)
					Case SQL_NG	
						Call asDisplayMsg(99)
						Exit Function
					Case SQL_DATA_NONE
						Call asDisplayMsg(2)
						Exit Function
					End Select
					
					xKihon = Ccur(apstrTemp(COL_KIHON,0))
				
					If Cint(apOuenSelfTankaSettei(TAN_UP0_KBN,0)) = 1 Then
					'UP率
						xKihon = xKihon * (1 + ccur(apOuenSelfTankaSettei(TAN_TANKAUP0,0)))
					Else
						'単価が0の場合、UP金額を加算しない 
						If Ccur(apstrTemp(COL_KIHON,0)) <> 0 then
							xKihon = xKihon + Ccur(apOuenSelfTankaSettei(TAN_TANKAUP0,0))
						End If
					End If
					
					'単価金額決定
					For xIdx = 0 To 3
						If Cint(apOuenSelfTankaSettei(TAN_UP0_KBN,0)) = 1 Then
							'UP率
							If Cint(apstrTemp(COL_TANKAUPKBN,0)) = 1 Or (Cint(apstrTemp(COL_TANKAUPKBN,0)) = 0 And Cint(apOuenSelfTankaSettei(TAN_TOKUTANUP,0)) = 1) Then
							'M_社員.単価UP適用(適用する) or (M_社員.単価UP適用(基本に準拠) and M_単価時間設定.単価UP) の場合、単価1～4もUP
								apTanka(xIdx+1) = Ccur(xTmpTanka(xIdx)) * (1 + Ccur(apOuenSelfTankaSettei(TAN_TANKAUP0,0)))
							End If
						Else
							'単価が0の場合、UP金額を加算しない 
							If Cint(apstrTemp(COL_TANKAUPKBN,0)) = 1 Or (Cint(apstrTemp(COL_TANKAUPKBN,0)) = 0 And Cint(apOuenSelfTankaSettei(TAN_TOKUTANUP,0)) = 1) Then
								'M_社員.単価UP適用(適用する) or (M_社員.単価UP適用(基本に準拠) and M_単価時間設定.単価UP) の場合、単価1～4もUP
								If Ccur(apstrTemp(COL_TANKA1+xIdx,0)) <> 0 Then
									apTanka(xIdx+1) = Ccur(xTmpTanka(xIdx)) + Ccur(apOuenSelfTankaSettei(TAN_TANKAUP0,0))
								End If
							End If
						End If
								
						'単価1～4を取得
						If Ccur(xSumTanka) > 0 Then
							If apTanka(xIdx+1) = 0 Then
								'単価UP設定されていない場合
								apTanka(xIdx+1) = Ccur(xTmpTanka(xIdx))
							End If						
						Else
							'基本単価から算出する場合
							Select Case Ccur(apOuenSelfTankaSettei(TAN_UP1_KBN+xIdx,0)) 
							Case 1	'Up率
								'単価 = 基本単価 * (1+Up率)
								apTanka(xIdx+1) = ccur(xKihon) * (1 + Ccur(apOuenSelfTankaSettei(TAN_TANKAUP1+xIdx,0)))
							Case 0	'Up額
								'単価 = 基本単価 + Up額(単価が0の場合、UP金額を加算しない)
								If Ccur(xKihon) <> 0 Then
									apTanka(xIdx+1) = Ccur(xKihon) + Ccur(apOuenSelfTankaSettei(TAN_TANKAUP1+xIdx,0))
								End If
							End Select
						End If
						apTanka(xIdx) = apTanka(xIdx+1)
					Next
					
					'残業計算用
					If Cint(apTankaSettei(TAN_ZANUP_KBN,0)) = 1 Then
						apTanka(4) = Ccur(xKihon) * Ccur(apOuenSelfTankaSettei(TAN_ZANGYOAUP,0))
					Else
						If Ccur(xKihon) <> 0 Then
							apTanka(4) = Ccur(apOuenSelfTankaSettei(TAN_ZANGYOAUP,0))
						Else
							apTanka(4) = 0
						End If
					End If
				
					'応援元店舗(自店舗)情報で応援分の人件費計算
					If Not afGetOuenJinkenhi(xarrKinmuTime,xArrOuenTime,apTanka,apOuenSelfTankaSettei,apstrTemp(COL_TIMES,0), _
											agJinkenhiMarume,agHasuKbn,apJitudo,xKihon,xOuenSelfTenpoJinkenhi,xOuenSelfWorkTime,apOuenSelfZanTime) Then
						Call asDisplayMsg(99)
						Exit Function
					End If
				
					'給与区分が日給の場合、人件費＝日給
					If Cint(apstrTemp(COL_KYUYOKBN,0)) = 1 Then
						apOuenSelfTenpoJinkenhi = apJinkenhi
					Else
						apOuenSelfTenpoJinkenhi = Ccur(apOuenSelfTenpoJinkenhi) + Ccur(xOuenSelfTenpoJinkenhi)
					End If
					apOuenSelfWorkTime(1) = apOuenSelfWorkTime(1) + xOuenSelfWorkTime(1)
					apOuenSelfWorkTime(2) = apOuenSelfWorkTime(2) + xOuenSelfWorkTime(2)
					apOuenSelfWorkTime(3) = apOuenSelfWorkTime(3) + xOuenSelfWorkTime(3)
					apOuenSelfWorkTime(4) = apOuenSelfWorkTime(4) + xOuenSelfWorkTime(4)
				Else
					apOuenOtherTenpoJinkenhi = Clng(apOuenOtherTenpoJinkenhi) + 0
					apOuenOtherWorkTime(1) = apOuenOtherWorkTime(1) + 0
					apOuenOtherWorkTime(2) = apOuenOtherWorkTime(2) + 0
					apOuenOtherWorkTime(3) = apOuenOtherWorkTime(3) + 0
					apOuenOtherWorkTime(4) = apOuenOtherWorkTime(4) + 0
						
					apOuenSelfTenpoJinkenhi = Clng(apOuenSelfTenpoJinkenhi) + 0
					apOuenSelfWorkTime(1) = apOuenSelfWorkTime(1) + 0
					apOuenSelfWorkTime(2) = apOuenSelfWorkTime(2) + 0
					apOuenSelfWorkTime(3) = apOuenSelfWorkTime(3) + 0
					apOuenSelfWorkTime(4) = apOuenSelfWorkTime(4) + 0
				End If
			Next

			If Ccur(agcurWork(apIdx)) > 0 Then
				'応援他店舗残業時間
				If apOuenOtherWorkTime(1) < apOuenOtherZanTime(0) Then
					apOuenOtherZanTime(0) = apOuenOtherWorkTime(1)
				End If
				If apOuenOtherWorkTime(2) < apOuenOtherZanTime(1) Then
					apOuenOtherZanTime(1) = apOuenOtherWorkTime(2)
				End If
				If apOuenOtherWorkTime(3) < apOuenOtherZanTime(2) Then
					apOuenOtherZanTime(2) = apOuenOtherWorkTime(3)
				End If
				If apOuenOtherWorkTime(4) < apOuenOtherZanTime(3) Then
					apOuenOtherZanTime(3) = apOuenOtherWorkTime(4)
				End If
		
				'応援自店舗残業時間
				If apOuenSelfWorkTime(1) < apOuenSelfZanTime(0) Then
					apOuenSelfZanTime(0) = apOuenSelfWorkTime(1)
				End If
				If apOuenSelfWorkTime(2) < apOuenSelfZanTime(1) Then
					apOuenSelfZanTime(1) = apOuenSelfWorkTime(2)
				End If
				If apOuenSelfWorkTime(3) < apOuenSelfZanTime(2) Then
					apOuenSelfZanTime(2) = apOuenSelfWorkTime(3)
				End If
				If apOuenSelfWorkTime(4) < apOuenSelfZanTime(3) Then
					apOuenSelfZanTime(3) = apOuenSelfWorkTime(4)
				End If
			
				'応援他店舗深夜
				For xIdx = 0 To 3
					If Cint(apOuenTankaSettei(TAN_SINYA1+xIdx,0))=1 Then
						'深夜時間
						apOuenOtherShinyaTime = apOuenOtherShinyaTime + apOuenOtherWorkTime(xIdx+1)
						'深夜残業時間
						apOuenOtherShinyaZan = apOuenOtherShinyaZan + apOuenOtherZanTime(xIdx)
					End If
				Next
		
				'応援自店舗深夜
				For xIdx = 0 To 3
					If Cint(apOuenSelfTankaSettei(TAN_SINYA1+xIdx,0))=1 Then
						'深夜時間
						apOuenSelfShinyaTime = apOuenSelfShinyaTime + apOuenSelfWorkTime(xIdx+1)
						'深夜残業時間
						apOuenSelfShinyaZan = apOuenSelfShinyaZan + apOuenSelfZanTime(xIdx)
					End If
				Next
			
				'給与区分が日給の場合は人件費=日給/B_勤怠Fの実労働時間 * 応援時間
				If Cint(apstrTemp(COL_KYUYOKBN,0)) = 1 Then
					apOuenSelfTenpoJinkenhi = apOuenSelfTenpoJinkenhi / apJitudo * (apOuenSelfWorkTime(1) + apOuenSelfWorkTime(2) + apOuenSelfWorkTime(3) + apOuenSelfWorkTime(4))
					apOuenOtherTenpoJinkenhi = apOuenOtherTenpoJinkenhi / apJitudo * (apOuenOtherWorkTime(1) + apOuenOtherWorkTime(2) + apOuenOtherWorkTime(3) + apOuenOtherWorkTime(4))
					If agJinkenhiMarume = 0 Then
						apOuenSelfTenpoJinkenhi = cfRoundNumber(agHasuKbn,apOuenSelfTenpoJinkenhi)
						apOuenOtherTenpoJinkenhi = cfRoundNumber(agHasuKbn,apOuenOtherTenpoJinkenhi)
					End If
				End If
			Else
				'エラーデータの場合、すべて0
				apJinkenhi = 0
				apOuenSelfTenpoJinkenhi = 0
				apOuenOtherTenpoJinkenhi = 0
				For xIdx = 0 To 4
					apTankaTime(xIdx) = 0
					apOuenSelfWorkTime(xIdx) = 0
					apOuenOtherWorkTime(xIdx) = 0
					apZanTime(xIdx) = 0
				Next
				For xIdx = 0 To 3
					apOuenSelfZanTime(xIdx) = 0
					apOuenOtherZanTime(xIdx) = 0
				Next
				apSinyaTimes = 0
				apOuenSelfShinyaTime = 0
				apOuenOtherShinyaTime = 0	
			End If
			'B_勤怠人件費FのDELETE-INSERT
			If Not afUpDateKintaiJinkenhiF(apJinkenhi,apOuenSelfTenpoJinkenhi,apOuenOtherTenpoJinkenhi, _
											apTankaTime,apOuenSelfWorkTime,apOuenOtherWorkTime, _
											apZanTime,apOuenSelfZanTime,apOuenOtherZanTime, _
											apSinyaTimes,apOuenSelfShinyaTime,apOuenOtherShinyaTime,_
											apSinyaZanTimes,apOuenSelfShinyaZan,apOuenOtherShinyaZan, _
											aglngKigyoCd,aglngSyainCd(apIdx),agstrDate(apIdx)) Then
				objconn.rollbacktrans
				Call asDisplayMsg(99)
				Exit Function
			End If
		End If
		
		'早出時間
		apHayade = afGetHayade(apstrTemp(COL_TIME_STA,0),apstrTemp(COL_TIME_END,0),apstrTemp(COL_TIME_S_STA,0),trim(agstrSyukkin(apIdx)))
				
		'休憩時間
		apRestTimes(0) = afGetRestTimes(trim(agstrRest1S(apIdx)),trim(agstrRest1E(apIdx)))
		apRestTimes(1) = afGetRestTimes(trim(agstrRest2S(apIdx)),trim(agstrRest2E(apIdx)))
		apRestTimes(2) = afGetRestTimes(trim(agstrRest3S(apIdx)),trim(agstrRest3E(apIdx)))
				
		'B_勤怠Fが存在する場合
		if not IsNull(apstrTemp(COL_KINF,0)) then
		'ins-end Rev 5.3.9
							
		xStr = "UPDATE B_勤怠F SET " & _
			   "勤務区分 = " & Trim(agintKinmKbn(apIdx)) & "," & _
			   "出勤時間 = '" & Trim(agstrSyukkin(apIdx)) & "'," & _
			   "退勤時間 = '" & Trim(agstrTaisya(apIdx)) & "'," & _
			   "休憩1開始時間 = '" & Trim(agstrRest1S(apIdx)) & "'," & _
			   "休憩1終了時間 = '" & Trim(agstrRest1E(apIdx)) & "'," & _
			   "休憩2開始時間 = '" & Trim(agstrRest2S(apIdx)) & "'," & _
			   "休憩2終了時間 = '" & Trim(agstrRest2E(apIdx)) & "'," & _
			   "休憩3開始時間 = '" & Trim(agstrRest3S(apIdx)) & "'," & _
			   "休憩3終了時間 = '" & Trim(agstrRest3E(apIdx)) & "'," & _
			   "実労働時間 = " & apJitudo & ","

		If Request("hidJinkenhiTekiyou") = 1 And agblnOuenExistFlg Then
		xStr = xStr & "単価1時間 = " & Trim(apTankaTime(1)) - apOuenSelfWorkTime(1) + apOuenOtherWorkTime(1) & "," & _
			   "単価2時間 = " & Trim(apTankaTime(2)) - apOuenSelfWorkTime(2) +  apOuenOtherWorkTime(2) & "," & _
			   "単価3時間 = " & Trim(apTankaTime(3)) - apOuenSelfWorkTime(3) +  apOuenOtherWorkTime(3) & "," & _
			   "単価4時間 = " & Trim(apTankaTime(4)) - apOuenSelfWorkTime(4) +  apOuenOtherWorkTime(4) & "," & _
			   "休憩1時間 = " & apRestTimes(0) & "," & _
			   "休憩2時間 = " & apRestTimes(1) & "," & _
			   "休憩3時間 = " & apRestTimes(2) & "," & _
			   "残業時間 = " & apZanTimes & "," & _
			   "単価1残業時間 = " & apZanTime(1) - apOuenSelfZanTime(0) + apOuenOtherZanTime(0) & "," & _
			   "単価2残業時間 = " & apZanTime(2) - apOuenSelfZanTime(1) + apOuenOtherZanTime(1) & "," & _
			   "単価3残業時間 = " & apZanTime(3) - apOuenSelfZanTime(2) + apOuenOtherZanTime(2) & "," & _
			   "単価4残業時間 = " & apZanTime(4) - apOuenSelfZanTime(3) + apOuenOtherZanTime(3) & "," & _
			   "深夜時間 = " & apSinyaTimes - apOuenSelfShinyaTime + apOuenOtherShinyaTime & "," & _
			   "深夜残業時間 = " & apSinyaZanTimes - apOuenSelfShinyaZan + apOuenOtherShinyaZan & "," & _
			   "早出時間 = " & apHayade & "," & _
			   "人件費 = " & apJinkenhi - apOuenSelfTenpoJinkenhi + apOuenOtherTenpoJinkenhi & "," & _
			   "ｶｳﾝﾄ1 = " & Trim(agstrCnt1(apIdx)) & "," & _
			   "ｶｳﾝﾄ2 = " & Trim(agstrCnt2(apIdx)) & "," & _
			   "ｶｳﾝﾄ3 = " & Trim(agstrCnt3(apIdx)) & "," & _
			   "店舗CD = " & apstrTemp(COL_TENP_CD,0) & "," & _
			   "部署CD = " & apstrTemp(COL_BUSYO_CD,0) & "," & _
			   "ﾕｰｻﾞID = '" & agstrUserId & "'," & _
			   "更新日付 = '" & cfSetDatetime & "'"
		Else
		xStr = xStr & "単価1時間 = " & Trim(agcurTan1(apIdx)) & "," & _
			   "単価2時間 = " & Trim(agcurTan2(apIdx)) & "," & _
			   "単価3時間 = " & Trim(agcurTan3(apIdx)) & "," & _
			   "単価4時間 = " & Trim(agcurTan4(apIdx)) & "," & _
			   "休憩1時間 = " & apRestTimes(0) & "," & _
			   "休憩2時間 = " & apRestTimes(1) & "," & _
			   "休憩3時間 = " & apRestTimes(2) & "," & _
			   "ﾕｰｻﾞID = '" & agstrUserId & "'," & _
			   "更新日付 = '" & cfSetDatetime & "' "
		xStr = xStr & ",残業時間 = " & apZanTimes & _
				",単価1残業時間 = " & apZanTime(1) & _
				",単価2残業時間 = " & apZanTime(2) & _
				",単価3残業時間 = " & apZanTime(3) & _
				",単価4残業時間 = " & apZanTime(4) & _
				",深夜時間 = " & apSinyaTimes & _
				",深夜残業時間 = " & apSinyaZanTimes & _
				",早出時間 = " & apHayade & _
				",人件費 = " & apJinkenhi & _
				",ｶｳﾝﾄ1 = " & Trim(agstrCnt1(apIdx)) & _
				",ｶｳﾝﾄ2 = " & Trim(agstrCnt2(apIdx)) & _
				",ｶｳﾝﾄ3 = " & Trim(agstrCnt3(apIdx)) & _
				",店舗CD = " & apstrTemp(COL_TENP_CD,0) & _
				",部署CD = " & apstrTemp(COL_BUSYO_CD,0)
		'ins-end Rev 5.3.9	    
		End If

		xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " " & _
		       "AND 社員CD = " & Trim(aglngSyainCd(apIdx)) & " " & _
		       "AND 年月日 = '" & Trim(agstrDate(apIdx)) & "'"

		'B_勤怠Fが存在しない場合
		else    
			
		'登録
		xStr = "INSERT INTO B_勤怠F (" & _
			   "企業CD,社員CD,年月日,店舗CD,部署CD,勤務区分,出勤時間,退勤時間," & _
			   "休憩1開始時間,休憩1終了時間,休憩2開始時間,休憩2終了時間,休憩3開始時間,休憩3終了時間," & _
			   "実労働時間,単価1時間,単価2時間,単価3時間,単価4時間,休憩1時間,休憩2時間,休憩3時間,入力店舗CD," & _
			   "ﾕｰｻﾞID,更新日付"

		'ins-sta Rev 5.3.9 by nishimura
		xStr = xStr & ",残業時間,単価1残業時間,単価2残業時間,単価3残業時間,単価4残業時間,深夜時間,深夜残業時間,早出時間,人件費,ｶｳﾝﾄ1,ｶｳﾝﾄ2,ｶｳﾝﾄ3 "
				

		If Request("hidJinkenhiTekiyou") = 1 And agblnOuenExistFlg Then
		xStr = xStr & ") VALUES (" & _
			   aglngKigyoCd & "," & Trim(aglngSyainCd(apIdx)) & ",'" & Trim(agstrDate(apIdx)) & "'," & _
			   Trim(aglngTenpoCd(apIdx)) & "," & Trim(aglngBusyoCd(apIdx)) & "," & _
			   Trim(agintKinmKbn(apIdx)) & ",'" & Trim(agstrSyukkin(apIdx)) & "','" & Trim(agstrTaisya(apIdx)) & "','" & _
			   Trim(agstrRest1S(apIdx)) & "','" & Trim(agstrRest1E(apIdx)) & "','" & _
			   Trim(agstrRest2S(apIdx)) & "','" & Trim(agstrRest2E(apIdx)) & "','" & _
			   Trim(agstrRest3S(apIdx)) & "','" & Trim(agstrRest3E(apIdx)) & "'," & _
			   apJitudo & "," & Trim(agcurTan1(apIdx)) - apOuenSelfTankaTime(1) +  apOuenOtherTankaTime(1) & "," & _
			   Trim(agcurTan2(apIdx)) - apOuenSelfTankaTime(2) +  apOuenOtherTankaTime(2) & "," & _
			   Trim(agcurTan3(apIdx)) - apOuenSelfTankaTime(3) +  apOuenOtherTankaTime(3) & "," & _
			   Trim(agcurTan4(apIdx)) - apOuenSelfTankaTime(4) +  apOuenOtherTankaTime(4) & "," & _
			   apRestTimes(0) & "," & apRestTimes(1) & "," & apRestTimes(2) & "," & aglngInTenpoCd & ",'" & _
			   agstrUserId & "','" & cfSetDatetime & "'," & apZanTimes & "," & _
			   apZanTime(1) - apOuenSelfZanTime(0) + apOuenOtherZanTime(0) & "," & _
			   apZanTime(2) - apOuenSelfZanTime(1) + apOuenOtherZanTime(1) & "," & _
			   apZanTime(3) - apOuenSelfZanTime(2) + apOuenOtherZanTime(2) & "," & _
			   apZanTime(4) - apOuenSelfZanTime(3) + apOuenOtherZanTime(3) & "," & _
			   apSinyaTimes - apOuenSelfShinyaTime + apOuenOtherShinyaTime & "," & _ 
			   apSinyaZanTimes - apOuenSelfShinyaZan + apOuenOtherShinyaZan & "," & _
			   apHayade & "," & apJinkenhi - apOuenSelfTenpoJinkenhi + apOuenOtherTenpoJinkenhi & "," & _
			   Trim(agstrCnt1(apIdx)) & "," & Trim(agstrCnt2(apIdx)) & "," & Trim(agstrCnt3(apIdx))
		Else
		xStr = xStr & ") VALUES (" & _
			   aglngKigyoCd & "," & Trim(aglngSyainCd(apIdx)) & ",'" & Trim(agstrDate(apIdx)) & "'," & _
			   Trim(aglngTenpoCd(apIdx)) & "," & Trim(aglngBusyoCd(apIdx)) & "," & _
			   Trim(agintKinmKbn(apIdx)) & ",'" & Trim(agstrSyukkin(apIdx)) & "','" & Trim(agstrTaisya(apIdx)) & "','" & _
			   Trim(agstrRest1S(apIdx)) & "','" & Trim(agstrRest1E(apIdx)) & "','" & _
			   Trim(agstrRest2S(apIdx)) & "','" & Trim(agstrRest2E(apIdx)) & "','" & _
			   Trim(agstrRest3S(apIdx)) & "','" & Trim(agstrRest3E(apIdx)) & "'," & _
			   apJitudo & "," & Trim(agcurTan1(apIdx)) & "," & Trim(agcurTan2(apIdx)) & "," & _
			   Trim(agcurTan3(apIdx)) & "," & Trim(agcurTan4(apIdx)) & "," & apRestTimes(0) & "," & _
			   apRestTimes(1) & "," & apRestTimes(2) & "," & aglngInTenpoCd & ",'" & _
			   agstrUserId & "','" & cfSetDatetime & "'"
		xStr = xStr & "," & apZanTimes & "," _
				& apZanTime(1) & "," & apZanTime(2) & "," & apZanTime(3) & "," & apZanTime(4) & "," _
				& apSinyaTimes & "," & apSinyaZanTimes & "," & apHayade & _
				"," & apJinkenhi & "," & Trim(agstrCnt1(apIdx)) & "," & Trim(agstrCnt2(apIdx)) & "," & Trim(agstrCnt3(apIdx))
		End If
		xStr = xStr & ")"
		end if
				
	case SQL_DATA_NONE			'社員マスタが削除された場合
		call asDisplayMsg(6)
		exit function			
	case else
		call csOutputLogTxt(err.number, "afUpdate(update.asp):" & err.Description & "【SQL】:" & xStr, "Error", "gbf050")
		call asDisplayMsg(99)
		exit function
	end select
	
	objConn.EXECUTE xStr,xRecCount

	'HTML作成
	if err<>0 then
		'ﾛｸﾞ出力
		call csOutputLogTxt(err.number, "afUpdate(update.asp):" & err.Description & "【SQL】:" & xStr, "Error", "gbf050")
		call asDisplayMsg(99)
		exit function
'add sta Rev 10.10.6
	else
		call csInsLog(1,xStr,xRecCount,ERR.NUMBER,ERR.DESCRIPTION,false)
'add end Rev 10.10.6
	end if
	
	'--------------------------------------------
	'----- ﾌﾟﾛｼｰｼﾞｬ[PB_勤怠ｻﾌﾞ更新]を起動 -------
	'--------------------------------------------
	If Not afExecuteProcedure(aglngKigyoCd,Trim(aglngSyainCd(apIdx)),Trim(agstrDate(apIdx))) Then Exit Function

	
	'変数ｾｯﾄ(配列の添え字をずらす)
	for xCol = 0 to 3
		apTanka2(xCol) = apTanka(xCol+1)
		apTankaStaTime2(xCol) = apTankaSettei(TAN_TANTIME1+xCol,xSelRow)
	next
	apTanka2(4) = apZanTanka
	
	If Request("hidJinkenhiTekiyou") = 1 And agblnOuenExistFlg Then
		'xArrOuenTankaTime(0) = apOuenTankaSettei(0,0)
		'xArrOuenTankaTime(1) = apOuenTankaSettei(1,0)
		'xArrOuenTankaTime(2) = apOuenTankaSettei(2,0)
		'xArrOuenTankaTime(3) = apOuenTankaSettei(3,0)
		'B_応援F再計算
		If Not afOenSet(apIdx,apstrTemp(COL_OEN_KBN,0),apOuenUpdTanka,apOuenUpdTankaTime,apstrTemp(COL_TIMES,0),apJinkenhi,Cint(apstrTemp(COL_KYUYOKBN,0))) Then
			Exit function
		End If	
	Else
		'B_応援F再計算
		if afOenSet(apIdx,apstrTemp(COL_OEN_KBN,0),apTanka2,apTankaStaTime2,apstrTemp(COL_TIMES,0),apJinkenhi,Cint(apstrTemp(COL_KYUYOKBN,0))) = false then
			exit function
		end if
	End If

  'Rev 10.11.21 sta
	'B_勤怠修正Fへの更新処理
	if not afChkKintaiSyuseiF(apIdx) then 
		exit function
	end if				
  'Rev 10.11.21 end
	
	afUpdate = true	'戻値設定

end function

function afOenSet(apIdx,inOenKbn,inTanka(),inTankaStaTime(),inKihonKinmu,vJinkenhi,vKyuyoKbn)
'************************************************************************
'*  関数名　　: afOenSet
'*  版数　　　: 001
'*  機能概要　: B_応援F再計算
'*  引数　　　: apIdx:画面行
'*      　　　: inOenKbn:応援区分
'*      　　　: inTanka(0～4)
'*            : ･･･0:単価1,1:単価2
'*            :    2:単価3,3:単価4
'*            :    4:残業単価
'*      　　　: inTankaStaTime(0～3)
'*            : ･･･0:単価1開始時間,1:単価2開始時間
'*            :    2:単価3開始時間,3:単価4開始時間
'*            : inKihonKinmu:基本勤務時間
'*            : vJinkenhi:人件費
'*            : vKyuyoKbn:給与区分
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: 2005/03/31 Ver 001 版数を001とする by nishimura
'*　　　　　　: 2010/10/06 Rev 10.10.6 L_ﾛｸﾞの追加　by 神田
'************************************************************************
Dim xStr
Dim apintTemp
Dim apstrTemp()
Dim apintRecCont
Dim xIdx
Dim xIdx2
Dim xErrFlg			'エラー
Dim xJitudo			'実働時間
Dim xTanTimes(4)	'単価時間(1～4)
Dim xZanTimes		'残業時間
Dim xJinkenhi		'人件費
Dim xTime(7)		
Dim xTime_ST(1)
Dim dateStart       '出勤時間
Dim dateEnd         '退勤時間
Dim dateOenS        '応援開始時間
Dim dateOenE        '応援終了時間
Dim xOtherTanka(4)	'
Dim xOtherTanTimes(3)
Dim xIdy

on error resume next

	afOenSet = false
	
	'--------------------------------------------------
	'B_応援Fから対象データ抽出
	'--------------------------------------------------
	xStr = "SELECT 応援開始時間,応援終了時間 "		
	xStr = xStr & "FROM B_応援F "
	xStr = xStr & "WHERE B_応援F.企業CD = " & aglngKigyoCd
	xStr = xStr & " AND B_応援F.社員CD =" & Trim(aglngSyainCd(apIdx))
	xStr = xStr & " AND B_応援F.年月日 = '" & Trim(agstrDate(apIdx)) & "'"
	xStr = xStr & " ORDER BY 応援開始時間"
	
	'データ存在チェック
	select case cfMkArraySearchData(xStr,apintTemp,apstrTemp,false)
	
	'対象データ有り
	case SQL_SUCCESS
		
		For xIdx = 0 to apintTemp - 1

			'--------------------------------------------------
			'応援データの妥当性チェック
			'--------------------------------------------------
			'時間を日付型に変換
			xErrFlg = false
			'(出勤時間)
			dateStart = Cdate(DatePart("yyyy", Now) & "/" & DatePart("m", Now) & "/" & DatePart("d", Now) & " " & Trim(agstrSyukkin(apIdx)))    
			'(退勤時間)
			dateEnd = Cdate(DatePart("yyyy", dateStart) & "/" & DatePart("m", dateStart) & "/" & DatePart("d", dateStart) & " " & Trim(agstrTaisya(apIdx)))
			If Trim(agstrSyukkin(apIdx)) < Trim(agstrTaisya(apIdx)) Then
			Else
			    '日付を跨ぐ場合+1日
			    dateEnd = DateAdd("d", 1, dateEnd)
			End If			
			'(応援開始時間)
            dateOenS = Cdate(DatePart("yyyy", dateStart) & "/" & DatePart("m", dateStart) & "/" & DatePart("d", dateStart) & " " & apstrTemp(COL_OEN_S,xIdx))
            If Trim(agstrSyukkin(apIdx)) <= apstrTemp(COL_OEN_S,xIdx) And apstrTemp(COL_OEN_S,xIdx) < "24:00" Then
            Else
                '日付を跨ぐ場合+1日
                dateOenS = DateAdd("d", 1, dateOenS)
            End If
			'(応援終了時間)
			dateOenE = Cdate(DatePart("yyyy", dateOenS) & "/" & DatePart("m", dateOenS) & "/" & DatePart("d", dateOenS) & " " & apstrTemp(COL_OEN_E,xIdx))
			If apstrTemp(COL_OEN_S,xIdx) < apstrTemp(COL_OEN_E,xIdx) Then
			Else
			    '日付を跨ぐ場合+1日
			    dateOenE = DateAdd("d", 1, dateOenE)
			End If			
			
			'出勤時間～退勤時間に応援時間が含まれていない時エラー
			if dateStart <= dateOenS and dateOenE <= dateEnd then
			else
				xErrFlg = true
			end if

			'--------------------------------------------------
			'実労働時間・単価1～4時間・残業時間・人件費の再計算
			'--------------------------------------------------
			'変数の初期化
			xJitudo = 0
			xZanTimes = 0
			xJinkenhi = 0
			for xIdx2 = 0 to 4
				xTanTimes(xIdx2) = 0
			next 
			
			'エラーデータ以外の時、
			if xErrFlg = false and ccur(agcurWork(apIdx)) > 0 then
				'変数ｾｯﾄ
				xTime(0) = apstrTemp(COL_OEN_S,xIdx)			'応援開始時間
				xTime(1) = apstrTemp(COL_OEN_E,xIdx)			'応援終了時間
				xTime(2) = Trim(agstrRest1S(apIdx))				'休憩開始時間1
				xTime(3) = Trim(agstrRest1E(apIdx))				'休憩終了時間1
				xTime(4) = Trim(agstrRest2S(apIdx))				'休憩開始時間2
				xTime(5) = Trim(agstrRest2E(apIdx))				'休憩終了時間2
				xTime(6) = Trim(agstrRest3S(apIdx))				'休憩開始時間3
				xTime(7) = Trim(agstrRest3E(apIdx))				'休憩終了時間3
				xTime_ST(0) = Trim(agstrSyukkin(apIdx))			'出勤時間
				xTime_ST(1) = Trim(agstrTaisya(apIdx))			'退勤時間				
				
				
				If Request("hidJinkenhiTekiyou") = 1 And agblnOuenExistFlg Then
					'単価金額設定
					For xIdy = 0 To Ubound(inTanka,2)
						If xTime(0) = inTanka(5,xIdy) Then
							xOtherTanka(0) = inTanka(0,xIdy)
							xOtherTanka(1) = inTanka(1,xIdy)
							xOtherTanka(2) = inTanka(2,xIdy)
							xOtherTanka(3) = inTanka(3,xIdy)
							xOtherTanka(4) = inTanka(4,xIdy)
							Exit For
						End If
					Next
					'単価時間設定
					For xIdy = 0 To Ubound(inTankaStaTime,2)
						If xTime(0) = inTankaStaTime(4,xIdy) Then
							xOtherTanTimes(0) = inTankaStaTime(0,xIdy)
							xOtherTanTimes(1) = inTankaStaTime(1,xIdy)
							xOtherTanTimes(2) = inTankaStaTime(2,xIdy)
							xOtherTanTimes(3) = inTankaStaTime(3,xIdy)
							Exit For
						End If
					Next
					'実労働時間・単価1～4時間・残業時間・人件費の再計算
					If cfGetJinkenhi(xTime_ST,xTime,xOtherTanka,xOtherTanTimes,inKihonKinmu,agJinkenhiMarume,agHasuKbn,xJinkenhi,xZanTimes,xTanTimes) Then 
						Call asDisplayMsg(98)
						Exit Function
					End If
				Else
					'実労働時間・単価1～4時間・残業時間・人件費の再計算
					if cfGetJinkenhi(xTime_ST,xTime,inTanka,inTankaStaTime,inKihonKinmu,agJinkenhiMarume,agHasuKbn,xJinkenhi,xZanTimes,xTanTimes) then 
						call asDisplayMsg(98)
						exit function
					end if
				End If
				for xIdx2 = 0 to 3
					xJitudo = xJitudo + xTanTimes(xIdx2+1)
				next 
				
				'給与区分が日給の場合、人件費 / B_勤怠Fの実労働時間 * 応援時間
				If vKyuyoKbn = 1 Then
					xJinkenhi = vJinkenhi / apJitudo * xJitudo
					If agJinkenhiMarume = 0 Then
						xJinkenhi = cfRoundNumber(agHasuKbn,xJinkenhi)
					End If
				End If
			end if
			
			'--------------------------------------------------
			'B_応援F更新
			'--------------------------------------------------
			xStr = "UPDATE B_応援F SET"
			xStr = xStr & " 実労働時間 = " & xJitudo
			xStr = xStr & ",残業時間 = " & xZanTimes
			xStr = xStr & ",人件費=" & xJinkenhi
			for xIdx2 = 0 to 3
				xStr = xStr & ",単価" & xIdx2 + 1 & "時間 = " & xTanTimes(xIdx2+1)
			next 
			xStr = xStr & ",ﾕｰｻﾞID = '" & agstrUserId & "'"
			xStr = xStr & ",更新日付 = '" & cfSetDatetime & "' "
			
			xStr = xStr & " WHERE"
			xStr = xStr & " 企業CD = " & aglngKigyoCd 
			xStr = xStr & " AND 社員CD = " & Trim(aglngSyainCd(apIdx))
			xStr = xStr & " AND 年月日 = '" & Trim(agstrDate(apIdx)) & "'"
			xStr = xStr & " AND 応援開始時間 = '" & apstrTemp(COL_OEN_S,xIdx) & "'"
			
			'SQL実行
			objConn.EXECUTE xStr,apintRecCont

			'HTML作成
			if err<>0 then
				'ﾛｸﾞ出力
				call csOutputLogTxt(err.number, "afOenSet(update.asp):" & err.Description & "【SQL】:" & xStr, "Error", "gbf050")
				call asDisplayMsg(99)
				exit function
'add sta Rev 10.10.6
			else
				call csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,false)
'add end Rev 10.10.6
			end if
			
		next
		
	'対象データ無し
	case SQL_DATA_NONE			
		
	case else
		call csOutputLogTxt(err.number, "afOenSet(update.asp):" & err.Description & "【SQL】:" & xStr, "Error", "gbf050")
		call asDisplayMsg(99)
		exit function
	end select
	
	afOenSet = true
	
end function

Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/08/09 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "正常に更新されました"
	case 2
		apstrMsg = "勤怠基本マスタが削除されています"
	case 3
		apstrMsg = "社員は勤怠締日『" & agstrGetudoEDay & "』以前のデータは入力できません"
	case 4
		apstrMsg = "パート･アルバイトは勤怠締日『" & agstrGetudoEDayPA & "』以前のデータは入力できません"
	case 5
		apstrMsg = "勤怠締日『" & agstrGetudoEDay & "』以前のデータは入力できません"
		
	'ins-sta Rev 5.3.9 by nishimura
	case 6
		apstrMsg = "社員マスタが削除されています"
	case 7
		apstrMsg = "更新データがありません"
	case 98
		apstrMsg = "応援データの再計算でエラーが発生しました"
	'ins-end Rev 5.3.9
	
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select

%>
<body onload="frmCommand.submit();">
	<table width=100% height=100%>
	<form action="command.asp" method="post" name="frmCommand" target="fraCommand"></form>
	<tr><td align=center valign=center>
		<strong><font color="red"><%=apstrMsg%></font></strong>
	</td></tr></table>
</body>

</html>
<%
end sub

sub asGetTankaJikan(inGyo,inIdx,outTimes)
'************************************************************************
'*  関数名　　: asGetTankaJikan 
'*  版数　　　: 001
'*  機能概要　: 前画面から引き継がれた単価時間設定内容を戻す
'*  引数　　　: inGyo:処理行,inIdx:単価時間ｲﾝﾃﾞｯｸｽ
'*  戻り値　　: outTimes:時間数
'*  備考　　　:
'*  更新履歴　: 2005/03/09 Ver 001 版数を001とする  by nishimura
'*  更新履歴　: 2007/02/14 Ver 002 無駄な部分削除  by 山村
'************************************************************************
	
	
	select case inIdx
	case 1
		outTimes = Trim(agcurTan1(inGyo))			'単価時間1
	case 2
		outTimes = Trim(agcurTan2(inGyo))			'単価時間2
	case 3
		outTimes = Trim(agcurTan3(inGyo))			'単価時間3
	case 4
		outTimes = Trim(agcurTan4(inGyo))			'単価時間4
	case else
		outTimes = 0
	end select
	
end sub

function afGetHayade(inTimeKaisi,inTimeSyuryo,inTimeSKaisi,inTimeSyukin)
'************************************************************************
'*  関数名　　: afGetHayade 
'*  版数　　　: 001
'*  機能概要　: 早出時間取得
'*  引数　　　: inTimeKaisi:基本開始時間,inTimeSyuryo:基本終了時間
'*      　　　: inTimeSKaisi:シフト開始時間,inTimeSyukin:出勤時間
'*  戻り値　　: 早出時間
'*  備考　　　:
'*  更新履歴　: 2005/03/09 Ver 001 版数を001とする  by nishimura
'************************************************************************
Dim xHayadeTimes 
Dim xKaisi

	xHayadeTimes = 0
	
	'開始時間ｾｯﾄ
	if IsNull(inTimeSKaisi) = True or inTimeSKaisi = "" then
		'基本勤務時間が24ｈの場合、早出を計算しない
		if inTimeKaisi = inTimeSyuryo then
			afGetHayade = xHayadeTimes
			exit function
		end if
		xKaisi = inTimeKaisi
	else
		'シフト開始時間ｾｯﾄ
		xKaisi = inTimeSKaisi
	end if
	
	if inTimeSyukin = "" or xKaisi = "" then
		afGetHayade = xHayadeTimes
		exit function
	end if
	
	'日付切替時刻 < 開始時間
	if agDate_Sta < xKaisi then	
		if agDate_Sta <= inTimeSyukin and inTimeSyukin < xKaisi then
			xHayadeTimes = cfGetTimes(inTimeSyukin,xKaisi)
		end if		
	'日付切替時刻 > 開始時間
	elseif agDate_Sta > xKaisi then
		
		if agDate_Sta <= inTimeSyukin then
			xHayadeTimes = cfGetTimes(inTimeSyukin,"24:00")
			xHayadeTimes = xHayadeTimes + cfGetTimes("00:00",xKaisi)
		elseif inTimeSyukin < xKaisi then
			xHayadeTimes = cfGetTimes(inTimeSyukin,xKaisi)
		end if
		
	end if
	
	afGetHayade = xHayadeTimes
	
end function

function afGetRestTimes(inTimeFr,inTimeTo)
'************************************************************************
'*  関数名　　: afGetRestTimes 
'*  版数　　　: 001
'*  機能概要　: 休憩時間取得
'*  引数　　　: inTimeFr:休憩開始時間,inTimeTo:休憩終了時間
'*  戻り値　　: 早出時間
'*  備考　　　:
'*  更新履歴　: 2005/03/09 Ver 001 版数を001とする  by nishimura
'************************************************************************
Dim xRestTimes
Dim xKaisi

	xRestTimes = 0

	if trim(inTimeFr) = "" or trim(inTimeTo) = "" then
		afGetRestTimes = xRestTimes
		exit function
	end if
	
	'日跨ぎ
	if inTimeFr > inTimeTo then
		xRestTimes = cfGetTimes(inTimeFr,"24:00")
		xRestTimes = xRestTimes + cfGetTimes("00:00",inTimeTo)
	else
		xRestTimes = cfGetTimes(inTimeFr,inTimeTo)
	end if
	
	afGetRestTimes = xRestTimes
	
end function


Function afChkKintaiSyuseiF(apIdx)
'************************************************************************
'*  関数名　　: afUpdateKintaiSyuseiF
'*  版数　　　: 001
'*  機能概要　: B_勤怠修正Fへの更新チェック処理
'*  引数　　　: apIdx
'*  戻り値　　: True or False
'*  備考　　　:
'*  更新履歴　: 2010/11/22 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim xSql
Dim xKihonData()	'勤怠基本データ
Dim xKihonCnt
Dim xDakokuData()	'打刻データ
Dim xDakokuCnt		
Dim i
Dim xInputData(7)	'入力データ
Dim xRndKbn(1, 7)	'丸め区分((0,*):丸め単位 (1,*):丸め区分[0:切上,1:切捨])
Dim xMarume
Dim xUpdFlg1
Dim xUpdFlg2

	afChkKintaiSyuseiF = false
	
	'M_勤怠基本のデータ取得
	xSql = ""
	xSql = xSql & " SELECT 出勤時間, 休憩時間"
	xSql = xSql & " FROM M_勤怠基本"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	select case cfMkArraySearchData(xSql, xKihonCnt, xKihonData, false)
	case SQL_NG,SQL_DATA_NONE,SQL_DATA_DEL
		'データ取得エラー
		call asDisplayMsg(99)
		exit function
	case SQL_SUCCESS
	    xRndKbn(0, 0) = CInt(xKihonData(0, 0))  '出勤
		xRndKbn(1, 0) = 0						'切上げ
		xRndKbn(0, 1) = CInt(xKihonData(0, 0))  '退勤
		xRndKbn(1, 1) = 1                       '切捨て
	    xRndKbn(0, 2) = CInt(xKihonData(1, 0))  '休憩1開始
		xRndKbn(1, 2) = 1                       '切捨て
	    xRndKbn(0, 3) = CInt(xKihonData(1, 0))  '休憩1終了
		xRndKbn(1, 3) = 0                       '切上げ
	    xRndKbn(0, 4) = CInt(xKihonData(1, 0))  '休憩2開始
		xRndKbn(1, 4) = 1                       '切捨て
	    xRndKbn(0, 5) = CInt(xKihonData(1, 0))  '休憩2終了
		xRndKbn(1, 5) = 0                       '切上げ	
	    xRndKbn(0, 6) = CInt(xKihonData(1, 0))  '休憩3開始
		xRndKbn(1, 6) = 1                       '切捨て
		xRndKbn(0, 7) = CInt(xKihonData(1, 0))  '休憩3終了
		xRndKbn(1, 7) = 0                       '切上げ
	end select
			
	'B_勤怠Fの該当日付社員のデータ取得
	xSql = ""
	xSql = xSql & " SELECT ISNULL(打刻出勤時間,''), ISNULL(打刻退勤時間,'')"
	xSql = xSql & ", ISNULL(打刻休憩1開始時間,''), ISNULL(打刻休憩1終了時間,'')"
	xSql = xSql & ", ISNULL(打刻休憩2開始時間,''), ISNULL(打刻休憩2終了時間,'')"
	xSql = xSql & ", ISNULL(打刻休憩3開始時間,''), ISNULL(打刻休憩3終了時間,'')"
	xSql = xSql & " FROM B_勤怠F"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql & "   AND 社員CD = " & Trim(aglngSyainCd(apIdx))
	xSql = xSql & "   AND 年月日 = '" & Trim(agstrDate(apIdx)) & "'"

	select case cfMkArraySearchData(xSql,xDakokuCnt,xDakokuData,false)
	case SQL_NG
		'データ取得エラー
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無しの場合、無条件にB_勤怠修正FにInsert
		if not afUpdateKintaiSyuseiF(0, apIdx) then
			exit function
		end if
		afChkKintaiSyuseiF = true
		exit function
	end select

	'入力データを配列にセット
	xInputData(0) = Trim(agstrSyukkin(apIdx))
	xInputData(1) = Trim(agstrTaisya(apIdx))
	xInputData(2) = Trim(agstrRest1S(apIdx))
	xInputData(3) = Trim(agstrRest1E(apIdx))
	xInputData(4) = Trim(agstrRest2S(apIdx))
	xInputData(5) = Trim(agstrRest2E(apIdx))
	xInputData(6) = Trim(agstrRest3S(apIdx))
	xInputData(7) = Trim(agstrRest3E(apIdx))

	'B_勤怠Fにﾃﾞｰﾀが存在する場合
	xUpdFlg1 = 0
	xUpdFlg2 = 0
	for i = 0 to 7		
		'打刻時間の丸め処理
		xMarume = cfRoundTime(right(xDakokuData(i, 0),5), xRndKbn(0, i), xRndKbn(1, i))
		'打刻時間と入力時間のチェック処理
		call cfChangeTime(xMarume, xInputData(i),xUpdFlg1,xUpdFlg2)
	next
	
	'チェック結果をB_勤怠修正FにInsert		
	if not afUpdateKintaiSyuseiF(xUpdFlg1, xUpdFlg2, apIdx) then
		exit function
	end if	
	
	afChkKintaiSyuseiF = true
	
End Function

Function afUpdateKintaiSyuseiF(UpdFlg1, UpdFlg2, apIdx)
'************************************************************************
'*  関数名　　: afUpdateKintaiSyuseiF
'*  版数　　　: 001
'*  機能概要　: B_勤怠修正Fへの更新処理
'*  引数　　　: 
'*  戻り値　　: True or False
'*  備考　　　:
'*  更新履歴　: 2010/11/22 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim xSql
Dim xRecCount

	afUpdateKintaiSyuseiF = false

	'同ｷｰﾃﾞｰﾀを削除
	xSql = ""
	xSql = xSql & " DELETE FROM B_勤怠修正F"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql & "   AND 社員CD = " & Trim(aglngSyainCd(apIdx))
	xSql = xSql & "   AND 年月日 = '" & Trim(agstrDate(apIdx)) & "'"
	'Delete処理
	objConn.execute xSql, xRecCount
	if err<>0 then
		'ﾛｸﾞ出力
		call csOutputLogTxt(err.number, "afUpdateKintaiSyuseiF(update.asp):" & err.Description & "【SQL】:" & xStr, "Error", "gbf050")
		call asDisplayMsg(99)
		exit function
	end if
	
	'更新ﾃﾞｰﾀを登録
	xSql = ""
	xSql = xSql & " INSERT INTO B_勤怠修正F ("
	xSql = xSql & " 企業CD, 社員CD, 年月日, 修正ﾌﾗｸﾞ, 打刻なしﾌﾗｸﾞ, ﾕｰｻﾞID, 更新日付)"
	xSql = xSql & " VALUES ("
	xSql = xSql & "" & aglngKigyoCd
	xSql = xSql & ", " & Trim(aglngSyainCd(apIdx))
	xSql = xSql & ", '" & Trim(agstrDate(apIdx)) & "'"
	xSql = xSql & ", " & UpdFlg1
	xSql = xSql & ", " & UpdFlg2
	xSql = xSql & ", '" & agstrUserId & "'"
	xSql = xSql & ", '" & cfSetDatetime & "')"
	'Inset処理
	objConn.execute xSql, xRecCount
	if err<>0 then
		'ﾛｸﾞ出力
		call csOutputLogTxt(err.number, "afUpdateKintaiSyuseiF(update.asp):" & err.Description & "【SQL】:" & xStr, "Error", "gbf050")
		call asDisplayMsg(99)
		exit function
	end if
	
	afUpdateKintaiSyuseiF = true
	
End Function

%>

<%
Function afExecuteProcedure(vKigyoCd, vShainCd, vNengapi)
'************************************************************************
'*  関数名　　: Function afExecuteProcedure
'*  版数　　　: 001
'*  機能概要　: ﾌﾟﾛｼｰｼﾞｬ[PB_勤怠ｻﾌﾞ更新]を起動
'*  引数　　　: vKigyoCd  : 企業CD
'*  　　　　　: vShainCd  : 社員CD
'*  　　　　　: vNengappi ; 年月日
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2010/05/17 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xObjCommand	'ｺﾏﾝﾄﾞ
Dim xErrCd		'ｴﾗｰCD

On Error Resume Next

	afExecuteProcedure = False

	'ｵﾌﾞｼﾞｪｸﾄ生成
	Set xObjCommand = Server.CreateObject ("ADODB.Command")
	
	'PB_勤怠ｻﾌﾞ更新
	With xObjCommand
		'ｺﾈｸﾄ
		Set .ActiveConnection = objConn
		'TimeOut時間の設定
		.CommandTimeout = SQL_TIMEOUT
		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
		.CommandType = 4
		'ｽﾄｱﾄﾞ名設定	
		.CommandText = "PB_勤怠ｻﾌﾞ更新"
		'ﾊﾟﾗﾒｰﾀ設定
		.Parameters.Append .CreateParameter("Return_Value",3,4)					'結果戻り値
		.Parameters.Append .CreateParameter("KigyoCd",3,1,8,Clng(vKigyoCd))		'企業CD
		.Parameters.Append .CreateParameter("ShainCd",3,1,8,Clng(vShainCd))		'社員CD
		.Parameters.Append .CreateParameter("Nengapi",200,1,10,vNengapi)		'年月日
		.Parameters.Append .CreateParameter("UserID",200,1,8,Session("LogonID"))'ユーザID
		
		'実行
		.Execute

	End With
		
	'ｴﾗｰｺｰﾄﾞｾｯﾄ
	xErrCd = xObjCommand.Parameters("Return_Value").value

	'エラーチェック
	If xErrCd=0 And xErrCd<>"" And err.number = 0 Then

	Else
		Call csOutputLogTxt(xErrCd, "afExecuteProcedure(update.asp):ﾌﾟﾛｼｰｼﾞｬ[PB_勤怠ｻﾌﾞ更新]の起動に失敗しました【企業CD】:" & vKigyoCd & "【社員CD】:" & vShainCd & "【年月日】:" & vNengapi, "Error", "gbf050")
		Call asDisplayMsg(99)
		Exit Function
	End If

	afExecuteProcedure = True

End Function

Function afIsExistOuenData(vIdx)
'************************************************************************
'*  関数名　　: Function afIsExistOuenData
'*  機能概要　: B_応援F存在チェック
'*  引数　　　: vIdx:画面行
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: 2011/09/05 Rev 11.9.5 勤怠応援先人件費対応 by 橋本
'************************************************************************
	Dim xSql
	Dim xCnt
	
	afIsExistOuenData = False
	
	xSql = "SELECT 店舗CD,応援開始時間,応援終了時間 FROM B_応援F"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql & " AND 社員CD =" & Trim(aglngSyainCd(vIdx))
	xSql = xSql & " AND 年月日 = '" & Trim(agstrDate(vIdx)) & "'"
	
	Select Case cfMkArraySearchData(xSql,xCnt,agArrOuenTbl,False)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afIsExistOuenData(update.asp):【SQL】:" & xSql, "Error", "gbf050")
		Call asDisplayMsg(99)
		Exit Function
	Case SQL_DATA_NONE
		agblnOuenExistFlg = False
	Case SQL_SUCCESS
		agblnOuenExistFlg = True
	End Select
	
	afIsExistOuenData = True
	
End Function
%>