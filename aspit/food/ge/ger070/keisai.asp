<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Buffer = true 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
Dim SyainNM

'************************************************************************
'*  ファイル名　  : keisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　	 : 2001/12/04 Ver 001 版数を001とする  by にしむら
'*          　    : 2007/02/09 Ver 7.2.15 Status表示処理追加  by 飯塚
'*          　    : 2007/04/11 Ver 7.4.11 予定時間：表示/非表示の切替追加 by 飯塚
'*                : 2010/03/23 Rev 10.3.23 FCｼﾞｰ/ｻﾞｰ/SVR機能対応、閉店店舗対応、SVF対応	by tamura
'*                : Rev 12.1.18 No.303 新勤怠管理一次(E_月給人件費FのJOIN) by 吉村
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>

<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/cTime.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% =  GE_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

function ajSetname(pSyain){
	parent.list.idSyainNm.innerText = " " + pSyain;
}
//-->
</script>
</head>

<%
'使用する変数
Dim agstrSessionID				'SESSIONID
Dim agstrSystemDate				'システム日付
Dim agstrSyainCd				'社員ＣＤ	
Dim aglngKigyoCd				'引継企業CD
Dim agstrNengetu				'引継年月
Dim agstrNengetuTo				'引継年月To
Dim agstrNengetuFrom			'引継年月From
Dim aglngTenpoCd				'引継店舗CD
Dim agstrAllTenpoData			'全店舗ﾃﾞｰﾀ
Dim aglngSelKigyoCd				'選択企業CD(070:aglngKigyoCd, 071: 0or選択企業, 072:0or選択企業, 073:0)
Dim xKigyoCd					'選択企業CD(企業選択なし(0)時の企業CD カンマ区切り)
dim search
Dim agstrYoteiJikan             '引継予定時間
dim agstrSyainNm				'社員名称
dim agintStartTime				'企業開始時間
dim agintHasuFlg				'0:切上,1:切捨,2:四捨五入
Dim aglngTotalData				'検索データ総数
Dim agstrTblData()				'検索データ
Dim agstrResultFlg				'検索結果フラグ
dim agInsData()                 'ワークテーブル登録用データ◆◆◆
Dim apblnDegugMode			'デバッグモード
	apblnDegugMode = False

const WORK_SET_ERR = -500		'Work作成時のエラー

	'メイン
	call asMain
	
Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'データベース接続
	call cfConnectDatabase
	
'☆☆☆　Satus表示　☆☆☆☆
	apcntStatus=20
	call csSetPGSTATUS_H()
'☆☆☆　Satus表示　☆☆☆☆
	
	'帳票作成処理開始ﾒｯｾｰｼﾞ制御関数
	'call csClrRPTSTATUS()
	'帳票作成処理開始ﾒｯｾｰｼﾞ表示
	'call csSetRPTSTATUS()
	
	'■変数値取得■
	agstrSessionID = Session.SessionID				'SESSIONID
	agstrSystemDate = cfSetDatetime()				'システム日付
	aglngKigyoCd = Session("wk_ComCD")				'引継企業CD
	aglngSelKigyoCd = Request("selKigyo")			'選択企業CD
	aglngTenpoCd = Request("selTenpo")
	'店舗選択無しの場合、全店舗分のCSV文字列を取得する
	'マスク使用時に全ての店舗使用するため毎回取得
'	If InStr(aglngTenpoCd, "NOSELECT") <> 0 Then
		If Not cfGetTenpoCSV(aglngKigyoCd, Session("LogonId"), "", Right(Session("PROCID"),1), agstrAllTenpoData, True, True, "", false) Then
			Call csOutputLogTxt(err.number, "asMain(crw.asp):店舗CSV取得ｴﾗｰ", "Error", Session("PROCID"))
			Call asErrorHTML(SQL_NG)
			Exit sub
		End If
'	End If
	
	'出力対象企業の設定
'	call asSetOutputKigyo
	
	if request("txtSyainCd") = null then			'社員CD
		agstrSyainCd = ""
	else
		agstrSyainCd = request("txtSyainCd")
	end if
	search = request("selSearch")					'0:日別、1:従業員別
	agstrYoteiJikan = request("rdoYoteiJikan")      '予定時間　0:非表示、1:表示	
	'引継年月
	agstrNengetuFrom = Request("selYearFrom") & "/" & Request("selMonthFrom") & "/" & Request("selDayFrom")
	agstrNengetuTo = Request("selYearTo") & "/" & Request("selMonthTo") & "/" & Request("selDayTo")
	
	' 操作監視履歴テーブルに処理開始を記録
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(false, agstrSystemDate)
	End If
	
	'■入力チェック(店舗と社員関連)■
	if not afChkSyain then	
		exit sub
	end if 
	
	'■シフト基本・勤怠基本マスタ存在チェック■
	if not afGetStartTime then	
		exit sub
	end if 
	
	'■レポート表示■
	select case search
	'従業員別
	case 1		
		call asOpenRptSyain
	'日別
	case 0	
		call asOpenRptDay
	end select
	%>
	
	<script Language="JavaScript">
	<!--
		parent.fraCommand.asEnablePreviewButton();
	//-->
	</script>
	<%
	
    'データベース接続解除
	call cfCloseDatabase
	
end sub
%>

<%
function afChkSyain()
'************************************************************************
'*  関数名　　: afChkSyain() 
'*  版数　　　: 001
'*  機能概要　: 社員・店舗関連ﾁｪｯｸ
'*  引数　　　: 無し
'*  戻り値　　: True:適切,False:不適切
'*  備考　　　:
'*  更新履歴　: 2001/12/04 Ver 001 版数を001とする  by にしむら
'*            : 2007/02/10 Ver 7.2.15 エラーログ出力追加  by 飯塚
'************************************************************************
	dim apstrSql				'検索SQL文
	
	afChkSyain = false
	agstrSyainNm = ""
	
	Dim xKigyoTenpoTbl
	Dim xKigyoLoop
	Dim xIndex
	
	xKigyoCd=""
	xKigyoLoop = 0
	if aglngSelKigyoCd = 0 Then
	'企業指定なし
		If InStr(aglngTenpoCd, "NOSELECT") <> 0 Then
			xKigyoTenpoTbl = split(replace(agstrAllTenpoData,"'",""),",")
		else
			xKigyoTenpoTbl = split(replace(aglngTenpoCd,"'",""),",")
		end if
	
		for xIndex = 0 to ubound(xKigyoTenpoTbl)
			if xIndex = 0 then
				xKigyoCd = "'" & left(Trim(xKigyoTenpoTbl(xIndex)),8)
			else
				if clng(xKigyoLoop) <> clng(left(Trim(xKigyoTenpoTbl(xIndex)),8)) then
					xKigyoCd = xKigyoCd & "','" & left(Trim(xKigyoTenpoTbl(xIndex)),8)
				end if
			end if
			xKigyoLoop = clng(left(Trim(xKigyoTenpoTbl(xIndex)),8))
		next
		xKigyoCd = xKigyoCd & "'"
	end if
	
	'★社員名取得★
	if InStr(aglngTenpoCd, "NOSELECT") <> 0 or agstrSyainCd = "" then
		if agstrSyainCd <> "" then	'店舗のみ空の場合
			'M_社員ﾏｽﾀ取得
			apstrSql = "SELECT 氏名 FROM M_社員 "
			apstrSql = apstrSql & " WHERE 社員CD = " & agstrSyainCd
			if aglngSelKigyoCd > 0 Then
				apstrSql = apstrSql & " AND 企業CD = " & aglngSelKigyoCd
			else
				apstrSql = apstrSql & " AND 企業CD IN (" &xKigyoCd & ")"
			end if
			if Session("PROCID") <> "GER070" then
				apstrSql = apstrSql & " AND (CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, M_社員.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, M_社員.店舗CD),4))"
				apstrSql = apstrSql & "		IN (" & agstrAllTenpoData & ")"
				apstrSql = apstrSql & "		OR CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, M_社員.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, M_社員.新店舗CD),4))"
				apstrSql = apstrSql & "		IN (" & agstrAllTenpoData & ")"
				apstrSql = apstrSql & "	) "
			end if
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(2)
'☆☆☆　Satus表示　☆☆☆☆

			agstrResultFlg = cfMkArraySearchData(apstrSql,aglngTotalData,agstrTblData,false)

			select case agstrResultFlg	
			case SQL_DATA_NONE
				'該当データ無し時
				call asErrorHTML(1)
				exit function
			case SQL_DATA_DEL
				'他ユーザからのデータ削除時
				call asErrorHTML(agstrResultFlg)
				exit function
			case SQL_NG
				'エラー時
				call csOutputLogTxt(err.number, "asGetData(keisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error",Session("PROCID"))
				call asErrorHTML(agstrResultFlg)
				exit function
			case SQL_SUCCESS
				if not isnull(agstrTblData(0,0)) and agstrTblData(0,0) <> "" then
					if aglngSelKigyoCd > 0 Then
					'企業指定している場合
						agstrSyainNm = cstr(agstrTblData(0,0))
					else
					'企業指定していない場合
						agstrSyainNm = ""
					end if
				end if 
			end select
		end if 
		afChkSyain = true
		exit function
	end if 
	
	'★店舗・社員関連ﾁｪｯｸ★
	'M_社員ﾏｽﾀ取得
	apstrSql = "SELECT 新店舗開始日,店舗CD,新店舗CD,氏名 FROM M_社員"
	apstrSql = apstrSql & " WHERE 社員CD = " & agstrSyainCd
	if aglngSelKigyoCd > 0 Then
		apstrSql = apstrSql & " AND 企業CD = " & aglngSelKigyoCd
	else
		apstrSql = apstrSql & " AND 企業CD IN (" &xKigyoCd & ")"
	end if
	if Session("PROCID") <> "GER070" then
		apstrSql = apstrSql & " AND (CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, M_社員.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, M_社員.店舗CD),4))"
		If InStr(aglngTenpoCd, "NOSELECT") <> 0 Then
			apstrSql = apstrSql & "		IN (" & agstrAllTenpoData & ")"
		else
			apstrSql = apstrSql & "		= '" & aglngTenpoCd & "'"
		end if
		apstrSql = apstrSql & "		OR CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, M_社員.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, M_社員.新店舗CD),4))"
		If InStr(aglngTenpoCd, "NOSELECT") <> 0 Then
			apstrSql = apstrSql & "		IN (" & agstrAllTenpoData & ")"
		else
			apstrSql = apstrSql & "		= '" & aglngTenpoCd & "'"
		end if
		apstrSql = apstrSql & "	) "
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(2)
'☆☆☆　Satus表示　☆☆☆☆

	agstrResultFlg = cfMkArraySearchData(apstrSql,aglngTotalData,agstrTblData,false)
	
	select case agstrResultFlg	
	case SQL_DATA_NONE
		'該当データ無し時
		call asErrorHTML(1)
		exit function
	case SQL_DATA_DEL
		'他ユーザからのデータ削除時の処理⇒画面の社員名を消す
		call asErrorHTML(agstrResultFlg)
		exit function	
	case SQL_NG
		'エラー時
		call csOutputLogTxt(err.number, "asGetData(keisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error",Session("PROCID"))
		call asErrorHTML(agstrResultFlg)
		exit function	
	case SQL_SUCCESS
		'データが存在する時
		if aglngSelKigyoCd > 0 or (InStr(aglngTenpoCd, "NOSELECT") = 0) Then
		'企業指定している場合
			agstrSyainNm = cstr(agstrTblData(3,0))			'社員名
		else
			agstrSyainNm = ""
		end if
		
	end select

	afChkSyain = true
	
end function
%>

<%
function afGetStartTime()
'************************************************************************
'*  関数名　　: afGetStartTime() 
'*  版数　　　: 001
'*  機能概要　: M_ｼﾌﾄ基本より開始時間・M_勤怠基本から金額計算端数取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/12/04 Ver 001 版数を001とする  by にしむら
'*            : 2007/02/10 Ver 7.2.15 エラーログ出力追加  by 飯塚
'************************************************************************
	dim apstrSql				'検索SQL文
	
	afGetStartTime = false
	agintStartTime = 0
	agintHasuFlg = 0
	
	'■□ M_ｼﾌﾄ基本取得 □■
	apstrSql = "SELECT 開始時間 FROM M_ｼﾌﾄ基本"
	apstrSql = apstrSql & " WHERE 企業CD = " & aglngKigyoCd
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(2)
'☆☆☆　Satus表示　☆☆☆☆
	
'	agstrResultFlg = cfMkArraySearchData(apstrSql,aglngTotalData,agstrTblData,True)
	agstrResultFlg = cfMkArraySearchData(apstrSql,aglngTotalData,agstrTblData,false)
	
	select case agstrResultFlg	
	case SQL_DATA_NONE
		'該当データ無し時
		call asErrorHTML(2)
		exit function	
	case SQL_DATA_DEL
		'他ユーザからのデータ削除時
		call asErrorHTML(agstrResultFlg)
		exit function	
	case SQL_NG
		'エラー時
		call csOutputLogTxt(err.number, "asGetData(keisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error",Session("PROCID"))
		call asErrorHTML(agstrResultFlg)
		exit function	
	case SQL_SUCCESS
		if isnull(agstrTblData(0,0)) or agstrTblData(0,0) = "" then
			'開始時間が設定されてない時
			call asErrorHTML(2)
			exit function	
		end if 
		if isnull(agstrTblData(0,0)) = true or agstrTblData(0,0) <> "" then 
			agintStartTime = cint(left(cstr(agstrTblData(0,0)),2))		'企業の開始時間を設定(00:00)
		end if 
		
	end select

	'■□ M_勤怠基本取得 □■
	apstrSql = "SELECT 金額計算端数 FROM M_勤怠基本"
	apstrSql = apstrSql & " WHERE 企業CD = " & aglngKigyoCd
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(2)
'☆☆☆　Satus表示　☆☆☆☆

'	agstrResultFlg = cfMkArraySearchData(apstrSql,aglngTotalData,agstrTblData,True)
	agstrResultFlg = cfMkArraySearchData(apstrSql,aglngTotalData,agstrTblData,false)
	
	select case agstrResultFlg	
	case SQL_DATA_NONE
		'該当データ無し時
		call asErrorHTML(3)
		exit function	
	case SQL_DATA_DEL
		'他ユーザからのデータ削除時
		call asErrorHTML(agstrResultFlg)
		exit function	
	case SQL_NG
		'エラー時
		call csOutputLogTxt(err.number, "asGetData(keisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error",Session("PROCID"))
		call asErrorHTML(agstrResultFlg)
		exit function	
	case SQL_SUCCESS
		agintHasuFlg = cint(agstrTblData(0,0))			
	end select

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(2)
'☆☆☆　Satus表示　☆☆☆☆

	afGetStartTime = true
	
end function
%>

<%
Sub asOpenRptSyain()
'************************************************************************
'*  関数名　　: asOpenRptSyain
'*  版数　　　: 001
'*  機能概要　: レポート表示(従業員別)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/07 Ver 001 版数を001とする  by にしむら
'*          　: 2007/02/09 Ver 7.2.15 Status表示処理追加  by 飯塚
'*          　: 2007/02/15 Ver 7.2.15 新勤怠人件費対応  by 飯塚
'*            : 2007/04/11 Ver 7.4.11 予定時間：表示/非表示の切替追加 by 飯塚
'*            : 2010/03/23 Rev 10.3.23 FCｼﾞｰ/ｻﾞｰ/SVR機能対応、閉店店舗対応、SVF対応	by tamura
'*            : Rev 12.1.18 No.303 新勤怠管理一次(E_月給人件費FのJOIN) by 吉村
'************************************************************************
dim apintError		'ｴﾗｰｺｰﾄﾞ
dim agstrSQL
dim agstrTaishobi   '対象日
dim xIdx
dim xIdx2
dim xIdx3
dim xCount
dim xCount2
dim xYoteiCount
dim xDateDiv
dim xKigyo
dim xTenpo
dim xShain
dim xDay
dim apstrTemp()
dim aglngTotalData1     '検索データ総数◆◆◆
dim aglngTotalData2     '検索データ総数◆◆◆
dim agstrKaisiTime		'開始時間◆◆◆
dim agintBunseki		'分析時間単位◆◆◆
dim agstrJugyoinData1()	'従業員別シフト表データ1◆◆◆
dim agstrJugyoinData2()	'従業員別シフト表データ2◆◆◆
dim agstrJugyoinData3()	'従業員別シフト表データ3◆◆◆
dim agstrKigyo          '企業CD◆◆◆
dim agstrTenpo          '店舗CD◆◆◆
dim agstrShain          '社員CD◆◆◆
dim agstrBusyo          '部署CD◆◆◆

'帳票表示設定用-sta
Dim xstrJoinSql				
Dim xstrItemKigyoCD_L
Dim xstrItemKigyoNM_L
Dim xstrItemKigyoCD_R
Dim xstrItemKigyoDisp_R
Dim xstrItemTenpoNM
'帳票表示設定用-end
Dim xobjSvf			'帳票エンジン
Dim xCnt			'カウント同企業・店舗・社員が同じ場合カウントされる(同年月日、複数シフト有時用)
Dim xKaisiTime		'開始時間 (HHNN)(判断用)
Dim xSetFromTime	'出勤時間-開始時間 (HHNN)(配列セット用)
Dim xSetToTime		'退勤時間-開始時間 (HHNN)(配列セット用)
Dim xSetKaisiTime	'開始時間 (HHNN)(配列セット用)
Dim xHaitiTenpoNm	'配置店舗名称(配列セット用)
Dim xBusyoCd		'部署CD(配列セット用)
Dim xBusyoNm		'部署名称(配列セット用)
Dim xShiftJikanKei	'シフト時間計
Dim xJinkenhiKei	'人件費計
Dim xYoteiKei		'予定時間計
Dim xKeisan1			'一時計算用
Dim xKeisan2			'一時計算用
Dim xKeisan3			'一時計算用
Dim xShiftHaba			'ｼﾌﾄBoxの幅
Dim xMojiByte			'部署名称表示バイト数
Dim xKigyoTenpo		'店舗選択時判断用
	
	'■検索結果ﾌﾟﾚﾋﾞｭｰ■
		
	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(Trim(CStr(Session("wk_ComCD"))), Trim(CStr(Session("wk_BrcCD"))), Trim(CStr(Session("wk_ComType"))), "A_M_店舗", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		Call csOutputLogTxt(err.number, "afGetTenpoData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",Session("PROCID"))
		call asErrorHTML(agstrResultFlg)
		exit sub
	End If
	
	'レポート表示
	'★★★★ここから★★★★★
	
	'開始時間取得
    agstrSQL = "SELECT 開始時間,分析時間単位 FROM M_ｼﾌﾄ基本 " & _
		       "WHERE 企業CD=" & aglngKigyoCd 
	If apblnDegugMode Then
		call csOutputLogTxt(err.number, "asOpenRptSyain(keisai.asp):" & err.Description & "【SQL】" & agstrSQL, "Debug",Session("PROCID"))
	End If

	agstrResultFlg = cfMkArraySearchData(agstrSQL,aglngTotalData,apstrTemp,false)
	
	select case agstrResultFlg	
    case SQL_SUCCESS
        agstrKaisiTime = left(apstrTemp(0,0),2)
        xKaisiTime = right("0000" & cint(agstrKaisiTime) * 100,4)
        xSetKaisiTime = afGetTime(xKaisiTime,xKaisiTime,true)
        agintBunseki = cint(apstrTemp(1,0))
    case SQL_DATA_NONE
		call asErrorHTML(agstrResultFlg)
		exit sub
    case SQL_NG
		call csOutputLogTxt(err.number, "asGetData(keisai.asp):" & err.Description & "【SQL】" & agstrSQL, "Error",Session("PROCID"))
		call asErrorHTML(agstrResultFlg)
        exit sub
    end select

       
	'「シフト時間」の取得
	agstrSQL = "SELECT A_M_店舗.企業CD AS 企業CD,M_企業.企業略称,"
	agstrSQL = agstrSQL & " A_M_店舗.店舗CD AS 店舗CD," & xstrItemTenpoNM   & " AS 店舗名称,"
	agstrSQL = agstrSQL & " E_人員配置F.店舗CD AS 配置店舗CD,M_店舗.店舗名称 AS 配置店舗名称,"
	agstrSQL = agstrSQL & " E_人員配置F.部署CD AS 配置部署CD,M_部署.部署名称 AS 配置部署名称,"
	agstrSQL = agstrSQL & " E_人員配置F.社員CD AS 社員CD,M_社員.氏名 AS 社員名称,"
	agstrSQL = agstrSQL & " M_社員.社員区分 AS 社員区分,E_人員配置F.年月日 AS 年月日,"
	agstrSQL = agstrSQL & " E_人員配置F.勤務区分 AS 勤務区分,"
	agstrSQL = agstrSQL & " E_人員配置F.出勤時間 AS出勤時間,E_人員配置F.退勤時間 AS 退勤時間,"
	agstrSQL = agstrSQL & " E_人員配置F.労働時間 AS 労働時間,E_人員配置F.人件費"
	agstrSQL = agstrSQL & " + ISNULL((CASE WHEN E_人員配置F.年月日=E_月給人件費F.実績月末日 THEN E_月給人件費F.月末人件費 ELSE E_月給人件費F.日割人件費 END) * (E_人員配置F.労働時間/当日労働時間),0)"
	agstrSQL = agstrSQL & " AS 人件費,"
	agstrSQL = agstrSQL & xstrItemKigyoCD_L & "," & xstrItemKigyoNM_L & "," & xstrItemKigyoDisp_R & ","
	if Session("PROCID") = "GER070" then
		agstrSQL = agstrSQL & " A_M_店舗.店舗CD AS 店舗CD表示, "
		agstrSQL = agstrSQL & xstrItemTenpoNM  & " AS 店舗名称表示,"
		agstrSQL = agstrSQL & " E_人員配置F.社員CD AS 社員CD表示,"
		agstrSQL = agstrSQL & " M_社員.氏名 AS 社員名称表示 "
	else
		agstrSQL = agstrSQL & " (CASE WHEN CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, A_M_店舗.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, A_M_店舗.店舗CD), 4)) IN (" & agstrAllTenpoData & ") THEN CONVERT(VARCHAR,A_M_店舗.店舗CD) ELSE '****' END) AS 店舗CD表示, " 
		agstrSQL = agstrSQL & " (CASE WHEN CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, A_M_店舗.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, A_M_店舗.店舗CD), 4)) IN (" & agstrAllTenpoData & ") THEN " & xstrItemTenpoNM   & " ELSE 'その他店舗' END) AS 店舗名称表示, " 
		agstrSQL = agstrSQL & " (CASE WHEN CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, A_M_店舗.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, A_M_店舗.店舗CD), 4)) IN (" & agstrAllTenpoData & ") THEN CONVERT(VARCHAR,E_人員配置F.社員CD) ELSE '********' END) AS 社員CD表示, " 
		agstrSQL = agstrSQL & " (CASE WHEN CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, A_M_店舗.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, A_M_店舗.店舗CD), 4)) IN (" & agstrAllTenpoData & ") THEN M_社員.氏名 ELSE '＊＊＊＊＊＊＊＊' END) AS 社員名称表示 " 
		
		'紐付いているかは関係なく選択店舗以外をマスクする場合はこちら
'		agstrSQL = agstrSQL & " (CASE WHEN MASK_店舗.店舗CD IS NULL THEN '****' ELSE CONVERT(VARCHAR,A_M_店舗.店舗CD) END) AS 店舗CD表示, "
'		agstrSQL = agstrSQL & " (CASE WHEN MASK_店舗.店舗CD IS NULL THEN 'その他店舗' ELSE " & xstrItemTenpoNM   & " END) AS 店舗名称表示,"
'		agstrSQL = agstrSQL & " (CASE WHEN MASK_店舗.店舗CD IS NULL THEN '********' ELSE CONVERT(VARCHAR,E_人員配置F.社員CD) END) AS 社員CD表示,"
'		agstrSQL = agstrSQL & " (CASE WHEN MASK_店舗.店舗CD IS NULL THEN '＊＊＊＊＊＊＊＊' ELSE M_社員.氏名 END) AS 社員名称表示 "
	end if
	agstrSQL = agstrSQL & " FROM (E_人員配置F LEFT JOIN M_店舗 ON"
	agstrSQL = agstrSQL & " (E_人員配置F.企業CD = M_店舗.企業CD AND E_人員配置F.店舗CD = M_店舗.店舗CD))"
	agstrSQL = agstrSQL & " LEFT JOIN E_月給人件費F"
	agstrSQL = agstrSQL & " ON E_月給人件費F.企業CD = E_人員配置F.企業CD AND E_月給人件費F.社員CD = E_人員配置F.社員CD AND E_月給人件費F.年月 = LEFT(E_人員配置F.年月日, 7)"
	agstrSQL = agstrSQL & " LEFT JOIN (SELECT 企業CD,社員CD,年月日,SUM(労働時間) AS 当日労働時間 FROM E_人員配置F GROUP BY 企業CD,社員CD,年月日) AS 当日配置"
	agstrSQL = agstrSQL & " ON 当日配置.企業CD = E_人員配置F.企業CD AND 当日配置.社員CD = E_人員配置F.社員CD AND 当日配置.年月日 = E_人員配置F.年月日"
	agstrSQL = agstrSQL & " LEFT JOIN M_企業 ON"
	agstrSQL = agstrSQL & " (E_人員配置F.企業CD = M_企業.企業CD)"
	agstrSQL = agstrSQL & " LEFT JOIN M_社員 ON"
	agstrSQL = agstrSQL & " (E_人員配置F.企業CD = M_社員.企業CD AND E_人員配置F.社員CD = M_社員.社員CD)"
	agstrSQL = agstrSQL & " LEFT JOIN M_部署 ON"
	agstrSQL = agstrSQL & " (E_人員配置F.企業CD = M_部署.企業CD AND E_人員配置F.部署CD = M_部署.部署CD)"
	agstrSQL = agstrSQL & " INNER JOIN M_店舗 as A_M_店舗 ON"
	agstrSQL = agstrSQL & " (M_社員.企業CD = A_M_店舗.企業CD)"
	agstrSQL = agstrSQL & " AND ((CASE WHEN M_社員.新店舗開始日 <= E_人員配置F.年月日 THEN CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, M_社員.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, M_社員.新店舗CD),4))"
	agstrSQL = agstrSQL & " ELSE CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, M_社員.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, M_社員.店舗CD), 4)) END)= CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, A_M_店舗.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, A_M_店舗.店舗CD), 4))) "
	
	'紐付いているかは関係なく選択店舗以外をマスクする場合はこちら
'	'MASK判断用店舗JOIN
'	agstrSQL = agstrSQL & " LEFT JOIN (SELECT * FROM M_店舗 "
'	agstrSQL = agstrSQL & " WHERE CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8) + Right('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)) "
'	If InStr(aglngTenpoCd, "NOSELECT") <> 0 Then
'		agstrSQL = agstrSQL & "  IN (" & agstrAllTenpoData & ") "
'	else
'		agstrSQL = agstrSQL & " = '" & aglngTenpoCd & "'"
'	end if
'	agstrSQL = agstrSQL & " ) MASK_店舗 "
'	agstrSQL = agstrSQL & " ON A_M_店舗.企業CD = MASK_店舗.企業CD "
'	agstrSQL = agstrSQL & " AND A_M_店舗.店舗CD = MASK_店舗.店舗CD "
	
	
	agstrSQL = agstrSQL & xstrJoinSql
	
	'企業CD + 店舗CD	(選択店舗)
	if Session("PROCID") = "GER070" then
		agstrSQL = agstrSQL & " WHERE (E_人員配置F.店舗CD "
		If InStr(aglngTenpoCd, "NOSELECT") <> 0 Then
			agstrSQL = agstrSQL & " IN (" & agstrAllTenpoData & ") "
			agstrSQL = agstrSQL & " OR (CASE WHEN M_社員.新店舗開始日 <= E_人員配置F.年月日 THEN M_社員.新店舗CD ELSE M_社員.店舗CD END) IN (" & agstrAllTenpoData & "))"
		else
			agstrSQL = agstrSQL & " = '" & aglngTenpoCd & "'"
			agstrSQL = agstrSQL & " OR (CASE WHEN M_社員.新店舗開始日 <= E_人員配置F.年月日 THEN M_社員.新店舗CD ELSE M_社員.店舗CD END) = '" & aglngTenpoCd & "')"
			agstrSQL = agstrSQL & " AND A_M_店舗.店舗CD = '" & aglngTenpoCd & "'"
		end if		
	else
		agstrSQL = agstrSQL & " WHERE (CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, E_人員配置F.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, E_人員配置F.店舗CD), 4)) "
		If InStr(aglngTenpoCd, "NOSELECT") <> 0 Then
			agstrSQL = agstrSQL & "  IN (" & agstrAllTenpoData & ") "
			agstrSQL = agstrSQL & " OR (CASE WHEN M_社員.新店舗開始日 <= E_人員配置F.年月日 THEN RIGHT('0000000' + CONVERT(VARCHAR, E_人員配置F.企業CD) ,8) + RIGHT('000' + CONVERT(VARCHAR, M_社員.新店舗CD),4) ELSE RIGHT('0000000' + CONVERT(VARCHAR, E_人員配置F.企業CD) ,8) + RIGHT('000' + CONVERT(VARCHAR, M_社員.店舗CD),4) END) IN (" & agstrAllTenpoData & ")) "
		else
			agstrSQL = agstrSQL & " = '" & aglngTenpoCd & "'"
			agstrSQL = agstrSQL & " OR (CASE WHEN M_社員.新店舗開始日 <= E_人員配置F.年月日 THEN RIGHT('0000000' + CONVERT(VARCHAR, E_人員配置F.企業CD) ,8) + RIGHT('000' + CONVERT(VARCHAR, M_社員.新店舗CD),4) ELSE RIGHT('0000000' + CONVERT(VARCHAR, E_人員配置F.企業CD) ,8) + RIGHT('000' + CONVERT(VARCHAR, M_社員.店舗CD),4) END) = '" & aglngTenpoCd & "') "
		end if
	end if

	'企業CD	(選択企業)
	if aglngSelKigyoCd > 0 Then
		agstrSQL = agstrSQL & " AND E_人員配置F.企業CD = " & aglngSelKigyoCd
	end if
	agstrSQL = agstrSQL & " AND E_人員配置F.年月日 >= '" & agstrNengetuFrom & "'"
	agstrSQL = agstrSQL & " AND E_人員配置F.年月日 <= '" & agstrNengetuTo & "'"
	'社員CDの指定
	IF agstrSyainCd <> "" Then
		IF CLng(agstrSyainCd) <> 0 Then
			agstrSQL = agstrSQL & " AND E_人員配置F.社員CD = " & agstrSyainCd
			if Session("PROCID") <> "GER070" then
			'属している社員か判断
				agstrSQL = agstrSQL & " AND (CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR,M_社員.企業CD) ,8) + Right('000' + CONVERT(VARCHAR,M_社員.新店舗CD),4))"
				If InStr(aglngTenpoCd, "NOSELECT") <> 0 Then
					agstrSQL = agstrSQL & "		 IN (" & agstrAllTenpoData & ") "
				else
					agstrSQL = agstrSQL & " = '" & aglngTenpoCd & "'"
				end if
				agstrSQL = agstrSQL & "		OR "
				agstrSQL = agstrSQL & "		CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR,M_社員.企業CD) ,8) + Right('000' + CONVERT(VARCHAR,M_社員.店舗CD),4))"
				If InStr(aglngTenpoCd, "NOSELECT") <> 0 Then
					agstrSQL = agstrSQL & "		 IN (" & agstrAllTenpoData & ") "
				else
					agstrSQL = agstrSQL & " = '" & aglngTenpoCd & "'"
				end if
				agstrSQL = agstrSQL & " ) "
			end if
		End If
	End If
	'社員区分の指定
	IF Request("rdoJugyoin") <> "" Then
		IF CInt(Request("rdoJugyoin")) = 0 Then
			agstrSQL = agstrSQL & " AND M_社員.社員区分 = " & Request("rdoJugyoin")
		End If
		IF CInt(Request("rdoJugyoin")) <> 0 AND Request("rdoJugyoin") <> 2 Then
			agstrSQL = agstrSQL & " AND M_社員.社員区分 <> 0 "
		End If
	End If
	agstrSQL = agstrSQL & " ORDER BY A_M_店舗.企業CD,A_M_店舗.店舗CD,社員CD,年月日"
	If apblnDegugMode Then
		call csOutputLogTxt(err.number, "asOpenRptSyain(keisai.asp):" & err.Description & "【SQL】" & agstrSQL, "Debug",Session("PROCID"))
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(2)
'☆☆☆　Satus表示　☆☆☆☆

	agstrResultFlg = cfMkArraySearchData(agstrSQL,aglngTotalData1,agstrJugyoinData1,false)
	
	select case agstrResultFlg	
	case SQL_NG
		'エラー時
		call csOutputLogTxt(err.number, "asGetData(keisai.asp):" & err.Description & "【SQL】" & agstrSQL, "Error",Session("PROCID"))
		call asErrorHTML(agstrResultFlg)
		exit sub
	end select
	
	'予定時間"表示"の場合のみ、予定時間を取得する
	IF agstrYoteiJikan = "1" Then
		'「予定時間」の取得（E_ｼﾌﾄ申請Fより）
		agstrSQL = "SELECT 企業CD,店舗CD,社員CD,年月日,勤務区分,出勤時間,退勤時間"
		agstrSQL = agstrSQL & " FROM E_ｼﾌﾄ申請F"
		'企業CD + 店舗CD	(選択店舗)
		if Session("PROCID") = "GER070" then
			agstrSQL = agstrSQL & " WHERE E_ｼﾌﾄ申請F.店舗CD "
		else
			agstrSQL = agstrSQL & " WHERE CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, E_ｼﾌﾄ申請F.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, E_ｼﾌﾄ申請F.店舗CD),4)) "
		end if
		If InStr(aglngTenpoCd, "NOSELECT") <> 0 Then
			agstrSQL = agstrSQL & "  IN (" & agstrAllTenpoData & ") "
		else
			agstrSQL = agstrSQL & " = " & aglngTenpoCd
		end if
		'企業CD	(選択企業)
		if aglngSelKigyoCd > 0 Then
			agstrSQL = agstrSQL & " AND E_ｼﾌﾄ申請F.企業CD = " & aglngSelKigyoCd
		end if
		agstrSQL = agstrSQL & " AND 勤務区分 IN (0,1)"
		agstrSQL = agstrSQL & " AND 年月日 >= '" & agstrNengetuFrom & "'"
		agstrSQL = agstrSQL & " AND 年月日 <= '" & agstrNengetuTo & "'"
		'社員CDの指定
		IF agstrSyainCd <> "" Then
			IF CLng(agstrSyainCd) <> 0 Then
				agstrSQL = agstrSQL & " AND E_ｼﾌﾄ申請F.社員CD = " & agstrSyainCd
			End If
		End If

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(2)
'☆☆☆　Satus表示　☆☆☆☆	 
	
		agstrResultFlg = cfMkArraySearchData(agstrSQL,aglngTotalData2,agstrJugyoinData2,false)
	
		select case agstrResultFlg	
		case SQL_NG
			'エラー時
			call csOutputLogTxt(err.number, "asGetData(keisai.asp):" & err.Description & "【SQL】" & agstrSQL, "Error",Session("PROCID"))
			call asErrorHTML(agstrResultFlg)
			exit sub
		end select
	Else
		aglngTotalData2 = 0
	End If

	'◆◆◆ 取得データの編集 ◆◆◆
	'シフト登録されている従業員配列を作成:agIntJugyoin
	if aglngTotalData1 = 0 then
		'該当データ無し時
		'call asErrorHTML(1)
		call asErrorHTML(SQL_DATA_NONE)
		exit sub
	end if	
	
	redim agIntJugyoin(13,aglngTotalData1)

	xCount = 0
	for xIdx = 0 to aglngTotalData1 - 1
		if CLng(agstrJugyoinData1(0,xIdx)) <> CLng(agstrKigyo) or _
			 CInt(agstrJugyoinData1(2,xIdx)) <> CInt(agstrTenpo) or _ 
			   CLng(agstrJugyoinData1(8,xIdx)) <> CLng(agstrShain) then
			'検索条件に店舗CDがあるときは、一致していること 
			If InStr(aglngTenpoCd, "NOSELECT") <> 0 Then
				agIntJugyoin(0,xCount) = agstrJugyoinData1(0,xIdx)  '企業CD
				agIntJugyoin(1,xCount) = agstrJugyoinData1(2,xIdx)  '店舗CD
				agIntJugyoin(2,xCount) = agstrJugyoinData1(8,xIdx)  '社員CD
				agIntJugyoin(3,xCount) = agstrJugyoinData1(17,xIdx)  '企業CDL
				agIntJugyoin(4,xCount) = agstrJugyoinData1(18,xIdx)  '企業名称L
				agIntJugyoin(5,xCount) = agstrJugyoinData1(19,xIdx)  '企業名称R
				agIntJugyoin(6,xCount) = agstrJugyoinData1(3,xIdx)  '店舗名称
				agIntJugyoin(7,xCount) = agstrJugyoinData1(9,xIdx)  '社員名称
				agIntJugyoin(8,xCount) = agstrJugyoinData1(10,xIdx)  '社員区分
				agIntJugyoin(9,xCount) = agstrJugyoinData1(12,xIdx)  '勤務区分
				agIntJugyoin(10,xCount) = agstrJugyoinData1(20,xIdx)  '店舗CD表示
				agIntJugyoin(11,xCount) = agstrJugyoinData1(21,xIdx)  '店舗名称表示
				agIntJugyoin(12,xCount) = agstrJugyoinData1(22,xIdx)  '社員CD表示
				agIntJugyoin(13,xCount) = agstrJugyoinData1(23,xIdx)  '社員名称表示
				xCount = xCount + 1	
			else
			'店舗選択時
				if Session("PROCID") = "GER070" then
					aglngTenpoCd = right("0000" & aglngTenpoCd,4)
					xKigyoTenpo = right("0000" & agstrJugyoinData1(2,xIdx),4)
				else
					if aglngSelKigyoCd = 0 then
						aglngTenpoCd = right("000000000000" & aglngTenpoCd,12)
					else
						aglngTenpoCd = right("00000000" & aglngSelKigyoCd,8) & right("0000" & aglngTenpoCd,4)
					end if
					xKigyoTenpo = right("00000000" & agstrJugyoinData1(0,xIdx),8) & right("0000" & agstrJugyoinData1(2,xIdx),4)
				end if
				'選択店舗以外の社員は省いている
				if xIdx =0 or aglngTenpoCd = xKigyoTenpo then
					agIntJugyoin(0,xCount) = agstrJugyoinData1(0,xIdx)  '企業CD
					agIntJugyoin(1,xCount) = agstrJugyoinData1(2,xIdx)  '店舗CD
					agIntJugyoin(2,xCount) = agstrJugyoinData1(8,xIdx)  '社員CD
					agIntJugyoin(3,xCount) = agstrJugyoinData1(17,xIdx)  '企業CDL
					agIntJugyoin(4,xCount) = agstrJugyoinData1(18,xIdx)  '企業名称L
					agIntJugyoin(5,xCount) = agstrJugyoinData1(19,xIdx)  '企業名称R
					agIntJugyoin(6,xCount) = agstrJugyoinData1(3,xIdx)  '店舗名称
					agIntJugyoin(7,xCount) = agstrJugyoinData1(9,xIdx)  '社員名称
					agIntJugyoin(8,xCount) = agstrJugyoinData1(10,xIdx)  '社員区分
					agIntJugyoin(9,xCount) = agstrJugyoinData1(12,xIdx)  '勤務区分
					agIntJugyoin(10,xCount) = agstrJugyoinData1(20,xIdx)  '店舗CD表示
					agIntJugyoin(11,xCount) = agstrJugyoinData1(21,xIdx)  '店舗名称表示
					agIntJugyoin(12,xCount) = agstrJugyoinData1(22,xIdx)  '社員CD表示
					agIntJugyoin(13,xCount) = agstrJugyoinData1(23,xIdx)  '社員名称表示
					xCount = xCount + 1
				end if
			end if
			
			agstrKigyo = agstrJugyoinData1(0,xIdx)  '企業CD
			agstrTenpo = agstrJugyoinData1(2,xIdx)  '店舗CD
			agstrShain = agstrJugyoinData1(8,xIdx)  '社員CD
		end if
	next

	
	'表示する社員がいない場合、終了
	if xCount = 0 then
		call asErrorHTML(1)
	end if	
	
	xDateDiv = DateDiff("d", agstrNengetuFrom, agstrNengetuTo)
	'配列の初期化
	redim agInsData(76,xDateDiv)
	'0	企業CD
	'1	企業略称　(※使用なし　空が入る)
	'2	店舗CD
	'3	店舗名称  (※SVF使用なし　一応データは入れている)
	'4	社員CD
	'5	社員名称  (※SVF使用なし　一応データは入れている)
	'6	社員区分
	'7	年月日
	'8	勤務区分
	'9	部署CD1
	'10	部署名称1
	'11	予定出勤時間1
	'12	予定退勤時間1
	'13	ｼﾌﾄ出勤時間1
	'14	ｼﾌﾄ退勤時間1
	'15	部署CD2
	'16	部署名称2
	'17	予定出勤時間2
	'18	予定退勤時間2
	'19	ｼﾌﾄ出勤時間2
	'20	ｼﾌﾄ退勤時間2
	'21	部署CD3
	'22	部署名称3
	'23	予定出勤時間3
	'24	予定退勤時間3
	'25	ｼﾌﾄ出勤時間3
	'26	ｼﾌﾄ退勤時間3
	'27	部署CD4
	'28	部署名称4
	'29	予定出勤時間4
	'30	予定退勤時間4
	'31	ｼﾌﾄ出勤時間4
	'32	ｼﾌﾄ退勤時間4
	'		|
	'63	予定表示不可ﾌﾗｸﾞ
	'64	ｼﾌﾄ表示不可ﾌﾗｸﾞ
	'65	予定時間
	'66	ｼﾌﾄ時間
	'67	人件費
	'68	開始時間
	'69	予定時間表示ﾌﾗｸﾞ
	'70	企業CDL
	'71	企業名称L
	'72	企業名称R
	'73	店舗CD表示
	'74 店舗名称表示
	'75	社員CD表示
	'76	社員名称表示
	
	for xIdx3 = 0 to xDateDiv
		agInsData(65,xIdx3) = 0 '予定時間…初期化:0
		agInsData(66,xIdx3) = 0 'シフト時間…初期化:0
		agInsData(67,xIdx3) = 0 '人件費…初期化:0
	next

	Dim xHidukeIndex
	xHidukeIndex = 0
	
	'企業／店舗／従業員ごとに
	for xIdx = 0 to xCount -1
	
		xKigyo=agIntJugyoin(0,xIdx)
		xTenpo=agIntJugyoin(1,xIdx)
		xShain=agIntJugyoin(2,xIdx)
	
		for xHidukeIndex = 0 to xDateDiv
			xCnt = 0
			xShiftJikanKei = 0
			xJinkenhiKei = 0
			
			agInsData(0,xHidukeIndex) = agIntJugyoin(0,xIdx) '企業CD
'			agInsData(1,xHidukeIndex) = agIntJugyoin(1,xIdx) '企業略称
			agInsData(2,xHidukeIndex) = agIntJugyoin(1,xIdx) '店舗CD
			agInsData(3,xHidukeIndex) = agIntJugyoin(6,xIdx) '店舗名称
			agInsData(70,xHidukeIndex) = agIntJugyoin(3,xIdx)'企業CDL
			agInsData(71,xHidukeIndex) = agIntJugyoin(4,xIdx)'企業名称L
			agInsData(72,xHidukeIndex) = agIntJugyoin(5,xIdx)'企業名称R
			agInsData(4,xHidukeIndex) = agIntJugyoin(2,xIdx) '社員CD
			agInsData(5,xHidukeIndex) = agIntJugyoin(7,xIdx) '社員名称
			agInsData(6,xHidukeIndex) = agIntJugyoin(8,xIdx)'社員区分
			agInsData(7,xHidukeIndex) = DateAdd("d", xHidukeIndex, agstrNengetuFrom)'年月日		
			agInsData(68,xHidukeIndex) = agstrKaisiTime       '開始時間	
			agInsData(8,xHidukeIndex) = agIntJugyoin(9,xIdx) '勤務区分
			agInsData(73,xHidukeIndex) = agIntJugyoin(10,xIdx) '店舗CD表示
			agInsData(74,xHidukeIndex) = agIntJugyoin(11,xIdx) '店舗名称表示
			agInsData(75,xHidukeIndex) = agIntJugyoin(12,xIdx) '社員CD表示
			agInsData(76,xHidukeIndex) = agIntJugyoin(13,xIdx) '社員名称表示
			
		
			'配列：agstrJugyoinData1
			for xIdx2 = 0 to aglngTotalData1 - 1
				'データの日付が日付ループの日付を超えた場合はループを出る。
				if CLng(agstrJugyoinData1(0,xIdx2)) = CLng(xKigyo) and _
					 CInt(agstrJugyoinData1(2,xIdx2)) = CInt(xTenpo) and _
					   CLng(agstrJugyoinData1(8,xIdx2)) = CLng(xShain) and _
					   DateAdd("d", xHidukeIndex, agstrNengetuFrom) < cDate(agstrJugyoinData1(11,xIdx2)) then
					exit for
				end if
				'同年月日で10分割のシフトの場合は、10以降は表示しない。表示できないラベルを表示。
				'if xCnt > 9 then
				'	agInsData(64,xHidukeIndex) = 1 '表示不可
				'	exit for
				'end if
				
				'企業・店舗・社員・年月日が一致した場合
				if CLng(agstrJugyoinData1(0,xIdx2)) = CLng(xKigyo) and _
					 CInt(agstrJugyoinData1(2,xIdx2)) = CInt(xTenpo) and _
					   CLng(agstrJugyoinData1(8,xIdx2)) = CLng(xShain) and _
						DateAdd("d", xHidukeIndex, agstrNengetuFrom) = cDate(agstrJugyoinData1(11,xIdx2)) then
					'値セット
					
					xSetFromTime = afGetTime(agstrJugyoinData1(13,xIdx2),xKaisiTime,true)
					xSetToTime = afGetTime(agstrJugyoinData1(14,xIdx2),xKaisiTime,false)
					xHaitiTenpoNm = agstrJugyoinData1(5,xIdx2)
					xBusyoCd = agstrJugyoinData1(6,xIdx2)
					xBusyoNm = agstrJugyoinData1(7,xIdx2)
					
					xShiftHaba = ""
					xMojiByte = 0
									
					'ｼﾌﾄ出勤時間1 ,ｼﾌﾄ退勤時間1
					if xSetFromTime < xSetToTime then
						if xCnt > 8 then
							agInsData(64,xHidukeIndex) = 1 '表示不可
						else
							agInsData(13 + xCnt*6,xHidukeIndex) = xSetFromTime
							agInsData(14 + xCnt*6,xHidukeIndex) = xSetToTime
							'ｼﾌﾄBox幅
							xShiftHaba = (cint(left(xSetToTime,2))*120 + cint(right(xSetToTime,2))*120/60) - (cint(left(xSetFromTime,2))*120 + cint(right(xSetFromTime,2))*120/60)
							'部署名称表示バイト数
							xMojiByte = fix(xShiftHaba/26)
							'部署CD1
							agInsData(9 + xCnt*6,xHidukeIndex) = xBusyoCd
							'部署名称1
							if agstrJugyoinData1(3,xIdx2) = xHaitiTenpoNm then
								agInsData(10 + xCnt*6,xHidukeIndex) = afByteStrGet(xBusyoNm,xMojiByte)
							else
								agInsData(10 + xCnt*6,xHidukeIndex) = afByteStrGet(xBusyoNm & " " & xHaitiTenpoNm,xMojiByte)
							end if
						end if
					else
						if xCnt > 8 then
							agInsData(64,xHidukeIndex) = 1 '表示不可
						else
							agInsData(13 + xCnt*6,xHidukeIndex) = xSetFromTime
							agInsData(14 + xCnt*6,xHidukeIndex) = afGetTime(xKaisiTime,xKaisiTime,false)
							'ｼﾌﾄBox幅
							xShiftHaba = (cint(left(afGetTime(xKaisiTime,xKaisiTime,false),2))*120 + cint(right(afGetTime(xKaisiTime,xKaisiTime,false),2))*120/60) - (cint(left(xSetFromTime,2))*120 + cint(right(xSetFromTime,2))*120/60)
							'部署名称表示バイト数
							xMojiByte = fix(xShiftHaba/26)
							'部署CD1
							agInsData(9 + xCnt*6,xHidukeIndex) = xBusyoCd
							'部署名称1
							if agstrJugyoinData1(3,xIdx2) = xHaitiTenpoNm then
								agInsData(10 + xCnt*6,xHidukeIndex) = afByteStrGet(xBusyoNm,xMojiByte)
							else
								agInsData(10 + xCnt*6,xHidukeIndex) = afByteStrGet(xBusyoNm & " " & xHaitiTenpoNm,xMojiByte)
							end if
						end if
						
						xCnt = xCnt + 1
						if xCnt > 8 then
							agInsData(64,xHidukeIndex) = 1 '表示不可
						else
							agInsData(13 + xCnt*6,xHidukeIndex) = afGetTime(xKaisiTime,xKaisiTime,true)
							agInsData(14 + xCnt*6,xHidukeIndex) = xSetToTime
							'ｼﾌﾄBox幅
							xShiftHaba = (cint(left(xSetToTime,2))*120 + cint(right(xSetToTime,2))*120/60) - (cint(left(afGetTime(xKaisiTime,xKaisiTime,true),2))*120 + cint(right(afGetTime(xKaisiTime,xKaisiTime,true),2))*120/60)
							'部署名称表示バイト数
							xMojiByte = fix(xShiftHaba/26)
							'部署CD1
							agInsData(9 + xCnt*6,xHidukeIndex) = xBusyoCd
							'部署名称1
							if agstrJugyoinData1(3,xIdx2) = xHaitiTenpoNm then
								agInsData(10 + xCnt*6,xHidukeIndex) = afByteStrGet(xBusyoNm,xMojiByte)
							else
								agInsData(10 + xCnt*6,xHidukeIndex) = afByteStrGet(xBusyoNm & " " & xHaitiTenpoNm,xMojiByte)
							end if
						end if
					end if
					
					'シフト時間集計
					xShiftJikanKei = xShiftJikanKei + ccur(agstrJugyoinData1(15,xIdx2))
					'人件費集計
					xJinkenhiKei = xJinkenhiKei + ccur(agstrJugyoinData1(16,xIdx2))
					
					xCnt = xCnt +1
				end if
				
			next
			
			'値セット
			agInsData(66,xHidukeIndex) = ccur(xShiftJikanKei)  'シフト時間
			agInsData(67,xHidukeIndex) = ccur(xJinkenhiKei) '人件費
			
		next
				
		'予定時間"表示"の場合のみ、予定時間を取得する
		IF agstrYoteiJikan = "1" Then
			'対象日に対するデータを配列：agInsDataに格納(予定データ)
			for xHidukeIndex = 0 to xDateDiv
			
				xYoteiCount = 0
				xYoteiKei = 0
			
				xDay = agInsData(7,xHidukeIndex)
				
				xYoteiCount = 0
				if aglngTotalData2 <> 0 then
					'配列：agstrJugyoinData2
					for xIdx2 = 0 to aglngTotalData2 - 1
						if CLng(agInsData(0,xHidukeIndex)) = CLng(agstrJugyoinData2(0,xIdx2)) and _
							 CInt(agInsData(2,xHidukeIndex)) = CInt(agstrJugyoinData2(1,xIdx2)) and _
							   CLng(agInsData(4,xHidukeIndex)) = CLng(agstrJugyoinData2(2,xIdx2)) and _
							     CDate(agInsData(7,xHidukeIndex)) = CDate(agstrJugyoinData2(3,xIdx2)) then
										
							xSetFromTime = afGetTime(agstrJugyoinData2(5,xIdx2),afTime(agstrKaisiTime),true)
							xSetToTime = afGetTime(agstrJugyoinData2(6,xIdx2),afTime(agstrKaisiTime),false)
							
							if xSetFromTime < xSetToTime then
								if xYoteiCount > 8 then
									agInsData(63,xHidukeIndex) = 1
								else
									agInsData(11 + xYoteiCount*6,xHidukeIndex) = xSetFromTime
									agInsData(12 + xYoteiCount*6,xHidukeIndex) = xSetToTime
								end if
								
								'予定時間集計
								xKeisan1 = 00 - cint(right(xSetFromTime,2))
								xKeisan2 = 24 - cint(left(xSetFromTime,2))
								if xKeisan1 < 0 then
									xKeisan3 = 1
									xKeisan1 = 60 + xKeisan1
								else
									xKeisan3 = 0
								end if
								
								if xSetToTime > 24 then
									xYoteiKei = xYoteiKei + ccur((cint(xKeisan2 - xKeisan3 -24) * 60 + xKeisan1) / 60) + (ccur(cint(left(xSetToTime,2)) * 60 + cint(right(xSetToTime,2))) / 60)
								else
									xYoteiKei = xYoteiKei + ccur((cint(xKeisan2 - xKeisan3) * 60 + xKeisan1) / 60) + (ccur(cint(left(xSetToTime,2)) * 60 + cint(right(xSetToTime,2))) / 60)
								end if
							else
								if xYoteiCount > 8 then
									agInsData(63,xHidukeIndex) = 1
								else
									agInsData(11 + xYoteiCount*6,xHidukeIndex) = xSetFromTime
									agInsData(12 + xYoteiCount*6,xHidukeIndex) = afGetTime(xKaisiTime,xKaisiTime,false)
								end if
								
								xYoteiCount = xYoteiCount + 1
								if xYoteiCount > 8 then
									agInsData(46,xIndex) = 1
								else
									agInsData(11 + xYoteiCount*6,xHidukeIndex) = afGetTime(xKaisiTime,xKaisiTime,true)
									agInsData(12 + xYoteiCount*6,xHidukeIndex) = xSetToTime
								end if
								
								'予定時間集計
								xKeisan1 = 00 - cint(right(xSetFromTime,2))
								xKeisan2 = 24 - cint(left(xSetFromTime,2))
								if xKeisan1 < 0 then
									xKeisan3 = 1
									xKeisan1 = 60 + xKeisan1
								else
									xKeisan3 = 0
								end if
								
								xYoteiKei = xYoteiKei + ccur((cint(xKeisan2 - xKeisan3) * 60 + xKeisan1) / 60) + (ccur(cint(left(xSetToTime,2)) * 60 + cint(right(xSetToTime,2))) / 60)
							end if
							
							xYoteiCount = xYoteiCount + 1
						end if
					next
				end if
				
				if xYoteiCount = 0 then
				
					'「予定時間」の取得（M_社員より）※E_ｼﾌﾄ申請Fにデータがない場合に使用
					agstrSQL = "SELECT 曜日F.曜日,"
					agstrSQL = agstrSQL & " M_社員.出勤時間開始0,M_社員.出勤時間終了0,"
					agstrSQL = agstrSQL & " M_社員.出勤時間開始1,M_社員.出勤時間終了1,"
					agstrSQL = agstrSQL & " M_社員.出勤時間開始2,M_社員.出勤時間終了2,"
					agstrSQL = agstrSQL & " M_社員.出勤時間開始3,M_社員.出勤時間終了3,"
					agstrSQL = agstrSQL & " M_社員.出勤時間開始4,M_社員.出勤時間終了4,"
					agstrSQL = agstrSQL & " M_社員.出勤時間開始5,M_社員.出勤時間終了5,"
					agstrSQL = agstrSQL & " M_社員.出勤時間開始6,M_社員.出勤時間終了6,"
					agstrSQL = agstrSQL & " M_社員.出勤時間開始7,M_社員.出勤時間終了7"
					agstrSQL = agstrSQL & " FROM M_社員,"
					agstrSQL = agstrSQL & " (SELECT MAX(曜日) AS 曜日 "
					agstrSQL = agstrSQL & "  FROM (SELECT DATEPART(w,'" & xDay & "') 曜日"
					agstrSQL = agstrSQL & "  UNION SELECT 8 曜日 FROM M_祝祭日"
					agstrSQL = agstrSQL & "  WHERE 年月日 = '" & xDay & "') 曜日F"
					agstrSQL = agstrSQL & " ) 曜日F "
					agstrSQL = agstrSQL & " WHERE M_社員.企業CD = " & agInsData(0,xHidukeIndex)
					agstrSQL = agstrSQL & " AND M_社員.社員CD = " & agInsData(4,xHidukeIndex)
					
					agstrResultFlg = cfMkArraySearchData(agstrSQL,aglngTotalData,agstrJugyoinData3,false)
					
if xIdx = 0 then
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(3)
'☆☆☆　Satus表示　☆☆☆☆
end if		
					select case agstrResultFlg	
					case SQL_DATA_NONE
						call asErrorHTML(agstrResultFlg)
						exit sub
					case SQL_NG
						call csOutputLogTxt(err.number, "asGetData(keisai.asp):" & err.Description & "【SQL】" & agstrSQL, "Error",Session("PROCID"))
						call asErrorHTML(agstrResultFlg)
					    exit sub
					end select
					
					'予定時間セット(1:日,2:月,3:火,4:水,5:木,6:金,7:土,8:祝日)
					if agstrJugyoinData3(1 + 2*cint(agstrJugyoinData3(0,0) -1),0) <> "" then
						xSetFromTime = afGetTime(agstrJugyoinData3(1 + 2*cint(agstrJugyoinData3(0,0) -1),0),afTime(agstrKaisiTime),true)
						xSetToTime = afGetTime(agstrJugyoinData3(2 + 2*cint(agstrJugyoinData3(0,0) -1),0),afTime(agstrKaisiTime),false)

						if xSetFromTime < xSetToTime then
							agInsData(11 + xYoteiCount*6,xHidukeIndex) = xSetFromTime
							agInsData(12 + xYoteiCount*6,xHidukeIndex) = xSetToTime
							
							'予定時間集計
							xKeisan1 = 00 - cint(right(xSetFromTime,2))
							xKeisan2 = 24 - cint(left(xSetFromTime,2))
							if xKeisan1 < 0 then
								xKeisan3 = 1
								xKeisan1 = 60 + xKeisan1
							else
								xKeisan3 = 0
							end if
							
							if xSetToTime > 24 then
								xYoteiKei = xYoteiKei + ccur((cint(xKeisan2 - xKeisan3 -24) * 60 + xKeisan1) / 60) + (ccur(cint(left(xSetToTime,2)) * 60 + cint(right(xSetToTime,2))) / 60)
							else
								xYoteiKei = xYoteiKei + ccur((cint(xKeisan2 - xKeisan3) * 60 + xKeisan1) / 60) + (ccur(cint(left(xSetToTime,2)) * 60 + cint(right(xSetToTime,2))) / 60)
							end if
						else
							agInsData(11 + xYoteiCount*6,xHidukeIndex) = xSetFromTime
							agInsData(12 + xYoteiCount*6,xHidukeIndex) = afGetTime(xKaisiTime,xKaisiTime,false)
							
							xYoteiCount = xYoteiCount + 1
							agInsData(11 + xYoteiCount*6,xHidukeIndex) = afGetTime(xKaisiTime,xKaisiTime,true)
							agInsData(12 + xYoteiCount*6,xHidukeIndex) = xSetToTime
							
							'予定時間集計
							xKeisan1 = 00 - cint(right(xSetFromTime,2))
							xKeisan2 = 24 - cint(left(xSetFromTime,2))
							if xKeisan1 < 0 then
								xKeisan3 = 1
								xKeisan1 = 60 + xKeisan1
							else
								xKeisan3 = 0
							end if
							
							xYoteiKei = xYoteiKei + ccur((cint(xKeisan2 - xKeisan3) * 60 + xKeisan1) / 60) + (ccur(cint(left(xSetToTime,2)) * 60 + cint(right(xSetToTime,2))) / 60)
						end if

					end if

				end if
				
				agInsData(65,xHidukeIndex) = xYoteiKei
			next
			
		End If
		
		'insert関数を呼ぶ
		if Not(afInsData(agInsData(0,0),agInsData(2,0),agInsData(4,0))) then exit sub
		
		'配列の初期化
		redim agInsData(76,xDateDiv)
		for xHidukeIndex = 0 to xDateDiv
			agInsData(65,xHidukeIndex) = 0 '予定時間…初期化:0
			agInsData(66,xHidukeIndex) = 0 'シフト時間…初期化:0
			agInsData(67,xHidukeIndex) = 0 '人件費…初期化:0
		next
		
	next


	'-----ﾜｰｸ抽出SQL
	agstrSQL = "SELECT * , RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) + RIGHT('00000000' + CONVERT(Varchar,社員CD), 8) AS 改ページキー "
	agstrSQL = agstrSQL & " , " & agstrYoteiJikan & " AS 予定時間表示可否 "
	agstrSQL = agstrSQL & " FROM SVE_従業員別ｼﾌﾄ表 "
	agstrSQL = agstrSQL & " WHERE SVE_従業員別ｼﾌﾄ表.SESSIONID = '" & agstrSessionID & "'"
	agstrSQL = agstrSQL & " AND SVE_従業員別ｼﾌﾄ表.作成日時 = '" & agstrSystemdate & "'"
	agstrSQL = agstrSQL & " ORDER BY 企業CD,店舗CD,社員区分,社員CD,年月日"

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "ger080.xml"
	'データ抽出SQL
	xobjSvf.pSql = agstrSQL
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(True, agstrSystemDate)
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

%>
<script language="javascript">
<!--
		parent.fraCommand.asEnablePreviewButton();
		ajSetname('<%= agstrSyainNm %>');
//-->
</script>
<%
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview();")
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
%>
</body>
</html>
<%	
end sub
%>	

<%
function afInsData(xKigyo,xTenpo,xShain)
'************************************************************************
'*  関数名　　: afInsData()
'*  版数　　　: 001
'*  機能概要　: 登録
'*  引数　　　: 無
'*  戻り値　　: 無
'*  備考　　　:
'*  更新履歴　: 2007/02/17 新規作成  by 飯塚
'************************************************************************
Dim xStr
Dim xRow			'行番号
Dim xIdx0
dim agstrTaishobi   '対象日
Dim xIndex

on error resume next

	afInsData = false	'戻値初期化
	
	agstrTaishobi = left(agstrNengetuFrom,4) & "年" & cint(mid(agstrNengetuFrom,6,2)) & "月" & cint(mid(agstrNengetuFrom,9,2)) & "日 ～ "
	agstrTaishobi = agstrTaishobi & left(agstrNengetuTo,4) & "年" & cint(mid(agstrNengetuTo,6,2)) & "月" & cint(mid(agstrNengetuTo,9,2)) & "日"
	
	'ワークテーブルDELETE
	xStr = "DELETE FROM SVE_従業員別ｼﾌﾄ表 " & _
	       "WHERE SESSIONID = '" & agstrSessionID & "'" & _
	       " AND 作成日時 = '" & agstrSystemdate & "'" & _
	       " AND 企業CD = " & xKigyo & _
	       " AND 店舗CD = " & xTenpo & _
	       " AND 社員CD = " & xShain

	objConn.EXECUTE xStr
	
		'HTML作成
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
            call csOutputLogTxt(err.number, "asGetData(keisai.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
			call asErrorHTML(99)
			exit function
		end if


	'データ件数分繰り返す
	for xRow = 0 to cfArrayCount(agInsData,2) - 1
		xStr = "INSERT INTO SVE_従業員別ｼﾌﾄ表 "
		xStr = xStr & "(SESSIONID,作成日時,対象日,企業CD,"
		if agInsData(70,xRow) <> "" then
			xStr = xStr & "企業CDL,"
		end if
		xStr = xStr & "企業名称L,店舗CD,店舗名称,企業名称R,"
		xStr = xStr & "社員CD,社員名称,社員区分,年月日,勤務区分,"
		for xIndex = 0 to 8
			if agInsData(9 + xIndex * 6,xRow) <> "" then
				xStr = xStr & "部署CD" & (xIndex + 1) & ","
			end if
			if agInsData(10 + xIndex * 6,xRow) <> "" then
				xStr = xStr & "部署名称" & (xIndex + 1) & ","
			end if
			if agInsData(11 + xIndex * 6,xRow) <> "" then
				xStr = xStr & "予定出勤時間" & (xIndex + 1) & ","
			end if
			if agInsData(12 + xIndex * 6,xRow) <> "" then
				xStr = xStr & "予定退勤時間" & (xIndex + 1) & ","
			end if
			if agInsData(13 + xIndex * 6,xRow) <> "" then
				xStr = xStr & "ｼﾌﾄ出勤時間" & (xIndex + 1) & ","
			end if
			if agInsData(14 + xIndex * 6,xRow) <> "" then
				xStr = xStr & "ｼﾌﾄ退勤時間" & (xIndex + 1) & ","
			end if
		next
		xStr = xStr & "予定表示不可ﾌﾗｸﾞ,ｼﾌﾄ表示不可ﾌﾗｸﾞ,"
		xStr = xStr & "予定時間,ｼﾌﾄ時間,人件費,開始時間,予定時間表示ﾌﾗｸﾞ, "
		xStr = xStr & "店舗CD表示,店舗名称表示,社員CD表示,社員名称表示"
		xStr = xStr & ")VALUES("
		xStr = xStr & "'" & agstrSessionID & "',"      'セッション
		xStr = xStr & "'" & agstrSystemdate & "',"     '作成日時
		xStr = xStr & "'" & agstrTaishobi & "',"       '対象日
		xStr = xStr & agInsData(0,xRow) & ","          '企業CD
		if agInsData(70,xRow) <> "" then
			xStr = xStr & agInsData(70,xRow) & ","         '企業CDL
		end if
		xStr = xStr & "'" & agInsData(71,xRow) & "',"  '企業名称L
		xStr = xStr & agInsData(2,xRow) & ","          '店舗CD
		xStr = xStr & "'" & agInsData(3,xRow) & "',"   '店舗名称
		xStr = xStr & "'" & agInsData(72,xRow) & "',"  '企業名称R
		xStr = xStr & agInsData(4,xRow) & ","          '社員CD
		xStr = xStr & "'" & agInsData(5,xRow) & "',"   '社員名称
		xStr = xStr & agInsData(6,xRow) & ","          '社員区分
		xStr = xStr & "'" & Format(agInsData(7,xRow),"YYYYMMDD") & "',"   '年月日
'		xStr = xStr & agInsData(8,xRow) & ","          '勤務区分
		xStr = xStr & "0,"          '勤務区分
		for xIndex = 0 to 8
			if agInsData(9 + xIndex * 6,xRow) <> "" then
				xStr = xStr & "'" & agInsData(9 + xIndex * 6,xRow) & "',"          '部署CD1
			end if
			if agInsData(10 + xIndex * 6,xRow) <> "" then
				xStr = xStr & "'" & agInsData(10 + xIndex * 6,xRow) & "',"          '部署名称1
			end if
			if agInsData(11 + xIndex * 6,xRow) <> "" then
				xStr = xStr & "'" & agInsData(11 + xIndex * 6,xRow) & "',"          '予定出勤時間1
			end if
			if agInsData(12 + xIndex * 6,xRow) <> "" then
				xStr = xStr & "'" & agInsData(12 + xIndex * 6,xRow) & "',"          '予定退勤時間1
			end if
			if agInsData(13 + xIndex * 6,xRow) <> "" then
				xStr = xStr & "'" & agInsData(13 + xIndex * 6,xRow) & "',"          'ｼﾌﾄ出勤時間1
			end if
			if agInsData(14 + xIndex * 6,xRow) <> "" then
				xStr = xStr & "'" & agInsData(14 + xIndex * 6,xRow) & "',"          'ｼﾌﾄ退勤時間1
			end if
		next
		if agInsData(63,xRow) = "" then
			xStr = xStr & "0,"
		else
			xStr = xStr & agInsData(63,xRow) & ","        '予定表示不可ﾌﾗｸﾞ
		end if
		if agInsData(64,xRow) = "" then
			xStr = xStr & "0,"
		else
			xStr = xStr & agInsData(64,xRow) & ","        'ｼﾌﾄ表示不可ﾌﾗｸﾞ
		end if
		xStr = xStr & agInsData(65,xRow) & ","        '予定時間
		xStr = xStr & agInsData(66,xRow) & ","        'シフト時間
		'人件費
		select case agintHasuFlg
			case 0	'切上げ
				xStr = xStr & " ROUND(ISNULL(" & agInsData(67,xRow) & ",0) + 0.9,0,1), "
			case 1	'切捨て
				xStr = xStr & " ROUND(ISNULL(" & agInsData(67,xRow) & ",0),0,1), "
			case 2	'四捨五入
				xStr = xStr & "  ROUND(ISNULL(" & agInsData(67,xRow) & ",0),0), "
		end select
		'xStr = xStr & agInsData(67,xRow) & ","        '人件費		
		xStr = xStr & "'" & agInsData(68,xRow) & "'," '開始時間
		xStr = xStr & "'" & agstrYoteiJikan & "',"    '予定時間表示ﾌﾗｸﾞ
		xStr = xStr & "'" & agInsData(73,xRow) & "',"        '店舗CD表示
		xStr = xStr & "'" & agInsData(74,xRow) & "'," '店舗名称表示
		xStr = xStr & "'" & agInsData(75,xRow) & "',"        '社員CD表示
		xStr = xStr & "'" & agInsData(76,xRow) & "')" '社員名称表示
		
		objConn.EXECUTE xStr

		'HTML作成
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
		    call csOutputLogTxt(err.number, "asGetData(keisai.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
			call asErrorHTML(99)
			exit function
		end if
	next
		
	afInsData = true	'戻値セット
	
end function

Sub asOpenRptDay()
'************************************************************************
'*  関数名　　: Sub asOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: レポート表示(日別)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/11 Ver 001 版数を001とする  by にしむら
'*            : 2010/03/23 Rev 10.3.23 FCｼﾞｰ/ｻﾞｰ/SVR機能対応、閉店店舗対応、SVF対応	by tamura
'************************************************************************
dim apintError		'ｴﾗｰｺｰﾄﾞ
dim agstrSQL
dim agstrTaishobi   '対象日
dim xIdx
dim xIdx2
dim xIdx3
dim xCount
dim xCount2
dim xYoteiCount
dim xKigyo
dim xTenpo
Dim xBusyo
dim xShain
dim xDay
dim apstrTemp()
dim aglngTotalData1     '検索データ総数◆◆◆
dim aglngTotalData2     '検索データ総数◆◆◆
dim agstrKaisiTime		'開始時間◆◆◆
dim agintBunseki		'分析時間単位◆◆◆
dim agstrJugyoinData1()	'日別シフト表社員データ◆◆◆
dim agstrJugyoinData2()	'従業員別シフト表データ2◆◆◆
dim agstrJugyoinData3()	'従業員別シフト表データ3◆◆◆
dim agstrKigyo          '企業CD◆◆◆
dim agstrTenpo          '店舗CD◆◆◆
dim agstrBusyo          '部署CD◆◆◆
dim agstrShain          '社員CD◆◆◆

'帳票表示設定用-sta
Dim xstrJoinSql				
Dim xstrItemKigyoCD_L
Dim xstrItemKigyoNM_L
Dim xstrItemKigyoCD_R
Dim xstrItemKigyoDisp_R
Dim xstrItemTenpoNM
'帳票表示設定用-end
Dim xobjSvf			'帳票エンジン
Dim xCnt			'カウント同企業・店舗・社員が同じ場合カウントされる(同年月日、複数シフト有時用)
Dim xKaisiTime		'開始時間 (HHNN)(判断用)
Dim xSetFromTime	'出勤時間-開始時間 (HHNN)(配列セット用)
Dim xSetToTime		'退勤時間-開始時間 (HHNN)(配列セット用)
Dim xSetKaisiTime	'開始時間 (HHNN)(配列セット用)
Dim xHaitiTenpoNm	'配置店舗名称(配列セット用)
Dim xBusyoCd		'部署CD(配列セット用)
Dim xBusyoNm		'部署名称(配列セット用)
Dim xShiftJikanKei	'シフト時間計
Dim xYoteiKei		'予定時間計
Dim xKeisan1			'一時計算用
Dim xKeisan2			'一時計算用
Dim xKeisan3			'一時計算用
Dim xKigyoTenpo		'店舗選択時判断用
	
	'■検索結果ﾌﾟﾚﾋﾞｭｰ■
	
	On Error Resume Next
	
	'ワーク削除
	if afDelDataHibetu() = false then
		exit sub
	end if
	
	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(Trim(CStr(Session("wk_ComCD"))), Trim(CStr(Session("wk_BrcCD"))), Trim(CStr(Session("wk_ComType"))), "E_人員配置F", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		Call csOutputLogTxt(err.number, "afGetTenpoData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",Session("PROCID"))
		call asErrorHTML(agstrResultFlg)
		exit sub
	End If
	
	'②レポート表示
	'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
	'★★★★ここから★★★★★
	
	'開始時間取得
    agstrSQL = "SELECT 開始時間,分析時間単位 FROM M_ｼﾌﾄ基本 " & _
		       "WHERE 企業CD=" & aglngKigyoCd 
	If apblnDegugMode Then
		call csOutputLogTxt(err.number, "asOpenRptDay(keisai.asp):" & err.Description & "【SQL】" & agstrSQL, "Debug",Session("PROCID"))
	End If

	agstrResultFlg = cfMkArraySearchData(agstrSQL,aglngTotalData,apstrTemp,false)
	
	select case agstrResultFlg	
    case SQL_SUCCESS
        agstrKaisiTime = left(apstrTemp(0,0),2)
        xKaisiTime = right("0000" & cint(agstrKaisiTime) * 100,4)
        xSetKaisiTime = afGetTime(xKaisiTime,xKaisiTime,true)
        agintBunseki = cint(apstrTemp(1,0))
    case SQL_DATA_NONE
		call asErrorHTML(agstrResultFlg)
		exit sub
    case SQL_NG
		call csOutputLogTxt(err.number, "asGetData(keisai.asp):" & err.Description & "【SQL】" & agstrSQL, "Error",Session("PROCID"))
		call asErrorHTML(agstrResultFlg)
        exit sub
    end select

	'「シフト時間」の取得
	agstrSQL = "SELECT E_人員配置F.企業CD AS 企業CD,"
	agstrSQL = agstrSQL & " E_人員配置F.店舗CD AS 配置店舗CD," & xstrItemTenpoNM   & " AS 店舗名称,"
	agstrSQL = agstrSQL & " E_人員配置F.部署CD AS 配置部署CD,M_部署.部署名称 AS 配置部署名称,"
	agstrSQL = agstrSQL & " E_人員配置F.社員CD AS 社員CD,M_社員.氏名 AS 社員名称,"
	agstrSQL = agstrSQL & " M_社員.社員区分 AS 社員区分,E_人員配置F.年月日 AS 年月日,"
	agstrSQL = agstrSQL & " E_人員配置F.勤務区分 AS 勤務区分,"
	agstrSQL = agstrSQL & " E_人員配置F.出勤時間 AS 出勤時間,E_人員配置F.退勤時間 AS 退勤時間,"
	agstrSQL = agstrSQL & " E_人員配置F.労働時間 AS 労働時間,E_人員配置F.人件費 AS 人件費,"
	agstrSQL = agstrSQL & xstrItemKigyoCD_L & "," & xstrItemKigyoNM_L & "," & xstrItemKigyoDisp_R & ","
	if Session("PROCID") = "GER070" then
		agstrSQL = agstrSQL & " E_人員配置F.店舗CD AS 店舗CD表示, "
		agstrSQL = agstrSQL & xstrItemTenpoNM  & " AS 店舗名称表示,"
		agstrSQL = agstrSQL & " E_人員配置F.社員CD AS 社員CD表示,"
		agstrSQL = agstrSQL & " M_社員.氏名 AS 社員名称表示 "
	else
		agstrSQL = agstrSQL & " (CASE WHEN CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, A_M_店舗.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, A_M_店舗.店舗CD), 4)) IN (" & agstrAllTenpoData & ") THEN CONVERT(VARCHAR,A_M_店舗.店舗CD) ELSE '****' END) AS 店舗CD表示, " 
		agstrSQL = agstrSQL & " (CASE WHEN CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, A_M_店舗.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, A_M_店舗.店舗CD), 4)) IN (" & agstrAllTenpoData & ") THEN " & xstrItemTenpoNM   & " ELSE 'その他店舗' END) AS 店舗名称表示, " 
		agstrSQL = agstrSQL & " (CASE WHEN CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, A_M_店舗.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, A_M_店舗.店舗CD), 4)) IN (" & agstrAllTenpoData & ") THEN CONVERT(VARCHAR,E_人員配置F.社員CD) ELSE '********' END) AS 社員CD表示, " 
		agstrSQL = agstrSQL & " (CASE WHEN CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, A_M_店舗.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, A_M_店舗.店舗CD), 4)) IN (" & agstrAllTenpoData & ") THEN M_社員.氏名 ELSE '＊＊＊＊＊＊＊＊' END) AS 社員名称表示 " 
		
		'紐付いているかは関係なく選択店舗以外をマスクする場合はこちら
		'agstrSQL = agstrSQL & " (CASE WHEN MASK_店舗.店舗CD IS NULL THEN '****' ELSE CONVERT(VARCHAR,E_人員配置F.店舗CD) END) AS 店舗CD表示, "
		'agstrSQL = agstrSQL & " (CASE WHEN MASK_店舗.店舗CD IS NULL THEN 'その他店舗' ELSE " & xstrItemTenpoNM   & " END) AS 店舗名称表示,"
		'agstrSQL = agstrSQL & " (CASE WHEN MASK_店舗.店舗CD IS NULL THEN '********' ELSE CONVERT(VARCHAR,E_人員配置F.社員CD) END) AS 社員CD表示,"
		'agstrSQL = agstrSQL & " (CASE WHEN MASK_店舗.店舗CD IS NULL THEN '＊＊＊＊＊＊＊＊' ELSE M_社員.氏名 END) AS 社員名称表示 "
	end if
	agstrSQL = agstrSQL & " ,A_M_店舗.店舗CD AS 店舗CD "
	agstrSQL = agstrSQL & " FROM (E_人員配置F LEFT JOIN M_店舗 ON"
	agstrSQL = agstrSQL & " (E_人員配置F.企業CD = M_店舗.企業CD AND E_人員配置F.店舗CD = M_店舗.店舗CD))"
	agstrSQL = agstrSQL & " LEFT JOIN M_企業 ON"
	agstrSQL = agstrSQL & " (E_人員配置F.企業CD = M_企業.企業CD)"
	agstrSQL = agstrSQL & " LEFT JOIN M_社員 ON"
	agstrSQL = agstrSQL & " (E_人員配置F.企業CD = M_社員.企業CD AND E_人員配置F.社員CD = M_社員.社員CD)"
	agstrSQL = agstrSQL & " LEFT JOIN M_部署 ON"
	agstrSQL = agstrSQL & " (E_人員配置F.企業CD = M_部署.企業CD AND E_人員配置F.部署CD = M_部署.部署CD)"
	agstrSQL = agstrSQL & " INNER JOIN M_店舗  as A_M_店舗 "
	agstrSQL = agstrSQL & " ON (M_社員.企業CD = A_M_店舗.企業CD)  "
	agstrSQL = agstrSQL & " AND ((CASE WHEN M_社員.新店舗開始日 <= E_人員配置F.年月日 "
	agstrSQL = agstrSQL & "	THEN CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR,M_社員.企業CD) ,8) + Right('000' + CONVERT(VARCHAR,M_社員.新店舗CD),4)) "
	agstrSQL = agstrSQL & " ELSE CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR,M_社員.企業CD) ,8) + Right('000' + CONVERT(VARCHAR,M_社員.店舗CD),4)) END)"
	agstrSQL = agstrSQL & "    = CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR,A_M_店舗.企業CD) ,8) + Right('000' + CONVERT(VARCHAR,A_M_店舗.店舗CD),4))) "
	
	'紐付いているかは関係なく選択店舗以外をマスクする場合はこちら
	'MASK判断用店舗JOIN
'	agstrSQL = agstrSQL & " LEFT JOIN (SELECT * FROM M_店舗 "
'	agstrSQL = agstrSQL & " WHERE CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8) + Right('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)) "
'	If InStr(aglngTenpoCd, "NOSELECT") <> 0 Then
'		agstrSQL = agstrSQL & "  IN (" & agstrAllTenpoData & ") "
'	else
'		agstrSQL = agstrSQL & " = '" & aglngTenpoCd & "'"
'	end if
'	agstrSQL = agstrSQL & " ) MASK_店舗 "
'	agstrSQL = agstrSQL & " ON A_M_店舗.企業CD = MASK_店舗.企業CD "
'	agstrSQL = agstrSQL & " AND  A_M_店舗.店舗CD = MASK_店舗.店舗CD "	
	
	
	agstrSQL = agstrSQL & xstrJoinSql
	
	'企業CD + 店舗CD	(選択店舗)
	if Session("PROCID") = "GER070" then
		agstrSQL = agstrSQL & " WHERE (E_人員配置F.店舗CD "
		If InStr(aglngTenpoCd, "NOSELECT") <> 0 Then
			agstrSQL = agstrSQL & " IN (" & agstrAllTenpoData & ")) "
			'agstrSQL = agstrSQL & " OR (CASE WHEN M_社員.新店舗開始日 <= E_人員配置F.年月日 THEN M_社員.新店舗CD ELSE M_社員.店舗CD END) IN (" & agstrAllTenpoData & "))"
		else
			agstrSQL = agstrSQL & " = '" & aglngTenpoCd & "')"
			'agstrSQL = agstrSQL & " OR (CASE WHEN M_社員.新店舗開始日 <= E_人員配置F.年月日 THEN M_社員.新店舗CD ELSE M_社員.店舗CD END) = '" & aglngTenpoCd & "')"
		end if
	else
		agstrSQL = agstrSQL & " WHERE (CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, E_人員配置F.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, E_人員配置F.店舗CD), 4)) "
		If InStr(aglngTenpoCd, "NOSELECT") <> 0 Then
			agstrSQL = agstrSQL & "  IN (" & agstrAllTenpoData & ")) "
			'agstrSQL = agstrSQL & " OR (CASE WHEN M_社員.新店舗開始日 <= E_人員配置F.年月日 THEN RIGHT('0000000' + CONVERT(VARCHAR, E_人員配置F.企業CD) ,8) + RIGHT('000' + CONVERT(VARCHAR, M_社員.新店舗CD),4) ELSE RIGHT('0000000' + CONVERT(VARCHAR, E_人員配置F.企業CD) ,8) + RIGHT('000' + CONVERT(VARCHAR, M_社員.店舗CD),4) END) IN (" & agstrAllTenpoData & ")) "
		else
			agstrSQL = agstrSQL & " = '" & aglngTenpoCd & "')"
			'agstrSQL = agstrSQL & " OR (CASE WHEN M_社員.新店舗開始日 <= E_人員配置F.年月日 THEN RIGHT('0000000' + CONVERT(VARCHAR, E_人員配置F.企業CD) ,8) + RIGHT('000' + CONVERT(VARCHAR, M_社員.新店舗CD),4) ELSE RIGHT('0000000' + CONVERT(VARCHAR, E_人員配置F.企業CD) ,8) + RIGHT('000' + CONVERT(VARCHAR, M_社員.店舗CD),4) END) = '" & aglngTenpoCd & "') "
		end if
	end if

	'企業CD	(選択企業)
	if aglngSelKigyoCd > 0 Then
		agstrSQL = agstrSQL & " AND E_人員配置F.企業CD = " & aglngSelKigyoCd
	end if
	agstrSQL = agstrSQL & " AND E_人員配置F.年月日 = '" & agstrNengetuFrom & "'"
	'社員CDの指定
	IF agstrSyainCd <> "" Then
		IF CLng(agstrSyainCd) <> 0 Then
			agstrSQL = agstrSQL & " AND E_人員配置F.社員CD = " & agstrSyainCd
			if Session("PROCID") <> "GER070" then
			'属している社員か判断
				agstrSQL = agstrSQL & " AND (CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR,M_社員.企業CD) ,8) + Right('000' + CONVERT(VARCHAR,M_社員.新店舗CD),4))"
				If InStr(aglngTenpoCd, "NOSELECT") <> 0 Then
					agstrSQL = agstrSQL & "		 IN (" & agstrAllTenpoData & ") "
				else
					agstrSQL = agstrSQL & " = '" & aglngTenpoCd & "'"
				end if
				agstrSQL = agstrSQL & "		OR "
				agstrSQL = agstrSQL & "		CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR,M_社員.企業CD) ,8) + Right('000' + CONVERT(VARCHAR,M_社員.店舗CD),4))"
				If InStr(aglngTenpoCd, "NOSELECT") <> 0 Then
					agstrSQL = agstrSQL & "		 IN (" & agstrAllTenpoData & ") "
				else
					agstrSQL = agstrSQL & " = '" & aglngTenpoCd & "'"
				end if
				agstrSQL = agstrSQL & " ) "
			end if
		End If
	End If
	'社員区分の指定
	IF Request("rdoJugyoin") <> "" Then
		IF CInt(Request("rdoJugyoin")) = 0 Then
			agstrSQL = agstrSQL & " AND M_社員.社員区分 = " & Request("rdoJugyoin")
		End If
		IF CInt(Request("rdoJugyoin")) <> 0 AND Request("rdoJugyoin") <> 2 Then
			agstrSQL = agstrSQL & " AND M_社員.社員区分 <> 0 "
		End If
	End If
	agstrSQL = agstrSQL & " ORDER BY E_人員配置F.企業CD,E_人員配置F.店舗CD,E_人員配置F.部署CD,社員CD,年月日"
	If apblnDegugMode Then
		call csOutputLogTxt(err.number, "asOpenRptDay(keisai.asp):" & err.Description & "【SQL】" & agstrSQL, "Debug",Session("PROCID"))
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(2)
'☆☆☆　Satus表示　☆☆☆☆

	agstrResultFlg = cfMkArraySearchData(agstrSQL,aglngTotalData1,agstrJugyoinData1,false)
	
	select case agstrResultFlg	
	case SQL_NG
		'エラー時
		call csOutputLogTxt(err.number, "asGetData(keisai.asp):" & err.Description & "【SQL】" & agstrSQL, "Error",Session("PROCID"))
		call asErrorHTML(agstrResultFlg)
		exit sub
	end select
	
	'予定時間"表示"の場合のみ、予定時間を取得する
	IF agstrYoteiJikan = "1" Then
		'「予定時間」の取得（E_ｼﾌﾄ申請Fより）
		agstrSQL = "SELECT 企業CD,店舗CD,部署CD,社員CD,年月日,勤務区分,出勤時間,退勤時間"
		agstrSQL = agstrSQL & " FROM E_ｼﾌﾄ申請F"
		'企業CD + 店舗CD	(選択店舗)
		if Session("PROCID") = "GER070" then
			agstrSQL = agstrSQL & " WHERE E_ｼﾌﾄ申請F.店舗CD "
		else
			agstrSQL = agstrSQL & " WHERE CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, E_ｼﾌﾄ申請F.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, E_ｼﾌﾄ申請F.店舗CD),4)) "
		end if
		If InStr(aglngTenpoCd, "NOSELECT") <> 0 Then
			agstrSQL = agstrSQL & "  IN (" & agstrAllTenpoData & ") "
		else
			agstrSQL = agstrSQL & " = " & aglngTenpoCd
		end if
		'企業CD	(選択企業)
		if aglngSelKigyoCd > 0 Then
			agstrSQL = agstrSQL & " AND E_ｼﾌﾄ申請F.企業CD = " & aglngSelKigyoCd
		end if
		agstrSQL = agstrSQL & " AND 勤務区分 IN (0,1)"
		agstrSQL = agstrSQL & " AND 年月日 = '" & agstrNengetuFrom & "'"
		'社員CDの指定
		IF agstrSyainCd <> "" Then
			IF CLng(agstrSyainCd) <> 0 Then
				agstrSQL = agstrSQL & " AND E_ｼﾌﾄ申請F.社員CD = " & agstrSyainCd
			End If
		End If

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(2)
'☆☆☆　Satus表示　☆☆☆☆	 
	
		agstrResultFlg = cfMkArraySearchData(agstrSQL,aglngTotalData2,agstrJugyoinData2,false)
	
		select case agstrResultFlg	
		case SQL_NG
			'エラー時
			call csOutputLogTxt(err.number, "asGetData(keisai.asp):" & err.Description & "【SQL】" & agstrSQL, "Error",Session("PROCID"))
			call asErrorHTML(agstrResultFlg)
			exit sub
		end select
	Else
		aglngTotalData2 = 0
	End If

	'◆◆◆ 取得データの編集 ◆◆◆
	'シフト登録されている従業員配列を作成:agIntJugyoin
	if aglngTotalData1 = 0 then
		'該当データ無し時
		'call asErrorHTML(1)
		call asErrorHTML(SQL_DATA_NONE)
		exit sub
	end if	
	
	redim agIntJugyoin(15,aglngTotalData1 -1)

	xCount = 0
	for xIdx = 0 to aglngTotalData1 - 1
		if CLng(agstrJugyoinData1(0,xIdx)) <> CLng(agstrKigyo) or _
			 CInt(agstrJugyoinData1(1,xIdx)) <> CInt(agstrTenpo) or _ 
			   CLng(agstrJugyoinData1(5,xIdx)) <> CLng(agstrShain) or _ 
				CInt(agstrJugyoinData1(3,xIdx)) <> CInt(agstrBusyo) then
			'検索条件に店舗CDがあるときは、一致していること 
			If InStr(aglngTenpoCd, "NOSELECT") <> 0 Then
				agIntJugyoin(0,xCount) = agstrJugyoinData1(0,xIdx)  '企業CD
				agIntJugyoin(1,xCount) = agstrJugyoinData1(1,xIdx)  '店舗CD
				agIntJugyoin(2,xCount) = agstrJugyoinData1(3,xIdx)  '部署CD
				agIntJugyoin(3,xCount) = agstrJugyoinData1(5,xIdx)  '社員CD
				agIntJugyoin(4,xCount) = agstrJugyoinData1(14,xIdx)  '企業CDL
				agIntJugyoin(5,xCount) = agstrJugyoinData1(15,xIdx)  '企業名称L
				agIntJugyoin(6,xCount) = agstrJugyoinData1(16,xIdx)  '企業名称R
				agIntJugyoin(7,xCount) = agstrJugyoinData1(2,xIdx)  '店舗名称
				agIntJugyoin(8,xCount) = agstrJugyoinData1(4,xIdx)  '部署名称
				agIntJugyoin(9,xCount) = agstrJugyoinData1(6,xIdx)  '社員名称
				agIntJugyoin(10,xCount) = agstrJugyoinData1(7,xIdx)  '社員区分
				agIntJugyoin(11,xCount) = agstrJugyoinData1(9,xIdx)  '勤務区分
				agIntJugyoin(12,xCount) = agstrJugyoinData1(17,xIdx)  '店舗CD表示
				agIntJugyoin(13,xCount) = agstrJugyoinData1(18,xIdx)  '店舗名称表示
				agIntJugyoin(14,xCount) = agstrJugyoinData1(19,xIdx)  '社員CD表示
				agIntJugyoin(15,xCount) = agstrJugyoinData1(20,xIdx)  '社員名称表示
				xCount = xCount + 1	
			else
			'店舗選択時				
				if Session("PROCID") = "GER070" then
					aglngTenpoCd = right("0000" & aglngTenpoCd,4)
					xKigyoTenpo = right("0000" & agstrTenpo,4)
					if xIdx =0 or Cstr(aglngTenpoCd) = xKigyoTenpo then
						agIntJugyoin(0,xCount) = agstrJugyoinData1(0,xIdx)  '企業CD
						agIntJugyoin(1,xCount) = agstrJugyoinData1(1,xIdx)  '店舗CD
						agIntJugyoin(2,xCount) = agstrJugyoinData1(3,xIdx)  '部署CD
						agIntJugyoin(3,xCount) = agstrJugyoinData1(5,xIdx)  '社員CD
						agIntJugyoin(4,xCount) = agstrJugyoinData1(14,xIdx)  '企業CDL
						agIntJugyoin(5,xCount) = agstrJugyoinData1(15,xIdx)  '企業名称L
						agIntJugyoin(6,xCount) = agstrJugyoinData1(16,xIdx)  '企業名称R
						agIntJugyoin(7,xCount) = agstrJugyoinData1(2,xIdx)  '店舗名称
						agIntJugyoin(8,xCount) = agstrJugyoinData1(4,xIdx)  '部署名称
						agIntJugyoin(9,xCount) = agstrJugyoinData1(6,xIdx)  '社員名称
						agIntJugyoin(10,xCount) = agstrJugyoinData1(7,xIdx)  '社員区分
						agIntJugyoin(11,xCount) = agstrJugyoinData1(9,xIdx)  '勤務区分
						agIntJugyoin(12,xCount) = agstrJugyoinData1(17,xIdx)  '店舗CD表示
						agIntJugyoin(13,xCount) = agstrJugyoinData1(18,xIdx)  '店舗名称表示
						agIntJugyoin(14,xCount) = agstrJugyoinData1(19,xIdx)  '社員CD表示
						agIntJugyoin(15,xCount) = agstrJugyoinData1(20,xIdx)  '社員名称表示
						xCount = xCount + 1
					end if
				else
					'xKigyoTenpo = right("00000000" & agstrKigyo,8) & right("0000" & agstrTenpo,4)
					agIntJugyoin(0,xCount) = agstrJugyoinData1(0,xIdx)  '企業CD
					agIntJugyoin(1,xCount) = agstrJugyoinData1(1,xIdx)  '店舗CD
					agIntJugyoin(2,xCount) = agstrJugyoinData1(3,xIdx)  '部署CD
					agIntJugyoin(3,xCount) = agstrJugyoinData1(5,xIdx)  '社員CD
					agIntJugyoin(4,xCount) = agstrJugyoinData1(14,xIdx)  '企業CDL
					agIntJugyoin(5,xCount) = agstrJugyoinData1(15,xIdx)  '企業名称L
					agIntJugyoin(6,xCount) = agstrJugyoinData1(16,xIdx)  '企業名称R
					agIntJugyoin(7,xCount) = agstrJugyoinData1(2,xIdx)  '店舗名称
					agIntJugyoin(8,xCount) = agstrJugyoinData1(4,xIdx)  '部署名称
					agIntJugyoin(9,xCount) = agstrJugyoinData1(6,xIdx)  '社員名称
					agIntJugyoin(10,xCount) = agstrJugyoinData1(7,xIdx)  '社員区分
					agIntJugyoin(11,xCount) = agstrJugyoinData1(9,xIdx)  '勤務区分
					agIntJugyoin(12,xCount) = agstrJugyoinData1(17,xIdx)  '店舗CD表示
					agIntJugyoin(13,xCount) = agstrJugyoinData1(18,xIdx)  '店舗名称表示
					agIntJugyoin(14,xCount) = agstrJugyoinData1(19,xIdx)  '社員CD表示
					agIntJugyoin(15,xCount) = agstrJugyoinData1(20,xIdx)  '社員名称表示
					xCount = xCount + 1
				end if

			end if
			
			agstrKigyo = agstrJugyoinData1(0,xIdx)  '企業CD
			agstrTenpo = agstrJugyoinData1(1,xIdx)  '店舗CD
			agstrBusyo = agstrJugyoinData1(3,xIdx)	'部署CD
			agstrShain = agstrJugyoinData1(5,xIdx)  '社員CD
		end if
	next

	
	'表示する社員がいない場合、終了
	if xCount = 0 then
		call asErrorHTML(1)
	end if	
	
	'配列の初期化
	redim agInsData(134,xCount -1)
	'0	企業CD
	'1	店舗CD
	'2	店舗名称
	'3	部署CD
	'4	部署名称
	'5	社員CD
	'6	社員名称
	'7	社員区分
	'9	勤務区分
	'10	予定出勤時間1
	'11	予定退勤時間1
	'12	ｼﾌﾄ出勤時間1
	'13	ｼﾌﾄ退勤時間1
	'14	予定出勤時間2
	'15	予定退勤時間2
	'16	ｼﾌﾄ出勤時間2
	'17	ｼﾌﾄ退勤時間2
	'		|
	'46	予定時間表示不可ﾌﾗｸﾞ
	'47	ｼﾌﾄ時間表示不可ﾌﾗｸﾞ
	'48	予定時間
	'49	ｼﾌﾄ時間
	'50	企業CDL
	'51	企業名称L
	'52	企業名称R
	'53	店舗CD表示
	'54 店舗名称表示
	'55	社員CD表示
	'56	社員名称表示
	'57	必要人時_時間別0
	'58	来客予定人数_時間別0
	'59	売上予算_時間別0
	'60	必要人時_時間別1
	'61	来客予定人数_時間別1
	'62	売上予算_時間別1
	'		|
	'133 売上予算_合計
	'134 人件費
	

	Dim xIndex
	xIndex = 0

	'企業／店舗／部署/従業員ごとに
	for xIdx = 0 to xCount -1
	
		xKigyo=agIntJugyoin(0,xIdx)
		xTenpo=agIntJugyoin(1,xIdx)
		xBusyo=agIntJugyoin(2,xIdx)
		xShain=agIntJugyoin(3,xIdx)
	

		xCnt = 0
		xShiftJikanKei = 0
			
		agInsData(0,xIndex) = agIntJugyoin(0,xIdx) '企業CD
		agInsData(1,xIndex) = agIntJugyoin(1,xIdx) '店舗CD
		agInsData(2,xIndex) = agIntJugyoin(7,xIdx) '店舗名称
		agInsData(3,xIndex) = agIntJugyoin(2,xIdx) '部署CD
		agInsData(4,xIndex) = agIntJugyoin(8,xIdx) '部署名称
		agInsData(50,xIndex) = agIntJugyoin(4,xIdx)'企業CDL
		agInsData(51,xIndex) = agIntJugyoin(5,xIdx)'企業名称L
		agInsData(52,xIndex) = agIntJugyoin(6,xIdx)'企業名称R
		agInsData(5,xIndex) = agIntJugyoin(3,xIdx) '社員CD
		agInsData(6,xIndex) = agIntJugyoin(9,xIdx) '社員名称
		agInsData(7,xIndex) = agIntJugyoin(10,xIdx)'社員区分
		agInsData(8,xIndex) = agstrKaisiTime		'開始時間
		agInsData(9,xIndex) = agIntJugyoin(11,xIdx) '勤務区分
		agInsData(53,xIndex) = agIntJugyoin(12,xIdx) '店舗CD表示
		agInsData(54,xIndex) = agIntJugyoin(13,xIdx) '店舗名称表示
		agInsData(55,xIndex) = agIntJugyoin(14,xIdx) '社員CD表示
		agInsData(56,xIndex) = agIntJugyoin(15,xIdx) '社員名称表示
			
		
		'配列：agstrJugyoinData1
		for xIdx2 = 0 to aglngTotalData1 - 1
			
			'企業・店舗・部署・社員が一致した場合
			if CLng(agstrJugyoinData1(0,xIdx2)) = CLng(xKigyo) and _
				 CInt(agstrJugyoinData1(1,xIdx2)) = CInt(xTenpo) and _
				   CLng(agstrJugyoinData1(5,xIdx2)) = CLng(xShain) and _
					CInt(agstrJugyoinData1(3,xIdx2)) = CInt(xBusyo) then
				'値セット
					
				xSetFromTime = afGetTime(agstrJugyoinData1(10,xIdx2),xKaisiTime,true)
				xSetToTime = afGetTime(agstrJugyoinData1(11,xIdx2),xKaisiTime,false)
							
				'ｼﾌﾄ出勤時間1 ,ｼﾌﾄ退勤時間1
				if xSetFromTime < xSetToTime then
					if xCnt > 8 then
						agInsData(47,xIndex) = 1 '表示不可
					else
						agInsData(12 + xCnt*4,xIndex) = xSetFromTime
						agInsData(13 + xCnt*4,xIndex) = xSetToTime
					end if
				else
					if xCnt > 8 then
						agInsData(64,xIndex) = 1 '表示不可
					else
						agInsData(12 + xCnt*4,xIndex) = xSetFromTime
						agInsData(13 + xCnt*4,xIndex) = afGetTime(xKaisiTime,xKaisiTime,false)
					end if
						
					xCnt = xCnt + 1
					if xCnt > 8 then
						agInsData(47,xIndex) = 1 '表示不可
					else
						agInsData(12 + xCnt*4,xIndex) = afGetTime(xKaisiTime,xKaisiTime,true)
						agInsData(13 + xCnt*4,xIndex) = xSetToTime
					end if
				end if
					
				'シフト時間集計
				xShiftJikanKei = xShiftJikanKei + ccur(agstrJugyoinData1(12,xIdx2))
					
				xCnt = xCnt +1
			end if
			
		next
			
		'値セット
		agInsData(49,xIndex) = ccur(xShiftJikanKei)  'シフト時間
			
				
		'予定時間"表示"の場合のみ、予定時間を取得する
		IF agstrYoteiJikan = "1" Then
		
			xYoteiCount = 0
			xYoteiKei = 0				
					
			if aglngTotalData2 <> 0 then
				'配列：agstrJugyoinData2
				for xIdx2 = 0 to aglngTotalData2 - 1
					if CLng(agInsData(0,xIndex)) = CLng(agstrJugyoinData2(0,xIdx2)) and _
						 CInt(agInsData(1,xIndex)) = CInt(agstrJugyoinData2(1,xIdx2)) and _
						   CInt(agInsData(3,xIndex)) = CInt(agstrJugyoinData2(2,xIdx2)) and _
						     CLng(agInsData(5,xIndex)) = CLng(agstrJugyoinData2(3,xIdx2)) then
							
						xSetFromTime = afGetTime(agstrJugyoinData2(6,xIdx2),afTime(agstrKaisiTime),true)
						xSetToTime = afGetTime(agstrJugyoinData2(7,xIdx2),afTime(agstrKaisiTime),false)
								
						'-----
						if xSetFromTime < xSetToTime then
							if xYoteiCount > 8 then
								agInsData(46,xIndex) = 1
							else
								agInsData(10 + xYoteiCount*4,xIndex) = xSetFromTime
								agInsData(11 + xYoteiCount*4,xIndex) = xSetToTime
							end if
							
							'予定時間集計
							xKeisan1 = 00 - cint(right(xSetFromTime,2))
							xKeisan2 = 24 - cint(left(xSetFromTime,2))
							if xKeisan1 < 0 then
								xKeisan3 = 1
								xKeisan1 = 60 + xKeisan1
							else
								xKeisan3 = 0
							end if
							
							if xSetToTime > 24 then
								xYoteiKei = xYoteiKei + ccur((cint(xKeisan2 - xKeisan3 -24) * 60 + xKeisan1) / 60) + (ccur(cint(left(xSetToTime,2)) * 60 + cint(right(xSetToTime,2))) / 60)
							else
								xYoteiKei = xYoteiKei + ccur((cint(xKeisan2 - xKeisan3) * 60 + xKeisan1) / 60) + (ccur(cint(left(xSetToTime,2)) * 60 + cint(right(xSetToTime,2))) / 60)
							end if
						else
							if xYoteiCount > 8 then
								agInsData(46,xIndex) = 1
							else
								agInsData(10 + xYoteiCount*4,xIndex) = xSetFromTime
								agInsData(11 + xYoteiCount*4,xIndex) = afGetTime(xKaisiTime,xKaisiTime,false)
							end if
							
							xYoteiCount = xYoteiCount + 1
							if xYoteiCount > 8 then
								agInsData(46,xIndex) = 1
							else
								agInsData(10 + xYoteiCount*4,xIndex) = afGetTime(xKaisiTime,xKaisiTime,true)
								agInsData(11 + xYoteiCount*4,xIndex) = xSetToTime
							end if
							
							'予定時間集計
							xKeisan1 = 00 - cint(right(xSetFromTime,2))
							xKeisan2 = 24 - cint(left(xSetFromTime,2))
							if xKeisan1 < 0 then
								xKeisan3 = 1
								xKeisan1 = 60 + xKeisan1
							else
								xKeisan3 = 0
							end if
							
							xYoteiKei = xYoteiKei + ccur((cint(xKeisan2 - xKeisan3) * 60 + xKeisan1) / 60) + (ccur(cint(left(xSetToTime,2)) * 60 + cint(right(xSetToTime,2))) / 60)
						end if
						'-----
													
						xYoteiCount = xYoteiCount + 1
					end if
				next
			end if
					
			if xYoteiCount = 0 then
					
				'「予定時間」の取得（M_社員より）※E_ｼﾌﾄ申請Fにデータがない場合に使用
				agstrSQL = "SELECT 曜日F.曜日,"
				agstrSQL = agstrSQL & " M_社員.出勤時間開始0,M_社員.出勤時間終了0,"
				agstrSQL = agstrSQL & " M_社員.出勤時間開始1,M_社員.出勤時間終了1,"
				agstrSQL = agstrSQL & " M_社員.出勤時間開始2,M_社員.出勤時間終了2,"
				agstrSQL = agstrSQL & " M_社員.出勤時間開始3,M_社員.出勤時間終了3,"
				agstrSQL = agstrSQL & " M_社員.出勤時間開始4,M_社員.出勤時間終了4,"
				agstrSQL = agstrSQL & " M_社員.出勤時間開始5,M_社員.出勤時間終了5,"
				agstrSQL = agstrSQL & " M_社員.出勤時間開始6,M_社員.出勤時間終了6,"
				agstrSQL = agstrSQL & " M_社員.出勤時間開始7,M_社員.出勤時間終了7"
				agstrSQL = agstrSQL & " FROM M_社員,"
				agstrSQL = agstrSQL & " (SELECT MAX(曜日) AS 曜日 "
				agstrSQL = agstrSQL & "  FROM (SELECT DATEPART(w,'" & agstrNengetuFrom & "') 曜日"
				agstrSQL = agstrSQL & "  UNION SELECT 8 曜日 FROM M_祝祭日"
				agstrSQL = agstrSQL & "  WHERE 年月日 = '" & agstrNengetuFrom & "') 曜日F"
				agstrSQL = agstrSQL & " ) 曜日F "
				agstrSQL = agstrSQL & " WHERE M_社員.企業CD = " & agInsData(0,xIndex)
				agstrSQL = agstrSQL & " AND M_社員.社員CD = " & agInsData(5,xIndex)
						
				agstrResultFlg = cfMkArraySearchData(agstrSQL,aglngTotalData,agstrJugyoinData3,false)
						
if xIdx = 0 then
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(3)
'☆☆☆　Satus表示　☆☆☆☆
end if		
				select case agstrResultFlg	
				case SQL_DATA_NONE
					call asErrorHTML(agstrResultFlg)
					exit sub
				case SQL_NG
					call csOutputLogTxt(err.number, "asGetData(keisai.asp):" & err.Description & "【SQL】" & agstrSQL, "Error",Session("PROCID"))
					call asErrorHTML(agstrResultFlg)
				    exit sub
				end select
						
				'予定時間セット
				if agstrJugyoinData3(1 + 2*cint(agstrJugyoinData3(0,0) -1),0) <> "" then
					xSetFromTime = afGetTime(agstrJugyoinData3(1 + 2*cint(agstrJugyoinData3(0,0) -1),0),afTime(agstrKaisiTime),true)
					xSetToTime = afGetTime(agstrJugyoinData3(2 + 2*cint(agstrJugyoinData3(0,0) -1),0),afTime(agstrKaisiTime),false)
					
					'-----
					if xSetFromTime < xSetToTime then
						agInsData(10 + xYoteiCount*4,xIndex) = xSetFromTime
						agInsData(11 + xYoteiCount*4,xIndex) = xSetToTime
						
						'予定時間集計
						xKeisan1 = 00 - cint(right(xSetFromTime,2))
						xKeisan2 = 24 - cint(left(xSetFromTime,2))
						if xKeisan1 < 0 then
							xKeisan3 = 1
							xKeisan1 = 60 + xKeisan1
						else
							xKeisan3 = 0
						end if
						
						if xSetToTime > 24 then
							xYoteiKei = xYoteiKei + ccur((cint(xKeisan2 - xKeisan3 -24) * 60 + xKeisan1) / 60) + (ccur(cint(left(xSetToTime,2)) * 60 + cint(right(xSetToTime,2))) / 60)
						else
							xYoteiKei = xYoteiKei + ccur((cint(xKeisan2 - xKeisan3) * 60 + xKeisan1) / 60) + (ccur(cint(left(xSetToTime,2)) * 60 + cint(right(xSetToTime,2))) / 60)
						end if
					else
						agInsData(10 + xYoteiCount*4,xIndex) = xSetFromTime
						agInsData(11 + xYoteiCount*4,xIndex) = afGetTime(xKaisiTime,xKaisiTime,false)
						
						xYoteiCount = xYoteiCount + 1
						agInsData(10 + xYoteiCount*4,xIndex) = afGetTime(xKaisiTime,xKaisiTime,true)
						agInsData(11 + xYoteiCount*4,xIndex) = xSetToTime
						
						'予定時間集計
						xKeisan1 = 00 - cint(right(xSetFromTime,2))
						xKeisan2 = 24 - cint(left(xSetFromTime,2))
						if xKeisan1 < 0 then
							xKeisan3 = 1
							xKeisan1 = 60 + xKeisan1
						else
							xKeisan3 = 0
						end if
						
						xYoteiKei = xYoteiKei + ccur((cint(xKeisan2 - xKeisan3) * 60 + xKeisan1) / 60) + (ccur(cint(left(xSetToTime,2)) * 60 + cint(right(xSetToTime,2))) / 60)
					end if
					'-----	
				end if

			end if
					
			agInsData(48,xIndex) = xYoteiKei
		End If
		
		
		xIndex = xIndex + 1
		
	next
	
	'insert関数を呼ぶ
	if Not(afInsDataHibetu()) then exit sub
	
	'必要人時データセット
	if afSetHituyoNinjiData(agstrKaisiTime,agintBunseki) = false then	
		exit sub
	end if
	
	'来客予定人数・売上予算(千円)データセット
	if afSetFotJikanbetuSumData(agstrKaisiTime) = false then	
		exit sub
	end if
	
	'合計フッターデータセット
	if afSetFotTenpoSumData() = false then	
		exit sub
	end if

	if err <> 0 then
		call asErrorHTML(99)
		exit sub
	end if

	'-----ﾜｰｸ抽出SQL
	agstrSQL = "SELECT * , RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) AS 改ページキー "
	agstrSQL = agstrSQL & " ,開始時間 AS ﾌｯﾀｰ用開始時間, " & agstrYoteiJikan & " AS 予定時間表示可否 "
	agstrSQL = agstrSQL & " FROM SVE_日別ｼﾌﾄ表 "
	agstrSQL = agstrSQL & " WHERE SVE_日別ｼﾌﾄ表.SESSIONID = '" & agstrSessionID & "'"
	agstrSQL = agstrSQL & " AND SVE_日別ｼﾌﾄ表.作成日時 = '" & agstrSystemdate & "'"
	agstrSQL = agstrSQL & " ORDER BY 企業CD,店舗CD,部署CD,社員区分,社員CD"
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(2)
'☆☆☆　Satus表示　☆☆☆☆
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "ger070.xml"
	'データ抽出SQL
	xobjSvf.pSql = agstrSQL
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(True, agstrSystemDate)
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

%>
<script language="javascript">
<!--
		parent.fraCommand.asEnablePreviewButton();
		ajSetname('<%= agstrSyainNm %>');
//-->
</script>
<%
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview();")
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
%>
</body>
</html>
<%	
end sub
%>	

<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError :エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/04 Ver 001 版数を001とする  by にしむら
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
	select case apintError
	case 1
		apstrMsg = "該当する社員が存在しませんでした"
	case 2,3
		apstrMsg = "勤怠基本マスタが登録されていません"
	case SQL_DATA_NONE
		apstrMsg = "検索データはありませんでした"
	case SQL_NG,WORK_SET_ERR
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	case SQL_DATA_DEL
		apstrMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
	case else
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
	
	'HTML作成
	%>
	<!--<body onload="frmCommand.submit();afSendSyainNm();setTimeout('csClrRPTSTATUS()',3000);">-->
	<body onload="frmCommand.submit();afSendSyainNm();">
	<table width=100% height=100%>
	<form action="command.asp" method="post" name="frmCommand" target="fraCommand"></form>
	<tr><td align=center valign=center>
		<strong><font color="red"><%=apstrMsg%></font></strong>
	</td></tr></table>
</body>

<script Language="JavaScript">
<!--
	function afSendSyainNm()
	{
		parent.list.idSyainNm.innerText = " " + "<%=agstrSyainNm%>";
	}
//-->
</script>	
</html>
	
<%
	' 操作監視履歴に処理終了を記録
	If CStr(apintError) <> "0" And PG_KANSHI = "ON" Then
		Call cfSrchWriteEndLog(false, agstrSystemDate)
	End If
	
end sub
%>

<%
function afGetTime(byval xMotoTime,byval xTasiTime,byval xFromFlg)
'************************************************************************
'*  関数名　　: Public Sub afGetTime()
'*  版数　　　: 001
'*  機能概要　: 時間(hh:nn)からﾀｲﾑﾃｰﾌﾞﾙの列を求める
'*  引数　　　: xMotoTime:元時間(hh:nn),xTasiTime:足す時間(hh:nn or hhnn)
'*  戻り値　　: xTime:求める時間(hhnn)
'*  備考　　　: 
'*  更新履歴　: 2010/03/23 Ver 001 新規作成 by tamura
'************************************************************************
Dim xRightTime
Dim xLeftTime
Dim xKurisage
	
	xRightTime = 0
	xLeftTime = 0
	xKurisage = 0
	
	xRightTime = cint(right(xMotoTime,2)) - cint(right(xTasiTime,2))
	if cint(xRightTime) < 0 then
		xKurisage = 1
		xRightTime = 100 + xRightTime
	end if
	xLeftTime = cint(left(xMotoTime,2)) - cint(left(xTasiTime,2)) - cint(xKurisage)
	
	if xLeftTime < 0 then
		xLeftTime = 24 + cint(xLeftTime)
	end if	
	
	if cint(xLeftTime) = 0 and cint(xRightTime) = 0 then
		if xFromFlg = true then
			afGetTime = right("00" & xLeftTime,2) & right("00" & xRightTime,2)
		else
			afGetTime = "2400"
		end if
	else
		afGetTime = right("00" & xLeftTime,2) & right("00" & xRightTime,2)
	end if
    
End function
%>

<%
Function afByteStrGet(strVal,xByte)
'************************************************************************
'*  関数名　　: afByteStrGet()
'*  版数　　　: 001
'*  機能概要　: 文字をバイト数で抽出する関数
'*  引数　　　: strVal:文字列,xByte:抽出するバイト数
'*  戻り値　　: afByteStrGet:バイト切抜き文字列
'*  備考　　　: 
'*  更新履歴　: 2010/03/23 Ver 001 新規作成 by tamura
'************************************************************************
     Dim xIndex
     Dim strChr
     Dim xCntByte
     
     xCntByte=0
     If Trim(strVal) <> "" Then
         For xIndex = 1 To Len(strVal)
              strChr = Mid(strVal, xIndex, 1)
             '２バイト文字は＋２
               If (Asc(strChr) And &HFF00) <> 0 Then
                    xCntByte = xCntByte + 2
               Else
                 xCntByte = xCntByte + 1
            End If
            if xCntByte > xByte then
	   			afByteStrGet = left(strVal,xIndex -1)
	   			exit function
            end if
         Next
    End If
     afByteStrGet = strVal
End Function
%>
<%
function afDelDataHibetu()
'************************************************************************
'*  関数名　　: afDelDataHibetu()
'*  版数　　　: 001
'*  機能概要　: 削除
'*  引数　　　: 無
'*  戻り値　　: 無
'*  備考　　　:
'*  更新履歴　: 2010/03/31 新規作成  by tamura
'************************************************************************
Dim xStr

on error resume next

	afDelDataHibetu = false	'戻値初期化

	'ワークテーブルDELETE
	xStr = "DELETE FROM SVE_日別ｼﾌﾄ表 " & _
	       "WHERE SESSIONID = '" & agstrSessionID & "'" & _
	       " AND 作成日時 = '" & agstrSystemdate & "'"

	objConn.EXECUTE xStr
	
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
        call csOutputLogTxt(err.number, "afDelDataHibetu(keisai.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
		call asErrorHTML(99)
		exit function
	end if
	
	afDelDataHibetu = true
	
end function
%>

<%
function afInsDataHibetu()
'************************************************************************
'*  関数名　　: afInsDataHibetu()
'*  版数　　　: 001
'*  機能概要　: 登録
'*  引数　　　: 無
'*  戻り値　　: 無
'*  備考　　　:
'*  更新履歴　: 2007/02/17 新規作成  by 飯塚
'************************************************************************
Dim xStr
Dim xRow			'行番号
Dim xIdx0
dim agstrTaishobi   '対象日
Dim xIndex

on error resume next

	afInsDataHibetu = false	'戻値初期化
	
	agstrTaishobi = left(agstrNengetuFrom,4) & "年" & cint(mid(agstrNengetuFrom,6,2)) & "月" & cint(mid(agstrNengetuFrom,9,2)) & "日(" & Format(agstrNengetuFrom, "AAA")  & ")"
	
	'データ件数分繰り返す
	for xRow = 0 to cfArrayCount(agInsData,2) - 1
		xStr = "INSERT INTO SVE_日別ｼﾌﾄ表 "
		xStr = xStr & "(SESSIONID,作成日時,対象日,企業CD,"
		if agInsData(50,xRow) <> "" then
			xStr = xStr & "企業CDL,"
		end if
		xStr = xStr & "企業名称L,店舗CD,店舗名称,企業名称R,"
		xStr = xStr & "部署CD,部署名称,社員CD,社員名称,社員区分,年月日,勤務区分,"
		for xIndex = 0 to 8
			if agInsData(10 + xIndex * 4,xRow) <> "" then
				xStr = xStr & "予定出勤時間" & (xIndex + 1) & ","
			end if
			if agInsData(11 + xIndex * 4,xRow) <> "" then
				xStr = xStr & "予定退勤時間" & (xIndex + 1) & ","
			end if
			if agInsData(12 + xIndex * 4,xRow) <> "" then
				xStr = xStr & "ｼﾌﾄ出勤時間" & (xIndex + 1) & ","
			end if
			if agInsData(13 + xIndex * 4,xRow) <> "" then
				xStr = xStr & "ｼﾌﾄ退勤時間" & (xIndex + 1) & ","
			end if
		next
		xStr = xStr & "予定表示不可ﾌﾗｸﾞ,ｼﾌﾄ表示不可ﾌﾗｸﾞ,"
		if agInsData(48,xRow) <> "" then
			xStr = xStr & "予定時間, "
		end if
		xStr = xStr & "ｼﾌﾄ時間,開始時間, "
		xStr = xStr & "店舗CD表示,店舗名称表示,社員CD表示,社員名称表示"
		for xIndex = 0 to 23
			if agInsData(57 + xIndex * 3,xRow) <> "" then
				xStr = xStr & ",必要人時_時間別" & (xIndex)
			end if
			if agInsData(58 + xIndex * 3,xRow) <> "" then
				xStr = xStr & ",来客予定人数_時間別" & (xIndex)
			end if
			if agInsData(59 + xIndex * 3,xRow) <> "" then
				xStr = xStr & ",売上予算_時間別" & (xIndex)
			end if
		next
		xStr = xStr & ")VALUES("
		xStr = xStr & "'" & agstrSessionID & "',"      'セッション
		xStr = xStr & "'" & agstrSystemdate & "',"     '作成日時
		xStr = xStr & "'" & agstrTaishobi & "',"       '対象日
		xStr = xStr & agInsData(0,xRow) & ","          '企業CD
		if agInsData(50,xRow) <> "" then
			xStr = xStr & agInsData(50,xRow) & ","         '企業CDL
		end if
		xStr = xStr & "'" & agInsData(51,xRow) & "',"  '企業名称L
		xStr = xStr & agInsData(1,xRow) & ","          '店舗CD
		xStr = xStr & "'" & agInsData(2,xRow) & "',"   '店舗名称
		xStr = xStr & "'" & agInsData(52,xRow) & "',"  '企業名称R
		xStr = xStr & agInsData(3,xRow) & ","          '部署CD
		xStr = xStr & "'" & agInsData(4,xRow) & "',"   '部署名称
		xStr = xStr & agInsData(5,xRow) & ","          '社員CD
		xStr = xStr & "'" & agInsData(6,xRow) & "',"   '社員名称
		xStr = xStr & agInsData(7,xRow) & ","          '社員区分
		xStr = xStr & "'" & Format(agstrNengetuFrom,"YYYYMMDD") & "',"   '年月日
		xStr = xStr & agInsData(9,xRow) & ","          '勤務区分
		for xIndex = 0 to 8
			if agInsData(10 + xIndex * 4,xRow) <> "" then
				xStr = xStr & "'" & agInsData(10 + xIndex * 4,xRow) & "',"          '予定出勤時間1
			end if
			if agInsData(11 + xIndex * 4,xRow) <> "" then
				xStr = xStr & "'" & agInsData(11 + xIndex * 4,xRow) & "',"          '予定退勤時間1
			end if
			if agInsData(12 + xIndex * 4,xRow) <> "" then
				xStr = xStr & "'" & agInsData(12+ xIndex * 4,xRow) & "',"          'ｼﾌﾄ出勤時間1
			end if
			if agInsData(13 + xIndex * 4,xRow) <> "" then
				xStr = xStr & "'" & agInsData(13 + xIndex * 4,xRow) & "',"          'ｼﾌﾄ退勤時間1
			end if
		next
		if agInsData(46,xRow) = "" then
			xStr = xStr & "0,"
		else
			xStr = xStr & agInsData(46,xRow) & ","        '予定表示不可ﾌﾗｸﾞ
		end if
		if agInsData(47,xRow) = "" then
			xStr = xStr & "0,"
		else
			xStr = xStr & agInsData(47,xRow) & ","        'ｼﾌﾄ表示不可ﾌﾗｸﾞ
		end if
		if agInsData(48,xRow) <> "" then
			xStr = xStr & agInsData(48,xRow) & ","        '予定時間
		end if
		xStr = xStr & agInsData(49,xRow) & ","        'シフト時間
		xStr = xStr & agInsData(8,xRow) & "," '開始時間
		xStr = xStr & "'" & agInsData(53,xRow) & "',"        '店舗CD表示
		xStr = xStr & "'" & agInsData(54,xRow) & "'," '店舗名称表示
		xStr = xStr & "'" & agInsData(55,xRow) & "',"        '社員CD表示
		xStr = xStr & "'" & agInsData(56,xRow) & "'" '社員名称表示
		for xIndex = 0 to 23
			if agInsData(57 + xIndex * 3,xRow) <> "" then
				xStr = xStr & "'," & agInsData(57 + xIndex * 3,xRow)           '必要人時_時間別
			end if
			if agInsData(58 + xIndex * 3,xRow) <> "" then
				xStr = xStr & "'," & agInsData(58 + xIndex * 3,xRow)          '来客予定人数_時間別
			end if
			if agInsData(59 + xIndex * 3,xRow) <> "" then
				xStr = xStr & "'," & agInsData(59+ xIndex * 3,xRow)          '売上予算_時間別
			end if
		next
		xStr = xStr & ")"
		
		objConn.EXECUTE xStr

		'HTML作成
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
		    call csOutputLogTxt(err.number, "afInsDataHibetu(keisai.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
			call asErrorHTML(99)
			exit function
		end if
	next
		
	afInsDataHibetu = true	'戻値セット
	
end function
%>

<%
function afSetHituyoNinjiData(apstrKaisiTime,apintBunseki)
'************************************************************************
'*  関数名　　: afSetHituyoNinjiData() 
'*  版数　　　: 001
'*  機能概要　: 必要人時データセット
'*  引数　　　: apstrKaisiTime 開始時間, apintBunseki 分析時間単位(0:時間 ,1:時分単位)
'*  戻り値　　: True:適切,False:不適切
'*  備考　　　: 
'*  更新履歴　: 2010/03/31 Rev.10.3.31 新規作成 by tamura
'************************************************************************
	Dim agstrSQL				'検索SQL文
	Dim xLoopIndex
	Dim xJinjiIndex
	
	afSetHituyoNinjiData = false
	
	On Error Resume Next
	
	xLoopIndex = 0
	xJinjiIndex = 0
	agstrSQL = " UPDATE SVE_日別ｼﾌﾄ表 SET "
	for xLoopIndex = 0 to 23
		if xLoopIndex + cint(apstrKaisiTime) > 23 then
			xJinjiIndex = xLoopIndex + cint(apstrKaisiTime) - 24
		else
			xJinjiIndex = xLoopIndex + cint(apstrKaisiTime)
		end if
		if xLoopIndex = 0 then
			agstrSQL = agstrSQL & " 必要人時_時間別" & xLoopIndex & " = ISNULL(E_日別時間別人員F_" & xJinjiIndex & ".人数,0) "
		else
			agstrSQL = agstrSQL & "," & " 必要人時_時間別" & xLoopIndex & " = ISNULL(E_日別時間別人員F_" & xJinjiIndex & ".人数,0) "
		end if	
	next
	agstrSQL = agstrSQL & " FROM SVE_日別ｼﾌﾄ表 "
	for xLoopIndex = 0 to 23
		if xLoopIndex + cint(apstrKaisiTime) > 23 then
			xJinjiIndex = xLoopIndex + cint(apstrKaisiTime) - 24
		else
			xJinjiIndex = xLoopIndex + cint(apstrKaisiTime)
		end if
		if cint(apintBunseki) = 1 then
			agstrSQL = agstrSQL & " LEFT JOIN (SELECT 企業CD,店舗CD,部署CD,SUM(人数)/2 人数,年月日 FROM E_日別時間別人員F "
		else
			agstrSQL = agstrSQL & " LEFT JOIN (SELECT 企業CD,店舗CD,部署CD,SUM(人数) 人数,年月日 FROM E_日別時間別人員F "
		end if
		agstrSQL = agstrSQL & " WHERE 時間 = " & (xJinjiIndex) 
		agstrSQL = agstrSQL & " GROUP BY 企業CD,店舗CD,部署CD,年月日"
		agstrSQL = agstrSQL & "  ) E_日別時間別人員F_" & xJinjiIndex
		agstrSQL = agstrSQL & " ON SVE_日別ｼﾌﾄ表.企業CD = E_日別時間別人員F_" & xJinjiIndex & ".企業CD "
		agstrSQL = agstrSQL & " AND SVE_日別ｼﾌﾄ表.店舗CD = E_日別時間別人員F_" & xJinjiIndex & ".店舗CD "
		agstrSQL = agstrSQL & " AND SVE_日別ｼﾌﾄ表.部署CD = E_日別時間別人員F_" & xJinjiIndex & ".部署CD "
		agstrSQL = agstrSQL & " AND SVE_日別ｼﾌﾄ表.年月日 = SUBSTRING(E_日別時間別人員F_" & xJinjiIndex & ".年月日,1,4) + SUBSTRING(E_日別時間別人員F_" & xJinjiIndex & ".年月日,6,2) + SUBSTRING(E_日別時間別人員F_" & xJinjiIndex & ".年月日,9,2) "
	next
	agstrSQL = agstrSQL & " WHERE SESSIONID = '" & agstrSessionID & "' "
	agstrSQL = agstrSQL & " AND 作成日時 = '" & agstrSystemdate & "' "
	
	objConn.EXECUTE agstrSQL
	
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
	    call csOutputLogTxt(err.number, "afSetHituyoNinjiData(keisai.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
		call asErrorHTML(99)
		exit function
	end if

	afSetHituyoNinjiData = true
	
end function
%>
<%
function afSetFotJikanbetuSumData(apstrKaisiTime)
'************************************************************************
'*  関数名　　: afSetFotJikanbetuSumData() 
'*  版数　　　: 001
'*  機能概要　: 合計ﾌｯﾀｰ(来客予定人数・売上予算(千円))データセット
'*  引数　　　: apstrKaisiTime 開始時間
'*  戻り値　　: True:適切,False:不適切
'*  備考　　　: 
'*  更新履歴　: 2010/03/31 Rev.10.3.31 新規作成 by tamura
'************************************************************************
	Dim agstrSQL				'検索SQL文
	Dim xLoopIndex
	Dim xJinjiIndex
	
	afSetFotJikanbetuSumData = false
	
	On Error Resume Next

	xLoopIndex = 0
	xJinjiIndex = 0
	agstrSQL = " UPDATE SVE_日別ｼﾌﾄ表 SET "
	for xLoopIndex = 0 to 23
		if xLoopIndex + cint(apstrKaisiTime) > 23 then
			xJinjiIndex = xLoopIndex + cint(apstrKaisiTime) - 24
		else
			xJinjiIndex = xLoopIndex + cint(apstrKaisiTime)
		end if
		if xLoopIndex = 0 then
			agstrSQL = agstrSQL & " 来客予定人数_時間別" & xLoopIndex & " = ISNULL(E_日別時間別人員F_" & xJinjiIndex & ".客数,0) "
		else
			agstrSQL = agstrSQL & "," & " 来客予定人数_時間別" & xLoopIndex & " = ISNULL(E_日別時間別人員F_" & xJinjiIndex & ".客数,0) "
		end if	
		agstrSQL = agstrSQL & "," & " 売上予算_時間別" & xLoopIndex & " = ISNULL(E_日別時間別人員F_" & xJinjiIndex & ".金額,0) "
	next
	agstrSQL = agstrSQL & " FROM SVE_日別ｼﾌﾄ表 "
	for xLoopIndex = 0 to 23
		if xLoopIndex + cint(apstrKaisiTime) > 23 then
			xJinjiIndex = xLoopIndex + cint(apstrKaisiTime) - 24
		else
			xJinjiIndex = xLoopIndex + cint(apstrKaisiTime)
		end if
		agstrSQL = agstrSQL & " LEFT JOIN (SELECT 企業CD,店舗CD,MAX(客数) 客数,MAX(金額) 金額,年月日 FROM "
		agstrSQL = agstrSQL & " (SELECT 企業CD,店舗CD,部署CD,SUM(客数) 客数,SUM(金額) 金額,時間,年月日 FROM E_日別時間別人員F "
		agstrSQL = agstrSQL & " GROUP BY 企業CD,店舗CD,部署CD,時間,年月日) E_日別時間別人員F "
		agstrSQL = agstrSQL & " WHERE 時間 = " & (xJinjiIndex)
		agstrSQL = agstrSQL & " GROUP BY 企業CD,店舗CD,年月日 ) E_日別時間別人員F_" & xJinjiIndex
		agstrSQL = agstrSQL & " ON SVE_日別ｼﾌﾄ表.企業CD = E_日別時間別人員F_" & xJinjiIndex & ".企業CD "
		agstrSQL = agstrSQL & " AND SVE_日別ｼﾌﾄ表.店舗CD = E_日別時間別人員F_" & xJinjiIndex & ".店舗CD "
		agstrSQL = agstrSQL & " AND SVE_日別ｼﾌﾄ表.年月日 = SUBSTRING(E_日別時間別人員F_" & xJinjiIndex & ".年月日,1,4) + SUBSTRING(E_日別時間別人員F_" & xJinjiIndex & ".年月日,6,2) + SUBSTRING(E_日別時間別人員F_" & xJinjiIndex & ".年月日,9,2) "
	next
	agstrSQL = agstrSQL & " WHERE SESSIONID = '" & agstrSessionID & "' "
	agstrSQL = agstrSQL & " AND 作成日時 = '" & agstrSystemdate & "' "
	
	
	objConn.EXECUTE agstrSQL
	
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
	    call csOutputLogTxt(err.number, "afSetFotJikanbetuSumData(keisai.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
		call asErrorHTML(99)
		exit function
	end if

	afSetFotJikanbetuSumData = true
	
end function
%>
<%
function afSetFotTenpoSumData()
'************************************************************************
'*  関数名　　: afSetFotTenpoSumData() 
'*  版数　　　: 001
'*  機能概要　: 合計ﾌｯﾀｰ(来客予定人数、売上予算、人件費)データセット
'*  引数　　　: 無し
'*  戻り値　　: True:適切,False:不適切
'*  備考　　　: 
'*  更新履歴　: 2010/03/31 Rev.10.3.31 新規作成 by tamura
'************************************************************************
	Dim agstrSQL				'検索SQL文
	
	afSetFotTenpoSumData = false
	
	On Error Resume Next

	
	agstrSQL = " UPDATE SVE_日別ｼﾌﾄ表 SET "
	agstrSQL = agstrSQL & " SVE_日別ｼﾌﾄ表.来客予定人数 = ISNULL(A_日別売上予算F.客数,0), "
	agstrSQL = agstrSQL & " SVE_日別ｼﾌﾄ表.売上予算_合計 = ISNULL(A_日別売上予算F.金額,0), "
	select case agintHasuFlg
		case 0	'切上げ
			agstrSQL = agstrSQL & " SVE_日別ｼﾌﾄ表.人件費_合計 = ROUND(ISNULL(E_人員配置F.人件費_計,0) + 0.9,0,1) "
		case 1	'切捨て
			agstrSQL = agstrSQL & " SVE_日別ｼﾌﾄ表.人件費_合計 = ROUND(ISNULL(E_人員配置F.人件費_計,0),0,1) "
		case 2	'四捨五入
			agstrSQL = agstrSQL & " SVE_日別ｼﾌﾄ表.人件費_合計 = ROUND(ISNULL(E_人員配置F.人件費_計,0),0) "
	end select
	agstrSQL = agstrSQL & " FROM SVE_日別ｼﾌﾄ表 "
	agstrSQL = agstrSQL & " LEFT JOIN A_日別売上予算F "
	agstrSQL = agstrSQL & " ON SVE_日別ｼﾌﾄ表.企業CD = A_日別売上予算F.企業CD "
	agstrSQL = agstrSQL & " AND SVE_日別ｼﾌﾄ表.店舗CD = A_日別売上予算F.店舗CD "
	agstrSQL = agstrSQL & " AND SVE_日別ｼﾌﾄ表.年月日 = SUBSTRING(A_日別売上予算F.売上日,1,4) + SUBSTRING(A_日別売上予算F.売上日,6,2) + SUBSTRING(A_日別売上予算F.売上日,9,2) "
	'↓E_月給人件費Fに関する小手先の月給対応実装。応援の考慮はしている。
	agstrSQL = agstrSQL & " LEFT JOIN (SELECT E_人員配置F.企業CD,E_人員配置F.店舗CD,E_人員配置F.年月日,SUM(人件費)"
	agstrSQL = agstrSQL & " + ISNULL((CASE WHEN E_人員配置F.年月日 = MAX(実績月末日) THEN SUM(月末人件費) ELSE SUM(日割人件費) END)"
	agstrSQL = agstrSQL & " * (SUM(E_人員配置F.労働時間)/当日労働時間), 0) AS 人件費_計 "
	agstrSQL = agstrSQL & " FROM (SELECT E_人員配置F.*,実績月末日,月末人件費,日割人件費 FROM E_人員配置F"
	agstrSQL = agstrSQL & " LEFT JOIN E_月給人件費F ON E_月給人件費F.企業CD = E_人員配置F.企業CD AND E_月給人件費F.社員CD = E_人員配置F.社員CD AND E_月給人件費F.年月 = LEFT(E_人員配置F.年月日, 7)"
	agstrSQL = agstrSQL & " ) AS E_人員配置F"
	agstrSQL = agstrSQL & " LEFT JOIN (SELECT 企業CD,店舗CD,年月日,SUM(労働時間) AS 当日労働時間 FROM E_人員配置F GROUP BY 企業CD,店舗CD,年月日) AS 当日配置"
	agstrSQL = agstrSQL & " ON 当日配置.企業CD = E_人員配置F.企業CD AND 当日配置.店舗CD = E_人員配置F.店舗CD AND 当日配置.年月日 = E_人員配置F.年月日"
	IF cint(Request("rdoJugyoin")) <> 2 Then
		agstrSQL = agstrSQL & " INNER JOIN M_社員 ON"
		agstrSQL = agstrSQL & " (E_人員配置F.企業CD = M_社員.企業CD AND E_人員配置F.社員CD = M_社員.社員CD)"
		IF CInt(Request("rdoJugyoin")) = 0 Then
			agstrSQL = agstrSQL & " WHERE M_社員.社員区分 = " & Request("rdoJugyoin")
		End If
		IF CInt(Request("rdoJugyoin")) <> 0 AND Request("rdoJugyoin") <> 2 Then
			agstrSQL = agstrSQL & " WHERE M_社員.社員区分 <> 0 "
		End If
	End If
	agstrSQL = agstrSQL & " GROUP BY  E_人員配置F.企業CD,E_人員配置F.店舗CD,E_人員配置F.年月日,当日配置.当日労働時間 "
	agstrSQL = agstrSQL & " ) E_人員配置F "
	agstrSQL = agstrSQL & " ON SVE_日別ｼﾌﾄ表.企業CD = E_人員配置F.企業CD "
	agstrSQL = agstrSQL & " AND SVE_日別ｼﾌﾄ表.店舗CD = E_人員配置F.店舗CD "
	agstrSQL = agstrSQL & " AND SVE_日別ｼﾌﾄ表.年月日 = SUBSTRING(E_人員配置F.年月日,1,4) + SUBSTRING(E_人員配置F.年月日,6,2) + SUBSTRING(E_人員配置F.年月日,9,2) "
	agstrSQL = agstrSQL & " WHERE SESSIONID = '" & agstrSessionID & "' "
	agstrSQL = agstrSQL & " AND 作成日時 = '" & agstrSystemdate & "' "
	If apblnDegugMode Then
		call csOutputLogTxt(err.number, "afSetFotTenpoSumData(keisai.asp):" & err.Description & "【SQL】" & agstrSQL, "Debug",Session("PROCID"))
	End If
	
	objConn.EXECUTE agstrSQL
	
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
	    call csOutputLogTxt(err.number, "afSetFotTenpoSumData(keisai.asp):" & err.Description & "【SQL】" & agstrSQL, "Error",Session("PROCID"))
		call asErrorHTML(99)
		exit function
	end if	

	afSetFotTenpoSumData = true
	
end function
%>