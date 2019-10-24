<%@ Language=VBScript %>
<% Option Explicit
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="javacreate.asp"-->
<!--#INCLUDE FILE="../../common/cKintai.asp" -->
<!--#INCLUDE FILE="../../common/dispstatus.asp" -->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索条件を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/08/07 Ver 001 版数を001とする  by 山村  
'*                : 2005/09/13 Rev 5.9.22 締制御機能追加に対応 by 安倍
'*                : 2007/02/13 Rev 7.2.13 特定単価UP対応,日給対応 by 山村
'*				  : 2010/10/06 Rev 10.10.6 ｴﾗｰ時背景色変更 by 神田
'*				  : 2010/11/22 Rev 10.11.22 閉店店舗対応 by 土井
'*  　　　　　　　: 2011/02/09 Rev 11.2.9 FCジー機能でエラー表示をした際に検索なしとなる不具合 by M.Iiduka
'*				  : 2011/09/05 Rev 11.9.5 勤怠応援先人件費対応 by 橋本
'*　　　　　      : 2011/10/20 Rev 11.10.20 締制御されているラベル項目に対してシフト反映のバグ修正(社員とPAとで制御が異なる) by M.Iiduka
'*  　　　　　　　: Rev 12.10.27 時間は小数第3位で四捨五入するように修正 by 神田
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = WORK_STYLESHEET %>">
<script type="text/javascript" src="../../../food/common/javascript/jquery.js"></script>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

var subWin
function afOpenWindow()
{
	var url
	var option
	url = 'subwin.asp'

	option = 'width=140,height=180,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}

//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
{
	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}

//-->
</script>
</head>

<%
'□□□□□□□□□□□　変数宣言　□□□□□□□□□□□
	Dim aglngKigyoCd		'企業CD
	Dim aglngTenpoCd		'店舗CD
	Dim agintTenpoCnt		'店舗数
	Dim agstrTenpoInf()		'店舗M
	Dim agintCnt			'検索データ(表示用)
	Dim agstrInf()			'検索データ件数
	Dim agstrToday			'本日度
	Dim	agstrMonth			'今月度
	Dim agstrKinmKbn(6)		'勤務区分名称
	Dim agstrSyainNm		'社員名称
	
	Dim agstrTanTime(3)		'単価開始時間
	Dim agstrChgTime		'日付切替時間
	Dim agstrRndSyukkin		'出勤丸め
	Dim agstrRndRest		'休憩丸め
	
	Dim agstrLastShime		'締F締日
	Dim agstrLastShimePA	'締F締日PA

'Rev 1.3.2
	Dim agintSyuseiKbn		'WEB修正区分(0:全員修正可,1:P/Aのみ修正可,2:全員修正不可)

'ins-sta Rev 5.3.9 by nishimura
	Dim agCntNm(3)			'ｶｳﾝﾄ1～3名称
	Dim agSinyaKbn(3)		'深夜区分1～4
	Dim agTankaTime()		'単価時間テーブル
	Dim agintTankaTimeCnt
	Dim agintJinkenhiTekiyou			'人件費適用区分
	Dim agintShiftHaneiBtnDispFlg		'シフト表示フラグﾞ
	Dim agArrJininHaitiTbl()			'E_人員配置データ
	Dim agArrDispShiftData()			'E_人員配置データの画面表示用
	Dim agblnJininHaitiExistFlg			'人員配置データ存在フラグ
	Dim agblnShiftData					'シフトデータ反映フラグ(行ごと)
	Dim agShiftIdx						'シフトデータ用インデックス
	
	'配列の添字
	Const COL_GYOTAI = 0		'業態CD
	Const COL_TENP = 1			'店舗CD
	Const COL_TEKIYOKBN = 2		'適用区分
	Const COL_TIME1 = 3			'単価1開始時間
	Const COL_TIME2 = 4			'単価2開始時間
	Const COL_TIME3 = 5			'単価3開始時間
	Const COL_TIME4 = 6			'単価4開始時間
	Const COL_DATE_S = 7		'特殊日付FROM
	Const COL_DATE_E = 8		'特殊日付TO
	Const COL_TIME_KBN1 = 9		'単価1区分
	Const COL_TIME_KBN2 = 10	'単価2区分
	Const COL_TIME_KBN3 = 11	'単価3区分
	Const COL_TIME_KBN4 = 12	'単価4区分
	Const COL_TIME_UP1 = 13		'単価1Up幅
	Const COL_TIME_UP2 = 14		'単価2Up幅
	Const COL_TIME_UP3 = 15		'単価3Up幅
	Const COL_TIME_UP4 = 16		'単価4Up幅
	Const COL_SINYA_KBN1 = 17	'深夜区分1
	Const COL_SINYA_KBN2 = 18	'深夜区分2
	Const COL_SINYA_KBN3 = 19	'深夜区分3
	Const COL_SINYA_KBN4 = 20	'深夜区分4
	Const COL_ZAN_KBN = 21		'残業区分
	Const COL_ZAN_UP = 22		'残業Up幅	
	Const COL_BASE_KBN = 23		'基本単価区分
	Const COL_BASE_UP = 24		'基本単価Up幅	
	'agstrinf()配列の添字
	Const INF_SIMEKBN = 27		'締区分
	Const INF_GYOTAI = 28		'業態CD
	Const INF_TIME1 = 29		'単価時間1
	Const INF_TIME2 = 30		'単価時間2
	Const INF_TIME3 = 31		'単価時間3
	Const INF_TIME4 = 32		'単価時間4
	Const INF_TIME_KBN1 = 33	'単価時間区分1
	Const INF_TIME_KBN2 = 34	'単価時間区分2
	Const INF_TIME_KBN3 = 35	'単価時間区分3
	Const INF_TIME_KBN4 = 36	'単価時間区分4
	Const INF_TIME_UP1 = 37		'単価時間UP1
	Const INF_TIME_UP2 = 38		'単価時間UP2
	Const INF_TIME_UP3 = 39		'単価時間UP3
	Const INF_TIME_UP4 = 40		'単価時間UP4
	Const INF_SINYA_KBN1 = 41	'深夜区分1
	Const INF_SINYA_KBN2 = 42	'深夜区分2
	Const INF_SINYA_KBN3 = 43	'深夜区分3
	Const INF_SINYA_KBN4 = 44	'深夜区分4
	Const INF_ZAN_KBN = 45		'残業時間区分
	Const INF_ZAN_UP = 46		'残業時間UP
	Const INF_BASE_KBN = 47		'残業時間区分
	Const INF_BASE_UP = 48		'残業時間UP
'ins-end Rev 5.3.9 

'--add sta Rev 10.10.6---
	Const P_CON_ERR_TABLE = "#ff9999"	'ｴﾗｰ時背景色
'--add end Rev 10.10.6---


'□□□□□□□□□□□　引継情報　□□□□□□□□□□□
	Dim agblnSelect			'検索条件
	Dim agstrDate			'検索日付
	Dim aglngSyainCd		'社員ｺｰﾄﾞ
	Dim agintTenpoKbn		'店舗区分
	Dim agintKintaiKbn		'勤怠修正区分
'' add-sta 2005/09/13 by H.Abe Rev5.9.22
	Dim agKintaiCtrlTbl()	' 勤怠制御情報
'' add-end 2005/09/13 by H.Abe Rev5.9.22
'Const CON_DEBUG="Debug"
Const CON_DEBUG=""
	
	call Main()
    'データベース接続解除
	call cfCloseDatabase

Sub Main()

	'ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ ---s
	call csOutputLogTxt(err.number, "Main(list.asp):処理開始", CON_DEBUG,"gbf050")
	'ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ ---e	

	'セッションチェック
	If Not cfSessionCheck_t Then
		Exit Sub
	End If
	
	If Request("shiftHanei") = "" Then
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_H()
	apcntStatus = 20
'☆☆☆　Satus表示　☆☆☆☆
	End If

	'データベース接続
	if not(cfConnectDatabase) then
		'エラーログ
		call csOutputLogTxt(err.number, "cfConnectDatabase(list.asp):DB接続失敗" , "Error", "gbf050")
		call asErrorHTML(99)	
		exit sub
	end if
	
	'ins-sta Rev 5.3.9 by nishimura FC対応
	aglngKigyoCd = Request("selKigyoList")
	aglngTenpoCd = Request("hidTenpo")
	'aglngKigyoCd = Session("wk_ComCD")			'企業CD
	'aglngTenpoCd = Request("selTenpo")			'店舗CD
	'ins-end Rev 5.3.9 
	
	'Rev 10.11.22
	if Request("selTenpo") <> "" or Request("selTenpo") = "NOSELECT" then
		aglngTenpoCd = Request("selTenpo")
	end if

	agblnSelect = cint(Request("selSearch"))	'検索条件
	aglngSyainCd = Request("txtSyainCd")		'社員CD
	agintTenpoKbn = Request("hidTenpoKbn")		'店舗区分
	agintKintaiKbn = Request("hidKintaiKbn")	'勤怠修正区分

'' add-sta 2005/09/13 by H.Abe Rev5.9.22
	' M_勤怠ｺﾝﾄﾛｰﾙから勤怠制御情報を取得
	If afGetKintaiCtrlData() = False Then Exit Sub
'' add-end 2005/09/13 by H.Abe Rev5.9.22

	call asSetKinmuKbn	'勤務区分ｾｯﾄ

	'シフトデータ反映フラグ初期化
	agblnShiftData = False
	'シフト反映/シフト上書反映ボタン押下時(日別入力または社員別入力)
	If Request("shiftHanei") <> "" Then
		
		agintShiftHaneiBtnDispFlg = Request("hidShiftHaneiBtnDispFlg")
		agintCnt = Request("hidagintCnt")
		
		'シフトデータ取得
		If Not afGetJininHaitiData() Then
			Exit Sub
		End If
		
		'シフトデータが存在する場合
		If agblnJininHaitiExistFlg Then
			'表示用に整形
			If Not afMakeDispShiftData() Then
				Exit Sub
			End If
		End If
				
	End If

	select case agblnSelect 
	case 0 
	'日別入力
		agstrDate = cfFormatDate(Request("selYear"),Request("selMonth"),Request("selDay"))	
		if not(asGetSyainData()) then exit sub	'ﾃﾞｰﾀ取得

		'シフト反映/シフト上書反映ボタン押下時
		If Request("shiftHanei") <> "" Then
			Call asSetDispData(agblnSelect)
		End If

		call asEditHTML_DATE		'画面表示
	case 1
	'社員別入力
		agstrDate = Request("selYear") & "/" & right("0" & Request("selMonth"),2)		
		if not(asGetDateData()) then exit sub	'ﾃﾞｰﾀ取得

		'シフト反映/シフト上書反映ボタン押下時
		If Request("shiftHanei") <> "" Then
			Call asSetDispData(agblnSelect)
		End If

		call asEditHTML_SYAIN		'画面表示
	case 8,9
	'エラー入力＆日付跨ぎ入力
		if not(asGetErrorData()) then exit sub	'ﾃﾞｰﾀ取得

		call asEditHTML_ERROR
	end select
	
end sub
%>

<%
function asGetErrorData() 
'************************************************************************
'*  関数名　　: asGetErrorData()
'*  版数　　　: 001
'*  機能概要　: 表示ﾃﾞｰﾀ取得(エラーデータ)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/08/20 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2002/03/26 Rev 1.3.2 「修正区分」対応　By J.Yamaguchi
'*  　　　　　: 2011/02/09 Rev 11.2.9 FCジー機能でエラー表示をした際に検索なしとなる不具合 by M.Iiduka
'*			  : 2011/09/05 Rev 11.9.5 勤怠応援先人件費対応 by 橋本
'************************************************************************
Dim apstrDateFrom      '検索開始日付
Dim apstrDateTo        '検索終了日付
Dim apintTemp
Dim apstrTemp()
Dim apstrSearch			'検索条件
Dim apCnt
Dim apintindex
Dim apKekka()
Dim apIdx

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

    asGetErrorData = False   '戻値初期
	
'ins-sta Rev 5.3.9 by nishimura M_勤怠基本からｶｳﾝﾄ１～３名称、深夜区分1～4取得
	xStr = "SELECT 締日,日付切替時刻,単価1開始時間,単価2開始時間,単価3開始時間,単価4開始時間" & _
			",出勤時間,休憩時間,WEB修正区分" & _
			",ｶｳﾝﾄ1名称,ｶｳﾝﾄ2名称,ｶｳﾝﾄ3名称,深夜区分1,深夜区分2,深夜区分3,深夜区分4 " & _
			",人件費適用区分,ｼﾌﾄ反映ﾌﾗｸﾞ " & _
			" FROM M_勤怠基本 WHERE 企業CD = " & aglngKigyoCd

'Rev 1.3.2 2002/03/26 WEB修正区分追加
'	xStr = "SELECT 締日,日付切替時刻,単価1開始時間,単価2開始時間,単価3開始時間,単価4開始時間,出勤時間,休憩時間,WEB修正区分 FROM M_勤怠基本 WHERE 企業CD = " & aglngKigyoCd
'ins-end Rev 5.3.9 by nishimura
	
	select case cfMkArraySearchData(xStr,apintTemp,apstrTemp,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asGetErrorData(list.asp):" & err.Description & "【SQL】:" & xStr, "Error", "gbf050")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(2)
		exit function
	end select
 
	agstrChgTime = apstrTemp(1,0)
	agstrTanTime(0) = apstrTemp(2,0)
	agstrTanTime(1) = apstrTemp(3,0)
	agstrTanTime(2) = apstrTemp(4,0)
	agstrTanTime(3) = apstrTemp(5,0)
	agstrRndSyukkin = apstrTemp(6,0)
	agstrRndRest = apstrTemp(7,0)
	
	agintJinkenhiTekiyou = apstrTemp(16,0)
	agintShiftHaneiBtnDispFlg = apstrTemp(17,0)


'Rev 1.3.2 2002/03/26 WEB修正区分追加
	agintSyuseiKbn= apstrTemp(8,0)	'修正区分
	
'ins-sta Rev 5.3.9 by nishimura M_勤怠基本からｶｳﾝﾄ１～３名称、深夜区分1～4、日付切替取得
	for apIdx = 1 to 3
		if apstrTemp(8 + apIdx,0) = "" or IsNull(apstrTemp(8 + apIdx,0)) = true then
			agCntNm(apIdx) = "ｶｳﾝﾄ" & cstr(apIdx)
		else
			agCntNm(apIdx) = apstrTemp(8 + apIdx,0)
		end if
	next
	for apIdx = 1 to 4
		agSinyaKbn(apIdx - 1) = apstrTemp(11 + apIdx,0)
	next
	'M_単価時間設定を抽出
	if afGetTankaTime("","") = false then
		exit function
	end if
'ins-end Rev 5.3.9

    '日別入力
    apstrDateFrom = Format(DateAdd("d", -7, agstrDate), "yyyy/mm/dd")    'ｼｽﾃﾑ日付1週間前
    apstrDateTo = Format(DateAdd("d", 6, agstrDate), "yyyy/mm/dd")       'ｼｽﾃﾑ日付1週間後
    'SQL
    
'ins-sta Rev 5.3.9 by nishimura
    'apstrSearch = "(CASE WHEN 新店舗開始日<='" & Format(agstrDate, "yyyy/mm/dd") & "' THEN 新店舗CD ELSE M_社員.店舗CD END) = " & aglngTenpoCd
    if ccur(aglngKigyoCd)<>ccur(Session("Wk_ComCD")) then
		apstrSearch = "(CASE WHEN 新店舗開始日<= B_勤怠F.年月日 THEN 新店舗CD ELSE M_社員.店舗CD END) = " & cint(Right(aglngTenpoCd,4))
	else
		apstrSearch = "(CASE WHEN 新店舗開始日<= B_勤怠F.年月日 THEN 新店舗CD ELSE M_社員.店舗CD END) = " & aglngTenpoCd
	end if
'ins-end Rev 5.3.9    
 

 '☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

   
    xStr = "SELECT B_勤怠F.年月日,M_社員.社員CD,M_社員.氏名," & _
 		   "(CASE WHEN M_社員.社員区分=0 THEN '社' ELSE CASE WHEN M_社員.社員区分=1 THEN 'Ｐ' ELSE 'Ａ' END END) AS 社員区分," & _
           "(CASE WHEN 勤務区分 IS NULL THEN 2 ELSE 勤務区分 END) AS 勤区," & _
           "出勤時間,退勤時間,休憩1開始時間,休憩1終了時間,休憩2開始時間,休憩2終了時間,休憩3開始時間,休憩3終了時間," & _
           "(CASE WHEN 単価1時間 IS NULL THEN 0 ELSE 単価1時間 END) AS 単価1時間," & _
           "(CASE WHEN 単価2時間 IS NULL THEN 0 ELSE 単価2時間 END) AS 単価2時間," & _
           "(CASE WHEN 単価3時間 IS NULL THEN 0 ELSE 単価3時間 END) AS 単価3時間," & _
           "(CASE WHEN 単価4時間 IS NULL THEN 0 ELSE 単価4時間 END) AS 単価4時間," & _
           "(CASE WHEN 実労働時間 IS NULL THEN 0 ELSE 実労働時間 END) AS 実労働時間," & _
           "休憩1時間,休憩2時間,休憩3時間, " & _
           "(CASE WHEN 新店舗開始日<=B_勤怠F.年月日 THEN 新店舗CD ELSE M_社員.店舗CD END) AS 店舗CD, " & _
           "(CASE WHEN 新店舗開始日<=B_勤怠F.年月日 THEN 新部署CD ELSE M_社員.部署CD END) AS 部署CD, "
	if aglngTenpoCd <> "NOSELECT" then
		xStr = xStr & _
			   "(CASE WHEN " & apstrSearch & " THEN 0 ELSE 1 END)  as 応援区分, " 
    else
		xStr = xStr & "0 AS 応援区分, "
	end if
	
	'ins-sta Rev 5.3.9 by nishimura ｶｳﾝﾄ１～３取得、店舗単位に締チェックをするよう変更、業態取得
	xStr = xStr & "M_社員.社員区分 " & _
		",ｶｳﾝﾄ1,ｶｳﾝﾄ2,ｶｳﾝﾄ3" & _
		",勤怠締集計CHK.店舗締年月" & _
		",勤怠締企業CHK.企業締年月 " & _
		",(CASE WHEN M_社員.社員区分=0 THEN M_勤怠基本2.締日 ELSE 締日PA END) AS 締日" & _
		",(CASE WHEN M_社員.社員区分=0 THEN M_勤怠基本2.月度ﾌﾗｸﾞ ELSE 月度ﾌﾗｸﾞPA END) AS 月度ﾌﾗｸﾞ " & _
		",M_店舗2.業態CD "
	xStr = xStr & _
	   "FROM B_勤怠F INNER JOIN M_社員 " & _
       "ON M_社員.社員CD = B_勤怠F.社員CD AND M_社員.企業CD = B_勤怠F.企業CD "
         
    'B_勤怠Fから対象社員のデータを抽出
    xStr = xStr & "LEFT JOIN "
    xStr = xStr & " (SELECT 社員CD,企業CD,Max(年月) AS 店舗締年月"
    xStr = xStr & " FROM B_勤怠締集計F"
    xStr = xStr & ""
    xStr = xStr & " GROUP BY 社員CD,企業CD "
    xStr = xStr & " ) AS 勤怠締集計CHK "
    xStr = xStr & " ON M_社員.企業CD = 勤怠締集計CHK.企業CD"
    xStr = xStr & " AND M_社員.社員CD = 勤怠締集計CHK.社員CD "
        
    'B_勤怠Fから対象社員の企業データを抽出
    xStr = xStr & "LEFT JOIN"
    xStr = xStr & " (SELECT B_勤怠締F.企業CD, B_勤怠締F.店舗CD,社員CD"
    xStr = xStr & " ,(CASE WHEN M_社員2.社員区分 = 0 THEN B_勤怠締F.締年月度 ELSE B_勤怠締F.締年月度PA END) AS 企業締年月"
    xStr = xStr & " FROM B_勤怠締F"
        
    xStr = xStr & " LEFT JOIN"
    xStr = xStr & " (SELECT 企業CD,社員CD,社員区分"
    xStr = xStr & " FROM M_社員"
    xStr = xStr & " ) AS M_社員2"
    xStr = xStr & " ON  B_勤怠締F.企業CD =M_社員2.企業CD"
    xStr = xStr & " WHERE 店舗CD = 0"
    xStr = xStr & " ) AS 勤怠締企業CHK"
    xStr = xStr & " ON M_社員.企業CD = 勤怠締企業CHK.企業CD"
    xStr = xStr & " AND M_社員.社員CD = 勤怠締企業CHK.社員CD"
		
	xStr = xStr & " LEFT JOIN"
	xStr = xStr & " (SELECT 企業CD,締日,月度ﾌﾗｸﾞ, 締日PA, 月度ﾌﾗｸﾞPA"
	xStr = xStr & " FROM M_勤怠基本"
	xStr = xStr & " ) AS M_勤怠基本2"
	xStr = xStr & " ON M_勤怠基本2.企業CD = B_勤怠F.企業CD "

    '業態コード取得
    xStr = xStr & "LEFT JOIN"
    xStr = xStr & " (SELECT 企業CD,店舗CD,業態CD"
    xStr = xStr & " FROM M_店舗) AS M_店舗2"
    xStr = xStr & " ON M_社員.企業CD = M_店舗2.企業CD"
	xStr = xStr & " AND " & "(CASE WHEN M_社員.新店舗開始日<= B_勤怠F.年月日 THEN M_社員.新店舗CD ELSE M_社員.店舗CD END) = M_店舗2.店舗CD "
	
    xStr = xStr & "WHERE M_社員.企業CD = " & aglngKigyoCD & " "
        
    '締処理されていないデータを抽出
    xStr = xStr & " AND ("
    xStr = xStr & " B_勤怠F.年月日 > [dbo].[fn_GetGetsudoShimebi](IsNull(CASE WHEN 勤怠締集計CHK.店舗締年月='' THEN NULL ELSE 勤怠締集計CHK.店舗締年月 END, '1999/01')"
    xStr = xStr & " ,CASE WHEN M_社員.社員区分=0 THEN M_勤怠基本2.締日 ELSE 締日PA END"
    xStr = xStr & " ,CASE WHEN M_社員.社員区分=0 THEN M_勤怠基本2.月度ﾌﾗｸﾞ ELSE 月度ﾌﾗｸﾞPA END"
    xStr = xStr & " )"
    xStr = xStr & " AND"
    xStr = xStr & " B_勤怠F.年月日 > [dbo].[fn_GetGetsudoShimebi](IsNull(CASE WHEN 勤怠締企業CHK.企業締年月='' THEN NULL ELSE 勤怠締企業CHK.企業締年月 END, '1999/01')"
    xStr = xStr & " ,CASE WHEN M_社員.社員区分=0 THEN M_勤怠基本2.締日 ELSE 締日PA END"
    xStr = xStr & " ,CASE WHEN M_社員.社員区分=0 THEN M_勤怠基本2.月度ﾌﾗｸﾞ ELSE 月度ﾌﾗｸﾞPA END"
    xStr = xStr & " ))"

'		xStr = xStr & "M_社員.社員区分 " & _
'	       "FROM B_勤怠F INNER JOIN M_社員 " & _
'          "ON M_社員.社員CD = B_勤怠F.社員CD AND M_社員.企業CD = B_勤怠F.企業CD " & _
'           "WHERE M_社員.企業CD = " & aglngKigyoCD & " "
	'ins-end Rev 5.3.9
	
           
    '2002/09/19 追加 miyagi
    if agblnSelect = 9 then
    'エラー時
	 	xStr = xStr & "AND 実労働時間 <= 0 " & _
	 				  "AND (勤務区分 = 0 OR 勤務区分 = 1) "
    else
    '日付跨ぎ時
    
'ins-sta Rev 5.3.9 by nishimura
	 	xStr = xStr & "AND 実労働時間 > 0 " & _
	 				  "AND ((出勤時間 >= 退勤時間 and (出勤時間 <= '" & agstrChgTime & "' or 退勤時間 >= '" & agstrChgTime & "')) or " & _
	 				  "(出勤時間 < 退勤時間 and 出勤時間 <= '" & agstrChgTime & "' and 退勤時間 >='" & agstrChgTime & "')) "
'	 	xStr = xStr & "AND 実労働時間 > 0 " & _
'	 				  "AND ((出勤時間 >= 退勤時間 and (出勤時間 <= '" & agstrChgTime & "' or 退勤時間 >= '" & agstrChgTime & "')) or " & _
'	 				  "(出勤時間 < 退勤時間 and 出勤時間 <= '" & agstrChgTime & "' and 退勤時間 >='" & agstrChgTime & "')) " & _
'	 				  "AND 年月日 > CASE WHEN M_社員.社員区分 = 0 THEN '" & REQUEST("hidShimeDay") & "' ELSE '" & REQUEST("hidShimeDayPA") & "' END " 
'ins-end Rev 5.3.9

    end if
	
	if aglngTenpoCd <> "NOSELECT" then
	'店舗選択時   
		if ccur(aglngKigyoCd)<>ccur(Session("Wk_ComCD")) then
			xStr = xStr & "AND (B_勤怠F.店舗CD = " & cint(Right(aglngTenpoCd,4)) & " OR (M_社員.応援区分=1 AND (入力店舗CD = " & cint(Right(aglngTenpoCd,4)) & " OR 入力店舗CD IS NULL))) " 
		else
			xStr = xStr & "AND (B_勤怠F.店舗CD = " & aglngTenpoCd & " OR (M_社員.応援区分=1 AND (入力店舗CD = " & aglngTenpoCd & " OR 入力店舗CD IS NULL))) " 
		end if
	end if
    if aglngSyainCd <> "" then
    '社員ｺｰﾄﾞ検索時
		xStr = xStr & "AND (M_社員.社員CD = " & aglngSyainCd & ") " 
    end if
        
    xStr = xStr & "ORDER BY M_社員.応援区分,B_勤怠F.年月日,M_社員.社員CD"
	
    '社員M検索
	select case cfMkArraySearchData(xStr,agintCnt,apKekka,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asGetErrorData(list.asp):" & err.Description & "【SQL】:" & xStr, "Error", "gbf050")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(3)

		exit function
	case SQL_SUCCESS
		if agintTenpoKbn = 0 and agintKintaiKbn = 1 then	'店舗起動時＆勤怠修正区分=１
			for apintindex = 0 to ubound(apKekka,2)
				if apKekka(3,apintindex) <> "社" then
					apCnt = apCnt + 1
					
					'ins-sta Rev 5.3.9 by nishimura 単価時間1～4、区分1～4、UP幅1～4、深夜区分1～4、残業区分、残業Up幅を追加
					redim preserve agstrInf(ubound(apKekka) + 20,apCnt-1)
					'redim preserve agstrInf(ubound(apKekka),apCnt-1)
					
					for apIdx = 0 to ubound(apKekka)
						
						if apIdx = INF_GYOTAI + 4 then
							'業態CD
							agstrInf(INF_GYOTAI + 4,apCnt-1) = apKekka(apIdx,apintindex)
							'単価時間１～４をセット
							'引数：店舗、業態、対象日付、祝祭日チェック、単価時間１～４、区分、UP幅、深夜区分１～４、残業区分１～４、残業UP幅
							if afSetTankaTime(agstrInf(21,apintindex),agstrInf(INF_GYOTAI + 4,apintindex),agstrInf(0,apintindex),"", _
									agstrInf(INF_TIME1 + 4,apintindex),agstrInf(INF_TIME2 + 4,apintindex),agstrInf(INF_TIME3 + 4,apintindex),agstrInf(INF_TIME4 + 4,apintindex), _
									agstrInf(INF_TIME_KBN1 + 4,apintindex),agstrInf(INF_TIME_KBN2 + 4,apintindex),agstrInf(INF_TIME_KBN3 + 4,apintindex),agstrInf(INF_TIME_KBN4 + 4,apintindex), _
									agstrInf(INF_TIME_UP1 + 4,apintindex),agstrInf(INF_TIME_UP2 + 4,apintindex),agstrInf(INF_TIME_UP3 + 4,apintindex),agstrInf(INF_TIME_UP4 + 4,apintindex), _
									agstrInf(INF_SINYA_KBN1 + 4,apintindex),agstrInf(INF_SINYA_KBN2 + 4,apintindex),agstrInf(INF_SINYA_KBN3 + 4,apintindex),agstrInf(INF_SINYA_KBN4 + 4,apintindex), _
									agstrInf(INF_ZAN_KBN + 4,apintindex),agstrInf(INF_ZAN_UP + 4,apintindex), _
									agstrInf(INF_BASE_KBN + 4,apintindex),agstrInf(INF_BASE_UP + 4,apintindex)) = false then
								exit function
							end if
						else
							agstrInf(apIdx,apCnt-1) = apKekka(apIdx,apintindex)
					
						end if
						'agstrInf(apIdx,apCnt-1) = apKekka(apIdx,apintindex)
					'ins-end Rev 5.3.9
					
					next
				end if
			next
			if apCnt = 0 then
				call asDisplayMsg(4)
				exit function
			end if
			agintCnt = apCnt
		else
		
			'ins-sta Rev 5.3.9 by nishimura 単価時間1～4、区分1～4、UP幅1～4、深夜区分1～4、残業区分、残業Up幅を追加
			redim agstrInf(ubound(apKekka) + 20,ubound(apKekka,2))
			
			for apintindex = 0 to ubound(apKekka,2)
				
				for apIdx = 0 to ubound(apKekka)
						
					if apIdx = INF_GYOTAI + 4 then
						'業態CD
						agstrInf(INF_GYOTAI + 4,apintindex) = apKekka(apIdx,apintindex)
						'単価時間１～４をセット
						'引数：店舗、業態、対象日付、単価時間１～４、区分、UP幅、深夜区分１～４、残業区分、残業UP幅
						if afSetTankaTime(agstrInf(21,apintindex),agstrInf(INF_GYOTAI + 4,apintindex),agstrInf(0,apintindex),"", _
								agstrInf(INF_TIME1 + 4,apintindex),agstrInf(INF_TIME2 + 4,apintindex),agstrInf(INF_TIME3 + 4,apintindex),agstrInf(INF_TIME4 + 4,apintindex), _
								agstrInf(INF_TIME_KBN1 + 4,apintindex),agstrInf(INF_TIME_KBN2 + 4,apintindex),agstrInf(INF_TIME_KBN3 + 4,apintindex),agstrInf(INF_TIME_KBN4 + 4,apintindex), _
								agstrInf(INF_TIME_UP1 + 4,apintindex),agstrInf(INF_TIME_UP2 + 4,apintindex),agstrInf(INF_TIME_UP3 + 4,apintindex),agstrInf(INF_TIME_UP4 + 4,apintindex), _
								agstrInf(INF_SINYA_KBN1 + 4,apintindex),agstrInf(INF_SINYA_KBN2 + 4,apintindex),agstrInf(INF_SINYA_KBN3 + 4,apintindex),agstrInf(INF_SINYA_KBN4 + 4,apintindex), _
								agstrInf(INF_ZAN_KBN + 4,apintindex),agstrInf(INF_ZAN_UP + 4,apintindex), _
								agstrInf(INF_BASE_KBN + 4,apintindex),agstrInf(INF_BASE_UP + 4,apintindex)) = false then
							exit function
						end if

					else
						agstrInf(apIdx,apintindex) = apKekka(apIdx,apintindex)
					
					end if
					
				next
				
			next
			
		end if
	end select
	
	if aglngSyainCd <> "" then
		agstrSyainNm = agstrInf(2,0)	'社員名称
	end if
	
	asGetErrorData = true	'戻値設定  
    
End Function
%>

<%
function asGetDateData() 
'************************************************************************
'*  関数名　　: asGetDateData()
'*  版数　　　: 2.0.0
'*  機能概要　: 表示ﾃﾞｰﾀ取得(社員別)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/08/09 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2002/03/26 Rev 1.3.2 「修正区分」対応　By J.Yamaguchi
'*			  : 2011/09/05 Rev 11.9.5 勤怠応援先人件費対応 by 橋本
'************************************************************************
Dim apstrDateFrom		'検索開始日付
Dim apstrDateTo			'検索終了日付
Dim apstrStartDay		'入力月度開始日
Dim apstrEndDay			'入力月度終了日
Dim apintTemp			'Temp変数
Dim apstrTemp()			'Temp配列
Dim apstrTempDay		'Temp日付(ﾙｰﾌﾟ用)
Dim apstrEnd			'表示最終日付
Dim	apstrSDay			'新店開始日
Dim aplngNewTenpo		'新店舗CD
Dim	aplngOldTenpo		'旧店舗CD
Dim aplngNewBusyo		'新部署CD
Dim	aplngOldBusyo		'旧部署CD
Dim apintOuenKbn
Dim xIdx				'ｶｳﾝﾀ
Dim xIdx2				'ｶｳﾝﾀ
Dim apblnFlg
Dim aplngTenpo
Dim apstrSearch			'検索条件
Dim apstrSyaiKbn		'社員区分
Dim apintindex
Dim apCnt
'ins-sta Rev 5.3.9 by nishimura
Dim apstrNewSimekbn		'"1":勤怠締済み(新店舗用)
Dim apstrOldSimekbn		'"1":勤怠締済み(旧店舗用)
Dim apstrNewGyotaiCd	'業態コード(新店舗用)
Dim apstrOldGyotaiCd	'業態コード(旧店舗用)
Dim apstrHoriday		'"1":祝祭日
'ins-end Rev 5.3.9

    asGetDateData = False   '戻値初期化
    
	If Request("shiftHanei") = "" Then
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	End If

'ins-sta Rev 5.3.9 by nishimura M_勤怠基本からｶｳﾝﾄ１～３名称、深夜区分1～4取得取得
	xStr = "SELECT (CASE WHEN 社員区分=0 THEN 締日 ELSE 締日PA END)," & _
	       "日付切替時刻,単価1開始時間,単価2開始時間,単価3開始時間,単価4開始時間,出勤時間,休憩時間," & _
	       "(CASE WHEN 社員区分=0 THEN 月度ﾌﾗｸﾞ ELSE 月度ﾌﾗｸﾞPA END), " & _
	       "(CASE WHEN 社員区分=0 THEN 締年月度 ELSE 締年月度PA END),社員区分,WEB修正区分 " & _
	       ",ｶｳﾝﾄ1名称,ｶｳﾝﾄ2名称,ｶｳﾝﾄ3名称,深夜区分1,深夜区分2,深夜区分3,深夜区分4 " & _
	       ",人件費適用区分,ｼﾌﾄ反映ﾌﾗｸﾞ " &_
	       "FROM (M_勤怠基本 INNER JOIN M_社員 ON M_社員.企業CD = M_勤怠基本.企業CD) " & _
	       "LEFT JOIN B_勤怠締F ON B_勤怠締F.企業CD = M_勤怠基本.企業CD " & _
	       "WHERE M_勤怠基本.企業CD = " & aglngKigyoCd & " AND 社員CD = " & aglngSyainCd	
	
'Rev 1.3.2 2002/03/26 WEB修正区分追加
'	xStr = "SELECT 締日,日付切替時刻,単価1開始時間,単価2開始時間,単価3開始時間,単価4開始時間,出勤時間,休憩時間,月度ﾌﾗｸﾞ FROM M_勤怠基本 WHERE 企業CD = " & aglngKigyoCd
'	xStr = "SELECT (CASE WHEN 社員区分=0 THEN 締日 ELSE 締日PA END)," & _
'	       "日付切替時刻,単価1開始時間,単価2開始時間,単価3開始時間,単価4開始時間,出勤時間,休憩時間," & _
'	       "(CASE WHEN 社員区分=0 THEN 月度ﾌﾗｸﾞ ELSE 月度ﾌﾗｸﾞPA END), " & _
'	       "(CASE WHEN 社員区分=0 THEN 締年月度 ELSE 締年月度PA END),社員区分,WEB修正区分 " & _
'	       "FROM (M_勤怠基本 INNER JOIN M_社員 ON M_社員.企業CD = M_勤怠基本.企業CD) " & _
'	       "LEFT JOIN B_勤怠締F ON B_勤怠締F.企業CD = M_勤怠基本.企業CD " & _
'	       "WHERE M_勤怠基本.企業CD = " & aglngKigyoCd & " AND 社員CD = " & aglngSyainCd
	
'ins-end Rev 5.3.9
	       
	select case cfMkArraySearchData(xStr,apintTemp,apstrTemp,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asGetDateData(list.asp):" & err.Description & "【SQL】:" & xStr, "Error", "gbf050")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(2)
		exit function
	end select
 
	agstrChgTime = apstrTemp(1,0)		'日付切替時刻
	agstrTanTime(0) = apstrTemp(2,0)	'単価1開始時間
	agstrTanTime(1) = apstrTemp(3,0)	'単価2開始時間
	agstrTanTime(2) = apstrTemp(4,0)	'単価3開始時間
	agstrTanTime(3) = apstrTemp(5,0)	'単価4開始時間
	agstrRndSyukkin = apstrTemp(6,0)	'出勤時間
	agstrRndRest = apstrTemp(7,0)		'休憩時間
	apstrSyaiKbn = apstrTemp(10,0)		'社員区分
	agintJinkenhiTekiyou = apstrTemp(19,0)
	agintShiftHaneiBtnDispFlg = apstrTemp(20,0)

	if cint(agintTenpoKbn) = 0 and cint(agintKintaiKbn) = 1 and cint(apstrSyaiKbn) = 0 then	'店舗起動時＆勤怠修正区分=１＆社員
		call asDisplayMsg(4)
		exit function
	end if
	
'Rev 1.3.2 2002/03/26 WEB修正区分追加
	agintSyuseiKbn = apstrTemp(11,0)	'修正区分
	
'ins-sta Rev 5.3.9 by nishimura M_勤怠基本からｶｳﾝﾄ１～３名称取得
	for xIdx = 1 to 3
		if apstrTemp(11 + xIdx,0) = "" or IsNull(apstrTemp(11 + xIdx,0)) = true then
			agCntNm(xIdx) = "ｶｳﾝﾄ" & cstr(xIdx)
		else
			agCntNm(xIdx) = apstrTemp(11 + xIdx,0)
		end if
	next
	for xIdx = 1 to 4
		agSinyaKbn(xIdx - 1)= apstrTemp(13 + xIdx,0)
	next
'ins-end Rev 5.3.9 by nishimura

	if isNull(apstrTemp(9,0)) or apstrTemp(9,0)="" then		
		 apstrTemp(9,0)="1900/01"		'最終締日(月度）
	end if

    call csGetGetudoDate(agstrDate,cint(apstrTemp(0,0)),cint(apstrTemp(8,0)),apstrStartDay,apstrEndDay)			'月度開始日･終了日取得
    call csGetGetudoDate(apstrTemp(9,0),cint(apstrTemp(0,0)),cint(apstrTemp(8,0)),apstrTempDay,agstrLastShime)	'月度開始日･終了日取得(最終締月度)
	agstrLastShimePA = agstrLastShime
    
    call csGetTodayDate(now,agstrChgTime,agstrToday)	'当日度取得
    apstrDateFrom = Format(DateAdd("d", -7, apstrStartDay), "yyyy/mm/dd")       '入力月度の1週間前
    apstrDateTo = Format(DateAdd("d", 7, apstrEndDay), "yyyy/mm/dd")            '入力月度の1週間後
	
	erase apstrTemp

	If Request("shiftHanei") = "" Then
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	End If
	
	xStr = "SELECT 新店舗開始日,店舗CD,部署CD,新店舗CD,新部署CD,氏名,応援区分 " & _
		   "FROM M_社員 WHERE 企業CD = " & aglngKigyoCd & " AND 社員CD = " & aglngSyainCd

	if aglngTenpoCd<>"NOSELECT" and ccur(aglngKigyoCd)=ccur(Session("Wk_ComCD")) then
	'if aglngTenpoCd<>"NOSELECT" then
			xStr = xStr & " AND ((CASE WHEN 新店舗開始日<='" & Format(apstrDateTo, "yyyy/mm/dd") & "' THEN 新店舗CD ELSE M_社員.店舗CD END) = " & aglngTenpoCd & _
				      " OR (CASE WHEN 新店舗開始日>'" & Format(apstrDateFrom, "yyyy/mm/dd") & "' THEN M_社員.店舗CD ELSE 新店舗CD END) = " & aglngTenpoCd & ") " 
	end if

	select case cfMkArraySearchData(xStr,apintTemp,apstrTemp,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asGetDateData(list.asp):" & err.Description & "【SQL】:" & xStr, "Error", "gbf050")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
	    if cstr(Session("WK_ComType"))= con_tenpo and agintSyuseiKbn = "1" then
			call asDisplayMsg(4)
		else
			call asDisplayMsg(1)
		end if
		exit function
	case SQL_SUCCESS
	'成功
		if isnull(apstrTemp(0,0)) or apstrTemp(0,0)="" then
			apstrSDay="9999/99/99"
		else
			apstrSDay = apstrTemp(0,0)		'新店開始日
		end if
		aplngNewTenpo = apstrTemp(3,0)		'新店舗CD
		aplngOldTenpo = apstrTemp(1,0)		'旧店舗CD
		aplngNewBusyo = apstrTemp(4,0)		'新部署CD
		aplngOldBusyo = apstrTemp(2,0)		'旧部署CD
		agstrSyainNm = apstrTemp(5,0)		'氏名
		apintOuenKbn = apstrTemp(6,0)		'応援区分
	end select

    apstrTempDay = apstrStartDay
    '最終日付取得
    If Format(Now, "yyyy/mm/dd") < apstrEndDay Then
        apstrEnd = Format(agstrToday, "yyyy/mm/dd")
    Else
        apstrEnd = apstrEndDay
    End If
    
    
    'if aglngTenpoCd<>"NOSELECT" then
    if aglngTenpoCd<>"NOSELECT" and ccur(aglngKigyoCd)=ccur(Session("Wk_ComCD")) then
		if clng(aplngOldTenpo) = clng(aglngTenpoCd) and clng(aplngOldTenpo) <> clng(aplngNewTenpo) then
			if apstrSDay<>"9999/99/99" then
				if apstrEnd >= Format(Dateadd("d",7,apstrSDay),"yyyy/mm/dd") then
					apstrEnd = Format(Dateadd("d",6,apstrSDay),"yyyy/mm/dd")
				end if
			end if
		else
			if apstrTempDay < Format(Dateadd("d",-7,apstrSDay),"yyyy/mm/dd") then
				apstrTempDay = Format(Dateadd("d",-7,apstrSDay),"yyyy/mm/dd")
			end if
		end if
	end if

	'ins-sta Rev 5.3.9 by nishimura 店舗別に締チェックするように変更
	
	'---新店舗の締チェック
	if aplngNewTenpo <> "0" then
		if afChkSime(aglngSyainCd,apstrSyaiKbn,aplngNewTenpo,apstrNewSimekbn) = false then
			call asDisplayMsg(99)
			exit function
		end if
	end if
	'---旧店舗の締チェック
	if aplngOldTenpo <> "0" then
		if afChkSime(aglngSyainCd,apstrSyaiKbn,aplngOldTenpo,apstrOldSimekbn) = false then
			call asDisplayMsg(99)
			exit function
		end if
	end if

	If Request("shiftHanei") = "" Then
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	End If
	
	'---M_店舗CD取得
	xStr = "SELECT 1 AS KBN,業態CD" 
	xStr = xStr & " FROM M_店舗"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd 
	xStr = xStr & " AND 店舗CD = " & aplngNewTenpo
	xStr = xStr & " UNION ALL SELECT 2 AS KBN,業態CD" 
	xStr = xStr & " FROM M_店舗"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd 
	xStr = xStr & " AND 店舗CD = " & aplngOldTenpo
	
	select case cfMkArraySearchData(xStr,apintTemp,apstrTemp,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asGetDateData(list.asp):" & err.Description & "【SQL】:" & xStr, "Error", "gbf050")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
	    call asDisplayMsg(6)
		exit function
	case SQL_SUCCESS
	'成功
		apstrNewGyotaiCd ="0"
		apstrOldGyotaiCd = "0"
		for xIdx = 0 to apintTemp - 1
			if apstrTemp(0,xIdx) = "1" then			'新店舗の業態CD
				apstrNewGyotaiCd = apstrTemp(1,xIdx)
			elseif apstrTemp(0,xIdx) = "2" then		'店舗の業態CD
				apstrOldGyotaiCd = apstrTemp(1,xIdx)
			end if
		next
	end select
	
	'M_単価時間設定を抽出
	if afGetTankaTime(aplngNewTenpo,aplngOldTenpo) = false then
		exit function
	end if
	
	'ins-end Rev 5.3.9

	If Request("shiftHanei") = "" Then
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	End If
		
	xStr = "SELECT 新店舗開始日,店舗CD,部署CD,新店舗CD,新部署CD,氏名,応援区分 " & _
		   "FROM M_社員 WHERE 企業CD = " & aglngKigyoCd & " AND 社員CD = " & aglngSyainCd

	if aglngTenpoCd<>"NOSELECT" and ccur(aglngKigyoCd)=ccur(Session("Wk_ComCD")) then
	'if aglngTenpoCd<>"NOSELECT" then
			xStr = xStr & " AND ((CASE WHEN 新店舗開始日<='" & Format(apstrDateTo, "yyyy/mm/dd") & "' THEN 新店舗CD ELSE M_社員.店舗CD END) = " & aglngTenpoCd & _
				      " OR (CASE WHEN 新店舗開始日>'" & Format(apstrDateFrom, "yyyy/mm/dd") & "' THEN M_社員.店舗CD ELSE 新店舗CD END) = " & aglngTenpoCd & ") " 
	end if

	select case cfMkArraySearchData(xStr,apintTemp,apstrTemp,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asGetDateData(list.asp):" & err.Description & "【SQL】:" & xStr, "Error", "gbf050")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
	    if cstr(Session("WK_ComType"))= con_tenpo and agintSyuseiKbn = "1" then
			call asDisplayMsg(4)
		else
			call asDisplayMsg(1)
		end if
		exit function
	case SQL_SUCCESS
	'成功
		if isnull(apstrTemp(0,0)) or apstrTemp(0,0)="" then
			apstrSDay="9999/99/99"
		else
			apstrSDay = apstrTemp(0,0)		'新店開始日
		end if
	end select	
	'ins-end Rev 5.3.9

	erase apstrTemp 
    '社員別入力
 
    apstrSearch = "(CASE WHEN 新店舗開始日<=年月日 THEN 新店舗CD ELSE M_社員.店舗CD END) =勤怠.店舗CD "
    '社員M検索SQL

	If Request("shiftHanei") = "" Then
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	End If
    
'ins-sta Rev 5.3.9 by nishimura B_勤怠Fからｶｳﾝﾄ１～３取得,祝祭日チェック
    xStr = "SELECT M_社員.社員CD,勤怠.年月日," & _
           "勤務区分,出勤時間,退勤時間,休憩1開始時間,休憩1終了時間,休憩2開始時間,休憩2終了時間," & _
           "休憩3開始時間,休憩3終了時間,単価1時間,単価2時間,単価3時間,単価4時間,実労働時間," & _
           "休憩1時間,休憩2時間,休憩3時間, " & _
           "勤怠.店舗CD,勤怠.部署CD,0 AS 応援 " & _
           ",M_社員.社員区分 " & _
           ",ｶｳﾝﾄ1,ｶｳﾝﾄ2,ｶｳﾝﾄ3 " & _
           ",CASE WHEN M_祝祭日.年月日 IS NOT NULL THEN 1 ELSE 0 END AS 祝祭日チェック " & _
           "FROM M_社員 LEFT JOIN " & _
           "(SELECT * FROM B_勤怠F " & _
           "WHERE 年月日 BETWEEN '" & apstrStartDay & "' AND '" & apstrEndDay & "') AS 勤怠 " & _
           "ON M_社員.社員CD = 勤怠.社員CD AND M_社員.企業CD = 勤怠.企業CD " & _
           "LEFT JOIN M_祝祭日 ON M_祝祭日.年月日 = 勤怠.年月日 " & _
           "WHERE M_社員.企業CD = " & aglngKigyoCD & " " & _
           "AND 入社年月日 <= '" & apstrDateTo & "' " & _
           "AND (退社年月日 >= '" & apstrDateFrom & "' OR 退社年月日 IS NULL OR 退社年月日='') " & _
		   "AND (M_社員.社員CD = " & aglngSyainCd & ") " 

'    xStr = "SELECT M_社員.社員CD,年月日," & _
'           "勤務区分,出勤時間,退勤時間,休憩1開始時間,休憩1終了時間,休憩2開始時間,休憩2終了時間," & _
'           "休憩3開始時間,休憩3終了時間,単価1時間,単価2時間,単価3時間,単価4時間,実労働時間," & _
'           "休憩1時間,休憩2時間,休憩3時間, " & _
'           "勤怠.店舗CD,勤怠.部署CD,0 AS 応援 " & _
'           ",M_社員.社員区分 " & _
'           "FROM M_社員 LEFT JOIN " & _
'           "(SELECT * FROM B_勤怠F " & _
'           "WHERE 年月日 BETWEEN '" & apstrStartDay & "' AND '" & apstrEndDay & "') AS 勤怠 " & _
'           "ON M_社員.社員CD = 勤怠.社員CD AND M_社員.企業CD = 勤怠.企業CD " & _
'           "WHERE M_社員.企業CD = " & aglngKigyoCD & " " & _
'           "AND 入社年月日 <= '" & apstrDateTo & "' " & _
'           "AND (退社年月日 >= '" & apstrDateFrom & "' OR 退社年月日 IS NULL OR 退社年月日='') " & _
'		   "AND (M_社員.社員CD = " & aglngSyainCd & ") " 
'' 	if aglngTenpoCd <> "NOSELECT" then
''		xStr = xStr & _
''			   "AND (勤怠.店舗CD =" & aglngTenpoCd & " OR 入力店舗CD = " & aglngTenpoCd & " OR 入力店舗CD IS NULL) "
''   end if
'ins-end Rev 5.3.9 by nishimura

		xStr = xStr & _	
	       "ORDER BY 勤怠.年月日"
        
    '社員M検索
	select case cfMkArraySearchData(xStr,apintTemp,apstrTemp,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asGetDateData(list.asp):" & err.Description & "【SQL】:" & xStr, "Error", "gbf050")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agstrSyainNm=""
		call asDisplayMsg(1)
		exit function
	end select
	
    agintCnt = 0
    
    '必要日付分ﾙｰﾌﾟ
    
    if apstrTempDay > apstrEnd then
		call asDisplayMsg(1)
		exit function
	end if
	
	'ins-sta Rev 5.3.9 by nishimura
	erase agstrInf
	'ins-end Rev 5.3.9
	
    Do Until apstrTempDay > apstrEnd
		
		'ins-sta Rev 5.3.9 by nishimura B_勤怠Fからｶｳﾝﾄ１～３取得、締チェック区分、業態CD、単価時間１～４追加
		ReDim Preserve agstrInf(INF_BASE_UP, agintCnt)
		'ReDim Preserve agstrInf(23, agintCnt)
		apstrHoriday = ""						'祝祭日チェック
		'ins-end Rev 5.3.9 by nishimura
		
		apblnFlg=true
		agstrInf(21, agintCnt) = apstrTempDay       '年月日
		agstrInf(0, agintCnt) = Datepart("d",apstrTempDay) '日付
		agstrInf(1, agintCnt) = Format(apstrTempDay,"aaa")              '曜日
		agstrInf(2, agintCnt) = 2				'仮勤務区分
		agstrInf(11, agintCnt) = 0              '単価1時間
		agstrInf(12, agintCnt) = 0              '単価2時間
		agstrInf(13, agintCnt) = 0              '単価3時間
		agstrInf(14, agintCnt) = 0              '単価4時間
		agstrInf(15, agintCnt) = 0              '実労働時間
		agstrInf(16, agintCnt) = 0              '休憩1時間
		agstrInf(17, agintCnt) = 0              '休憩2時間
		agstrInf(18, agintCnt) = 0              '休憩3時間
		
		'if aglngTenpoCd<>"NOSELECT" then		'応援区分
		if aglngTenpoCd<>"NOSELECT" and ccur(aglngKigyoCd)=ccur(Session("Wk_ComCD")) then
			If apstrTempDay < apstrSDay Then
				if clng(aplngOldTenpo)=clng(aglngTenpoCd) then
					agstrInf(22, agintCnt)=0
				else
					agstrInf(22, agintCnt)=1
				end if
			else
				if clng(aplngNewTenpo)=clng(aglngTenpoCd) then
					agstrInf(22, agintCnt)=0
				else
					agstrInf(22, agintCnt)=1
				end if
			end if
		end if
		If apstrTempDay < apstrSDay Then
		    agstrInf(19, agintCnt) = aplngOldTenpo    '店舗CD
		    agstrInf(20, agintCnt) = aplngOldBusyo    '部署CD
		Else
		    agstrInf(19, agintCnt) = aplngNewTenpo   '新店舗CD
		    agstrInf(20, agintCnt) = aplngNewBusyo    '新部署CD
		End If
		xIdx = 0
		Do Until xIdx >= apintTemp
		    '年月日比較
		    If apstrTemp(1, xIdx) = apstrTempDay Then
		        For xIdx2 = 2 To 18
		            '勤怠ﾃﾞｰﾀｾｯﾄ
		            agstrInf(xIdx2, agintCnt) = apstrTemp(xIdx2, xIdx)
					
		        Next

				'ins-sta Rev 5.3.9 by nishimura 
				agstrInf(24, agintCnt) = apstrTemp(23, xIdx)
				agstrInf(25, agintCnt) = apstrTemp(24, xIdx)
				agstrInf(26, agintCnt) = apstrTemp(25, xIdx)
				apstrHoriday = apstrTemp(26, xIdx)	'祝祭日チェック
				'ins-end Rev 5.3.9

		        Exit Do
		    End If
		    xIdx = xIdx + 1
		Loop
		agstrInf(23, agintCnt) = apstrSyaiKbn		'社員区分
		
		'ins-sta Rev 5.3.9 by nishimura 
		'締チェック区分("1":締済)
		If apstrTempDay < apstrSDay Then
		    agstrInf(INF_SIMEKBN, agintCnt) = apstrOldSimekbn	
		Else
		    agstrInf(INF_SIMEKBN, agintCnt) = apstrNewSimekbn	
		End If
		If apstrTempDay < apstrSDay Then
			'業態CD
		    agstrInf(INF_GYOTAI, agintCnt) = apstrOldGyotaiCd		'業態CD
		    '単価時間１～４
			'引数：店舗、業態、対象日付、祝祭日チェック、単価時間１～４、区分、UP幅、深夜区分１～４、残業区分、残業UP幅
			if afSetTankaTime(aplngOldTenpo,apstrOldGyotaiCd,apstrTempDay,apstrHoriday, _
					agstrInf(INF_TIME1,agintCnt),agstrInf(INF_TIME2,agintCnt),agstrInf(INF_TIME3,agintCnt),agstrInf(INF_TIME4,agintCnt), _
					agstrInf(INF_TIME_KBN1,agintCnt),agstrInf(INF_TIME_KBN2,agintCnt),agstrInf(INF_TIME_KBN3,agintCnt),agstrInf(INF_TIME_KBN4,agintCnt), _
					agstrInf(INF_TIME_UP1,agintCnt),agstrInf(INF_TIME_UP2,agintCnt),agstrInf(INF_TIME_UP3,agintCnt),agstrInf(INF_TIME_UP4,agintCnt), _
					agstrInf(INF_SINYA_KBN1,agintCnt),agstrInf(INF_SINYA_KBN2,agintCnt),agstrInf(INF_SINYA_KBN3,agintCnt),agstrInf(INF_SINYA_KBN4,agintCnt), _
					agstrInf(INF_ZAN_KBN,agintCnt),agstrInf(INF_ZAN_UP,agintCnt), _
					agstrInf(INF_BASE_KBN,agintCnt),agstrInf(INF_BASE_UP,agintCnt)) = false then
				exit function
			end if
		Else
			'業態CD
		    agstrInf(INF_GYOTAI, agintCnt) = apstrNewGyotaiCd		'新業態CD
		    '単価時間１～４
			'引数：店舗、業態、対象日付、祝祭日チェック、単価時間１～４、区分、UP幅、深夜区分１～４、残業区分、残業UP幅
			if afSetTankaTime(aplngNewTenpo,apstrNewGyotaiCd,apstrTempDay,apstrHoriday, _
					agstrInf(INF_TIME1,agintCnt),agstrInf(INF_TIME2,agintCnt),agstrInf(INF_TIME3,agintCnt),agstrInf(INF_TIME4,agintCnt), _
					agstrInf(INF_TIME_KBN1,agintCnt),agstrInf(INF_TIME_KBN2,agintCnt),agstrInf(INF_TIME_KBN3,agintCnt),agstrInf(INF_TIME_KBN4,agintCnt), _
					agstrInf(INF_TIME_UP1,agintCnt),agstrInf(INF_TIME_UP2,agintCnt),agstrInf(INF_TIME_UP3,agintCnt),agstrInf(INF_TIME_UP4,agintCnt), _
					agstrInf(INF_SINYA_KBN1,agintCnt),agstrInf(INF_SINYA_KBN2,agintCnt),agstrInf(INF_SINYA_KBN3,agintCnt),agstrInf(INF_SINYA_KBN4,agintCnt), _
					agstrInf(INF_ZAN_KBN,agintCnt),agstrInf(INF_ZAN_UP,agintCnt), _
					agstrInf(INF_BASE_KBN,agintCnt),agstrInf(INF_BASE_UP,agintCnt)) = false then
				exit function
			end if
		End If
		'ins-end Rev 5.3.9
		
		agintCnt = agintCnt + 1
        apstrTempDay = Format(DateAdd("d", 1, apstrTempDay), "yyyy/mm/dd")  '日付ｱｯﾌﾟ
    Loop
	
	asGetDateData = true	'戻値設定  
    
End Function
%>
<%
function asGetSyainData() 
'************************************************************************
'*  関数名　　: asGetSyainData()
'*  版数　　　: 5.3.9
'*  機能概要　: 表示ﾃﾞｰﾀ取得(日別)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/08/08 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2002/03/26 Rev 1.3.2 「修正区分」対応　By J.Yamaguchi
'*          　: 2010/11/22 Rev 10.11.22 FCｼﾞｰのバグ対応 by 土井
'*			  : 2011/09/05 Rev 11.9.5 勤怠応援先人件費対応 by 橋本
'************************************************************************
Dim apstrDateFrom      '検索開始日付
Dim apstrDateTo        '検索終了日付
Dim apintTemp
Dim apstrTemp()
Dim apstrSearch			'検索条件
Dim apstrShimeM
Dim apstrShimeMPA
Dim apintShimeD
Dim apintShimeDPA
Dim apblnFlg
Dim apblnFlgPA
Dim apstrTempDay
Dim apintindex
Dim apCnt
Dim apKekka()
Dim apIdx
'isn-sta Rev 5.3.9 by nisimura
Dim apGatudo			'入力日付の月度
Dim apGatudoPA			'入力日付の月度(ﾊﾟｰﾄ/ｱﾙﾊﾞｲﾄ)
'ins-end Rev 5.3.9  

	If Request("shiftHanei") = "" Then
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	End If

    asGetSyainData = False   '戻値初期
   
'ins-sta Rev 5.3.9 by nishimura M_勤怠基本からｶｳﾝﾄ１～３名称,深夜区分1～4取得
	xStr = "SELECT 締日,日付切替時刻,単価1開始時間,単価2開始時間,単価3開始時間," & _
	       "単価4開始時間,出勤時間,休憩時間,締日PA,月度ﾌﾗｸﾞ,月度ﾌﾗｸﾞPA,WEB修正区分 " & _
	       ",ｶｳﾝﾄ1名称,ｶｳﾝﾄ2名称,ｶｳﾝﾄ3名称,深夜区分1,深夜区分2,深夜区分3,深夜区分4 " & _
	       ",人件費適用区分,ｼﾌﾄ反映ﾌﾗｸﾞ " &_
	       "FROM M_勤怠基本 WHERE 企業CD = " & aglngKigyoCd
	       
'Rev 1.3.2 2002/03/26 WEB修正区分追加
'	xStr = "SELECT 締日,日付切替時刻,単価1開始時間,単価2開始時間,単価3開始時間," & _
'	       "単価4開始時間,出勤時間,休憩時間,締日PA,月度ﾌﾗｸﾞ,月度ﾌﾗｸﾞPA,WEB修正区分 " & _
'	       "FROM M_勤怠基本 WHERE 企業CD = " & aglngKigyoCd
'ins-end Rev 5.3.9 by nishimura

	select case cfMkArraySearchData(xStr,apintTemp,apstrTemp,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asGetSyainData(list.asp):" & err.Description & "【SQL】:" & xStr, "Error", "gbf050")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(2)
		exit function
	end select
	
	apintShimeD = apstrTemp(0,0)
	apintShimeDPA = apstrTemp(8,0)
	apblnFlg = apstrTemp(9,0)
	apblnFlgPA = apstrTemp(10,0)
 
	agstrChgTime = apstrTemp(1,0)
	agstrTanTime(0) = apstrTemp(2,0)
	agstrTanTime(1) = apstrTemp(3,0)
	agstrTanTime(2) = apstrTemp(4,0)
	agstrTanTime(3) = apstrTemp(5,0)
	agstrRndSyukkin = apstrTemp(6,0)
	agstrRndRest = apstrTemp(7,0)
	agintJinkenhiTekiyou = apstrTemp(19,0)
	agintShiftHaneiBtnDispFlg = apstrTemp(20,0)


'Rev 1.3.2 2002/03/26 WEB修正区分追加
	agintSyuseiKbn = apstrTemp(11,0)	'WEB修正区分 Rev 1.3.2

'ins-sta Rev 5.3.9 by nishimura M_勤怠基本からｶｳﾝﾄ１～３名称取得,店舗単位に勤怠締判断を行うように変更
	for apIdx = 1 to 3
		if apstrTemp(11 + apIdx,0) = "" or IsNull(apstrTemp(11 + apIdx,0)) = true then
			agCntNm(apIdx) = "ｶｳﾝﾄ" & cstr(apIdx)
		else
			agCntNm(apIdx) = apstrTemp(11 + apIdx,0)
		end if
	next
	for apIdx = 1 to 4
		agSinyaKbn(apIdx - 1)= apstrTemp(13 + apIdx,0)
	next
	
	'指定日の月度取得 xDate:入力日付, xShime:締日, xFlg:月度ﾌﾗｸﾞ
	call csGetGetudo(Format(agstrDate, "yyyy/mm/dd"),cint(apintShimeD),cint(apblnFlg),apGatudo)
	call csGetGetudo(Format(agstrDate, "yyyy/mm/dd"),cint(apintShimeDPA),cint(apblnFlgPA),apGatudoPA)
	
	'M_単価時間設定を抽出
	if afGetTankaTime("","") = false then
		exit function
	end if

	If Request("shiftHanei") = "" Then
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	End If
    
    '日別入力
    apstrDateFrom = Format(DateAdd("d", -7, agstrDate), "yyyy/mm/dd")    'ｼｽﾃﾑ日付1週間前
    apstrDateTo = Format(DateAdd("d", 7, agstrDate), "yyyy/mm/dd")       'ｼｽﾃﾑ日付1週間後
    'SQL
	if ccur(aglngKigyoCd)<>ccur(Session("Wk_ComCD")) then
	    apstrSearch = "(CASE WHEN 新店舗開始日<='" & Format(agstrDate, "yyyy/mm/dd") & "' THEN 新店舗CD ELSE M_社員.店舗CD END) = " & cint(Right(aglngTenpoCd,4))
	else
	    apstrSearch = "(CASE WHEN 新店舗開始日<='" & Format(agstrDate, "yyyy/mm/dd") & "' THEN 新店舗CD ELSE M_社員.店舗CD END) = " & aglngTenpoCd	
	end if

    xStr = "SELECT M_社員.社員CD,M_社員.氏名," & _
 		   "(CASE WHEN M_社員.社員区分=0 THEN '社' ELSE CASE WHEN M_社員.社員区分=1 THEN 'Ｐ' ELSE 'Ａ' END END) AS 社員区分," & _
           "(CASE WHEN 勤務区分 IS NULL THEN 2 ELSE 勤務区分 END) AS 勤区," & _
           "出勤時間,退勤時間,休憩1開始時間,休憩1終了時間,休憩2開始時間,休憩2終了時間,休憩3開始時間,休憩3終了時間," & _
           "(CASE WHEN 単価1時間 IS NULL THEN 0 ELSE 単価1時間 END) AS 単価1時間," & _
           "(CASE WHEN 単価2時間 IS NULL THEN 0 ELSE 単価2時間 END) AS 単価2時間," & _
           "(CASE WHEN 単価3時間 IS NULL THEN 0 ELSE 単価3時間 END) AS 単価3時間," & _
           "(CASE WHEN 単価4時間 IS NULL THEN 0 ELSE 単価4時間 END) AS 単価4時間," & _
           "(CASE WHEN 実労働時間 IS NULL THEN 0 ELSE 実労働時間 END) AS 実労働時間," & _
           "(CASE WHEN 休憩1時間 IS NULL THEN 0 ELSE 休憩1時間 END) AS 休憩1時間," & _
           "(CASE WHEN 休憩2時間 IS NULL THEN 0 ELSE 休憩2時間 END) AS 休憩2時間," & _
           "(CASE WHEN 休憩3時間 IS NULL THEN 0 ELSE 休憩3時間 END) AS 休憩3時間," & _
           "(CASE WHEN 新店舗開始日<='" & Format(agstrDate, "yyyy/mm/dd") & "' THEN 新店舗CD ELSE M_社員.店舗CD END) AS 店舗CD, " & _
           "(CASE WHEN 新店舗開始日<='" & Format(agstrDate, "yyyy/mm/dd") & "' THEN 新部署CD ELSE M_社員.部署CD END) AS 部署CD, "

	if aglngTenpoCd <> "NOSELECT" then
		
		xStr = xStr & _
			   "(CASE WHEN " & apstrSearch & " THEN 0 ELSE 1 END)  as 応援," & _
			   "M_社員.社員区分," & _
			   "ｶｳﾝﾄ1,ｶｳﾝﾄ2,ｶｳﾝﾄ3," & _
			   "勤怠締集計CHK.年月 AS 店舗締年月," & _
			   "勤怠締店舗CHK.締年月度SPA AS 所属店舗締年月," & _
			   "(CASE WHEN M_社員.社員区分 = 0 THEN 勤怠締企業CHK.締年月度 ELSE 勤怠締企業CHK.締年月度PA END) AS 企業締年月," & _
		       "M_店舗2.業態CD,CASE WHEN M_祝祭日.年月日 IS NOT NULL THEN 1 ELSE 0 END AS 祝祭日チェック," & _
			   "(CASE WHEN " & apstrSearch & " THEN	RIGHT('00000000' + CONVERT(varchar,M_社員.社員CD),8) ELSE M_社員.カナ氏名 END) AS 社員," & _
		       "(CASE WHEN " & apstrSearch & " THEN	(CONVERT(varchar,M_社員.社員区分) + RIGHT('0000' + CONVERT(varchar,(CASE WHEN 新店舗開始日<='" & Format(agstrDate, "yyyy/mm/dd") & "' THEN 新部署CD ELSE M_社員.部署CD END)),4)) ELSE '99999' END) AS ソート,入力店舗CD " 
    else
		xStr = xStr & "0 AS 応援," & _
			   "M_社員.社員区分," & _
			   "ｶｳﾝﾄ1,ｶｳﾝﾄ2,ｶｳﾝﾄ3," & _
			   "勤怠締集計CHK.年月 AS 店舗締年月," & _
			   "勤怠締店舗CHK.締年月度SPA AS 所属店舗締年月," & _
			   "(CASE WHEN M_社員.社員区分 = 0 THEN 勤怠締企業CHK.締年月度 ELSE 勤怠締企業CHK.締年月度PA END) AS 企業締年月," & _
		       "M_店舗2.業態CD,CASE WHEN M_祝祭日.年月日 IS NOT NULL THEN 1 ELSE 0 END AS 祝祭日チェック," & _
			   "M_社員.カナ氏名 as 社員,(CONVERT(varchar,M_社員.社員区分) + RIGHT('0000' + CONVERT(varchar,(CASE WHEN 新店舗開始日<='" & Format(agstrDate, "yyyy/mm/dd") & "' THEN 新店舗CD ELSE M_社員.店舗CD END)),4) + RIGHT('0000' + CONVERT(varchar,(CASE WHEN 新店舗開始日<='" & Format(agstrDate, "yyyy/mm/dd") & "' THEN 新部署CD ELSE M_社員.部署CD END)),4)) AS ソート "
	end if

	xStr = xStr & " FROM (SELECT * FROM M_社員 WHERE 企業CD=" & aglngKigyoCD
	if ccur(aglngKigyoCd)<>ccur(Session("Wk_ComCD")) then
		xStr = xStr & " AND (店舗CD IN (SELECT 店舗CD FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd & " AND FCｵｰﾅｰ企業CD=" & Session("Wk_ComCD") & ") "
		xStr = xStr & " OR 新店舗CD IN (SELECT 店舗CD FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd & " AND FCｵｰﾅｰ企業CD=" & Session("Wk_ComCD") & ")) "
	end if
	'Rev 10.11.22 店舗選択時の条件追加 sta
	if aglngTenpoCd <> "NOSELECT" then
		if ccur(aglngKigyoCd)<>ccur(Session("Wk_ComCD")) then
			xStr = xStr & " AND (CASE WHEN 新店舗開始日<='" & Format(agstrDate, "yyyy/mm/dd") & "' THEN 新店舗CD ELSE M_社員.店舗CD END)=" & cint(right(aglngTenpoCd,4))
		else
			xStr = xStr & " AND (CASE WHEN 新店舗開始日<='" & Format(agstrDate, "yyyy/mm/dd") & "' THEN 新店舗CD ELSE M_社員.店舗CD END)=" & aglngTenpoCd
		end if
	end if
	'Rev 10.11.22 end
	xStr = xStr & ") M_社員"
	xStr = xStr & _
	   " LEFT JOIN " & _
       "(SELECT * FROM B_勤怠F " & _
       "WHERE 年月日='" & agstrDate & "') AS 勤怠 " & _
       "ON M_社員.社員CD = 勤怠.社員CD AND M_社員.企業CD = 勤怠.企業CD "

    '---勤務時の所属店舗の締チェック(B_勤怠締集計F存在チェック)
    xStr = xStr & "LEFT JOIN "
    xStr = xStr & " (SELECT 社員CD,企業CD,Max(年月) AS 年月"
    xStr = xStr & " FROM B_勤怠締集計F"
    xStr = xStr & " GROUP BY 社員CD,企業CD"
    xStr = xStr & " ) AS 勤怠締集計CHK "
    xStr = xStr & "ON M_社員.企業CD = 勤怠締集計CHK.企業CD"
    xStr = xStr & " AND M_社員.社員CD = 勤怠締集計CHK.社員CD "
    
    '---現時点での所属店舗の締チェック(B_勤怠締Fチェック)
    xStr = xStr & "LEFT JOIN"
    xStr = xStr & " (SELECT B_勤怠締F.企業CD AS 企業CD,M_社員2.社員CD AS 社員CD"
    xStr = xStr & " ,(CASE WHEN M_社員2.新店舗開始日<='" & Format(agstrDate, "yyyy/mm/dd") & "' THEN M_社員2.新店舗CD ELSE M_社員2.店舗CD END) AS 店舗CD"
    xStr = xStr & " ,(CASE WHEN M_社員2.社員区分 = 0 THEN B_勤怠締F.締年月度 ELSE B_勤怠締F.締年月度PA END) AS 締年月度SPA "
    xStr = xStr & "FROM B_勤怠締F "
    xStr = xStr & " LEFT JOIN"
    xStr = xStr & " (SELECT * FROM M_社員) AS M_社員2"
    xStr = xStr & " ON B_勤怠締F.企業CD = M_社員2.企業CD"
    xStr = xStr & " AND B_勤怠締F.店舗CD = "
    xStr = xStr & " (CASE WHEN M_社員2.新店舗開始日<='" & Format(agstrDate, "yyyy/mm/dd") & "' THEN M_社員2.新店舗CD ELSE M_社員2.店舗CD END)"
    xStr = xStr & " ) AS 勤怠締店舗CHK "
    xStr = xStr & "ON M_社員.企業CD = 勤怠締店舗CHK.企業CD"
    xStr = xStr & " AND M_社員.社員CD = 勤怠締店舗CHK.社員CD "
    
    '---現時点での所属企業の締チェック(B_勤怠締Fチェック)
    xStr = xStr & "LEFT JOIN"
    xStr = xStr & " (SELECT [企業CD], [店舗CD],締年月度,締年月度PA"
    xStr = xStr & " FROM [B_勤怠締F]"
    xStr = xStr & " WHERE 店舗CD = 0"
    xStr = xStr & " ) AS 勤怠締企業CHK "
    xStr = xStr & "ON M_社員.企業CD = 勤怠締企業CHK.企業CD "    
    
    '---業態コード取得
    xStr = xStr & "LEFT JOIN"
    xStr = xStr & " (SELECT 企業CD,店舗CD,業態CD"
    xStr = xStr & " FROM M_店舗) AS M_店舗2"
    xStr = xStr & " ON M_社員.企業CD = M_店舗2.企業CD"
    xStr = xStr & " AND " & "(CASE WHEN M_社員.新店舗開始日<='" & Format(agstrDate, "yyyy/mm/dd") & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END) = M_店舗2.店舗CD "

    '---祝祭日取得
    xStr = xStr & "LEFT JOIN"
    xStr = xStr & " M_祝祭日"
    xStr = xStr & " ON M_祝祭日.年月日 = '" & Format(agstrDate, "yyyy/mm/dd") & "' "

    'ins-end Rev 5.3.9
    
	xStr = xStr & " WHERE M_社員.企業CD = " & aglngKigyoCD & " " & _
       "AND 入社年月日 <= '" & apstrDateTo & "' " & _
       "AND (退社年月日 >= '" & apstrDateFrom & "' OR 退社年月日 IS NULL OR 退社年月日='') "
	
    if aglngSyainCd <> "" then
    '社員ｺｰﾄﾞ検索時
		xStr = xStr & "AND M_社員.社員CD = " & aglngSyainCd & " "
    end if
	'店舗選択時 
	if aglngTenpoCd <> "NOSELECT" then
		if ccur(aglngKigyoCd)<>ccur(Session("Wk_ComCD")) then
			xStr = xStr & "AND ((CASE WHEN 新店舗開始日<='" & Format(apstrDateTo, "yyyy/mm/dd") & "' THEN 新店舗CD ELSE M_社員.店舗CD END) = " & cint(Right(aglngTenpoCd,4)) & _
				      " OR ((CASE WHEN 新店舗開始日>'" & Format(apstrDateFrom, "yyyy/mm/dd") & "' THEN M_社員.店舗CD ELSE 新店舗CD END) = " & cint(Right(aglngTenpoCd,4)) & ")" & _
				      " OR (M_社員.応援区分=1 AND (入力店舗CD = " & cint(Right(aglngTenpoCd,4)) & " OR 入力店舗CD IS NULL))) "
		else
			xStr = xStr & "AND ((CASE WHEN 新店舗開始日<='" & Format(apstrDateTo, "yyyy/mm/dd") & "' THEN 新店舗CD ELSE M_社員.店舗CD END) = " & aglngTenpoCd & _
				      " OR ((CASE WHEN 新店舗開始日>'" & Format(apstrDateFrom, "yyyy/mm/dd") & "' THEN M_社員.店舗CD ELSE 新店舗CD END) = " & aglngTenpoCd & ")" & _
				      " OR (M_社員.応援区分=1 AND (入力店舗CD = " & aglngTenpoCd & " OR 入力店舗CD IS NULL))) "	
		end if
	end if
	
	select case cint(Request("selKintai"))
	case 0
		xStr = xStr & "AND NOT(勤怠.店舗CD IS NULL OR 勤怠.勤務区分 = 2) "
	case 1
		xStr = xStr & "AND (勤怠.店舗CD IS NULL OR 勤怠.勤務区分 = 2) "
	end select	
	
	xStr = xStr & "ORDER BY 応援,ソート,社員"	

    '社員M検索
	select case cfMkArraySearchData(xStr,agintCnt,apKekka,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asGetSyainData(list.asp):" & err.Description & "【SQL】:" & xStr, "Error", "gbf050")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(1)
		exit function
	case SQL_SUCCESS
		if agintTenpoKbn = 0 and agintKintaiKbn = 1 then	'店舗起動時＆勤怠修正区分=１
			for apintindex = 0 to ubound(apKekka,2)
				if apKekka(2,apintindex) <> "社" then
					apCnt = apCnt + 1
					
					'ins-sta Rev 5.3.9 by nishimura 単価時間帯１～４(開始)、区分、Up幅、残業区分、残業Up幅を追加
					redim preserve agstrInf(INF_BASE_UP,apCnt-1)
					'redim preserve agstrInf(ubound(apKekka),apCnt-1)
					'ins-end Rev 5.3.9
					
					for apIdx = 0 to ubound(apKekka)
					
						'ins-sta Rev 5.3.9 by nishimura 
						'社員・PA/A毎に勤怠締チェック
						if apIdx = 27 then
							if apKekka(23,apintindex) = "0" and apKekka(27,apintindex) >= apGatudo or _
									apKekka(23,apintindex) <> "0" and apKekka(27,apintindex) >= apGatudoPA then
								'勤務当時の所属店舗が締処理されているか？
								agstrInf(INF_SIMEKBN,apCnt-1) = "1"
								
							elseif apKekka(23,apintindex) = "0" and apKekka(28,apintindex) >= apGatudo or _
									apKekka(23,apintindex) <> "0" and apKekka(28,apintindex) >= apGatudoPA then
								'勤務当時の所属店舗が締処理されているか？
								agstrInf(INF_SIMEKBN,apCnt-1) = "1"
								
							elseif apKekka(23,apintindex) = "0" and apKekka(29,apintindex) >= apGatudo or _
									apKekka(23,apintindex) <> "0" and apKekka(29,apintindex) >= apGatudoPA then
								'勤務当時の所属店舗が締処理されているか？
								agstrInf(INF_SIMEKBN,apCnt-1) = "1"
								
							else
								'未締
								agstrInf(INF_SIMEKBN,apCnt-1) = "0"
							end if
							
						elseif apIdx > 27 and apIdx <=29 or apIdx > 30 then '何もしない
						
						elseif apIdx = 30 then
							'業態CD
							agstrInf(INF_GYOTAI,apCnt-1) = apKekka(apIdx,apintindex)
							'単価時間１～４をセット
							'引数：店舗、業態、対象日付、祝祭日、単価時間１～４、区分、UP幅、深夜区分１～４、残業区分、残業UP幅
							if afSetTankaTime(agstrInf(20,apCnt-1),agstrInf(28,apCnt-1),Format(agstrDate, "yyyy/mm/dd"),apKekka(apIdx+1,apintindex) _
									,agstrInf(INF_TIME1,apCnt-1),agstrInf(INF_TIME2,apCnt-1),agstrInf(INF_TIME3,apCnt-1),agstrInf(INF_TIME4,apCnt-1) _
									,agstrInf(INF_TIME_KBN1,apCnt-1),agstrInf(INF_TIME_KBN2,apCnt-1),agstrInf(INF_TIME_KBN3,apCnt-1),agstrInf(INF_TIME_KBN4,apCnt-1) _
									,agstrInf(INF_TIME_UP1,apCnt-1),agstrInf(INF_TIME_UP2,apCnt-1),agstrInf(INF_TIME_UP3,apCnt-1),agstrInf(INF_TIME_UP4,apCnt-1) _
									,agstrInf(INF_SINYA_KBN1,apCnt-1),agstrInf(INF_SINYA_KBN2,apCnt-1),agstrInf(INF_SINYA_KBN3,apCnt-1),agstrInf(INF_SINYA_KBN4,apCnt-1) _
									,agstrInf(INF_ZAN_KBN,apCnt-1),agstrInf(INF_ZAN_UP,apCnt-1) _
									,agstrInf(INF_BASE_KBN,apCnt-1),agstrInf(INF_BASE_UP,apCnt-1)) = false then
								exit function
							end if

						else
							agstrInf(apIdx,apCnt-1) = apKekka(apIdx,apintindex)
					
						end if
						'agstrInf(apIdx,apCnt-1) = apKekka(apIdx,apintindex)
						'ins-end Rev 5.3.9
						
					next
				end if
			next
			if apCnt = 0 then
				call asDisplayMsg(4)
				exit function
			end if
			agintCnt = apCnt
			
		else

			'ins-sta Rev 5.3.9 by nishimura 単価時間帯１～４(開始)、区分、Up幅、残業区分、残業Up幅を追加を追加
			redim agstrInf(INF_BASE_UP,ubound(apKekka,2))
			'redim agstrInf(ubound(apKekka),ubound(apKekka,2))
			'ins-end Rev 5.3.9
			
			for apintindex = 0 to ubound(apKekka,2)
				for apIdx = 0 to ubound(apKekka)

					'ins-sta Rev 5.3.9 by nishimura 
					'社員・PA/A毎に勤怠締チェック
					if apIdx = 27 then
						if apKekka(23,apintindex) = "0" and apKekka(27,apintindex) >= apGatudo or _
								apKekka(23,apintindex) <> "0" and apKekka(27,apintindex) >= apGatudoPA then
							'勤務当時の所属店舗が締処理されているか？
							agstrInf(INF_SIMEKBN,apintindex) = "1"
							
						elseif apKekka(23,apintindex) = "0" and apKekka(28,apintindex) >= apGatudo or _
								apKekka(23,apintindex) <> "0" and apKekka(28,apintindex) >= apGatudoPA then
							'勤務当時の所属店舗が締処理されているか？
							agstrInf(INF_SIMEKBN,apintindex) = "1"
							
						elseif apKekka(23,apintindex) = "0" and apKekka(29,apintindex) >= apGatudo or _
								apKekka(23,apintindex) <> "0" and apKekka(29,apintindex) >= apGatudoPA then
							'勤務当時の所属店舗が締処理されているか？
							agstrInf(INF_SIMEKBN,apintindex) = "1"
							
						else
							'未締
							agstrInf(INF_SIMEKBN,apintindex) = ""
						end if
						
					elseif apIdx > 27 and apIdx <=29 or apIdx > 30 then '何もしない
					elseif apIdx = 30 then
						'業態CD
						agstrInf(INF_GYOTAI,apintindex) = apKekka(apIdx,apintindex)
						'単価時間１～４をセット
						'引数：店舗、業態、対象日付、祝祭日、単価時間１～４、区分、UP幅、深夜区分１～４、残業区分、残業UP幅
						if afSetTankaTime(agstrInf(20,apintindex),agstrInf(28,apintindex),Format(agstrDate, "yyyy/mm/dd"),apKekka(apIdx+1,apintindex), _
								agstrInf(INF_TIME1,apintindex),agstrInf(INF_TIME2,apintindex),agstrInf(INF_TIME3,apintindex),agstrInf(INF_TIME4,apintindex), _
								agstrInf(INF_TIME_KBN1,apintindex),agstrInf(INF_TIME_KBN2,apintindex),agstrInf(INF_TIME_KBN3,apintindex),agstrInf(INF_TIME_KBN4,apintindex), _
								agstrInf(INF_TIME_UP1,apintindex),agstrInf(INF_TIME_UP2,apintindex),agstrInf(INF_TIME_UP3,apintindex),agstrInf(INF_TIME_UP4,apintindex), _
								agstrInf(INF_SINYA_KBN1,apintindex),agstrInf(INF_SINYA_KBN2,apintindex),agstrInf(INF_SINYA_KBN3,apintindex),agstrInf(INF_SINYA_KBN4,apintindex), _
								agstrInf(INF_ZAN_KBN,apintindex),agstrInf(INF_ZAN_UP,apintindex), _
								agstrInf(INF_BASE_KBN,apintindex),agstrInf(INF_BASE_UP,apintindex)) = false then
							exit function
						end if
						
					else
						agstrInf(apIdx,apintindex) = apKekka(apIdx,apintindex)
					
					end if
					'agstrInf(apIdx,apintindex) = apKekka(apIdx,apintindex)
					'ins-end Rev 5.3.9
				
				next				
			next
			
		end if
				
	end select
	
	if aglngSyainCd <> "" then
		agstrSyainNm = agstrInf(1,0)	'社員名称
	end if
	
	asGetSyainData = true	'戻値設定  
    
End Function
%>

<%
Sub asEditHTML_ERROR()
'************************************************************************
'*  関数名　　: asEditHTML_ERROR 
'*  版数　　　: 001
'*  機能概要　: HTML文作成(エラーデータ)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/08/20 Ver 001 版数を001とする  by 山村
'*            : 2005/09/14 Rev5.9.22 勤怠締制御機能追加に対応 by 安倍
'*			  : 2010/10/06 Rev 10.10.6 ｴﾗｰ時背景色変更 by 神田
'*			  : 2011/09/05 Rev 11.9.5  勤怠応援先人件費対応 by 橋本
'************************************************************************
Dim apintIdx	'ﾙｰﾌﾟｶｳﾝﾀ
Dim apintWidth	'ﾃｰﾌﾞﾙｾﾙ幅
Dim apintWidth2	'ﾃｰﾌﾞﾙｾﾙ幅2
Const KIRIAGE = 0
Const KIRISUTE = 1
Dim apstrTextPty		'ﾃｰﾌﾞﾙﾌﾟﾛﾊﾟﾃｨ
'ins-sta Rev 5.3.9 by nishimura
Dim apintCntIdx			'ｶｳﾝﾄ表示用ｶｳﾝﾀ
Dim apintTankaIdx_min	'単価時間の最小idx
Dim apTankaTime(4)		'単価時間
Dim apTankaTimeKbn(4)	'単価時間区分
Dim apTankaTimeUp(4)	'単価時間UP幅
Dim apTankaTimeIdx(4)	'単価時間ｲﾝﾃﾞｯｸｽ
Dim apTankaSinyaKbn(4)	'深夜区分1～4
Dim apintIdx2			'ﾙｰﾌﾟｶｳﾝﾀ2
Dim apintIdx3			'ﾙｰﾌﾟｶｳﾝﾀ3
Dim apIdTan(5)			'単価時間数
'ins-end Rev 5.3.9

Dim apstrJava

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

	if agintCnt > 1 then 
		apstrJava="[0]"
	else
		apstrJava=""
	end if
%>

<body onload="afOnloadJava(0);" onunload="asWindowChk();">
	<center>
	<div id="divList">
	<table width="973px" border="0" height="90%">
	<tr height="46px"><td>
		<div id="Layer_Top" style="position:absolute; width:100%; height:100%; z-index:1;top: 5px;">
		<table width="950px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = WORK_TABLE_BORDERCOLOR %> 
			 bordercolordark=<% = WORK_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = WORK_TABLE_BORDERCOLORLIGHT %>>
		<tr height="13" align="center" bgcolor=<% = WORK_TABLE_TITLE %>>
			<td nowrap width="8%"><font color=white>年月</font></td>
			<td nowrap width="11%"><font color=white>従業員コード</font></td>
			<td nowrap width="2%" rowspan=2><font color=white>従<br>区</font></td>
			<td nowrap width="6%" rowspan=2><a href="javascript:afOpenWindow();"><font color=yellow>勤務<br>区分</font></a></td>
			<td nowrap width="6%" rowspan=2><font color=white>出勤</font></td>
			<td nowrap width="6%" rowspan=2><font color=white>退勤</font></td>
			<td nowrap width="12%" colspan=2><font color=white>休憩①</font></td>
			<td nowrap width="12%" colspan=2><font color=white>休憩②</font></td>
			<td nowrap width="12%" colspan=2><font color=white>休憩③</font></td>
			<td nowrap width="20%" colspan=4><font color=white>単価時間</font></td>
			<td nowrap width="5%" rowspan=2><font color=white>実労<br>時間</font></td>
			
		<!--ins-sta Ver 5.3.9 by nishimura -->
			<td nowrap width="40px" rowspan=2><font color=white><% =agCntNm(1) %></font></td>
			<td nowrap width="40px" rowspan=2><font color=white><% =agCntNm(2) %></font></td>
			<td nowrap width="40px" rowspan=2><font color=white><% =agCntNm(3) %></font></td>
		<!--ins-end Ver 5.3.9 -->
						
			</tr>
		<tr height="13px" align="center" bgcolor=<% = WORK_TABLE_TITLE %>>
			<td nowrap width="8%"><font color=white>日付</font></td>
			<td nowrap width="11%"><font color=white>氏名</font></td>
			<td nowrap width="6%"><font color=white>開始</font></td>
			<td nowrap width="6%"><font color=white>終了</font></td>
			<td nowrap width="6%"><font color=white>開始</font></td>
			<td nowrap width="6%"><font color=white>終了</font></td>
			<td nowrap width="6%"><font color=white>開始</font></td>
			<td nowrap width="6%"><font color=white>終了</font></td>
			<td nowrap width="5%"><font color=white>①</font></td>
			<td nowrap width="5%"><font color=white>②</font></td>
			<td nowrap width="5%"><font color=white>③</font></td>
			<td nowrap width="5%"><font color=white>④</font></td>
			
			</tr>
		</table></div></td></tr>
	<tr><td>
		<div id="Layer_Bottom" style="position:absolute; width:100%; height:100%; overflow: auto;z-index:1; top: 45px;">
		<table width="950px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = WORK_TABLE_BORDERCOLOR %> 
			 bordercolordark=<% = WORK_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = WORK_TABLE_BORDERCOLORLIGHT %>>
		<!--<form name="frmUpdate" method="post" action="update.asp" target="_self">-->
		<form id="frmUpdate" name="frmUpdate" method="post" action="update.asp" target="_self">
		<!--明細部-->
<%	'データの数分ﾙｰﾌﾟ
	for apintIdx=0 to agintCnt-1

		apstrTextPty = "text"

'Rev 1.3.2 2002/03/26(Tue) By J.Yamaguchi Begin
		'修正区分
		'店舗起動時、修正区分が(1:店舗修正不可）の時、社員は出力しない
		if cstr(Session("WK_ComType"))= con_tenpo then
			select case agintSyuseiKbn
			case "1" 
				if cint(agstrInf(24,apintIdx)) = 0 then
					apstrTextPty = "hidden"
				end if
			case "2"
				apstrTextPty = "hidden"
			end select
		end if

'' add-sta 2005/09/13 by H.Abe Rev5.9.22
		If apstrTextPty <> "hidden" Then
			' 勤怠締制御されていないか調べる ※ 店舗CD, 社員区分, 年月日
			If afCheckKintaiCtrl(agstrInf(21,apintIdx), agstrInf(24,apintIdx), agstrInf(0,apintIdx)) = True Then
				' 締制御されている
				apstrTextPty = "hidden"
			End If
		End If
'' add-end 2005/09/13 by H.Abe Rev5.9.22
'Rev 1.3.2 2002/03/26(Tue) By J.Yamaguchi End
		
		'ins-sta Rev 5.3.9 by nishimura 小数第4桁を2桁に切捨て時間単価1～4を画面にセット,念の為に実働も小数第2桁に切捨て
		for apintIdx2 = 1 to 5
			apIdTan(apintIdx2) = fix(agstrInf(12 + apintIdx2,apintIdx) * 100) / 100
		next 
		'ins-end Rev 5.3.9

'--chg sta Rev 10.10.6---
		'正常時の背景色をｾｯﾄ		
		If Cint(agstrInf(23,apintIdx))=1 Then
			%><input type="hidden" name="hidDefaultBGColor" value="Khaki"><%
		Else
			%><input type="hidden" name="hidDefaultBGColor" value="<%=WORK_TABLE_FIELD%>"><%
		End If

		'勤務区分が2未満(0 or 1)で実労時間がｾﾞﾛの場合は、ｴﾗｰで背景色変更
		If Cint(agstrInf(4,apintIdx)) < 2 And Cint(agstrInf(17,apintIdx)) = 0 Then
		%>
		<thead id="idColData" bgcolor=<%=P_CON_ERR_TABLE%>><%
		Else
			if cint(agstrInf(23,apintIdx))=1 then
			%>
		<thead id="idColData" bgcolor=Khaki><%
			else
			%>
		<thead id="idColData" bgcolor=<%=WORK_TABLE_FIELD%>><%
			end if
		End If
		%>
			<tr align="left" nowrap ><%

'			if cint(agstrInf(23,apintIdx))=1 then%>
<!--			<tr align="left" nowrap bgcolor=Khaki >	-->
			<%
'			else%>
<!--			<tr align="left" nowrap bgcolor=<%'=WORK_TABLE_FIELD%> >		-->
			<%
'			end if
'--chg end Rev 10.10.6---


		%>
			<td nowrap align="left" width="8%" rowspan="2"><%=left(agstrInf(0,apintIdx),7)%><br><%=right(agstrInf(0,apintIdx),2)%>日(<%=Format(agstrInf(0,apintIdx),"aaa")%>)
				<input type="hidden" name="hidUpCtrl" value="0">
				<input type="hidden" id="hidWorkDate<%=apintIdx%>" name="hidWorkDate" value="<%=agstrInf(0,apintIdx)%>">
				<input type="hidden" name="hidOuenFlg" value="<%=agstrInf(23,apintIdx)%>"></td>
			<td width="11%" align="right"><%=agstrInf(1,apintIdx)%>
				<!--<input type="hidden" name="hidSyainCd" value="<%=agstrInf(1,apintIdx)%>">-->
				<input type="hidden" id="hidSyainCd<%=apintIdx%>" name="hidSyainCd" value="<%=agstrInf(1,apintIdx)%>">
			</td>
			<td nowrap align="center" rowspan="2" width="2%"><%=agstrInf(3,apintIdx)%></td>
			<!--<td nowrap width="6%" rowspan="2"><input type="<%=apstrTextPty%>" name="txtKinmKbn" style="width:13px; text-align:right" onblur="afKinmuKbn(this.value,<%=apintIdx%>);frmCommand.hidLine.value=<%=apintIdx%>;"
					   value="<%=agstrInf(4,apintIdx)%>" maxlength="1" onfocus="this.focus();if(frmCommand.hidLine.value!=<%=apintIdx%>){afSaikeisan(frmCommand.hidLine.value);}"><font id="idKbn"><%=agstrKinmKbn(cint(agstrInf(4,apintIdx)))%></font>-->
			<td nowrap width="6%" rowspan="2">
				<input type="<%=apstrTextPty%>" id="txtKinmKbn<%=apintIdx%>" name="txtKinmKbn" style="width:13px; text-align:right;"
				 onblur="afKinmuKbn(this.value,<%=apintIdx%>);frmCommand.hidLine.value=<%=apintIdx%>;"
			     value="<%=agstrInf(4,apintIdx)%>"
			     maxlength="1" onfocus="this.focus();if(frmCommand.hidLine.value!=<%=apintIdx%>){afSaikeisan(frmCommand.hidLine.value);}"><font id="idKbn"><%=agstrKinmKbn(cint(agstrInf(4,apintIdx)))%></font>
				<!--<input type="hidden" name="hidKinmKbn" value="<%=agstrInf(4,apintIdx)%>"></td>-->
				<input type="hidden" id="hidKinmKbn<%=apintIdx%>" name="hidKinmKbn" 
				 value="<%=agstrInf(4,apintIdx)%>">
			</td>
			<td nowrap width="6%" rowspan="2">
				<% if apstrTextPty = "hidden" then%>
				<%= agstrInf(5,apintIdx)%>
				<% end if %>

				<input type="<%=apstrTextPty%>" id="txtSyukkin<%=apintIdx%>" name="txtSyukkin" style="width:100%;"
				 value="<%=agstrInf(5,apintIdx)%>"
				 maxlength="5" onfocus="this.focus();if(frmCommand.hidLine.value!=<%=apintIdx%>){afSaikeisan(frmCommand.hidLine.value);}"
				 onblur="if(afTimeRound(this,<%=agstrRndSyukkin%>,<%=KIRIAGE%>)){afKbnSet(<%=apintIdx%>);frmCommand.hidLine.value=<%=apintIdx%>;}">

				<input type="hidden" id="hidSyainKbn<%=apintIdx%>" name="hidSyainKbn" value="<%=agstrInf(24,apintIdx)%>">
				<input type="hidden" id="hidSyukkin<%=apintIdx%>" name="hidSyukkin" value="<%=agstrInf(5,apintIdx)%>">
				<input type="hidden" id="hidWork<%=apintIdx%>" name="hidWork" value="<%=agstrInf(17,apintIdx)%>">
				<input type="hidden" id="hidTan1_<%=apintIdx%>" name="hidTan1" value="<%=agstrInf(13,apintIdx)%>">
				<input type="hidden" id="hidTan2_<%=apintIdx%>" name="hidTan2" value="<%=agstrInf(14,apintIdx)%>">
				<input type="hidden" id="hidTan3_<%=apintIdx%>" name="hidTan3" value="<%=agstrInf(15,apintIdx)%>">
				<input type="hidden" id="hidTan4_<%=apintIdx%>" name="hidTan4" value="<%=agstrInf(16,apintIdx)%>">
				<input type="hidden" id="hidRest1_<%=apintIdx%>" name="hidRest1" value="<%=agstrInf(18,apintIdx)%>">
				<input type="hidden" id="hidRest2_<%=apintIdx%>" name="hidRest2" value="<%=agstrInf(19,apintIdx)%>">
				<input type="hidden" id="hidRest3_<%=apintIdx%>" name="hidRest3" value="<%=agstrInf(20,apintIdx)%>">
				<input type="hidden" id="hidTenpoCd<%=apintIdx%>" name="hidTenpoCd" value="<%=agstrInf(21,apintIdx)%>">
				<input type="hidden" id="hidBusyoCd<%=apintIdx%>" name="hidBusyoCd" value="<%=agstrInf(22,apintIdx)%>">

				<% 'ins-sta Rev 5.3.9 by nishimura 小数第4桁 %>
				<input type="hidden" id="hidTanFull1_<%=apintIdx%>" name="hidTanFull1" value="<%=agstrInf(13,apintIdx)%>">
				<input type="hidden" id="hidTanFull2_<%=apintIdx%>" name="hidTanFull2" value="<%=agstrInf(14,apintIdx)%>">
				<input type="hidden" id="hidTanFull3_<%=apintIdx%>" name="hidTanFull3" value="<%=agstrInf(15,apintIdx)%>">
				<input type="hidden" id="hidTanFull4_<%=apintIdx%>" name="hidTanFull4" value="<%=agstrInf(16,apintIdx)%>">
				<input type="hidden" id="hidRestFull1_<%=apintIdx%>" name="hidRestFull1" value="<%=agstrInf(18,apintIdx)%>">
				<input type="hidden" id="hidRestFull2_<%=apintIdx%>" name="hidRestFull2" value="<%=agstrInf(19,apintIdx)%>">
				<input type="hidden" id="hidRestFull3_<%=apintIdx%>" name="hidRestFull3" value="<%=agstrInf(20,apintIdx)%>">
				<% 'ins-end Rev 5.3.9 %>				
				</td>
			<td nowrap width="6%" rowspan="2">
				<% if apstrTextPty = "hidden" then%>
				<%= agstrInf(6,apintIdx)%>
				<% end if %>
				<input type="<%=apstrTextPty%>" id="txtTaikin<%=apintIdx%>" name="txtTaikin" style="width:100%;"
				 value="<%=agstrInf(6,apintIdx)%>"
				 maxlength="5" onfocus="this.focus();if(frmCommand.hidLine.value!=<%=apintIdx%>){afSaikeisan(frmCommand.hidLine.value);}"
				 onblur="if(afTimeRound(this,<%=agstrRndSyukkin%>,<%=KIRISUTE%>)){afKbnSet(<%=apintIdx%>);frmCommand.hidLine.value=<%=apintIdx%>;}">
				<input type="hidden" name="hidTaikin" value="<%=agstrInf(6,apintIdx)%>">
			</td>
			<td nowrap width="6%" rowspan="2">
				<% if apstrTextPty = "hidden" then%>
				<%= agstrInf(7,apintIdx)%>
				<% end if %>
				<input type="<%=apstrTextPty%>" id="txtRest1S_<%=apintIdx%>" name="txtRest1S" style="width:100%;"
				 value="<%=agstrInf(7,apintIdx)%>"
				 maxlength="5" onfocus="this.focus();if(frmCommand.hidLine.value!=<%=apintIdx%>){afSaikeisan(frmCommand.hidLine.value);}"
				 onblur="if(afTimeRound(this,<%=agstrRndRest%>,<%=KIRISUTE%>)){frmCommand.hidLine.value=<%=apintIdx%>;}">
				<input type="hidden" name="hidRest1S" value="<%=agstrInf(7,apintIdx)%>"></td>
			<td nowrap width="6%" rowspan="2">
				<% if apstrTextPty = "hidden" then%>
				<%= agstrInf(8,apintIdx)%>
				<% end if %>
				<input type="<%=apstrTextPty%>" id="txtRest1E_<%=apintIdx%>" name="txtRest1E" style="width:100%;"
				 value="<%=agstrInf(8,apintIdx)%>"
				 maxlength="5" onfocus="this.focus();if(frmCommand.hidLine.value!=<%=apintIdx%>){afSaikeisan(frmCommand.hidLine.value);}"
				 onblur="if(afTimeRound(this,<%=agstrRndRest%>,<%=KIRIAGE%>)){frmCommand.hidLine.value=<%=apintIdx%>;}">
				<input type="hidden" name="hidRest1E" value="<%=agstrInf(8,apintIdx)%>"></td>
			<td nowrap width="6%" rowspan="2">
				<% if apstrTextPty = "hidden" then%>
				<%= agstrInf(9,apintIdx)%>
				<% end if %>
				<input type="<%=apstrTextPty%>" id="txtRest2S_<%=apintIdx%>" name="txtRest2S" style="width:100%;"
				 value="<%=agstrInf(9,apintIdx)%>"
				 maxlength="5" onfocus="this.focus();if(frmCommand.hidLine.value!=<%=apintIdx%>){afSaikeisan(frmCommand.hidLine.value);}"
				 onblur="if(afTimeRound(this,<%=agstrRndRest%>,<%=KIRISUTE%>)){frmCommand.hidLine.value=<%=apintIdx%>;}">
				<input type="hidden" name="hidRest2S" value="<%=agstrInf(9,apintIdx)%>"></td>
			<td nowrap width="6%" rowspan="2">
				<% if apstrTextPty = "hidden" then%>
				<%= agstrInf(10,apintIdx)%>
				<% end if %>
				<input type="<%=apstrTextPty%>" id="txtRest2E_<%=apintIdx%>" name="txtRest2E" style="width:100%;"
				 value="<%=agstrInf(10,apintIdx)%>"
				 maxlength="5" onfocus="this.focus();if(frmCommand.hidLine.value!=<%=apintIdx%>){afSaikeisan(frmCommand.hidLine.value);}"
				 onblur="if(afTimeRound(this,<%=agstrRndRest%>,<%=KIRIAGE%>)){frmCommand.hidLine.value=<%=apintIdx%>;}">
				<input type="hidden" name="hidRest2E" value="<%=agstrInf(10,apintIdx)%>"></td>
			<td nowrap width="6%" rowspan="2">
				<% if apstrTextPty = "hidden" then%>
				<%= agstrInf(11,apintIdx)%>
				<% end if %>
				<input type="<%=apstrTextPty%>" id="txtRest3S_<%=apintIdx%>" name="txtRest3S" style="width:100%;"
				 value="<%=agstrInf(11,apintIdx)%>"
				 maxlength="5" onfocus="this.focus();if(frmCommand.hidLine.value!=<%=apintIdx%>){afSaikeisan(frmCommand.hidLine.value);}"
				 onblur="if(afTimeRound(this,<%=agstrRndRest%>,<%=KIRISUTE%>)){frmCommand.hidLine.value=<%=apintIdx%>;}">
				<input type="hidden" name="hidRest3S" value="<%=agstrInf(11,apintIdx)%>"></td>
			<td nowrap width="6%" rowspan="2">
				<% if apstrTextPty = "hidden" then%>
				<%= agstrInf(12,apintIdx)%>
				<% end if %>
				<input type="<%=apstrTextPty%>" id="txtRest3E_<%=apintIdx%>" name="txtRest3E" style="width:100%;"
				 value="<%=agstrInf(12,apintIdx)%>"
				 maxlength="5" onfocus="this.focus();if(frmCommand.hidLine.value!=<%=apintIdx%>){afSaikeisan(frmCommand.hidLine.value);}"
				 onblur="if(afTimeRound(this,<%=agstrRndRest%>,<%=KIRIAGE%>)){frmCommand.hidLine.value=<%=apintIdx%>;}">
				<input type="hidden" name="hidRest3E" value="<%=agstrInf(12,apintIdx)%>">
		<%	if apIdTan(1) =0 then		
		%>			<td nowrap align="right" width="5%" id="idTanka1" rowspan="2">&nbsp;</td>
		<%	else 
		%>			<td nowrap align="right" width="5%" id="idTanka1" rowspan="2"><%=FormatNumber(apIdTan(1),2,-1,0,-1)%></td>
		<%	end if	
			if apIdTan(2)=0 then		
		%>			<td nowrap align="right" width="5%" id="idTanka2" rowspan="2">&nbsp;</td>
		<%	else
		%>			<td nowrap align="right" width="5%" id="idTanka2" rowspan="2"><%=FormatNumber(apIdTan(2),2,-1,0,-1)%></td>
		<%	end if	
			if apIdTan(3)=0 then		
		%>			<td nowrap align="right" width="5%" id="idTanka3" rowspan="2">&nbsp;</td>
		<%	else
		%>			<td nowrap align="right" width="5%" id="idTanka3" rowspan="2"><%=FormatNumber(apIdTan(3),2,-1,0,-1)%></td>
		<%	end if	
			if apIdTan(4)=0 then		
		%>			<td nowrap align="right" width="5%" id="idTanka4" rowspan="2">&nbsp;</td>
		<%	else
		%>			<td nowrap align="right" width="5%" id="idTanka4" rowspan="2"><%=FormatNumber(apIdTan(4),2,-1,0,-1)%></td>
		<%	end if	
			if apIdTan(5)=0 then		
		%>			<td nowrap align="right" width="5%" id="idJitudo" rowspan="2">&nbsp;</td>
		<%	else
		%>			<td nowrap align="right" width="5%" id="idJitudo" rowspan="2"><%=FormatNumber(apIdTan(5),2,-1,0,-1)%></td>
		<%	end if	
%>		
		
<% 'ins-end Rev 5.3.9 by nishimura 項目追加(ｶｳﾝﾄ１～３・単価時間１～４、区分、UP幅、深夜区分１～４、残業時間区分、残業UP幅) %>
	<% for apintCntIdx = 1 to 3 %>
		<td nowrap width="40px" align="center" rowspan="2">
		<% if IsNull(agstrInf(24 + apintCntIdx,apintIdx)) or agstrInf(24 + apintCntIdx,apintIdx) = "" or agstrInf(24 + apintCntIdx,apintIdx) ="0" then %>
			<input type="<%=apstrTextPty%>" name="txtCnt<%=apintCntIdx%>" style="width:35px;text-align:right;" value="" maxlength="2"
				onfocus="this.focus();" onblur = "afChkCnt(<%=apintIdx%>,<%=apintCntIdx%>);">
			<input type="hidden" name="hidCnt<%=apintCntIdx%>" value="0">			
		<% else %>
			<input type="<%=apstrTextPty%>" name="txtCnt<%=apintCntIdx%>" style="width:35px;text-align:right;" value="<%=agstrInf(24 + apintCntIdx,apintIdx)%>" maxlength="2"
				onfocus="this.focus();" onblur = "afChkCnt(<%=apintIdx%>,<%=apintCntIdx%>);">
			<input type="hidden" name="hidCnt<%=apintCntIdx%>" value="<%=agstrInf(24 + apintCntIdx,apintIdx)%>">			
		<% end if %>
		</td>
	<% next %>
	
	<% '単価時間１～４の最小時間が設定されたｲﾝﾃﾞｯｸｽを取得
	apintTankaIdx_min = 1
	for apintCntIdx = 1 to 3
		if agstrInf(INF_GYOTAI + 4 + apintCntIdx + 1,apintIdx) <> "" and agstrInf(INF_GYOTAI + 4 + apintCntIdx,apintIdx) > agstrInf(INF_GYOTAI + 4 + apintCntIdx + 1,apintIdx) then
			apintTankaIdx_min = apintCntIdx + 1
			exit for
		end if
	next 
	apintCntIdx = apintTankaIdx_min
	
	'変数の初期化
	for apintIdx2 = 1 to 4
		apTankaTimeIdx(apintIdx2) = "0"
		apTankaTime(apintIdx2) = ""
		apTankaTimeKbn(apintIdx2) = "1"
		apTankaTimeUp(apintIdx2) = "0"
		apTankaSinyaKbn(apintIdx2) = "0"
	next 
	
	'単価時間１～４を昇順に並び替える
	apintIdx3 = 0
	for apintIdx2 = 1 to 4
	
		'単価時間が設定されている時
		if agstrInf(INF_GYOTAI + 4 + apintCntIdx,apintIdx) <> "" then
			'ｶｳﾝﾄUp
			apintIdx3 = apintIdx3 + 1					
			apTankaTimeIdx(apintIdx3) = apintCntIdx
			apTankaTime(apintIdx3) = agstrInf(INF_GYOTAI + 4 + apintCntIdx,apintIdx)
			apTankaTimeKbn(apintIdx3) = agstrInf(INF_GYOTAI + 4 + apintCntIdx + 4 ,apintIdx)
			apTankaTimeUp(apintIdx3) = agstrInf(INF_GYOTAI + 4 + apintCntIdx + 4*2,apintIdx)
			apTankaSinyaKbn(apintIdx3) = agstrInf(INF_GYOTAI + 4 + apintCntIdx + 4*3,apintIdx)
		end if 
		if apintCntIdx = 4 then
			apintCntIdx = 1
		else
			apintCntIdx = apintCntIdx + 1
		end if

	next
	
	for apintCntIdx = 1 to 4 
	%>
			<input type="hidden" name="hidTime<%=apintCntIdx%>" value="<%=apTankaTime(apintCntIdx)%>">			
			<input type="hidden" name="hidTimeIdx<%=apintCntIdx%>" value="<%=apTankaTimeIdx(apintCntIdx)%>">
			<input type="hidden" name="hidTimeKbn<%=apintCntIdx%>" value="<%=apTankaTimeKbn(apintCntIdx)%>">
			<input type="hidden" name="hidTimeUp<%=apintCntIdx%>" value="<%=apTankaTimeUp(apintCntIdx)%>">
			<input type="hidden" name="hidSinyaKbn<%=apintCntIdx%>" value="<%=apTankaSinyaKbn(apintCntIdx)%>">

	<% 
	next %>
	<input type="hidden" name="hidZanKbn" value="<%=agstrInf(INF_ZAN_KBN + 4,apintIdx)%>">			
	<input type="hidden" name="hidZanUp" value="<%=agstrInf(INF_ZAN_UP + 4,apintIdx)%>">			
	<input type="hidden" name="hidBaseKbn" value="<%=agstrInf(INF_BASE_KBN + 4,apintIdx)%>">			
	<input type="hidden" name="hidBaseUp" value="<%=agstrInf(INF_BASE_UP + 4,apintIdx)%>">			
	
<% 'ins-end Rev 5.3.9 %>	
	<input type="hidden" name="hidShiftHaneiFlg" value="<%=agblnShiftData%>">
		</tr><%
'--chg sta Rev 10.10.6---
'		if cint(agstrInf(23,apintIdx))=1 then
		%>
<!--		<tr align="left" nowrap bgcolor=Khaki >		-->
		<%
'		else
		%>
<!--		<tr align="left" nowrap bgcolor=<%=WORK_TABLE_FIELD%> >		-->
		<%
'		end if
'--chg end Rev 10.10.6---
		%>
		<td align="left"><%=agstrInf(2,apintIdx)%></td></tr>

<%'--add sta Rev 10.10.6---%>
	</thead>
<%'--add end Rev 10.10.6---%>
				
<%	next	%>
			<input type="hidden" name="selTenpo" value="<%=aglngTenpoCd%>">
			<input type="hidden" name="hidKirikaeTime" value="<%=agstrChgTime%>">
			<input type="hidden" name="hidMatagari" value="0">

<% 'ins-sta Rev 5.3.9 by nishimura FC対応 %>
	<input type="hidden" name="selKigyoList" value="<%=aglngKigyoCd%>">
<% 'ins-end Rev 5.3.9 %>
			<input type="hidden" name="selSearch" value="<%=agblnSelect%>">
			<input type="hidden" name="hidJinkenhiTekiyou" value="<%=agintJinkenhiTekiyou%>">
			<input type="hidden" name="hidShiftHaneiBtnDispFlg" value="<%=agintShiftHaneiBtnDispFlg%>">
			</div>
		</form>
		<form name="frmCommand" method="post" action="command.asp" target="fraCommand">
			<input type="hidden" name="hidLine">
			<input type="hidden" name="hidCommandPhase" value="1"></form>
		</table></div></td></tr>
	</table></div></center>
<% call asEditJAVA %>
</body>

</html>

<%
end sub
%>

<%
Sub asEditHTML_DATE()
'************************************************************************
'*  関数名　　: asEditHTML_DATE 
'*  版数　　　: 001
'*  機能概要　: HTML文作成(日別)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/08/08 Ver 001 版数を001とする  by 山村
'*			  : 2011/09/05 Rev 11.9.5  勤怠応援先人件費対応 by 橋本
'************************************************************************
Dim apintIdx 
Dim apstrJava
	if agintCnt > 1 then 
		apstrJava="[0]"
	else
		apstrJava=""
	end if
	
	If Request("shiftHanei") = "" Then
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
	End If

%>

<body onload="afOnloadJava(1);" onunload="asWindowChk();">
	<center>
	<div id="divList">
	<% If agintShiftHaneiBtnDispFlg = "1" Then %>
	<table width="940px" border="0">
		<tr align="right">
			<td width="850px"></td>
			<td><input type="button" value="シフト反映" id="idbtnShiftHanei" name="btnshiftHanei" <%If afIsDiableShiftHaneiBtn Then Response.Write "disabled" End If%> onclick="afShiftHanei()"></td>
			<td><input type="button" value="シフト上書反映" id="idbtnShiftUwagakiHanei" name="btnshiftUwagakiHanei" <%If afIsDiableShiftHaneiBtn Then Response.Write "disabled" End If%> onclick="afShiftUwagakiHanei()"></td>
		</tr>
	</table>
	<% End If %>
	<table width="973px" border="0" height="90%">
	<tr height="76px"><td>
		<div id="Layer_Top" style="position:absolute; width:100%; height:100%; z-index:1; top: 40px;">
		<table width="950px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = WORK_TABLE_BORDERCOLOR %> 
			 bordercolordark=<% = WORK_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = WORK_TABLE_BORDERCOLORLIGHT %>>
		<tr align="center">
			<td nowrap width="8%"bgcolor=<% = WORK_TABLE_FIELD %> align="center" >
				<input type="button" name="btnKeisan" value="再計算" style="height:22px;width:95%" 
				 onclick="parent.fraCommand.ShowWaitWindow(1);afSaikeisan(frmCommand.hidLine.value);afCountSyukkin();afTimeKeisan();afCountKei();parent.fraCommand.asWinClose();"></td>
			<td nowrap width="8%"bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>出勤人数</font></td>
			<td nowrap width="5%"bgcolor=<% = WORK_TABLE_FIELD %> align="right" id="idSu"></td>
			<td nowrap width="7%"bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>エラー</font></td>
			<td nowrap width="5%"bgcolor=<% = WORK_TABLE_FIELD %> align="right" id="idErr"></td>
			<td nowrap width="6%"bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>合計</font></td>
			<td nowrap width="6%"bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>単価①</font></td>
			<td nowrap width="6%" bgcolor=<% = WORK_TABLE_FIELD %> align="right" id="idTan1"></td>
			<td nowrap width="6%"bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>単価②</font></td>
			<td nowrap width="6%" bgcolor=<% = WORK_TABLE_FIELD %> align="right" id="idTan2"></td>
			<td nowrap width="6%"bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>単価③</font></td>
			<td nowrap width="6%" bgcolor=<% = WORK_TABLE_FIELD %> align="right" id="idTan3"></td>
			<td nowrap width="6%"bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>単価④</font></td>
			<td nowrap width="6%" bgcolor=<% = WORK_TABLE_FIELD %> align="right" id="idTan4"></td>
			<td nowrap width="6%"bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>実働</font></td>
			<td nowrap width="7%" bgcolor=<% = WORK_TABLE_FIELD %> align="right" id="idWork"></td>

		<!--ins-sta Ver 5.3.9 by nishimura -->
			<td nowrap width="60px"bgcolor=<% = WORK_TABLE_TITLE %>><font color=white><% =agCntNm(1) %></font></td>
			<td nowrap width="15px" bgcolor=<% = WORK_TABLE_FIELD %> align="right" id="idCnt1"></td>
			<td nowrap width="60px"bgcolor=<% = WORK_TABLE_TITLE %>><font color=white><% =agCntNm(2) %></font></td>
			<td nowrap width="15px" bgcolor=<% = WORK_TABLE_FIELD %> align="right" id="idCnt2"></td>
			<td nowrap width="60px"bgcolor=<% = WORK_TABLE_TITLE %>><font color=white><% =agCntNm(3) %></font></td>
			<td nowrap width="15px" bgcolor=<% = WORK_TABLE_FIELD %> align="right" id="idCnt3"></td>
		<!--ins-end Ver 5.3.9 -->
			</tr>
			
		</table>
		<table width="950px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = WORK_TABLE_BORDERCOLOR %> 
			 bordercolordark=<% = WORK_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = WORK_TABLE_BORDERCOLORLIGHT %>>
		<!--ヘッダー部-->
		<tr height="13" align="center" bgcolor=<% = WORK_TABLE_TITLE %>>
			<td nowrap width="8%" rowspan=2><font color=white>従業員<br>コード</font></td>
			<td nowrap width="11%" rowspan=2><font color=white>氏名</font></td>
			<td nowrap width="2%" rowspan=2><font color=white>従<br>区</font></td>
			<td nowrap width="6%" rowspan=2><a href="javascript:afOpenWindow();"><font color=yellow>勤務<br>区分</font></a></td>
			<td nowrap width="6%" rowspan=2><font color=white>出勤</font></td>
			<td nowrap width="6%" rowspan=2><font color=white>退勤</font></td>
			<td nowrap width="12%" colspan=2><font color=white>休憩①</font></td>
			<td nowrap width="12%" colspan=2><font color=white>休憩②</font></td>
			<td nowrap width="12%" colspan=2><font color=white>休憩③</font></td>
			<td nowrap width="20%" colspan=4><font color=white>単価時間</font></td>
			<td nowrap width="5%" rowspan=2><font color=white>実労<br>時間</font></td>
			
		<!--ins-sta Ver 5.3.9 by nishimura -->
			<td nowrap width="40px" rowspan=2><font color=white><% =agCntNm(1) %></font></td>
			<td nowrap width="40px" rowspan=2><font color=white><% =agCntNm(2) %></font></td>
			<td nowrap width="40px" rowspan=2><font color=white><% =agCntNm(3) %></font></td>
		<!--ins-end Ver 5.3.9 -->
			</tr>
			
		<tr height="13px" align="center" bgcolor=<% = WORK_TABLE_TITLE %>>
			<td nowrap width="6%"><font color=white>開始</font></td>
			<td nowrap width="6%"><font color=white>終了</font></td>
			<td nowrap width="6%"><font color=white>開始</font></td>
			<td nowrap width="6%"><font color=white>終了</font></td>
			<td nowrap width="6%"><font color=white>開始</font></td>
			<td nowrap width="6%"><font color=white>終了</font></td>
			<td nowrap width="5%"><font color=white>①</font></td>
			<td nowrap width="5%"><font color=white>②</font></td>
			<td nowrap width="5%"><font color=white>③</font></td>
			<td nowrap width="5%"><font color=white>④</font></td></tr>
		</table></div></td></tr>
		<script laguage="javascript">
		<!--
		//window.open('', '', 'scrollbars=yes,dependent=yes').document.write('<plaintext>' + document.body.innerHTML);
		-->
		</script>
<%	
	call asCommonHTML

end sub
%>

<%
Sub asEditHTML_SYAIN()
'************************************************************************
'*  関数名　　: asEditHTML_SYAIN 
'*  版数　　　: 001
'*  機能概要　: HTML文作成(社員別)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/08/09 Ver 001 版数を001とする  by 山村
'*			  : 2011/09/05 Rev 11.9.5  勤怠応援先人件費対応 by 橋本
'************************************************************************
Dim apintIdx 
Dim apstrJava
	if agintCnt > 1 then 
		apstrJava="[0]"
	else
		apstrJava=""
	end if
	
	If Request("shiftHanei") = "" Then
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
	End If
	
%>

<body onload="afOnloadJava(1);" onunload="asWindowChk();">
	<center>
	<div id="divList">
	<% If agintShiftHaneiBtnDispFlg = "1" Then %>
	<table width="940px" border="0">
		<tr align="right">
			<td width="850px"></td>
			<td><input type="button" value="シフト反映" id="idbtnShiftHanei" name="btnshiftHanei" <%If afIsDiableShiftHaneiBtn Then Response.Write "disabled" End If%> onclick="afShiftHanei()"></td>
			<td><input type="button" value="シフト上書反映" id="idbtnShiftUwagakiHanei" name="btnshiftUwagakiHanei" <%If afIsDiableShiftHaneiBtn Then Response.Write "disabled" End If%> onclick="afShiftUwagakiHanei()"></td>
		</tr>
	</table>
	<% End If %>
	<table width="973px" border="0" height="90%">
	<tr height="76px"><td>
		<div id="Layer_Top" style="position:absolute; width:100%; height:100%; z-index:1;top: 40px;">
		<table width="950px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = WORK_TABLE_BORDERCOLOR %> 
			 bordercolordark=<% = WORK_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = WORK_TABLE_BORDERCOLORLIGHT %>>
		<tr align="center">
			<td nowrap width="8%"bgcolor=<% = WORK_TABLE_FIELD %> align="center" >
				<input type="button" name="btnKeisan" value="再計算" style="height:22px;width:95%" 
				 onclick="parent.fraCommand.ShowWaitWindow(1);afSaikeisan(frmCommand.hidLine.value);afCountSyukkin();afTimeKeisan();afCountKei();parent.fraCommand.asWinClose();"></td>
			<td nowrap width="8%"bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>出勤日数</font></td>
			<td nowrap width="5%"bgcolor=<% = WORK_TABLE_FIELD %> align="right" id="idSu"></td>
			<td nowrap width="7%"bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>エラー</font></td>
			<td nowrap width="5%"bgcolor=<% = WORK_TABLE_FIELD %> align="right" id="idErr"></td>
			<td nowrap width="6%"bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>合計</font></td>
			<td nowrap width="6%"bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>単価①</font></td>
			<td nowrap width="6%" bgcolor=<% = WORK_TABLE_FIELD %> align="right" id="idTan1"></td>
			<td nowrap width="6%"bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>単価②</font></td>
			<td nowrap width="6%" bgcolor=<% = WORK_TABLE_FIELD %> align="right" id="idTan2"></td>
			<td nowrap width="6%"bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>単価③</font></td>
			<td nowrap width="6%" bgcolor=<% = WORK_TABLE_FIELD %> align="right" id="idTan3"></td>
			<td nowrap width="6%"bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>単価④</font></td>
			<td nowrap width="6%" bgcolor=<% = WORK_TABLE_FIELD %> align="right" id="idTan4"></td>
			<td nowrap width="6%"bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>実働</font></td>
			<td nowrap width="7%" bgcolor=<% = WORK_TABLE_FIELD %> align="right" id="idWork">

		<!--ins-sta Ver 5.3.9 by nishimura -->
			<td nowrap width="60px"bgcolor=<% = WORK_TABLE_TITLE %>><font color=white><% =agCntNm(1) %></font></td>
			<td nowrap width="15px" bgcolor=<% = WORK_TABLE_FIELD %> align="right" id="idCnt1"></td>
			<td nowrap width="60px"bgcolor=<% = WORK_TABLE_TITLE %>><font color=white><% =agCntNm(2) %></font></td>
			<td nowrap width="15px" bgcolor=<% = WORK_TABLE_FIELD %> align="right" id="idCnt2"></td>
			<td nowrap width="60px"bgcolor=<% = WORK_TABLE_TITLE %>><font color=white><% =agCntNm(3) %></font></td>
			<td nowrap width="15px" bgcolor=<% = WORK_TABLE_FIELD %> align="right" id="idCnt3"></td>
		<!--ins-end Ver 5.3.9 -->

			<input type="hidden" name="hidKirikaeTime" value="<%=agstrChgTime%>">
			<input type="hidden" name="hidMatagari" value="0">
			</td></tr>
		</table>
		<table width="950px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = WORK_TABLE_BORDERCOLOR %> 
			 bordercolordark=<% = WORK_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = WORK_TABLE_BORDERCOLORLIGHT %>>
		<!--ヘッダー部-->
		<tr height="13px" align="center" bgcolor=<% = WORK_TABLE_TITLE %>>
			<td nowrap width="3%" rowspan=2><font color=white>日<br>付</font></td>
			<td nowrap width="3%" rowspan=2><font color=white>曜<br>日</font></td>
			<td nowrap width="7%" rowspan=2><a href="javascript:afOpenWindow();"><font color=yellow>勤務<br>区分</font></a></td>
			<td nowrap width="6%" rowspan=2><font color=white>出勤</font></td>
			<td nowrap width="6%" rowspan=2><font color=white>退勤</font></td>
			<td nowrap width="12%" colspan=2><font color=white>休憩①</font></td>
			<td nowrap width="12%" colspan=2><font color=white>休憩②</font></td>
			<td nowrap width="12%" colspan=2><font color=white>休憩③</font></td>
			<td nowrap width="24%" colspan=4><font color=white>単価時間</font></td>
			<td nowrap width="7%" rowspan=2><font color=white>実労<br>時間</font></td>
			
		<!--ins-sta Ver 5.3.9 by nishimura -->
			<td nowrap width="40px" rowspan=2><font color=white><% =agCntNm(1) %></font></td>
			<td nowrap width="40px" rowspan=2><font color=white><% =agCntNm(2) %></font></td>
			<td nowrap width="40px" rowspan=2><font color=white><% =agCntNm(3) %></font></td>
		<!--ins-end Ver 5.3.9 -->
		
			</tr>
		<tr height="13px" align="center" bgcolor=<% = WORK_TABLE_TITLE %>>
			<td nowrap width="7%"><font color=white>開始</font></td>
			<td nowrap width="7%"><font color=white>終了</font></td>
			<td nowrap width="7%"><font color=white>開始</font></td>
			<td nowrap width="7%"><font color=white>終了</font></td>
			<td nowrap width="7%"><font color=white>開始</font></td>
			<td nowrap width="7%"><font color=white>終了</font></td>
			<td nowrap width="6%"><font color=white>①</font></td>
			<td nowrap width="6%"><font color=white>②</font></td>
			<td nowrap width="6%"><font color=white>③</font></td>
			<td nowrap width="6%"><font color=white>④</font></td></tr>
		</table></div></td></tr>
		
<%	
	call asCommonHTML
end sub
%>

<%
Sub asCommonHTML()
'************************************************************************
'*  関数名　　: asCommonHTML 
'*  版数　　　: 001
'*  機能概要　: 共通HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/08/09 Ver 001 版数を001とする  by 山村
'*            : 2005/09/14 Rev5.9.22 勤怠締制御機能追加に対応 by 安倍
'*			  : 2010/10/06 Rev 10.10.6 ｴﾗｰ時背景色変更 by 神田
'*			  : 2011/09/05 Rev 11.9.5  勤怠応援先人件費対応 by 橋本
'*　　　　    : 2011/10/20 Rev 11.10.20 締制御されているラベル項目に対してシフト反映のバグ修正(社員とPAとで制御が異なる) by M.Iiduka
'************************************************************************
Dim apintIdx			'ﾙｰﾌﾟｶｳﾝﾀ
Dim apintIdx2			'ﾙｰﾌﾟｶｳﾝﾀ2
Dim apintWidth			'ﾃｰﾌﾞﾙｾﾙ幅
Dim apintWidth2			'ﾃｰﾌﾞﾙｾﾙ幅2
'ins-sta Rev 5.3.9 by nishimura
Dim apstrTextValue(26)	'ﾃｰﾌﾞﾙﾃﾞｰﾀ
'Dim apstrTextValue(7)	'ﾃｰﾌﾞﾙﾃﾞｰﾀ
Dim apintCntIdx			'ｶｳﾝﾄ表示用ｶｳﾝﾀ
Dim apintTankaIdx_min	'単価時間の最小idx
Dim apTankaTime(4)		'単価時間
Dim apTankaTimeKbn(4)	'単価時間区分
Dim apTankaTimeUp(4)	'単価時間UP幅
Dim apTankaTimeIdx(4)	'単価時間ｲﾝﾃﾞｯｸｽ
Dim apTankaSinyaKbn(4)	'深夜区分1～4
Dim apintIdx3			'ﾙｰﾌﾟｶｳﾝﾀ3
Dim apintWidth3			'ﾃｰﾌﾞﾙｾﾙ幅3
Dim apIdTan(5)			'単価時間数
'ins-end Rev 5.3.9
Dim apstrTextPty		'ﾃｰﾌﾞﾙﾌﾟﾛﾊﾟﾃｨ

Const KIRIAGE = 0
Const KIRISUTE = 1

%>

	<tr><td>
		<div id="Layer_Bottom" style="position:absolute; width:100%; height:100%; overflow: auto;z-index:1; top: 110px;">
		<table width="950px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = WORK_TABLE_BORDERCOLOR %> 
			 bordercolordark=<% = WORK_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = WORK_TABLE_BORDERCOLORLIGHT %>>
		<!--<form name="frmUpdate" method="post" action="update.asp" target="_self">-->
		<form id="frmUpdate" name="frmUpdate" method="post" action="update.asp" target="_self">
		<div id="divUpdate">
		<!--明細部-->
<%
	'データの数分ﾙｰﾌﾟ
	for apintIdx=0 to agintCnt-1
	
		'ins-sta Rev 5.3.9 by nishimura 小数第4桁を2桁に切捨て時間単価1～4を画面にセット,念の為に実働も小数第2桁に切捨て
		'                               →小数第3位を四捨五入に変更
		for apintIdx2 = 1 to 5
			'apIdTan(apintIdx2) = fix(agstrInf(11 + apintIdx2 - agblnSelect,apintIdx) * 100) / 100
			apIdTan(apintIdx2) = Round(agstrInf(11 + apintIdx2 - agblnSelect,apintIdx) , 2)
		next 
		'ins-end Rev 5.3.9

'--chg sta Rev 10.10.6---
		'正常時の背景色をｾｯﾄ		
		If Cint(agstrInf(22,apintIdx))=1 Then
			%><input type="hidden" id="hidDefaultBGColor<%=apintIdx%>" name="hidDefaultBGColor" value="Khaki"><%
		Else
			%><input type="hidden" id="hidDefaultBGColor<%=apintIdx%>" name="hidDefaultBGColor" value="<%=WORK_TABLE_FIELD%>"><%
		End If

		'勤務区分が2未満(0 or 1)で実労時間がｾﾞﾛの場合は、ｴﾗｰで背景色変更
		'Rev 10.11.22 edit Cint → Ccur
		'If Cint(agstrInf(3-agblnSelect,apintIdx)) < 2 And Cint(agstrInf(16-agblnSelect,apintIdx)) = 0 Then
		If Cint(agstrInf(3-agblnSelect,apintIdx)) <> "" Then
		If Cint(agstrInf(3-agblnSelect,apintIdx)) < 2 And Ccur(agstrInf(16-agblnSelect,apintIdx)) = 0 Then
		%>
		<thead id="idColData" bgcolor=<%=P_CON_ERR_TABLE%>><%
		Else
			If Cint(agstrInf(22,apintIdx))=1 Then
		%>
		<thead id="idColData" bgcolor="Khaki"><%
			Else
			%>
		<thead id="idColData" bgcolor=<%=WORK_TABLE_FIELD%>><%
			End If
		End If
		End If
			%>
			<tr align="left" nowrap height="25px" ><%

'			if cint(agstrInf(22,apintIdx))=1 then
			%>
<!--			<tr align="left" nowrap bgcolor=Khaki height="25px" >		-->
			<%
'			else
			%>
<!--			<tr align="left" nowrap bgcolor=<%'=WORK_TABLE_FIELD%> height="25px" >		-->
			<%
'			end if
'--chg end Rev 10.10.6---

		if agblnSelect=0 then
		'日別入力の場合	
			if agstrInf(27,apintIdx) = "1" Then
				apstrTextPty = "hidden"
			else
				apstrTextPty = "text"

				'修正区分
				'店舗起動時、修正区分が(1:店舗修正不可）の時、社員は出力しない
				if cstr(Session("WK_ComType"))= con_tenpo then
					select case agintSyuseiKbn  
					case "1" 
						if cint(agstrInf(23,apintIdx)) = 0 then
							apstrTextPty = "hidden"
						end if
					case "2"
						apstrTextPty = "hidden"
					end select
				end if
			
				If apstrTextPty <> "hidden" Then
					' 勤怠締制御されていないか調べる ※ 店舗CD, 社員区分, 年月日
					If afCheckKintaiCtrl(agstrInf(20,apintIdx), agstrInf(23,apintIdx), agstrDate) = True Then
						' 締制御されている
						apstrTextPty = "hidden"
					End If
				End If
			end if
			
			select case apstrTextPty
			case "hidden"
				for apintIdx2=0 to 7
					apstrTextValue(apintIdx2) = agstrInf(4-agblnSelect+apintIdx2,apintIdx)
				next
				
				'ins-sta Rev 5.3.9 by nishimura ｶｳﾝﾄ１～３表示
				for apintIdx2 = 24 to 26
					apstrTextValue(apintIdx2) = agstrInf(apintIdx2,apintIdx)
				next
				'ins-end Rev 5.3.9
				
			case "text"
				'ins-sta Rev 5.3.9 by nishimura
				for apintIdx2=0 to 26
				'for apintIdx2=0 to 7
				'ins-end Rev 5.3.9
					apstrTextValue(apintIdx2) = ""
				next
			end select
			
			apintWidth = "6%"
			apintWidth2 = "5%"
			apintWidth3 = "5%"
			
			'シフト反映ボタン押下時
			If Request("shiftHanei") <> "" And agblnJininHaitiExistFlg And CStr(apstrTextPty)="text" Then
				'シフトデータ反映判定
				Call asGetShiftData(apintIdx)
			End If
			%>	
			<td nowrap align="right" width="8%"><%=agstrInf(0,apintIdx)%>
				<input type="hidden" name="hidUpCtrl" value="0">
				<input type="hidden" id="hidSyainCd<%=apintIdx%>" name="hidSyainCd" value="<%=agstrInf(0,apintIdx)%>">
				<input type="hidden" name="hidWorkDate" value="<%=agstrDate%>"></td>
			<td width="11%"><%=agstrInf(1,apintIdx)%></td>
			<td nowrap align="center" width="2%"><%=agstrInf(2,apintIdx)%></td>
			<td nowrap width="47px">
				<input type="<%=apstrTextPty%>" id="txtKinmKbn<%=apintIdx%>"name="txtKinmKbn" style="width:14px; text-align:right;<%If agblnShiftData Then Response.Write "color:red" End If %>"
				 onblur="afKinmuKbn(this.value,<%=apintIdx%>);frmCommand.hidLine.value=<%=apintIdx%>;" 
				 value="<%If agblnShiftData Then Response.Write(agArrDispShiftData(1,agShiftIdx)) Else  Response.Write(agstrInf(3,apintIdx)) End If%>"
				 maxlength="1" onfocus="this.focus();if(frmCommand.hidLine.value!=<%=apintIdx%>){afSaikeisan(frmCommand.hidLine.value);}"><font id="idKbn"><%If agblnShiftData Then Response.Write(agstrKinmKbn(Cint(agArrDispShiftData(1,agShiftIdx)))) Else Response.Write(agstrKinmKbn(cint(agstrInf(3,apintIdx)))) End If%></font>
				<input type="hidden" id="hidKinmKbn<%=apintIdx%>" name="hidKinmKbn" value="<%=agstrInf(3,apintIdx)%>">
				<input type="hidden" name="hidOuenFlg" value="<%=agstrInf(22,apintIdx)%>"></td>
<%		else
		'社員別入力の場合	
			if agstrInf(27,apintIdx) = "1" Then
				apstrTextPty = "hidden"
			else
				apstrTextPty = "text"
				'修正区分
				'店舗起動時、修正区分が(1:店舗修正不可）の時、社員は出力しない
				if cstr(Session("WK_ComType"))= con_tenpo then
					select case agintSyuseiKbn  
					case "1" 
						if cint(agstrInf(23,apintIdx)) = 0 then
							apstrTextPty = "hidden"
						end if
					case "2"
						apstrTextPty = "hidden"
					end select
				end if

				If apstrTextPty <> "hidden" Then
					' 勤怠締制御されていないか調べる ※ 店舗CD, 社員区分, 年月日
					If afCheckKintaiCtrl(agstrInf(19,apintIdx), agstrInf(23,apintIdx), agstrInf(21,apintIdx)) = True Then
						' 締制御されている
						apstrTextPty = "hidden"
					End If
				End If
			end if			
			
			select case apstrTextPty
			case "hidden"
				
				for apintIdx2=0 to 7
					apstrTextValue(apintIdx2) = agstrInf(4-agblnSelect+apintIdx2,apintIdx)
				next
				for apintIdx2 = 24 to 26
					apstrTextValue(apintIdx2) = agstrInf(apintIdx2,apintIdx)
				next
			case "text"
				for apintIdx2=0 to 26
					apstrTextValue(apintIdx2) = ""
				next
			end select
			
			apintWidth = "7%"	
			apintWidth2 = "6%"
			apintWidth3 = "7%"
			
			'シフト反映ボタン押下時
			If Request("shiftHanei") <> "" And agblnJininHaitiExistFlg Then
				'シフトデータ反映判定
				Call asGetShiftData(apintIdx)
			End If
			
			%>
			<td nowrap align="right" width="3%"><%=agstrInf(0,apintIdx)%>
				<input type="hidden" name="hidUpCtrl" value="0">
				<input type="hidden" id="hidDispKey<%=apintIdx%>" name="hidDispKey" value="<%=agstrInf(0,apintIdx)%>">
				<input type="hidden" id="hidSyainCd<%=apintIdx%>" name="hidSyainCd" value="<%=aglngSyainCd%>">
				<input type="hidden" name="hidWorkDate" value="<%=agstrInf(21,apintIdx)%>"></td>
			<td nowrap align="center" width="3%"><%=agstrInf(1,apintIdx)%></td>
			<td nowrap width="7%">
				<input type="<%=apstrTextPty%>" id="txtKinmKbn<%=apintIdx%>"name="txtKinmKbn" style="width:14px; text-align:right;<%If agblnShiftData Then Response.Write "color:red" End If %>"
				 onblur="afKinmuKbn(this.value,<%=apintIdx%>);frmCommand.hidLine.value=<%=apintIdx%>;" 
				 value="<% If agblnShiftData Then Response.Write(agArrDispShiftData(1,agShiftIdx)) Else Response.Write(agstrInf(2,apintIdx)) End If%>"
				 maxlength="1" onfocus="this.focus();if(frmCommand.hidLine.value!=<%=apintIdx%>){afSaikeisan(frmCommand.hidLine.value);}">
				<font id="idKbn">
					<%If agblnShiftData Then Response.Write(agstrKinmKbn(Cint(agArrDispShiftData(1,agShiftIdx)))) Else Response.Write(agstrKinmKbn(cint(agstrInf(2,apintIdx)))) End If%>
				</font>
				<input type="hidden" name="hidKinmKbn" value="<%=agstrInf(2,apintIdx)%>">
				<input type="hidden" name="hidOuenFlg" value="<%=agstrInf(22,apintIdx)%>"></td>
<%		end if	
%>
			<td nowrap width="6%" align="center"><%=apstrTextValue(0)%>
				<input type="<%=apstrTextPty%>" id="txtSyukkin<%=apintIdx%>" name="txtSyukkin" style="width:100%;<%If agblnShiftData Then Response.Write "color:red" End If %>"
				 value="<%If agblnShiftData Then Response.Write(agArrDispShiftData(2,agShiftIdx)) Else Response.Write(agstrInf(4-agblnSelect,apintIdx)) End If%>"
				 maxlength="5" onfocus="this.focus();if(frmCommand.hidLine.value!=<%=apintIdx%>){afSaikeisan(frmCommand.hidLine.value);}"
				 onblur="if(afTimeRound(this,<%=agstrRndSyukkin%>,<%=KIRIAGE%>)){afKbnSet(<%=apintIdx%>);frmCommand.hidLine.value=<%=apintIdx%>;}">

				<input type="hidden" id="hidSyainKbn<%=apintIdx%>" name="hidSyainKbn" value="<%=agstrInf(23,apintIdx)%>">
				<input type="hidden" id="hidSyukkin<%=apintIdx%>" name="hidSyukkin" value="<%=agstrInf(4-agblnSelect,apintIdx)%>">
				<input type="hidden" id="hidWork<%=apintIdx%>" name="hidWork" value="<%=agstrInf(16-agblnSelect,apintIdx)%>">
				
				<input type="hidden" id="hidTan1_<%=apintIdx%>" name="hidTan1" value="<%=agstrInf(12-agblnSelect,apintIdx)%>">
				<input type="hidden" id="hidTan2_<%=apintIdx%>" name="hidTan2" value="<%=agstrInf(13-agblnSelect,apintIdx)%>">
				<input type="hidden" id="hidTan3_<%=apintIdx%>" name="hidTan3" value="<%=agstrInf(14-agblnSelect,apintIdx)%>">
				<input type="hidden" id="hidTan4_<%=apintIdx%>" name="hidTan4" value="<%=agstrInf(15-agblnSelect,apintIdx)%>">
				<input type="hidden" id="hidRest1_<%=apintIdx%>" name="hidRest1" value="<%=agstrInf(17-agblnSelect,apintIdx)%>">
				<input type="hidden" id="hidRest2_<%=apintIdx%>" name="hidRest2" value="<%=agstrInf(18-agblnSelect,apintIdx)%>">
				<input type="hidden" id="hidRest3_<%=apintIdx%>" name="hidRest3" value="<%=agstrInf(19-agblnSelect,apintIdx)%>">
				<input type="hidden" id="hidTenpoCd<%=apintIdx%>" name="hidTenpoCd" value="<%=agstrInf(20-agblnSelect,apintIdx)%>">
				<input type="hidden" id="hidBusyoCd<%=apintIdx%>" name="hidBusyoCd" value="<%=agstrInf(21-agblnSelect,apintIdx)%>">

				<% 'ins-sta Rev 5.3.9 by nishimura %>
				<input type="hidden" id="hidTanFull1_<%=apintIdx%>" name="hidTanFull1" value="<%=agstrInf(12-agblnSelect,apintIdx)%>">
				<input type="hidden" id="hidTanFull2_<%=apintIdx%>" name="hidTanFull2" value="<%=agstrInf(13-agblnSelect,apintIdx)%>">
				<input type="hidden" id="hidTanFull3_<%=apintIdx%>" name="hidTanFull3" value="<%=agstrInf(14-agblnSelect,apintIdx)%>">
				<input type="hidden" id="hidTanFull4_<%=apintIdx%>" name="hidTanFull4" value="<%=agstrInf(15-agblnSelect,apintIdx)%>">
				<input type="hidden" id="hidRestFull1_<%=apintIdx%>" name="hidRestFull1" value="<%=agstrInf(17-agblnSelect,apintIdx)%>">
				<input type="hidden" id="hidRestFull2_<%=apintIdx%>" name="hidRestFull2" value="<%=agstrInf(18-agblnSelect,apintIdx)%>">
				<input type="hidden" id="hidRestFull3_<%=apintIdx%>" name="hidRestFull3" value="<%=agstrInf(19-agblnSelect,apintIdx)%>">
				<% 'ins-end Rev 5.3.9 %>
				</td>
			<td nowrap width="6%" align="center"><%=apstrTextValue(1)%>
				<input type="<%=apstrTextPty%>" id="txtTaikin<%=apintIdx%>" name="txtTaikin" style="width:100%;<%If agblnShiftData Then Response.Write "color:red" End If %>"
				 value="<%If agblnShiftData Then Response.Write(agArrDispShiftData(3,agShiftIdx)) Else Response.Write(agstrInf(5-agblnSelect,apintIdx)) End If%>"
				 maxlength="5" onfocus="this.focus();if(frmCommand.hidLine.value!=<%=apintIdx%>){afSaikeisan(frmCommand.hidLine.value);}"
				 onblur="if(afTimeRound(this,<%=agstrRndSyukkin%>,<%=KIRISUTE%>)){afKbnSet(<%=apintIdx%>);frmCommand.hidLine.value=<%=apintIdx%>;}">
				<input type="hidden" id="hidTaikin<%=apintIdx%>" name="hidTaikin" value="<%=agstrInf(5-agblnSelect,apintIdx)%>"></td>
			<td nowrap width="<%=apintWidth%>" align="center"><%=apstrTextValue(2)%>
				<input type="<%=apstrTextPty%>" id="txtRest1S_<%=apintIdx%>" name="txtRest1S" style="width:100%;<%If agblnShiftData Then Response.Write "color:red" End If %>"
				 value="<%If agblnShiftData Then Response.Write(agArrDispShiftData(4,agShiftIdx)) Else Response.Write(agstrInf(6-agblnSelect,apintIdx)) End If%>"
				 maxlength="5" onfocus="this.focus();if(frmCommand.hidLine.value!=<%=apintIdx%>){afSaikeisan(frmCommand.hidLine.value);}"
				 onblur="if(afTimeRound(this,<%=agstrRndRest%>,<%=KIRISUTE%>)){frmCommand.hidLine.value=<%=apintIdx%>;}">
				<input type="hidden" id="hidRest1S_<%=apintIdx%>" name="hidRest1S" value="<%=agstrInf(6-agblnSelect,apintIdx)%>"></td>
			<td nowrap width="<%=apintWidth%>" align="center"><%=apstrTextValue(3)%>
				<input type="<%=apstrTextPty%>" id="txtRest1E_<%=apintIdx%>" name="txtRest1E" style="width:100%;<%If agblnShiftData Then Response.Write "color:red" End If %>"
				 value="<%If agblnShiftData Then Response.Write(agArrDispShiftData(5,agShiftIdx)) Else Response.Write(agstrInf(7-agblnSelect,apintIdx)) End If%>"
				 maxlength="5" onfocus="this.focus();if(frmCommand.hidLine.value!=<%=apintIdx%>){afSaikeisan(frmCommand.hidLine.value);}"
				 onblur="if(afTimeRound(this,<%=agstrRndRest%>,<%=KIRIAGE%>)){frmCommand.hidLine.value=<%=apintIdx%>;}">
				<input type="hidden" id="hidRest1E_<%=apintIdx%>" name="hidRest1E" value="<%=agstrInf(7-agblnSelect,apintIdx)%>"></td>
			<td nowrap width="<%=apintWidth%>" align="center"><%=apstrTextValue(4)%>
				<input type="<%=apstrTextPty%>" id="txtRest2S_<%=apintIdx%>" name="txtRest2S" style="width:100%;<%If agblnShiftData Then Response.Write "color:red" End If %>"
				 value="<%If agblnShiftData Then Response.Write(agArrDispShiftData(6,agShiftIdx)) Else Response.Write(agstrInf(8-agblnSelect,apintIdx)) End If%>"
				 maxlength="5" onfocus="this.focus();if(frmCommand.hidLine.value!=<%=apintIdx%>){afSaikeisan(frmCommand.hidLine.value);}"
				 onblur="if(afTimeRound(this,<%=agstrRndRest%>,<%=KIRISUTE%>)){frmCommand.hidLine.value=<%=apintIdx%>;}">
				<input type="hidden" id="hidRest2S_<%=apintIdx%>" name="hidRest2S" value="<%=agstrInf(8-agblnSelect,apintIdx)%>"></td>
			<td nowrap width="<%=apintWidth%>" align="center"><%=apstrTextValue(5)%>
				<input type="<%=apstrTextPty%>" id="txtRest2E_<%=apintIdx%>" name="txtRest2E" style="width:100%;<%If agblnShiftData Then Response.Write "color:red" End If %>"
				 value="<%If agblnShiftData Then Response.Write(agArrDispShiftData(7,agShiftIdx)) Else Response.Write(agstrInf(9-agblnSelect,apintIdx)) End If%>"
				 maxlength="5" onfocus="this.focus();if(frmCommand.hidLine.value!=<%=apintIdx%>){afSaikeisan(frmCommand.hidLine.value);}"
				 onblur="if(afTimeRound(this,<%=agstrRndRest%>,<%=KIRIAGE%>)){frmCommand.hidLine.value=<%=apintIdx%>;}">
				<input type="hidden" id="hidRest2E_<%=apintIdx%>" name="hidRest2E" value="<%=agstrInf(9-agblnSelect,apintIdx)%>"></td>
			<td nowrap width="<%=apintWidth%>" align="center"><%=apstrTextValue(6)%>
				<input type="<%=apstrTextPty%>" id="txtRest3S_<%=apintIdx%>" name="txtRest3S" style="width:100%;<%If agblnShiftData Then Response.Write "color:red" End If %>"
				 value="<%If agblnShiftData Then Response.Write(agArrDispShiftData(8,agShiftIdx)) Else Response.Write(agstrInf(10-agblnSelect,apintIdx)) End If%>"
				 maxlength="5" onfocus="this.focus();if(frmCommand.hidLine.value!=<%=apintIdx%>){afSaikeisan(frmCommand.hidLine.value);}"
				 onblur="if(afTimeRound(this,<%=agstrRndRest%>,<%=KIRISUTE%>)){frmCommand.hidLine.value=<%=apintIdx%>;}">
				<input type="hidden" id="hidRest3S_<%=apintIdx%>" name="hidRest3S" value="<%=agstrInf(10-agblnSelect,apintIdx)%>"></td>
			<td nowrap width="<%=apintWidth%>" align="center"><%=apstrTextValue(7)%>
				<input type="<%=apstrTextPty%>" id="txtRest3E_<%=apintIdx%>" name="txtRest3E" style="width:100%;<%If agblnShiftData Then Response.Write "color:red" End If %>"
				 value="<%If agblnShiftData Then Response.Write(agArrDispShiftData(9,agShiftIdx)) Else  Response.Write(agstrInf(11-agblnSelect,apintIdx)) End If%>"
				 maxlength="5" onfocus="this.focus();if(frmCommand.hidLine.value!=<%=apintIdx%>){afSaikeisan(frmCommand.hidLine.value);}"
				 onblur="if(afTimeRound(this,<%=agstrRndRest%>,<%=KIRIAGE%>)){frmCommand.hidLine.value=<%=apintIdx%>;}">
				<input type="hidden" id="hidRest3E_<%=apintIdx%>" name="hidRest3E" value="<%=agstrInf(11-agblnSelect,apintIdx)%>"></td>
	<%	if apIdTan(1)=0 then		
	%>			<td nowrap align="right" width="<%=apintWidth2%>" id="idTanka1">&nbsp;</td>
	<%	else
	%>			<td nowrap align="right" width="<%=apintWidth2%>" id="idTanka1"><%=FormatNumber(apIdTan(1),2,-1,0,-1)%></td>
	<%	end if	
		if apIdTan(2)=0 then		
	%>			<td nowrap align="right" width="<%=apintWidth2%>" id="idTanka2">&nbsp;</td>
	<%	else
	%>			<td nowrap align="right" width="<%=apintWidth2%>" id="idTanka2"><%=FormatNumber(apIdTan(2),2,-1,0,-1)%></td>
	<%	end if	
		if apIdTan(3)=0 then		
	%>			<td nowrap align="right" width="<%=apintWidth2%>" id="idTanka3">&nbsp;</td>
	<%	else
	%>			<td nowrap align="right" width="<%=apintWidth2%>" id="idTanka3"><%=FormatNumber(apIdTan(3),2,-1,0,-1)%></td>
	<%	end if	
		if apIdTan(4)=0 then		
	%>			<td nowrap align="right" width="<%=apintWidth2%>" id="idTanka4">&nbsp;</td>
	<%	else
	%>			<td nowrap align="right" width="<%=apintWidth2%>" id="idTanka4"><%=FormatNumber(apIdTan(4),2,-1,0,-1)%></td>
	<%	end if	
		if apIdTan(5)=0 then		
	%>			<td nowrap align="right" width="<%=apintWidth3%>" id="idJitudo">&nbsp;</td>
	<%	else
	%>			<td nowrap align="right" width="<%=apintWidth3%>" id="idJitudo"><%=FormatNumber(apIdTan(5),2,-1,0,-1)%></td>
	<%	end if	
	%>		
			
<% 'ins-end Rev 5.3.9 by nishimura 項目追加(ｶｳﾝﾄ１～３・単価時間１～４、区分、UP幅、残業時間区分、残業UP幅) %>
	<% for apintCntIdx = 1 to 3 %>
		<td nowrap width="40px" align="right">
		<% if IsNull(agstrInf(23 + apintCntIdx,apintIdx)) or agstrInf(23 + apintCntIdx,apintIdx) = "" or agstrInf(23 + apintCntIdx,apintIdx) = "0" then %>
			<input type="<%=apstrTextPty%>" id="txtCnt<%=apintCntIdx%>_<%=apintIdx%>" name="txtCnt<%=apintCntIdx%>" style="width:36px;text-align:right;" value="" maxlength="2"
				onfocus="this.focus();" onblur = "afChkCnt(<%=apintIdx%>,<%=apintCntIdx%>);">
			<input type="hidden" name="hidCnt<%=apintCntIdx%>" value="0">			
		<% else %>
			<% =apstrTextValue(23 + apintCntIdx) %>
			<input type="<%=apstrTextPty%>" id="txtCnt<%=apintCntIdx%>_<%=apintIdx%>" name="txtCnt<%=apintCntIdx%>" style="width:36px;text-align:right;" value="<%=agstrInf(23 + apintCntIdx,apintIdx)%>" maxlength="2"
				onfocus="this.focus();" onblur = "afChkCnt(<%=apintIdx%>,<%=apintCntIdx%>);">
			<input type="hidden" name="hidCnt<%=apintCntIdx%>" value="<%=agstrInf(23 + apintCntIdx,apintIdx)%>">			
		<% end if %>
		</td>
	<% next %>
	
	<% '単価時間１～４の最小時間が設定されたｲﾝﾃﾞｯｸｽを取得
	apintTankaIdx_min = 1
	for apintCntIdx = 1 to 3
		if agstrInf(INF_GYOTAI + apintCntIdx + 1,apintIdx) <> "" and agstrInf(INF_GYOTAI + apintCntIdx,apintIdx) > agstrInf(INF_GYOTAI + apintCntIdx + 1,apintIdx) then
			apintTankaIdx_min = apintCntIdx + 1
			exit for
		end if
	next 
	apintCntIdx = apintTankaIdx_min
	
	'変数の初期化
	for apintIdx2 = 1 to 4
		apTankaTimeIdx(apintIdx2) = "0"
		apTankaTime(apintIdx2) = ""
		apTankaTimeKbn(apintIdx2) = "1"
		apTankaTimeUp(apintIdx2) = "0"
		apTankaSinyaKbn(apintIdx2) = "0"
	next 
	
	'単価時間１～４を昇順に並び替える
	apintIdx3 = 0
	for apintIdx2 = 1 to 4
	
		'単価時間が設定されている時
		if agstrInf(INF_GYOTAI + apintCntIdx,apintIdx) <> "" then
			'ｶｳﾝﾄUp
			apintIdx3 = apintIdx3 + 1					
			apTankaTimeIdx(apintIdx3) = apintCntIdx
			apTankaTime(apintIdx3) = agstrInf(INF_GYOTAI + apintCntIdx,apintIdx)
			apTankaTimeKbn(apintIdx3) = agstrInf(INF_GYOTAI + apintCntIdx + 4 ,apintIdx)
			apTankaTimeUp(apintIdx3) = agstrInf(INF_GYOTAI + apintCntIdx + 4*2,apintIdx)
			apTankaSinyaKbn(apintIdx3) = agstrInf(INF_GYOTAI + apintCntIdx + 4*3,apintIdx)
		end if 
		if apintCntIdx = 4 then
			apintCntIdx = 1
		else
			apintCntIdx = apintCntIdx + 1
		end if

	next
	
	for apintCntIdx = 1 to 4 
	%>
		<input type="hidden" name="hidTime<%=apintCntIdx%>" value="<%=apTankaTime(apintCntIdx)%>">			
		<input type="hidden" name="hidTimeIdx<%=apintCntIdx%>" value="<%=apTankaTimeIdx(apintCntIdx)%>">
		<input type="hidden" name="hidTimeKbn<%=apintCntIdx%>" value="<%=apTankaTimeKbn(apintCntIdx)%>">
		<input type="hidden" name="hidTimeUp<%=apintCntIdx%>" value="<%=apTankaTimeUp(apintCntIdx)%>">
		<input type="hidden" name="hidSinyaKbn<%=apintCntIdx%>" value="<%=apTankaSinyaKbn(apintCntIdx)%>">

	<% 
	next %>
	<input type="hidden" name="hidZanKbn" value="<%=agstrInf(INF_ZAN_KBN,apintIdx)%>">			
	<input type="hidden" name="hidZanUp" value="<%=agstrInf(INF_ZAN_UP,apintIdx)%>">			
	<input type="hidden" name="hidBaseKbn" value="<%=agstrInf(INF_BASE_KBN,apintIdx)%>">			
	<input type="hidden" name="hidBaseUp" value="<%=agstrInf(INF_BASE_UP,apintIdx)%>">			
	
<% 'ins-end Rev 5.3.9 %>			
			<input type="hidden" name="hidShiftHaneiFlg" value="<%=agblnShiftData%>">		
			</tr>
<%'--add sta Rev 10.10.6---%>
		</thead>
<%'--add end Rev 10.10.6---%>

<%	next	%>
			<input type="hidden" name="selTenpo" value="<%=aglngTenpoCd%>">
			<input type="hidden" name="hidKirikaeTime" value="<%=agstrChgTime%>">
			<input type="hidden" name="hidMatagari" value="0">
			<input type="hidden" name="selKigyoList" value="<%=aglngKigyoCd%>">
			<input type="hidden" name="selSearch" value="<%=agblnSelect%>">
			<input type="hidden" name="hidJinkenhiTekiyou" value="<%=agintJinkenhiTekiyou%>">
			<input type="hidden" name="hidShiftHaneiBtnDispFlg" value="<%=agintShiftHaneiBtnDispFlg%>">
			</div>
		</form>
		<form name="frmCommand" method="post" action="command.asp" target="fraCommand">
			<input type="hidden" name="hidLine">
			<input type="hidden" name="hidCommandPhase" value="1"></form>
		</table></div></td></tr>
	</table></div></center>
	<% If Request("shiftHanei") <> "" Then %>
	<script language="javascript">
	<!--
	    /**
     * 初期ロード処理
     */
    $(document).ready(function(){
		afOnloadJava(1);
		asjReCalc();
	});
	-->
	</script>
	<% Else
		Call asEditJAVA
	   End If %>
<% 'call asEditJAVA %>
</body>

</html>

<%
end sub
%>

<%
Sub asSetKinmuKbn()
'************************************************************************
'*  関数名　　: asSetKinmuKbn 
'*  版数　　　: 001
'*  機能概要　: 勤務区分ｾｯﾄ
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/08/08 Ver 001 版数を001とする  by 山村
'************************************************************************
    '勤務区分ｾｯﾄ
    agstrKinmKbn(0)="通常"
    agstrKinmKbn(1)="休出"
    agstrKinmKbn(2)="公休"
    agstrKinmKbn(3)="有給"
    agstrKinmKbn(4)="代休"
    agstrKinmKbn(5)="欠勤"
    agstrKinmKbn(6)="忌引"
end sub
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/08/07 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrMsg


If Request("shiftHanei") = "" Then
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
End If

	select case apintMsgCd
'	case 1
'		apstrMsg = "該当する社員がいません"
	case 2
		apstrMsg = "勤怠基本マスタが設定されていないか<br>該当する社員が存在しません"
	case 1,3
		apstrMsg = "該当するデータがありません"
	case 4
		apstrMsg = "対象となる社員がいません"
		
	'ins-sta Rev 5.3.9 by nishimura
	case 5
		apstrMsg = "単価時間が設定されていません"
	case 6
		apstrMsg = "業態が設定されていません"
	'ins-end Rev 5.3.9
	
	case 99
		apstrMsg = "処理がタイムアウトになりました</br>時間をおいて再度実行してください"
	end select
	
%>
<body onload="frmCommand.submit();afSendSyainNm();" onunload="asWindowChk();">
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
	parent.fraSearch.idSyainNm.innerText = " " + "<%=agstrSyainNm%>";
}
//-->
</script>

</html>
<%
	
end sub
%>

<%
function afChkSime(inSyaincd,inSyainKbn,inTemp,outSime) 
'************************************************************************
'*  関数名　　: afChkSime()
'*  版数　　　: 5.3.9
'*  機能概要　: 締チェック
'*  引数　　　: inSyaincd:社員コード,inSyainKbn:社員区分,inTemp:店舗コード,
'*  戻り値　　: outSime:1:締済,"":未締
'*  備考　　　:
'*  更新履歴　: 2005/03/04 Ver 001 版数を001とする by nishimura
'************************************************************************
Dim apintTemp			'Temp変数
Dim apstrTemp()			'Temp配列
Dim xIdx				'ｶｳﾝﾀ

    afChkSime = False   '戻値初期化
	
	'①勤務当時の所属店舗で締処理が行われたかチェック
	'  B_勤怠集計Fから対象社員データを抽出
	
	xStr = "SELECT 社員CD"
	xStr = xStr & " FROM B_勤怠締集計F"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
	xStr = xStr & " AND 社員CD = " & inSyaincd
	xStr = xStr & " AND 年月 = '" & agstrDate & "'"
	
	select case cfMkArraySearchData(xStr,apintTemp,apstrTemp,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afChkSime(list.asp):" & err.Description & "【SQL】:" & xStr, "Error", "gbf050")
		call asDisplayMsg(99)
		exit function
	case SQL_SUCCESS
	'検索データあり
		outSime = "1"
		afChkSime = true	'戻値設定  
		exit function
	end select
	
	'②企業単位に締処理が行われたかチェック
	'  B_勤怠締F抽出
	
	xStr = "SELECT [店舗CD], [締年月度], [締年月度PA]"
	xStr = xStr & " FROM B_勤怠締F"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
	xStr = xStr & " AND 店舗CD IN (0," & inTemp & ")"
	xStr = xStr & " ORDER BY 店舗CD"
	
	select case cfMkArraySearchData(xStr,apintTemp,apstrTemp,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afChkSime(list.asp):" & err.Description & "【SQL】:" & xStr, "Error", "gbf050")
		call asDisplayMsg(99)
		exit function
	case SQL_SUCCESS
	'検索データあり
		For xIdx = 0 to apintTemp - 1
			
			if inSyainKbn = "0" then
				'社員の時
				if IsNull(apstrTemp(1,xidx)) = false and apstrTemp(1,xidx) >= agstrDate then
					outSime = "1"
					afChkSime = true	'戻値設定  
					exit function
				end if
			else
				'ﾊﾟｰﾄ/ｱﾙﾊﾞｲﾄの時
				if IsNull(apstrTemp(2,xidx)) = false and apstrTemp(2,xidx) >= agstrDate then
					outSime = "1"
					afChkSime = true	'戻値設定  
					exit function
				end if
			end if
			
		Next
	end select
	
	outSime = ""

	afChkSime = true	'戻値設定  
    
End Function
%>

<%
function afSetTankaTime(inTempcd,inGyotaicd,inDate,inHoriday,byRef outTime1_s,byRef outTime2_s,byRef outTime3_s,byRef outTime4_s,byRef outTimeKbn1,byRef outTimeKbn2,byRef outTimeKbn3,byRef outTimeKbn4,byRef outTimeUp1,byRef outTimeUp2,byRef outTimeUp3,byRef outTimeUp4,byRef outSinyaKbn1,byRef outSinyaKbn2,byRef outSinyaKbn3,byRef outSinyaKbn4,byRef outZanKbn,byRef outZanUp,byRef outBaseKbn,byRef outBaseUp) 
'************************************************************************
'*  関数名　　: afSetTankaTime()
'*  版数　　　: 5.3.9
'*  機能概要　: 単価時間１～４取得
'*  引数　　　: inTempcd:店舗CD,inGyotaicd:業態CD,inDate:対象日付,inHoriday:1:対象日が祭日の場合
'*  戻り値　　: 単価時間開始・終了1～4、設定区分1～4、Up幅1～4、深夜区分1～4、残業区分、残業Up幅
'*  備考　　　:
'*  更新履歴　: 2005/03/09 Ver 001 版数を001とする by nishimura
'************************************************************************
Dim xIdx				'ｶｳﾝﾀ
Dim xIdx2				'ｶｳﾝﾀ


    afSetTankaTime = False   '戻値初期化
	
	'変数の初期化
	outTime1_s = ""
	outTime2_s = ""
	outTime3_s = ""
	outTime4_s = ""
	outTimeKbn1 = 1
	outTimeKbn2 = 1
	outTimeKbn3 = 1
	outTimeKbn4 = 1
	outTimeUp1 = 0
	outTimeUp2 = 0
	outTimeUp3 = 0
	outTimeUp4 = 0
	outSinyaKbn1 = 0
	outSinyaKbn2 = 0
	outSinyaKbn3 = 0
	outSinyaKbn4 = 0
	outZanKbn = 1
	outZanUp = 0	
	outBaseKbn = 0
	outBaseUp = 0	
	
	'祝祭日チェック
	if inHoriday = "" then
		inHoriday = cfChkHoriDay(inDate)
	end if	
	
	'0:店舗検索、1:業態検索、2:企業検索
	for xIdx2 = 0 to 2
		
		for xIdx = 0 to agintTankaTimeCnt - 1 
			
			'------------------------------------
			'店舗・業態・企業一致データ検索
			'------------------------------------
			if (xIdx2 = 0 and cstr(inTempcd) = cstr(agTankaTime(COL_TENP,xIdx))) or (xIdx2 = 1 and cstr(inGyotaicd) = cstr(agTankaTime(COL_GYOTAI,xIdx)) and cstr(agTankaTime(COL_TENP,xIdx)) = "0") or (xIdx2 = 2 and cstr(agTankaTime(COL_GYOTAI,xIdx)) = "0" and cstr(agTankaTime(COL_TENP,xIdx)) = "0") then
				
				'ＳＰ３～１
				if agTankaTime(COL_TEKIYOKBN,xIdx) >= "3" and _
					((agTankaTime(COL_DATE_S,xIdx) <= agTankaTime(COL_DATE_E,xIdx) and _
						agTankaTime(COL_DATE_S,xIdx) <= mid(inDate,6,5) and mid(inDate,6,5) <= agTankaTime(COL_DATE_E,xIdx)) _
					or (agTankaTime(COL_DATE_S,xIdx) > agTankaTime(COL_DATE_E,xIdx) and _
						( agTankaTime(COL_DATE_S,xIdx) <= mid(inDate,6,5) or mid(inDate,6,5) <= agTankaTime(COL_DATE_E,xIdx)))) then
					
					outTime1_s = agTankaTime(COL_TIME1,xIdx)
					outTime2_s = agTankaTime(COL_TIME2,xIdx)
					outTime3_s = agTankaTime(COL_TIME3,xIdx)
					outTime4_s = agTankaTime(COL_TIME4,xIdx)
					outTimeKbn1 = agTankaTime(COL_TIME_KBN1,xIdx)
					outTimeKbn2 = agTankaTime(COL_TIME_KBN2,xIdx)
					outTimeKbn3 = agTankaTime(COL_TIME_KBN3,xIdx)
					outTimeKbn4 = agTankaTime(COL_TIME_KBN4,xIdx)
					outTimeUp1 = agTankaTime(COL_TIME_UP1,xIdx)
					outTimeUp2 = agTankaTime(COL_TIME_UP2,xIdx)
					outTimeUp3 = agTankaTime(COL_TIME_UP3,xIdx)
					outTimeUp4 = agTankaTime(COL_TIME_UP4,xIdx)
					outSinyaKbn1 = agTankaTime(COL_SINYA_KBN1,xIdx)
					outSinyaKbn2 = agTankaTime(COL_SINYA_KBN2,xIdx)
					outSinyaKbn3 = agTankaTime(COL_SINYA_KBN3,xIdx)
					outSinyaKbn4 = agTankaTime(COL_SINYA_KBN4,xIdx)
					outZanKbn = agTankaTime(COL_ZAN_KBN,xIdx)
					outZanUp = agTankaTime(COL_ZAN_UP,xIdx)						
					outBaseKbn = agTankaTime(COL_BASE_KBN,xIdx)
					outBaseUp = agTankaTime(COL_BASE_UP,xIdx)						
					afSetTankaTime = true   '戻値初期化
					exit function

				'日・祭日
				elseif agTankaTime(COL_TEKIYOKBN,xIdx) = "2" and (weekday(inDate) = vbSunday or inHoriday = "1") then
					
					outTime1_s = agTankaTime(COL_TIME1,xIdx)
					outTime2_s = agTankaTime(COL_TIME2,xIdx)
					outTime3_s = agTankaTime(COL_TIME3,xIdx)
					outTime4_s = agTankaTime(COL_TIME4,xIdx)
					outTimeKbn1 = agTankaTime(COL_TIME_KBN1,xIdx)
					outTimeKbn2 = agTankaTime(COL_TIME_KBN2,xIdx)
					outTimeKbn3 = agTankaTime(COL_TIME_KBN3,xIdx)
					outTimeKbn4 = agTankaTime(COL_TIME_KBN4,xIdx)
					outTimeUp1 = agTankaTime(COL_TIME_UP1,xIdx)
					outTimeUp2 = agTankaTime(COL_TIME_UP2,xIdx)
					outTimeUp3 = agTankaTime(COL_TIME_UP3,xIdx)
					outTimeUp4 = agTankaTime(COL_TIME_UP4,xIdx)
					outSinyaKbn1 = agTankaTime(COL_SINYA_KBN1,xIdx)
					outSinyaKbn2 = agTankaTime(COL_SINYA_KBN2,xIdx)
					outSinyaKbn3 = agTankaTime(COL_SINYA_KBN3,xIdx)
					outSinyaKbn4 = agTankaTime(COL_SINYA_KBN4,xIdx)
					outZanKbn = agTankaTime(COL_ZAN_KBN,xIdx)
					outZanUp = agTankaTime(COL_ZAN_UP,xIdx)						
					outBaseKbn = agTankaTime(COL_BASE_KBN,xIdx)
					outBaseUp = agTankaTime(COL_BASE_UP,xIdx)						
					afSetTankaTime = true   '戻値初期化
					exit function

				'土曜日
				elseif agTankaTime(COL_TEKIYOKBN,xIdx) = "1" and weekday(inDate) = vbSaturday then
					
					outTime1_s = agTankaTime(COL_TIME1,xIdx)
					outTime2_s = agTankaTime(COL_TIME2,xIdx)
					outTime3_s = agTankaTime(COL_TIME3,xIdx)
					outTime4_s = agTankaTime(COL_TIME4,xIdx)
					outTimeKbn1 = agTankaTime(COL_TIME_KBN1,xIdx)
					outTimeKbn2 = agTankaTime(COL_TIME_KBN2,xIdx)
					outTimeKbn3 = agTankaTime(COL_TIME_KBN3,xIdx)
					outTimeKbn4 = agTankaTime(COL_TIME_KBN4,xIdx)
					outTimeUp1 = agTankaTime(COL_TIME_UP1,xIdx)
					outTimeUp2 = agTankaTime(COL_TIME_UP2,xIdx)
					outTimeUp3 = agTankaTime(COL_TIME_UP3,xIdx)
					outTimeUp4 = agTankaTime(COL_TIME_UP4,xIdx)
					outSinyaKbn1 = agTankaTime(COL_SINYA_KBN1,xIdx)
					outSinyaKbn2 = agTankaTime(COL_SINYA_KBN2,xIdx)
					outSinyaKbn3 = agTankaTime(COL_SINYA_KBN3,xIdx)
					outSinyaKbn4 = agTankaTime(COL_SINYA_KBN4,xIdx)
					outZanKbn = agTankaTime(COL_ZAN_KBN,xIdx)
					outZanUp = agTankaTime(COL_ZAN_UP,xIdx)						
					outBaseKbn = agTankaTime(COL_BASE_KBN,xIdx)
					outBaseUp = agTankaTime(COL_BASE_UP,xIdx)						
					afSetTankaTime = true   '戻値初期化
					exit function

				'平日
				elseif agTankaTime(COL_TEKIYOKBN,xIdx) = "0" then
					
					outTime1_s = agTankaTime(COL_TIME1,xIdx)
					outTime2_s = agTankaTime(COL_TIME2,xIdx)
					outTime3_s = agTankaTime(COL_TIME3,xIdx)
					outTime4_s = agTankaTime(COL_TIME4,xIdx)
					outTimeKbn1 = agTankaTime(COL_TIME_KBN1,xIdx)
					outTimeKbn2 = agTankaTime(COL_TIME_KBN2,xIdx)
					outTimeKbn3 = agTankaTime(COL_TIME_KBN3,xIdx)
					outTimeKbn4 = agTankaTime(COL_TIME_KBN4,xIdx)
					outTimeUp1 = agTankaTime(COL_TIME_UP1,xIdx)
					outTimeUp2 = agTankaTime(COL_TIME_UP2,xIdx)
					outTimeUp3 = agTankaTime(COL_TIME_UP3,xIdx)
					outTimeUp4 = agTankaTime(COL_TIME_UP4,xIdx)
					outSinyaKbn1 = agTankaTime(COL_SINYA_KBN1,xIdx)
					outSinyaKbn2 = agTankaTime(COL_SINYA_KBN2,xIdx)
					outSinyaKbn3 = agTankaTime(COL_SINYA_KBN3,xIdx)
					outSinyaKbn4 = agTankaTime(COL_SINYA_KBN4,xIdx)
					outZanKbn = agTankaTime(COL_ZAN_KBN,xIdx)
					outZanUp = agTankaTime(COL_ZAN_UP,xIdx)						
					outBaseKbn = agTankaTime(COL_BASE_KBN,xIdx)
					outBaseUp = agTankaTime(COL_BASE_UP,xIdx)						
					afSetTankaTime = true   '戻値初期化
					exit function

				end if
			
			end if
		
		next
	next 
	
end function

function afGetTankaTime(inNewTempcd,inOldTempcd) 
'************************************************************************
'*  関数名　　: afGetTankaTime()
'*  版数　　　: 5.3.9
'*  機能概要　: M_単価時間設定から単価時間１～４を取得
'*  引数　　　: inNewTempcd:新店舗CD、inOldTempcd:旧店舗CD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/03/09 Ver 001 版数を001とする by nishimura
'************************************************************************
Dim xIdx				'ｶｳﾝﾀ
Dim xWhereFlg

	If Request("shiftHanei") = "" Then
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	End If

    afGetTankaTime = False   '戻値初期化
	xWhereFlg = 0
	
	'M_単価時間設定からデータ抽出
	
	xStr = "SELECT [業態CD], [店舗CD], [適用区分]"
	xStr = xStr & ", [単価1開始時間], [単価2開始時間], [単価3開始時間], [単価4開始時間]"
	xStr = xStr & ", [特殊日付FROM], [特殊日付TO] "
	xStr = xStr & ", [単価1UP設定区分], [単価2UP設定区分], [単価3UP設定区分], [単価4UP設定区分]"
	xStr = xStr & ", [単価1UP設定], [単価2UP設定], [単価3UP設定], [単価4UP設定]"
	xStr = xStr & ", [深夜区分1], [深夜区分2], [深夜区分3], [深夜区分4]"
	xStr = xStr & ", [残業UP設定区分], [残業UP設定] "
	xStr = xStr & ", [基本単価UP設定区分], [基本単価UP設定] "
	xStr = xStr & "FROM [M_単価時間設定]"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
	
	'店舗CD指定
	if inNewTempcd <> "" and inNewTempcd <> "0" or inOldTempcd <> "" and inOldTempcd <> "0" then 
		xStr = xStr & " AND 店舗CD IN (0" 
		if inNewTempcd <> "" and inNewTempcd <> "0" then
			xStr = xStr & ","
			xStr = xStr & inNewTempcd
		end if
		if inOldTempcd <> "" and inOldTempcd <> "0" then
			xStr = xStr & ","
			xStr = xStr & inOldTempcd
		end if
		xStr = xStr & ")"
	end if
	
	xStr = xStr & " ORDER BY 業態CD DESC,店舗CD DESC,適用区分 DESC"

	select case cfMkArraySearchData(xStr,agintTankaTimeCnt,agTankaTime,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetTankaTime(list.asp):" & err.Description & "【SQL】:" & xStr, "Error", "gbf050")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データなし
		
		if agstrTanTime(0) = "" or IsNull(agstrTanTime(0)) then
			'エラー
			call asDisplayMsg(5)
			exit function
		end if
		
		'M_勤怠基本の単価開始時間１～４をセット
		agintTankaTimeCnt = 1
		Redim agTankaTime(COL_BASE_UP,0)
		
		agTankaTime(COL_GYOTAI,0) = 0
		agTankaTime(COL_TENP,0) = 0
		agTankaTime(COL_TEKIYOKBN,0) = 0
		agTankaTime(COL_TIME1,0) = agstrTanTime(0)
		agTankaTime(COL_TIME2,0) = agstrTanTime(1)
		agTankaTime(COL_TIME3,0) = agstrTanTime(2)
		agTankaTime(COL_TIME4,0) = agstrTanTime(3)
		agTankaTime(COL_TIME_KBN1,0) = 0
		agTankaTime(COL_TIME_KBN2,0) = 0
		agTankaTime(COL_TIME_KBN3,0) = 0
		agTankaTime(COL_TIME_KBN4,0) = 0
		agTankaTime(COL_TIME_UP1,0) = 0
		agTankaTime(COL_TIME_UP2,0) = 0
		agTankaTime(COL_TIME_UP3,0) = 0
		agTankaTime(COL_TIME_UP4,0) = 0
		agTankaTime(COL_SINYA_KBN1,0) = agSinyaKbn(0)
		agTankaTime(COL_SINYA_KBN2,0) = agSinyaKbn(1)
		agTankaTime(COL_SINYA_KBN3,0) = agSinyaKbn(2)
		agTankaTime(COL_SINYA_KBN4,0) = agSinyaKbn(3)
		agTankaTime(COL_ZAN_KBN,0) = 0
		agTankaTime(COL_ZAN_UP,0) = 0
		agTankaTime(COL_BASE_KBN,0) = 0
		agTankaTime(COL_BASE_UP,0) = 0
		
	end select

	afGetTankaTime = true	'戻値設定  
	
end function

'' add-sta 2005/09/13 by H.Abe Rev5.9.22
Function afGetKintaiCtrlData()
'************************************************************************
'*  関数名　　: Function afGetKintaiCtrlData()
'*  版数　　　: 001
'*  機能概要　: M_勤怠ｺﾝﾄﾛｰﾙから勤怠制御情報を取得
'*  引数　　　: 無し
'*  戻り値　　: True: 成功, False: 異常
'*  備考　　　:
'*  更新履歴　: 2005/09/13 Rev5.9.22 版数を001とする by 安倍
'************************************************************************
	Dim xSql
	Dim xCnt

	afGetKintaiCtrlData = False

	If Request("shiftHanei") = "" Then
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	End If

	' M_勤怠コントロールからデータを取得
	xSql = "SELECT 店舗CD, PA識別ﾌﾗｸﾞ, 区分, 日数, 日付 FROM M_勤怠ｺﾝﾄﾛｰﾙ"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
'' del-sta 2005/09/26 by H.Abe
''	if aglngTenpoCd <> "NOSELECT" then
''		xSql = xSql & " AND 店舗CD = " & aglngTenpoCd
''	End If
'' del-end 2005/09/26 by H.Abe
	xSql = xSql & " ORDER BY 店舗CD, PA識別ﾌﾗｸﾞ "

	Select Case cfMkArraySearchData(xSql, xCnt, agKintaiCtrlTbl, false)
		Case SQL_NG
			call csOutputLogTxt(err.number, "afGetKintaiCtrlData(list.asp):" & err.Description & "【SQL】:" & xStr, "Error", "gbf050")
			' DBエラー
			Call asDisplayMsg(99)
			Exit Function
		Case SQL_DATA_NONE
			' 該当なしなので締制御はされていないとして"勤怠締日"扱い
			Redim agKintaiCtrlTbl(5,0)
			agKintaiCtrlTbl(0,0) = ""	' 店舗CD
			agKintaiCtrlTbl(1,0) = ""	' PA識別ﾌﾗｸﾞ
			agKintaiCtrlTbl(2,0) = ""	' 区分
			agKintaiCtrlTbl(3,0) = ""	' 日数
			agKintaiCtrlTbl(4,0) = ""	' 日付
	End Select

	afGetKintaiCtrlData = True
End Function

Function afCheckKintaiCtrl(apTenpoCd, apSyainKbn, apDate)
'************************************************************************
'*  関数名　　: Function afCheckKintaiCtrl()
'*  版数　　　: 001
'*  機能概要　: 勤怠締制御情報を検索して勤怠締制御されていないか調べる
'*  引数　　　: apTenpoCd   : 対象店舗CD
'*            : apSyainKbn  : 対象社員区分
'*            : apDate      : 締対象日
'*  戻り値　　: True: 成功, False: 異常
'*  備考　　　: 締日判定処理を行ったあとでこの関数が呼ばれなければ
'*            : 勤怠締日が指定されている場合に動作が保証されません
'*  更新履歴　: 2005/09/14 Rev5.9.22 版数を001とする by 安倍
'************************************************************************
	Dim Idx
	Dim xCtrlShimebi

	afCheckKintaiCtrl = False

	' 社員区分は社員またはPAで分ける
	If CStr(apSyainKbn) <> "0" Then
		apSyainKbn = "1"
	End If

	For Idx = 0 To UBound(agKintaiCtrlTbl, 2)
		' 本部の情報であるか、引数店舗CDと一致するならば
		If CStr(agKintaiCtrlTbl(0,Idx)) = "0" Or CStr(agKintaiCtrlTbl(0,Idx)) = CStr(apTenpoCd) Then
			' PA識別ﾌﾗｸﾞが一致するならば
			If CStr(agKintaiCtrlTbl(1,Idx)) = CStr(apSyainKbn) Then 
				' 取得した区分が"日数指定"ならば
				If CStr(agKintaiCtrlTbl(2,Idx)) = "1" Then
					' 現在日付から取得日数分前の日付を締日として求める
					xCtrlShimebi = Format(DateAdd("d", -1 * CInt(agKintaiCtrlTbl(3,Idx)), now), "yyyy/mm/dd")
				' 取得した区分が"日付指定"ならば
				ElseIf Cstr(agKintaiCtrlTbl(2,Idx)) = "2" Then
					' 取得した日付を締日として求める
					xCtrlShimebi = Format(agKintaiCtrlTbl(4,Idx), "yyyy/mm/dd")
				Else
					' この関数にきている時点で勤怠締日は締日対象外である
					xCtrlShimebi = "9999/99/99"
				End If
		
				' 取得した制御締日と引数日付を比較
				If apDate > xCtrlShimebi Then
					' 締制御日よりも未来の日付であるので締制御されていないとする
					afCheckKintaiCtrl = False
				Else
					' 制御締日より過去の日付であるので締制御済みとする
					afCheckKintaiCtrl = True
				End If
		
				' 発見された該当データが本部のデータならば該当店舗自体の情報が
				' あるかもしれないので次のデータへ
				If CStr(agKintaiCtrlTbl(0,Idx)) <> "0" Then
					' 本部ではないのでループを抜ける
					Exit For
				End If
			End If
		End If
	Next

End Function

Function afGetJininHaitiData()
'************************************************************************
'*  関数名　　: Function afGetJininHaitiData()
'*  機能概要　: E_人員配置Fデータを取得する
'*  引数　　　: なし
'*  戻り値　　: True: 成功, False: 異常
'*  備考　　　: なし
'*  更新履歴　: 2011/09/05 勤怠応援先人件費対応 by 橋本
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xIdx
	
	afGetJininHaitiData = False
	
	xSql = "SELECT 社員CD,勤務区分,年月日,出勤時間,退勤時間,労働時間"
	xSql = xSql & " FROM E_人員配置F" 
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	If agblnSelect =0 Then
		xSql = xSql & " AND 年月日 = '" & cfFormatDate(Request("selYear"),Request("selMonth"),Request("selDay")) & "'"
		xSql = xSql & " AND 社員CD IN ("
		For xIdx = 0 To Request("hidSyainCnt")
			If xIdx = 0 Then
				xSql = xSql & Request("hidSyainCd" & xIdx & "")
			Else
				xSql = xSql & "," & Request("hidSyainCd" & xIdx & "")
			End If
		Next
		xSql = xSql & ")"
		xSql = xSql & " ORDER BY 社員CD,CAST(出勤時間 AS DATETIME)"
	ElseIf agblnSelect = 1 Then
		xSql = xSql & " AND 社員CD = " & aglngSyainCd
		xSql = xSql & " AND 年月日 Like '%" & Request("selYear") & "/" & Request("selMonth") & "%'"
		xSql = xSql & " ORDER BY 年月日,CAST(出勤時間 AS DATETIME)"
	Else
		xSql = xSql & " AND 社員CD IN ("
		For xIdx = 0 To Request("hidSyainCnt")
			If xIdx = 0 Then
				xSql = xSql & Request("hidSyainCd" & xIdx & "")
			Else
				xSql = xSql & "," & Request("hidSyainCd" & xIdx & "")
			End If
		Next
		xSql = xSql & ")"
		xSql = xSql & " AND 年月日 Like '%" & Request("selYear") & "/" & Request("selMonth") & "%'"
		xSql = xSql & " ORDER BY 年月日,社員CD,CAST(出勤時間 AS DATETIME)"
	End If

	
	Select Case cfMkArraySearchData(xSql, xCnt, agArrJininHaitiTbl, false)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetKintaiCtrlData(list.asp):" & err.Description & "【SQL】:" & xSql, "Error", "gbf050")
			' DBエラー
			Call asDisplayMsg(99)
			Exit Function
		Case SQL_DATA_NONE
			agblnJininHaitiExistFlg = False
		Case SQL_SUCCESS
			agblnJininHaitiExistFlg = True
	End Select
	
	afGetJininHaitiData = True
	
End Function

Function afMakeDispShiftData()
'************************************************************************
'*  関数名　　: Function afMakeDispShiftData()
'*  機能概要　: 取得したE_人員配置Fデータを整形する
'*  引数　　　: なし
'*  戻り値　　: True: 成功, False: 異常
'*  備考　　　: なし
'*  更新履歴　: 2011/09/05 Rev 11.9.5 勤怠応援先人件費対応 by 橋本
'************************************************************************
	Dim xIdx
	Dim xIdy
	Dim xCnt
	Dim xCntShain
	Dim xCntTmp
	Dim xCntRest
	Dim xFlg
	Dim xArrData()
	Dim xTmp
	Dim xShainCd
	Dim xDate()
	Dim xIdxDate
	Dim xIdxHairetu
	DIm xTime
	
	afMakeDispShiftData = False
	
	xCnt = 0
	xCntShain = 0
	xIdxHairetu = 0
	xCntRest = 0
	xFlg = False
	
	'時間が1桁の場合、0埋めする
	For xIdx = 0 To Ubound(agArrJininHaitiTbl,2)
		For xIdy = 3 To 4
			xTime = Split(agArrJininHaitiTbl(xIdy,xIdx),":")
			If Cint(Len(xTime(0))) = 1 Then
				agArrJininHaitiTbl(xIdy,xIdx) = "0" & agArrJininHaitiTbl(xIdy,xIdx)
			End if
		Next
	Next

	For xIdx = 0 To Ubound(agArrJininHaitiTbl,2)
		'1レコード目を設定
		If xIdx = 0 Then
			Redim Preserve agArrDispShiftData(10,xCntShain)
			agArrDispShiftData(0,xCntShain) = agArrJininHaitiTbl(2,xIdx)	'日にち
			agArrDispShiftData(1,xCntShain) = agArrJininHaitiTbl(1,xIdx)	'勤務区分
			agArrDispShiftData(2,xCntShain) = agArrJininHaitiTbl(3,xIdx)	'出勤時間
			agArrDispShiftData(3,xCntShain) = agArrJininHaitiTbl(4,xIdx)	'退勤時間
			agArrDispShiftData(4,xCntShain) = ""							'休憩1開始時間
			agArrDispShiftData(5,xCntShain) = ""							'休憩1終了時間
			agArrDispShiftData(6,xCntShain) = ""							'休憩2開始時間
			agArrDispShiftData(7,xCntShain) = ""							'休憩2終了時間
			agArrDispShiftData(8,xCntShain) = ""							'休憩3開始時間
			agArrDispShiftData(9,xCntShain) = ""							'休憩3終了時間
			agArrDispShiftData(10,xCntShain) = agArrJininHaitiTbl(0,xIdx)	'社員CD
		Else
			If agblnSelect = 0 Then
				'社員CDが同じ場合、休憩時間を設定(2レコード目以降)
				If Clng(agArrJininHaitiTbl(0,xIdx)) = Clng(agArrDispShiftData(10,xCntShain)) Then
					Call asGetShiftRestTime(xIdx,xCntRest,xCntShain)
				Else
					Call asMakeArrayShiftData(xIdx,xCntRest,xCntShain)
				End If
			ElseIf agblnSelect = 1 Then
				'年月日が同じ場合、休憩時間を設定(2レコード目以降)
				If Cstr(agArrJininHaitiTbl(2,xIdx)) = Cstr(agArrDispShiftData(0,xCntShain)) Then
					Call asGetShiftRestTime(xIdx,xCntRest,xCntShain)
				Else
					Call asMakeArrayShiftData(xIdx,xCntRest,xCntShain)
				End If
			Else
				'社員CDと年月日が同じ場合、休憩時間を設定(2レコード目以降)
				If Clng(agArrJininHaitiTbl(0,xIdx)) = Clng(agArrDispShiftData(10,xCntShain)) And _
					Cstr(agArrJininHaitiTbl(2,xIdx)) = Cstr(agArrDispShiftData(0,xCntShain)) Then
					Call asGetShiftRestTime(xIdx,xCntRest,xCntShain)
				Else
					Call asMakeArrayShiftData(xIdx,xCntRest,xCntShain)
				End If
			End If
		End If
	Next

	afMakeDispShiftData = True
	
End Function

Sub asGetShiftRestTime(vIdx,ByRef rCntRest,ByRef rCntShain)
'************************************************************************
'*  関数名　　: Sub asGetShiftRestTime()
'*  機能概要　: シフト休憩時間設定
'*  引数　　　: vRow:画面行
'*  備考　　　: なし
'*  更新履歴　: 2011/09/05 勤怠応援先人件費対応 by 橋本
'************************************************************************

	If rCntRest < 3 Then
		If rCntRest = 0 Then
			'設定値の退勤時間<>レコードの出勤時間
			If agArrDispShiftData(3,rCntShain) <> agArrJininHaitiTbl(3,vIdx) Then
				If agArrDispShiftData(3,rCntShain) <> agArrJininHaitiTbl(3,vIdx) Then
					agArrDispShiftData(4,rCntShain) = agArrDispShiftData(3,rCntShain)	'休憩1開始時間
					agArrDispShiftData(5,rCntShain) = agArrJininHaitiTbl(3,vIdx)		'休憩1終了時間
					'休憩設定用カウントUP
					rCntRest = rCntRest + 1
				End If
			End If
		ElseIf rCntRest = 1 Then
			'休憩1終了時間<>レコードの出勤時間
			If agArrDispShiftData(5,rCntShain) <> agArrJininHaitiTbl(3,vIdx) Then
				If agArrDispShiftData(3,rCntShain) <> agArrJininHaitiTbl(3,vIdx) Then
					agArrDispShiftData(6,rCntShain) = agArrDispShiftData(3,rCntShain)	'休憩2開始時間
					agArrDispShiftData(7,rCntShain) = agArrJininHaitiTbl(3,vIdx)		'休憩2終了時間
					'休憩設定用カウントUP
					rCntRest = rCntRest + 1
				End If
			End If
		Else
			'休憩2終了時間<>レコードの出勤時間
			If agArrDispShiftData(7,rCntShain) <> agArrJininHaitiTbl(3,vIdx) Then
				If agArrDispShiftData(3,rCntShain) <> agArrJininHaitiTbl(3,vIdx) Then
					agArrDispShiftData(8,rCntShain) = agArrDispShiftData(3,rCntShain)	'休憩3開始時間
					agArrDispShiftData(9,rCntShain) = agArrJininHaitiTbl(3,vIdx)		'休憩3終了時間
					'休憩設定用カウントUP
					rCntRest = rCntRest + 1
				End If
			End If
		End If
		agArrDispShiftData(3,rCntShain) = agArrJininHaitiTbl(4,vIdx)					'退勤時間
	Else
		Redim Preserve agArrDispShiftData(10,rCntShain-1)
		rCntShain = rCntShain -1
	End If
End Sub

Sub asMakeArrayShiftData(vIdx,ByRef rCntRest,ByRef rCntShain)
'************************************************************************
'*  関数名　　: Sub asMakeArrayShiftData()
'*  機能概要　: シフト休憩時間設定
'*  引数　　　: vRow:画面行
'*  備考　　　: なし
'*  更新履歴　: 2011/09/05 勤怠応援先人件費対応 by 橋本
'************************************************************************

	rCntShain = rCntShain + 1
	Redim Preserve agArrDispShiftData(10,rCntShain)
	agArrDispShiftData(0,rCntShain) = agArrJininHaitiTbl(2,vIdx)	'日にち
	agArrDispShiftData(1,rCntShain) = agArrJininHaitiTbl(1,vIdx)	'勤務区分
	agArrDispShiftData(2,rCntShain) = agArrJininHaitiTbl(3,vIdx)	'出勤時間
	agArrDispShiftData(3,rCntShain) = agArrJininHaitiTbl(4,vIdx)	'退勤時間
	agArrDispShiftData(4,rCntShain) = ""							'休憩1開始時間
	agArrDispShiftData(5,rCntShain) = ""							'休憩1終了時間
	agArrDispShiftData(6,rCntShain) = ""							'休憩2開始時間
	agArrDispShiftData(7,rCntShain) = ""							'休憩2終了時間
	agArrDispShiftData(8,rCntShain) = ""							'休憩3開始時間
	agArrDispShiftData(9,rCntShain) = ""							'休憩3終了時間
	agArrDispShiftData(10,rCntShain) = agArrJininHaitiTbl(0,vIdx)	'社員CD
	rCntRest = 0
End Sub

Sub asGetShiftData(xRow)
'************************************************************************
'*  関数名　　: Sub asMakeDispShiftData()
'*  機能概要　: シフトデータ設定
'*  引数　　　: vRow:画面行
'*  備考　　　: なし
'*  更新履歴　: 2011/09/05 勤怠応援先人件費対応 by 橋本
'************************************************************************
	Dim xIdx
	Dim xIdy

	'シフトデータ反映フラグリセット
	agblnShiftData = False
	
	'日別の場合
	If agblnSelect = 0 Then
		For xIdx = 0 To Ubound(agArrDispShiftData,2)
			'社員CDが一致する
			If Clng(agstrInf(0,xRow)) = Clng(agArrDispShiftData(10,xIdx)) Then
				'シフト反映ボタン押下時、勤務区分が2(公休)の場合のみデータを反映する
				If (Request("shiftHanei") = 0 And Cint(agstrInf(3,xRow)) = 2) Or Request("shiftHanei") = 1 Then
					'シフトデータ配列インデックス
					agShiftIdx = xIdx
					'シフトデータ反映フラグ(行ごと)
					agblnShiftData = True
					Exit Sub
				End If
			End If
		Next
	'社員別の場合
	ElseIf agblnSelect = 1 Then
		For xIdx = 0 To Ubound(agArrDispShiftData,2)
			'年月日が一致する
			If Cint(agstrInf(0,xRow)) = Cint(Right(agArrDispShiftData(0,xIdx),2)) Then
				'シフト反映ボタン押下時、勤務区分が2(公休)の場合のみデータを反映する
				If (Request("shiftHanei") = 0 And Cint(agstrInf(2,xRow)) = 2) Or Request("shiftHanei") = 1 Then
					'シフトデータ配列インデックス
					agShiftIdx = xIdx
					'シフトデータ反映フラグ(行ごと)
					agblnShiftData = True
					Exit Sub
				End If
			End If
		Next
	'エラー・日跨ぎの場合
	Else
		For xIdx = 0 To Ubound(agArrDispShiftData,2)
			'社員CD、年月日が一致する場合
			If CStr(Request("hidWorkDate" & xRow & "")) = CStr(agArrDispShiftData(0,xIdx)) And Clng(agstrInf(1,xRow)) = Clng(agArrDispShiftData(10,xIdx)) Then
				'シフト反映ボタン押下時、勤務区分が2(公休)の場合のみデータを反映する
				If Request("shiftHanei") = 0 And Cint(agstrInf(4,xRow)) = 2 Or Request("shiftHanei") = 1 Then
					'シフトデータ配列インデックス
					agShiftIdx = xIdx
					'シフトデータ反映フラグ(行ごと)
					agblnShiftData = True
					Exit Sub
				End If
			End If
		Next
	End If
End Sub

Sub asSetDispData(vBlnSelect)
'************************************************************************
'*  関数名　　: Sub asSetDispData()
'*  機能概要　: リクエストされた値を配列にセット
'*  引数　　　: vBlnSelect：検索条件(0:日別,1:社員別,その他:エラーデータ検索)
'*  備考　　　: なし
'*  更新履歴　: 2011/09/05 勤怠応援先人件費対応 by 橋本
'************************************************************************
	Dim xIdx
	Dim xTxtTaiKin

	Select Case agblnSelect
	Case 0
		For xIdx = 0 To agintCnt-1
			agstrInf(3,xIdx) = Trim(Request("txtKinmKbn" & xIdx & ""))
			agstrInf(4,xIdx) = Trim(Request("txtSyukkin" & xIdx & ""))
			agstrInf(5,xIdx) = Trim(Request("txtTaikin" & xIdx & ""))
			agstrInf(6,xIdx) = Trim(Request("txtRest1S_" & xIdx & ""))
			agstrInf(7,xIdx) = Trim(Request("txtRest1E_" & xIdx & ""))
			agstrInf(8,xIdx) = Trim(Request("txtRest2S_" & xIdx & ""))
			agstrInf(9,xIdx) = Trim(Request("txtRest2E_" & xIdx & ""))
			agstrInf(10,xIdx) = Trim(Request("txtRest3S_" & xIdx & ""))
			agstrInf(11,xIdx) = Trim(Request("txtRest3E_" & xIdx & ""))
			agstrInf(12,xIdx) = Trim(Request("hidTan1_" &  xIdx & ""))
			agstrInf(13,xIdx) = Trim(Request("hidTan2_" &  xIdx & ""))
			agstrInf(14,xIdx) = Trim(Request("hidTan3_" &  xIdx & ""))
			agstrInf(15,xIdx) = Trim(Request("hidTan4_" &  xIdx & ""))
			agstrInf(16,xIdx) = Trim(Request("hidWork" &  xIdx & ""))
			agstrInf(17,xIdx) = Trim(Request("hidRest1_" & xIdx & ""))
			agstrInf(18,xIdx) = Trim(Request("hidRest2_" & xIdx & ""))
			agstrInf(19,xIdx) = Trim(Request("hidRest3_" & xIdx & ""))
			agstrInf(24,xIdx) = Trim(Request("txtCnt1_" & xIdx & ""))
			agstrInf(25,xIdx) = Trim(Request("txtCnt2_" & xIdx & ""))
			agstrInf(26,xIdx) = Trim(Request("txtCnt3_" & xIdx & ""))
		Next
	Case 1
		For xIdx = 0 To agintCnt-1
			agstrInf(2,xIdx) = Trim(Request("txtKinmKbn" & xIdx & ""))
			agstrInf(3,xIdx) = Trim(Request("txtSyukkin" & xIdx & ""))
			agstrInf(4,xIdx) = Trim(Request("txtTaikin" & xIdx & ""))
			agstrInf(5,xIdx) = Trim(Request("txtRest1S_" & xIdx & ""))
			agstrInf(6,xIdx) = Trim(Request("txtRest1E_" & xIdx & ""))
			agstrInf(7,xIdx) = Trim(Request("txtRest2S_" & xIdx & ""))
			agstrInf(8,xIdx) = Trim(Request("txtRest2E_" & xIdx & ""))
			agstrInf(9,xIdx) = Trim(Request("txtRest3S_" & xIdx & ""))
			agstrInf(10,xIdx) = Trim(Request("txtRest3E_" & xIdx & ""))
			agstrInf(11,xIdx) = Trim(Request("hidTan1_" &  xIdx & ""))
			agstrInf(12,xIdx) = Trim(Request("hidTan2_" &  xIdx & ""))
			agstrInf(13,xIdx) = Trim(Request("hidTan3_" &  xIdx & ""))
			agstrInf(14,xIdx) = Trim(Request("hidTan4_" &  xIdx & ""))
			agstrInf(15,xIdx) = Trim(Request("hidWork" &  xIdx & ""))
			agstrInf(16,xIdx) = Trim(Request("hidRest1_" & xIdx & ""))
			agstrInf(17,xIdx) = Trim(Request("hidRest2_" & xIdx & ""))
			agstrInf(18,xIdx) = Trim(Request("hidRest3_" & xIdx & ""))
			agstrInf(24,xIdx) = Trim(Request("txtCnt1_" & xIdx & ""))
			agstrInf(25,xIdx) = Trim(Request("txtCnt2_" & xIdx & ""))
			agstrInf(26,xIdx) = Trim(Request("txtCnt3_" & xIdx & ""))
		Next
	Case Else
		For xIdx = 0 To agintCnt-1
			agstrInf(4,xIdx) = Trim(Request("txtKinmKbn" & xIdx & ""))
			agstrInf(5,xIdx) = Trim(Request("txtSyukkin" & xIdx & ""))
			agstrInf(6,xIdx) = Trim(Request("txtTaikin" & xIdx & ""))
			agstrInf(7,xIdx) = Trim(Request("txtRest1S_" & xIdx & ""))
			agstrInf(8,xIdx) = Trim(Request("txtRest1E_" & xIdx & ""))
			agstrInf(9,xIdx) = Trim(Request("txtRest2S_" & xIdx & ""))
			agstrInf(10,xIdx) = Trim(Request("txtRest2E_" & xIdx & ""))
			agstrInf(11,xIdx) = Trim(Request("txtRest3S_" & xIdx & ""))
			agstrInf(12,xIdx) = Trim(Request("txtRest3E_" & xIdx & ""))
			agstrInf(13,xIdx) = Trim(Request("hidTan1_" &  xIdx & ""))
			agstrInf(14,xIdx) = Trim(Request("hidTan2_" &  xIdx & ""))
			agstrInf(15,xIdx) = Trim(Request("hidTan3_" &  xIdx & ""))
			agstrInf(16,xIdx) = Trim(Request("hidTan4_" &  xIdx & ""))
			agstrInf(17,xIdx) = Trim(Request("hidWork" &  xIdx & ""))
			agstrInf(18,xIdx) = Trim(Request("hidRest1_" & xIdx & ""))
			agstrInf(19,xIdx) = Trim(Request("hidRest2_" & xIdx & ""))
			agstrInf(20,xIdx) = Trim(Request("hidRest3_" & xIdx & ""))
			agstrInf(24,xIdx) = Trim(Request("txtCnt1_" & xIdx & ""))
			agstrInf(25,xIdx) = Trim(Request("txtCnt2_" & xIdx & ""))
			agstrInf(26,xIdx) = Trim(Request("txtCnt3_" & xIdx & ""))
		Next
	End Select
End Sub

Function afIsDiableShiftHaneiBtn()
'************************************************************************
'*  関数名　　: Sub afIsDiableShiftHaneiBtn()
'*  機能概要　: シフト反映/上書きボタン表示制御判定
'*  引数　　　: なし
'*  戻り値　　: True: 非活性, False: 活性
'*  備考　　　: なし
'*  更新履歴　: 2011/09/05 勤怠応援先人件費対応 by 橋本
'************************************************************************
	Dim xIdx
	Dim xCntCtrl
	Dim xCntShime

	xCntCtrl = 0
	xCntShime = 0
	
	For xIdx = 0 To Ubound(agstrInf,2)
		If agstrInf(27,xIdx) = "1" Then
			xCntShime = xCntShime + 1
		Else		
			' 勤怠締制御されていないか調べる ※ 店舗CD, 社員区分, 年月日
			Select Case agblnSelect
			'日別
			Case 0
				If Cstr(Session("WK_ComType"))= con_tenpo Then
					Select Case agintSyuseiKbn  
					Case "1" 
						If Cint(agstrInf(23,xIdx)) = 0 Then
							xCntCtrl = xCntCtrl + 1
						End If
					Case "2"
						xCntCtrl = xCntCtrl + 1
					End Select
				End If
				
				If afCheckKintaiCtrl(agstrInf(20,xIdx), agstrInf(23,xIdx), agstrDate) Then
					' 締制御されている
					xCntCtrl = xCntCtrl + 1
				End If
			'社員別
			Case 1
				If Cstr(Session("WK_ComType"))= con_tenpo Then
					Select Case agintSyuseiKbn  
					Case "1" 
						If Cint(agstrInf(23,xIdx)) = 0 Then
							xCntCtrl = xCntCtrl + 1
						End If
					Case "2"
						xCntCtrl = xCntCtrl + 1
					End Select
				End If
				
				If afCheckKintaiCtrl(agstrInf(19,xIdx), agstrInf(23,xIdx), agstrInf(21,xIdx)) Then
					' 締制御されている
					xCntCtrl = xCntCtrl + 1
				End If
			'エラー・日跨ぎ
			Case Else
				'店舗起動時、修正区分が(1:店舗修正不可）の時、社員は出力しない
				If Cstr(Session("WK_ComType"))= con_tenpo Then
					Select case agintSyuseiKbn
					Case "1" 
						If Cint(agstrInf(24,xIdx)) = 0 Then
							xCntCtrl = xCntCtrl + 1
						End If
					Case "2"
						xCntCtrl = xCntCtrl + 1
					End Select
				End If
				
				If afCheckKintaiCtrl(agstrInf(21,xIdx), agstrInf(24,xIdx), agstrInf(0,xIdx)) Then
					' 締制御されている
					xCntCtrl = xCntCtrl + 1
				End If
			End Select
		End If
	Next
	
	If xCntCtrl = Ubound(agstrInf,2)+1 Or xCntShime = Ubound(agstrInf,2)+1 Then
		afIsDiableShiftHaneiBtn = True
	Else
		afIsDiableShiftHaneiBtn = False
	End If
End Function
%>
