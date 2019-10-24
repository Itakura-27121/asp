<%@ Language=VBScript %>
<% option explicit%>
<%
Response.Buffer = true 
Dim rptServer
Dim fName
Dim bRunSuccess
Dim iWhichRpt
dim bHeaderAdded
Dim agstrDateH_F
Dim agstrDateH_T

%>

<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->	
<!--#INCLUDE FILE="../../../food/common/fccommon.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../../food/common/multidevice.asp"-->

<!--#INCLUDE FILE="error.asp"-->
<!--#INCLUDE FILE="crw_js.asp"-->
<!--#INCLUDE FILE="error_js.asp"-->
<%
'************************************************************************
'*  ファイル名　  : crw.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 予算実績表(月別)の検索結果・帳票・グラフ表示
'*  備考　　　　　:
'*  更新履歴　    : Rev 11.8.5 版数を001とする  by T.Yamamura
'*                : Rev 14.10.21 includeファイルの変更  by 末永
'*                : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************
%>
<%
Dim aglngKigyoCd				'所属企業コード

Dim apintTenpoKbn				'店舗区分(0:店舗 1:本部 2:配送部門)
Dim apstrPrcID					'起動元ﾌﾟﾛｸﾞﾗﾑ名(tar200:通常 tar201:FCｼﾞｰ tar202:FCｻﾞｰ tar203:SVR)				
Dim apintScreenId				'呼出元判別用CD(0:tar200 1:tar201 2:tar202 2:tar203)
Dim apstrUserID					'ﾕｰｻﾞｰID
Dim agintSort

Dim agintEditFlg				'検索結果表示方法

Dim apstrSelKigyoCd				'選択企業コード
Dim apstrselTenpoCd				'選択店舗リスト
Dim apstrDispKigyoNm			'明細表示用企業名称

Const agHYOJI_KENSAKU = "1"		'検索結果表示：通常
Const agHYOJI_PREVIEW = "2"		'検索結果表示：プレビュー
Const agHYOJI_GRAPH   = "3"		'検索結果表示：グラフ

Dim agstrKessanD				'決算日
Dim agstrKessanM				'決算月
Dim agintNendoFlg
Dim agstrNendo
Dim agintGetudoFlg
Dim agstrGetudo
Dim agstrDateN_F				'対象期間年度FROM
Dim agstrDateN_T				'対象期間年度TO
Dim agstrMonthFrom
Dim agstrMonthTo

Dim aglngTotalData				'検索データ総数
Dim agstrTblData()				'検索結果データ
Dim agstrSessionID				'SESSIONID
Dim agstrSystemDate				'ｼｽﾃﾑ日付	
Dim agstrServerName             'サーバー名

'work編集用
Dim apstrSelTenpoCd_Meisai		'明細選択店舗ｺｰﾄﾞ
Dim apstrSelKigyoCd_Meisai		'明細選択企業ｺｰﾄﾞ
Dim apintUriage					'1:純売上(税込) 2:純売上(税抜) 3:総売上(税込) 4:総売上(税込)

Dim apintDateJyoken				'1:年度指定 2:月度指定
Dim apintMeisai					'0：明細のみ 1：総合計のみ 2：明細+総合計
Dim apintBHolidayFlg            '休前日
Dim apstrSelTenpo			    '指定店舗
Dim apstrSelTenpo_Array		    '指定店舗

'出力対象期間
Dim apstrDateF					'対象日FROM
Dim apstrDateT					'対象日TO
Dim apstrDateF_Zen				'対象日FROM(前年)
Dim apstrDateT_Zen				'対象日TO(前年)

'ポータルの設定値
Dim aplngHolidaysYoubiKubun                    '  祝日売上分析曜日区分
Dim aplngBHolidaysYoubiKubun                   '祝前日売上分析曜日区分
Dim aplngHolidaysAndBHolidaysHandleKubun       '祝日かつ祝前日取扱区分
Dim aplngHolidaysAndBHolidaysYoubiKubun        '祝日かつ祝前日売上分析曜日区分
Dim apstrHolidaysYoubiKubunLabel               '  祝日売上分析曜日区分ラベル
Dim apstrBHolidaysYoubiKubunLabel              '祝前日売上分析曜日区分ラベル
Dim apstrHolidaysAndBHolidaysHandleKubunLabel  '祝日かつ祝前日取扱区分ラベル

'出力対象期間の祝日、祝前日、休前日
Dim apstrHolidaysLabel               '祝日
Dim apstrBHolidaysLabel              '祝前日
Dim apstrKyuzenjitsuLabel            '休前日

'合計用変数

const WORK_SET_ERR = -500		'Work作成時のエラー

Dim agstrSysDate
Dim agintYear					'対象年
Dim agstrGrfTitle				'グラフタイトル

Dim aplngTenpoCd				'店舗CD
Dim apstrKigyoKbn				'企業区分

Dim apintError					'ｴﾗｰ処理ｺｰﾄﾞ

'ループ処理用変数
Dim apstrKigyoCdLoop			'ﾙｰﾌﾟ処理内企業CD
Dim apstrTenpoCdCSVLoop			'ﾙｰﾌﾟ処理内店舗CDCSV
Dim apintKigyoCdLoopCnt			'企業CDﾙｰﾌﾟの回数 - 1
Dim aparrKigyoCdLoopTbl			'企業CDﾙｰﾌﾟの配列
Dim aparrTenpoCdCSVLoopTbl		'企業CDﾙｰﾌﾟで処理対象となる店舗CDCSVの配列

Dim apblnFlgOutputSumKigyo		'企業総合計出力フラグ
Dim apblnFlgOutputSumTenpo		'店舗総合計出力フラグ
Dim apblnFlgTenpoNoSelect		'店舗選択無しフラグ
Dim apblnFlgTenpoMultiSelect	'店舗複数選択フラグ

Dim aparrKigyoLoopDataTbl		'企業CDﾙｰﾌﾟの配列
Dim aparrTenpoCSVLoopDataTbl	'企業CDﾙｰﾌﾟで処理対象となる店舗CDCSVの配列

Dim agstrDate_F					'対象期間FROM(yyyyMMdd)
Dim agstrDate_T					'対象期間TO(yyyyMMdd)

Dim agDataNon					'検索データなしカウント
Dim apintSelTenpoCnt            '明細店舗カウント
Dim apstrSelTenpoData()         '明細店舗データ
Dim apintPageMode
Dim apstrDateTime               'ｼｽﾃﾑ日付（操作監視履歴用）
Dim apstrDate

Dim aplngOutputSumErrorCode     '総合計出力エラーコード：異なる決算日、ポータルの環境設定のエラー判別

'************************************************************************
' ■定数定義
'************************************************************************

'明細取得カラム数
'-------------------------------------------------
'   SVA_曜日別予算実績表
'-------------------------------------------------
Const P_CON_COL_CREATE_DATE              = 0   '作成日時
Const P_CON_COL_SESSIONID                = 1   'SESSIONID
Const P_CON_COL_SERVER_NAME              = 2   'サーバー名
Const P_CON_COL_KIGYO_CODE               = 3   '企業CD
Const P_CON_COL_KIGYO_CODE_L             = 4   '企業CDL
Const P_CON_COL_KIGYO_NAME_L             = 5   '企業名称L
Const P_CON_COL_TENPO_CODE               = 6   '店舗CD
Const P_CON_COL_TENPO_NAME               = 7   '店舗名称
Const P_CON_COL_KIGYO_NAME_R             = 8   '企業名称R
Const P_CON_COL_HOLIDAY_FLAG             = 9   '休日ﾌﾗｸﾞ
Const P_CON_COL_YOUBI_KUBUN              = 10  '曜日区分
Const P_CON_COL_TARGET_KIKAN             = 11  '対象期間
Const P_CON_COL_YOSAN_KYAKUSU            = 12  '予算客数
Const P_CON_COL_YOSAN_KINGAKU            = 13  '予算金額
Const P_CON_COL_YOSAN_EIGYO_DAYS         = 14  '予算営業日数
Const P_CON_COL_JISSEKI_KYAKUSU          = 15  '実績客数
Const P_CON_COL_JISSEKI_KINGAKU          = 16  '実績金額
Const P_CON_COL_JISSEKI_EIGYO_DAYS       = 17  '実績営業日数
Const P_CON_COL_BYEAR_JISSEKI_KYAKUSU    = 18  '前年実績客数
Const P_CON_COL_BYEAR_JISSEKI_KINGAKU    = 19  '前年実績金額
Const P_CON_COL_BYEAR_EIGYO_DAYS         = 20  '前年営業日数
Const P_CON_COL_LABEL_HOLIDAYS_BUNSEKI_YOUBI_KUBUN    = 21  '祝日売上分析曜日区分ラベル
Const P_CON_COL_LABEL_BHOLIDAYS_BUNSEKI_YOUBI_KUBUN   = 22  '祝前日売上分析曜日区分ラベル
Const P_CON_COL_LABEL_HOLIDAY_HANDLE_KUBUN            = 23  '祝日かつ祝前日取扱区分ラベル
Const P_CON_COL_LABEL_TARGET_HOLIDAYS                 = 24  '対象期間内祝日ラベル
Const P_CON_COL_LABEL_TARGET_BHOLIDAYS                = 25  '対象期間内祝前日ラベル
Const P_CON_COL_LABEL_TARGET_KYUZENJITSU              = 26  '対象期間内休前日ラベル

Const P_CON_COL_PAGE_BREAK_KEY           = 27  '改ページキー
Const P_CON_COL_AVERAGE_JISSEKI_KYAKUSU  = 28  '実績客数平均
Const P_CON_COL_AVERAGE_JISSEKI_KINGAKU  = 29  '実績金額平均
Const P_CON_COL_SORT_KIGYO_CODE          = 30  'SORT企業CD

'--------------------------------------------------------
'   M_環境設定_売上_基本設定.[祝日かつ祝前日取扱区分]
'--------------------------------------------------------
Const P_CON_HANDLE_KUBUN_HOLIDAY  = 1     '祝日
Const P_CON_HANDLE_KUBUN_BHOLIDAY = 2     '祝前日

'----------------------------------------------
'　明細部の色
'----------------------------------------------
Const P_CON_DISP_WHITE = "cell_field_even"
Const P_CON_DISP_YELLOW = "cell_field_odd"

'---------------------------------------------
'　ResultCode値
'---------------------------------------------
Const P_CON_RESULT_CODE_SAME_TARGET_TERM_AND_PORTAL_SETTING       = 1
Const P_CON_RESULT_CODE_DEFFERENCE_TARGET_TERM                    = 11
Const P_CON_RESULT_CODE_DEFFERENCE_PORTAL_SETTING                 = 12
Const P_CON_RESULT_CODE_DEFFERENCE_TARGET_TERM_AND_PORTAL_SETTING = 13
%>
<%
    '----------------------------------------------
	'　画面出力準備
	'----------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"

    '--------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------
	If cfValidateSessionConnection() Then   'Ajax使用画面

        '----------------------------------------------
        ' 引継ぎデータの取得
        '----------------------------------------------
        Call asSetPostData

        '----------------------------------------------
        ' ＤＢ接続
        '----------------------------------------------
        If cfConnectDatabase Then
            
            If (agintEditFlg <> agHYOJI_KENSAKU And PG_KANSHI = "ON") Then
                '操作監視履歴作成処理（開始）
                Call cfSrchWriteLog_Param(apstrDateTime)
            End If
    
            'ﾒｲﾝ処理
	        call asMain
            
            '操作監視履歴作成処理（終了）
            If (PG_KANSHI="ON") Then
                Call cfSrchWriteEndLog_Param(apstrDateTime)
            End If

            'ﾃﾞｰﾀﾍﾞｰｽ接続解除
	        call cfCloseDatabase
        Else
            'DB接続エラー
            apintError = G_CON_RESULT_CODE_NG
        End If

    End If
%>
<%
Sub asSetPostData()
'************************************************************************
'*  関数名　　: Sub asSetPostData() 
'*  機能概要　: 引継ぎデータの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************

    agintEditFlg    = Request("hidEditFlg")			            '検索結果表示方法	(1:検索,2:ｸﾞﾗﾌ,3:ﾌﾟﾚﾋﾞｭｰ)
    
	aglngKigyoCd	 = Session("wk_ComCD")						'企業CD
	agstrSessionID   = Session.SessionID						'SESSIONID
    agstrServerName  = cfGetServerName()                        'サーバー名    
	apstrPrcID       = LCase(SESSION("PROCID"))					'起動元ﾌﾟﾛｸﾞﾗﾑ名(tar200:通常 tar201:FCｼﾞｰ tar202:FCｻﾞｰ tar203:SVR)
	apintScreenId    = Right(SESSION("PROCID"),1)				'呼出元判別用CD(0:tar200 1:tar201 2:tar202 2:tar203)
	apstrUserID      = Session("LogonId")						'ﾕｰｻﾞID
	agintYear		 = Request("Taisyo_Year")					'対象年
	agstrKessanD     = right("00" & Request("Taisyo_Month"),2)	'決算日
	agstrKessanM     = right("00" & Request("Taisyo_Date"),2)	'決算月
	agintNendoFlg    = Request("hidNendoFlg")					'年度ﾌﾗｸﾞ
	agintGetudoFlg   = Request("hidGetsudoFlg")					'月度ﾌﾗｸﾞ
	apintTenpoKbn    = Cint(Request("TenpoKbn"))				'店舗区分

	aplngTenpoCd     = Session("wk_BrcCD")			            '店舗CD
	apstrKigyoKbn    = Session("wk_ComType")		            '企業区分

	agintSort        = Request("HyoujiJun")						'ｿｰﾄ順(1:月順,2:金額順,3:客数順)
	apintUriage		 = Request("HyoujiJoken")	
	apintDateJyoken	 = Request("DateJoken")	
	apintMeisai		 = Request("Meisai")
	apintPageMode    = Cint(Request("PageMoveMode"))			'ﾍﾟｰｼﾞﾓｰﾄﾞ(1:前へ/次へﾎﾞﾀﾝで遷移)
	apblnFlgOutputSumKigyo = Request("FlgOutputSumKigyo")
	apblnFlgOutputSumTenpo = Request("FlgOutputSumTenpo")
    aplngOutputSumErrorCode = cfTryCLng(Request("OutputSumErrorCode"), 0)

	'休前日集計ﾌﾗｸﾞ
	if request("chkBHoliday") = "on" then
		apintBHolidayFlg = 1
	else
		apintBHolidayFlg = 0
	end if

	if Request("Taisyo_Month") = "" then						'予算実績表(店舗別)からのﾘﾝｸ時のﾃﾞﾌｫﾙﾄ表示
		agintNendoFlg = Request("hidNendoFlg")
		call csChangeNendo(agintYear,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg,xDateFrom,xDateTo)
		call csGetGetudo(xDateFrom,agstrKessanD,agintGetudoFlg,agstrMonthFrom)
		agstrMonthTo    = left(Dateadd("m",11,agstrMonthFrom & "/01"),7)
	else

	'年→月に検索条件を変更
		agstrMonthFrom  = Request("Taisyo_Year") & "/" & right("00" & Request("Taisyo_Month"),2)
		agstrMonthTo    = left(Dateadd("m",11,agstrMonthFrom & "/01"),7)
		agintYear	= Request("Taisyo_Year")		    '対象年
		agintNendoFlg = Request("hidNendoFlg")
	end if

	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)

    apstrDateTime    = cfSetDatetime()			'ｼｽﾃﾑ日付（操作監視履歴用）

	if apintPageMode = "0" then
		agstrSystemDate  = cfSetDatetime()		'ｼｽﾃﾑ日付	
	else
		agstrSystemDate  = Request("DateTime")	'ｼｽﾃﾑ日付	
	end if

	'----------------------------------------------
	'　引継ぎ項目の設定
	'----------------------------------------------
	'リスト選択企業コード
	apstrselKigyoCd	 = Request("selKigyoList")

	'リスト選択店舗コード
	If apintTenpoKbn = 1 Then
		'本部ログインの場合
		apstrselTenpoCd = Request("selMeisaiList")
		if Request("MeisaiSelTenpo") <> "" and Request("MeisaiSelKigyo") <> "" then
			apstrSelTenpoCd_Meisai = CLng(Request("MeisaiSelTenpo"))
			apstrSelKigyoCd_Meisai = CLng(Request("MeisaiSelKigyo"))
		end if
	else
		'店舗ログインの場合
		apstrselTenpoCd = Request("selMeisaiList")
		apstrSelTenpoCd_Meisai = aplngTenpoCd
		apstrSelKigyoCd_Meisai = aglngKigyoCd
	end if

End Sub


Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.8.5 版数を001とする  by T.Yamamura
'*            : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************
Dim xDateFrom
Dim xDateTo
Dim xResultCode
Dim xIdx				'ﾙｰﾌﾟｶｳﾝﾀ
Dim xTempFromDate		'一時保存用変数(対象日From)
Dim xTempEndDate		'一時保存用変数(対象日To)
	
	'カウンタ初期化
	agDataNon = 0
	if apintPageMode = "0" then
	'----------------------------------------------
	'　企業毎ループでワーク登録処理実行
	'----------------------------------------------

        '処理対象のワークテーブルを削除
        If Not afDeleteWkData() Then
            Call asErrorHTML()
		    Exit sub
		End If

		'処理対象企業CD、店舗の設定
		If Not afSetOutputKigyoTenpo() Then
            Call asErrorHTML()
		    Exit sub
		End If
    
		'▽▽▽▽ 企業毎ループここから ▽▽▽▽
		For xIdx = 0 To apintKigyoCdLoopCnt - 1
			'処理対象企業CD、店舗CDのセット
			apstrKigyoCdLoop = aparrKigyoLoopDataTbl(xIdx)
			apstrTenpoCdCSVLoop = aparrTenpoCSVLoopDataTbl(xIdx)
			'処理対象店舗がある場合のみ以降の処理を行う
			If apstrTenpoCdCSVLoop <> "" Then
				'決算日取得
				If (afGetHiduke = False) Then
					Call asErrorHTML()
					Exit Sub
				End If
				'複数企業の対象期間が異なる場合、企業計を出力しない
				If Cstr(apintScreenId) <> "3" Then
					If apblnFlgOutputSumKigyo Then
						If xTempFromDate = "" Then
							'初回、一時変数に保存
							xTempFromDate = agstrDate_F
							xTempEndDate  = agstrDate_T
						Else
							'2回目以降、期間チェック、対象期間のFROMとTOが同じかどうか
							apblnFlgOutputSumKigyo = (xTempFromDate = agstrDate_F) And (xTempEndDate = agstrDate_T)
						End If
					End If
				End If
				'■ﾃﾞｰﾀ抽出■
				if afMkWkTbl(apblnFlgOutputSumKigyo,agstrSysDate) = false then
					call asErrorHTML()

					exit sub
				end If			
			End If		
	    Next
		'△△△△ 企業毎ループここまで △△△△	

	'----------------------------------------------
	'　グラフデータ・合計データ出力処理
	'----------------------------------------------
	    If agintEditFlg = agHYOJI_GRAPH Then
		    '『グラフ』押下時、グラフ用データの出力
		    xResultCode = afJudgeGoukeiOutput()
            aplngOutputSumErrorCode = xResultCode
		    If Cint(xResultCode) > 1 Then          
			    apblnFlgOutputSumKigyo = False
			    apblnFlgOutputSumTenpo = False
			    apintError = xResultCode
			    Call asErrorHTML()
			    Exit Sub
		    End If
		    If (apintKigyoCdLoopCnt = 1) Or apblnFlgOutputSumKigyo Then
			    '出力対象企業が一つだけ、または複数でも企業計出力が可能な場合のみデータを作成
			    If (afInsertWkData_Graph() = False) Then
				    Call asErrorHTML
				    Exit Sub
			    End If
		    End If
	    Else
		    '『検索実行』『プレビュー』押下時、合計データの登録
            xResultCode = afJudgeGoukeiOutput()
            aplngOutputSumErrorCode = xResultCode
		    If Cint(xResultCode) > 1 Then
			    apblnFlgOutputSumKigyo = False
			    apblnFlgOutputSumTenpo = False
			    If Cstr(apintMeisai) = "1" Then
				    apintError = xResultCode
				    Call asErrorHTML()
				    Exit Sub
			    End If 
		    End If

		    If apblnFlgOutputSumKigyo Or apblnFlgOutputSumTenpo Then
			    '合計データ出力フラグが立っている場合のみ
			    If (afInsertWkDataSummary() = False) Then
				    Call asErrorHTML
				    Exit Sub
			    End If
		    End If
	    End If
	End If

	'----------------------------------------------
	'　帳票出力処理
	'----------------------------------------------
	'■検索結果表示■
	select case agintEditFlg
	'検索
	case agHYOJI_KENSAKU
		call asSetKensaku	
	'ｸﾞﾗﾌ
	case agHYOJI_GRAPH
		'「グラフ」押下時
		If (afGraphHTML = False) Then
			Call asErrorHTML()
			Exit Sub
		End If
		
	'ﾌﾟﾚﾋﾞｭｰ
	case else
		'「プレビュー」押下時
		If (afReportHTML = False) Then
			Call asErrorHTML()
			Exit Sub
		End If	
	end select

end sub
%>

<%
Function afDeleteWkData()
'************************************************************************
'*	関数名			: Function afDeleteWkData()
'*	機能概要		: SVA_曜日別予算実績表の対象企業データ削除
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************
Dim xSql
Dim xCnt
Dim xResultCode
Dim xParameterList

    afDeleteWkData = false

    Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " DELETE "
	xSql = xSql & " FROM SVA_曜日別予算実績表 "
	xSql = xSql & " WHERE 作成日時 = ? "
	xSql = xSql & " AND SESSIONID  = ? "
    xSql = xSql & " AND ｻｰﾊﾞｰ名    = ? "
    Call xParameterList.AddVarchar(agstrSystemDate, 19)    'システム日付
    Call xParameterList.AddVarchar(agstrSessionID, 20)  'セッションID
    Call xParameterList.AddVarchar(agstrServerName, 20) 'サーバー名

    'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "afDeleteWkData(crw.asp)", SESSION("PROCID"), false)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
		'SQLエラー
        If xResultCode <> SQL_NG Then
            apintError = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
		    apintError = G_CON_RESULT_CODE_NG
        End if

        Set xParameterList = Nothing
		Exit Function
	End Select

    Set xParameterList = Nothing

    afDeleteWkData = true

End Function
%>

<%
Function afSetOutputKigyoTenpo()
'************************************************************************
'*  関数名　　: Function afSetOutputKigyoTenpo() 
'*  版数　　　: 001
'*  機能概要　: 出力対象企業/店舗の設定
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.8.5 版数を001とする  by T.Yamamura
'*            : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************
	Dim xSql
    Dim xResultCode
	Dim xIdx
	Dim xintTempCnt
	Dim xarrTempTbl()
	Dim xstrReqSelKigyoCSV	'前画面選択企業CDのCSV
	Dim xstrReqSelTenpoCSV	'前画面選択店舗CDのCSV(ｼﾞｰｻﾞｰSVRの場合は企業CD+店舗CD)
	
	afSetOutputKigyoTenpo = False
	
	'合計出力フラグ、店舗選択フラグを初期化
	apblnFlgOutputSumKigyo   = False
	apblnFlgOutputSumTenpo   = False
	apblnFlgTenpoNoSelect    = False
	apblnFlgTenpoMultiSelect = False

	'企業CD
	xstrReqSelKigyoCSV = Replace(CStr(Request("selKigyoList")), " ", "")
	'店舗CD
	xstrReqSelTenpoCSV = Replace(CStr(Request("selMeisaiList")), " ", "")

	select case apintScreenId
	case "3"
		apstrSelKigyoCd	 = "0"
		'apstrReqSelKigyo = "0"
	case else
		apstrSelKigyoCd	 = Request("selKigyoList")		'引継選択企業CD
		'apstrReqSelKigyo = Replace(CStr(Request("selKigyoList")), " ", "")	'選択企業CD
	end select

	'----------------------------------------------
	'　引継ぎ項目の設定
	'----------------------------------------------
	'リスト選択企業コード
	apstrselKigyoCd	 = Request("selKigyoList")
				
	xSql = ""
	xSql = xSql & " SELECT M_企業.企業CD "
	xSql = xSql & "      , M_店舗.店舗CD "
	xSql = xSql & "   FROM M_企業 with(nolock)"
	xSql = xSql & "  INNER JOIN "
	xSql = xSql & "        M_店舗 with(nolock)"
	xSql = xSql & "     ON M_企業.企業CD = M_店舗.企業CD "
	'店舗絞込み
	xSql = xSql & " INNER JOIN ( "
	xSql = xSql &   cfGetSelectedTenpoSubQuery(apintScreenId, aglngKigyoCd, apstrUserID, 0, "", apstrselKigyoCd, Request("selMeisaiList"))
	xSql = xSql & " ) WK_選択店舗 "
	xSql = xSql & " ON "
	xSql = xSql & "     M_店舗.企業CD = WK_選択店舗.企業CD "
	xSql = xSql & " AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
	xSql = xSql & " ORDER BY "
	xSql = xSql & "       M_企業.企業CD "

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xintTempCnt, xarrTempTbl, "afSetOutputKigyoTenpo(crw.asp)", SESSION("PROCID"), false)
	Select Case xResultCode
    Case SQL_SUCCESS
	Case SQL_DATA_NONE
		apintError = SQL_DATA_NONE
		Exit Function
    Case Else
		If xResultCode <> SQL_NG Then
            apintError = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
		    apintError = G_CON_RESULT_CODE_NG
        End if
		Exit Function
	End Select
	
	'取得データを企業別に分類しながら配列にセット
	apintKigyoCdLoopCnt = 0
	For xIdx = 0 To (xintTempCnt - 1)
		If xIdx = 0 Then
			'初回時、データセット
			Redim aparrKigyoLoopDataTbl(0)
			Redim aparrTenpoCSVLoopDataTbl(0)
			apintKigyoCdLoopCnt = 1
			aparrKigyoLoopDataTbl(0)    = Trim(CStr(xarrTempTbl(0, 0)))
			aparrTenpoCSVLoopDataTbl(0) = Trim(CStr(xarrTempTbl(1, 0)))
		Else
			'２回目以降、企業ブレイクを監視
			If Trim(CStr(xarrTempTbl(0, xIdx - 1))) <> Trim(CStr(xarrTempTbl(0, xIdx))) Then
				'企業か業態のブレイク時、新たな配列を確保
				Redim Preserve aparrKigyoLoopDataTbl(apintKigyoCdLoopCnt)
				Redim Preserve aparrTenpoCSVLoopDataTbl(apintKigyoCdLoopCnt)
				aparrKigyoLoopDataTbl(apintKigyoCdLoopCnt)    = Trim(CStr(xarrTempTbl(0, xIdx)))
				aparrTenpoCSVLoopDataTbl(apintKigyoCdLoopCnt) = Trim(CStr(xarrTempTbl(1, xIdx)))
				apintKigyoCdLoopCnt = apintKigyoCdLoopCnt + 1
			Else
				'同一企業の場合、店舗CDを追加
				aparrTenpoCSVLoopDataTbl(apintKigyoCdLoopCnt - 1) = aparrTenpoCSVLoopDataTbl(apintKigyoCdLoopCnt - 1) & "," & Trim(CStr(xarrTempTbl(1, xIdx)))
			End If
		End If
	Next
	
	'店舗選択無しの場合、合計フラグの設定を行う
	If apblnFlgTenpoNoSelect Or CStr(apintMeisai) = "1" Or CStr(apintMeisai) = "2" Then
		apblnFlgOutputSumKigyo = (apintKigyoCdLoopCnt <> 1)
		apblnFlgOutputSumTenpo = (apintKigyoCdLoopCnt = 1)
		apblnFlgOutputSumKigyo = True
		apblnFlgOutputSumTenpo = True
	End If
	
	afSetOutputKigyoTenpo = True
End Function
%>

<%
function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.8.5 版数を001とする  by T.Yamamura
'*            : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************
Dim xSql				'SQL文字列
Dim xParameterList
Dim xResultCode
Dim xintKensu				'件数
Dim xstrData()				'決算ﾃﾞｰﾀ
Dim xTemp
Dim xstrHikaku		'累計対象日FROM
Dim xstrDateF
Dim xstrDateT
	
	afGetHiduke = false
	
    Set xParameterList = New ParameterList

	'決算月・決算日を抽出
	xSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業 with(nolock) WHERE 企業CD = ? "
    Call xParameterList.AddNumeric(apstrKigyoCdLoop, 8, 0)  '企業CD:Numeric(8, 0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xintKensu, xstrData, "afGetHiduke(crw.asp)", SESSION("PROCID"), false)
	Select Case xResultCode
    case SQL_SUCCESS
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		apintError = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
		exit function
    case Else
	'ｴﾗｰ
		If xResultCode <> SQL_NG Then
            apintError = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
		    apintError = G_CON_RESULT_CODE_NG
        End if
        Set xParameterList = Nothing
		exit function
	end select
	
    Set xParameterList = Nothing

	'決算日を求める
	agstrKessanD = right("00" & xstrData(1,0),2) '決算日
	agstrKessanM = right("00" & xstrData(0,0),2) '決算月
	agintNendoFlg = xstrData(2,0)	'年度ﾌﾗｸﾞ
	agintGetudoFlg = xstrData(3,0)	'月度ﾌﾗｸﾞ

	'月度を検索
	agstrGetudo=cfChangeNengetudo(agstrSysDate,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)
	'年度を検索
	agstrNendo= left(agstrGetudo,4)
	
	call csGetGetudoDate(agstrMonthFrom,agstrKessanD,agintGetudoFlg,agstrDateH_F,xTemp)
	call csGetGetudoDate(agstrMonthTo,agstrKessanD,agintGetudoFlg,xTemp,agstrDateH_T)

	'対象日FROM
	apstrDateF = left(agstrDateH_F,4) & "/" & mid(agstrDateH_F,6,2) & "/" & right("00" & agstrDateH_F,2)
	'対象日TO
	apstrDateT = left(xTemp,4) & "/" & mid(xTemp,6,2) & "/" & right("00" & xTemp,2)
			
	'対象年度の日付範囲取得(yyyy/mm/dd→"yyyymm")
	'※月度ﾌﾗｸﾞがなんであれ、日付範囲の月が月初めとなる
	agstrDateN_F = Replace(agstrMonthFrom,"/","")
	agstrDateN_T = Replace(agstrMonthTo,"/","")
	agstrDate_F = Replace(agstrDateH_F,"/","")
	agstrDate_T = Replace(agstrDateH_T,"/","")

	xstrHikaku = Request("Taisyo_Year") & "/" & Request("Taisyo_Month")
	call csGetGetudoDate(xstrHikaku,agstrKessanD,agintGetudoFlg,xstrDateF,xstrDateT)
		
	'対象日FROM
	apstrDateF = left(xstrDateF,4) & "/" & mid(xstrDateF,6,2) & "/" & right("00" & xstrDateF,2)
	'対象日TO
	apstrDateT = left(xstrDateT,4) & "/" & mid(xstrDateT,6,2) & "/" & right("00" & xstrDateT,2)

	afGetHiduke = True
	
End function
%>

<%
sub asSetKensaku()
'************************************************************************
'*  関数名　　: asSetKensaku
'*  版数　　　: 001
'*  機能概要　: 検索結果を画面に表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.8.5 版数を001とする  by T.Yamamura
'*	          : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************
	Dim xResultCode
    Dim xParameterList
    Dim xSql

    Dim asintCnt
	Dim asintCntMax
	Dim asstrlinkHtml
	Dim asstrPara1
	Dim asstrPara2
	Dim asstrPara3
	Dim xstrBGColor
	Dim xintCnt
	Dim xIdx

	Dim xstrBackBtn
	Dim xstrNextBtn
	Dim xstrBtnTable
	Dim xintSelectIdx

	Dim xintYosanKyakusu        	'予算客数
	Dim xintYosanKyaktanka        	'予算客単価
	Dim xintYosanKingaku        	'予算金額
	Dim xintJissekiKyakusu        	'実績客数
	Dim xintJissekiKyakusuHi        '実績客数予算比
	Dim xintJissekiKyakuTanka       '実績客単価
	Dim xintJissekiKingaku        	'実績金額
	Dim xintJissekiNissu        	'実績日数
	Dim xintJisekiKingakuHi        	'実績金額予算比
	Dim xintZennenKyakusu        	'前年客数
	Dim xintZennenKyakusuHi       	'前年客数比
	Dim xintZennenKyakuTanka        '前年客単価
	Dim xintZennenKingaku        	'前年金額
	Dim xintZennenNissu        	    '前年日数
	Dim xintZennnenKingakuHi        '前年金額比
	
	'-----ﾜｰｸ抽出SQL作成
	 
    Set xParameterList = New ParameterList

	'帳票データ抽出用SQL
	xSql = ""
	xSql = xSql & " SELECT * "
	xSql = xSql & "   FROM SVA_曜日別予算実績表 WITH(NOLOCK) "
	xSql = xSql & "  WHERE 作成日時 = ? "
	xSql = xSql & "    AND SESSIONID = ? "
    xSql = xSql & "    AND ｻｰﾊﾞｰ名 = ? "
    Call xParameterList.AddVarchar(agstrSystemDate, 19)    'システム日付
    Call xParameterList.AddVarchar(agstrSessionID, 20)  'セッションID
    Call xParameterList.AddVarchar(agstrServerName, 20) 'サーバー名

	'帳票データの存在チェック
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afReportHTML(crw.asp)", SESSION("PROCID"), false)
    Select Case xResultCode
    Case SQL_SUCCESS
	Case SQL_DATA_NONE
		'データ無し
		apintError = SQL_DATA_NONE
		Call asErrorHTML
        Set xParameterList = Nothing
		Exit Sub
    Case Else
		'SQLエラー
		If xResultCode <> SQL_NG Then
            apintError = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
		    apintError = G_CON_RESULT_CODE_NG
        End if
		Call asErrorHTML
        Set xParameterList = Nothing
		Exit Sub
	End Select

    xParameterList.Clear()

	'個別JavaScript読み込み
	Call asCreateJavascript_crw

	'初期化
	xstrBackBtn = "hidden"
	xstrNextBtn = "hidden"
	'xstrBtnTable = "display:none;"

	'明細店舗名称取得
	If Not afGetTenpoData() Then
        Call asErrorHTML
        Exit Sub
    End If
	If apintTenpoKbn = 1 Then
		'店舗セレクトボックスの現在選択されているデータ位置を取得(本部ログイン時のみ)
		xintSelectIdx = 0
		xintCnt = 0
		For xIdx = 1 To Ubound(apstrSelTenpoData, 2)
			If Cstr( right(("0000000" & apstrSelTenpoData(2, xIdx-1)),8) & right(("00000" & apstrSelTenpoData(0, xIdx-1)),5)) <>  Cstr( right(("0000000" & apstrSelTenpoData(0, xIdx)),8) & right(("00000" & apstrSelTenpoData(0, xIdx)),5)) then
				xintCnt = xintCnt + 1
				If Cstr(apstrSelTenpoData(0, xIdx)) = Cstr(apstrSelTenpoCd_Meisai) And Cstr(apstrSelTenpoData(2, xIdx)) = Cstr(apstrSelKigyoCd_Meisai) then  
					xintSelectIdx = xintCnt
				End IF
			End If
		Next

		'現在の選択位置が0よりも大きい場合は、「前へ」を表示
		If 0 < xintSelectIdx Then
			xstrBackBtn = "visible"
		End If 
	
		'現在の選択位置が総選択肢件数よりも小さい場合は、「次へ」を表示
		If xintSelectIdx < xintCnt Then
			xstrNextBtn = "visible"
		End If
	End if
	
	If Cstr(apstrSelTenpoCd_Meisai) = "" Then
		'初回起動時の場合、検索対象の店舗CDを設定
		apstrSelTenpoCd_Meisai = apstrSelTenpoData(0,0)
		apstrSelKigyoCd_Meisai = apstrSelTenpoData(2,0)
	End If

	'-----ﾜｰｸ抽出SQL作成
	'帳票データ抽出用SQL
	xSql = ""
	xSql = xSql & " SELECT * "
	xSql = xSql & "      , RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) AS 改ページキー"
	xSql = xSql & "      , case when 曜日区分= 8 or 休日ﾌﾗｸﾞ=1 then 0 else ( case when 実績営業日数 = 0 then 0 else round(実績客数 / 実績営業日数,0) end ) end as 実績客数平均 "
	xSql = xSql & "      , case when 曜日区分= 8 or 休日ﾌﾗｸﾞ=1 then 0 else ( case when 実績営業日数 = 0 then 0 else round(実績金額 / 実績営業日数,0) end ) end as 実績金額平均 "
	xSql = xSql & "      , case when 企業CD = ? then 0 else 企業CD end as SORT企業CD "
    Call xParameterList.AddNumeric(apstrSelKigyoCd, 8, 0)  '企業CD:Numeric(8, 0)
	xSql = xSql & "  FROM SVA_曜日別予算実績表 WITH(NOLOCK) "
	xSql = xSql & " WHERE 作成日時 = ? "
	xSql = xSql & "   AND SESSIONID = ? "
    xSql = xSql & "   AND ｻｰﾊﾞｰ名 = ? "
    Call xParameterList.AddVarchar(agstrSystemDate, 19)    'システム日付
    Call xParameterList.AddVarchar(agstrSessionID, 20)  'セッションID
    Call xParameterList.AddVarchar(agstrServerName, 20) 'サーバー名
	If Cstr(apintMeisai) = "1" Then
		xSql = xSql & " AND 企業CD = '99999999' "
		xSql = xSql & " AND 店舗CD = '99999' "
	Else
		xSql = xSql & " AND 企業CD = ? "
		xSql = xSql & " AND 店舗CD = ? "
        Call xParameterList.AddNumeric(apstrSelKigyoCd_Meisai, 8, 0)  '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(apstrSelTenpoCd_Meisai, 5, 0)  '店舗CD:Numeric(5, 0)
	End If
	If Cstr(apintMeisai) = "0" Then
		xSql = xSql & " AND 企業CD <> '99999999' "
		xSql = xSql & " AND 店舗CD <> '99999' "
	End If	
	xSql = xSql & "  ORDER BY "
'	xSql = xSql & "      企業CD"
	xSql = xSql & "      SORT企業CD"
	xSql = xSql & "    , 店舗CD ,休日ﾌﾗｸﾞ "
	
	Select Case agintSort
	Case 1	'曜日順
	Case 2	'金額順
		xSql = xSql & ", 実績金額平均 DESC " 
	Case 3	'客数順
		xSql = xSql & ", 実績客数平均 DESC "
	End Select	
	xSql = xSql & "    , 曜日区分 ASC "

    '-----ﾜｰｸの取得
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, aglngTotalData, agstrTblData, "afReportHTML(crw.asp)", SESSION("PROCID"), false)
    Select Case xResultCode
	Case SQL_SUCCESS
        'ｼﾞｰ・ｻﾞｰの場合は表示企業名称を取得
	    If apintScreenId = 1 Or apintScreenId = 2 Then
		    '総合計
		    If Cstr(apstrSelTenpoCd_Meisai) = "99999" Then
			    '「選択なし」以外
			    If apstrselKigyoCd <> "0" Then
				    If Not afGetKigyoNm(apstrselKigyoCd) Then
                        Exit Sub    
			        End If
		        End If
	        Else
		        If Not afGetKigyoNm(apstrSelKigyoCd_Meisai) Then
                    Exit Sub
		        End If
	        End If
	    End If
    Case SQL_DATA_NONE
		Set xParameterList = Nothing
        
        If Cstr(apstrSelKigyoCd_Meisai) & Cstr(apstrSelTenpoCd_Meisai) = "9999999999999" Then
            '総合計データ無し
		    apintError = aplngOutputSumErrorCode
        Else
            apintError = SQL_DATA_NONE    
            Call asErrorHTML
            Exit Sub
        End If
    Case Else
		'SQLエラー
		If xResultCode <> SQL_NG Then
            apintError = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
		    apintError = G_CON_RESULT_CODE_NG
        End if
		Call asErrorHTML
        Set xParameterList = Nothing
		Exit Sub
	End Select

    Set xParameterList = Nothing

%>
<!-- HTML表示開始 -->
  <form name="frmMeisai">
<!-- 前へ / 次へ ボタン -->
	<br>	
	<table style="<%=xstrBtnTable%>;">
	  <tr>
	    <td>
	      <img src="<%=G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" id="btnPrevData" alt="前のデータ"
	           onclick="asjBtnMovePage('0');" style="visibility:<%=xstrBackBtn%>" />
	    </td>
	    <td width="10px">&nbsp;</td>
	    <td>
	      <img src="<%=G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" id="btnNextData" alt="次のデータ"
	           onclick="asjBtnMovePage('1');" style="visibility:<%=xstrNextBtn%>" />
	    </td>
	  </tr>
	</table>
<br>

<!-- 検索条件表示部 -->
<%
	    '----------------------------------------------
	    '　検索条件HTML生成
	    '----------------------------------------------
	    Call asMakeKensakuInfoHTML
%> 
<!-- PDF出力ﾎﾞﾀﾝ表示 -->
<% '本部ログイン時
	if Cint(apintTenpoKbn) = 1 Then %>
		<br>
		<table>
			<tr>
<% '選択店舗が一件以上存在する場合
   if apintSelTenpoCnt > 1 then %>
			  <td>
				<img src="<%=G_CON_IMG_BTN_ALLDATA_PDF%>" class="img_button" id="btnOutPDFAll" alt="全店舗PDF出力"
		           onclick="asjOutPDFAllOnClick();" />&nbsp;&nbsp;&nbsp;
			  </td>
<% end if %>
<% If Not((apblnFlgOutputSumKigyo = "False" Or apblnFlgOutputSumKigyo = False) And (apblnFlgOutputSumTenpo = "False" Or apblnFlgOutputSumTenpo = False) And Cstr(apstrSelKigyoCd_Meisai) & Cstr(apstrSelTenpoCd_Meisai) = "9999999999999") Then
   '総合計選択時、データが無いとき非表示%> 
    <td>
	   <img src="<%=G_CON_IMG_BTN_SELECTDATA_PDF%>" class="img_button" id="btnOutPDF" alt="選択店舗PDF出力"
	        onclick="asjOutPDFOnClick();" />
	</td>
<% End If %>
			</tr>
		</table>
<% else %>
		<br>
		<table>
			<tr>
			  <td>
				<img src="<%=G_CON_IMG_BTN_DATA_PDF%>" class="img_button" id="btnOutPDFAll" alt="データ出力"
		           onclick="asjOutPDFOnClick();" />&nbsp;&nbsp;&nbsp;
			  </td>
			</tr>
		</table>
<% end if %>
<br>
<!-- ページ遷移用hidden -->
	<input type="hidden" name="hidSelPos" value="<%=xintSelectIdx%>">
	<input type="hidden" name="hidDateTime" value="<%=agstrSystemDate%>">
	<input type="hidden" name="hidKigyoCd" value="<%=aglngKigyoCd%>">
	<input type="hidden" name="hidFlgOutputSumKigyo" value="<%=apblnFlgOutputSumKigyo%>">	
	<input type="hidden" name="hidFlgOutputSumTenpo" value="<%=apblnFlgOutputSumTenpo%>">	
	<input type="hidden" name="selMeisaiList">
    <input type="hidden" name="hidOutputSumErrorCode" value="<% cwStr(aplngOutputSumErrorCode) %>">
<%
If (apblnFlgOutputSumKigyo = "False" Or apblnFlgOutputSumKigyo = False) And (apblnFlgOutputSumTenpo = "False" Or apblnFlgOutputSumTenpo = False) And Cstr(apstrSelKigyoCd_Meisai) & Cstr(apstrSelTenpoCd_Meisai) = "9999999999999" Then
%>
<%
		Call asErrorHTML()
Else
%>
	<table align="left" style="width:750px;height:76px">
	<tr>
	<td>
	<table class="tbl_radius tbl_shadow" align="left">
	<tr>
		<td WIDTH="30px">
	<td WIDTH="1050px">
	
		<!--右画面-->
		<table BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = SELL_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
		<tbody>
		
		<!--ﾍｯﾀﾞｰ部-->
		<tr height=17px align="center">
			<TD align="center" CLASS="cell_header" NOWRAP ROWSPAN="2" width="75px">売上曜日</TD>
			<TD CLASS="cell_header" NOWRAP colspan="3">予算</TD>
			<TD CLASS="cell_header" NOWRAP colspan="6">実績</TD>
			<TD CLASS="cell_header" NOWRAP colspan="6">前年実績</TD>
		</tr>
		<tr height=17px>
			<TD align="center" CLASS="cell_header" NOWRAP width="50px">客数</TD>
			<TD align="center" CLASS="cell_header" NOWRAP width="50px">客単価</TD>
			<TD align="center" CLASS="cell_header" NOWRAP width="80px">金額</TD>
			<TD align="center" CLASS="cell_header" NOWRAP width="50px">客数</TD>
			<TD align="center" CLASS="cell_header" NOWRAP width="80px">客数予算比</TD>
			<TD align="center" CLASS="cell_header" NOWRAP width="50px">客単価</TD>
			<TD align="center" CLASS="cell_header" NOWRAP width="80px">金額</TD>
			<TD align="center" CLASS="cell_header" NOWRAP width="50px">日数</TD>
			<TD align="center" CLASS="cell_header" NOWRAP width="80px">金額予算比</TD>
			<TD align="center" CLASS="cell_header" NOWRAP width="50px">客数</TD>
			<TD align="center" CLASS="cell_header" NOWRAP width="80px">客数前年比</TD>
			<TD align="center" CLASS="cell_header" NOWRAP width="50px">客単価</TD>
			<TD align="center" CLASS="cell_header" NOWRAP width="80px">金額</TD>
			<TD align="center" CLASS="cell_header" NOWRAP width="50px">日数</TD>
			<TD align="center" CLASS="cell_header" NOWRAP width="80px">金額前年比</TD>
		</tr>				
<%		
		xintCnt = 0
		for asintCnt = 0 to 7
			'初期化
			 xintYosanKyakusu      = 0      	'予算客数
			 xintYosanKyaktanka    = 0        	'予算客単価
			 xintYosanKingaku      = 0        	'予算金額
			 xintJissekiKyakusu    = 0        	'実績客数
			 xintJissekiKyakusuHi  = 0          '実績客数予算比
			 xintJissekiKyakuTanka = 0          '実績客単価
			 xintJissekiKingaku    = 0        	'実績金額
			 xintJissekiNissu      = 0        	'実績日数
			 xintJisekiKingakuHi   = 0        	'実績金額予算比
			 xintZennenKyakusu     = 0       	'前年客数
			 xintZennenKyakusuHi   = 0       	'前年客数比
			 xintZennenKyakuTanka  = 0          '前年客単価
			 xintZennenKingaku     = 0        	'前年金額
			 xintZennenNissu       = 0       	'前年日数
			 xintZennnenKingakuHi  = 0          '前年金額比

			'計算値設定
			If agstrTblData(P_CON_COL_YOSAN_EIGYO_DAYS,asintCnt) <> "0" Then
                xintYosanKyakusu = cfChgKingaku(cfRoundFormatNumber(CDbl(agstrTblData(P_CON_COL_YOSAN_KYAKUSU,asintCnt))/CDbl(agstrTblData(P_CON_COL_YOSAN_EIGYO_DAYS,asintCnt)),0))  '予算客数
                xintYosanKingaku = cfChgKingaku(cfRoundFormatNumber(CDbl(agstrTblData(P_CON_COL_YOSAN_KINGAKU,asintCnt))/CDbl(agstrTblData(P_CON_COL_YOSAN_EIGYO_DAYS,asintCnt)),0))  '予算金額
            End If
            If agstrTblData(P_CON_COL_JISSEKI_EIGYO_DAYS,asintCnt) <> "0" Then
			    xintJissekiKyakusu  = cfChgKingaku(cfRoundFormatNumber(CDbl(agstrTblData(P_CON_COL_JISSEKI_KYAKUSU,asintCnt))/CDbl(agstrTblData(P_CON_COL_JISSEKI_EIGYO_DAYS,asintCnt)),0))  '実績客数
    		    xintJissekiKingaku  = cfChgKingaku(cfRoundFormatNumber(CDbl(agstrTblData(P_CON_COL_JISSEKI_KINGAKU,asintCnt))/CDbl(agstrTblData(P_CON_COL_JISSEKI_EIGYO_DAYS,asintCnt)),0))  '実績金額
            End If
            If xintYosanKyakusu <> 0 Then
			    xintYosanKyaktanka    = cfChgKingaku(cfRoundFormatNumber(CDbl(xintYosanKingaku)/CDbl(xintYosanKyakusu),0))'予算客単価
                xintJissekiKyakusuHi  = cfRoundFormatNumber(xintJissekiKyakusu/xintYosanKyakusu*100,1)     '実績客数予算比
            End If
			xintJissekiNissu      = cfChgKingaku(agstrTblData(P_CON_COL_JISSEKI_EIGYO_DAYS,asintCnt)) '実績日数
            
            If xintJissekiKyakusu <> 0 Then		
    		    xintJissekiKyakuTanka = cfChgKingaku(cfRoundFormatNumber(CDbl(xintJissekiKingaku)/CDbl(xintJissekiKyakusu),0))    '実績客単価
	        End If
            If xintYosanKingaku <> 0 Then
    		    xintJisekiKingakuHi   = cfRoundFormatNumber(CDbl(xintJissekiKingaku)/CDbl(xintYosanKingaku)*100,1) '実績金額予算比
	        End If
    		xintZennenNissu       = cfChgKingaku(agstrTblData(P_CON_COL_BYEAR_EIGYO_DAYS,asintCnt)) '前年日数
	        If agstrTblData(P_CON_COL_BYEAR_EIGYO_DAYS,asintCnt) <> "0" Then
    		    xintZennenKyakusu  = cfChgKingaku(cfRoundFormatNumber(CDbl(agstrTblData(P_CON_COL_BYEAR_JISSEKI_KYAKUSU,asintCnt))/CDbl(agstrTblData(P_CON_COL_BYEAR_EIGYO_DAYS,asintCnt)),0))  '前年客数
    		    xintZennenKingaku  = cfChgKingaku(cfRoundFormatNumber(CDbl(agstrTblData(P_CON_COL_BYEAR_JISSEKI_KINGAKU,asintCnt))/CDbl(agstrTblData(P_CON_COL_BYEAR_EIGYO_DAYS,asintCnt)),0))  '前年金額
	        End If
            If xintZennenKyakusu <> 0 Then
    		    xintZennenKyakusuHi   = cfRoundFormatNumber(CDbl(xintJissekiKyakusu)/CDbl(xintZennenKyakusu)*100,1)   '前年客数比
    		    xintZennenKyakuTanka  = cfChgKingaku(cfRoundFormatNumber(CDbl(xintZennenKingaku)/CDbl(xintZennenKyakusu),0))    '前年客単価
	        End If
            If xintZennenKingaku <> 0 Then
    		    xintZennnenKingakuHi  = cfRoundFormatNumber(CDbl(xintJissekiKingaku)/CDbl(xintZennenKingaku)*100,1)   '前年金額比
            End If

			If asintCnt < 7 Then
			'-----ﾃﾞｰﾀがある時予算実績表(日別)にﾘﾝｸ
				if not IsNull(agstrTblData(P_CON_COL_TARGET_KIKAN,asintCnt)) or cfTryCCur(agstrTblData(P_CON_COL_YOSAN_KINGAKU,asintCnt), 0) <> 0 _
					 or cfTryCLng(agstrTblData(P_CON_COL_YOSAN_EIGYO_DAYS,asintCnt), 0) <> 0 or cfTryCLng(agstrTblData(P_CON_COL_JISSEKI_EIGYO_DAYS,asintCnt), 0) <> 0 _
					 or not IsNull(agstrTblData(P_CON_COL_PAGE_BREAK_KEY,asintCnt)) or cfTryCLng(agstrTblData(P_CON_COL_SORT_KIGYO_CODE,asintCnt), 0) <> 0 then

					If Not cfCheckUseFunction_t("TAR18",false) Then
						asstrlinkHtml = WeekdayName(agstrTblData(P_CON_COL_YOUBI_KUBUN,asintCnt),true)					
					Else
						asstrlinkHtml = "<a HREF='#' onClick='asjMoveHibetu(" & apintScreenId & ");'>" & WeekdayName(agstrTblData(P_CON_COL_YOUBI_KUBUN,asintCnt),true) & "</A>"
					End If
				else
					asstrlinkHtml = WeekdayName(agstrTblData(P_CON_COL_YOUBI_KUBUN,asintCnt),true)
				end if 			
			End If
			
			xstrBGColor = P_CON_DISP_WHITE			
			if xintCnt mod 2 = 0 then
				'偶数行は背景色を変更
				xstrBGColor = P_CON_DISP_YELLOW
			end if 
			xintCnt = xintCnt + 1
%>		
		<tr height=17px>
		<%If asintCnt < 7 Then%>
				<TD align="center" CLASS="<%=xstrBGColor%>" NOWRAP><% = asstrlinkHtml %></TD>
		<%Else%>
				<TD align="center" bgColor="<% = SELL_TABLE_FIELD %>" CLASS="cell_header" NOWRAP width="5%">平均
				</TD>
				<%xstrBGColor = "cell_header"%>
		<%End If%>
			<!--予算客数 -->
			<%If Cstr(agstrTblData(P_CON_COL_YOSAN_EIGYO_DAYS,asintCnt)) = "0" Then%>
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP>0</TD>
			<%Else%>			
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP><% = xintYosanKyakusu%></TD>
			<%End If%>
			<!--予算客単価 -->
			<%If Cstr(agstrTblData(P_CON_COL_YOSAN_KYAKUSU,asintCnt)) = "" Then%>
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP>0</TD>
			<%Else%>			
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP><% = xintYosanKyaktanka %></TD>
			<%End If%>
			<!--予算金額 -->
			<%If Cstr(agstrTblData(P_CON_COL_YOSAN_EIGYO_DAYS,asintCnt)) = "0" Then%>
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP>0</TD>
			<%Else%>			
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP><% = xintYosanKingaku %></TD>
			<%End If%>
			<!--実績客数 -->
			<%If Cstr(agstrTblData(P_CON_COL_JISSEKI_EIGYO_DAYS,asintCnt)) = "0" Then%>
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP>0</TD>
			<%Else%>			
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP><% = xintJissekiKyakusu %></TD>
			<%End If%>
			<!--実績客数予算比 -->
			<%If Cstr(agstrTblData(P_CON_COL_YOSAN_KYAKUSU,asintCnt)) = "0" Then%>
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP>0.0%</TD>
			<%Else%>			
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP><% = xintJissekiKyakusuHi %>%</TD>
			<%End If%>
			<!--実績客単価 -->
			<%If Cstr(agstrTblData(P_CON_COL_JISSEKI_KYAKUSU,asintCnt)) = "0" Then%>
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP>0</TD>
			<%Else%>			
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP><% = xintJissekiKyakuTanka %></TD>
			<%End If%>
			<!--実績金額 -->
			<%If Cstr(agstrTblData(P_CON_COL_JISSEKI_EIGYO_DAYS,asintCnt)) = "0" Then%>
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP>0</TD>
			<%Else%>			
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP><% = xintJissekiKingaku %></TD>
			<%End If%>
			<!--実績日数 -->
			<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP><% = xintJissekiNissu %></TD>
			<!--実績金額予算比 -->
			<%If Cstr(agstrTblData(P_CON_COL_YOSAN_KINGAKU,asintCnt)) = "0" Then%>
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP>0.0%</TD>
			<%Else%>			
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP><% = xintJisekiKingakuHi%>%</TD>
			<%End If%>
			<!--前年実績客数 -->
			<%If Cstr(agstrTblData(P_CON_COL_BYEAR_EIGYO_DAYS,asintCnt)) = "0" Then%>
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP>0</TD>
			<%Else%>			
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP><% = xintZennenKyakusu %></TD>
			<%End If%>
			<!--前年実績客数前年比 -->
			<%If Cstr(agstrTblData(P_CON_COL_BYEAR_JISSEKI_KYAKUSU,asintCnt)) = "0" Then%>
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP>0.0%</TD>
			<%Else%>			
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP><% = xintZennenKyakusuHi %>%</TD>
			<%End If%>
			<!--前年実績客単価 -->
			<%If Cstr(agstrTblData(P_CON_COL_BYEAR_JISSEKI_KYAKUSU,asintCnt)) = "0" Then%>
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP>0</TD>
			<%Else%>			
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP><% = xintZennenKyakuTanka %></TD>
			<%End If%>
			<!--前年実績金額 -->
			<%If Cstr(agstrTblData(P_CON_COL_BYEAR_EIGYO_DAYS,asintCnt)) = "0" Then%>
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP>0</TD>
			<%Else%>			
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP><% = xintZennenKingaku %></TD>
			<%End If%>
			<!--前年実績日数 -->
			<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP><% = xintZennenNissu %></TD>
			<!--前年実績金額前年比 -->
			<%If Cstr(agstrTblData(P_CON_COL_BYEAR_JISSEKI_KINGAKU,asintCnt)) = "0" Then%>
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP>0.0%</TD>
			<%Else%>			
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP><% = xintZennnenKingakuHi%>%</TD>
			<%End If%>
		</tr>
<%		next %>
		</tbody>
		</table>
	</td>
	</tr>
	</table>
	</td>
	</tr>			
	<tr>
	<td>			
	<!--休前日表示-->
	<table class="tbl_radius tbl_shadow" align="left">
	<tr>
		<td WIDTH="30px">
	<td WIDTH="1050px">
	
		<!--右画面-->
		<table BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = SELL_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
		<tbody>
		
		<!--ﾍｯﾀﾞｰ部-->
		<tr height=17px align="center">
			<TD align="center" CLASS="cell_header" NOWRAP ROWSPAN="2" width="75px"></TD>
			<TD CLASS="cell_header" NOWRAP colspan="3">予算</TD>
			<TD CLASS="cell_header" NOWRAP colspan="6">実績</TD>
			<TD CLASS="cell_header" NOWRAP colspan="6">前年実績</TD>
		</tr>
		<tr height=17px>
			<TD align="center" CLASS="cell_header" NOWRAP width="50px">客数</TD>
			<TD align="center" CLASS="cell_header" NOWRAP width="50px">客単価</TD>
			<TD align="center" CLASS="cell_header" NOWRAP width="80px">金額</TD>
			<TD align="center" CLASS="cell_header" NOWRAP width="50px">客数</TD>
			<TD align="center" CLASS="cell_header" NOWRAP width="80px">客数予算比</TD>
			<TD align="center" CLASS="cell_header" NOWRAP width="50px">客単価</TD>
			<TD align="center" CLASS="cell_header" NOWRAP width="80px">金額</TD>
			<TD align="center" CLASS="cell_header" NOWRAP width="50px">日数</TD>
			<TD align="center" CLASS="cell_header" NOWRAP width="80px">金額予算比</TD>
			<TD align="center" CLASS="cell_header" NOWRAP width="50px">客数</TD>
			<TD align="center" CLASS="cell_header" NOWRAP width="80px">客数前年比</TD>
			<TD align="center" CLASS="cell_header" NOWRAP width="50px">客単価</TD>
			<TD align="center" CLASS="cell_header" NOWRAP width="80px">金額</TD>
			<TD align="center" CLASS="cell_header" NOWRAP width="50px">日数</TD>
			<TD align="center" CLASS="cell_header" NOWRAP width="80px">金額前年比</TD>
		</tr>				
<%		
		xintCnt = 0

		if Cstr(apintBHolidayFlg) = "1" Then
			asintCntMax = 12
		Else
			asintCntMax = 11		 
		End If
		
		for asintCnt = 8 to asintCntMax
			'初期化
			 xintYosanKyakusu      = 0      	'予算客数
			 xintYosanKyaktanka    = 0        	'予算客単価
			 xintYosanKingaku      = 0        	'予算金額
			 xintJissekiKyakusu    = 0        	'実績客数
			 xintJissekiKyakusuHi  = 0          '実績客数予算比
			 xintJissekiKyakuTanka = 0          '実績客単価
			 xintJissekiKingaku    = 0        	'実績金額
			 xintJissekiNissu      = 0        	'実績日数
			 xintJisekiKingakuHi   = 0        	'実績金額予算比
			 xintZennenKyakusu     = 0       	'前年客数
			 xintZennenKyakusuHi   = 0       	'前年客数比
			 xintZennenKyakuTanka  = 0          '前年客単価
			 xintZennenKingaku     = 0        	'前年金額
			 xintZennenNissu       = 0       	'前年日数
			 xintZennnenKingakuHi  = 0          '前年金額比

			'計算値設定
            If agstrTblData(P_CON_COL_YOSAN_EIGYO_DAYS,asintCnt) <> "0" Then
                xintYosanKyakusu = cfChgKingaku(cfRoundFormatNumber(CDbl(agstrTblData(P_CON_COL_YOSAN_KYAKUSU,asintCnt))/CDbl(agstrTblData(P_CON_COL_YOSAN_EIGYO_DAYS,asintCnt)),0))  '予算客数
                xintYosanKingaku = cfChgKingaku(cfRoundFormatNumber(CDbl(agstrTblData(P_CON_COL_YOSAN_KINGAKU,asintCnt))/CDbl(agstrTblData(P_CON_COL_YOSAN_EIGYO_DAYS,asintCnt)),0))  '予算金額
            End If
            If agstrTblData(P_CON_COL_JISSEKI_EIGYO_DAYS,asintCnt) <> "0" Then
                xintJissekiKyakusu = cfChgKingaku(cfRoundFormatNumber(CDbl(agstrTblData(P_CON_COL_JISSEKI_KYAKUSU,asintCnt))/CDbl(agstrTblData(P_CON_COL_JISSEKI_EIGYO_DAYS,asintCnt)),0))  '実績客数
			    xintJissekiKingaku = cfChgKingaku(cfRoundFormatNumber(CDbl(agstrTblData(P_CON_COL_JISSEKI_KINGAKU,asintCnt))/CDbl(agstrTblData(P_CON_COL_JISSEKI_EIGYO_DAYS,asintCnt)),0))  '実績金額
            End If
			If xintYosanKyakusu <> 0 Then
                xintYosanKyaktanka = cfChgKingaku(cfRoundFormatNumber(CDbl(xintYosanKingaku)/CDbl(xintYosanKyakusu),0))             '予算客単価
	            xintJissekiKyakusuHi   = cfRoundFormatNumber(xintJissekiKyakusu/xintYosanKyakusu*100,1)                                 '実績客数予算比        
            End If		
            xintJissekiNissu       = cfChgKingaku(agstrTblData(P_CON_COL_JISSEKI_EIGYO_DAYS,asintCnt))                              '実績日数
			
	        
            If xintJissekiKyakusu <> 0 Then		
                xintJissekiKyakuTanka = cfChgKingaku(cfRoundFormatNumber(CDbl(xintJissekiKingaku)/CDbl(xintJissekiKyakusu),0))      '実績客単価
            End If
            If xintYosanKingaku <> 0 Then
			    xintJisekiKingakuHi   = cfRoundFormatNumber(CDbl(xintJissekiKingaku)/CDbl(xintYosanKingaku)*100,1)                  '実績金額予算比
            End If
			xintZennenNissu       = cfChgKingaku(agstrTblData(P_CON_COL_BYEAR_EIGYO_DAYS,asintCnt))                                 '前年日数
            If agstrTblData(P_CON_COL_BYEAR_EIGYO_DAYS,asintCnt) <> "0" Then
			    xintZennenKyakusu  = cfChgKingaku(cfRoundFormatNumber(CDbl(agstrTblData(P_CON_COL_BYEAR_JISSEKI_KYAKUSU,asintCnt))/CDbl(agstrTblData(P_CON_COL_BYEAR_EIGYO_DAYS,asintCnt)),0))  '前年客数
			    xintZennenKingaku  = cfChgKingaku(cfRoundFormatNumber(CDbl(agstrTblData(P_CON_COL_BYEAR_JISSEKI_KINGAKU,asintCnt))/CDbl(agstrTblData(P_CON_COL_BYEAR_EIGYO_DAYS,asintCnt)),0))  '前年金額
            End If
            If xintZennenKyakusu <> 0 Then
			    xintZennenKyakusuHi   = cfRoundFormatNumber(CDbl(xintJissekiKyakusu)/CDbl(xintZennenKyakusu)*100,1)             '前年客数比
			    xintZennenKyakuTanka  = cfChgKingaku(cfRoundFormatNumber(CDbl(xintZennenKingaku)/CDbl(xintZennenKyakusu),0))    '前年客単価
            End If
            If xintZennenKingaku <> 0 Then
			    xintZennnenKingakuHi  = cfRoundFormatNumber(CDbl(xintJissekiKingaku)/CDbl(xintZennenKingaku)*100,1)             '前年金額比
            End If
			
			xstrBGColor = P_CON_DISP_WHITE			
			if xintCnt mod 2 = 0 then
				'偶数行は背景色を変更
				xstrBGColor = P_CON_DISP_YELLOW
			end if 
			xintCnt = xintCnt + 1

%>		
		<tr height=17px>
<% Select Case asintCnt %>
<% Case 8 %>
				<%If Not cfCheckUseFunction_t("TAR18",false) Then%>
					<TD align="center" CLASS="<%=xstrBGColor%>" NOWRAP>平日</TD>
				<%Else%>
					<TD align="center" CLASS="<%=xstrBGColor%>" NOWRAP><a HREF='#' onClick="asjMoveHibetu('<%=apintScreenId%>')">平日</A></TD>
				<%End if%>
<% Case 9 %>
				<%If Not cfCheckUseFunction_t("TAR18",false) Then%>
					<TD align="center" CLASS="<%=xstrBGColor%>" NOWRAP>土曜日</TD>
				<%Else%>
					<TD align="center" CLASS="<%=xstrBGColor%>" NOWRAP><a HREF='#' onClick="asjMoveHibetu('<%=apintScreenId%>')">土曜日</A></TD>
				<%End if%>
<% Case 10 %>
				<%If Not cfCheckUseFunction_t("TAR18",false) Then%>
					<TD align="center" CLASS="<%=xstrBGColor%>" NOWRAP>日曜日</TD>
				<%Else%>
					<TD align="center" CLASS="<%=xstrBGColor%>" NOWRAP><a HREF='#' onClick="asjMoveHibetu('<%=apintScreenId%>')">日曜日</A></TD>
				<%End if%>
<% Case 11 %>
				<%If Not cfCheckUseFunction_t("TAR18",false) Then%>
					<TD align="center" CLASS="<%=xstrBGColor%>" NOWRAP>祝日</TD>
				<%Else%>
					<TD align="center" CLASS="<%=xstrBGColor%>" NOWRAP><a HREF='#' onClick="asjMoveHibetu('<%=apintScreenId%>')">祝日</A></TD>
				<%End if%>
<% Case Else %>
				<%If Not cfCheckUseFunction_t("TAR18",false) Then%>
					<TD align="center" CLASS="<%=xstrBGColor%>" NOWRAP>休前日</TD>
				<%Else%>
					<TD align="center" CLASS="<%=xstrBGColor%>" NOWRAP><a HREF='#' onClick="asjMoveHibetu('<%=apintScreenId%>')">休前日</A></TD>
				<%End if%>
<% End Select %>
			<!--予算客数 -->
			<%If Cstr(agstrTblData(P_CON_COL_YOSAN_EIGYO_DAYS,asintCnt)) = "0" Then%>
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP>0</TD>
			<%Else%>			
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP><% = xintYosanKyakusu%></TD>
			<%End If%>
			<!--予算客単価 -->
			<%If Cstr(agstrTblData(P_CON_COL_YOSAN_KYAKUSU,asintCnt)) = "0" Then%>
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP>0</TD>
			<%Else%>			
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP><% = xintYosanKyaktanka %></TD>
			<%End If%>
			<!--予算金額 -->
			<%If Cstr(agstrTblData(P_CON_COL_YOSAN_EIGYO_DAYS,asintCnt)) = "" Then%>
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP>0</TD>
			<%Else%>			
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP><% = xintYosanKingaku %></TD>
			<%End If%>
			<!--実績客数 -->
			<%If Cstr(agstrTblData(P_CON_COL_JISSEKI_EIGYO_DAYS,asintCnt)) = "0" Then%>
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP>0</TD>
			<%Else%>			
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP><% = xintJissekiKyakusu %></TD>
			<%End If%>
			<!--実績客数予算比 -->
			<%If Cstr(agstrTblData(P_CON_COL_YOSAN_KYAKUSU,asintCnt)) = "0" Then%>
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP>0.0%</TD>
			<%Else%>			
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP><% = xintJissekiKyakusuHi %>%</TD>
			<%End If%>
			<!--実績客単価 -->
			<%If Cstr(agstrTblData(P_CON_COL_JISSEKI_KYAKUSU,asintCnt)) = "0" Then%>
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP>0</TD>
			<%Else%>			
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP><% = xintJissekiKyakuTanka %></TD>
			<%End If%>
			<!--実績金額 -->
			<%If Cstr(agstrTblData(P_CON_COL_JISSEKI_EIGYO_DAYS,asintCnt)) = "0" Then%>
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP>0</TD>
			<%Else%>			
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP><% = xintJissekiKingaku %></TD>
			<%End If%>
			<!--実績日数 -->
			<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP><% = xintJissekiNissu %></TD>
			<!--実績金額予算比 -->
			<%If Cstr(agstrTblData(P_CON_COL_YOSAN_KINGAKU,asintCnt)) = "0" Then%>
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP>0.0%</TD>
			<%Else%>			
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP><% = xintJisekiKingakuHi%>%</TD>
			<%End If%>
			<!--前年実績客数 -->
			<%If Cstr(agstrTblData(P_CON_COL_BYEAR_EIGYO_DAYS,asintCnt)) = "0" Then%>
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP>0</TD>
			<%Else%>			
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP><% = xintZennenKyakusu %></TD>
			<%End If%>
			<!--前年実績客数前年比 -->
			<%If Cstr(agstrTblData(P_CON_COL_BYEAR_JISSEKI_KYAKUSU,asintCnt)) = "0" Then%>
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP>0.0%</TD>
			<%Else%>			
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP><% = xintZennenKyakusuHi %>%</TD>
			<%End If%>
			<!--前年実績客単価 -->
			<%If Cstr(agstrTblData(P_CON_COL_BYEAR_JISSEKI_KYAKUSU,asintCnt)) = "0" Then%>
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP>0</TD>
			<%Else%>			
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP><% = xintZennenKyakuTanka %></TD>
			<%End If%>
			<!--前年実績金額 -->
			<%If Cstr(agstrTblData(P_CON_COL_BYEAR_EIGYO_DAYS,asintCnt)) = "0" Then%>
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP>0</TD>
			<%Else%>			
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP><% = xintZennenKingaku %></TD>
			<%End If%>
			<!--前年実績日数 -->
			<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP><% = xintZennenNissu %></TD>
			<!--前年実績金額前年比 -->
			<%If Cstr(agstrTblData(P_CON_COL_BYEAR_JISSEKI_KINGAKU,asintCnt)) = "0" Then%>
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP>0.0%</TD>
			<%Else%>			
				<TD align="right" CLASS="<%=xstrBGColor%> "NOWRAP><% = xintZennnenKingakuHi%>%</TD>
			<%End If%>
		</tr>
<%		next %>
		</tbody>
		</table>
	</td>
	</tr>
	</table>
	</td>
    </tr>
    <tr>
    <td>
    <div style="padding:10px 0px 0px 35px">
        <div style="text-indent:-20px">
            ※ポータルの環境設定に応じて祝日・祝前日は以下の曜日として集計しています。<br>
            ・祝日：<%cwStr(agstrTblData(P_CON_COL_LABEL_HOLIDAYS_BUNSEKI_YOUBI_KUBUN,0))%><br>
            ・祝前日：<%cwStr(agstrTblData(P_CON_COL_LABEL_BHOLIDAYS_BUNSEKI_YOUBI_KUBUN,0))%><br>
            ・祝日かつ祝前日：<%cwStr(agstrTblData(P_CON_COL_LABEL_HOLIDAY_HANDLE_KUBUN,0))%>
        </div>
        <div style="text-indent:-20px; padding-top:8px">
            ※対象期間内の祝日、祝前日は以下の通りです。<br>
            ・祝日：<%cwStr(agstrTblData(P_CON_COL_LABEL_TARGET_HOLIDAYS,0))%><br>
            ・祝前日：<%cwStr(agstrTblData(P_CON_COL_LABEL_TARGET_BHOLIDAYS,0))%>
        </div>
<%      If CStr(apintBHolidayFlg) = "1" Then%>
            <div style="text-indent:-20px;padding-top:8px">
                ※対象期間内の休前日は以下の通りです。<br>
                ・休前日：<%cwStr(agstrTblData(P_CON_COL_LABEL_TARGET_KYUZENJITSU,0))%>
            </div>
<%      End If %>
    </div>
    </td>
    </tr>
 	</table>
<%
End If
%>
  </form>
<!-- 明細ﾃﾞｰﾀ存在時のみ、詳細分析ﾎﾞﾀﾝを表示する -->
<script Language="JavaScript">
<!--
    //詳細分析ﾎﾞﾀﾝを表示
    //asjSetImgBunsekiDisplay(1);
	
    // 選択されている店舗CDをfrmKensakuに移送
    frmKensaku.hidSelMeisaiKigyoCd.value = '<%=apstrSelKigyoCd_Meisai%>';
    frmKensaku.hidSelMeisaiTenpoCd.value = '<%=apstrSelTenpoCd_Meisai%>';
    // 検索条件Cookie保存
    asjSetCookieForPageMove();
    frmKensaku.hidBackflg.value = 0;
    -->
</script>

<%			
end sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTLM文作成
'*  引数　　　: apintError(IN):SQL_DATA_NONE･･･ﾃﾞｰﾀ無し・SQL_NG･･･ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.8.5 版数を001とする  by T.Yamamura
'*            : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************
	Dim xErrorMsg  'エラーメッセージ
	
	'エラー分別
	Select Case apintError
		Case P_CON_RESULT_CODE_DEFFERENCE_TARGET_TERM
			'「対象期間の設定が異なりますので合計は表示できません<br>同一条件になるように条件を絞って検索してください。」
			xErrorMsg = MSG_ERR018
        Case P_CON_RESULT_CODE_DEFFERENCE_PORTAL_SETTING
            '「ポータルの設定が異なりますので合計は表示できません<br>同一条件になるように条件を絞って検索してください。」
            xErrorMsg = MSG_ERR063
        Case P_CON_RESULT_CODE_DEFFERENCE_TARGET_TERM_AND_PORTAL_SETTING
            '「ポータルの設定と対象期間の設定が異なりますので合計は表示できません<br>同一条件になるように条件を絞って検索してください。」
            xErrorMsg = MSG_ERR064
		Case SQL_DATA_NONE
			xErrorMsg = MSG_INF007   'データ無し
        Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
			xErrorMsg = MSG_ERR001   '異常終了(リトライ可能)
        Case G_CON_RESULT_CODE_NG
            xErrorMsg = MSG_ERR057   '異常終了(リトライ不可)
	End Select


	'HTML作成
%>
<div id="divError" style="width:100%; min-height:200px; height: auto !important; height:200px;">
<table border="0" cellspacing="0" cellpadding="0" align="center" height="200px" width="100%">
	<tr valign="center">
		<td nowrap align="center">
			<span style="color: red; font-weight: bold;"><% = xErrorMsg %></span>
		</td>
	</tr>
</table>
</div>
	
<%
end sub
%>
<%
Sub asMakeKensakuInfoHTML()
'************************************************************************
'*  関数名　　: Sub asMakeKensakuInfoHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細HTML作成(検索条件表示部)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.8.5 版数を001とする  by T.Yamamura
'************************************************************************	
Dim xIdx
Dim xstrSelectBoxValue		'ｾﾚｸﾄﾎﾞｯｸｽの値(店舗CD,企業CDのｶﾝﾏ区切り)
Dim xstrDiv
Dim xKigyoTitle
Dim xHyoujiJun
Dim xHyoujiJouken

Dim xintGokeiFlg

	'個別JavaScript読み込み
	'Call asCreateJavascript_crw
	if Cstr(Session("Wk_ComType")) <> CON_TENPO Then
		If (apintScreenId = 1 Or apintScreenId = 2) Then
			If apstrDispKigyoNm <> "" Then
				xstrDiv = "width:770px;height:60px;"
			Else
				xstrDiv = "width:770px;height:40px;"
			End If
		else
			xstrDiv = "width:770px;height:40px;"
		end if
	else
		xstrDiv = "width:770px;height:20px;"
	end if
		xstrDiv = "width:770px;"

	Select Case request("HyoujiJun")
	Case "1"
		xHyoujiJun = "曜日順"
	Case "2"
		xHyoujiJun = "金額順"
	Case Else
		xHyoujiJun = "客数順"
	End	Select	
	
	select case request("HyoujiJoken")
	case "1"
		xHyoujiJouken = "純売上（税込）"
	case "2"
		xHyoujiJouken = "純売上（税抜）"
	case "3"
		xHyoujiJouken = "総売上（税込）"
	case else
		xHyoujiJouken = "総売上（税抜）"
	End	Select	
	
	xintGokeiFlg = 0
				
%>
<!-- 検索条件表示部 -->
	<div class="divMeisaiFrame">
		<table>
		  <tr>
			<td width="60px">対象日</td>
			<td>：&nbsp;&nbsp;</td>
<%
If (apblnFlgOutputSumKigyo = "False" Or apblnFlgOutputSumKigyo = False) And (apblnFlgOutputSumTenpo = "False" Or apblnFlgOutputSumTenpo = False) And Cstr(apstrSelKigyoCd_Meisai) & Cstr(apstrSelTenpoCd_Meisai) = "9999999999999" Then
%>
		    <td></td>
<%Else%>
		    <td><%=agstrTblData(P_CON_COL_TARGET_KIKAN,0)%></td>
<%End If%>
		    <td style="padding-left:30px;">表示順&nbsp;&nbsp;：&nbsp;&nbsp; <%=xHyoujiJun%></td>
		    <td style="padding-left:30px;">表示条件&nbsp;&nbsp;：&nbsp;&nbsp; <%=xHyoujiJouken%></td>
		  </tr>

<% 'ジー、ザーでログインした場合、企業名を表示する
	If (apintScreenId = 1 Or apintScreenId = 2) Then
		If Cstr(apintScreenId) = "1" Then
			xKigyoTitle = "企業名(R)"
		End If
		If Cstr(apintScreenId) = "2" Then
			xKigyoTitle = "企業名(E)"
		End If
%>
		<tr>
			<td width="60px"><%=xKigyoTitle%></td>
			<td>：&nbsp;&nbsp;</td>
			<td><%=apstrDispKigyoNm%></td>
		</tr>
<%
	End If
%>
		  
<% '店舗ログイン時は表示しない
	if Cint(apintTenpoKbn) = 1 Then 
	
%>
		  <tr>
			<td width="60px">店舗名</td>
			<td>：&nbsp;&nbsp;</td>
			<td>
			  <select name="selTenpoMeisai" class="sel_MeisaiTenpo" onchange="asjSelMeisaiTenpoChange(this.value)">
<%				for xIdx = 0 to ubound(apstrSelTenpoData, 2)
					xstrSelectBoxValue = apstrSelTenpoData(2, xIdx) & "," & apstrSelTenpoData(0, xIdx)
					If Cstr( right(("0000000" & apstrSelTenpoData(2, xIdx)),8) & right(("00000" & apstrSelTenpoData(0, xIdx)),5)) = "9999999999999" Then
%>
						<option value="<%=xstrSelectBoxValue%>"
						<%
						If Cstr(apstrSelTenpoData(0, xIdx)) = Cstr(apstrSelTenpoCd_Meisai) And Cstr(apstrSelTenpoData(2, xIdx)) = Cstr(apstrSelKigyoCd_Meisai) then  
						%>							
						selected
						<%End If%>								
						>★総合計★</option>
<%				
                    Else
%> 
						<option value="<%=xstrSelectBoxValue%>"
						<%
						If Cstr(apstrSelTenpoData(0, xIdx)) = Cstr(apstrSelTenpoCd_Meisai) And Cstr(apstrSelTenpoData(2, xIdx)) = Cstr(apstrSelKigyoCd_Meisai) then  
						%>							
						selected
						<%End If%>								
						><%=apstrSelTenpoData(1, xIdx)%></option>
<%
					End If
				next
%>
			  </select>
		    </td>
		  </tr>
<%  else %>
	<input type="hidden" name="selTenpoMeisai" value="<%=apstrselTenpoCd%>">
<%  end if %>
		</table>
	</div>
<%
End Sub
%>
<%
Function afGetKigyoNm(xKigyoCd)
'************************************************************************
'*  関数名　　: Function afGetKigyoNm() 
'*  版数　　　: 001
'*  機能概要　: 企業名取得(ｼﾞｰ・ｻﾞｰのみ)
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: Rev 11.8.2 新規作成 by T.Yamamura
'*            : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt
Dim xData()
Dim xResultCode

	'初期化
	afGetKigyoNm = false
	
    Set xParameterList = New ParameterList

	xSql = " SELECT 企業略称 FROM M_企業 with(nolock) WHERE CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)) = ? "
	Call xParameterList.AddNumeric(xKigyoCd, 8, 0)  '企業CD:Numeric(8, 0)

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xCnt, xData, "afGetKigyoNm(crw.asp)", SESSION("PROCID"), false)
	Select Case xResultCode
    Case SQL_SUCCESS
	case SQL_DATA_NONE
		apintError = SQL_DATA_NONE
		call asErrorHTML()
        Set xParameterList = Nothing
		exit function
    case Else
		If xResultCode <> SQL_NG Then
            apintError = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
		    apintError = G_CON_RESULT_CODE_NG
        End if
		call asErrorHTML()
        Set xParameterList = Nothing
		exit function
	end select
	
    Set xParameterList = Nothing

	apstrDispKigyoNm = xData(0,0)
	
	afGetKigyoNm = true
End Function
%>
<%
Function afJudgeGoukeiOutput()
'************************************************************************
'*  関数名　　　: Function afJudgeGoukeiOutput()
'*  機能概要　　: 総合計を出力するかの判断処理
'*  引数　　　　: 無し
'*  戻り値　　　: P_CON_RESULT_CODE_SAME_TARGET_TERM_AND_PORTAL_SETTING        (1) : 決算日もポータルの環境設定も異なっていない
'*              : P_CON_RESULT_CODE_DEFFERENCE_TARGET_TERM                    (11) : 決算日が異なる場合
'*              : P_CON_RESULT_CODE_DEFFERENCE_PORTAL_SETTING                 (12) : ポータルの設定が異なる場合
'*              : P_CON_RESULT_CODE_DEFFERENCE_TARGET_TERM_AND_PORTAL_SETTING (13) : 上記どちらも異なる場合
'*              : SQL_DATA_NONE                           (-100) : データ無し
'*              : G_CON_RESULT_CODE_NG_RETRY_POSSIBLE     (8888) : 異常終了(リトライ可能)
'*              : G_CON_RESULT_CODE_NG                    (9999) : 異常終了(リトライ不可)
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.8.2 新規作成 by T.Yamamura
'*              : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt
Dim xTemp()
Dim xKessanDayResult
Dim xPortalResult

    Set xParameterList = New ParameterList

	'決算月が年度をまたぐ場合は総合計出力しない
	xSql = ""
	xSql = xSql & " SELECT 作成日時,SESSIONID,ｻｰﾊﾞｰ名,99999999 AS 企業CD "
	xSql = xSql & " , 企業CDL,99999 AS 店舗CD,対象期間 "
	xSql = xSql & "   FROM SVA_曜日別予算実績表 WITH(NOLOCK) "
	xSql = xSql & "  WHERE 作成日時  = ? "
	xSql = xSql & "    AND SESSIONID = ? "
    xSql = xSql & "    AND ｻｰﾊﾞｰ名   = ? "
    Call xParameterList.AddVarchar(agstrSystemDate, 19)    'システム日付
    Call xParameterList.AddVarchar(agstrSessionID, 20)  'セッションID
    Call xParameterList.AddVarchar(agstrServerName, 20) 'サーバー名
	xSql = xSql & "  GROUP BY 作成日時,SESSIONID,ｻｰﾊﾞｰ名,企業CDL,対象期間 "

    xKessanDayResult = cfSelectArrayData_CPT(xSql, xParameterList, xCnt, xTemp, "afJudgeGoukeiOutput_kessanDay(crw.asp)", SESSION("PROCID"), false)
    Select Case xKessanDayResult
	case SQL_SUCCESS
        xKessanDayResult = xCnt
	Case SQL_DATA_NONE
        Set xParameterList = Nothing
        afJudgeGoukeiOutput = xKessanDayResult
        Exit Function
	case Else
        If xKessanDayResult <> SQL_NG Then
            xKessanDayResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            xKessanDayResult = G_CON_RESULT_CODE_NG
        End if
        Set xParameterList = Nothing
        afJudgeGoukeiOutput = xKessanDayResult
        Exit Function
	end select

    xParameterList.Clear()

    'ポータルの設定が異なる場合は総合計出力しない
	xSql = ""
	xSql = xSql & " SELECT 作成日時,SESSIONID,ｻｰﾊﾞｰ名,99999999 AS 企業CD, 企業CDL, 99999 AS 店舗CD "
    xSql = xSql & " , 祝日売上分析曜日区分ラベル,祝前日売上分析曜日区分ラベル,祝日かつ祝前日取扱区分ラベル "
	xSql = xSql & "   FROM SVA_曜日別予算実績表 WITH(NOLOCK) "
	xSql = xSql & "  WHERE 作成日時  = ? "
	xSql = xSql & "    AND SESSIONID = ? "
    xSql = xSql & "    AND ｻｰﾊﾞｰ名   = ? "
    Call xParameterList.AddVarchar(agstrSystemDate, 19)    'システム日付
    Call xParameterList.AddVarchar(agstrSessionID, 20)  'セッションID
    Call xParameterList.AddVarchar(agstrServerName, 20) 'サーバー名
	xSql = xSql & " GROUP BY 作成日時,SESSIONID,ｻｰﾊﾞｰ名,企業CDL"
    xSql = xSql & " , 祝日売上分析曜日区分ラベル,祝前日売上分析曜日区分ラベル,祝日かつ祝前日取扱区分ラベル "

    xPortalResult = cfSelectArrayData_CPT(xSql, xParameterList, xCnt, xTemp, "afJudgeGoukeiOutput_portalSetiing(crw.asp)", SESSION("PROCID"), false)
    Select Case xPortalResult
	case SQL_SUCCESS
         xPortalResult = xCnt
	Case SQL_DATA_NONE
        Set xParameterList = Nothing
        afJudgeGoukeiOutput = xPortalResult
        Exit Function
	Case Else
        If xPortalResult <> SQL_NG Then
            xPortalResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            xPortalResult = G_CON_RESULT_CODE_NG
        End if
        Set xParameterList = Nothing
        afJudgeGoukeiOutput = xPortalResult
        Exit Function
	end select

    Set xParameterList = Nothing

    If xKessanDayResult <> 1 And xPortalResult <> 1 Then
        '決算日もポータルの設定も異なっている
        afJudgeGoukeiOutput = P_CON_RESULT_CODE_DEFFERENCE_TARGET_TERM_AND_PORTAL_SETTING
    ElseIf xKessanDayResult <> 1 Then
        '決算日が異なっている
	    afJudgeGoukeiOutput = P_CON_RESULT_CODE_DEFFERENCE_TARGET_TERM
    ElseIf xPortalResult <> 1 Then
        'ポータルの設定が異なっている
        afJudgeGoukeiOutput = P_CON_RESULT_CODE_DEFFERENCE_PORTAL_SETTING
    Else
        '決算日もポータルの設定も異なっていない
        afJudgeGoukeiOutput = P_CON_RESULT_CODE_SAME_TARGET_TERM_AND_PORTAL_SETTING
    End If
End Function
%>
<%
Function afGetTenpoData()
'************************************************************************
'*  関数名　　: Function afGetTenpoData() 
'*  版数　　　: 001
'*  機能概要　: 店舗セレクトボックス内容を取得する
'*  引数　　　: 
'*  戻り値　　: True:成功
'*  　　　　　: False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.8.5 版数を001とする  by T.Yamamura
'*            : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************
	Dim xSql
    Dim xParameterList
	Dim xResultCode

	afGetTenpoData = false

    Set xParameterList = New ParameterList

	'SQL作成
	xSql = " SELECT 店舗CD, 店舗名称,企業CD "
	xSql = xSql & "     , case when 企業CD = ? then 0 else 企業CD end as SORT企業CD "
    Call xParameterList.AddNumeric(aglngKigyoCd, 8, 0)  '企業CD:Numeric(8, 0)
	xSql = xSql & " FROM SVA_曜日別予算実績表 WITH(NOLOCK) "
	xSql = xSql & " where 作成日時 = ? "
	xSql = xSql & " and SESSIONID = ? "
    xSql = xSql & " and ｻｰﾊﾞｰ名 = ? "
    Call xParameterList.AddVarchar(agstrSystemDate, 19)    'システム日付
    Call xParameterList.AddVarchar(agstrSessionID, 20)  'セッションID
    Call xParameterList.AddVarchar(agstrServerName, 20) 'サーバー名

	'------------------------------------------------------
	'	出力内容
	'------------------------------------------------------
	select case apintMeisai
	case "0"
		'店舗明細
		xSql = xSql & " AND 店舗CD <> 99999 "  	
	case "1"
		'総合計
		xSql = xSql & " AND 店舗CD = 99999 "  	
		xSql = xSql & " AND 企業CD = 99999999 "
	case "2"
	end select
	If (apblnFlgOutputSumKigyo = "False" Or apblnFlgOutputSumKigyo = False) And (apblnFlgOutputSumTenpo = "False" Or apblnFlgOutputSumTenpo = False) And Cstr(apintMeisai) = "2" Then

		xSql = xSql & " UNION "
		xSql = xSql & " SELECT '99999' AS 店舗CD, ' ' AS 店舗名称, '99999999' AS 企業CD "
		xSql = xSql & " , '99999999' as SORT企業CD "
		xSql = xSql & " FROM SVA_曜日別予算実績表 WITH(NOLOCK) "
	End If
		xSql = xSql & " GROUP BY 店舗CD,店舗名称,企業CD "
		xSql = xSql & " ORDER BY "
		xSql = xSql & "       SORT企業CD "
		xSql = xSql & "     , 店舗CD "

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apintSelTenpoCnt, apstrSelTenpoData, "afGetTenpoData(crw.asp)", SESSION("PROCID"), false)
    Select Case xResultCode
	case SQL_SUCCESS
    Case SQL_DATA_NONE
    '検索ﾃﾞｰﾀ無し
		apintError = SQL_DATA_NONE
        Set xParameterList = Nothing
		exit function
	case Else
        If xResultCode <> SQL_NG Then
            apintError = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
		    apintError = G_CON_RESULT_CODE_NG
        End if
        Set xParameterList = Nothing
    	exit function
	end select

    Set xParameterList = Nothing

	afGetTenpoData = true

end function
%>

<%
function afMkWkTbl(apintGoukeiFLG,apstrSysDate)
'************************************************************************
'*  関数名　　: function afMkWkTbl() 
'*  版数　　　: 001
'*  機能概要　: WKﾃｰﾌﾞﾙ作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.8.5 版数を001とする  by T.Yamamura
'*            : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************
dim xstrZenMm
dim xstrZenDd

Dim xstrSort               '出力順

	afMkWkTbl = false

	apstrSelTenpo	= replace(Request("selTenpo")," ","")

	'対象期間
	apstrDate = Request("Taisyo_Year") & "年" & Request("Taisyo_Month") & "月度   "
	apstrDate = apstrDate & left(apstrDateF,4) & "年" & mid(apstrDateF,6,2) & "月" & right(apstrDateF,2) & "日 ～ "
	apstrDate = apstrDate & left(apstrDateT,4) & "年" & mid(apstrDateT,6,2) & "月" & right(apstrDateT,2) & "日"

	'出力順
	select case agintSort
	case 1
		xstrSort = "曜日順    "
	case 2
		xstrSort = "金額順    "
	case 3
		xstrSort = "客数順    "
	end select

	'前年対象日From
		if datepart("m",dateadd("yyyy",-1,apstrDateF)) < 10 then
			xstrZenMm = "0" + cstr(datepart("m",dateadd("yyyy",-1,apstrDateF)))
		else
			xstrZenMm = cstr(datepart("m",dateadd("yyyy",-1,apstrDateF)))
		end if
		if datepart("d",dateadd("yyyy",-1,apstrDateF)) < 10 then
			xstrZenDd = "0" + cstr(datepart("d",dateadd("yyyy",-1,apstrDateF)))
		else
			xstrZenDd = cstr(datepart("d",dateadd("yyyy",-1,apstrDateF)))
		end if
		apstrDateF_Zen = cstr(datepart("yyyy",dateadd("yyyy",-1,apstrDateF))) + "/" + xstrZenMm + "/" + xstrZenDd
	'前年対象日To
		if datepart("m",dateadd("yyyy",-1,apstrDateT)) < 10 then
			xstrZenMm = "0" + cstr(datepart("m",dateadd("yyyy",-1,apstrDateT)))
		else
			xstrZenMm = cstr(datepart("m",dateadd("yyyy",-1,apstrDateT)))
		end if
		if datepart("d",dateadd("yyyy",-1,apstrDateT)) < 10 then
			xstrZenDd = "0" + cstr(datepart("d",dateadd("yyyy",-1,apstrDateT)))
		else
			xstrZenDd = cstr(datepart("d",dateadd("yyyy",-1,apstrDateT)))
		end if
		apstrDateT_Zen = cstr(datepart("yyyy",dateadd("yyyy",-1,apstrDateT))) + "/" + xstrZenMm + "/" + xstrZenDd

    'ポータルの設定値を取得
    If Not afGetSettingHolidaysKubun() Then
        Exit Function
    End If

    '祝日、祝前日、休前日を取得
    If Not afGetTaishoKikanHolidayInfo() Then
        Exit Function
    End If

	'ワークデータ作成
	If (afInsertWkData = False) Then
		Exit function
	End If
		
	afMkWkTbl = true
	
end function

Function afGetSettingHolidaysKubun()
'************************************************************************
'*  関数名　　: function afGetSettingHolidaysKubun() 
'*  機能概要　: 祝日売上分析曜日区分、祝前日売上分析曜日区分、祝日かつ祝前日取扱区分、祝日かつ祝前日売上分析曜日区分を取得する
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************
Dim xSql
Dim xCnt
Dim xResultCode
Dim xParameterList
Dim xArr()
    
	afGetSettingHolidaysKubun = False

    Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " SELECT "
    xSql = xSql & "    ISNULL(M_環境設定.祝日売上分析曜日区分, 0) "
    xSql = xSql & "   ,ISNULL(M_環境設定.祝前日売上分析曜日区分, 0) "
    xSql = xSql & "   ,ISNULL(M_環境設定.祝日かつ祝前日取扱区分, 1) "
	xSql = xSql & "   ,ISNULL(M_環境設定.祝日かつ祝前日売上分析曜日区分, 0) "
    xSql = xSql & " FROM M_環境設定_売上_基本設定 AS M_環境設定 WITH(NOLOCK) "
	xSql = xSql & " WHERE M_環境設定.企業CD = ? "
    Call xParameterList.AddNumeric(apstrKigyoCdLoop, 8, 0)  '企業CD:Numeric(8, 0)

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xCnt, xArr, "afGetSettingHolidaysKubun(crw.asp)", SESSION("PROCID"), false)
    Select Case xResultCode
    Case SQL_SUCCESS
        aplngHolidaysYoubiKubun  = cfTryCLng(xArr(0,0), 0)              '祝日売上分析曜日区分
        aplngBHolidaysYoubiKubun = cfTryCLng(xArr(1,0), 0)              '祝前日売上分析曜日区分
        aplngHolidaysAndBHolidaysHandleKubun = cfTryCLng(xArr(2,0), 1)  '祝日かつ祝前日取扱区分  
        aplngHolidaysAndBHolidaysYoubiKubun = cfTryCLng(xArr(3,0), 0)   '祝日かつ祝前日売上分析曜日区分
    Case SQL_DATA_NONE
        aplngHolidaysYoubiKubun  = 0                
        aplngBHolidaysYoubiKubun = 0               
        aplngHolidaysAndBHolidaysHandleKubun = 1    
        aplngHolidaysAndBHolidaysYoubiKubun = 0     
    Case Else
        'SQL_NG
        If xResultCode <> SQL_NG Then
            apintError = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
		    apintError = G_CON_RESULT_CODE_NG
        End if
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    'ラベルの生成
    apstrHolidaysYoubiKubunLabel  = afGetHolidaysKubunLabel(aplngHolidaysYoubiKubun)  '祝日売上分析曜日区分ラベル
    apstrBHolidaysYoubiKubunLabel = afGetHolidaysKubunLabel(aplngBHolidaysYoubiKubun) '祝前日売上分析曜日区分ラベル

    If aplngHolidaysAndBHolidaysHandleKubun = P_CON_HANDLE_KUBUN_BHOLIDAY Then
        apstrHolidaysAndBHolidaysHandleKubunLabel = "祝前日として扱う"                '祝日かつ祝前日取扱区分ラベル
    Else
        apstrHolidaysAndBHolidaysHandleKubunLabel = "祝日として扱う"
    End If

	afGetSettingHolidaysKubun = True

End function


Function afGetHolidaysKubunLabel(ByVal vYoubiKubun)
'************************************************************************
'*  関数名　　: Function afGetHolidaysKubunLabel() 
'*  機能概要　: ポータルの設定を指定文言に変更する
'*  引数　　　: ByVal vYoubiKubun      : 曜日区分
'*  備考　　　: 
'*  更新履歴　: Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************

    Select case vYoubiKubun
    case "1","2","3","4","5","6","7"
        afGetHolidaysKubunLabel = WeekDayName(vYoubiKubun, True) & "曜日として扱う"
    case else
        afGetHolidaysKubunLabel = "考慮しない（該当日付の曜日として扱う）"
    End Select

End Function


Function afGetTaishoKikanHolidayInfo()
'************************************************************************
'*  関数名　　: function afGetTaishoKikanHolidayInfo() 
'*  機能概要　: 対象期間の祝日、祝前日、休前日を取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************
Dim xSql
Dim xCnt
Dim xResultCode
Dim xParameterList
Dim xArr()

	afGetTaishoKikanHolidayInfo = False

    Set xParameterList = New ParameterList

    '--------------------------
    '  祝日取得
    '--------------------------
	xSql = ""
	xSql = xSql & " SELECT "
    xSql = xSql & "    Z.年月日 "
	xSql = xSql & " FROM Z_年月日 AS Z WITH(NOLOCK) "
	xSql = xSql & " WHERE Z.年月日 >= ? "
    xSql = xSql & " AND Z.年月日 <= ? "
    Call xParameterList.AddVarchar(apstrDateF, 19)    '期間FROM
    Call xParameterList.AddVarchar(apstrDateT, 19)    '期間TO
    If aplngHolidaysAndBHolidaysHandleKubun = P_CON_HANDLE_KUBUN_BHOLIDAY Then
        xSql = xSql & " AND Z.祝日祝前日区分 = 1 "
    Else
        xSql = xSql & " AND Z.祝日祝前日区分 IN (1, 3) "
    End If

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xCnt, xArr, "afGetTaishoKikanHolidayInfo:祝日(crw.asp)", SESSION("PROCID"), false)
    Select Case xResultCode
    Case SQL_SUCCESS
        
        Call asSetHolidaysCommaText(xCnt, xArr, apstrHolidaysLabel)

    Case SQL_DATA_NONE
        apstrHolidaysLabel = "無し"     '対象日無し
    Case Else
        'SQL_NG 
        If xResultCode <> SQL_NG Then
            apintError = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
		    apintError = G_CON_RESULT_CODE_NG
        End if
        Set xParameterList = Nothing
        Exit Function
    End Select

    xParameterList.Clear()

    '--------------------------
    '  祝前日取得
    '--------------------------

	xSql = ""
	xSql = xSql & " SELECT "
    xSql = xSql & "    Z.年月日 "
	xSql = xSql & " FROM Z_年月日 AS Z WITH(NOLOCK) "
	xSql = xSql & " WHERE Z.年月日 >= ? "
    xSql = xSql & " AND Z.年月日 <= ? "
    Call xParameterList.AddVarchar(apstrDateF, 19)    '期間FROM
    Call xParameterList.AddVarchar(apstrDateT, 19)    '期間TO
    If aplngHolidaysAndBHolidaysHandleKubun = P_CON_HANDLE_KUBUN_BHOLIDAY Then
        xSql = xSql & " AND Z.祝日祝前日区分 IN (2, 3) "
    Else
        xSql = xSql & " AND Z.祝日祝前日区分 = 2 "
    End If
     
	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xCnt, xArr, "afGetTaishoKikanHolidayInfo:祝前日(crw.asp)", SESSION("PROCID"), false)
    Select Case xResultCode
    Case SQL_SUCCESS
        
        Call asSetHolidaysCommaText(xCnt, xArr, apstrBHolidaysLabel)

    Case SQL_DATA_NONE
        apstrBHolidaysLabel = "無し"     '対象日無し
    Case Else
        'SQL_NG  
        If xResultCode <> SQL_NG Then
            apintError = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
		    apintError = G_CON_RESULT_CODE_NG
        End if
        Set xParameterList = Nothing
        Exit Function
    End Select

    xParameterList.Clear()

    If apintBHolidayFlg = 1 Then
    '--------------------------
    '  休前日取得
    '--------------------------

	    xSql = ""
	    xSql = xSql & " SELECT "
        xSql = xSql & "    Z.年月日 "
	    xSql = xSql & " FROM Z_年月日 AS Z WITH(NOLOCK) "
	    xSql = xSql & " WHERE Z.年月日 >= ? "
        xSql = xSql & " AND Z.年月日 <= ? "
        Call xParameterList.AddVarchar(apstrDateF, 19)    '期間FROM
        Call xParameterList.AddVarchar(apstrDateT, 19)    '期間TO
        xSql = xSql & " AND Z.休日前区分 IN (1, 3)"
        If aplngHolidaysAndBHolidaysHandleKubun = P_CON_HANDLE_KUBUN_BHOLIDAY Then
            xSql = xSql & " AND Z.祝日祝前日区分 <> 1 "
        Else 
            xSql = xSql & " AND Z.祝日祝前日区分 NOT IN (1, 3) "
        End If

	    'SQL実行
        xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xCnt, xArr, "afGetTaishoKikanHolidayInfo:休前日(crw.asp)", SESSION("PROCID"), false)
        Select Case xResultCode
        Case SQL_SUCCESS
        
            Call asSetHolidaysCommaText(xCnt, xArr, apstrKyuzenjitsuLabel)

        Case SQL_DATA_NONE
            apstrKyuzenjitsuLabel = "無し"     '対象日無し
        Case Else
            'SQL_NG
            If xResultCode <> SQL_NG Then
                apintError = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
		        apintError = G_CON_RESULT_CODE_NG
            End if
            Set xParameterList = Nothing
            Exit Function
        End Select
    End If

    Set xParameterList = Nothing

	afGetTaishoKikanHolidayInfo = True

End Function

Sub asSetHolidaysCommaText(ByVal vCnt, ByVal vArr(), ByRef rHoliday)
'************************************************************************
'*  関数名　　: sub asSetHolidaysCommaText() 
'*  機能概要　: 祝日、祝前日、休前日をカンマ区切り、月毎で編集([ 〇,〇日 ] [ 〇月〇,〇/〇月〇,〇,〇日 ])
'*  引数　　　: ByVal vCnt      : データ数(IN)
'*            : ByVal vArr()    : 休日データの配列(IN)
'*            : ByRef rHoliday  : 休日(祝日, 祝前日, 休前日)(OUT)
'*  備考　　　: 
'*  更新履歴　: Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************
Dim xIdx
Dim xYear
Dim xMonth
Dim xDay
Dim xTempMonth

    rHoliday = ""
    
    '対象日無し
    If vCnt = 0 Then Exit Sub
	
	'決算日 <> 月末
    If agstrKessanD <> 99 Then
    	'該当月
    	Call csConvertDateToYMD(vArr(0, 0), xYear, xMonth, xDay)
        xTempMonth = xMonth
        rHoliday = rHoliday & CLng(xMonth) & "月"
    	For xIdx = 0 To vCnt - 1
    		Call csConvertDateToYMD(vArr(0, xIdx), xYear, xMonth, xDay)
    		If xTempMonth <> xMonth Then
    			'次月を結合
    			rHoliday = rHoliday & "/" & CLng(xMonth) & "月"
                xTempMonth = xMonth
    		ElseIf xIdx <> 0 Then
    			rHoliday = rHoliday & ","
    		End If
    		'日を結合
    		rHoliday = rHoliday & CLng(xDay)
    	Next
    Else
        '決算日 = 月末
		For xIdx = 0 To vCnt - 1
			Call csConvertDateToYMD(vArr(0, xIdx), xYear, xMonth, xDay)
			If xIdx <> 0 Then
				rHoliday = rHoliday & ","
			End If
            rHoliday = rHoliday & CLng(xDay)
		Next
    End If
	
	rHoliday = rHoliday & "日"
    
End Sub


Function afInsertWkData()
'************************************************************************
'*  関数名　　: function afInsertWkData() 
'*  版数　　　: 001
'*  機能概要　: WKデータ作成
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.8.5 版数を001とする  by T.Yamamura
'*            : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************
	Dim xSql
    Dim xSummmaryYoubiKubunSql
    Dim xParameterList
    Dim xResultCnt
    Dim xResultCode
	Dim xIdx
	Dim xJdx
	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoDisp_R
	Dim xstrItemTenpoNM
	Dim xlngJskTenpoCnt
	Dim xarrJskTenpoTbl()
	
	Dim xWHERE
	Dim xWHERE_YOSAN
	Dim xWHERE_ZEN

	Dim xintTempDateCnt
	Dim xUriage			'表示金額(1:純売上 2:総売上)
	
    Dim xYoubiKubun

	afInsertWkData = False

	'----------------------------------------------
	'　表示する金額を設定
	'----------------------------------------------
'売上区分判定
'	If apintUriage = "2" Then
'		xUriage = "総売上"
'	Else
'		xUriage = "純売上"
'	End If

	Select Case apintUriage
		Case 1
			xUriage = " A_日別売上F.純売上 + A_日別売上F.消費税 "
		Case 2
			xUriage = " A_日別売上F.純売上 "
		Case 3
			xUriage = " A_日別売上F.総売上 + A_日別売上F.消費税+ A_日別売上F.値割引税 "
		Case else
			xUriage = " A_日別売上F.総売上 "
	End Select

	
	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(aglngKigyoCd, aplngTenpoCd, apstrKigyoKbn, "WK_TBL", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, false) Then
		'エラー
		apintError = SQL_NG
		Call csOutputLogTxt(err.number, "afGetData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error", SESSION("PROCID"))
		Exit Function
	End If
	
	'----------------------------------------------
	'　対象期間に実績/予算データを持つ店舗CDを取得
	'　　※ 同時に帳票表示名称も取得
	'----------------------------------------------
	xSql = ""
	xSql = xSql & " SELECT WK_TBL.企業CD "
	xSql = xSql & "     , " & xstrItemKigyoCD_L   & " AS 企業CDL "
	xSql = xSql & "     , " & xstrItemKigyoNM_L   & " AS 企業名称L "
	xSql = xSql & "     , WK_TBL.店舗CD "
	xSql = xSql & "     , " & xstrItemTenpoNM     & " AS 店舗名称 "
	xSql = xSql & "     , " & xstrItemKigyoDisp_R & " AS 企業名称R "
	xSql = xSql & "  FROM (SELECT DISTINCT"
	xSql = xSql & "               A_日別売上F.企業CD "
	xSql = xSql & "             , A_日別売上F.店舗CD "
	xSql = xSql & "          FROM " & cfGetJissekiDataSubQuery("A_日別売上F",agintYear-4,agintYear+1,apintScreenId,aglngKigyoCd,apstrUserID,9,apstrselKigyoCd,apstrselTenpoCd,"",false)
	xSql = xSql & "         WHERE A_日別売上F.企業CD =   " & apstrKigyoCdLoop
	xSql = xSql & "           AND A_日別売上F.店舗CD IN (" & apstrTenpoCdCSVLoop & ") "
	xSql = xSql & "           AND A_日別売上F.売上日 >= '" & apstrDateF & "' "
	xSql = xSql & "           AND A_日別売上F.売上日 <= '" & apstrDateT & "' "
	xSql = xSql & "         UNION "
	xSql = xSql & "        SELECT DISTINCT "
	xSql = xSql & "               A_日別売上予算F.企業CD "
	xSql = xSql & "             , A_日別売上予算F.店舗CD "
	xSql = xSql & "          FROM " & cfGetJissekiDataSubQuery("A_日別売上予算F",agintYear-4,agintYear+1,apintScreenId,aglngKigyoCd,apstrUserID,9,apstrselKigyoCd,apstrselTenpoCd,"",false)
	xSql = xSql & "         WHERE A_日別売上予算F.企業CD =   " & apstrKigyoCdLoop
	xSql = xSql & "           AND A_日別売上予算F.店舗CD IN (" & apstrTenpoCdCSVLoop & ") "
	xSql = xSql & "           AND A_日別売上予算F.売上日 >= '" & apstrDateF & "' "
	xSql = xSql & "           AND A_日別売上予算F.売上日 <= '" & apstrDateT & "' "
	xSql = xSql & "         UNION "
	xSql = xSql & "        SELECT DISTINCT "
	xSql = xSql & "               A_日別売上F.企業CD "
	xSql = xSql & "             , A_日別売上F.店舗CD "
	xSql = xSql & "          FROM " & cfGetJissekiDataSubQuery("A_日別売上F",agintYear-4,agintYear+1,apintScreenId,aglngKigyoCd,apstrUserID,9,apstrselKigyoCd,apstrselTenpoCd,"",false)
	xSql = xSql & "         WHERE A_日別売上F.企業CD =   " & apstrKigyoCdLoop
	xSql = xSql & "           AND A_日別売上F.店舗CD IN (" & apstrTenpoCdCSVLoop & ") "
	xSql = xSql & "           AND A_日別売上F.売上日 >= '" & apstrDateF_Zen & "' "
	xSql = xSql & "           AND A_日別売上F.売上日 <= '" & apstrDateT_Zen & "' "
	xSql = xSql & "       ) WK_TBL "
	xSql = xSql & xstrJoinSql

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xlngJskTenpoCnt, xarrJskTenpoTbl, "afInsertWkData(crw.asp)", SESSION("PROCID"), false)
	Select Case xResultCode
    Case SQL_SUCCESS
	Case SQL_DATA_NONE
	    '実績データ無し
		afInsertWkData = True
		Exit Function
    Case Else
		'エラー
	    If xResultCode <> SQL_NG Then
            apintError = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
		    apintError = G_CON_RESULT_CODE_NG
        End if
		Exit Function
	End Select

    Set xParameterList = New ParameterList

	xintTempDateCnt = 6

	'WKテーブルに曜日区分(1-7)をデフォルトで格納   
	For xIdx = 0 To xintTempDateCnt
		
		'実績を持つ店舗分、日付データを作成
		For xJdx = 0 To UBound(xarrJskTenpoTbl, 2)
			'SQL作成
			xSql = ""
			xSql = xSql & " INSERT INTO SVA_曜日別予算実績表 "
			xSql = xSql & "     ( 作成日時 "
			xSql = xSql & "     , SESSIONID " 
			xSql = xSql & "     , ｻｰﾊﾞｰ名 " 
            xSql = xSql & "     , 企業CD "
			xSql = xSql & "     , 企業CDL "
			xSql = xSql & "     , 企業名称L "
			xSql = xSql & "     , 店舗CD "
			xSql = xSql & "     , 店舗名称 "
			xSql = xSql & "     , 企業名称R "
			xSql = xSql & "     , 休日ﾌﾗｸﾞ "
			xSql = xSql & "     , 曜日区分 "
			xSql = xSql & "     , 対象期間 "
            xSql = xSql & "     , 祝日売上分析曜日区分ラベル "
            xSql = xSql & "     , 祝前日売上分析曜日区分ラベル "
            xSql = xSql & "     , 祝日かつ祝前日取扱区分ラベル "
            xSql = xSql & "     , 対象期間内祝日ラベル "
            xSql = xSql & "     , 対象期間内祝前日ラベル "
            If apintBHolidayFlg = 1 Then
                xSql = xSql & "     , 対象期間内休前日ラベル "
            End If
			xSql = xSql & " ) VALUES ( "
            xSql = xSql & "       ? "
			xSql = xSql & "     , ? "
            xSql = xSql & "     , ? "
            xSql = xSql & "     , ? "
            Call xParameterList.AddVarchar(agstrSystemDate, 19)             'システム日付
            Call xParameterList.AddVarchar(agstrSessionID, 20)              'セッションID
            Call xParameterList.AddVarchar(agstrServerName, 20)             'サーバー名
			Call xParameterList.AddNumeric(xarrJskTenpoTbl(0, xJdx), 8, 0)  '企業CD:Numeric(8, 0)
			If (xarrJskTenpoTbl(1, xJdx) <> "") Then
				xSql = xSql & " , ? "
				xSql = xSql & " , ? "
                Call xParameterList.AddNumeric(xarrJskTenpoTbl(1, xJdx), 8, 0) '企業CDL:Numeric(8, 0)
                Call xParameterList.AddVarchar(xarrJskTenpoTbl(2, xJdx), 50)   '企業名称L
			Else
				xSql = xSql & " , NULL "
				xSql = xSql & " , NULL "
			End If
			xSql = xSql & "     , ? "
			xSql = xSql & "     , ? "
            Call xParameterList.AddNumeric(xarrJskTenpoTbl(3, xJdx), 5, 0)     '店舗CD:Numeric(5, 0)
            Call xParameterList.AddVarchar(xarrJskTenpoTbl(4, xJdx), 100)      '店舗名称
			If (xarrJskTenpoTbl(5, xJdx) <> "") Then
				xSql = xSql & " , ? "
                Call xParameterList.AddVarchar(xarrJskTenpoTbl(5, xJdx), 100)  '企業名称R
			Else
				xSql = xSql & " , NULL "
			End If
			xSql = xSql & "     , 0 "
			xSql = xSql & "     , ? "
			xSql = xSql & "     , ? "
    		xSql = xSql & "     , ? "
    		xSql = xSql & "     , ? "
            xSql = xSql & "     , ? "
            xSql = xSql & "     , ? "
    		xSql = xSql & "     , ? "
            Call xParameterList.AddNumeric(xIdx + 1, 1, 0)                                  '曜日区分:Numeric(1, 0)
            Call xParameterList.AddVarchar(apstrDate, 100)                                  '対象期間
            Call xParameterList.AddVarchar(apstrHolidaysYoubiKubunLabel, 50)                '祝日売上分析曜日区分ラベル
            Call xParameterList.AddVarchar(apstrBHolidaysYoubiKubunLabel, 50)               '祝前日売上分析曜日区分ラベル
            Call xParameterList.AddVarchar(apstrHolidaysAndBHolidaysHandleKubunLabel, 50)   '祝日かつ祝前日取扱区分ラベル
            Call xParameterList.AddVarchar(apstrHolidaysLabel, 100)                         '対象期間内祝日ラベル
            Call xParameterList.AddVarchar(apstrBHolidaysLabel, 100)                        '対象期間内祝前日ラベル
            If apintBHolidayFlg = 1 Then
    		    xSql = xSql & " , ? "
                Call xParameterList.AddVarchar(apstrKyuzenjitsuLabel, 100)                  '対象期間内休前日ラベル
            End If
			xSql = xSql & " ) "

		    'SQL実行
            xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xResultCnt, "afInsWork:曜日区分(1-7)(crw.asp)", SESSION("PROCID"), False)
            Select Case xResultCode
            Case SQL_SUCCESS
            Case Else
		        'SQLエラー
		        If xResultCode <> SQL_NG Then
                    apintError = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                Else
		            apintError = G_CON_RESULT_CODE_NG
                End if
                Set xParameterList = Nothing
		        Exit Function
	        End Select

            xParameterList.Clear()
		Next
	Next
	
	IF apintBHolidayFlg = 0 THEN 
		xintTempDateCnt = 3 
	ELSE 
		xintTempDateCnt = 4 
	END IF

	'WKテーブルに曜日区分(休日区分)をデフォルトで格納   
	For xIdx = 0 To xintTempDateCnt
		
        If xIdx = 4 Then
            xYoubiKubun = 9
        Else
            xYoubiKubun = xIdx
        End If

		'実績を持つ店舗分、データを作成
		For xJdx = 0 To UBound(xarrJskTenpoTbl, 2)
			'SQL作成
			xSql = ""
			xSql = xSql & " INSERT INTO SVA_曜日別予算実績表 "
			xSql = xSql & "     ( 作成日時 "
			xSql = xSql & "     , SESSIONID " 
			xSql = xSql & "     , ｻｰﾊﾞｰ名 " 
			xSql = xSql & "     , 企業CD "
			xSql = xSql & "     , 企業CDL "
			xSql = xSql & "     , 企業名称L "
			xSql = xSql & "     , 店舗CD "
			xSql = xSql & "     , 店舗名称 "
			xSql = xSql & "     , 企業名称R "
			xSql = xSql & "     , 休日ﾌﾗｸﾞ "
			xSql = xSql & "     , 曜日区分 "
			xSql = xSql & "     , 対象期間 "
            xSql = xSql & "     , 祝日売上分析曜日区分ラベル "
            xSql = xSql & "     , 祝前日売上分析曜日区分ラベル "
            xSql = xSql & "     , 祝日かつ祝前日取扱区分ラベル "
            xSql = xSql & "     , 対象期間内祝日ラベル "
            xSql = xSql & "     , 対象期間内祝前日ラベル "
            If apintBHolidayFlg = 1 Then
                xSql = xSql & "     , 対象期間内休前日ラベル "
            End If
			xSql = xSql & " ) VALUES ( "
            xSql = xSql & "       ? "
			xSql = xSql & "     , ? "
            xSql = xSql & "     , ? "
            xSql = xSql & "     , ? "
            Call xParameterList.AddVarchar(agstrSystemDate, 19)             'システム日付
            Call xParameterList.AddVarchar(agstrSessionID, 20)              'セッションID
            Call xParameterList.AddVarchar(agstrServerName, 20)             'サーバー名
			Call xParameterList.AddNumeric(xarrJskTenpoTbl(0, xJdx), 8, 0)  '企業CD:Numeric(8, 0)
			If (xarrJskTenpoTbl(1, xJdx) <> "") Then
    		    xSql = xSql & " , ? "
				xSql = xSql & " , ? "
                Call xParameterList.AddNumeric(xarrJskTenpoTbl(1, xJdx), 8, 0) '企業CDL:Numeric(8, 0)
                Call xParameterList.AddVarchar(xarrJskTenpoTbl(2, xJdx), 50)   '企業名称L
			Else
				xSql = xSql & " , NULL "
				xSql = xSql & " , NULL "
			End If
    		xSql = xSql & "     , ? "
			xSql = xSql & "     , ? "
            Call xParameterList.AddNumeric(xarrJskTenpoTbl(3, xJdx), 5, 0)     '店舗CD:Numeric(5, 0)
            Call xParameterList.AddVarchar(xarrJskTenpoTbl(4, xJdx), 100)      '店舗名称
			If (xarrJskTenpoTbl(5, xJdx) <> "") Then
        		xSql = xSql & " , ? "
                Call xParameterList.AddVarchar(xarrJskTenpoTbl(5, xJdx), 100)  '企業名称R
			Else
				xSql = xSql & " , NULL "
			End If
			xSql = xSql & "     , 1 "   '休日ﾌﾗｸﾞ
			xSql = xSql & "     , ? "
            xSql = xSql & "     , ? "
        	xSql = xSql & "     , ? "
    		xSql = xSql & "     , ? "
            xSql = xSql & "     , ? "
            xSql = xSql & "     , ? "
    		xSql = xSql & "     , ? "
            Call xParameterList.AddNumeric(xYoubiKubun, 1, 0)                               '曜日区分:Numeric(1, 0)
            Call xParameterList.AddVarchar(apstrDate, 100)                                  '対象期間
            Call xParameterList.AddVarchar(apstrHolidaysYoubiKubunLabel, 50)                '祝日売上分析曜日区分ラベル
            Call xParameterList.AddVarchar(apstrBHolidaysYoubiKubunLabel, 50)               '祝前日売上分析曜日区分ラベル
            Call xParameterList.AddVarchar(apstrHolidaysAndBHolidaysHandleKubunLabel, 50)   '祝日かつ祝前日取扱区分ラベル
    		Call xParameterList.AddVarchar(apstrHolidaysLabel, 100)                         '対象期間内祝日ラベル
            Call xParameterList.AddVarchar(apstrBHolidaysLabel, 100)                        '対象期間内祝前日ラベル
            If apintBHolidayFlg = 1 Then
                xSql = xSql & " , ? "
                Call xParameterList.AddVarchar(apstrKyuzenjitsuLabel, 100)                  '対象期間内休前日ラベル
	        End If		
            xSql = xSql & " ) "

			'SQL実行
            xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xResultCnt, "afInsWork:曜日区分(休日区分)(crw.asp)", SESSION("PROCID"), False)
            Select Case xResultCode
            Case SQL_SUCCESS
            Case Else
		        'SQLエラー
		        If xResultCode <> SQL_NG Then
                    apintError = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                Else
		            apintError = G_CON_RESULT_CODE_NG
                End if
                Set xParameterList = Nothing
		        Exit Function
	        End Select

            xParameterList.Clear()

		Next
	Next		

    '曜日区分による集計 － Z_年月日の値と取得したポータルの値を基に判断する
    xSummmaryYoubiKubunSql = ""
    xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & " ,CASE Z.祝日祝前日区分 "    '0:祝日でも祝前日でもない 1：祝日 2：祝前日 3：祝日かつ祝前日
    xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & "  WHEN 0 THEN Z.曜日区分 "
    xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & "  WHEN 1 THEN "
    if aplngHolidaysYoubiKubun = 0 then
        '祝日売上分析曜日区分 = 0:考慮しない
    	xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & "          Z.曜日区分 "      
    else
        '祝日売上分析曜日区分 > 0
    	xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql &            aplngHolidaysYoubiKubun       
    end if
    xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & "  WHEN 2 THEN "
    if aplngBHolidaysYoubiKubun = 0 then
        '祝前日売上分析曜日区分 = 0:考慮しない
    	xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & "          Z.曜日区分 "      
    else
        '祝前日売上分析曜日区分 > 0
    	xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql &            aplngBHolidaysYoubiKubun
    end if
    xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & "  WHEN 3 THEN "
    if aplngHolidaysAndBHolidaysYoubiKubun = 0 then
        '祝日かつ祝前日売上分析曜日区分 = 0:考慮しない
    	xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & "          Z.曜日区分 "              
    else
        '祝日かつ祝前日売上分析曜日区分 > 0
    	xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql &            aplngHolidaysAndBHolidaysYoubiKubun
    end if
    xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & "  END "

	'----------------------------------------------
	'　実績/予算データを登録
	'----------------------------------------------
	xSql = ""
	xSql = xSql & " UPDATE SVA_曜日別予算実績表 "
	xSql = xSql & "   SET 予算客数  = IsNull(WK_実績.予算客数, 0) "
	xSql = xSql & "     , 予算金額  = IsNull(WK_実績.予算金額, 0) "
	xSql = xSql & "     , 予算営業日数  = IsNull(WK_実績.予算営業日数, 0) "
	xSql = xSql & "     , 実績客数  = IsNull(WK_実績.実績客数, 0) "
	xSql = xSql & "     , 実績金額  = IsNull(WK_実績.実績金額, 0) "
	xSql = xSql & "     , 実績営業日数  = IsNull(WK_実績.実績営業日数, 0) "
	xSql = xSql & "  FROM SVA_曜日別予算実績表 WITH(NOLOCK) "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT WK_TBL.企業CD "
	xSql = xSql & "             , WK_TBL.店舗CD "
	xSql = xSql & "             , WK_TBL.休日ﾌﾗｸﾞ "
	xSql = xSql & "             , WK_TBL.集計曜日区分 "
	xSql = xSql & "             , SUM(WK_TBL.予算客数) AS 予算客数 "
	xSql = xSql & "             , SUM(WK_TBL.予算金額) AS 予算金額 "
	xSql = xSql & "             , SUM(WK_TBL.予算営業日数) AS 予算営業日数 "
	xSql = xSql & "             , SUM(WK_TBL.実績客数) AS 実績客数 "
	xSql = xSql & "             , SUM(WK_TBL.実績金額) AS 実績金額 "
	xSql = xSql & "             , SUM(WK_TBL.実績営業日数) AS 実績営業日数 "
	xSql = xSql & "					FROM (SELECT "
	xSql = xSql & "				 	   A_日別売上F.企業CD "
	xSql = xSql & "				     , A_日別売上F.店舗CD "
	xSql = xSql & "					 , 0 AS 休日ﾌﾗｸﾞ "
    xSql = xSql & xSummmaryYoubiKubunSql & " AS 集計曜日区分 "
	xSql = xSql & "					 , 0 AS 予算客数 "
	xSql = xSql & "					 , 0 AS 予算金額 "
	xSql = xSql & "					 , 0 AS 予算営業日数 "
	xSql = xSql & "					 , sum(A_日別売上F.客数) AS 実績客数 "
	xSql = xSql & "					 , sum(" & xUriage & ") AS 実績金額 "
	xSql = xSql & "					 , sum(1) AS 実績営業日数 "
	xSql = xSql & "					FROM " & cfGetJissekiDataSubQuery("A_日別売上F",agintYear-4,agintYear+1,apintScreenId,aglngKigyoCd,apstrUserID,9,apstrselKigyoCd,apstrselTenpoCd,"",false)
	xSql = xSql & "                 INNER JOIN Z_年月日 AS Z with(nolock) ON A_日別売上F.売上日 = Z.年月日 "
	xSql = xSql & "                WHERE A_日別売上F.売上日 >= '" & apstrDateF & "' "
	xSql = xSql & "                  AND A_日別売上F.売上日 <= '" & apstrDateT & "' "
	xSql = xSql & "                GROUP BY "
	xSql = xSql & "					     A_日別売上F.企業CD "                
	xSql = xSql & "					   , A_日別売上F.店舗CD "					 
    xSql = xSql & xSummmaryYoubiKubunSql
	xSql = xSql & "                 UNION "
	xSql = xSql & "                SELECT A_日別売上予算F.企業CD "
	xSql = xSql & "                     , A_日別売上予算F.店舗CD "
	xSql = xSql & "					    , 0 AS 休日ﾌﾗｸﾞ "
    xSql = xSql & xSummmaryYoubiKubunSql & " AS 集計曜日区分 "
	xSql = xSql & "                     , sum(A_日別売上予算F.客数) AS 予算客数 "
	xSql = xSql & "                     , sum(A_日別売上予算F.金額) AS 予算金額 "
	xSql = xSql & "					    , sum(1) AS 予算営業日数 "
	xSql = xSql & "                     , 0 AS 実績客数 "
	xSql = xSql & "                     , 0 AS 実績金額 "
	xSql = xSql & "					    , 0 AS 実績営業日数 "
	xSql = xSql & "                  FROM " & cfGetJissekiDataSubQuery("A_日別売上予算F",agintYear-4,agintYear+1,apintScreenId,aglngKigyoCd,apstrUserID,9,apstrselKigyoCd,apstrselTenpoCd,"",false)
	xSql = xSql & "                 INNER JOIN Z_年月日 AS Z with(nolock) ON A_日別売上予算F.売上日 = Z.年月日 "
	xSql = xSql & "                 WHERE A_日別売上予算F.売上日 >= '" & apstrDateF & "' "
	xSql = xSql & "                   AND A_日別売上予算F.売上日 <= '" & apstrDateT & "' "
	xSql = xSql & "                GROUP BY"
	xSql = xSql & "					     A_日別売上予算F.企業CD "                
	xSql = xSql & "					   , A_日別売上予算F.店舗CD "				 
    xSql = xSql & xSummmaryYoubiKubunSql
	xSql = xSql & "               ) AS WK_TBL "
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               WK_TBL.企業CD "
	xSql = xSql & "             , WK_TBL.店舗CD "
	xSql = xSql & "             , WK_TBL.休日ﾌﾗｸﾞ "
	xSql = xSql & "             , WK_TBL.集計曜日区分 "
	xSql = xSql & "       ) WK_実績 "
	xSql = xSql & "    ON SVA_曜日別予算実績表.企業CD = WK_実績.企業CD "
	xSql = xSql & "   AND SVA_曜日別予算実績表.店舗CD = WK_実績.店舗CD "
	xSql = xSql & "   AND SVA_曜日別予算実績表.休日ﾌﾗｸﾞ = WK_実績.休日ﾌﾗｸﾞ "
	xSql = xSql & "   AND SVA_曜日別予算実績表.曜日区分 = WK_実績.集計曜日区分 "
	xSql = xSql & " WHERE SVA_曜日別予算実績表.作成日時  = '" & agstrSystemDate & "' "
	xSql = xSql & "   AND SVA_曜日別予算実績表.SESSIONID = '" & agstrSessionID  & "' "
	xSql = xSql & "   AND SVA_曜日別予算実績表.ｻｰﾊﾞｰ名   = '" & agstrServerName & "' "
    xSql = xSql & "   AND SVA_曜日別予算実績表.企業CD =   " & apstrKigyoCdLoop

	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xResultCnt, "afInsWork:実績/予算登録(crw.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        If xResultCode <> SQL_NG Then
            apintError = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
		    apintError = G_CON_RESULT_CODE_NG
        End if
        exit function
    End Select
	
	'----------------------------------------------
	'　前年度データを登録
	'----------------------------------------------
	xSql = ""
	xSql = xSql & " UPDATE SVA_曜日別予算実績表 "
	xSql = xSql & "   SET 前年客数  = IsNull(WK_実績.実績客数, 0) "
	xSql = xSql & "     , 前年金額  = IsNull(WK_実績.実績金額, 0) "
	xSql = xSql & "     , 前年営業日数  = IsNull(WK_実績.実績営業日数, 0) "
	xSql = xSql & "  FROM SVA_曜日別予算実績表 "
	xSql = xSql & "  LEFT JOIN "
	xSql = xSql & "       (SELECT WK_TBL.企業CD "
	xSql = xSql & "             , WK_TBL.店舗CD "
	xSql = xSql & "             , WK_TBL.休日ﾌﾗｸﾞ "
	xSql = xSql & "             , WK_TBL.集計曜日区分 "
	xSql = xSql & "             , SUM(WK_TBL.実績客数) AS 実績客数 "
	xSql = xSql & "             , SUM(WK_TBL.実績金額) AS 実績金額 "
	xSql = xSql & "             , SUM(WK_TBL.実績営業日数) AS 実績営業日数 "
	xSql = xSql & "					FROM (SELECT "
	xSql = xSql & "				 	   A_日別売上F.企業CD "
	xSql = xSql & "				     , A_日別売上F.店舗CD "
	xSql = xSql & "					 , 0 AS 休日ﾌﾗｸﾞ "
    xSql = xSql & xSummmaryYoubiKubunSql & " AS 集計曜日区分 "
	xSql = xSql & "					 , sum(A_日別売上F.客数) AS 実績客数 "
	xSql = xSql & "					 , sum(" & xUriage & ") AS 実績金額 "
	xSql = xSql & "					 , sum(1) AS 実績営業日数 "
	xSql = xSql & "					FROM " & cfGetJissekiDataSubQuery("A_日別売上F",agintYear-4,agintYear+1,apintScreenId,aglngKigyoCd,apstrUserID,9,apstrselKigyoCd,apstrselTenpoCd,"",false)
	xSql = xSql & "                 INNER JOIN Z_年月日 AS Z with(nolock) ON A_日別売上F.売上日 = Z.年月日 "
	xSql = xSql & "                WHERE A_日別売上F.売上日 >= '" & apstrDateF_Zen & "' "
	xSql = xSql & "                  AND A_日別売上F.売上日 <= '" & apstrDateT_Zen & "' " 
	xSql = xSql & "                GROUP BY"
	xSql = xSql & "					     A_日別売上F.企業CD "                
	xSql = xSql & "					   , A_日別売上F.店舗CD "
    xSql = xSql & xSummmaryYoubiKubunSql
	xSql = xSql & "               ) AS WK_TBL "
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               WK_TBL.企業CD "
	xSql = xSql & "             , WK_TBL.店舗CD "
	xSql = xSql & "             , WK_TBL.休日ﾌﾗｸﾞ "
	xSql = xSql & "             , WK_TBL.集計曜日区分 "
	xSql = xSql & "       ) WK_実績"
	xSql = xSql & "    ON SVA_曜日別予算実績表.企業CD = WK_実績.企業CD "
	xSql = xSql & "   AND SVA_曜日別予算実績表.店舗CD = WK_実績.店舗CD "
	xSql = xSql & "   AND SVA_曜日別予算実績表.休日ﾌﾗｸﾞ = WK_実績.休日ﾌﾗｸﾞ "
	xSql = xSql & "   AND SVA_曜日別予算実績表.曜日区分 = WK_実績.集計曜日区分 "
	xSql = xSql & " WHERE SVA_曜日別予算実績表.作成日時 = '" & agstrSystemDate & "' "
	xSql = xSql & "   AND SVA_曜日別予算実績表.SESSIONID = '" & agstrSessionID & "' "
    xSql = xSql & "   AND SVA_曜日別予算実績表.ｻｰﾊﾞｰ名  = '" & agstrServerName & "' "
	xSql = xSql & "   AND SVA_曜日別予算実績表.企業CD =   " & apstrKigyoCdLoop
		
	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xResultCnt, "afInsWork:前年度登録(crw.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        If xResultCode <> SQL_NG Then
            apintError = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
		    apintError = G_CON_RESULT_CODE_NG
        End if
        exit function
    End Select
			
	'----------------------------------------------
	'　平均の情報を登録
	'----------------------------------------------
	'SQL作成
	xSql = ""
	xSql = xSql & " INSERT INTO SVA_曜日別予算実績表 "
	xSql = xSql & "     ( 作成日時 "
	xSql = xSql & "     , SESSIONID "
    xSql = xSql & "     , ｻｰﾊﾞｰ名 " 
	xSql = xSql & "     , 企業CD "
	xSql = xSql & "     , 企業CDL "
	xSql = xSql & "     , 企業名称L "
	xSql = xSql & "     , 店舗CD "
	xSql = xSql & "     , 店舗名称 "
	xSql = xSql & "     , 企業名称R "
	xSql = xSql & "     , 休日ﾌﾗｸﾞ "
	xSql = xSql & "     , 曜日区分 "
	xSql = xSql & "     , 対象期間 "
	xSql = xSql & "     , 予算客数 "
	xSql = xSql & "     , 予算金額 "
	xSql = xSql & "     , 予算営業日数 "
	xSql = xSql & "     , 実績客数 "
	xSql = xSql & "     , 実績金額 "
	xSql = xSql & "     , 実績営業日数 "
	xSql = xSql & "     , 前年客数 "
	xSql = xSql & "     , 前年金額 "
	xSql = xSql & "     , 前年営業日数 "
    xSql = xSql & "     , 祝日売上分析曜日区分ラベル "
    xSql = xSql & "     , 祝前日売上分析曜日区分ラベル "
    xSql = xSql & "     , 祝日かつ祝前日取扱区分ラベル "
    xSql = xSql & "     , 対象期間内祝日ラベル "
    xSql = xSql & "     , 対象期間内祝前日ラベル "
    If apintBHolidayFlg = 1 Then
        xSql = xSql & "     , 対象期間内休前日ラベル "
    End If
	xSql = xSql & ") "
	xSql = xSql & " SELECT "
	xSql = xSql & "       作成日時 "
	xSql = xSql & "     , SESSIONID "
    xSql = xSql & "     , ｻｰﾊﾞｰ名 " 
	xSql = xSql & "     , 企業CD "
	xSql = xSql & "     , 企業CDL "
	xSql = xSql & "     , 企業名称L "
	xSql = xSql & "     , 店舗CD "
	xSql = xSql & "     , 店舗名称 "
	xSql = xSql & "     , 企業名称R "
	xSql = xSql & "     , 0 AS 休日ﾌﾗｸﾞ "
	xSql = xSql & "     , 8 AS 曜日区分 "
	xSql = xSql & "     , 対象期間 "
	xSql = xSql & "     , sum(予算客数) as 予算客数 "
	xSql = xSql & "     , sum(予算金額) as 予算金額 " 
	xSql = xSql & "     , sum(予算営業日数) as 予算営業日数 "
	xSql = xSql & "     , sum(実績客数) as 実績客数 " 
	xSql = xSql & "     , sum(実績金額) as 実績金額 " 
	xSql = xSql & "     , sum(実績営業日数) as 実績営業日数 "
	xSql = xSql & "     , sum(前年客数) as 前年客数 " 
	xSql = xSql & "     , sum(前年金額) as 前年金額 " 
	xSql = xSql & "     , sum(前年営業日数) as 前年営業日数 "
    xSql = xSql & "     , ? as 祝日売上分析曜日区分ラベル "
    xSql = xSql & "     , ? as 祝前日売上分析曜日区分ラベル "
    xSql = xSql & "     , ? as 祝日かつ祝前日取扱区分ラベル "
    xSql = xSql & "     , ? as 対象期間内祝日ラベル "
    xSql = xSql & "     , ? as 対象期間内祝前日ラベル "
    Call xParameterList.AddVarchar(apstrHolidaysYoubiKubunLabel, 50)                '祝日売上分析曜日区分ラベル
    Call xParameterList.AddVarchar(apstrBHolidaysYoubiKubunLabel, 50)               '祝前日売上分析曜日区分ラベル
    Call xParameterList.AddVarchar(apstrHolidaysAndBHolidaysHandleKubunLabel, 50)   '祝日かつ祝前日取扱区分ラベル
    Call xParameterList.AddVarchar(apstrHolidaysLabel, 100)                         '対象期間内祝日ラベル
    Call xParameterList.AddVarchar(apstrBHolidaysLabel, 100)                        '対象期間内祝前日ラベル
    If apintBHolidayFlg = 1 Then
        xSql = xSql & " , ? as 対象期間内休前日ラベル "
        Call xParameterList.AddVarchar(apstrKyuzenjitsuLabel, 100)                  '対象期間内休前日ラベル
    End If
	xSql = xSql & " FROM SVA_曜日別予算実績表 WITH(NOLOCK) "
	xSql = xSql & " WHERE 作成日時 = ? "
	xSql = xSql & "   AND SESSIONID = ? "
    xSql = xSql & "   AND ｻｰﾊﾞｰ名  = ? "
	xSql = xSql & "   AND 企業CD = ? "
    Call xParameterList.AddVarchar(agstrSystemDate, 19)         'システム日付
    Call xParameterList.AddVarchar(agstrSessionID, 20)          'セッションID
    Call xParameterList.AddVarchar(agstrServerName, 20)         'サーバー名
    Call xParameterList.AddNumeric(apstrKigyoCdLoop, 8, 0)      '企業CD:Numeric(8, 0)
	xSql = xSql & " GROUP BY "
	xSql = xSql & "       作成日時 "
	xSql = xSql & "     , SESSIONID " 
	xSql = xSql & "     , ｻｰﾊﾞｰ名 "
    xSql = xSql & "     , 企業CD "
	xSql = xSql & "     , 企業CDL "
	xSql = xSql & "     , 企業名称L "
	xSql = xSql & "     , 店舗CD "
	xSql = xSql & "     , 店舗名称 "
	xSql = xSql & "     , 企業名称R "
	xSql = xSql & "     , 対象期間 "
				
	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xResultCnt, "afInsWork:平均情報登録(crw.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        If xResultCode <> SQL_NG Then
            apintError = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
		    apintError = G_CON_RESULT_CODE_NG
        End if
        Set xParameterList = Nothing
        exit function
    End Select

    Set xParameterList = Nothing

	'----------------------------------------------
	'　平日・土・日曜日・祝日・休前日の情報(休日区分別)を登録  
	'----------------------------------------------
'Select句（休日区分）作成

    xSummmaryYoubiKubunSql = ""

    IF apintBHolidayFlg = 0 then                                                           
        '*****************************************
        '               休前日非表示
        '*****************************************
	    xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & " , CASE Z.祝日祝前日区分 "                        '----集計曜日----
        xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & "   WHEN 0 THEN ("
        xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & "       CASE WHEN Z.曜日区分 BETWEEN 2 AND 6 THEN 0 "   '平日
        xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & "            WHEN Z.曜日区分 = 7 THEN 1 "               '土曜日
        xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & "            WHEN Z.曜日区分 = 1 THEN 2 "               '日曜日
        xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & "       END )"
        xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & "   WHEN 1 THEN 3 "                                     '祝日
        xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & "   WHEN 2 THEN "
        Select Case aplngBHolidaysYoubiKubun
        Case 0
            xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & " ( CASE WHEN Z.曜日区分 BETWEEN 2 AND 6 THEN 0 "   '平日
            xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & "        WHEN Z.曜日区分 = 7 THEN 1 "               '土曜日
            xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & "        WHEN Z.曜日区分 = 1 THEN 2 "               '日曜日
            xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & "   END )"
        Case 2, 3, 4, 5, 6
            xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & " 0 "                                               '平日    
        Case 7
            xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & " 1 "                                               '土曜日    
        Case 1
            xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & " 2 "                                               '日曜日
        End Select
        xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & "   WHEN 3 THEN "
        If aplngHolidaysAndBHolidaysHandleKubun = P_CON_HANDLE_KUBUN_HOLIDAY Then
            xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & " 3 "                                               '祝日
        Else
            Select Case aplngBHolidaysYoubiKubun
            Case 0
                xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & " ( CASE WHEN Z.曜日区分 BETWEEN 2 AND 6 THEN 0 " '平日
                xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & "        WHEN Z.曜日区分 = 7 THEN 1 "             '土曜日
                xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & "        WHEN Z.曜日区分 = 1 THEN 2 "             '日曜日
                xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & "   END )"
            Case 2, 3, 4, 5, 6
                xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & " 0 "                                           '平日
            Case 7
                xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & " 1 "                                           '土曜日
            Case 1
                xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & " 2 "                                           '日曜日
            End Select
        End If
        xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & "   END "
    ELSE
        '*****************************************
        '               休前日表示
        '*****************************************
	    xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & " , CASE Z.祝日祝前日区分 "
        xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & "   WHEN 0 THEN ("
        xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & "       CASE WHEN Z.曜日区分 BETWEEN 2 AND 5 THEN 0 "   '平日
        xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & "            WHEN Z.曜日区分 = 6 THEN 9 "               '休前日
        xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & "            WHEN Z.曜日区分 = 7 THEN 1 "               '土曜日
        xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & "            WHEN Z.曜日区分 = 1 THEN 2 "               '日曜日
        xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & "       END )"
        xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & "   WHEN 1 THEN 3 "                                     '祝日
        xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & "   WHEN 2 THEN 9 "                                     '休前日
        xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & "   WHEN 3 THEN "
        If aplngHolidaysAndBHolidaysHandleKubun = P_CON_HANDLE_KUBUN_HOLIDAY Then
            xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & " 3 "                                               '祝日
        Else
            xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & " 9 "                                               '休前日
        End If
        xSummmaryYoubiKubunSql = xSummmaryYoubiKubunSql & "   END "
    END IF

'WHERE句(休前日取得)作成

	xWHERE = " WHERE A_日別売上F.企業CD =   " & apstrKigyoCdLoop & _
	             "  AND A_日別売上F.売上日 >= '" & apstrDateF & "'" & _
	             "  AND A_日別売上F.売上日 <= '" & apstrDateT & "'"
	
	xWHERE_YOSAN = " WHERE A_日別売上予算F.企業CD =   " & apstrKigyoCdLoop & _
					   "   AND A_日別売上予算F.売上日 >= '" & apstrDateF & "'" & _
					   "   AND A_日別売上予算F.売上日 <= '" & apstrDateT & "'"
	
	xWHERE_ZEN = " WHERE A_日別売上F.企業CD =   " & apstrKigyoCdLoop & _
					 "   AND A_日別売上F.売上日 >= '" & apstrDateF_Zen & "'" & _
					 "   AND A_日別売上F.売上日 <= '" & apstrDateT_Zen & "'" 

	xSql = ""
	xSql = xSql & " UPDATE SVA_曜日別予算実績表 "
	xSql = xSql & "   SET 予算客数  = IsNull(WK_実績.予算客数, 0) "
	xSql = xSql & "     , 予算金額  = IsNull(WK_実績.予算金額, 0) "
	xSql = xSql & "     , 予算営業日数  = IsNull(WK_実績.予算営業日数, 0) "
	xSql = xSql & "     , 実績客数  = IsNull(WK_実績.実績客数, 0) "
	xSql = xSql & "     , 実績金額  = IsNull(WK_実績.実績金額, 0) "
	xSql = xSql & "     , 実績営業日数  = IsNull(WK_実績.実績営業日数, 0) "
	xSql = xSql & "     , 前年客数  = IsNull(WK_実績.前年客数, 0) "
	xSql = xSql & "     , 前年金額  = IsNull(WK_実績.前年金額, 0) "
	xSql = xSql & "     , 前年営業日数  = IsNull(WK_実績.前年営業日数, 0) "
	xSql = xSql & "  FROM SVA_曜日別予算実績表 WITH(NOLOCK) "
	xSql = xSql & "  LEFT JOIN "
	xSql = xSql & " (SELECT "
	xSql = xSql & "       企業CD "
	xSql = xSql & "     , 店舗CD "
	xSql = xSql & "     , 1 AS 休日ﾌﾗｸﾞ "	
    xSql = xSql & xSummmaryYoubiKubunSql & " AS 休日区分 "
	xSql = xSql & "     , sum(予算客数) AS 予算客数 "
	xSql = xSql & "     , sum(予算金額) AS 予算金額 "
	xSql = xSql & "     , sum(予算営業日数) AS 予算営業日数 "
	xSql = xSql & "     , sum(実績客数) AS 実績客数 "
	xSql = xSql & "     , sum(実績金額) AS 実績金額 "
	xSql = xSql & "     , sum(実績営業日数) AS 実績営業日数 "
	xSql = xSql & "     , sum(前年客数) AS 前年客数 "
	xSql = xSql & "     , sum(前年金額) AS 前年金額 "
	xSql = xSql & "     , sum(前年営業日数) AS 前年営業日数 "
	xSql = xSql & " FROM ( "
	xSql = xSql & "    SELECT A_日別売上F.売上日 "
	xSql = xSql & "         , A_日別売上F.企業CD "
	xSql = xSql & "         , A_日別売上F.店舗CD "
	xSql = xSql & "         , 0 as 予算客数 "
	xSql = xSql & "         , 0 as 予算金額 " 
    xSql = xSql & "         , A_日別売上F.客数 as 実績客数 "
    xSql = xSql & "         , (" & xUriage & ") as 実績金額 "			
    xSql = xSql & "         , 0 as 前年客数 "
    xSql = xSql & "         , 0 as 前年金額 "
    xSql = xSql & "         , 0 as 予算営業日数 "
    xSql = xSql & "         , 1 as 実績営業日数 "
    xSql = xSql & "         , 0 as 前年営業日数 " 
    xSql = xSql & " FROM " & cfGetJissekiDataSubQuery("A_日別売上F",agintYear-4,agintYear+1,apintScreenId,aglngKigyoCd,apstrUserID,9,apstrselKigyoCd,apstrselTenpoCd,"",false)

    xSql = xSql + xWHERE  
	xSql = xSql & " union " 
	xSql = xSql & "    select A_日別売上予算F.売上日 "
	xSql = xSql & "         , A_日別売上予算F.企業CD "
	xSql = xSql & "  	    , A_日別売上予算F.店舗CD "
	xSql = xSql & "         , A_日別売上予算F.客数 AS 予算客数 "
	xSql = xSql & "         , A_日別売上予算F.金額 AS 予算金額 "
	xSql = xSql & "         , 0 as 実績客数 "
	xSql = xSql & "         , 0 as 実績金額 "
	xSql = xSql & "         , 0 as 前年客数 "
	xSql = xSql & "         , 0 as 前年金額 "
	xSql = xSql & "         , 1 as 予算日数 "
	xSql = xSql & "         , 0 as 実績日数 "
	xSql = xSql & "         , 0 as 前年日数 "
	xSql = xSql & " from " & cfGetJissekiDataSubQuery("A_日別売上予算F",agintYear-4,agintYear+1,apintScreenId,aglngKigyoCd,apstrUserID,9,apstrselKigyoCd,apstrselTenpoCd,"",false)

	xSql = xSql + xWHERE_YOSAN 
	xSql = xSql & " union " 
	xSql = xSql & " SELECT  A_日別売上F.売上日 "
	xSql = xSql & "       , A_日別売上F.企業CD "
	xSql = xSql & "       , A_日別売上F.店舗CD "
	xSql = xSql & "       , 0 as 予算客数, 0 as 予算金額 " 
	xSql = xSql & "       , 0 as 実績客数,0 as 実績金額 "
	xSql = xSql & "       , A_日別売上F.客数 as 前年客数 "
	xSql = xSql & "       , (" & xUriage & ") as 前年金額 "
	xSql = xSql & "       , 0 as 予算日数 "
	xSql = xSql & "       , 0 as 実績日数 "
	xSql = xSql & "       , 1 as 前年日数 " 
	xSql = xSql & " FROM " & cfGetJissekiDataSubQuery("A_日別売上F",agintYear-4,agintYear+1,apintScreenId,aglngKigyoCd,apstrUserID,9,apstrselKigyoCd,apstrselTenpoCd,"",false)

	xSql = xSql + xWHERE_ZEN  
	xSql = xSql & " ) as Wk "
    xSql = xSql & " INNER JOIN Z_年月日 AS Z with(nolock) "
    xSql = xSql & "         ON Z.年月日 = Wk.売上日 "
    xSql = xSql & " group by Wk.店舗CD "
    xSql = xSql & "         ,Wk.企業CD "
    xSql = xSql & xSummmaryYoubiKubunSql
	xSql = xSql & "       ) WK_実績 "
	xSql = xSql & "    ON SVA_曜日別予算実績表.企業CD = WK_実績.企業CD "
	xSql = xSql & "   AND SVA_曜日別予算実績表.店舗CD = WK_実績.店舗CD "
	xSql = xSql & "   AND SVA_曜日別予算実績表.休日ﾌﾗｸﾞ = WK_実績.休日ﾌﾗｸﾞ "
	xSql = xSql & "   AND SVA_曜日別予算実績表.曜日区分 = WK_実績.休日区分 "
	xSql = xSql & " WHERE SVA_曜日別予算実績表.作成日時 = '" & agstrSystemDate & "' "
	xSql = xSql & "   AND SVA_曜日別予算実績表.SESSIONID = '" & agstrSessionID & "' "
	xSql = xSql & "   AND SVA_曜日別予算実績表.ｻｰﾊﾞｰ名  = '" & agstrServerName & "' "
    xSql = xSql & "   AND SVA_曜日別予算実績表.企業CD =   " & apstrKigyoCdLoop
	xSql = xSql & "   AND SVA_曜日別予算実績表.休日ﾌﾗｸﾞ = 1 "

	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xResultCnt, "afInsWork:休日区分集計登録(crw.asp)", SESSION("PROCID"), false)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        If xResultCode <> SQL_NG Then
            apintError = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
		    apintError = G_CON_RESULT_CODE_NG
        End if
        exit function
    End Select

	'正常終了
	afInsertWkData = True
	
End Function


Function afInsertWkData_Graph()
'************************************************************************
'*  関数名　　: Function afInsertWkData_Graph() 
'*  版数　　　: 001
'*  機能概要　: WKデータ作成(グラフ)
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.8.5 版数を001とする  by T.Yamamura
'*            : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************
	Dim xSql
    Dim xResultCode
    Dim xParameterList
    Dim xCnt
	Dim xstrTitle
	
	afInsertWkData_Graph = False
	
    Set xParameterList = New ParameterList

	'タイトルの設定
	xstrTitle = ""
	xstrTitle = xstrTitle & "予算実績表（曜日別）"

	'グラフタイトル(店舗名称)設定
	apstrSelTenpo	= Request("selMeisaiList") 
	
	'(店舗起動)
	if apstrSelTenpo="" then
		apstrSelTenpo	= Session("wk_BrcCD")
	end if 
	apstrSelTenpo_Array  = split(cstr(apstrSelTenpo),",")
		
	'(全店舗選択)
	if apstrSelTenpo = "NOSELECT" or apstrSelTenpo = "0" then
		xstrTitle = xstrTitle & " 【全店舗合計】"
	'(複数店舗選択)
	elseif ubound(apstrSelTenpo_Array) > 0 then
		xstrTitle = xstrTitle & " 【合計】"
	else
		'店舗名称取得
		if (afGetTenpo(apstrSelTenpo)=false) then
			exit Function
		end if
		if agstrGrfTitle <> "" and isnull(agstrGrfTitle) = false then
			xstrTitle = xstrTitle & " 【" + agstrGrfTitle + "】"
		end if 
	end if	

	'データ登録
	'SQL作成
	xSql = ""
	xSql = xSql & " INSERT INTO SVA_G曜日別予算実績表 "
	xSql = xSql & "     ( 作成日時 "
	xSql = xSql & "     , SESSIONID "
    xSql = xSql & "     , ｻｰﾊﾞｰ名 "
	xSql = xSql & "     , タイトル "
	xSql = xSql & "     , 休日ﾌﾗｸﾞ "
	xSql = xSql & "     , 曜日区分 "
	xSql = xSql & "     , 予算客数 "
	xSql = xSql & "     , 予算金額 "
	xSql = xSql & "     , 予算営業日数 "
	xSql = xSql & "     , 実績客数 "
	xSql = xSql & "     , 実績金額 "
	xSql = xSql & "     , 実績営業日数 "
	xSql = xSql & "     , 前年客数 "
	xSql = xSql & "     , 前年金額 "
	xSql = xSql & "     , 前年営業日数 ) "
	xSql = xSql & "SELECT 作成日時 "
	xSql = xSql & "     , SESSIONID "
	xSql = xSql & "     , ｻｰﾊﾞｰ名 "
    xSql = xSql & "     , ? as タイトル "
    Call xParameterList.AddVarchar(xstrTitle, 100)         'タイトル
	xSql = xSql & "     , 休日ﾌﾗｸﾞ "
	xSql = xSql & "     , 曜日区分 "
	xSql = xSql & "     , SUM(予算客数) AS 予算客数 "
	xSql = xSql & "     , SUM(予算金額) AS 予算金額 "
	xSql = xSql & "     , SUM(予算営業日数) AS 予算営業日数 "
	xSql = xSql & "     , SUM(実績客数) AS 実績客数 "
	xSql = xSql & "     , SUM(実績金額) AS 実績金額 "
	xSql = xSql & "     , SUM(実績営業日数) AS 実績営業日数 "
	xSql = xSql & "     , SUM(前年客数) AS 前年客数 "
	xSql = xSql & "     , SUM(前年金額) AS 前年金額 "
	xSql = xSql & "     , SUM(前年営業日数) AS 前年営業日数 "
	xSql = xSql & "  FROM SVA_曜日別予算実績表 WITH(NOLOCK) "
	xSql = xSql & " WHERE 作成日時 = ? "
	xSql = xSql & "   AND SESSIONID = ? "
    xSql = xSql & "   AND ｻｰﾊﾞｰ名  = ? "
    Call xParameterList.AddVarchar(agstrSystemDate, 19)         'システム日付
    Call xParameterList.AddVarchar(agstrSessionID, 20)          'セッションID
    Call xParameterList.AddVarchar(agstrServerName, 20)         'サーバー名
    xSql = xSql & "   AND 休日ﾌﾗｸﾞ = 0 "
	xSql = xSql & "   AND 曜日区分 < 8 "
	xSql = xSql & " GROUP BY "
	xSql = xSql & "       作成日時 "
	xSql = xSql & "     , SESSIONID "
    xSql = xSql & "     , ｻｰﾊﾞｰ名 "
	xSql = xSql & "     , 休日ﾌﾗｸﾞ "
	xSql = xSql & "     , 曜日区分 "
'	If (Not apblnFlgTenpoNoSelect) And (Not apblnFlgTenpoMultiSelect) Then
'		xSql = xSql & "     , 店舗名称"
'	End If

	'SQL実行
	xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "afInsertWkData_Graph(crw.asp)", SESSION("PROCID"), false)
	Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
		'SQLエラー
		If xResultCode <> SQL_NG Then
            apintError = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
		    apintError = G_CON_RESULT_CODE_NG
        End if
        Set xParameterList = Nothing
		Exit Function
	End Select

    Set xParameterList = Nothing

	afInsertWkData_Graph = True

End Function


Function afInsertWkDataSummary()
'************************************************************************
'*  関数名　　: Function afInsertWkDataSummary() 
'*  版数　　　: 001
'*  機能概要　: WKデータ作成(総合計)
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.8.5 版数を001とする  by T.Yamamura
'*            : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************
	Dim xSql
    Dim xCnt
	Dim xResultCode
    Dim xParameterList

	afInsertWkDataSummary = False

    Set xParameterList = New ParameterList

	'----------------------------------------------
	'　総合計の情報を登録
	'----------------------------------------------
	'SQL作成
	xSql = ""
	xSql = xSql & " INSERT INTO SVA_曜日別予算実績表 "
	xSql = xSql & "     ( 作成日時 "
	xSql = xSql & "     , SESSIONID "
    xSql = xSql & "     , ｻｰﾊﾞｰ名 "
	xSql = xSql & "     , 企業CD "
	xSql = xSql & "     , 企業CDL "
	xSql = xSql & "     , 企業名称L "
	xSql = xSql & "     , 店舗CD "
	xSql = xSql & "     , 店舗名称 "
	xSql = xSql & "     , 企業名称R "
	xSql = xSql & "     , 休日ﾌﾗｸﾞ "
	xSql = xSql & "     , 曜日区分 "
	xSql = xSql & "     , 対象期間 "
	xSql = xSql & "     , 予算客数 "
	xSql = xSql & "     , 予算金額 "
	xSql = xSql & "     , 予算営業日数 "
	xSql = xSql & "     , 実績客数 "
	xSql = xSql & "     , 実績金額 "
	xSql = xSql & "     , 実績営業日数 "
	xSql = xSql & "     , 前年客数 "
	xSql = xSql & "     , 前年金額 "
	xSql = xSql & "     , 前年営業日数 "
    xSql = xSql & "     , 祝日売上分析曜日区分ラベル "
    xSql = xSql & "     , 祝前日売上分析曜日区分ラベル "
    xSql = xSql & "     , 祝日かつ祝前日取扱区分ラベル "
    xSql = xSql & "     , 対象期間内祝日ラベル "
    xSql = xSql & "     , 対象期間内祝前日ラベル "
    If apintBHolidayFlg = 1 Then
        xSql = xSql & " , 対象期間内休前日ラベル "
    End If
	xSql = xSql & " ) "
	xSql = xSql & " SELECT "
	xSql = xSql & "       作成日時 "
	xSql = xSql & "     , SESSIONID "
    xSql = xSql & "     , ｻｰﾊﾞｰ名 "
	xSql = xSql & "     , 99999999 "
	xSql = xSql & "     , 企業CDL "
	xSql = xSql & "     , 企業名称L "
	xSql = xSql & "     , 99999 as 店舗CD " 
	xSql = xSql & "     , '' as 店舗名称 "
	If apblnFlgOutputSumKigyo Then
		'企業Rを非表示
		xSql = xSql & "     , NULL "
	Else
		'企業Rを通常表示
		xSql = xSql & "     , 企業名称R "
	End If
	xSql = xSql & "     , 休日ﾌﾗｸﾞ "	
	xSql = xSql & "     , 曜日区分 "
	xSql = xSql & "     , 対象期間 "	
	xSql = xSql & "     , sum(予算客数) "
	xSql = xSql & "     , sum(予算金額) "
	xSql = xSql & "     , sum(予算営業日数) "
	xSql = xSql & "     , sum(実績客数) "
	xSql = xSql & "     , sum(実績金額) "
	xSql = xSql & "     , sum(実績営業日数) "
	xSql = xSql & "     , sum(前年客数) "
	xSql = xSql & "     , sum(前年金額) "
	xSql = xSql & "     , sum(前年営業日数) "
    xSql = xSql & "     , ? as 祝日売上分析曜日区分ラベル "
    xSql = xSql & "     , ? as 祝前日売上分析曜日区分ラベル "
    xSql = xSql & "     , ? as 祝日かつ祝前日取扱区分ラベル "
    xSql = xSql & "     , ? as 対象期間内祝日ラベル "
    xSql = xSql & "     , ? as 対象期間内祝前日ラベル "
    Call xParameterList.AddVarchar(apstrHolidaysYoubiKubunLabel, 50)                '祝日売上分析曜日区分ラベル
    Call xParameterList.AddVarchar(apstrBHolidaysYoubiKubunLabel, 50)               '祝前日売上分析曜日区分ラベル
    Call xParameterList.AddVarchar(apstrHolidaysAndBHolidaysHandleKubunLabel, 50)   '祝日かつ祝前日取扱区分ラベル
    Call xParameterList.AddVarchar(apstrHolidaysLabel, 100)         '対象期間内祝日ラベル
    Call xParameterList.AddVarchar(apstrBHolidaysLabel, 100)        '対象期間内祝前日ラベル
    If apintBHolidayFlg = 1 Then
        xSql = xSql & " , ? as 対象期間内休前日ラベル "
        Call xParameterList.AddVarchar(apstrKyuzenjitsuLabel, 100)  '対象期間内休前日ラベル
    End If

	xSql = xSql & " FROM SVA_曜日別予算実績表 WITH(NOLOCK) "
	xSql = xSql & " WHERE 作成日時  = ? "
	xSql = xSql & "   AND SESSIONID = ? "
    xSql = xSql & "   AND ｻｰﾊﾞｰ名   = ? "
    Call xParameterList.AddVarchar(agstrSystemDate, 19)    'システム日付
    Call xParameterList.AddVarchar(agstrSessionID, 20)  'セッションID
    Call xParameterList.AddVarchar(agstrServerName, 20) 'サーバー名
	xSql = xSql & " GROUP BY "
	xSql = xSql & "       作成日時 "
	xSql = xSql & "     , SESSIONID "
    xSql = xSql & "     , ｻｰﾊﾞｰ名 "
	xSql = xSql & "     , 企業CDL "
	xSql = xSql & "     , 企業名称L "
	xSql = xSql & "     , 休日ﾌﾗｸﾞ "	
	xSql = xSql & "     , 曜日区分 "
	xSql = xSql & "     , 対象期間 "
	If apblnFlgOutputSumKigyo Then
	Else
		xSql = xSql & " , 企業名称R "
	End If

	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "afInsertWkDataSummary(crw.asp)", SESSION("PROCID"), False)
	
	Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
		'SQLエラー
		If xResultCode <> SQL_NG Then
            apintError = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
		    apintError = G_CON_RESULT_CODE_NG
        End if
        Set xParameterList = Nothing
		Exit Function
	End Select

    Set xParameterList = Nothing
	
	afInsertWkDataSummary = True
End Function

Function afGraphHTML()
'************************************************************************
'*  関数名　　: Function afGraphHTML() 
'*  版数　　　: 001
'*  機能概要　: グラフ表示HTMLの作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.8.5 版数を001とする  by T.Yamamura
'*            : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************
	Dim xSql
    Dim xResultCode
	Dim xstrUriage  '売上実績
	Dim xobjSvf		'帳票エンジン
	
	afGraphHTML = False

	'グラフデータ抽出用SQL
	xSql = ""
	xSql = xSql & " SELECT * "
	xSql = xSql & "     , case when 曜日区分= 8 then 0 else ( case when 実績営業日数 = 0 then 0 else round(実績客数 / 実績営業日数,0) end ) end as 実績客数平均 "
	xSql = xSql & "     , case when 曜日区分= 8 then 0 else ( case when 実績営業日数 = 0 then 0 else round(実績金額 / 実績営業日数,0) end ) end as 実績金額平均 "
	xSql = xSql & "  FROM SVA_G曜日別予算実績表 WITH(NOLOCK) "
	xSql = xSql & " WHERE 作成日時  = '"& agstrSystemDate &"' "
	xSql = xSql & "   AND SESSIONID = '"& agstrSessionID &"' "
    xSql = xSql & "   AND ｻｰﾊﾞｰ名   = '"& agstrServerName &"' "
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       休日ﾌﾗｸﾞ "
	Select Case agintSort
	Case 1	'曜日順
	Case 2	'金額順
		xSql = xSql & ", 実績金額平均 DESC " 
	Case 3	'客数順
		xSql = xSql & ", 実績客数平均 DESC " 
	End Select	
	xSql = xSql & "    , 曜日区分 ASC"
	
	'帳票データの存在チェック
    xResultCode = cfIsExistData_CPT(xSql, Nothing, "afGraphHTML(crw.asp)", SESSION("PROCID"), false)
    Select Case xResultCode
    Case SQL_SUCCESS
	Case SQL_DATA_NONE
		'データ無し
		apintError = SQL_DATA_NONE
		Exit Function
    Case Else
		'SQLエラー
		If xResultCode <> SQL_NG Then
            apintError = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
		    apintError = G_CON_RESULT_CODE_NG
        End if
		Exit Function
	End Select

	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "tar200g.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'直接設定
	
	Select Case apintUriage
	Case "1"
		xstrUriage = "純売上(税込)金額"		
	Case "2"
		xstrUriage = "純売上(税抜)金額"
	Case "3"
		xstrUriage = "総売上(税込)金額"
	Case else
		xstrUriage = "総売上(税抜)金額"		
	End Select	

	xobjSvf.AddItemAssign "表示金額",xstrUriage
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
    '操作監視履歴作成処理（終了）
    If (bRunSuccess And PG_KANSHI="ON") Then
        Call cfSrchWriteEndLog_Param(apstrDateTime)
    End If

	'帳票表示HTMLの生成
	If bRunSuccess Then
		'ﾎﾟｯﾌﾟｱｯﾌﾟでPDF表示%>
		<script language="javascript">
		<!--
    var jOption
    jOption = ''
    jOption = jOption +  'width = 900'
    jOption = jOption + ',height = 600'
    jOption = jOption + ',left = 50'
    jOption = jOption + ',top = 50'
    jOption = jOption + ',menubar = no'
    jOption = jOption + ',toolbar = no'
    jOption = jOption + ',location = no'
    jOption = jOption + ',status = no'
    jOption = jOption + ',resizable = yes'
    jOption = jOption + ',scrollbars = no'
    SubPdfWin = window.open('../tar200/pop_pdf.asp?hidPdfName=<%=fName%>&hidType=0','',jOption)
    //-->
		</script>
<%	Else
		'出力ｴﾗｰ
		Call SendRunReportError()
	End If

	
	Call CloseAndCleanup()
	
	afGraphHTML = True
End Function

Function afReportHTML()
'************************************************************************
'*  関数名　　: Function afReportHTML() 
'*  版数　　　: 001
'*  機能概要　: 帳票表示HTMLの作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.8.5 版数を001とする  by T.Yamamura
'*            : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************
	Dim xSql
    Dim xResultCode
	Dim xstrUriage  '表示売上金額
	Dim xobjSvf		'帳票エンジン
	
	afReportHTML = False

	'帳票データ抽出用SQL
	xSql = ""
	xSql = xSql & " SELECT * "
	xSql = xSql & "     , RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) AS 改ページキー "
	xSql = xSql & "     , case when 曜日区分= 8 or 休日ﾌﾗｸﾞ=1 then 0 else ( case when 実績営業日数 = 0 then 0 else round(実績客数 / 実績営業日数,0) end ) end as 実績客数平均 "
	xSql = xSql & "     , case when 曜日区分= 8 or 休日ﾌﾗｸﾞ=1 then 0 else ( case when 実績営業日数 = 0 then 0 else round(実績金額 / 実績営業日数,0) end ) end as 実績金額平均 "
	xSql = xSql & "     , case when 企業CD = "& aglngKigyoCd &" then 0 else 企業CD end as SORT企業CD "
	xSql = xSql & "  FROM SVA_曜日別予算実績表 WITH(NOLOCK) "
	xSql = xSql & " WHERE 作成日時 = '"& agstrSystemDate &"'"
	xSql = xSql & "   AND SESSIONID = '"& agstrSessionID &"' "
    xSql = xSql & "   AND ｻｰﾊﾞｰ名 = '"& agstrServerName &"' "
	If apintTenpoKbn = 1 Then
		'本部ログインの場合
		If Request("MeisaiSelTenpo") <> "" And _
		    Request("MeisaiSelKigyo") <> "" Then
		    xSql = xSql & "   AND 企業CD = '"& apstrSelKigyoCd_Meisai &"' "
			xSql = xSql & "   AND 店舗CD = '"& apstrSelTenpoCd_Meisai &"' "
		End if
	End IF
	If apintMeisai = 1 Then
			xSql = xSql & "   AND 企業CD = '99999999' "
			xSql = xSql & "   AND 店舗CD = '99999' "
	End If
	If apintMeisai = 0 Then
			xSql = xSql & "   AND 企業CD <> '99999999' "
			xSql = xSql & "   AND 店舗CD <> '99999' "
	End If

	xSql = xSql & "      ORDER BY "
'	xSql = xSql & "          企業CD"
	xSql = xSql & "          SORT企業CD "
	xSql = xSql & "        , 店舗CD ,休日ﾌﾗｸﾞ "
	
	Select Case agintSort
		Case 1	'曜日順
		Case 2	'金額順
			xSql = xSql & ", 実績金額平均 DESC " 
		Case 3	'客数順
			xSql = xSql & ", 実績客数平均 DESC "
			 
	End Select	
	xSql = xSql & "     , 曜日区分 ASC "
	
	'帳票データの存在チェック
	xResultCode = cfIsExistData_CPT(xSql, Nothing, "afReportHTML(crw.asp)", SESSION("PROCID"), false)
    Select Case xResultCode
    Case SQL_SUCCESS
	Case SQL_DATA_NONE
		'データ無し
		apintError = SQL_DATA_NONE
		Exit Function
    Case Else
		'SQLエラー
		If xResultCode <> SQL_NG Then
            apintError = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
		    apintError = G_CON_RESULT_CODE_NG
        End if
		Exit Function
	End Select
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "tar200.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")

	Select Case apintUriage
		Case "1"
			xstrUriage = "（純売上(税込)表示）"		
		Case "2"
			xstrUriage = "（純売上(税抜)表示）"
		Case "3"
			xstrUriage = "（総売上(税込)表示）"
		Case else
			xstrUriage = "（総売上(税抜)表示）"		
	End Select	

	xobjSvf.AddItemAssign "表示金額",xstrUriage

	Select Case agintSort
		Case 1
			xobjSvf.AddItemAssign "順番名", "曜日順"
		Case 2
			xobjSvf.AddItemAssign "順番名", "金額順"
		Case 3
			xobjSvf.AddItemAssign "順番名", "客数順"
	End Select
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing

    '操作監視履歴作成処理（終了）
    If (bRunSuccess And PG_KANSHI="ON") Then
        Call cfSrchWriteEndLog_Param(apstrDateTime)
    End If
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		'ﾎﾟｯﾌﾟｱｯﾌﾟでPDF表示%>
		<script language="javascript">
		<!--
    var jOption
    jOption = ''
    jOption = jOption +  'width = 900'
    jOption = jOption + ',height = 600'
    jOption = jOption + ',left = 50'
    jOption = jOption + ',top = 50'
    jOption = jOption + ',menubar = no'
    jOption = jOption + ',toolbar = no'
    jOption = jOption + ',location = no'
    jOption = jOption + ',status = no'
    jOption = jOption + ',resizable = yes'
    jOption = jOption + ',scrollbars = no'
    SubPdfWin = window.open('../tar200/pop_pdf.asp?hidPdfName=<%=fName%>&hidType=1','',jOption)
    //-->
		</script>
<%	Else
		'出力ｴﾗｰ
		Call SendRunReportError()
	End If

	
	Call CloseAndCleanup()
	
	afReportHTML = True	

End Function
%>
<%
function afGetTenpo(pTempcd)
'************************************************************************
'*  関数名　　: function afGetTenpo(pTempcd) 
'*  版数　　　: 001
'*  機能概要　: 選択店舗ﾃﾞｰﾀ取得
'*  引数　　　: pTempcd:選択店舗cd
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.8.5 版数を001とする  by T.Yamamura
'*            : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************
Dim xSql		'SQL文
Dim xTempcd 
Dim xKigyoCd
Dim xResultCode

	afGetTenpo = false

	Select Case Right(Session("PROCID"), 1)
		Case "0"	'★通常機能
			xTempcd = pTempcd
			xKigyoCd = aglngKigyoCd
		Case "1","2","3"	'★ｼﾞｰ/SVR機能
			xTempcd = Right(pTempcd,4)
			xKigyoCd = LEFT(pTempcd,8)
	End Select

	xSql = "SELECT 店舗名称 FROM M_店舗 with(nolock) "
	'店舗絞込み
	xSql = xSql & " INNER JOIN ("
	xSql = xSql &   cfGetSelectedTenpoSubQuery(apintScreenId, aglngKigyoCd, apstrUserID, 0, "", apstrselKigyoCd, pTempcd)
	xSql = xSql & " ) WK_選択店舗 "
	xSql = xSql & " ON "
	xSql = xSql & "     M_店舗.企業CD = WK_選択店舗.企業CD "
	xSql = xSql & " AND M_店舗.店舗CD = WK_選択店舗.店舗CD "

	xResultCode = cfSelectFirstData_CPT(xSql, Nothing, agstrGrfTitle, "afGetTenpo(crw.asp)", SESSION("PROCID"), false)
    Select Case xResultCode
    case SQL_SUCCESS
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		apintError = SQL_DATA_NONE
		call asErrorHTML()
		exit function
	case Else
	'ｴﾗｰ
		If xResultCode <> SQL_NG Then
            apintError = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
		    apintError = G_CON_RESULT_CODE_NG
        End if
		call asErrorHTML()
		exit function
	end select
	
	afGetTenpo = true

End function
%>
