<!-- meisai.asp -->
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  機能概要　　　: 日別売上予測入力の明細画面を表示
'*  備考　　　　　:
'*  更新履歴　    : Rev 12.5.7 新勤怠管理3次フェーズ対応 by 池松
'*                : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>

<%
'************************************************************************
' 変数定義 
'************************************************************************
Dim apstrKigyoName    '企業名 - ヘッダ表示用
Dim apstrTenpoName    '店舗名 - ヘッダ表示用
Dim apstrHeaderTai    '対象期間 - ヘッダ表示用
Dim apstrHeaderYos    '予測期間 - ヘッダ表示用
Dim apMeisaiMsgCd     '明細処理時メッセージ表示用コード

' --- 検索条件 ----
Dim apstrPTaisyoF     '対象期間(FROM)
Dim apstrPTaisyoT     '対象期間(TO)
Dim apstrPYosokuF     '予測期間(FROM)
Dim apstrPYosokuT     '予測期間(TO)
Dim apstrPKigyoCd     '検索条件 - 企業CD
Dim apstrPTenpoIdx    '検索条件 - 店舗Index
Dim apstrPTenpoCd	  '検索条件 - 店舗CD(店舗Indexより変換)
Dim aplngPIncludeHolidaySale  '検索条件 - (1:祝日の売上を予測期間に含める / 0:含めない)

Dim apstrSKessanM	  '決算月(選択企業)
Dim apstrSKessanD	  '決算日(選択企業)
Dim apintSNendoFlg	  '年度フラグ(選択企業)
Dim apintSGatudoFlg   '月度フラグ(選択企業)


'--- 明細表示項目 ---
Dim apWeekDayRatio    '曜日別達成率
Dim apMeisaiData	  '明細表示用データ

'ポータルの設定値
Dim aplngHolidaysYoubiKubun                    '祝日売上分析曜日区分
Dim aplngBHolidaysYoubiKubun                   '祝前日売上分析曜日区分
Dim aplngHolidaysAndBHolidaysYoubiKubun        '祝日かつ祝前日売上分析曜日区分

'--- データ取得用 ---
Dim apstrAnalyzeItem  '分析金額項目 

'--- 明細カラム数定義 ---
Const P_CON_ITEM_ROW_NUM           = 12 '明細のデータ行数
Const P_CON_COL_DATE               = 0  '日付
Const P_CON_COL_WEEKDAY_NAME       = 1  '曜日
Const P_CON_COL_WEEKDAY_CD         = 2
Const P_CON_COL_YOSOKU_Z           = 3  '前年同曜日予測金額
Const P_CON_COL_JISSEKI_Z          = 4  '前年同曜日実績金額
Const P_CON_COL_TASSEI_Z           = 5  '前年達成率
Const P_CON_COL_YOSAN              = 6  '当年予算金額
Const P_CON_COL_TASSEI             = 7  '当年予算金額×曜日別達成率
Const P_CON_COL_YOSOKU             = 8  '当年予測金額
Const P_CON_COL_KOUSEIHI           = 9  '構成比
Const P_CON_COL_DATE_CSS           = 10 '曜日文字色クラス
Const P_CON_COL_BUNSEKI_WEEKDAY_CD = 11 'ポータル設定を加味した曜日区分
%>

<%
Sub asMeisaiInit()
'************************************************************************
'*  関数名　　: Sub asMeisaiInit() 
'*  機能概要　: 明細部共通初期処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.5.7 新勤怠管理3次フェーズ対応 by 池松
'*            : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************

    'メッセージコード初期化
    apMeisaiMsgCd = 0
    
    '検索条件のパラメータを設定する
    apstrPKigyoCd = Request("selKigyoList")
    apstrPTenpoIdx = Request("selTenpoList")
    aplngPIncludeHolidaySale = cfTryCLng(Request("rdoIncludeHolidaySale"), 1)

    '処理フェーズにより、処理を振り分ける
    Select Case apstrPhase
        Case P_CON_SEARCH  '検索
            Call asSearchExec()

        Case P_CON_UPDATE  '更新
            Call asUpdateExec()
    End Select
    
End Sub
%>

<%
Sub asSearchExec()
'************************************************************************
'*  関数名　　: Sub asSearchExec() 
'*  機能概要　: 検索処理実行
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.5.7 新勤怠管理3次フェーズ対応 by 池松
'*            : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************

	'選択店舗情報取得(店舗Index⇒店舗CDへの変換、店舗名←赤枠内表示用)
    If Not afGetTenpoInfo Then
        Exit Sub
    End If
    
    '処理対象企業の企業情報取得
    If Not afGetKigyoInfo Then
        Exit Sub
    End If
    
    ' (1) 検索対象範囲を取得
    Call asGetTermRange()

    ' (2) 実績テーブルチェック(対象範囲がBK_に掛かる場合、エラーとする)
	If Not cfIsRegistableJissekiTable("A_日別売上予測F", apstrPTaisyoF, apstrPKigyoCd, False) Then
		'指定期間(日付)のデータは入力できません
	    apMeisaiMsgCd = 5
	    Exit Sub
	End If
	
	' (3) 各項目取得(曜日別達成率)
	' (3) - 1 分析金額取得
	If afGetAnalyzeItem() = False Then
		Exit Sub
	End If
	
	' (3) - 2 曜日別達成率の取得(共通関数)
	If cfGetArchievementRatioByWeekday(apstrPKigyoCd, apstrPTenpoCd, apstrAnalyzeItem, _
									   apstrPYosokuF, apstrPYosokuT, aplngPIncludeHolidaySale, apWeekDayRatio) = False Then
		apMeisaiMsgCd = SQL_NG
		Exit Sub
	End If

    'ポータルの設定値取得
    If afGetSettingHolidaysKubun(apstrPKigyoCd) = False Then
        Exit Sub
    End If
    
    ' (4) 各項目取得(明細データ)
    If Not afGetMeisaiData() Then
		Exit Sub
    End If
    
End Sub
%>

<%
Function afGetTenpoInfo()
'************************************************************************
'*  関数名　　: Function afGetTenpoInfo() 
'*  機能概要　: 店舗情報を取得する
'*  引数　　　: なし
'*  戻り値    : 成功時 true / 失敗時 false
'*  備考　　　:
'*  更新履歴　: Rev 12.5.7 新勤怠管理3次フェーズ対応 by 池松
'************************************************************************
Dim xSql
Dim xCnt
Dim xArr()
Dim xTblNm

    afGetTenpoInfo = False

    '取得先のテーブル名を設定
    xTblNm = "MT_店舗選択表示"
    If apintFcKbn = 1 Then
        xTblNm = "MT_店舗選択表示_See"
    End If

    '店舗名を取得する
    xSql = ""
    xSql = xSql & " SELECT 表示名称, 表示店舗CD"
    xSql = xSql & " FROM " & xTblNm
    xSql = xSql & " WHERE ﾛｸﾞｵﾝ企業CD = " & aplngKigyoCd
    xSql = xSql & "   AND 表示順 = " &  apstrPTenpoIdx
    Select Case cfMkArraySearchData(xSql, xCnt, xArr, False)
        Case SQL_NG
            'ｴﾗｰ
            Call csOutputLogTxt(err.number,"afGetTenpoName(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPGID)
            apMeisaiMsgCd = SQL_NG
            Exit Function
        Case SQL_DATA_NONE
            '検索ﾃﾞｰﾀ無し
            apMeisaiMsgCd = SQL_DATA_NONE
            Exit Function
    End Select
    
    '店舗情報設定
    apstrTenpoName = xArr(0, 0)
    apstrPTenpoCd = xArr(1, 0)
    
    afGetTenpoInfo = True
    
End Function
%>

<%
Function afGetKigyoInfo()
'************************************************************************
'*  関数名　　: Function afGetKigyoInfo() 
'*  機能概要　: 企業情報を取得する
'*  引数　　　: なし
'*  戻り値    : 成功時 true / 失敗時 false
'*  備考　　　:
'*  更新履歴　: Rev 12.5.7 新勤怠管理3次フェーズ対応 by 池松
'************************************************************************
Dim xSql
Dim xCnt
Dim xArr()
    
    afGetKigyoInfo = False

    '企業名他、企業情報を取得する
    xSql = ""
    xSql = xSql & " SELECT 企業略称, 決算月, 決算日, 年度ﾌﾗｸﾞ, 月度ﾌﾗｸﾞ FROM M_企業 "
    xSql = xSql & " WHERE 企業CD = " & apstrPKigyoCd
    Select Case cfMkArraySearchData(xSql, xCnt, xArr, False)
        Case SQL_NG
            'ｴﾗｰ
            Call csOutputLogTxt(err.number,"afGetKigyoName(meisai.asp):" & _
							    err.Description & "【SQL】" & xSql, "Error", apstrPGID)
            apMeisaiMsgCd = SQL_NG
            Exit Function
        Case SQL_DATA_NONE
            '検索ﾃﾞｰﾀ無し
            apMeisaiMsgCd = SQL_DATA_NONE
            Exit Function
    End Select
    
    '企業情報設定
    apstrKigyoName = xArr(0, 0)
	apstrSKessanM = xArr(1, 0)
	apstrSKessanD = xArr(2, 0)
	apintSNendoFlg = xArr(3, 0)
	apintSGatudoFlg = xArr(4, 0)
    
    afGetKigyoInfo = True
    
End Function
%>

<%
Sub asGetTermRange()
'************************************************************************
'*  関数名　　: Sub asGetTermRange() 
'*  機能概要　: 対象期間・予測期間を取得する
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.5.7 新勤怠管理3次フェーズ対応 by 池松
'************************************************************************
Dim xCondition      '検索条件【0:月度 / 1:期間】
Dim xGatsudo		'月度開始～終了日算出用変数
Dim xPastRange      '過去xヶ月
Dim xDateF			'月度開始日
Dim xDateT			'月度終了日
Dim xPastGatsudo    '過去xヶ月前の月度
Dim xFYear			'FROM年 - yyyy/mm/dd生成用変数
Dim xFMonth		    'FROM月 - yyyy/mm/dd生成用変数
Dim xFDay			'FROM日 - yyyy/mm/dd生成用変数
Dim xTYear			'TO年   - yyyy/mm/dd生成用変数
Dim xTMonth	    	'TO月   - yyyy/mm/dd生成用変数
Dim xTDay			'TO日   - yyyy/mm/dd生成用変数

    '初期値設定
	apstrHeaderTai = ""
	apstrHeaderYos = ""
	xCondition = CStr(Request("rdoEstimateRange"))

	'検索条件により設定値を判定する
	If xCondition = "0" Then
		'検索条件 = 月度
		'(1) 対象期間
		xFYear = Request("selTaisyo_Year") 
		xFMonth = Right("00" & Request("selTaisyo_Month"), 2)
		
		'月度開始日～終了日取得
		xGatsudo = xFYear & "/" & xFMonth
		Call csChangeGetudo(xGatsudo,apstrSKessanM,apstrSKessanD,apintSNendoFlg,apintSGatudoFlg,xDateF,xDateT)
		
		'FROM / TO設定
		apstrPTaisyoF = xDateF
		apstrPTaisyoT = xDateT
		
		'ﾍｯﾀﾞ文言設定
		apstrHeaderTai = xFYear & "年" & xFMonth & "月度"
		
		'(2) 予測期間
		xFYear = Request("selGatsudoY") 
		xFMonth = Right("00" & Request("selGatsudoM"), 2)
		xPastRange = Request("selPastRange")
		
		'月度開始日～終了日取得
		xGatsudo = xFYear & "/" & xFMonth
		Call csChangeGetudo(xGatsudo,apstrSKessanM,apstrSKessanD,apintSNendoFlg,apintSGatudoFlg,xDateF,xDateT)
		
		'xヶ月前の月度開始日を求める
		'「当月含む」ため、-1ヶ月、かつ過去日を求めたいので-1掛ける
		xPastRange = (CInt(xPastRange) - 1) * -1
		
		'FROM / TO設定
		apstrPYosokuF = CStr(DateAdd("m", xPastRange, xDateF))
		apstrPYosokuT = xDateT
		
		'ﾍｯﾀﾞ文言設定
		'ｘか月前の月度を取得
		Call csGetGetudo(apstrPYosokuF,apstrSKessanD,apintSGatudoFlg,xPastGatsudo)
		apstrHeaderYos = Left(xPastGatsudo, 4) & "年" & Right(xPastGatsudo, 2) & "月度"
		
		'FROMとTOが同じ場合、"～"以降を表示しない
		If xGatsudo <> xPastGatsudo Then
			apstrHeaderYos = apstrHeaderYos & " ～ " & xFYear & "年" & xFMonth & "月度"
		End If
	Else
		'検索条件 = 期間
		'(1) 対象期間
		xFYear = Request("selFromYearT")
		xFMonth = Right("00" & Request("selFromMonthT"), 2)
		xFDay = Right("00" & Request("selFromDayT"), 2)
		
		xTYear = Request("selToYearT")
		xTMonth = Right("00" & Request("selToMonthT"), 2)
		xTDay = Right("00" & Request("selToDayT"), 2)
		
		'FROM / TO設定
		apstrPTaisyoF = xFYear & "/" & xFMonth & "/" & xFDay
		apstrPTaisyoT = xTYear & "/" & xTMonth & "/" & xTDay
		
		'ﾍｯﾀﾞ文言設定
		apstrHeaderTai = xFYear & "年" & xFMonth & "月" & xFDay & "日" & _
						 "(" & weekdayname(CInt(weekday(apstrPTaisyoF)),True) & ")"
		
		'FROMとTOが同じ場合、"～"以降を表示しない
		If apstrPTaisyoF <> apstrPTaisyoT Then
			apstrHeaderTai = apstrHeaderTai & " ～ " & _
			                 xTYear & "年" & xTMonth & "月" & xTDay & "日" & _
			                 "(" & weekdayname(CInt(weekday(apstrPTaisyoT)),True) & ")"
		End If
		
		'(2) 予測期間
		xFYear = Request("selFromYearY")
		xFMonth = Right("00" & Request("selFromMonthY"), 2)
		xFDay = Right("00" & Request("selFromDayY"), 2)
		
		xTYear = Request("selToYearY")
		xTMonth = Right("00" & Request("selToMonthY"), 2)
		xTDay = Right("00" & Request("selToDayY"), 2)
		
		'FROM / TO設定
		apstrPYosokuF = xFYear & "/" & xFMonth & "/" & xFDay
		apstrPYosokuT = xTYear & "/" & xTMonth & "/" & xTDay
		
		'ﾍｯﾀﾞ文言設定
		apstrHeaderYos = xFYear & "年" & xFMonth & "月" & xFDay & "日" & _
						 "(" & weekdayname(CInt(weekday(apstrPYosokuF)),True) & ")"
		
		'FROMとTOが同じ場合、"～"以降を表示しない
		If apstrPYosokuF <> apstrPYosokuT Then
			apstrHeaderYos = apstrHeaderYos & " ～ " & _
			                 xTYear & "年" & xTMonth & "月" & xTDay & "日" & _
			                 "(" & weekdayname(CInt(weekday(apstrPYosokuT)),True) & ")"
		End If
	End If
End Sub
%>

<%
Function afGetAnalyzeItem()
'************************************************************************
'*  関数名　　: Function afGetAnalyzeItem() 
'*  機能概要　: 分析金額の取得(M_売上基本より)
'*  引数　　　: なし
'*  戻り値    : 成功時 true / 失敗時 false
'*  備考　　　:
'*  更新履歴　: Rev 12.5.7 新勤怠管理3次フェーズ対応  by 池松
'************************************************************************
Dim xSql	'SQL文字列
Dim xCnt	'取得件数
Dim xArr()	'取得データ配列

	'初期化
	afGetAnalyzeItem = False
	
	'SQL作成
	xSql =        "SELECT DISTINCT 分析金額 "
	xSql = xSql & "FROM M_店舗 "
	xSql = xSql & "LEFT JOIN M_売上基本 ON M_店舗.企業CD = M_売上基本.企業CD "
	xSql = xSql & "WHERE " 
	xSql = xSql & "M_店舗.企業CD = " & apstrPKigyoCd & " "	
	'SQL実行
	Select Case cfMkArraySearchData(xSql,xCnt,xArr,False)
		Case SQL_NG
			'ｴﾗｰ
			Call csOutputLogTxt(err.number,"afGetAnalyzeItem(meisai.asp):" & _
				 err.Description & "【SQL】" & xSql, "Error", apstrPGID)
			apMeisaiMsgCd = SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			'検索データなし ⇒ 「売上基本マスタに必要なデータが存在しません」
			apMeisaiMsgCd = 6
		Case SQL_SUCCESS
			'データ取得成功 ⇒ 取得項目をセット
			If Not isNull(xArr(0,0)) Then
				apstrAnalyzeItem = CStr(xArr(0,0))
			Else
				'設定がない場合はデータ無しエラー
				apMeisaiMsgCd = 6
				Exit Function
			End If
	End Select
	
	'戻り値設定
	afGetAnalyzeItem = True
End Function
%>

<%
Function afGetMeisaiData()
'************************************************************************
'*  関数名　　: Function GetMeisaiData() 
'*  機能概要　: 明細表示用データ配列を生成する
'*  引数　　　: なし
'*  戻り値    : 成功時 true / 失敗時 false
'*  備考　　　:
'*  更新履歴　: Rev 12.5.7 新勤怠管理3次フェーズ対応 by 池松
'************************************************************************
Dim xArrZenYosoku()          '前年予測取得データ配列
Dim xArrZenJisseki()         '前年実績取得データ配列
Dim xArrYosan()              '当年予算取得データ配列
Dim xArrYosoku()	         '当年予測取得データ配列
Dim xArrHoliday()            '祝祭日取得データ配列
Dim xArrHolidayAndBHoliday() '祝日祝前日取得データ配列

Dim xResultGetZenYk   '前年予測データ取得結果(データ0件時、SQL_DATA_NONE)
Dim xResultGetZenJs   '前年実績データ取得結果(データ0件時、SQL_DATA_NONE)
Dim xResultGetYk      '当年予測データ取得結果(データ0件時、SQL_DATA_NONE)
Dim xResultGetYs      '当年予算データ取得結果(データ0件時、SQL_DATA_NONE)

Dim xDayRange         '対象期間範囲
Dim xZenFrom		  '前年同曜日対象範囲(FROM)
Dim xZenTo			  '前年同曜日対象範囲(TO)
Dim xMargin           '前年同曜日の日付と当年の日付の差

Dim xRate		      '比率計項目算出用変数

Dim xIdx		      'ループカウンタ
Dim xIdx2             'ループカウンタ
	
	
	afGetMeisaiData = False
	
'☆★☆ 前年同曜日の期間の範囲を取得する ☆★☆
	'対象期間の日付の間隔を取得
	xDayRange = DateDiff("d", apstrPTaisyoF, apstrPTaisyoT)
	
	'前年の対象期間開始日を取得
	Dim xTempFDay
	xTempFDay = DateAdd("yyyy", -1, apstrPTaisyoF)
	
	'前年同曜日範囲(FROM)設定
	'当年対象日初日と曜日が同じ前年の日付を設定
	For xIdx = 0 To 6
		'同じ曜日の日付が見つかるまで、期間開始日から1日ずつ加算していく
		xTempFDay = CStr(DateAdd("d", 1, xTempFDay))
		If WeekDay(apstrPTaisyoF) = WeekDay(xTempFDay) Then
			xZenFrom = xTempFDay
			xMargin = xIdx + 1
			Exit For
		Else
			xZenFrom = xTempFDay
			xMargin = xIdx + 1
		End If
	Next
	
	'前年同曜日範囲(TO)設定
	'FROM + 対象期間の日付の間隔
	xZenTo = CStr(DateAdd("d", xDayRange, xZenFrom))
	
	
'☆★☆ 明細表示用データ取得 ☆★☆
	' 前年同曜日予測金額取得
	If Not afGetYosokuKingaku(xArrZenYosoku, xResultGetZenYk, xZenFrom, xZenTo, xMargin) Then
	    Exit Function
	End If
	
	' 前年同曜日実績金額取得
	If Not afGetJissekiKingaku(xArrZenJisseki, xResultGetZenJs, xZenFrom, xZenTo, xMargin) Then
	    Exit Function
	End If
	
	' 当年予算金額取得
	If Not afGetYosanKingaku(xArrYosan, xResultGetYs, apstrPTaisyoF, apstrPTaisyoT) Then
	    Exit Function
	End If
	
	' 当年予測金額取得
	If Not afGetYosokuKingaku(xArrYosoku, xResultGetYk, apstrPTaisyoF, apstrPTaisyoT, xMargin) Then
	    Exit Function
	End If

	'祝祭日取得
	If Not afGetHolidayData(xArrHoliday) Then
		Exit Function
	End If

    '祝日祝前日取得
	If Not afGetHolidayAndBHolidayKubun(xArrHolidayAndBHoliday) Then
		Exit Function
	End If

	'明細用データ配列サイズの定義
	ReDim apMeisaiData(P_CON_ITEM_ROW_NUM, xDayRange + 1)
	
'☆★☆ 明細表示配列生成(合計行) ☆★☆
	'合計値行の設定
	apMeisaiData(P_CON_COL_YOSOKU_Z, 0) = xArrZenYosoku(2, 0)
	apMeisaiData(P_CON_COL_JISSEKI_Z, 0) = xArrZenJisseki(2, 0)
	
	apMeisaiData(P_CON_COL_TASSEI_Z, 0) = "0.0"
	
	'前年達成率は前年予測合計が0でない場合のみ算出
	If CStr(apMeisaiData(P_CON_COL_YOSOKU_Z, 0)) <> "0" Then
	    xRate = CCur(apMeisaiData(P_CON_COL_JISSEKI_Z, 0)) / _
				CCur(apMeisaiData(P_CON_COL_YOSOKU_Z, 0)) * 100
	    apMeisaiData(P_CON_COL_TASSEI_Z, 0) = cfRoundFormatNumber(xRate, 1)
	End If
	
	apMeisaiData(P_CON_COL_YOSAN, 0) = xArrYosan(2, 0)
	apMeisaiData(P_CON_COL_TASSEI, 0) = xArrYosan(4, 0)
	apMeisaiData(P_CON_COL_YOSOKU, 0) = xArrYosoku(2, 0)
	
	
'☆★☆ 明細表示配列生成(日次行) ☆★☆
	'明細用データ配列にデータを詰める(0行目は合計行なので、カウンタは1よりスタート)
	For xIdx = 1 To UBound(apMeisaiData, 2)
	    
	    ' (1)、(2) 日付、曜日、曜日CD(反映処理JavaScript処理用)、曜日文字色スタイル
	    apMeisaiData(P_CON_COL_DATE, xIdx) = CStr(DateAdd("d", xIdx - 1, apstrPTaisyoF))
	    apMeisaiData(P_CON_COL_WEEKDAY_NAME, xIdx) = WeekDayName(WeekDay(apMeisaiData(0, xIdx)), True)
	    apMeisaiData(P_CON_COL_WEEKDAY_CD, xIdx) = WeekDay(apMeisaiData(0, xIdx))
        apMeisaiData(P_CON_COL_DATE_CSS, xIdx) = "colorWeekday" & CStr(apMeisaiData(P_CON_COL_WEEKDAY_CD, xIdx))
        
		' (3) 前年同曜日予測金額
		apMeisaiData(P_CON_COL_YOSOKU_Z, xIdx) = "0"
		
		'データ無し時は詰替処理をしない
		If xResultGetZenYk <> SQL_DATA_NONE Then
			For xIdx2 = 0 To UBound(xArrZenYosoku, 2)
				'取得売上日から算出した当年売上日(売上日-xMarginの1年後)が明細の日付と一致する場合、値をセット
				If apMeisaiData(P_CON_COL_DATE, xIdx) = CStr(xArrZenYosoku(3, xIdx2)) Then
					apMeisaiData(P_CON_COL_YOSOKU_Z, xIdx) = xArrZenYosoku(1, xIdx2)
					Exit For
				End If
			Next
		End If
		
		' (4)、(5) 前年実績金額、前年達成率
		apMeisaiData(P_CON_COL_JISSEKI_Z, xIdx) = "0"
		apMeisaiData(P_CON_COL_TASSEI_Z, xIdx) = "0.0"
		
		'データ無し時は詰替処理をしない
		If xResultGetZenJs <> SQL_DATA_NONE Then
			For xIdx2 = 0 To UBound(xArrZenJisseki, 2)
				'取得売上日から算出した当年売上日(売上日-xMarginの1年後)が明細の日付と一致する場合、値をセット
				If apMeisaiData(P_CON_COL_DATE, xIdx) = CStr(xArrZenJisseki(3, xIdx2)) Then
					apMeisaiData(P_CON_COL_JISSEKI_Z, xIdx) = xArrZenJisseki(1, xIdx2)
					
					'達成率は前年予測が0でない場合のみ算出
					If CStr(apMeisaiData(P_CON_COL_YOSOKU_Z, xIdx)) <> "0" Then
					    xRate = CCur(apMeisaiData(P_CON_COL_JISSEKI_Z, xIdx)) / _
								CCur(apMeisaiData(P_CON_COL_YOSOKU_Z, xIdx)) * 100
					    apMeisaiData(P_CON_COL_TASSEI_Z, xIdx) = cfRoundFormatNumber(xRate, 1)
					End If
					
					Exit For
				End If
			Next
		End If
		
		
		' (6)、(7) 当年予算金額、予算×曜日別達成率
		apMeisaiData(P_CON_COL_YOSAN, xIdx) = "0"
		apMeisaiData(P_CON_COL_TASSEI, xIdx) = "0"
		
		'データ無し時は詰替処理をしない
		If xResultGetYs <> SQL_DATA_NONE Then
			For xIdx2 = 0 To UBound(xArrYosan, 2)
			    If apMeisaiData(P_CON_COL_DATE, xIdx) = CStr(xArrYosan(0, xIdx2)) Then
					'売上日が明細の日付と一致する場合、値をセット
					apMeisaiData(P_CON_COL_YOSAN, xIdx) = xArrYosan(1, xIdx2)
					apMeisaiData(P_CON_COL_TASSEI, xIdx) = xArrYosan(3, xIdx2)
					Exit For
			    End If
			Next
		End If
		
		
		' (8)、(9) 当年予測金額、構成比
		apMeisaiData(P_CON_COL_YOSOKU, xIdx) = "0"
		apMeisaiData(P_CON_COL_KOUSEIHI, xIdx) = "0.0"
		
		'データ無し時は詰替処理をしない
		If xResultGetYk <> SQL_DATA_NONE Then
			For xIdx2 = 0 To UBound(xArrYosoku, 2)
			    If apMeisaiData(P_CON_COL_DATE, xIdx) = CStr(xArrYosoku(0, xIdx2)) Then
					'売上日が明細の日付と一致する場合、値をセット
					apMeisaiData(P_CON_COL_YOSOKU, xIdx) = xArrYosoku(1, xIdx2)
					
					'構成比は、合計が0以外の場合のみ算出
					If CStr(apMeisaiData(P_CON_COL_YOSOKU, 0)) <> "0" Then
					    xRate = CCur(apMeisaiData(P_CON_COL_YOSOKU, xIdx)) / CCur(apMeisaiData(P_CON_COL_YOSOKU, 0)) * 100
					    apMeisaiData(P_CON_COL_KOUSEIHI, xIdx) = cfRoundFormatNumber(xRate, 1)
					End If
					
					Exit For
			    End If
			Next
		End If

		' (10) 曜日文字色スタイル → 祝祭日の場合、クラスを設定し直す
		For xIdx2 = 0 To UBound(xArrHoliday, 2)
			If apMeisaiData(P_CON_COL_DATE, xIdx) = xArrHoliday(0, xIdx2) Then
			    apMeisaiData(P_CON_COL_DATE_CSS, xIdx) = "colorHoliday"
			    Exit For
			End If
		Next

        '(11) ポータル設定を加味した曜日区分をセット
        apMeisaiData(P_CON_COL_BUNSEKI_WEEKDAY_CD, xIdx) = apMeisaiData(P_CON_COL_WEEKDAY_CD, xIdx)
        Select Case xArrHolidayAndBHoliday(0, xIdx - 1)
        Case 0 '平日（祝日、祝前日、休日でない）
        Case 1 '祝日
            If aplngHolidaysYoubiKubun = 0 Then
                '考慮しない
            Else
                '祝日売上分析曜日区分
                apMeisaiData(P_CON_COL_BUNSEKI_WEEKDAY_CD, xIdx) = aplngHolidaysYoubiKubun
            End If
        Case 2 '祝前日
            If aplngBHolidaysYoubiKubun = 0 Then
                '考慮しない
            Else
                '祝前日売上分析曜日区分
                apMeisaiData(P_CON_COL_BUNSEKI_WEEKDAY_CD, xIdx) = aplngBHolidaysYoubiKubun
            End If
        Case 3 '祝日祝前日
            If aplngHolidaysAndBHolidaysYoubiKubun = 0 Then
                '考慮しない
            Else
                '祝前日売上分析曜日区分
                apMeisaiData(P_CON_COL_BUNSEKI_WEEKDAY_CD, xIdx) = aplngHolidaysAndBHolidaysYoubiKubun
            End If
        End Select

	Next
	
	afGetMeisaiData = True
End Function
%>
<%
Function afGetSettingHolidaysKubun(ByVal vKigyoCd)
'************************************************************************
'*  関数名　　: function afGetSettingHolidaysKubun() 
'*  機能概要　: 祝日売上分析曜日区分、祝前日売上分析曜日区分、祝日かつ祝前日売上分析曜日区分を取得する
'*  引数　　　: vKigyoCd   :企業CD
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
    xSql = xSql & "   ,ISNULL(M_環境設定.祝日かつ祝前日売上分析曜日区分, 0) "
    xSql = xSql & " FROM M_環境設定_売上_基本設定 AS M_環境設定 WITH(NOLOCK) "
	xSql = xSql & " WHERE M_環境設定.企業CD = ? "
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)  '企業CD:Numeric(8, 0)

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xCnt, xArr, "afGetSettingHolidaysKubun(meisai.asp)", SESSION("PROCID"), false)
    Select Case xResultCode
    Case SQL_SUCCESS
        aplngHolidaysYoubiKubun  = cfTryCLng(xArr(0,0), 0)              '祝日売上分析曜日区分
        aplngBHolidaysYoubiKubun = cfTryCLng(xArr(1,0), 0)              '祝前日売上分析曜日区分
        aplngHolidaysAndBHolidaysYoubiKubun = cfTryCLng(xArr(2,0), 0)   '祝日かつ祝前日売上分析曜日区分  
    Case SQL_DATA_NONE
        aplngHolidaysYoubiKubun  = 0
        aplngBHolidaysYoubiKubun = 0
        aplngHolidaysAndBHolidaysYoubiKubun = 0
    Case Else
    'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apMeisaiMsgCd = SQL_NG
        Else
            apMeisaiMsgCd = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

	afGetSettingHolidaysKubun = True

End function
%>
<%
Function afGetYosokuKingaku(ByRef xArrResult, ByRef xGetResult, xFrom, xTo, xMargin)
'************************************************************************
'*  関数名　　: Function afGetYosokuKingaku() 
'*  機能概要　: 予測金額データ取得処理
'*  引数　　　: xArrResult 取得データ格納用配列
'*            : xGetResult 取得結果(取得データ0件時、SQL_DATA_NONE)
'*            : xFrom      取得期間(FROM)
'*            : xTo        取得期間(TO)
'*            : xMargin    前年日と当年日の間隔
'*                         (前年同曜日の売上日に対応する当年度売上日を算出するため)
'*  戻り値    : 成功時 true / 失敗時 false　
'*  備考　　　:
'*  更新履歴　: Rev 12.5.7 新勤怠管理3次フェーズ対応 by 池松
'************************************************************************
Dim xSql
Dim xCnt

	afGetYosokuKingaku = False
	
	'売上日、予測金額、予測金額合計、売上日に対する1年後で同曜日の売上日(※)を取得する
	'(※) Ex)取得売上日：2011/05/03(火) の場合、1年後同曜日売上日：2012/05/01(火)
	
	'SQL作成
	xSql =        "SELECT "
	xSql = xSql & "  売上日 "
	xSql = xSql & "  ,ISNULL(金額, 0) as 金額 "
	xSql = xSql & "  ,ISNULL(予測合計, 0) as 予測合計 "
	xSql = xSql & " ,CONVERT(VARCHAR, DATEADD(year, 1, DATEADD(day, " & xMargin & " * -1, 売上日)), 111) as 当年売上日 "
	xSql = xSql & "FROM "
	'過去実績取得のため、共通関数使用(日別データ)
	xSql = xSql & cfGetJissekiDataSubQuery("A_日別売上予測F", xFrom, xTo, apintFcKbn, _
									       aplngKigyoCd, apstrLogonId, 0, apstrPKigyoCd, apstrPTenpoIdx, "", False) 
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & "   (SELECT 企業CD, 店舗CD, SUM(金額) as 予測合計 "
	xSql = xSql & "    FROM "
	'過去実績取得のため、共通関数使用(合計)
	xSql = xSql & cfGetJissekiDataSubQuery("A_日別売上予測F", xFrom, xTo, apintFcKbn, _
	                                       aplngKigyoCd, apstrLogonId, 0, apstrPKigyoCd, apstrPTenpoIdx, "", False)
	xSql = xSql & "    WHERE "
	xSql = xSql & "         企業CD = " & apstrPKigyoCd
	xSql = xSql & "      AND 店舗CD = " & apstrPTenpoCd
	xSql = xSql & "      AND 売上日 >= '" & xFrom & "' "
	xSql = xSql & "      AND 売上日 <= '" & xTo & "' "
	xSql = xSql & "    GROUP BY 企業CD, 店舗CD "
	xSql = xSql & "   ) 金額合計 "
	xSql = xSql & " ON "
	xSql = xSql & "      金額合計.企業CD = A_日別売上予測F.企業CD "
	xSql = xSql & "  AND 金額合計.店舗CD = A_日別売上予測F.店舗CD "
	xSql = xSql & "WHERE "
	xSql = xSql & "      A_日別売上予測F.企業CD = " & apstrPKigyoCd
	xSql = xSql & "  AND A_日別売上予測F.店舗CD = " & apstrPTenpoCd
	xSql = xSql & "  AND A_日別売上予測F.売上日 >= '" & xFrom & "' "
	xSql = xSql & "  AND A_日別売上予測F.売上日 <= '" & xTo & "' "
	'SQL実行
	Select Case cfMkArraySearchData(xSql,xCnt,xArrResult,False)
		Case SQL_NG
			'ｴﾗｰ
			Call csOutputLogTxt(err.number,"afGetYosokuKingaku(meisai.asp):" & _
				 err.Description & "【SQL】" & xSql, "Error", apstrPGID)
			apMeisaiMsgCd = SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			xGetResult = SQL_DATA_NONE
			'データが1件も取得できない場合は合計用(0)にダミーデータを設定
			Redim xArrResult(2, 0)
			xArrResult(0, 0) = "9999/99/99"
			xArrResult(1, 0) = 0
			xArrResult(2, 0) = 0
	End Select

	afGetYosokuKingaku = True
End Function
%>

<%
Function afGetJissekiKingaku(ByRef xArrResult, ByRef xGetResult, xFrom, xTo, xMargin)
'************************************************************************
'*  関数名　　: Function afGetJissekiKingaku() 
'*  機能概要　: 実績金額データ取得処理
'*  引数　　　: xArrResult 取得データ格納用配列
'*            : xGetResult 取得結果(取得データ0件時、SQL_DATA_NONE)
'*            : xFrom      取得期間(FROM)
'*            : xTo        取得期間(TO)
'*            : xMargin    前年日と当年日の間隔
'*                         (前年同曜日の売上日に対応する当年度売上日を算出するため)
'*  戻り値    : 成功時 true / 失敗時 false
'*  備考　　　:
'*  更新履歴　: Rev 12.5.7 新勤怠管理3次フェーズ対応 by 池松
'************************************************************************
Dim xSql
Dim xCnt
Dim xColNm

	afGetJissekiKingaku = False
	
	'売上日、実績金額、実績金額合計、売上日に対する1年後で同曜日の売上日(※)を取得する
	'(※) Ex)取得売上日：2011/05/03(火) の場合、1年後同曜日売上日：2012/05/01(火)
	
	'取得カラム名設定
	Select Case apstrAnalyzeItem
		Case "0" '総売上(税込)
			xColNm = " 総売上 + 消費税 "
		Case "1" '総売上(税抜)
			xColNm = " 総売上 "
		Case "2" '純売上(税込)
			xColNm = " 純売上 + 消費税 "
		Case "3" '純売上(税抜)
			xColNm = " 純売上 "
	End Select
	
	'SQL作成
	xSql =        "SELECT "
	xSql = xSql & "  売上日 "
	xSql = xSql & "  ,ISNULL(" & xColNm & ", 0) as 金額 "
	xSql = xSql & "  ,ISNULL(実績合計, 0) as 実績合計 "
	xSql = xSql & " ,CONVERT(VARCHAR, DATEADD(year, 1, DATEADD(day, " & xMargin & " * -1, 売上日)), 111) as 当年売上日 "
	xSql = xSql & "FROM "
	'過去実績取得のため、共通関数使用(日別データ)
	xSql = xSql & cfGetJissekiDataSubQuery("A_日別売上F", xFrom, xTo, apintFcKbn, _
									       aplngKigyoCd, apstrLogonId, 0, apstrPKigyoCd, apstrPTenpoIdx, "", False) 
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & "   (SELECT 企業CD, 店舗CD, SUM(" & xColNm & ") as 実績合計 "
	xSql = xSql & "    FROM "
	'過去実績取得のため、共通関数使用(合計)
	xSql = xSql & cfGetJissekiDataSubQuery("A_日別売上F", xFrom, xTo, apintFcKbn, _
	                                       aplngKigyoCd, apstrLogonId, 0, apstrPKigyoCd, apstrPTenpoIdx, "", False)
	xSql = xSql & "    WHERE "
	xSql = xSql & "         企業CD = " & apstrPKigyoCd
	xSql = xSql & "      AND 店舗CD = " & apstrPTenpoCd
	xSql = xSql & "      AND 売上日 >= '" & xFrom & "' "
	xSql = xSql & "      AND 売上日 <= '" & xTo & "' "
	xSql = xSql & "    GROUP BY 企業CD, 店舗CD "
	xSql = xSql & "   ) 金額合計 "
	xSql = xSql & " ON "
	xSql = xSql & "      金額合計.企業CD = A_日別売上F.企業CD "
	xSql = xSql & "  AND 金額合計.店舗CD = A_日別売上F.店舗CD "
	xSql = xSql & "WHERE "
	xSql = xSql & "      A_日別売上F.企業CD = " & apstrPKigyoCd
	xSql = xSql & "  AND A_日別売上F.店舗CD = " & apstrPTenpoCd
	xSql = xSql & "  AND A_日別売上F.売上日 >= '" & xFrom & "' "
	xSql = xSql & "  AND A_日別売上F.売上日 <= '" & xTo & "' "
	'SQL実行
	Select Case cfMkArraySearchData(xSql,xCnt,xArrResult,False)
		Case SQL_NG
			'ｴﾗｰ
			Call csOutputLogTxt(err.number,"afGetJissekiKingaku(meisai.asp):" & _
				 err.Description & "【SQL】" & xSql, "Error", apstrPGID)
			apMeisaiMsgCd = SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			xGetResult = SQL_DATA_NONE
			'データが1件も取得できない場合は合計用(0)にダミーデータを設定
			Redim xArrResult(2, 0)
			xArrResult(0, 0) = "9999/99/99"
			xArrResult(1, 0) = 0
			xArrResult(2, 0) = 0
	End Select

	afGetJissekiKingaku = True
End Function
%>

<%
Function afGetYosanKingaku(ByRef xArrResult, ByRef xGetResult, xFrom, xTo)
'************************************************************************
'*  関数名　　: Function afGetYosanKingaku() 
'*  機能概要　: 予算金額データ取得処理
'*  引数　　　: xArrResult 取得データ格納用配列
'*            : xGetResult 取得結果(取得データ0件時、SQL_DATA_NONE)
'*            : xFrom      取得期間(FROM)
'*            : xTo        取得期間(TO)
'*  戻り値    : 成功時 true / 失敗時 false
'*  備考　　　:
'*  更新履歴　: Rev 12.5.7 新勤怠管理3次フェーズ対応 by 池松
'************************************************************************
Dim xSql
Dim xCnt

	afGetYosanKingaku = False
	
	'売上日、当年予算金額、当年予算合計金額、
	'予算×曜日別達成率金額、予算×達成率金額合計を取得する
	
	'SQL作成
	xSql =        "SELECT "
	xSql = xSql & "  売上日 "
	xSql = xSql & "  ,ISNULL(金額, 0) as 金額 "
	xSql = xSql & "  ,ISNULL(予算合計, 0) as 予算合計 "
	xSql = xSql & "  ,ROUND( "
	xSql = xSql & "      CASE "
    xSql = xSql & "        (CASE Z.祝日祝前日区分 WHEN 0 THEN Z.曜日区分 "
    xSql = xSql & "           WHEN 1 THEN "
    If aplngHolidaysYoubiKubun = 0 Then
        xSql = xSql & " Z.曜日区分 " '考慮しない
    Else
        xSql = xSql & aplngHolidaysYoubiKubun
    End If
    xSql = xSql & "           WHEN 2 THEN "
    If aplngBHolidaysYoubiKubun = 0 Then
        xSql = xSql & " Z.曜日区分 " '考慮しない
    Else
        xSql = xSql & aplngBHolidaysYoubiKubun
    End If
    xSql = xSql & "           WHEN 3 THEN "
    If aplngHolidaysAndBHolidaysYoubiKubun = 0 Then
        xSql = xSql & " Z.曜日区分 " '考慮しない
    Else
        xSql = xSql & aplngHolidaysAndBHolidaysYoubiKubun
    End If
    xSql = xSql & "         END) "
    xSql = xSql & "         WHEN 1 THEN 金額 * " & apWeekDayRatio(0)
	xSql = xSql & "         WHEN 2 THEN 金額 * " & apWeekDayRatio(1)
	xSql = xSql & "         WHEN 3 THEN 金額 * " & apWeekDayRatio(2)
	xSql = xSql & "         WHEN 4 THEN 金額 * " & apWeekDayRatio(3)
	xSql = xSql & "         WHEN 5 THEN 金額 * " & apWeekDayRatio(4)
	xSql = xSql & "         WHEN 6 THEN 金額 * " & apWeekDayRatio(5)
	xSql = xSql & "         ELSE        金額 * " & apWeekDayRatio(6)
	xSql = xSql & "     END, 0) as 達成率金額 "
	xSql = xSql & "  ,ISNULL(達成率合計, 0) as 達成率合計 "
	xSql = xSql & "FROM "
	'過去実績取得のため、共通関数使用(日別データ)
	xSql = xSql & cfGetJissekiDataSubQuery("A_日別売上予算F", xFrom, xTo, apintFcKbn, _
									       aplngKigyoCd, apstrLogonId, 0, apstrPKigyoCd, apstrPTenpoIdx, "", False)
    xSql = xSql & "    INNER JOIN Z_年月日 AS Z ON A_日別売上予算F.売上日 = Z.年月日 "
	xSql = xSql & "    LEFT JOIN "
	xSql = xSql & "   (SELECT "
	xSql = xSql & "      企業CD "
	xSql = xSql & "     ,店舗CD "
	xSql = xSql & "     ,SUM(金額) as 予算合計 "
	xSql = xSql & "     ,SUM(ROUND( "
	xSql = xSql & "           CASE "
    xSql = xSql & "     (CASE Z.祝日祝前日区分 WHEN 0 THEN Z.曜日区分 "
    xSql = xSql & "           WHEN 1 THEN "
    If aplngHolidaysYoubiKubun = 0 Then
        xSql = xSql & " Z.曜日区分 " '考慮しない
    Else
        xSql = xSql & aplngHolidaysYoubiKubun
    End If
    xSql = xSql & "           WHEN 2 THEN "
    If aplngBHolidaysYoubiKubun = 0 Then
        xSql = xSql & " Z.曜日区分 " '考慮しない
    Else
        xSql = xSql & aplngBHolidaysYoubiKubun
    End If
    xSql = xSql & "           WHEN 3 THEN "
    If aplngHolidaysAndBHolidaysYoubiKubun = 0 Then
        xSql = xSql & " Z.曜日区分 " '考慮しない
    Else
        xSql = xSql & aplngHolidaysAndBHolidaysYoubiKubun
    End If
    xSql = xSql & "       END) "
    xSql = xSql & "                WHEN 1 THEN 金額 * " & apWeekDayRatio(0)
	xSql = xSql & "                WHEN 2 THEN 金額 * " & apWeekDayRatio(1)
	xSql = xSql & "                WHEN 3 THEN 金額 * " & apWeekDayRatio(2)
	xSql = xSql & "                WHEN 4 THEN 金額 * " & apWeekDayRatio(3)
	xSql = xSql & "                WHEN 5 THEN 金額 * " & apWeekDayRatio(4)
	xSql = xSql & "                WHEN 6 THEN 金額 * " & apWeekDayRatio(5)
	xSql = xSql & "                ELSE 金額 * " & apWeekDayRatio(6)
	xSql = xSql & "           END, 0)) as 達成率合計 "
	xSql = xSql & "    FROM "
	'過去実績取得のため、共通関数使用(合計)
	xSql = xSql & cfGetJissekiDataSubQuery("A_日別売上予算F", xFrom, xTo, apintFcKbn, _
	                                       aplngKigyoCd, apstrLogonId, 0, apstrPKigyoCd, apstrPTenpoIdx, "", False)
    xSql = xSql & "    INNER JOIN Z_年月日 AS Z ON A_日別売上予算F.売上日 = Z.年月日 "
	xSql = xSql & "    WHERE "
	xSql = xSql & "         企業CD = " & apstrPKigyoCd
	xSql = xSql & "      AND 店舗CD = " & apstrPTenpoCd
	xSql = xSql & "      AND 売上日 >= '" & xFrom & "' "
	xSql = xSql & "      AND 売上日 <= '" & xTo & "' "
	xSql = xSql & "    GROUP BY 企業CD, 店舗CD "
	xSql = xSql & "   ) 金額合計 "
	xSql = xSql & " ON "
	xSql = xSql & "      金額合計.企業CD = A_日別売上予算F.企業CD "
	xSql = xSql & "  AND 金額合計.店舗CD = A_日別売上予算F.店舗CD "
	xSql = xSql & "WHERE "
	xSql = xSql & "      A_日別売上予算F.企業CD = " & apstrPKigyoCd
	xSql = xSql & "  AND A_日別売上予算F.店舗CD = " & apstrPTenpoCd
	xSql = xSql & "  AND A_日別売上予算F.売上日 >= '" & xFrom & "' "
	xSql = xSql & "  AND A_日別売上予算F.売上日 <= '" & xTo & "' "
	'SQL実行
	Select Case cfMkArraySearchData(xSql,xCnt,xArrResult,False)
		Case SQL_NG
			'ｴﾗｰ
			Call csOutputLogTxt(err.number,"afGetYosanKingaku(meisai.asp):" & _
				 err.Description & "【SQL】" & xSql, "Error", apstrPGID)
			apMeisaiMsgCd = SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			xGetResult = SQL_DATA_NONE
			'データが1件も取得できない場合は合計用(0)にダミーデータを設定
			Redim xArrResult(4, 0)
			xArrResult(0, 0) = "9999/99/99"
			xArrResult(1, 0) = 0
			xArrResult(2, 0) = 0
			xArrResult(3, 0) = 0
			xArrResult(4, 0) = 0
	End Select
	
	afGetYosanKingaku = True
End Function
%>
<%
Function afGetHolidayAndBHolidayKubun(ByRef vArrResult)
'************************************************************************
'*  関数名　　: function afGetSettingHolidaysKubun() 
'*  機能概要　: 祝日祝前日区分を取得する
'*  引数　　　: vArrResult   :取得データ
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************
Dim xSql
Dim xCnt
Dim xResultCode
Dim xParameterList
    
	afGetHolidayAndBHolidayKubun = False

    Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " SELECT Z.祝日祝前日区分 "
    xSql = xSql & " FROM Z_年月日 AS Z WITH(NOLOCK) "
	xSql = xSql & " WHERE 年月日 >= ? "
	xSql = xSql & "   AND 年月日 <= ? "
    Call xParameterList.AddVarchar(apstrPTaisyoF, 10)    '期間FROM
    Call xParameterList.AddVarchar(apstrPTaisyoT, 10)    '期間TO
	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xCnt, vArrResult, "afGetHolidayAndBHolidayKubun(meisai.asp)", SESSION("PROCID"), false)
    Select Case xResultCode
    Case SQL_SUCCESS 
    Case SQL_DATA_NONE
        'データ無し
        Call csOutputSqlLogError_Param("afGetHolidayAndBHolidayKubun(meisai.asp):SQL_DATA_NONE", xSql, xParameterList)
        apMeisaiMsgCd = 5
        Set xParameterList = Nothing
        Exit Function
    Case Else
    'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apMeisaiMsgCd = SQL_NG
        Else
            apMeisaiMsgCd = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

	afGetHolidayAndBHolidayKubun = True

End function
%>
<%
Function afGetHolidayData(ByRef xArrResult)
'************************************************************************
'*  関数名　　: Function afGetHolidayData() 
'*  機能概要　: 祝祭日取得処理
'*  引数　　　: xArrResult 取得データ格納用配列
'*  戻り値    : 成功時 true / 失敗時 false
'*  備考　　　:
'*  更新履歴　: Rev 12.5.7 新勤怠管理3次フェーズ対応 by 池松
'************************************************************************
Dim xSql
Dim xCnt

	afGetHolidayData = False

	'SQL作成
	xSql =        "SELECT "
	xSql = xSql & "  年月日 FROM M_祝祭日 "
	xSql = xSql & "WHERE " 
	xSql = xSql & "      年月日 >= '" & apstrPTaisyoF & "' "
	xSql = xSql & "  AND 年月日 <= '" & apstrPTaisyoT & "' "
	'SQL実行
	Select Case cfMkArraySearchData(xSql,xCnt,xArrResult,False)
		Case SQL_NG
			'ｴﾗｰ
			Call csOutputLogTxt(err.number,"afGetHolidayData(meisai.asp):" & _
				 err.Description & "【SQL】" & xSql, "Error", apstrPGID)
			apMeisaiMsgCd = SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			'データが1件も取得できない場合はループ用にダミーデータを設定
			Redim xArrResult(0, 0)
	End Select

	afGetHolidayData = True
End Function
%>

<%
Sub asUpdateExec()
'************************************************************************
'*  関数名　　: Sub asUpdateExec() 
'*  機能概要　: 更新処理実行
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.5.7 新勤怠管理3次フェーズ対応 by 池松
'************************************************************************
Dim xTaisyoF      '対象期間FROM
Dim xDataCnt      '存在チェック取得データ件数
Dim xArrInput     '予測金額(入力値)
Dim xArrDate	  '売上日
Dim xIdx
 
	' 登録値取得(カンマ区切りで渡されるため分割)
    xArrDate = split(Request("hidFullDate"), ",")
    xArrInput = split(Request("txtYosokuKg"), ",")
    
    '対象期間を設定
    xTaisyoF = Trim(xArrDate(0))
    
    '選択店舗情報取得(店舗Index⇒店舗CDへの変換)
    If Not afGetTenpoInfo Then
        Exit Sub
    End If

    ' (1) 実績テーブルチェック(対象範囲がBK_に掛かる場合、エラーとする)
	If Not cfIsRegistableJissekiTable("A_日別売上予測F", xTaisyoF, apstrPKigyoCd, False) Then
		'指定期間(日付)のデータは入力できません
	    apMeisaiMsgCd = 5
	    Exit Sub
	End If
    
    ' (2) データ登録 or 更新処理(以下、データ件数分ループする)
    'トランザクション開始
	objConn.BeginTrans 
	
    For xIdx = 0 To UBound(xArrDate)
		' (2) - 1 データ存在チェック
		If Not afIsExistYosokuData(xDataCnt, Trim(xArrDate(xIdx))) Then
			Exit Sub
		End If

		If xDataCnt = 0 Then
			'データがない場合、INSERT処理
			If Not afInsert(Trim(xArrDate(xIdx)), Trim(xArrInput(xIdx))) Then
				Exit Sub
			End If
		Else
			'データ存在時、UPDATE処理
			If Not afUpdate(Trim(xArrDate(xIdx)), Trim(xArrInput(xIdx))) Then
				Exit Sub
			End If
		End If
	Next
	
	'コミット
	objConn.CommitTrans
    
    '正常終了時、メッセージコードを設定
    apMeisaiMsgCd = UPDATE_SUCCESS
End Sub
%>

<%
Function afIsExistYosokuData(ByRef xGetDataCnt, xDate)
'************************************************************************
'*  関数名　　: Function afIsExistYosokuData() 
'*  機能概要　: 売上予測Fのデータ存在チェック
'*  引数　　　: xGetDataCnt 取得データ件数
'*            : xDate       売上日
'*  戻り値    : 成功時 true / 失敗時 false
'*  備考　　　:
'*  更新履歴　: Rev 12.5.7 新勤怠管理3次フェーズ対応 by 池松
'************************************************************************
Dim xSql
Dim xArr()

	afIsExistYosokuData = False

	'SQL作成
	xSql =        "SELECT "
	xSql = xSql & "  売上日 FROM A_日別売上予測F "
	xSql = xSql & "WHERE " 
	xSql = xSql & "      企業CD = " & apstrPKigyoCd
	xSql = xSql & "  AND 店舗CD = " & apstrPTenpoCd
	xSql = xSql & "  AND 売上日 = '" & xDate & "' "
	'SQL実行
	Select Case cfMkArraySearchData(xSql,xGetDataCnt,xArr,False)
		Case SQL_NG
			'ｴﾗｰ
			Call csOutputLogTxt(err.number,"afIsExistYosokuData(meisai.asp):" & _
				 err.Description & "【SQL】" & xSql, "Error", apstrPGID)
			apMeisaiMsgCd = SQL_NG
			Exit Function
	End Select

	afIsExistYosokuData = True
End Function
%>

<%
Function afInsert(xDate, xYosokuKg)
'************************************************************************
'*  関数名　　: Function afInsert() 
'*  機能概要　: 売上予測F登録処理
'*  引数　　　: xDate      売上日
'*            : xYosokuKg  予測金額(更新値)
'*  戻り値    : 成功時 true / 失敗時 false
'*  備考　　　:
'*  更新履歴　: Rev 12.5.7 新勤怠管理3次フェーズ対応 by 池松
'************************************************************************
Dim xSql
Dim xCnt

	afInsert = False
	
	'SQL作成
	xSql =        "INSERT INTO A_日別売上予測F "
	xSql = xSql & "  (企業CD, 店舗CD, 売上日, 客数, 金額, ﾕｰｻﾞID, 更新日付) "
	xSql = xSql & "VALUES "
	xSql = xSql & "( "
	xSql = xSql &        apstrPKigyoCd
	xSql = xSql & " ," & apstrPTenpoCd
	xSql = xSql & " ,'" & xDate & "'"
	xSql = xSql & " ,0"
	xSql = xSql & " ," & CCur(xYosokuKg)
	xSql = xSql & " ,'" & apstrLogonId & "'"
	xSql = xSql & " ,'" & cfSetDateTime() & "'"
	xSql = xSql & ")"
	
	'SQL実行
	objConn.EXECUTE xSql, xCnt
    If err<>0 Then
        'エラー発生時、ロールバック
        objConn.RollbackTrans
        Call csOutputLogTxt(err.number,"afInsert(meisai.asp):" & _
							err.Description & "【SQL】" & xSql, "Error", apstrPGID)
		apMeisaiMsgCd = SQL_NG
        Exit Function
    End If
	
	afInsert = True
	
End Function
%>

<%
Function afUpdate(xDate, xYosokuKg)
'************************************************************************
'*  関数名　　: Function afUpdate() 
'*  機能概要　: 売上予測F更新処理
'*  引数　　　: xDate      売上日
'*            : xYosokuKg  予測金額(更新値)
'*  戻り値    : 成功時 true / 失敗時 false
'*  備考　　　:
'*  更新履歴　: Rev 12.5.7 新勤怠管理3次フェーズ対応 by 池松
'************************************************************************
Dim xSql
Dim xCnt

	afUpdate = False
	
	'SQL作成
	xSql =        "UPDATE A_日別売上予測F SET "
	xSql = xSql & "  金額 = " & CCur(xYosokuKg)
	xSql = xSql & " ,ﾕｰｻﾞID = '" & apstrLogonId & "' "
	xSql = xSql & " ,更新日付 = '" & cfSetDateTime() & "' "
	xSql = xSql & "WHERE "
	xSql = xSql & "      企業CD = "  & apstrPKigyoCd
	xSql = xSql & "  AND 店舗CD = "  & apstrPTenpoCd
	xSql = xSql & "  AND 売上日 = '" & xDate & "'"
	
	'SQL実行
	objConn.EXECUTE xSql, xCnt
    If err<>0 Then
        'エラー発生時、ロールバック
        objConn.RollbackTrans
        Call csOutputLogTxt(err.number,"afUpdate(meisai.asp):" & _
							err.Description & "【SQL】" & xSql, "Error", apstrPGID)
		apMeisaiMsgCd = SQL_NG
        Exit Function
    End If
	
	afUpdate = True
	
End Function
%>

<%
Sub asMakeMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMakeMeisaiHTML() 
'*  機能概要　: 明細HTML作成メイン処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.5.7 新勤怠管理3次フェーズ対応 by 池松
'************************************************************************

    If apMeisaiMsgCd = 0 Then
        'エラーなし、かつ検索実行時は明細HTML作成
        If apstrPhase = P_CON_SEARCH Then
            Call asMakeHeaderHTML()
    
            '明細メイン部HTML作成
            Call asMakeMainHTML()
        End If
    Else
        'メッセージコードが設定されている場合、メッセージを表示
        Call asEditError(apMeisaiMsgCd)
    End If
    
End Sub
%>

<%
Sub asMakeHeaderHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHeaderHTML() 
'*  機能概要　: ﾍｯﾀﾞ部分HTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.5.7 新勤怠管理3次フェーズ対応 by 池松
'************************************************************************
Dim xHeaderStrTai    '対象期間ヘッダ文言
Dim xHeaderStrYos    '予測期間ヘッダ文言
Dim xHeaderCol1      '「企業名(R)」
Dim xHeaderStr1      ' 企業名(ジーログイン時のみ)
Dim xHeaderCol2      '「店舗名」
Dim xHeaderStr2      '店舗名
Dim xColProperty     '3段目表示時はcolspan、それ以外はwidth
Dim xTblWidth		 '赤枠幅。ジーログイン時のみ広げる

    '3段目の文言設定 - 初期化
    xHeaderCol1 = ""
    xHeaderStr1 = ""
    xHeaderCol2 = ""
    xHeaderStr2 = ""
    xColProperty = "width:490px"
    xTblWidth = "width:500px"
    
        
    '本部ログイン時は3段目を表示(本部・ジー)
    If apintKbn = 1 Then
        If apintFcKbn = 1 Then
            'ジーログイン時、企業名・店舗名を表示する
            xHeaderCol1 = "企業名(R)"
            xHeaderStr1 = apstrKigyoName
            xHeaderCol2 = "店舗名"
            xHeaderStr2 = apstrTenpoName
            xTblWidth = "width:590px"
        Else
            '本部ログイン時は店舗名のみ表示する
            xHeaderCol1 = "店舗名"
            xHeaderStr1 = apstrTenpoName
        End If
        
        '3段目表示時はセルの結合を行う
        xColProperty = "colspan=3"
    End If
%>
    <br>
    <div class="divKensakuJyoken" style="<%=xTblWidth%>">
      <table>
        <tr>
          <td nowrap width="60px">対象期間</td>
          <td nowrap <%=xColProperty%>>：&nbsp;&nbsp;<%=apstrHeaderTai%></td>
        </tr>
        <tr>
          <td nowrap width="60px">予測期間</td>
          <td nowrap <%=xColProperty%>>：&nbsp;&nbsp;<%=apstrHeaderYos%></td>
        </tr>
        
        <% '3段目は店舗ログイン時は非表示 %>
        <% If apintKbn = 1 Then %>
            <tr>
              <td nowrap width="60px"><%=xHeaderCol1%></td>
              <td nowrap>：&nbsp;&nbsp;<%=xHeaderStr1%>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</td>
              <% If apintFcKbn = 1 Then %>
                  <td nowrap width="45px"><%=xHeaderCol2%></td>
                  <td nowrap>：&nbsp;&nbsp;<%=xHeaderStr2%></td>
              <% End If %>
            </tr>
        <% End If %>
     </table>
   </div>
<%
End Sub
%>

<%
Sub asMakeMainHTML()
'************************************************************************
'*  関数名　　: Sub asMakeMainHTML() 
'*  機能概要　: 明細メイン部分HTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.5.7 新勤怠管理3次フェーズ対応 by 池松
'*            : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************
%>

  <br>
    <form name="frmMeisai" id="idFrmMeisai" action="../<%=LCase(apstrPGID)%>/default.asp" target="_self"
		  method="POST" onsubmit="return false">
    <table>
      <colgroup>
        <col width="100px" />
        <col width="70px" />
        <col width="70px" />
        <col width="70px" />
        <col width="70px" />
        <col width="70px" />
        <col width="70px" />
        <col width="70px" />
      </colgroup>
      <tr>
        <td class="cell_header cell_center">曜日</td>
        <% For xIdx = 1 To 7 %>
            <td class="cell_header cell_center"><%=WeekDayName(xIdx, True)%></td>
        <% Next %>
      </tr>
      <tr>
        <td class="cell_header cell_center">
            <span class="spanDescriptionLink" onclick="cfShowDescription(this,'TAF970_YoubiTasseiRate')">曜日別達成率</span>
        </td>
        <% For xIdx = 1 To 7 %>
             <td class="cell_field cell_center">
                 <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
                 <input type="text" class="txtNum5" id="idTxtRatio<% cwStr(xIdx) %>" name="txtRatio<% cwStr(xIdx) %>" maxlength="5"
			            value="<% cwStr(cfRoundFormatNumber(apWeekDayRatio(xIdx - 1) * 100 ,1)) %>"> %
                 <% Else %>
                 <table>
                 <tr>
                     <td>
                         <div class="clearfix"> 
			                 <div id="lblRatio<% cwStr(xIdx) %>" class="numberArea" style="float:left; width:55px;"><% cwStr(cfRoundFormatNumber(apWeekDayRatio(xIdx - 1) * 100 ,1)) %></div>
                             <input type="hidden" id="idTxtRatio<% cwStr(xIdx) %>" name="txtRatio<% cwStr(xIdx) %>" value="<% cwStr(cfRoundFormatNumber(apWeekDayRatio(xIdx - 1) * 100 ,1)) %>" />
                         </div>
                         <% 'リセット用データ %>
                         <input type="hidden" id="idHidRatio<% cwStr(xIdx) %>" value="<% cwStr(cfRoundFormatNumber(apWeekDayRatio(xIdx - 1) * 100 ,1)) %>" />
                    </td>
                    <td>%</td>
                 </tr>
                 </table>
                 <% End If %>
			 </td>
        <% Next %>
      </tr>
      <tr>
        <td class="cell_header cell_center">反映</td>
        <% For xIdx = 1 To 7 %>
             <td class="cell_field cell_center">  
			     <img src="<%=G_CON_IMG_BTN_SUB_HANEI%>" class="img_button img_center" id="btnReflection<%=xIdx%>"
                      alt="反映" onclick="asjBtnReflectionOnClick('<% cwStr(xIdx)%>');"  />
			 </td>
        <% Next %>
      </tr>
    </table>
    
    <!-- 明細入力部メインレイアウト作成開始 -->
    <br>
    <table>
      <tr>
        <td class="cell_right">
          <!-- 複写ボタン -->
          <table align="right">
            <tr>
              <td>
                <img src="<%=G_CON_IMG_BTN_SUB_TASSEIRITSU_COPY %>" class="img_button img_right" id="btnCopyItems" 
                     alt="当年予算金額×曜日別達成率を複写" onclick="asjCopyMeisaiItem();"  />
              </td>
            </tr>
          </table>
        </td>
      </tr>
      <tr>
        <td>
          <!-- 予測入力フォーム -->
          <table class="tbl_radius tbl_shadow tbl_center tableMeisai">
            <colgroup>
              <col width="60px" />
              <col width="40px" />
              <col width="100px" />
              <col width="100px" />
              <col width="100px" />
              <col width="100px" />
              <col width="120px" />
              <col width="100px" />
              <col width="80px" />
            </colgroup>
            <tr>
              <td class="cell_header cell_center">日付</td>
              <td class="cell_header cell_center">曜日</td>
              <td class="cell_header cell_center">前年同曜日<br>予測金額</td>
              <td class="cell_header cell_center">前年同曜日<br>実績金額</td>
              <td class="cell_header cell_center">前年達成率<br>(実績÷予測)</td>
              <td class="cell_header cell_center">当年予算金額</td>
              <td class="cell_header cell_center">当年予算金額<br>×曜日別達成率</td>
              <td class="cell_header cell_center">当年予測金額</td>
              <td class="cell_header cell_center">構成比</td>
            </tr>
            <tr>
              <td class="cell_header cell_center" colspan="2">合計</td>
              <td class="cell_field cell_right">
              <% '前年同曜日予測金額
                 Response.Write FormatNumber(apMeisaiData(P_CON_COL_YOSOKU_Z, 0),0,-1,0,-1) %> </td>
                   
              <td class="cell_field cell_right">
              <% '前年同曜日実績金額
                 Response.Write FormatNumber(apMeisaiData(P_CON_COL_JISSEKI_Z, 0),0,-1,0,-1) %> </td>
              
              <td class="cell_field cell_right">
              <% '前年達成率
                 Response.Write apMeisaiData(P_CON_COL_TASSEI_Z, 0) %> %</td>
              
              <td class="cell_field cell_right">
              <% '当年予算金額
                 Response.Write FormatNumber(apMeisaiData(P_CON_COL_YOSAN, 0),0,-1,0,-1) %> </td>
              
              <td class="cell_field cell_right" id="idSumTassei">
              <% '予算×曜日別達成率
                 Response.Write FormatNumber(apMeisaiData(P_CON_COL_TASSEI, 0),0,-1,0,-1) %> </td>
              
              <td class="cell_field cell_right" id="idSumYosoku">
              <% '当年予測金額合計
			     Response.Write FormatNumber(apMeisaiData(P_CON_COL_YOSOKU, 0),0,-1,0,-1) %></td>
			     
              <td class="cell_field">
              <% '構成比合計(空白) %>&nbsp;</td>
            </tr>    
      
<%        Dim xIdx
		  Dim xLabelColor
		  '0行目は合計行のデータのため、カウンタは1よりスタート
          For xIdx = 1 To Ubound(apMeisaiData, 2) %>            
            <tr>
              <td class="cell_field cell_center">
              <% '日付( 隠し項目はyyyy/mm/dd形式 )
                 Response.Write Right(apMeisaiData(P_CON_COL_DATE, xIdx), 5) %> </td>
                 <input type="hidden" id="idFullDate<% cwStr(xIdx) %>" name="hidFullDate" value="<%=apMeisaiData(P_CON_COL_DATE, xIdx) %>">
              
              <td class="cell_field cell_center <%=apMeisaiData(P_CON_COL_DATE_CSS, xIdx)%>">
              <% '曜日( 隠し項目は曜日CD, ポータル設定を加味した曜日区分 )
                 Response.Write apMeisaiData(P_CON_COL_WEEKDAY_NAME, xIdx) %> 
                 <input type="hidden" name="hidWeekDayCd" value="<%=apMeisaiData(P_CON_COL_WEEKDAY_CD, xIdx) %>">
                 <input type="hidden" name="hidBunsekiWeekDayCd" value="<%=apMeisaiData(P_CON_COL_BUNSEKI_WEEKDAY_CD, xIdx) %>">
              </td>
              
              <td class="cell_field cell_right">
              <% '前年同曜日予測金額
                 Response.Write FormatNumber(apMeisaiData(P_CON_COL_YOSOKU_Z, xIdx),0,-1,0,-1) %> </td>  
              
              <td class="cell_field cell_right">
              <% '前年同曜日実績金額
                 Response.Write FormatNumber(apMeisaiData(P_CON_COL_JISSEKI_Z, xIdx),0,-1,0,-1) %> </td>
              
              <td class="cell_field cell_right">
              <% '前年達成率
                 Response.Write apMeisaiData(P_CON_COL_TASSEI_Z, xIdx) %> %</td>
              
              <td class="cell_field cell_right" id="idYosanKg">
              <% '当年予算金額
                 Response.Write FormatNumber(apMeisaiData(P_CON_COL_YOSAN, xIdx),0,-1,0,-1) %> </td>
              
              <td class="cell_field cell_right">
                <label class="forLinkText"onclick="asjTasseiLinkOnClick('<% cwStr(xIdx - 1) %>');" id="idTasseiKg">
                <% '予算×曜日別達成率
                   Response.Write FormatNumber(apMeisaiData(P_CON_COL_TASSEI, xIdx),0,-1,0,-1) %> </label>
              </td>
              
              <td class="cell_field cell_right">
                <% '当年予測金額 %>
                  <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
                  <input type="text" class="txtNum12" id="idTxtYosokuKg<% cwStr(xIdx) %>" name="txtYosokuKg" 
					   onfocus="this.focus();" onblur="asjTxtYosokuKgOnBlur('<% cwStr(xIdx - 1) %>');" maxlength="12"
                       value="<% cwStr(FormatNumber(apMeisaiData(P_CON_COL_YOSOKU, xIdx),0,-1,0,-1)) %>" /> 
                  <% Else %>
                  <div class="clearfix"> 
			         <div id="lblYosokuKg<% cwStr(xIdx) %>" class="numberArea" style="float:right; width:100px"><% cwStr(FormatNumber(apMeisaiData(P_CON_COL_YOSOKU, xIdx),0,-1,0,-1)) %></div>
                     <input type="hidden" id="idTxtYosokuKg<% cwStr(xIdx) %>" name="txtYosokuKg" value="<% cwStr(FormatNumber(apMeisaiData(P_CON_COL_YOSOKU, xIdx),0,-1,0,-1)) %>" />
                  </div>
                  <% 'リセット用データ %>
                  <input type="hidden" id="idHidYosokuKg<% cwStr(xIdx) %>" value="<% cwStr(FormatNumber(apMeisaiData(P_CON_COL_YOSOKU, xIdx),0,-1,0,-1)) %>" />
                  <% End If %>
              </td>
              <td class="cell_field cell_right" id="idKoseihi">
                <% '構成比
                   Response.Write apMeisaiData(P_CON_COL_KOUSEIHI, xIdx) %> %</td>
            </tr>
<%        Next %> 
          </table>
        </td>
      </tr>
      <tr>
        <td class="cell_right">
          <!-- リセットボタン配置 -->
          <table align="right">
            <tr>
              <td class="cell_right">
                <img src="<%=G_CON_IMG_BTN_SUB_RESET%>" class="img_button img_right" id="btnResetMeisai" 
                     alt="入力リセット" onclick="asjMeisaiReset();"  />
              </td>
            </tr>
          </table>
        </td>
      </tr>
    </table>

<%  '検索条件hidden項目作成
	Call asMakeMeisaiHiddenHTML() %>    
  </form>
<%
End Sub
%>

<%
Sub asMakeMeisaiHiddenHTML()
'************************************************************************
'*  関数名　　: Sub asMakeMeisaiHiddenHTML() 
'*  機能概要　: 隠し項目HTML作成(明細部)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.5.7 新勤怠管理3次フェーズ対応 by 池松
'*            : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************
%>
	<input type="hidden" name="hidPhase">
<!-- 検索部設定用検索条件 -->
	<input type="hidden" name="rdoEstimateRange"  value="<%=Request("rdoEstimateRange")%>">
	<input type="hidden" name="selTaisyo_Year"    value="<%=Request("selTaisyo_Year")%>">
	<input type="hidden" name="selTaisyo_Month"   value="<%=Request("selTaisyo_Month")%>">
	<input type="hidden" name="selFromYearT"      value="<%=Request("selFromYearT")%>">
	<input type="hidden" name="selFromMonthT"     value="<%=Request("selFromMonthT")%>">
	<input type="hidden" name="selFromDayT"       value="<%=Request("selFromDayT")%>">
	<input type="hidden" name="selToYearT"        value="<%=Request("selToYearT")%>">
	<input type="hidden" name="selToMonthT"       value="<%=Request("selToMonthT")%>">
	<input type="hidden" name="selToDayT"         value="<%=Request("selToDayT")%>">
	<input type="hidden" name="selGatsudoY"       value="<%=Request("selGatsudoY")%>">
	<input type="hidden" name="selGatsudoM"       value="<%=Request("selGatsudoM")%>">
	<input type="hidden" name="selPastRange"      value="<%=Request("selPastRange")%>">
	<input type="hidden" name="selFromYearY"      value="<%=Request("selFromYearY")%>">
	<input type="hidden" name="selFromMonthY"     value="<%=Request("selFromMonthY")%>">
	<input type="hidden" name="selFromDayY"       value="<%=Request("selFromDayY")%>">
	<input type="hidden" name="selToYearY"        value="<%=Request("selToYearY")%>">
	<input type="hidden" name="selToMonthY"       value="<%=Request("selToMonthY")%>">
	<input type="hidden" name="selToDayY"         value="<%=Request("selToDayY")%>">
	<input type="hidden" name="selKigyoList"      value="<%=Request("selKigyoList")%>">
	<input type="hidden" name="selTenpoList"      value="<%=Request("selTenpoList")%>">
    <input type="hidden" name="rdoIncludeHolidaySale" value="<% cwStr(Request("rdoIncludeHolidaySale")) %>">
<!-- 明細入力支援JavaScriptで使用 -->
    <input type="hidden" name="hidRowNum"        value="<%=Ubound(apMeisaiData, 2) %>">
    
<%  'セッションチェック用hidden
    Call csSessionCheck_hiddenHtml()
End Sub
%>