<!-- download_Control.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: download_Control.asp
'*	機能概要		: 従業員ダウンロード：DBアクセス等の関数群
'*	備考			: 
'*  更新履歴		: Rev 11.5.17 新規作成 by oisi
'*					: Rev 11.9.6 管理区分２，３追加対応  by 池松
'*					: Rev 12.1.11 No.303 新勤怠管理 by 吉村
'*					: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'*                  : Rev 16.3.29  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*                  : Rev 18.12.18 No.17_088 勤怠大改修PJ_2次 by 力久
'*                  : Rev 22.7.22 V2A9-344 ASPIT管理画面のEdge・Chromeブラウザ対応・No27 by 川上
'************************************************************************


Function afGetUploadFileSavePath(ByRef rValue)
'************************************************************************
'*	関数名			: Function afGetUploadFileSavePath
'*	機能概要		: ﾏｽﾀ受信ﾌｧｲﾙﾊﾟｽの取得処理
'*	引数			: ByRef rValue       :ﾏｽﾀ受信ﾌｧｲﾙﾊﾟｽ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: 2001/11/30 Ver 001 版数を001とする  by 山村
'*					: Rev 12.1.11 No.303 新勤怠管理 by 吉村
'*					: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
    Dim xResultCode

	afGetUploadFileSavePath = False
    	
	'SQL文
	xStr = "SELECT ﾏｽﾀ受信ﾌｧｲﾙﾊﾟｽ FROM M_ｺﾝﾄﾛｰﾙ WHERE ID=1"
	
    xResultCode = cfSelectFirstData_CPT(xStr, Nothing, rValue, "afGetUploadFileSavePath(download_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		If IsNull(rValue) Or rValue = "" Then
			'コントロールマスタに必要なデータが存在しませんでした。
			apstrMessage = Replace(MSG_INF006,"{0}","コントロールマスタ")
			Exit Function
		End If
    Case SQL_DATA_NONE
		'コントロールマスタに必要なデータが存在しませんでした。
		apstrMessage = Replace(MSG_INF006,"{0}","コントロールマスタ")
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    apstrMessage = MSG_ERR001
        Else
		    apstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select


	afGetUploadFileSavePath = True
	
	
End Function

Function afGetSqlWhere()
'************************************************************************
'*	関数名			: Function afGetSqlWhere
'*	機能概要		: 検索条件SQLの作成
'*	引数			: なし
'*	戻り値			: 検索条件SQL
'*	備考			:
'*  更新履歴		: 2001/11/30 Ver 001 版数を001とする  by 山村
'*					: Rev 11.9.6 管理区分２，３追加対応   by 池松
'*					: Rev 12.1.11 No.303 新勤怠管理 by 吉村
'************************************************************************
Dim xShainCdF
Dim xShainCdT
Dim xKanriArray()
Dim xIdx
Dim xSql
	
	'WHERE文作成
	Select Case apintShainCdKbn
	Case 0	'値指定
		If apstrShainCdFrom = "" Then
			xSql = "社員CD > 0"
		Else
			xSql = "社員CD = " & apstrShainCdFrom
		End If
	Case 1	'範囲指定
		xShainCdF = cfIIf(apstrShainCdFrom = "",        "0", apstrShainCdFrom)
		xShainCdT = cfIIf(apstrShainCdTo   = "", "99999999", apstrShainCdTo)
		xSql = "社員CD BETWEEN " & xShainCdF & " AND " & xShainCdT & " "
	End Select
	
	Select Case apintShowShainKbn
	Case 0	'社員
		xSql = xSql & " AND 社員区分 = 0"
	Case 1	'ＰＡ
		xSql = xSql & " AND 社員区分 <> 0"
	Case 2	'全員
	End Select
	
	If apintTaishokuDisp = 1 Then
		xSql = xSql & " AND 退社年月日 >='" & Format(now,"yyyy/mm/dd") & "'"
	End If
	
	If apstrKanriKbn1 <> "0" Then
		Redim Preserve xKanriArray(xIdx)
		xKanriArray(xIdx) = apstrKanriKbn1
		xIdx = xIdx + 1
	End If
	If apstrKanriKbn2 <> "0" Then
		Redim Preserve xKanriArray(xIdx)
		xKanriArray(xIdx) = apstrKanriKbn2
		xIdx = xIdx + 1
	End If
	If apstrKanriKbn3 <> "0" Then
		Redim Preserve xKanriArray(xIdx)
		xKanriArray(xIdx) = apstrKanriKbn3
		xIdx = xIdx + 1
	End If
	
	If xIdx > 0 Then
		For xIdx = 0 To Ubound(xKanriArray)
			xSql = xSql & " AND (CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_社員.企業CD),8)+"
			xSql = xSql &                       "RIGHT('00' + CONVERT(VARCHAR,M_社員.管理区分),2)) = " & Trim(xKanriArray(xIdx))
			xSql = xSql &  " OR  CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_社員.企業CD),8)+"
			xSql = xSql &                       "RIGHT('00' + CONVERT(VARCHAR,M_社員.管理区分2),2)) = " & Trim(xKanriArray(xIdx))
			xSql = xSql &  " OR  CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_社員.企業CD),8)+"
			xSql = xSql &                       "RIGHT('00' + CONVERT(VARCHAR,M_社員.管理区分3),2)) = " & Trim(xKanriArray(xIdx)) & ") "
		Next
	End If
	If apintHonbuShonin <> 2 Then
		xSql = xSql & " AND 本部承認区分=" & apintHonbuShonin
	End If
	If CStr(Session("wk_ComType")) = CON_TENPO Then
		xSql = xSql & " AND 表示店舗.表示企業CD = " & Session("WK_ComCd")
		xSql = xSql & " AND 表示店舗.表示店舗CD = " & Session("WK_BrcCd")
	Else
		If apstrKigyo <> "0" Then
			xSql = xSql & " AND 表示店舗.表示企業CD = " & apstrKigyo
		End If
		If apstrTenpo <> "0" Then
			xSql = xSql & " AND 表示店舗.表示順 = " & apstrTenpo
		End If
	End If
	
	afGetSqlWhere = xSql
	
End Function

Function afGetJyugyoinList(ByVal vPageHoukou, ByVal vMax, ByRef rRcdNumber, ByRef rRcdCount, ByRef rListTbl(), ByRef rResult)
'************************************************************************
'*	関数名			: Function afGetJyugyoinList
'*	機能概要		: 従業員データリストの取得処理
'*	引数			: ByVal vPageHoukou  :0:初回,1:次ページ,2:前ページ(IN)
'*					: ByVal vMax         :1ページ最大表示件数(IN)
'*					: ByRef rRcdNumber   :検索開始レコード位置(IN/OUT)
'*					: ByRef rRcdCount    :検索結果レコード数(OUT)
'*					: ByRef rListTbl     :リストデータ(OUT)
'*					: ByRef rResult      :検索結果(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: 2001/11/30 Ver 001 版数を001とする  by 山村
'*					: Rev 12.1.11 No.303 新勤怠管理 by 吉村
'*					: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xstrToday
	
	afGetJyugyoinList = False
	
	xstrToday = format(now,"yyyy/mm/dd")
	
	'SQL文
	xStr = "SELECT DISTINCT"
	xStr = xStr & " 社員CD"
	xStr = xStr & ",氏名"
	xStr = xStr & ",CASE WHEN 社員区分=0 THEN '社' ELSE CASE WHEN 社員区分=1 THEN 'Ｐ' ELSE 'Ａ' END END "
	xStr = xStr & ",店舗.店舗名称"
	xStr = xStr & ",部署.部署名称"
	xStr = xStr & ",新店舗開始日"
	xStr = xStr & ",新店舗.店舗名称"
	xStr = xStr & ",新部署.部署名称"
	xStr = xStr & ",(CASE WHEN 社員区分=0 THEN 0 ELSE (CASE WHEN 新店舗開始日 >'" & xstrToday & "' THEN M_社員.店舗CD ELSE M_社員.新店舗CD END) END) オーダー"
	xStr = xStr & " FROM M_社員"
	xStr = xStr & " LEFT JOIN M_店舗 AS 店舗"
	xStr = xStr & " ON 店舗.企業CD = M_社員.企業CD"
	xStr = xStr & " AND 店舗.店舗CD = M_社員.店舗CD"
	xStr = xStr & " LEFT JOIN M_店舗 AS 新店舗"
	xStr = xStr & " ON 新店舗.企業CD = M_社員.企業CD"
	xStr = xStr & " AND 新店舗.店舗CD = M_社員.新店舗CD"
	xStr = xStr & " LEFT JOIN M_部署 AS 部署"
	xStr = xStr & " ON 部署.企業CD = M_社員.企業CD"
	xStr = xStr & " AND 部署.部署CD = M_社員.部署CD"
	xStr = xStr & " LEFT JOIN M_部署 AS 新部署"
	xStr = xStr & " ON 新部署.企業CD = M_社員.企業CD"
	xStr = xStr & " AND 新部署.部署CD = M_社員.新部署CD"
	xStr = xStr & " INNER JOIN ("
	xStr = xStr & " SELECT"
	xStr = xStr & " TMP_店舗.企業CD AS 表示企業CD"
	xStr = xStr & ",TMP_店舗.店舗CD AS 表示店舗CD"
	xStr = xStr & ",TMP_店舗.表示順 AS 表示順"
	xStr = xStr & ",TMP_店舗.表示切替日 AS 表示切替日"
	xStr = xStr & " FROM ("
	xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, Session("wk_ComCd"), Session("LogonId"))
	xStr = xStr & ") AS TMP_店舗"
	xStr = xStr & ") AS 表示店舗"
	xStr = xStr & "  ON 表示店舗.表示企業CD = [M_社員].[企業CD]"
	xStr = xStr & " AND (表示店舗.表示店舗CD = [M_社員].[店舗CD] OR 表示店舗.表示店舗CD = [M_社員].[新店舗CD])"
	xStr = xStr & " AND 表示店舗.表示切替日 > '" & apstrKitenDay & "'"
	xStr = xStr & " WHERE " & afGetSqlWhere()
	xStr = xStr & " ORDER BY"
	xStr = xStr & " オーダー"
	xStr = xStr & ",社員CD"

    rResult = cfSelectPageData_CPT(xStr, Nothing, vPageHoukou, vMax, rRcdNumber, rRcdCount, rListTbl, "afGetJyugyoinList(download_Control.asp)", SESSION("PROCID"), False)
    Select Case rResult
    Case BUTTON_NONE, BUTTON_BACK, BUTTON_BOTH, BUTTON_NEXT
        'SQL_SUCCESS
    Case SQL_DATA_NONE,SQL_DATA_DEL
		'検索データはありませんでした。
		apstrMessage = MSG_INF007
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(rResult) Then
		    apstrMessage = MSG_ERR001
        Else
		    apstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select


	afGetJyugyoinList = True
	
End Function

Function afGetField()
'************************************************************************
'*	関数名			: Function afGetField
'*	機能概要		: Fieldデータ取得
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: 2001/11/30 Ver 001 版数を001とする  by 山村
'*					: Rev 12.1.11 No.303 新勤怠管理 by 吉村
'*					: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'*                  : Rev 16.3.29  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*                  : Rev 18.12.18 No.17_088 勤怠大改修PJ_2次 by 力久
'************************************************************************
Const CSV_FILENAME = "jugyoin.csv"
Dim xListCnt
Dim xListTbl()
Dim xSelectColumns
Dim xSelectColumnsName
Dim xIdx
Dim xResultCode

Dim objBASP
Dim objCommand
Dim xSql
Dim xColCount
    
Dim aglngCnt
Dim agstrField()
Dim xDLRecordCnt
	
	afGetField = False

On Error Resume Next    'Require for Download ダイレクトダウンロードのため必要

	'SQL文作成
	xSql = "SELECT "
    '=======================================================================================================
    '勤怠大改修（PHP化）の対応にて追加された項目については、ASP側ではダウンロードされないように項目をベタ書き
    '=======================================================================================================
    '↓↓取得項目名称、集約項目名称、CSVヘッダ部で使用
    Dim xSqlSelectColumn
    xSqlSelectColumn = "企業CD"
	xSqlSelectColumn = xSqlSelectColumn & ",社員CD"
	xSqlSelectColumn = xSqlSelectColumn & ",社員区分"
	xSqlSelectColumn = xSqlSelectColumn & ",氏名"
	xSqlSelectColumn = xSqlSelectColumn & ",ｶﾅ氏名"
	xSqlSelectColumn = xSqlSelectColumn & ",性別"
	xSqlSelectColumn = xSqlSelectColumn & ",既婚情報"
	xSqlSelectColumn = xSqlSelectColumn & ",控除"
	xSqlSelectColumn = xSqlSelectColumn & ",応援区分"
	xSqlSelectColumn = xSqlSelectColumn & ",ｼﾌﾄ用ﾗﾝｸ"
	xSqlSelectColumn = xSqlSelectColumn & ",出退勤管理区分"
	xSqlSelectColumn = xSqlSelectColumn & ",生年月日"
	xSqlSelectColumn = xSqlSelectColumn & ",郵便番号"
	xSqlSelectColumn = xSqlSelectColumn & ",住所1"
	xSqlSelectColumn = xSqlSelectColumn & ",住所2"
	xSqlSelectColumn = xSqlSelectColumn & ",電話番号"
	xSqlSelectColumn = xSqlSelectColumn & ",携帯電話番号"
	xSqlSelectColumn = xSqlSelectColumn & ",ﾒｰﾙｱﾄﾞﾚｽ"
	xSqlSelectColumn = xSqlSelectColumn & ",入社年月日"
	xSqlSelectColumn = xSqlSelectColumn & ",退社年月日"
	xSqlSelectColumn = xSqlSelectColumn & ",新店舗開始日"
	xSqlSelectColumn = xSqlSelectColumn & ",店舗CD"
	xSqlSelectColumn = xSqlSelectColumn & ",部署CD"
	xSqlSelectColumn = xSqlSelectColumn & ",新店舗CD"
	xSqlSelectColumn = xSqlSelectColumn & ",新部署CD"
	xSqlSelectColumn = xSqlSelectColumn & ",給与区分"
	xSqlSelectColumn = xSqlSelectColumn & ",新単価開始日"
	xSqlSelectColumn = xSqlSelectColumn & ",日給"
	xSqlSelectColumn = xSqlSelectColumn & ",基本単価"
	xSqlSelectColumn = xSqlSelectColumn & ",単価1"
	xSqlSelectColumn = xSqlSelectColumn & ",単価2"
	xSqlSelectColumn = xSqlSelectColumn & ",単価3"
	xSqlSelectColumn = xSqlSelectColumn & ",単価4"
	xSqlSelectColumn = xSqlSelectColumn & ",単価UP適用区分"
	xSqlSelectColumn = xSqlSelectColumn & ",新日給"
	xSqlSelectColumn = xSqlSelectColumn & ",新基本単価"
	xSqlSelectColumn = xSqlSelectColumn & ",新単価1"
	xSqlSelectColumn = xSqlSelectColumn & ",新単価2"
	xSqlSelectColumn = xSqlSelectColumn & ",新単価3"
	xSqlSelectColumn = xSqlSelectColumn & ",新単価4"
	xSqlSelectColumn = xSqlSelectColumn & ",新単価UP適用区分"
	xSqlSelectColumn = xSqlSelectColumn & ",交通費区分"
	xSqlSelectColumn = xSqlSelectColumn & ",交通費"
	xSqlSelectColumn = xSqlSelectColumn & ",出勤時間開始0"
	xSqlSelectColumn = xSqlSelectColumn & ",出勤時間終了0"
	xSqlSelectColumn = xSqlSelectColumn & ",出勤時間開始1"
	xSqlSelectColumn = xSqlSelectColumn & ",出勤時間終了1"
	xSqlSelectColumn = xSqlSelectColumn & ",出勤時間開始2"
	xSqlSelectColumn = xSqlSelectColumn & ",出勤時間終了2"
	xSqlSelectColumn = xSqlSelectColumn & ",出勤時間開始3"
	xSqlSelectColumn = xSqlSelectColumn & ",出勤時間終了3"
	xSqlSelectColumn = xSqlSelectColumn & ",出勤時間開始4"
	xSqlSelectColumn = xSqlSelectColumn & ",出勤時間終了4"
	xSqlSelectColumn = xSqlSelectColumn & ",出勤時間開始5"
	xSqlSelectColumn = xSqlSelectColumn & ",出勤時間終了5"
	xSqlSelectColumn = xSqlSelectColumn & ",出勤時間開始6"
	xSqlSelectColumn = xSqlSelectColumn & ",出勤時間終了6"
	xSqlSelectColumn = xSqlSelectColumn & ",出勤時間開始7"
	xSqlSelectColumn = xSqlSelectColumn & ",出勤時間終了7"
	xSqlSelectColumn = xSqlSelectColumn & ",基本開始時間0"
	xSqlSelectColumn = xSqlSelectColumn & ",基本終了時間0"
	xSqlSelectColumn = xSqlSelectColumn & ",基本勤務時間0"
	xSqlSelectColumn = xSqlSelectColumn & ",基本開始時間1"
	xSqlSelectColumn = xSqlSelectColumn & ",基本終了時間1"
	xSqlSelectColumn = xSqlSelectColumn & ",基本勤務時間1"
	xSqlSelectColumn = xSqlSelectColumn & ",基本開始時間2"
	xSqlSelectColumn = xSqlSelectColumn & ",基本終了時間2"
	xSqlSelectColumn = xSqlSelectColumn & ",基本勤務時間2"
	xSqlSelectColumn = xSqlSelectColumn & ",基本開始時間3"
	xSqlSelectColumn = xSqlSelectColumn & ",基本終了時間3"
	xSqlSelectColumn = xSqlSelectColumn & ",基本勤務時間3"
	xSqlSelectColumn = xSqlSelectColumn & ",基本開始時間4"
	xSqlSelectColumn = xSqlSelectColumn & ",基本終了時間4"
	xSqlSelectColumn = xSqlSelectColumn & ",基本勤務時間4"
	xSqlSelectColumn = xSqlSelectColumn & ",基本開始時間5"
	xSqlSelectColumn = xSqlSelectColumn & ",基本終了時間5"
	xSqlSelectColumn = xSqlSelectColumn & ",基本勤務時間5"
	xSqlSelectColumn = xSqlSelectColumn & ",基本開始時間6"
	xSqlSelectColumn = xSqlSelectColumn & ",基本終了時間6"
	xSqlSelectColumn = xSqlSelectColumn & ",基本勤務時間6"
	xSqlSelectColumn = xSqlSelectColumn & ",基本開始時間7"
	xSqlSelectColumn = xSqlSelectColumn & ",基本終了時間7"
	xSqlSelectColumn = xSqlSelectColumn & ",基本勤務時間7"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩開始時間0"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩終了時間0"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩開始時間1"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩終了時間1"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩開始時間2"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩終了時間2"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩開始時間3"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩終了時間3"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩開始時間4"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩終了時間4"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩開始時間5"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩終了時間5"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩開始時間6"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩終了時間6"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩開始時間7"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩終了時間7"
	xSqlSelectColumn = xSqlSelectColumn & ",本部承認区分"
	xSqlSelectColumn = xSqlSelectColumn & ",管理区分"
	xSqlSelectColumn = xSqlSelectColumn & ",月給"
	xSqlSelectColumn = xSqlSelectColumn & ",新月給"
	xSqlSelectColumn = xSqlSelectColumn & ",備考"
	xSqlSelectColumn = xSqlSelectColumn & ",管理区分2"
	xSqlSelectColumn = xSqlSelectColumn & ",管理区分3"
	xSqlSelectColumn = xSqlSelectColumn & ",評価"
	xSqlSelectColumn = xSqlSelectColumn & ",交通費上限"
	xSqlSelectColumn = xSqlSelectColumn & ",研修者区分"
	xSqlSelectColumn = xSqlSelectColumn & ",研修完了日"
	xSqlSelectColumn = xSqlSelectColumn & ",研修期間設定区分"
	xSqlSelectColumn = xSqlSelectColumn & ",研修期間区分"
	xSqlSelectColumn = xSqlSelectColumn & ",研修在籍期間月日区分"
	xSqlSelectColumn = xSqlSelectColumn & ",研修期間"
	xSqlSelectColumn = xSqlSelectColumn & ",出勤ｼﾌﾄﾊﾟﾀｰﾝCD0"
	xSqlSelectColumn = xSqlSelectColumn & ",出勤ｼﾌﾄﾊﾟﾀｰﾝCD1"
	xSqlSelectColumn = xSqlSelectColumn & ",出勤ｼﾌﾄﾊﾟﾀｰﾝCD2"
	xSqlSelectColumn = xSqlSelectColumn & ",出勤ｼﾌﾄﾊﾟﾀｰﾝCD3"
	xSqlSelectColumn = xSqlSelectColumn & ",出勤ｼﾌﾄﾊﾟﾀｰﾝCD4"
	xSqlSelectColumn = xSqlSelectColumn & ",出勤ｼﾌﾄﾊﾟﾀｰﾝCD5"
	xSqlSelectColumn = xSqlSelectColumn & ",出勤ｼﾌﾄﾊﾟﾀｰﾝCD6"
	xSqlSelectColumn = xSqlSelectColumn & ",出勤ｼﾌﾄﾊﾟﾀｰﾝCD7"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩開始時間0_2"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩終了時間0_2"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩開始時間0_3"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩終了時間0_3"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩開始時間1_2"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩終了時間1_2"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩開始時間1_3"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩終了時間1_3"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩開始時間2_2"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩終了時間2_2"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩開始時間2_3"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩終了時間2_3"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩開始時間3_2"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩終了時間3_2"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩開始時間3_3"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩終了時間3_3"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩開始時間4_2"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩終了時間4_2"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩開始時間4_3"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩終了時間4_3"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩開始時間5_2"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩終了時間5_2"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩開始時間5_3"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩終了時間5_3"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩開始時間6_2"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩終了時間6_2"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩開始時間6_3"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩終了時間6_3"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩開始時間7_2"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩終了時間7_2"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩開始時間7_3"
	xSqlSelectColumn = xSqlSelectColumn & ",休憩終了時間7_3"
	xSqlSelectColumn = xSqlSelectColumn & ",労働時間警告管理設定CD"
	xSqlSelectColumn = xSqlSelectColumn & ",人件費警告金額_万円"
	xSqlSelectColumn = xSqlSelectColumn & ",パスポート有効期間開始"
	xSqlSelectColumn = xSqlSelectColumn & ",パスポート有効期間終了"
	xSqlSelectColumn = xSqlSelectColumn & ",ビザ有効期間開始"
	xSqlSelectColumn = xSqlSelectColumn & ",ビザ有効期間終了"
	xSqlSelectColumn = xSqlSelectColumn & ",在留有効期間開始"
	xSqlSelectColumn = xSqlSelectColumn & ",在留有効期間終了"
	xSqlSelectColumn = xSqlSelectColumn & ",新交通費開始日"
	xSqlSelectColumn = xSqlSelectColumn & ",新交通費"
    xSql = xSql & xSqlSelectColumn

	xSql = xSql & " FROM M_社員 "
	xSql = xSql & " INNER JOIN ("
	xSql = xSql & " SELECT"
	xSql = xSql & " TMP_店舗.企業CD AS 表示企業CD"
	xSql = xSql & ",TMP_店舗.店舗CD AS 表示店舗CD"
	xSql = xSql & ",TMP_店舗.表示順 AS 表示順"
	xSql = xSql & ",TMP_店舗.表示切替日 AS 表示切替日"
	xSql = xSql & " FROM ("
	xSql = xSql & cfGetTenpoSelectSqlSubQuery(apintFcMode, Session("wk_ComCd"), Session("LogonId"))
	xSql = xSql & ") AS TMP_店舗"
	xSql = xSql & ") AS 表示店舗"
	xSql = xSql & "  ON 表示店舗.表示企業CD = [M_社員].[企業CD]"
	xSql = xSql & " AND (表示店舗.表示店舗CD = [M_社員].[店舗CD] OR 表示店舗.表示店舗CD = [M_社員].[新店舗CD])"
	xSql = xSql & " AND 表示店舗.表示切替日 > '" & apstrKitenDay & "'"
    xSql = xSql & " WHERE " & afGetSqlWhere() & " "
    xSql = xSql & " GROUP BY "
    xSql = xSql & xSqlSelectColumn

    'コマンドオブジェクト取得
    Set objCommand = cfGetADODBCommand_Param(xSql, Nothing, "afGetField(download_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    
    'SQL発行
    Set objRS = objCommand.Execute
    
    If err<>0 Then
        'DBアクセスエラー
        Call csOutputSqlLog_Param(err.number, err.Description, "afGetField(download_Control.asp)", xSql, Nothing, "Error", SESSION("PROCID"), apblnDegugMode)
        Response.Clear()
        apstrMessage = "ダウンロードデータ取得に失敗しました"
        Exit Function
    End If

    '--------------------------------------------------------
    ' HTTPレスポンスの生成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "application/octet-stream"
    Response.AddHeader "Content-disposition", "attachment; filename=" & CSV_FILENAME
    Response.Write xSqlSelectColumn & vbCrLf
    xDLRecordCnt = 0
    If objRS.EOF Then
        'データ無し
    Else
        xColCount = objRS.Fields.Count
        Do Until objRS.EOF
            Response.Write afReaLine(xColCount, vbCrLf)
            xDLRecordCnt = xDLRecordCnt + 1
            objRS.MoveNext
        Loop
    End If
    objRS.Close
    Set objCommand = Nothing
    
    If xDLRecordCnt > 0 Then
        'データ取得成功時アクセスログの出力(件数付)
        Call csWriteAccessLogSuccessCount("従業員ダウンロード（csv）", xDLRecordCnt)
    End If

	afGetField = True

End Function

Function afGetGatsudoDay(ByVal vKigyoCd, ByVal vNengappi, ByVal vShowShainKbn, _
			ByRef rShimeDay, ByRef rGatsudoFlg, ByRef rGetsudoYM, ByRef rBeginDay, ByRef rEndDay)
'************************************************************************
'*	関数名			: Function afGetGatsudoDay
'*	機能概要		: 締日・月度フラグ・月度・月度開始日・月度終了日の取得処理
'*	引数			: ByVal vKigyoCd     :企業CD(IN)
'*					: ByVal vNengappi    :年月日(IN)
'*					: ByVal vShowShainKbn:表示従業員(0:社員,1:PA,9:全て)(IN)
'*					: ByRef rShimeDay    :締日(OUT)
'*					: ByRef rGatsudoFlg  :月度フラグ(OUT)
'*					: ByRef rGetsudoYM   :月度(OUT)
'*					: ByRef rBeginDay    :月度開始日(OUT)
'*					: ByRef rEndDay      :月度終了日(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*					: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xKintaiKihonCnt			'勤怠基本データ数
Dim xKintaiKihonTbl()		'勤怠基本データ
	
	afGetGatsudoDay = False
	
	'勤怠基本マスタ取得
	If Not(afGetKintaiKihon(vKigyoCd, 0, xKintaiKihonCnt, xKintaiKihonTbl)) Then
		Exit Function
	End If
	
	If vShowShainKbn = 1 Then
		rShimeDay	= Right("00" & xKintaiKihonTbl(2,0),2)	'締日PA
		rGatsudoFlg	= CLng(xKintaiKihonTbl(3,0))			'月度ﾌﾗｸﾞPA
	Else
		rShimeDay	= Right("00" & xKintaiKihonTbl(0,0),2)	'締日
		rGatsudoFlg	= CLng(xKintaiKihonTbl(1,0))			'月度ﾌﾗｸﾞ
	End If
	
	'月度の取得
	Call csGetGetudo(vNengappi, rShimeDay ,rGatsudoFlg, rGetsudoYM)
	'月度開始日、終了日の取得
	Call csGetGetudoDate(rGetsudoYM, rShimeDay, rGatsudoFlg, rBeginDay, rEndDay)
	
	afGetGatsudoDay = True
	
End Function

Function afGetKintaiKihon(ByVal vKigyoCd, ByVal vTenpoCd, ByRef rListCnt, ByRef rListTbl())
'************************************************************************
'*	関数名			: Function afGetKintaiKihon
'*	機能概要		: 勤怠基本マスタデータの取得処理
'*	引数			: ByVal vKigyoCd     :企業CD(IN)
'*					: ByVal vTenpoCd     :店舗CD(IN)
'*					: ByRef rListCnt     :リストデータ数(OUT)
'*					: ByRef rListTbl     :リストデータ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*					: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xKigyoCd
Dim xResultCode
	
	afGetKintaiKihon = False
	
	If CLng(vTenpoCd) = 0 Then
		If apintFcMode = 1 Then
			xStr = "SELECT"
			xStr = xStr & " [企業CD]"
			xStr = xStr & " FROM [M_企業修正]"
			xStr = xStr & " WHERE [企業CD] = " & Session("WK_ComCd")
			xStr = xStr & " AND ＦＣ店舗設定 = 1"

            xResultCode = cfSelectFirstData_CPT(xStr, Nothing, xKigyoCd, "afGetKintaiKihon(download_Control.asp)", SESSION("PROCID"), apblnDegugMode)
            Select Case xResultCode
            Case SQL_SUCCESS
                'SQL_SUCCESS
            Case SQL_DATA_NONE
				xKigyoCd = 0
            Case Else
                'SQL_NG
                If cfSystemRetryPossible(xResultCode) Then
				    apstrMessage = MSG_ERR001
                Else
				    apstrMessage = MSG_ERR057
                End If
				Exit Function
            End Select

            
		End If
	End If
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " 締日"
	xStr = xStr & ",月度ﾌﾗｸﾞ"
	xStr = xStr & ",締日PA"
	xStr = xStr & ",月度ﾌﾗｸﾞPA"
	xStr = xStr & ",出勤時間"
	xStr = xStr & ",WEB修正区分"
	xStr = xStr & ",人件費適用区分"
	xStr = xStr & " FROM M_勤怠基本"
	If CLng(vTenpoCd) = 0 Then
		If apintFcMode = 1 And CLng(xKigyoCd) = 0 Then
			xStr = xStr & " WHERE EXISTS ("
			xStr = xStr & " SELECT * FROM ("
			xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, Session("WK_ComCd"), Session("LogonId"))
			xStr = xStr & ") TMP_店舗"
			xStr = xStr & " LEFT JOIN M_店舗"
			xStr = xStr & "  ON M_店舗.企業CD=TMP_店舗.企業CD"
			xStr = xStr & " AND M_店舗.店舗CD=TMP_店舗.店舗CD"
			xStr = xStr & " AND 表示切替日 >= '" & LEFT(cfSetDatetime(),10) & "'"
			xStr = xStr & " WHERE M_店舗.企業CD=M_勤怠基本.企業CD"
			xStr = xStr & " AND FCｵｰﾅｰ企業CD=" & CStr(SESSION("WK_ComCD"))
			xStr = xStr & ")"
			xStr = xStr & " ORDER BY M_勤怠基本.企業CD"
		Else
			xStr = xStr & " WHERE M_勤怠基本.企業CD = " & vKigyoCd
		End If
	Else
		xStr = xStr & " WHERE EXISTS (SELECT * FROM M_店舗 LEFT JOIN M_企業修正 AS ＦＣ設定 ON ＦＣ設定.企業CD = M_店舗.FCｵｰﾅｰ企業CD"
		xStr = xStr & "  WHERE M_勤怠基本.企業CD = (CASE WHEN ＦＣ設定.ＦＣ店舗設定 = 1 THEN M_店舗.FCｵｰﾅｰ企業CD ELSE M_店舗.企業CD END)"
		xStr = xStr & "    AND M_店舗.企業CD = " & vKigyoCd
		xStr = xStr & "    AND M_店舗.店舗CD = " & vTenpoCd
		xStr = xStr & ")"
	End if
	
    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, rListCnt, rListTbl, "afGetKintaiKihon(download_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'SQL_SUCCESS
    Case SQL_DATA_NONE
		apstrMessage = Replace(MSG_INF005, "{0}", "勤怠基本")
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    apstrMessage = MSG_ERR001
        Else
		    apstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select


	afGetKintaiKihon = True
	
End Function

Function afGetShoninKbn(ByVal vstrKitenDay, ByRef rValue)
'************************************************************************
'*	関数名			: Function afGetShoninKbn
'*	機能概要		: 本部承認区分の取得処理
'*	引数			: ByVal vstrKitenDay :起点日(IN)
'*					: ByRef rValue       :本部承認区分(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 12.1.11 No.303 新勤怠管理 by 吉村
'*					: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xKigyoCd
Dim xListCnt
Dim xListTbl()
Dim xResultCode
	
	afGetShoninKbn = False
	
	If CStr(Session("wk_ComType")) = CON_TENPO Then
		xStr = "SELECT"
		xStr = xStr & " [FCｵｰﾅｰ企業CD]"
		xStr = xStr & " FROM [M_店舗]"
		xStr = xStr & " LEFT JOIN [M_企業修正] AS ＦＣ設定"
		xStr = xStr & " ON ＦＣ設定.[企業CD] = [M_店舗].[FCｵｰﾅｰ企業CD]"
		xStr = xStr & " WHERE [M_店舗].[企業CD]=" & Session("WK_ComCd")
		xStr = xStr & " AND [M_店舗].[店舗CD]=" & Session("WK_BrcCd")
		xStr = xStr & " AND ＦＣ設定.ＦＣ店舗設定 = 1"

        xResultCode = cfSelectFirstData_CPT(xStr, Nothing, xKigyoCd, "afGetShoninKbn(download_Control.asp)", SESSION("PROCID"), apblnDegugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
			'SQL_SUCCESS
        Case SQL_DATA_NONE
			xKigyoCd = 0
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
			    apstrMessage = MSG_ERR001
            Else
			    apstrMessage = MSG_ERR057
            End If
			Exit Function
        End Select
		If CLng(xKigyoCd) = 0 Then
			xKigyoCd = Session("WK_ComCD")
		End If

	End If
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [M_勤怠基本].[本部承認区分]"
	If Trim(CStr(Session("wk_ComType"))) = CON_TENPO Then
		xStr = xStr & " FROM [M_勤怠基本]"
		xStr = xStr & " WHERE 企業CD = " & xKigyoCd
	Else
		xStr = xStr & " FROM ("
		xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, Session("wk_ComCd"), Session("LogonId"))
		xStr = xStr & ") AS TMP_店舗"
		xStr = xStr & " LEFT JOIN [M_店舗]"
		xStr = xStr & " ON [M_店舗].[企業CD] = TMP_店舗.企業CD"
		xStr = xStr & " AND [M_店舗].[店舗CD] = TMP_店舗.店舗CD"
		xStr = xStr & " LEFT JOIN [M_企業修正] AS ＦＣ設定"
		xStr = xStr & " ON ＦＣ設定.[企業CD] = [M_店舗].[FCｵｰﾅｰ企業CD]"
		xStr = xStr & " LEFT JOIN [M_勤怠基本]"
		xStr = xStr & " ON [M_勤怠基本].[企業CD] = (CASE WHEN ＦＣ設定.ＦＣ店舗設定 = 1 THEN [M_店舗].[FCｵｰﾅｰ企業CD] ELSE [M_店舗].[企業CD] END)"
		xStr = xStr & " WHERE [M_勤怠基本].[本部承認区分]=1"
		xStr = xStr & " AND TMP_店舗.表示切替日 > '" & vstrKitenDay & "'"
	End If

    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, xListCnt, xListTbl, "afGetShoninKbn(download_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'SQL_SUCCESS
		rValue = CLng(xListTbl(0,0))
    Case SQL_DATA_NONE
		rValue = 0
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    apstrMessage = MSG_ERR001
        Else
		    apstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select

	
	afGetShoninKbn = True
	
End Function

Function afReaLine(ByVal vColCount, ByVal vstrLineEnd)
'************************************************************************
'*  関数名      : Sub afReaLine()
'*  機能概要    : CSV出力用に一行読込
'*  引数        : ByVal vstrLineEnd : 行末文字（vbCrLf か vbLf を想定）
'*  戻り値      : CSV文字列（行末改行アリ）
'*  備考        : グローバル変数objRSを利用
'*  更新履歴    : Rev 16.3.30 新規作成 by力久
'************************************************************************
    Dim xCol
    Dim xBuf
    xBuf = ""
    For xCol = 0 To vColCount - 1
        If xCol > 0 Then
            xBuf = xBuf & ","
        End If
        xBuf = xBuf & objRS(xCol)
    Next
    afReaLine = xBuf & vstrLineEnd
End Function
%>
