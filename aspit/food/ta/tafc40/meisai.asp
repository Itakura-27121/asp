<!-- meisai.asp -->
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 明細画面を表示
'*  備考        :
'*  更新履歴    : Rev 18.1.23  No.17_084 売上日報、金種入力対応(s-812) 新規作成 by 吉村み
'*              : Rev 19.8.9   No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'*              : Rev 19.10.30 No.19_035  ios12,android9対応(s-978)  by 川浪
'*              : Rev 20.5.20  No.151 日報事前入力の計算項目の登録値を修正(help-5574) by 吉村み
'*              : Rev 22.6.3   V2A9-386 売上日報入力の入力欄移動でEnterキーが使えない件（help-7873） by 松尾
'************************************************************************

Function afMeisaiMain()
'************************************************************************
'*  関数名　　　: Function afMeisaiMain()
'*  機能概要　　: 明細部ﾃﾞｰﾀ取得処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴    : Rev 18.1.23 No.17_084 売上日報、金種入力対応(s-812) 新規作成 by 吉村み
'*              : Rev 19.8.9  No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'************************************************************************

	afMeisaiMain = False

	'引数のｾｯﾄ
	'①選択店舗CDの取得
	If Not afGetTenpoCd() Then
        Exit Function
    End If
	
	'②端数値引区分を取得
	If Not afGetHasuu() Then
        Exit Function
    End if

    '③日報事前入力データ登録区分を取得
    If Not afGetInputDataTourokuKubun Then
        Exit Function
    End If

    '④日報事前入力データを取得
    If Not afGetInputData Then
        Exit Function
    End If

    '⑤日報事前入力データの合計値等を取得（値引後売上、合計、理論残高、金種合計、標準税率分・軽減税率分）
    If Not afGetSumInputData Then
        Exit Function
    End If    

    '⑥日報事前入力2のデータを取得
    If Not afGetInputData2 Then
        Exit Function
    End If

	'⑦入力制御要否を取得
    'A_日別売上Fが作成されるまで（連携データが届くまで）は日報事前入力可能とする
    If Not afSearchExistUriageData Then
        Exit Function
    End If

    '⑧軽減税率開始日を取得
    If Not afGetReducedTaxRateStartDate Then
        Exit Function
    End If
	
	afMeisaiMain = True

End Function

Function afTourokuMain()
'************************************************************************
'*  関数名　　　: Function afTourokuMain()
'*  機能概要　　: ﾃﾞｰﾀ更新処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 18.1.23 No.17_084 売上日報、金種入力対応(s-812) 新規作成 by 吉村み
'************************************************************************
    Dim xblnDataExistFlg

	afTourokuMain = False

	'登録用ｾｯｼｮﾝID & 更新日付
	apstrTourokuSession = Session("LogonID")
	apstrTourokuSysDate = cfSetdatetime()
	
	'①A_日報事前入力F ﾃﾞｰﾀ存在ﾁｪｯｸ
    If Not afSearchExist(0, xblnDataExistFlg) Then
		'ｴﾗｰ
		Exit Function
    Else
        If Not xblnDataExistFlg Then
		    'ﾃﾞｰﾀ無
            '②-1登録処理
            If Not apblnInputNoneFlg Then
                '全項目未入力でなければ登録を行う
			    If Not afInsertUriage() Then
				    Exit Function
			    End If
            End If
            apintErrCd = 10
        Else
		    'ﾃﾞｰﾀ有
		    '②-2更新処理
		    If Not afUpdateUriage() Then
			    Exit Function
		    End If
		    apintErrCd = 11
        End If
    End If

	'③A_日報事前入力F2 ﾃﾞｰﾀ存在ﾁｪｯｸ
    If Not afSearchExist(1, xblnDataExistFlg) Then
		'ｴﾗｰ
		Exit Function
    Else
        If Not xblnDataExistFlg Then
		    'ﾃﾞｰﾀ無
            '④-1登録処理
            If Not apblnInputNoneFlg Then
                '全項目未入力でなければ登録を行う			    
			    If Not afInsert2Uriage() Then
				    Exit Function
			    End If
            End If
            apintErrCd = 10
        Else
		    'ﾃﾞｰﾀ有
		    '④-2更新処理
		    If Not afUpdate2Uriage() Then
			    Exit Function
		    End If
		    apintErrCd = 11
        End If
    End If

	afTourokuMain = True

End Function

Function afGetTenpoCd()
'************************************************************************
'*  関数名　　　: Function afGetTenpoCd()
'*  機能概要　　: 店舗CD・店舗名称を取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 18.1.23 No.17_084 売上日報、金種入力対応(s-812) 新規作成 by 吉村み
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xResultCode

	afGetTenpoCd = False

	xSql = ""
	xSql = xSql & "SELECT 表示店舗CD , 表示名称"
	xSql = xSql & "  FROM MT_店舗選択表示"
	xSql = xSql & " WHERE ﾛｸﾞｵﾝ企業CD = " & aplngKigyoCd
	xSql = xSql & "   AND 表示店舗区分 = 0"
	xSql = xSql & "   AND 表示企業CD = " & aplngKigyoCd
	xSql = xSql & "   AND 表示順 IN (" & aplngSelIndx & ")"
	xSql = xSql & "   AND 表示切替日 >= '" & apstrKitenDay & "'"

	'店舗CDﾃﾞｰﾀ取得
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, xData, "afGetTenpoCd(meisai.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
		aplngSelTenpo     = xData(0,0)
		apstrSelTenpoName = xData(1,0)
    Case SQL_DATA_NONE
		apintErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintErrCd = G_CON_RESULT_CODE_NG
        End If
		Exit Function
    End Select

	afGetTenpoCd = True

End Function

Function afGetHasuu()
'************************************************************************
'*  関数名　　　: Function afGetHasuu()
'*  機能概要　　: 端数値引区分を取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 18.1.23 No.17_084 売上日報、金種入力対応(s-812) 新規作成 by 吉村み
'************************************************************************
Dim xSql
Dim xResultCode

	afGetHasuu = False

	'A_売上基本Fから端数値引区分の取得
	xSql = "SELECT 端数値引区分 FROM M_売上基本 WHERE 企業CD = " & aplngKigyoCd

    xResultCode = cfSelectFirstData_CPT(xSql, Nothing, apintHasuu, "afGetHasuu(meisai.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		'検索データ無し
		apintErrCd = 5
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintErrCd = G_CON_RESULT_CODE_NG
        End If
		Exit Function
    End Select

	afGetHasuu = True

End Function

Function afGetInputDataTourokuKubun()
'************************************************************************
'*  関数名      : Function afGetInputDataTourokuKubun
'*  機能概要    : 日報事前入力データ登録区分を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 更新ボタン押下時のメッセージに利用
'*  更新履歴    : Rev 18.1.23 No.17_084 売上日報、金種入力対応(s-812) 新規作成 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetInputDataTourokuKubun = False
    Set xParameterList = New ParameterList
        
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & " 日報事前入力データ登録区分"
    xSql = xSql & " FROM M_企業修正 WITH(NOLOCK)"
    xSql = xSql & " WHERE 企業CD = ?"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetInputDataTourokuKubun(meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '取得した日報事前入力データ登録区分を変数にセット
        aplngInputDataTourokuKubun = cfTryCLng(xDBResult.RecordTbl(0,0),P_CON_INPUT_DATA_TOUROKU_KUBUN_UWAGAKI)
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            apintErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintErrCd = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    afGetInputDataTourokuKubun = True
    
End Function

Function afGetInputData()
'************************************************************************
'*  関数名　　　: Function afGetInputData()
'*  機能概要　　: 日報事前入力データを取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 18.1.23 No.17_084 売上日報、金種入力対応(s-812) 新規作成 by 吉村み
'************************************************************************
    Dim xSql
    Dim xCnt
    Dim xIdx
    Dim xResultCode
    Dim xParameterList

	afGetInputData = False
    Set xParameterList = New ParameterList
	apintDataExistFlg = 1	'ﾃﾞｰﾀ有りﾓｰﾄﾞ

	'SQL文
	xSql = ""
	xSql = xSql & " SELECT " & afMakeUriageKoumoku()
	xSql = xSql & " FROM A_日報事前入力F WITH(NOLOCK)"
	xSql = xSql & " WHERE A_日報事前入力F.企業CD = ?"
	xSql = xSql & " AND A_日報事前入力F.店舗CD = ?"
	xSql = xSql & " AND A_日報事前入力F.売上日 = ?"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngSelTenpo, 4, 0)     '店舗CD, numeric(4, 0)
    Call xParameterList.AddVarchar(apstrSelUriage, 10)      '売上日, varchar(10)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xCnt, apstrTblData, "afGetInputData(meisai.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
	    '検索データ無し
		Redim Preserve apstrTblData(73,0)
		apintDataExistFlg = 0	'ﾃﾞｰﾀ無しﾓｰﾄﾞ
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintErrCd = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
		Exit Function
    End Select
    Set xParameterList = Nothing
	afGetInputData = True

End Function

Function afMakeUriageKoumoku()
'************************************************************************
'*  関数名　　　: Function afMakeUriageKoumoku()
'*  機能概要　　: A_日報事前入力F の項目名を取得
'*  引数　　　　: 無し
'*  戻り値　　　: 項目名のSQL
'*  備考　　　　: 
'*  更新履歴　　: Rev 18.1.23 No.17_084 売上日報、金種入力対応(s-812) 新規作成 by 吉村み
'*              : Rev 19.8.9  No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'************************************************************************
Dim xSql

	xSql = ""
	xSql = xSql & "  企業CD"
	xSql = xSql & " ,店舗CD"
	xSql = xSql & " ,売上日"
	xSql = xSql & " ,天候"
	xSql = xSql & " ,総売上"
	xSql = xSql & " ,割引件数"
	xSql = xSql & " ,割引金額"
	xSql = xSql & " ,値引件数"
	xSql = xSql & " ,値引金額"
	xSql = xSql & " ,販促券件数"
	xSql = xSql & " ,販促券金額"
	xSql = xSql & " ,ｻｰﾋﾞｽ料"
	xSql = xSql & " ,純売上"
	xSql = xSql & " ,外税対象売上"
	xSql = xSql & " ,内税対象売上"
	xSql = xSql & " ,非課税対象売上"
	xSql = xSql & " ,消費税"
	xSql = xSql & " ,内税消費税"
	xSql = xSql & " ,組数"
	xSql = xSql & " ,客数"
	xSql = xSql & " ,現金売上件数"
	xSql = xSql & " ,現金売上金額"
	xSql = xSql & " ,ｸﾚｼﾞｯﾄ売上件数"
	xSql = xSql & " ,ｸﾚｼﾞｯﾄ売上金額"
	xSql = xSql & " ,金券売上件数"
	xSql = xSql & " ,金券売上金額"
	xSql = xSql & " ,ｸｰﾎﾟﾝ売上釣銭あり件数"
	xSql = xSql & " ,ｸｰﾎﾟﾝ売上釣銭あり金額"
	xSql = xSql & " ,ｸｰﾎﾟﾝ売上釣銭なし件数"
	xSql = xSql & " ,ｸｰﾎﾟﾝ売上釣銭なし金額"
	xSql = xSql & " ,掛売売上件数"
	xSql = xSql & " ,掛売売上金額"
	xSql = xSql & " ,端数値引件数"
	xSql = xSql & " ,端数値引金額"
	xSql = xSql & " ,戻し件数"
	xSql = xSql & " ,戻し金額"
	xSql = xSql & " ,訂正件数"
	xSql = xSql & " ,訂正金額"
	xSql = xSql & " ,準備金"
	xSql = xSql & " ,入金件数"
	xSql = xSql & " ,入金金額"
	xSql = xSql & " ,出金件数"
	xSql = xSql & " ,出金金額"
	xSql = xSql & " ,返金件数"
	xSql = xSql & " ,返金金額"
	xSql = xSql & " ,ﾚｼﾞ残高"
	xSql = xSql & " ,銀行入金額"
	xSql = xSql & " ,釣銭回収額"
	xSql = xSql & " ,過不足"
	xSql = xSql & " ,仕入準備金"
	xSql = xSql & " ,仕入金"
	xSql = xSql & " ,繰越準備金"
	xSql = xSql & " ,入金後過不足"
	xSql = xSql & " ,金種10000"
	xSql = xSql & " ,金種5000"
	xSql = xSql & " ,金種2000"
	xSql = xSql & " ,金種1000"
	xSql = xSql & " ,金種500"
	xSql = xSql & " ,金種100"
	xSql = xSql & " ,金種50"
	xSql = xSql & " ,金種10"
	xSql = xSql & " ,金種5"
	xSql = xSql & " ,金種1"
	xSql = xSql & " ,値割引税"
	xSql = xSql & " ,ﾕｰｻﾞID"
	xSql = xSql & " ,更新日付"
	xSql = xSql & " ,外税対象売上_標準税率分"
	xSql = xSql & " ,外税対象売上_軽減税率分"
	xSql = xSql & " ,内税対象売上_標準税率分"
	xSql = xSql & " ,内税対象売上_軽減税率分"
	xSql = xSql & " ,消費税_標準税率分"
	xSql = xSql & " ,消費税_軽減税率分"
	xSql = xSql & " ,内税消費税_標準税率分"
	xSql = xSql & " ,内税消費税_軽減税率分"
	
	afMakeUriageKoumoku = xSql

End Function

Function afGetSumInputData()
'************************************************************************
'*  関数名　　　: Function afGetSumInputData()
'*  機能概要　　: 日報事前入力データの合計値等を取得（値引後売上、合計、理論残高、金種合計、標準税率分・軽減税率分）
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 18.1.23 No.17_084 売上日報、金種入力対応(s-812) 新規作成 by 吉村み
'*              : Rev 19.8.9  No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'************************************************************************
Dim xSql
Dim xCnt
Dim xIdx
Dim xResultCode
Dim xParameterList

	afGetSumInputData = False
    Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "  A_日報事前入力F.総売上"
	xSql = xSql & "  - A_日報事前入力F.割引金額"
	xSql = xSql & "  - A_日報事前入力F.値引金額"
	xSql = xSql & "  - A_日報事前入力F.販促券金額 AS 値引後売上"
	xSql = xSql & ", A_日報事前入力F.純売上"
	xSql = xSql & "  + A_日報事前入力F.消費税 AS 合計"
	xSql = xSql & ", ISNULL(A_日報事前入力F.準備金,0)"
	xSql = xSql & "  + ISNULL(A_日報事前入力F.現金売上金額,0)"
	xSql = xSql & "  + ISNULL(A_日報事前入力F.入金金額,0)"
	xSql = xSql & "  - ISNULL(A_日報事前入力F.出金金額,0)"
	xSql = xSql & "  - ISNULL(A_日報事前入力F.返金金額,0) AS 理論残高"
	xSql = xSql & ", A_日報事前入力F.金種10000 * 10000"
	xSql = xSql & "  + A_日報事前入力F.金種5000 * 5000"
	xSql = xSql & "  + A_日報事前入力F.金種2000 * 2000"
	xSql = xSql & "  + A_日報事前入力F.金種1000 * 1000"
	xSql = xSql & "  + A_日報事前入力F.金種500 * 500"
	xSql = xSql & "  + A_日報事前入力F.金種100 * 100"
	xSql = xSql & "  + A_日報事前入力F.金種50 * 50"
	xSql = xSql & "  + A_日報事前入力F.金種10 * 10"
	xSql = xSql & "  + A_日報事前入力F.金種5 * 5"
	xSql = xSql & "  + A_日報事前入力F.金種1 AS 金種金額合計"
    xSql = xSql & ", A_日報事前入力F.外税対象売上_標準税率分"
    xSql = xSql & "  + A_日報事前入力F.外税対象売上_軽減税率分 AS 外税対象売上"
    xSql = xSql & ", A_日報事前入力F.内税対象売上_標準税率分"
    xSql = xSql & "  + A_日報事前入力F.内税対象売上_軽減税率分 AS 内税対象売上"
    xSql = xSql & ", A_日報事前入力F.消費税_標準税率分"
    xSql = xSql & "  + A_日報事前入力F.消費税_軽減税率分 AS 消費税"
    xSql = xSql & ", A_日報事前入力F.内税消費税_標準税率分"
    xSql = xSql & "  + A_日報事前入力F.内税消費税_軽減税率分 AS 内税消費税"
	xSql = xSql & " FROM A_日報事前入力F WITH(NOLOCK)"
	xSql = xSql & " WHERE A_日報事前入力F.企業CD = ?"
	xSql = xSql & " AND A_日報事前入力F.店舗CD = ?"
	xSql = xSql & " AND A_日報事前入力F.売上日 = ?"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngSelTenpo, 4, 0)     '店舗CD, numeric(4, 0)
    Call xParameterList.AddVarchar(apstrSelUriage, 10)      '売上日, varchar(10)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xCnt, apstrGoukeiData, "afGetSumInputData(meisai.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		'検索データ無し
		Redim Preserve apstrGoukeiData(7,0)
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintErrCd = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
		Exit Function
    End Select
    Set xParameterList = Nothing
	afGetSumInputData = True

End Function

Function afGetInputData2()
'************************************************************************
'*  関数名　　　: Function afGetInputData2()
'*  機能概要　　: 日報事前入力2のデータを取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 18.1.23 No.17_084 売上日報、金種入力対応(s-812) 新規作成 by 吉村み
'************************************************************************
Dim xSql
Dim xCnt
Dim xIdx
Dim xResultCode
Dim xParameterList

	afGetInputData2 = False
    Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " SELECT " & afMakeUriage2Koumoku()
	xSql = xSql & " FROM A_日報事前入力F2 WITH(NOLOCK)"
	xSql = xSql & " WHERE A_日報事前入力F2.企業CD = ?"
	xSql = xSql & " AND A_日報事前入力F2.店舗CD = ?"
	xSql = xSql & " AND A_日報事前入力F2.売上日 = ?"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngSelTenpo, 4, 0)     '店舗CD, numeric(4, 0)
    Call xParameterList.AddVarchar(apstrSelUriage, 10)      '売上日, varchar(10)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xCnt, apstrTbl2Data, "afGetInputData2(meisai.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
	'検索データ無し
		Redim Preserve apstrTbl2Data(11,0)
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintErrCd = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
		Exit Function
    End Select
    Set xParameterList = Nothing
	afGetInputData2 = True

End Function

Function afMakeUriage2Koumoku()
'************************************************************************
'*  関数名　　　: Function afMakeUriage2Koumoku()
'*  機能概要　　: A_日報事前入力F2 の項目名を取得
'*  引数　　　　: 無し
'*  戻り値　　　: 項目名のSQL
'*  備考　　　　: 
'*  更新履歴　　: Rev 18.1.23 No.17_084 売上日報、金種入力対応(s-812) 新規作成 by 吉村み
'************************************************************************
Dim xSql

	xSql = ""
	xSql = xSql & "  企業CD"
	xSql = xSql & " ,店舗CD"
	xSql = xSql & " ,売上日"
	xSql = xSql & " ,販促対象売上"
	xSql = xSql & " ,立替金"
	xSql = xSql & " ,領収証発行金額"
	xSql = xSql & " ,ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数"
	xSql = xSql & " ,ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額"
	xSql = xSql & " ,会計前一括取消件数"
	xSql = xSql & " ,会計前一括取消金額"
	xSql = xSql & " ,ﾕｰｻﾞID"
	xSql = xSql & " ,更新日付"
	
	afMakeUriage2Koumoku = xSql

End Function

Function afSearchExistUriageData()
'************************************************************************
'*  関数名      : Function afSearchExistUriageData
'*  機能概要    : 既存の売上データ存在チェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 18.1.23 No.17_084 売上日報、金種入力対応(s-812) 新規作成 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afSearchExistUriageData = False
    apintInputControl = 0
    Set xParameterList = New ParameterList
        
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT 企業CD"
    xSql = xSql & " FROM A_日別売上F WITH(NOLOCK)"
    xSql = xSql & " WHERE 企業CD = ?"
    xSql = xSql & " AND 店舗CD = ?"
    xSql = xSql & " AND 売上日 = ?"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngSelTenpo, 4, 0)     '店舗CD, numeric(4, 0)
    Call xParameterList.AddVarchar(apstrSelUriage, 10)      '売上日, varchar(10)
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afSearchExistUriageData(meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
		'制御有り
		apintInputControl = 1
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            apintErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintErrCd = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    afSearchExistUriageData = True
    
End Function

Function afGetReducedTaxRateStartDate()
'************************************************************************
'*  関数名　　　: Function afGetReducedTaxRateStartDate()
'*  機能概要　　: 軽減税率開始日を取得する
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 19.8.9  No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'************************************************************************
Dim xSql
Dim xResultCode

	afGetReducedTaxRateStartDate = False

	xSql = ""
	xSql = xSql & " SELECT  "
	xSql = xSql & "   軽減税率開始日"
	xSql = xSql & " FROM"
	xSql = xSql & "   M_ｺﾝﾄﾛｰﾙ WITH(NOLOCK)"
	xSql = xSql & " WHERE"
	xSql = xSql & "   ID = 1 "

	'軽減税率開始日を取得
    xResultCode = cfSelectFirstData_CPT(xSql, Nothing, apstrReducedTaxRate, "afGetReducedTaxRateStartDate(meisai.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		'検索データ無し
		apintErrCd = 5
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintErrCd = G_CON_RESULT_CODE_NG
        End If
		Exit Function
    End Select
    
	afGetReducedTaxRateStartDate = True

End Function

Sub asSetRequest()
'************************************************************************
'*  関数名　　　: Sub asSetRequest()
'*  機能概要　　: 登録用項目を取得
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 18.1.23  No.17_084 売上日報、金種入力対応(s-812) 新規作成 by 吉村み
'*              : Rev 19.8.9   No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'*              : Rev 20.5.20  No.151 日報事前入力の計算項目の登録値を修正(help-5574) by 吉村み
'************************************************************************
    Dim xIdx

	'A_日報事前入力F
    Redim Preserve apstrKoushinArray(73)
	apstrKoushinArray(P_CON_KIGYO_CD            ) = aplngKigyoCd					           '企業CD
	apstrKoushinArray(P_CON_TENPO_CD            ) = aplngSelTenpo					           '店舗CD
	apstrKoushinArray(P_CON_URIAGE_DATE         ) = apstrSelUriage					           '売上日
	apstrKoushinArray(P_CON_TENKOU              ) = Request("selWether")			           '天候
	apstrKoushinArray(P_CON_SOU_URI             ) = cfTryCLng(Request("txtSouuri"),NULL)	   '総売上
	apstrKoushinArray(P_CON_WARIBIKI_KENSU      ) = cfTryCLng(Request("txtWaribikiKumi"),NULL) '割引件数
	apstrKoushinArray(P_CON_WARIBIKI_KINGAKU    ) = cfTryCLng(Request("txtWaribiki"),NULL)	   '割引金額
	apstrKoushinArray(P_CON_NEBIKI_KENSU        ) = cfTryCLng(Request("txtNebikiKumi"),NULL)   '値引件数
	apstrKoushinArray(P_CON_NEBIKI_KINGAKU      ) = cfTryCLng(Request("txtNebiki"),NULL)	   '値引金額
	apstrKoushinArray(P_CON_HANSOKU_KENSU       ) = cfTryCLng(Request("txtHansokuKumi"),NULL)  '販促件数
	apstrKoushinArray(P_CON_HANSOKU_KINGAKU     ) = cfTryCLng(Request("txtHansoku"),NULL)	   '販促金額
	apstrKoushinArray(P_CON_SERVICE             ) = cfTryCLng(Request("txtService"),NULL)      'ｻｰﾋﾞｽ料
	apstrKoushinArray(P_CON_JUN_URI             ) = cfTryCLng(Request("txtJyunuri"),NULL)	   '純売上
    apstrKoushinArray(P_CON_SOTO_ZEI_TAISHO     ) = cfTryCLng(Request("hidSoto"),NULL)         '外税対象売上
    apstrKoushinArray(P_CON_UCHI_ZEI_TAISHO     ) = cfTryCLng(Request("hidUchi"),NULL)         '内税対象売上
	apstrKoushinArray(P_CON_HI_KAZEI_TAISHO     ) = cfTryCLng(Request("txtHika"),NULL)		   '非課税
    apstrKoushinArray(P_CON_SHOHIZEI            ) = cfTryCLng(Request("hidSyouhi"),NULL)       '消費税
    apstrKoushinArray(P_CON_UCHI_ZEI_SHOHIZEI   ) = cfTryCLng(Request("hidUchiSyouhi"),NULL)   '内税消費税
	apstrKoushinArray(P_CON_KUMI_SUU            ) = cfTryCLng(Request("txtKumi"),NULL)		   '組数
	apstrKoushinArray(P_CON_KYAKU_SUU           ) = cfTryCLng(Request("txtKyaku"),NULL)		   '客数
	apstrKoushinArray(P_CON_GENKIN_URI_KENSU    ) = cfTryCLng(Request("txtGenkumi"),NULL)	   '現金組数
	apstrKoushinArray(P_CON_GENKIN__URI_KINGAKU ) = cfTryCLng(Request("txtGen"),NULL)		   '現金金額
	apstrKoushinArray(P_CON_CREDIT_URI_KENSU    ) = cfTryCLng(Request("txtCrekumi"),NULL)	   'クレジット件数
	apstrKoushinArray(P_CON_CREDIT_URI_KINGAKU  ) = cfTryCLng(Request("txtCre"),NULL)		   'クレジット売上
	apstrKoushinArray(P_CON_KIN_KEN_URI_KENSU   ) = cfTryCLng(Request("txtKinkumi"),NULL)	   '金券件数
	apstrKoushinArray(P_CON_KIN_KEN_URI_KINGAKU ) = cfTryCLng(Request("txtKin"),NULL)		   '金券金額
	apstrKoushinArray(P_CON_COUPON_ARI_KENSU    ) = cfTryCLng(Request("txtCTAkumi"),NULL)	   'ｸｰﾎﾟﾝ釣銭有り組数
	apstrKoushinArray(P_CON_COUPON_ARI_KINGAKU  ) = cfTryCLng(Request("txtCTA"),NULL)		   'ｸｰﾎﾟﾝ釣銭有り金額
	apstrKoushinArray(P_CON_COUPON_NASI_KENSU   ) = cfTryCLng(Request("txtCTNkumi"),NULL)	   'ｸｰﾎﾟﾝ釣銭無し組数
	apstrKoushinArray(P_CON_COUPON_NASI_KINGAKU ) = cfTryCLng(Request("txtCTN"),NULL)		   'ｸｰﾎﾟﾝ釣銭無し金額
	apstrKoushinArray(P_CON_KAKE_URI_KENSU      ) = cfTryCLng(Request("txtKakekumi"),NULL)	   '掛売組数
	apstrKoushinArray(P_CON_KAKE_URI_KINGAKU    ) = cfTryCLng(Request("txtKake"),NULL)		   '掛売金額
	apstrKoushinArray(P_CON_HASUU_NEBIKI_KENSU  ) = cfTryCLng(Request("txtHasukumi"),NULL)	   '販促組数
	apstrKoushinArray(P_CON_HASUU_NEBIKI_KINGAKU) = cfTryCLng(Request("txtHasu"),NULL)		   '販促金額
	apstrKoushinArray(P_CON_MODOSI_KENSU        ) = cfTryCLng(Request("txtModoken"),NULL)	   '会計後一括取消組数
	apstrKoushinArray(P_CON_MODOSI_KINGAKU      ) = cfTryCLng(Request("txtModo"),NULL)		   '会計後一括取消金額
	apstrKoushinArray(P_CON_TEISEI_KENSU        ) = cfTryCLng(Request("txtTeiken"),NULL)	   'POSﾒﾆｭｰ組数
	apstrKoushinArray(P_CON_TEISEI_KINGAKU      ) = cfTryCLng(Request("txtTei"),NULL)		   'POSﾒﾆｭｰ金額
	apstrKoushinArray(P_CON_JUNBI_KIN           ) = cfTryCLng(Request("txtJyunbi"),NULL)	   '準備金
	apstrKoushinArray(P_CON_NYUKIN_KENSU        ) = cfTryCLng(Request("txtNyuken"),NULL)	   '入金件数
	apstrKoushinArray(P_CON_NYUKIN_KINGAKU      ) = cfTryCLng(Request("txtNyu"),NULL)		   '入金金額
	apstrKoushinArray(P_CON_SHUKKIN_KENSU       ) = cfTryCLng(Request("txtSyuken"),NULL)	   '出金組数
	apstrKoushinArray(P_CON_SHUKKIN_KINGAKU     ) = cfTryCLng(Request("txtSyu"),NULL)		   '出金金額
	apstrKoushinArray(P_CON_HENKIN_KENSU        ) = cfTryCLng(Request("txtHenken"),NULL)	   '返金組数
	apstrKoushinArray(P_CON_HENKIN_KINGAKU      ) = cfTryCLng(Request("txtHen"),NULL)		   '返金金額
	apstrKoushinArray(P_CON_REJI_ZANDAKA        ) = cfTryCLng(Request("txtRejiZan"),NULL)	   'レジ残高
	apstrKoushinArray(P_CON_GINKOU_NYUKIN_GAKU  ) = cfTryCLng(Request("txtGinnyu"),NULL)	   '銀行入金額
	apstrKoushinArray(P_CON_TURISEN_GAKU        ) = cfTryCLng(Request("txtTuri"),NULL)		   '釣銭回収額
	apstrKoushinArray(P_CON_KABUSOKU            ) = cfTryCLng(Request("txtKabu"),NULL)		   '過不足
	apstrKoushinArray(P_CON_SHIIRE_JUNBI_KIN    ) = cfTryCLng(Request("txtShiireJ"),NULL)	   '仕入準備金
	apstrKoushinArray(P_CON_SHIIRE_KIN          ) = cfTryCLng(Request("txtShiire"),NULL)	   '仕入金
	apstrKoushinArray(P_CON_KURIKOSI_JUNBI_KIN  ) = cfTryCLng(Request("txtKuri"),NULL)		   '繰越準備金
	apstrKoushinArray(P_CON_NYUKIN_GO_KABUSOKU  ) = cfTryCLng(Request("txtNyukabu"),NULL)	   '入金後過不足
	apstrKoushinArray(P_CON_KINSHU_10000        ) = cfTryCLng(Request("txt10000"),NULL)		   '金種１００００
	apstrKoushinArray(P_CON_KINSHU_5000         ) = cfTryCLng(Request("txt5000"),NULL)		   '金種５０００
	apstrKoushinArray(P_CON_KINSHU_2000         ) = cfTryCLng(Request("txt2000"),NULL)		   '金種２０００
	apstrKoushinArray(P_CON_KINSHU_1000         ) = cfTryCLng(Request("txt1000"),NULL)		   '金種１０００
	apstrKoushinArray(P_CON_KINSHU_500          ) = cfTryCLng(Request("txt500"),NULL)		   '金種５００
	apstrKoushinArray(P_CON_KINSHU_100          ) = cfTryCLng(Request("txt100"),NULL)		   '金種１００
	apstrKoushinArray(P_CON_KINSHU_50           ) = cfTryCLng(Request("txt50"),NULL)		   '金種５０
	apstrKoushinArray(P_CON_KINSHU_10           ) = cfTryCLng(Request("txt10"),NULL)		   '金種１０
	apstrKoushinArray(P_CON_KINSHU_5            ) = cfTryCLng(Request("txt5"),NULL)			   '金種５
	apstrKoushinArray(P_CON_KINSHU_1            ) = cfTryCLng(Request("txt1"),NULL)			   '金種１
	apstrKoushinArray(P_CON_NEWARI_ZEI          ) = cfTryCLng(Request("txtNewaribikiZei"),NULL)'値割引税
    apstrKoushinArray(P_CON_SOTO_ZEI_TAISHO_STANDARD  ) = cfTryCLng(Request("hidSotoStandard"),NULL)          '外税対象売上_標準税率分
    apstrKoushinArray(P_CON_SOTO_ZEI_TAISHO_REDUCED   ) = cfTryCLng(Request("hidSotoReduced"),NULL)          '外税対象売上_軽減税率分
    apstrKoushinArray(P_CON_UCHI_ZEI_TAISHO_STANDARD  ) = cfTryCLng(Request("hidUchiStandard"),NULL)          '内税対象売上_標準税率分
    apstrKoushinArray(P_CON_UCHI_ZEI_TAISHO_REDUCED   ) = cfTryCLng(Request("hidUchiReduced"),NULL)          '内税対象売上_軽減税率分
    apstrKoushinArray(P_CON_SHOHIZEI_STANDARD         ) = cfTryCLng(Request("hidSyouhiStandard"),NULL)        '消費税_標準税率分
    apstrKoushinArray(P_CON_SHOHIZEI_REDUCED          ) = cfTryCLng(Request("hidSyouhiReduced"),NULL)        '消費税_軽減税率分
    apstrKoushinArray(P_CON_UCHI_ZEI_SHOHIZEI_STANDARD) = cfTryCLng(Request("hidUchiSyouhiStandard"),NULL)    '内税消費税_標準税率分
    apstrKoushinArray(P_CON_UCHI_ZEI_SHOHIZEI_REDUCED ) = cfTryCLng(Request("hidUchiSyouhiReduced"),NULL)    '内税消費税_軽減税率分
	
    'A_日報事前入力F2
    Redim Preserve apstrKoushinArray2(10)
	apstrKoushinArray2(P_CON_KIGYO_CD_2          )  = aplngKigyoCd					                     '企業CD
	apstrKoushinArray2(P_CON_TENPO_CD_2          )  = aplngSelTenpo					                     '店舗CD
	apstrKoushinArray2(P_CON_URIAGE_DATE_2       )  = apstrSelUriage					                 '売上日
	apstrKoushinArray2(P_CON_HANSOKU_TAISHO_URI_2) = cfTryCLng(Request("txtHansokuTaishoUriage"),NULL)	 '販促対象売上
	apstrKoushinArray2(P_CON_TATEKAE_KIN_2       ) = cfTryCLng(Request("txtTatekaeKin"),NULL)			 '立替金
	apstrKoushinArray2(P_CON_RYOSHUSHO_KINGAKU_2 ) = cfTryCLng(Request("txtRyoshushoHakkouKingaku"),NULL)'領収証発行金額
	apstrKoushinArray2(P_CON_HANDY_KENSU_2       ) = cfTryCLng(Request("txtHandyken"),NULL)			     'ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数
	apstrKoushinArray2(P_CON_HANDY_KINGAKU_2     ) = cfTryCLng(Request("txtHandy"),NULL)                 'ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額
	apstrKoushinArray2(P_CON_TORIKESI_KENSU_2    ) = cfTryCLng(Request("txtBeforeKaikeiken"),NULL)    	 '会計前一括取消件数
	apstrKoushinArray2(P_CON_TORIKESI_KINGAKU_2  ) = cfTryCLng(Request("txtBeforeKaikei"),NULL)          '会計前一括取消金額

    '計算に用いる項目が全て未入力の場合、計算結果も未入力とする
    '計算に用いる項目のいずれかに入力がある場合、未入力の項目は0とする
    '外税対象売上
    If ISNULL(apstrKoushinArray(P_CON_SOTO_ZEI_TAISHO_STANDARD)) And ISNULL(apstrKoushinArray(P_CON_SOTO_ZEI_TAISHO_REDUCED)) Then
        apstrKoushinArray(P_CON_SOTO_ZEI_TAISHO) = NULL
    Else
        If ISNULL(apstrKoushinArray(P_CON_SOTO_ZEI_TAISHO_STANDARD)) Then
            apstrKoushinArray(P_CON_SOTO_ZEI_TAISHO_STANDARD) = 0
        End If
        If ISNULL(apstrKoushinArray(P_CON_SOTO_ZEI_TAISHO_REDUCED)) Then
            apstrKoushinArray(P_CON_SOTO_ZEI_TAISHO_REDUCED) = 0
        End If
    End If
    '内税対象売上
    If ISNULL(apstrKoushinArray(P_CON_UCHI_ZEI_TAISHO_STANDARD)) And ISNULL(apstrKoushinArray(P_CON_UCHI_ZEI_TAISHO_REDUCED)) Then
        apstrKoushinArray(P_CON_UCHI_ZEI_TAISHO) = NULL
    Else
        If ISNULL(apstrKoushinArray(P_CON_UCHI_ZEI_TAISHO_STANDARD)) Then
            apstrKoushinArray(P_CON_UCHI_ZEI_TAISHO_STANDARD) = 0
        End If
        If ISNULL(apstrKoushinArray(P_CON_UCHI_ZEI_TAISHO_REDUCED)) Then
            apstrKoushinArray(P_CON_UCHI_ZEI_TAISHO_REDUCED) = 0
        End If
    End If
    '消費税
    If ISNULL(apstrKoushinArray(P_CON_SHOHIZEI_STANDARD)) And ISNULL(apstrKoushinArray(P_CON_SHOHIZEI_REDUCED)) Then
        apstrKoushinArray(P_CON_SHOHIZEI) = NULL
    Else
        If ISNULL(apstrKoushinArray(P_CON_SHOHIZEI_STANDARD)) Then
            apstrKoushinArray(P_CON_SHOHIZEI_STANDARD) = 0
        End If
        If ISNULL(apstrKoushinArray(P_CON_SHOHIZEI_REDUCED)) Then
            apstrKoushinArray(P_CON_SHOHIZEI_REDUCED) = 0
        End If
    End If
    '内税消費税
    If ISNULL(apstrKoushinArray(P_CON_UCHI_ZEI_SHOHIZEI_STANDARD)) And ISNULL(apstrKoushinArray(P_CON_UCHI_ZEI_SHOHIZEI_REDUCED)) Then
        apstrKoushinArray(P_CON_UCHI_ZEI_SHOHIZEI) = NULL
    Else
        If ISNULL(apstrKoushinArray(P_CON_UCHI_ZEI_SHOHIZEI_STANDARD)) Then
            apstrKoushinArray(P_CON_UCHI_ZEI_SHOHIZEI_STANDARD) = 0
        End If
        If ISNULL(apstrKoushinArray(P_CON_UCHI_ZEI_SHOHIZEI_REDUCED)) Then
            apstrKoushinArray(P_CON_UCHI_ZEI_SHOHIZEI_REDUCED) = 0
        End If
    End If

    '画面上の全項目が未入力か否かを変数に保持しておく（登録要否判断用）    
    apblnInputNoneFlg = True

    '天候をチェックする
    If apstrKoushinArray(P_CON_TENKOU) <> "0" Then
        apblnInputNoneFlg = False
    End If

    If apblnInputNoneFlg Then
        'A_日報事前入力Fの項目をチェックする
        For xIdx = P_CON_SOU_URI To P_CON_NEWARI_ZEI
            If Not ISNULL(apstrKoushinArray(xIdx)) Then
                apblnInputNoneFlg = False
                Exit For
            End If
        Next
    End If

    If apblnInputNoneFlg Then
        'A_日報事前入力F2の項目をチェックする
        For xIdx = P_CON_HANSOKU_TAISHO_URI_2 To P_CON_TORIKESI_KINGAKU_2
            If Not ISNULL(apstrKoushinArray2(xIdx)) Then
                apblnInputNoneFlg = False
                Exit For
            End If
        Next
    End If

End Sub

Function afSearchExist(ByVal vTableMode, ByRef rblnDataExistFlg)
'************************************************************************
'*  関数名　　　: Function afSearchExist
'*  機能概要　　: ﾃﾞｰﾀ存在ﾁｪｯｸ
'*  引数　　　　: ByVal vTableMode       : ﾃｰﾌﾞﾙの種類(IN)
'*      　　　　: ByRef rblnDataExistFlg : 対象テーブルのデータの有無(OUT)
'*  戻り値　　　: True:正常時、False:異常時
'*  備考　　　　: 
'*  更新履歴　　: Rev 18.1.23 No.17_084 売上日報、金種入力対応(s-812) 新規作成 by 吉村み
'************************************************************************
Dim xSql
Dim xData
Dim xResult
Dim xParameterList

    afSearchExist = False
    rblnDataExistFlg = False
    Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " SELECT 企業CD"
    If vTableMode = 0 Then
        xSql = xSql & "   FROM A_日報事前入力F"
    ElseIf vTableMode = 1 Then
        xSql = xSql & "   FROM A_日報事前入力F2"
    End If
	xSql = xSql & "  WHERE 企業CD = ?"
	xSql = xSql & "    AND 店舗CD = ?"
	xSql = xSql & "    AND 売上日 = ?"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngSelTenpo, 4, 0)     '店舗CD, numeric(4, 0)
    Call xParameterList.AddVarchar(apstrSelUriage, 10)      '売上日, varchar(10)
	'ﾃﾞｰﾀ検索処理

    xResult = cfSelectFirstData_CPT(xSql, xParameterList, xData, "afSearchExist(meisai.asp)", SESSION("PROCID"), False)
    Select Case xResult
    Case SQL_SUCCESS
        rblnDataExistFlg = True
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResult) Then
			apintErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintErrCd = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
	afSearchExist = True

End Function

Function afInsertUriage()
'************************************************************************
'*  関数名　　　: Function afInsertUriage()
'*  機能概要　　: A_日報事前入力F 登録処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 18.1.23 No.17_084 売上日報、金種入力対応(s-812) 新規作成 by 吉村み
'*              : Rev 19.8.9  No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'************************************************************************
Dim xSql
Dim xResultCode
Dim xResultCnt
Dim xParameterList
Dim xIdx

    afInsertUriage = False
    Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " INSERT INTO A_日報事前入力F ("
	xSql = xSql & afMakeUriageKoumoku()
	xSql = xSql & " ) VALUES ("
    For xIdx = 0 To 73
        If xIdx > 0 Then
            xSql = xSql & ",?"
        Else
            xSql = xSql & "?"
        End If
    Next
    xSql = xSql & ")"
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_KIGYO_CD            ), 8, 0)   '企業CD            , numeric(8, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_TENPO_CD            ), 4, 0)   '店舗CD            , numeric(4, 0)
    Call xParameterList.AddVarchar(apstrKoushinArray(P_CON_URIAGE_DATE         ), 10)     '売上日            , varchar(10)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_TENKOU              ), 1, 0)   '天候              , numeric(1, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_SOU_URI             ), 9, 0)   '総売上            , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_WARIBIKI_KENSU      ), 6, 0)   '割引件数          , numeric(6, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_WARIBIKI_KINGAKU    ), 9, 0)   '割引金額          , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_NEBIKI_KENSU        ), 6, 0)   '値引件数          , numeric(6, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_NEBIKI_KINGAKU      ), 9, 0)   '値引金額          , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_HANSOKU_KENSU       ), 6, 0)   '販促件数          , numeric(6, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_HANSOKU_KINGAKU     ), 9, 0)   '販促金額          , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_SERVICE             ), 9, 0)   'ｻｰﾋﾞｽ料           , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_JUN_URI             ), 9, 0)   '純売上            , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_SOTO_ZEI_TAISHO     ), 9, 0)   '外税              , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_UCHI_ZEI_TAISHO     ), 9, 0)   '内税              , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_HI_KAZEI_TAISHO     ), 9, 0)   '非課税            , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_SHOHIZEI            ), 9, 0)   '消費税            , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_UCHI_ZEI_SHOHIZEI   ), 9, 0)   '内税消費税        , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_KUMI_SUU            ), 6, 0)   '組数              , numeric(6, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_KYAKU_SUU           ), 6, 0)   '客数              , numeric(6, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_GENKIN_URI_KENSU    ), 6, 0)   '現金組数          , numeric(6, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_GENKIN__URI_KINGAKU ), 9, 0)   '現金金額          , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_CREDIT_URI_KENSU    ), 6, 0)   'クレジット件数    , numeric(6, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_CREDIT_URI_KINGAKU  ), 9, 0)   'クレジット売上    , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_KIN_KEN_URI_KENSU   ), 6, 0)   '金券件数          , numeric(6, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_KIN_KEN_URI_KINGAKU ), 9, 0)   '金券金額          , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_COUPON_ARI_KENSU    ), 6, 0)   'ｸｰﾎﾟﾝ釣銭有り組数 , numeric(6, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_COUPON_ARI_KINGAKU  ), 9, 0)   'ｸｰﾎﾟﾝ釣銭有り金額 , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_COUPON_NASI_KENSU   ), 6, 0)   'ｸｰﾎﾟﾝ釣銭無し組数 , numeric(6, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_COUPON_NASI_KINGAKU ), 9, 0)   'ｸｰﾎﾟﾝ釣銭無し金額 , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_KAKE_URI_KENSU      ), 6, 0)   '掛売組数          , numeric(6, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_KAKE_URI_KINGAKU    ), 9, 0)   '掛売金額          , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_HASUU_NEBIKI_KENSU  ), 6, 0)   '販促組数          , numeric(6, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_HASUU_NEBIKI_KINGAKU), 9, 0)   '販促金額          , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_MODOSI_KENSU        ), 6, 0)   '会計後一括取消組数, numeric(6, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_MODOSI_KINGAKU      ), 9, 0)   '会計後一括取消金額, numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_TEISEI_KENSU        ), 6, 0)   'POSﾒﾆｭｰ組数       , numeric(6, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_TEISEI_KINGAKU      ), 9, 0)   'POSﾒﾆｭｰ金額       , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_JUNBI_KIN           ), 9, 0)   '準備金            , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_NYUKIN_KENSU        ), 6, 0)   '入金件数          , numeric(6, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_NYUKIN_KINGAKU      ), 9, 0)   '入金金額          , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_SHUKKIN_KENSU       ), 6, 0)   '出金組数          , numeric(6, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_SHUKKIN_KINGAKU     ), 9, 0)   '出金金額          , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_HENKIN_KENSU        ), 6, 0)   '返金組数          , numeric(6, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_HENKIN_KINGAKU      ), 9, 0)   '返金金額          , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_REJI_ZANDAKA        ), 9, 0)   'レジ残高          , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_GINKOU_NYUKIN_GAKU  ), 9, 0)   '銀行入金額        , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_TURISEN_GAKU        ), 9, 0)   '釣銭回収額        , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_KABUSOKU            ), 9, 0)   '過不足            , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_SHIIRE_JUNBI_KIN    ), 9, 0)   '仕入準備金        , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_SHIIRE_KIN          ), 9, 0)   '仕入金            , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_KURIKOSI_JUNBI_KIN  ), 9, 0)   '繰越準備金        , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_NYUKIN_GO_KABUSOKU  ), 9, 0)   '入金後過不足      , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_KINSHU_10000        ), 4, 0)   '金種１００００    , numeric(4, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_KINSHU_5000         ), 4, 0)   '金種５０００      , numeric(4, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_KINSHU_2000         ), 4, 0)   '金種２０００      , numeric(4, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_KINSHU_1000         ), 4, 0)   '金種１０００      , numeric(4, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_KINSHU_500          ), 4, 0)   '金種５００        , numeric(4, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_KINSHU_100          ), 4, 0)   '金種１００        , numeric(4, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_KINSHU_50           ), 4, 0)   '金種５０          , numeric(4, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_KINSHU_10           ), 4, 0)   '金種１０          , numeric(4, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_KINSHU_5            ), 4, 0)   '金種５            , numeric(4, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_KINSHU_1            ), 5, 0)   '金種１            , numeric(5, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_NEWARI_ZEI          ), 9, 0)   '値割引税          , numeric(9, 0)
	Call xParameterList.AddVarchar(apstrTourokuSession  , 8)                              '登録用SessionId   , varchar(8)
    Call xParameterList.AddVarchar(apstrTourokuSysDate  , 19)                             '登録用更新日付    , varchar(19)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_SOTO_ZEI_TAISHO_STANDARD ), 9, 0)    '外税対象売上_標準税率分   , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_SOTO_ZEI_TAISHO_REDUCED  ), 9, 0)    '外税対象売上_軽減税率分   , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_UCHI_ZEI_TAISHO_STANDARD ), 9, 0)    '内税対象売上_標準税率分   , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_UCHI_ZEI_TAISHO_REDUCED  ), 9, 0)    '内税対象売上_軽減税率分   , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_SHOHIZEI_STANDARD        ), 9, 0)    '消費税_標準税率分         , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_SHOHIZEI_REDUCED         ), 9, 0)    '消費税_軽減税率分         , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_UCHI_ZEI_SHOHIZEI_STANDARD ), 9, 0)  '内税消費税_標準税率分     , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_UCHI_ZEI_SHOHIZEI_REDUCED  ), 9, 0)  '内税消費税_軽減税率分     , numeric(9, 0)

    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xResultCnt, "afInsertUriage(meisai.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintErrCd = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
		Exit Function
    End Select
	Set xParameterList = Nothing
	afInsertUriage = True

End Function

Function afUpdateUriage()
'************************************************************************
'*  関数名　　　: Function afUpdateUriage()
'*  機能概要　　: A_日報事前入力F 更新処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 18.1.23 No.17_084 売上日報、金種入力対応(s-812) 新規作成 by 吉村み
'*              : Rev 19.8.9  No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'************************************************************************
Dim xSql
Dim xResultCode
Dim xResultCnt
Dim xParameterList

	afUpdateUriage = False
    Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " UPDATE A_日報事前入力F SET "
	xSql = xSql & "  天候 = ?"
	xSql = xSql & " ,総売上 = ?"
	xSql = xSql & " ,割引件数 = ?"
	xSql = xSql & " ,割引金額 = ?"
	xSql = xSql & " ,値引件数 = ?"
	xSql = xSql & " ,値引金額 = ?"
	xSql = xSql & " ,販促券件数 = ?"
	xSql = xSql & " ,販促券金額 = ?"
	xSql = xSql & " ,ｻｰﾋﾞｽ料 = ?"
	xSql = xSql & " ,純売上 = ?"
	xSql = xSql & " ,外税対象売上 = ?"
	xSql = xSql & " ,内税対象売上 = ?"
	xSql = xSql & " ,非課税対象売上 = ?"
	xSql = xSql & " ,消費税 = ?"
	xSql = xSql & " ,内税消費税 = ?"
	xSql = xSql & " ,組数 = ?"
	xSql = xSql & " ,客数 = ?"
	xSql = xSql & " ,現金売上件数 = ?"
	xSql = xSql & " ,現金売上金額 = ?"
	xSql = xSql & " ,ｸﾚｼﾞｯﾄ売上件数 = ?"
	xSql = xSql & " ,ｸﾚｼﾞｯﾄ売上金額 = ?"
	xSql = xSql & " ,金券売上件数 = ?"
	xSql = xSql & " ,金券売上金額 = ?"
	xSql = xSql & " ,ｸｰﾎﾟﾝ売上釣銭あり件数 = ?"
	xSql = xSql & " ,ｸｰﾎﾟﾝ売上釣銭あり金額 = ?"
	xSql = xSql & " ,ｸｰﾎﾟﾝ売上釣銭なし件数 = ?"
	xSql = xSql & " ,ｸｰﾎﾟﾝ売上釣銭なし金額 = ?"
	xSql = xSql & " ,掛売売上件数 = ?"
	xSql = xSql & " ,掛売売上金額 = ?"
	xSql = xSql & " ,端数値引件数 = ?"
	xSql = xSql & " ,端数値引金額 = ?"
	xSql = xSql & " ,戻し件数 = ?" 
	xSql = xSql & " ,戻し金額 = ?" 
	xSql = xSql & " ,訂正件数 = ?" 
	xSql = xSql & " ,訂正金額 = ?" 
	xSql = xSql & " ,準備金 = ?" 
	xSql = xSql & " ,入金件数 = ?" 
	xSql = xSql & " ,入金金額 = ?" 
	xSql = xSql & " ,出金件数 = ?" 
	xSql = xSql & " ,出金金額 = ?" 
	xSql = xSql & " ,返金件数 = ?" 
	xSql = xSql & " ,返金金額 = ?" 
	xSql = xSql & " ,ﾚｼﾞ残高 = ?" 
	xSql = xSql & " ,銀行入金額 = ?"
	xSql = xSql & " ,釣銭回収額 = ?"
	xSql = xSql & " ,過不足 = ?"
	xSql = xSql & " ,仕入準備金 = ?"
	xSql = xSql & " ,仕入金 = ?"
	xSql = xSql & " ,繰越準備金 = ?"
	xSql = xSql & " ,入金後過不足 = ?"
	xSql = xSql & " ,金種10000 = ?"
	xSql = xSql & " ,金種5000 = ?"
	xSql = xSql & " ,金種2000 = ?"
	xSql = xSql & " ,金種1000 = ?"
	xSql = xSql & " ,金種500 = ?"
	xSql = xSql & " ,金種100 = ?"
	xSql = xSql & " ,金種50 = ?"
	xSql = xSql & " ,金種10 = ?"
	xSql = xSql & " ,金種5 = ?"
	xSql = xSql & " ,金種1 = ?"
	xSql = xSql & " ,値割引税 = ?"
	xSql = xSql & " ,ﾕｰｻﾞID = ?"
	xSql = xSql & " ,更新日付 = ?"
	xSql = xSql & " ,外税対象売上_標準税率分 = ?"
	xSql = xSql & " ,外税対象売上_軽減税率分 = ?"
	xSql = xSql & " ,内税対象売上_標準税率分 = ?"
	xSql = xSql & " ,内税対象売上_軽減税率分 = ?"
	xSql = xSql & " ,消費税_標準税率分 = ?"
	xSql = xSql & " ,消費税_軽減税率分 = ?"
	xSql = xSql & " ,内税消費税_標準税率分 = ?"
	xSql = xSql & " ,内税消費税_軽減税率分 = ?"
	xSql = xSql & " WHERE 企業CD = ?"
	xSql = xSql & "   AND 店舗CD = ?"
	xSql = xSql & "   AND 売上日 = ?"
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_TENKOU              ), 1, 0)   '天候              , numeric(1, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_SOU_URI             ), 9, 0)   '総売上            , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_WARIBIKI_KENSU      ), 6, 0)   '割引件数          , numeric(6, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_WARIBIKI_KINGAKU    ), 9, 0)   '割引金額          , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_NEBIKI_KENSU        ), 6, 0)   '値引件数          , numeric(6, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_NEBIKI_KINGAKU      ), 9, 0)   '値引金額          , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_HANSOKU_KENSU       ), 6, 0)   '販促件数          , numeric(6, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_HANSOKU_KINGAKU     ), 9, 0)   '販促金額          , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_SERVICE             ), 9, 0)   'ｻｰﾋﾞｽ料           , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_JUN_URI             ), 9, 0)   '純売上            , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_SOTO_ZEI_TAISHO     ), 9, 0)   '外税              , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_UCHI_ZEI_TAISHO     ), 9, 0)   '内税              , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_HI_KAZEI_TAISHO     ), 9, 0)   '非課税            , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_SHOHIZEI            ), 9, 0)   '消費税            , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_UCHI_ZEI_SHOHIZEI   ), 9, 0)   '内税消費税        , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_KUMI_SUU            ), 6, 0)   '組数              , numeric(6, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_KYAKU_SUU           ), 6, 0)   '客数              , numeric(6, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_GENKIN_URI_KENSU    ), 6, 0)   '現金組数          , numeric(6, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_GENKIN__URI_KINGAKU ), 9, 0)   '現金金額          , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_CREDIT_URI_KENSU    ), 6, 0)   'クレジット件数    , numeric(6, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_CREDIT_URI_KINGAKU  ), 9, 0)   'クレジット売上    , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_KIN_KEN_URI_KENSU   ), 6, 0)   '金券件数          , numeric(6, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_KIN_KEN_URI_KINGAKU ), 9, 0)   '金券金額          , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_COUPON_ARI_KENSU    ), 6, 0)   'ｸｰﾎﾟﾝ釣銭有り組数 , numeric(6, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_COUPON_ARI_KINGAKU  ), 9, 0)   'ｸｰﾎﾟﾝ釣銭有り金額 , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_COUPON_NASI_KENSU   ), 6, 0)   'ｸｰﾎﾟﾝ釣銭無し組数 , numeric(6, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_COUPON_NASI_KINGAKU ), 9, 0)   'ｸｰﾎﾟﾝ釣銭無し金額 , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_KAKE_URI_KENSU      ), 6, 0)   '掛売組数          , numeric(6, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_KAKE_URI_KINGAKU    ), 9, 0)   '掛売金額          , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_HASUU_NEBIKI_KENSU  ), 6, 0)   '販促組数          , numeric(6, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_HASUU_NEBIKI_KINGAKU), 9, 0)   '販促金額          , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_MODOSI_KENSU        ), 6, 0)   '会計後一括取消組数, numeric(6, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_MODOSI_KINGAKU      ), 9, 0)   '会計後一括取消金額, numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_TEISEI_KENSU        ), 6, 0)   'POSﾒﾆｭｰ組数       , numeric(6, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_TEISEI_KINGAKU      ), 9, 0)   'POSﾒﾆｭｰ金額       , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_JUNBI_KIN           ), 9, 0)   '準備金            , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_NYUKIN_KENSU        ), 6, 0)   '入金件数          , numeric(6, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_NYUKIN_KINGAKU      ), 9, 0)   '入金金額          , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_SHUKKIN_KENSU       ), 6, 0)   '出金組数          , numeric(6, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_SHUKKIN_KINGAKU     ), 9, 0)   '出金金額          , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_HENKIN_KENSU        ), 6, 0)   '返金組数          , numeric(6, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_HENKIN_KINGAKU      ), 9, 0)   '返金金額          , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_REJI_ZANDAKA        ), 9, 0)   'レジ残高          , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_GINKOU_NYUKIN_GAKU  ), 9, 0)   '銀行入金額        , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_TURISEN_GAKU        ), 9, 0)   '釣銭回収額        , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_KABUSOKU            ), 9, 0)   '過不足            , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_SHIIRE_JUNBI_KIN    ), 9, 0)   '仕入準備金        , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_SHIIRE_KIN          ), 9, 0)   '仕入金            , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_KURIKOSI_JUNBI_KIN  ), 9, 0)   '繰越準備金        , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_NYUKIN_GO_KABUSOKU  ), 9, 0)   '入金後過不足      , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_KINSHU_10000        ), 4, 0)   '金種１００００    , numeric(4, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_KINSHU_5000         ), 4, 0)   '金種５０００      , numeric(4, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_KINSHU_2000         ), 4, 0)   '金種２０００      , numeric(4, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_KINSHU_1000         ), 4, 0)   '金種１０００      , numeric(4, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_KINSHU_500          ), 4, 0)   '金種５００        , numeric(4, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_KINSHU_100          ), 4, 0)   '金種１００        , numeric(4, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_KINSHU_50           ), 4, 0)   '金種５０          , numeric(4, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_KINSHU_10           ), 4, 0)   '金種１０          , numeric(4, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_KINSHU_5            ), 4, 0)   '金種５            , numeric(4, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_KINSHU_1            ), 5, 0)   '金種１            , numeric(5, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_NEWARI_ZEI          ), 9, 0)   '値割引税          , numeric(9, 0)
	Call xParameterList.AddVarchar(apstrTourokuSession, 8)                                '登録用SessionId   , varchar(8)
    Call xParameterList.AddVarchar(apstrTourokuSysDate, 19)                               '登録用更新日付    , varchar(19)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_SOTO_ZEI_TAISHO_STANDARD   ), 9, 0)  '外税対象売上_標準税率分   , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_SOTO_ZEI_TAISHO_REDUCED    ), 9, 0)  '外税対象売上_軽減税率分   , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_UCHI_ZEI_TAISHO_STANDARD   ), 9, 0)  '内税対象売上_標準税率分   , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_UCHI_ZEI_TAISHO_REDUCED    ), 9, 0)  '内税対象売上_軽減税率分   , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_SHOHIZEI_STANDARD          ), 9, 0)  '消費税_標準税率分         , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_SHOHIZEI_REDUCED           ), 9, 0)  '消費税_軽減税率分         , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_UCHI_ZEI_SHOHIZEI_STANDARD ), 9, 0)  '内税消費税_標準税率分     , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_UCHI_ZEI_SHOHIZEI_REDUCED  ), 9, 0)  '内税消費税_軽減税率分     , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_KIGYO_CD            ), 8, 0)   '企業CD            , numeric(8, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray(P_CON_TENPO_CD            ), 4, 0)   '店舗CD            , numeric(4, 0)
    Call xParameterList.AddVarchar(apstrKoushinArray(P_CON_URIAGE_DATE         ), 10)     '売上日            , varchar(10)

    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xResultCnt, "afUpdateUriage(meisai.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintErrCd = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
		Exit Function
    End Select
	Set xParameterList = Nothing
	afUpdateUriage = True

End Function

Function afInsert2Uriage()
'************************************************************************
'*  関数名　　　: Function afInsert2Uriage()
'*  機能概要　　: A_日報事前入力F2 登録処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 18.1.23 No.17_084 売上日報、金種入力対応(s-812) 新規作成 by 吉村み
'************************************************************************
Dim xSql
Dim xResultCode
Dim xResultCnt
Dim xParameterList
Dim xIdx

    afInsert2Uriage = False
    Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " INSERT INTO A_日報事前入力F2 ("
	xSql = xSql & afMakeUriage2Koumoku()
	xSql = xSql & " ) VALUES ("
    For xIdx = 0 To 11
        If xIdx > 0 Then
            xSql = xSql & ",?"
        Else
            xSql = xSql & "?"
        End If
    Next
    xSql = xSql & ")"
    Call xParameterList.AddNumeric(apstrKoushinArray2(P_CON_KIGYO_CD_2          ), 8, 0)    '企業CD            , numeric(8, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray2(P_CON_TENPO_CD_2          ), 4, 0)    '店舗CD            , numeric(4, 0)
    Call xParameterList.AddVarchar(apstrKoushinArray2(P_CON_URIAGE_DATE_2       ), 10)      '売上日            , varchar(10)
    Call xParameterList.AddNumeric(apstrKoushinArray2(P_CON_HANSOKU_TAISHO_URI_2), 9, 0)    '販促対象売上      , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray2(P_CON_TATEKAE_KIN_2       ), 9, 0)    '立替金            , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray2(P_CON_RYOSHUSHO_KINGAKU_2 ), 9, 0)    '領収証発行金額    , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray2(P_CON_HANDY_KENSU_2       ), 6, 0)    'ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数 , numeric(6, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray2(P_CON_HANDY_KINGAKU_2     ), 9, 0)    'ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額 , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray2(P_CON_TORIKESI_KENSU_2    ), 6, 0)    '会計前一括取消件数, numeric(6, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray2(P_CON_TORIKESI_KINGAKU_2  ), 9, 0)    '会計前一括取消金額, numeric(9, 0)
	Call xParameterList.AddVarchar(apstrTourokuSession, 8)                                  '登録用SessionId   , varchar(8)
    Call xParameterList.AddVarchar(apstrTourokuSysDate, 19)                                 '登録用更新日付    , varchar(19)

    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xResultCnt, "afInsert2Uriage(meisai.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintErrCd = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
		Exit Function
    End Select
	Set xParameterList = Nothing
	afInsert2Uriage = True

End Function

Function afUpdate2Uriage()
'************************************************************************
'*  関数名　　　: Function afUpdate2Uriage()
'*  機能概要　　: A_日報事前入力F2 更新処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 18.1.23 No.17_084 売上日報、金種入力対応(s-812) 新規作成 by 吉村み
'************************************************************************
Dim xSql
Dim xResultCode
Dim xResultCnt
Dim xParameterList

	afUpdate2Uriage = False
    Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " UPDATE A_日報事前入力F2 SET "
	xSql = xSql & "  販促対象売上 = ?"
	xSql = xSql & " ,立替金 = ?"
	xSql = xSql & " ,領収証発行金額 = ?"
	xSql = xSql & " ,ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数 = ?"
	xSql = xSql & " ,ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額 = ?"
	xSql = xSql & " ,会計前一括取消件数 = ?"
	xSql = xSql & " ,会計前一括取消金額 = ?"
	xSql = xSql & " ,ﾕｰｻﾞID = ?"
	xSql = xSql & " ,更新日付 = ?"
	xSql = xSql & " WHERE 企業CD = ?"
	xSql = xSql & "   AND 店舗CD = ?"
	xSql = xSql & "   AND 売上日 = ?"
    Call xParameterList.AddNumeric(apstrKoushinArray2(P_CON_HANSOKU_TAISHO_URI_2), 9, 0)    '販促対象売上      , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray2(P_CON_TATEKAE_KIN_2       ), 9, 0)    '立替金            , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray2(P_CON_RYOSHUSHO_KINGAKU_2 ), 9, 0)    '領収証発行金額    , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray2(P_CON_HANDY_KENSU_2       ), 6, 0)    'ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数 , numeric(6, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray2(P_CON_HANDY_KINGAKU_2     ), 9, 0)    'ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額 , numeric(9, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray2(P_CON_TORIKESI_KENSU_2    ), 6, 0)    '会計前一括取消件数, numeric(6, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray2(P_CON_TORIKESI_KINGAKU_2  ), 9, 0)    '会計前一括取消金額, numeric(9, 0)
	Call xParameterList.AddVarchar(apstrTourokuSession, 8)                                  '登録用SessionId   , varchar(8)
    Call xParameterList.AddVarchar(apstrTourokuSysDate, 19)                                 '登録用更新日付    , varchar(19)
    Call xParameterList.AddNumeric(apstrKoushinArray2(P_CON_KIGYO_CD_2          ), 8, 0)    '企業CD            , numeric(8, 0)
    Call xParameterList.AddNumeric(apstrKoushinArray2(P_CON_TENPO_CD_2          ), 4, 0)    '店舗CD            , numeric(4, 0)
    Call xParameterList.AddVarchar(apstrKoushinArray2(P_CON_URIAGE_DATE_2       ), 10)      '売上日            , varchar(10)

    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xResultCnt, "afUpdate2Uriage(meisai.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintErrCd = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
		Exit Function
    End Select
	Set xParameterList = Nothing
	afUpdate2Uriage = True

End Function

Function afIncrement(ByRef rIndex)
'************************************************************************
'*  関数名      : Function afIncrement
'*  機能概要    : インクリメント（TabIndex付番用）
'*  引数        : rIndex ※参照渡し
'*  戻り値　　　: rIndexに 1 加算した値
'************************************************************************
	rIndex = rIndex + 1
	afIncrement = rIndex
End Function

Sub asMakeMeisaiHtml()
'************************************************************************
'*  関数名      : Sub asMakeMeisaiHtml()
'*  機能概要    : 明細を表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 18.1.23 No.17_084 売上日報、金種入力対応(s-812) 新規作成 by 吉村み
'*              : Rev 19.8.9  No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'*              : Rev 19.10.30 No.19_035  ios12,android9対応(s-978)  by 川浪
'************************************************************************
Dim xWeatherArray
Dim xIdx
Dim xstrMessage
Dim xstrSeniGamenURL
Dim xstrSeniGamenLinkName
Dim xTabIndex
xTabIndex = 0

	'天候のｾﾚｸﾄﾎﾞｯｸｽ用配列
	Redim xWeatherArray(2,5)
	xWeatherArray(0,0) = 0
	xWeatherArray(1,0) = "未入力"
	xWeatherArray(0,1) = 1
	xWeatherArray(1,1) = "晴"
	xWeatherArray(0,2) = 2
	xWeatherArray(1,2) = "曇"
	xWeatherArray(0,3) = 3
	xWeatherArray(1,3) = "雨"
	xWeatherArray(0,4) = 4
	xWeatherArray(1,4) = "雪"
	xWeatherArray(0,5) = 5
	xWeatherArray(1,5) = "その他"

    '明細部のメッセージ用の文字列をセット
    xstrMessage = "※該当の売上日には既に売上日報データが登録されています。" & vbCrLf & "　登録済みの日報データを修正する場合は"

    'スマートフォンの場合、画面に収まるよう改行する
    If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
        xstrMessage = xstrMessage & vbCrLf & "　"
    End If
    xstrMessage = xstrMessage & "売上日報入力から修正を行ってください。"

    '店舗ログインの場合、メッセージを追加
    If Cstr(Session("wk_ComType")) = Cstr(CON_TENPO) Then
        xstrMessage = xstrMessage & vbCrLf & "　登録済みのデータを確認の上、データが誤りであった場合は"

        'スマートフォンの場合、画面に収まるよう改行する
        If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
            xstrMessage = xstrMessage & vbCrLf & "　"
        End If
        xstrMessage = xstrMessage & "本部にご連絡頂きデータを削除してください。"
    End If

    '売上日報入力(taf110）へのリンク
	xstrSeniGamenURL = "../taf110/default.asp"
	xstrSeniGamenLinkName = "→売上日報入力画面から登録済みの日報データを修正する"		
 	If Not cfCheckUseFunction_t("TAF110",false) Then
		xstrSeniGamenURL = ""
		xstrSeniGamenLinkName = ""		
	End if
%>
<%If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
  'PC・ﾀﾌﾞﾚｯﾄ%>
<!-- ﾀｲﾄﾙ部 -->
<div class="divKensakuJyoken">
	<table>
		<tr>
			<td nowrap class="cell_left">売上日&nbsp;&nbsp;&nbsp;：</td>
			<td nowrap class="cell_left" style="padding-left:5px;">
				<%cwStr(Left(apstrSelUriage,4))%>年&nbsp;
				<%cwStr(Mid(apstrSelUriage,6,2))%>月&nbsp;
				<%cwStr(Right(apstrSelUriage,2))%>日&nbsp;
				(<%cwStr(WeekDayName(Weekday(apstrSelUriage),True))%>)</td>
<%	If Cstr(Session("wk_ComType")) = Cstr(CON_HONBU) Then%>
			<td nowrap class="cell_left" style="padding-left:35px;">店舗名&nbsp;&nbsp;&nbsp;：</td>
			<td nowrap class="cell_left" style="padding-left:5px;">&nbsp;<%cwStr(apstrSelTenpoName)%></td>
<%	End If%>
		</tr>
	</table>
</div>
<br>
<%End If%>

<!-- メッセージ部 -->
    <%'A_日別売上Fにデータが存在する場合、メッセージと売上日報入力(taf110）へのリンクを表示%>
    <%If apintInputControl = 1 Then%>
        <div class="forMessage">
            <pre><%cwStr(xstrMessage)%></pre>
        </div>
        <div style="margin-bottom:20px;">
            <span class="forLinkText" onClick="asOnClickLink('<%cwStr(xstrSeniGamenURL)%>');">
                <%cwStr(xstrSeniGamenLinkName)%>
            </span>
        </div>
    <%End If%>

<!-- 入力部 -->
<form name="frmMeisai" method="post" action="default.asp" target="_self" onsubmit="return false">
<table align="center" border="0" cellspacing="0" cellpadding="0" width="100%">
<tr valign="top"><td>

	<table width="100%" class="tbl_radius tbl_border">

	<%'* 天候 *%>
	<tr height="24px">
        <%
        If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
            'PC・ﾀﾌﾞﾚｯﾄ%>
		    <td nowrap class="cell_header cell_left" width="110px">  ★ 天候 ★</td>
		    <td nowrap class="cell_field cell_right" width="130px">&nbsp;</td>
		    <td nowrap class="cell_field cell_left" width="130px">&nbsp;&nbsp;
        
        <% Else 'SmartPhone%>
		    <td nowrap class="cell_header cell_left" width="20%">  ★ 天候 ★</td>
		    <td nowrap class="cell_field cell_right" width="40%">&nbsp;</td>
		    <td nowrap class="cell_field cell_left" width="40%">&nbsp;&nbsp;
        <%
        End If%>

		<%If Cstr(apintInputControl) = "0" Then%>	
				<select width="80px" size='1' name="selWether" style="HEIGHT: 20px; WIDTH: 80px">
			<%For xIdx = 0 To Ubound(xWeatherArray,2)%>
				<%If Cstr(xWeatherArray(0,xIdx)) = Cstr(apstrTblData(P_CON_TENKOU,0)) Then%>
					<option value="<%cwStr(xWeatherArray(0,xIdx))%>" selected><%cwStr(xWeatherArray(1,xIdx))%></option>
				<%Else%>
					<option value="<%cwStr(xWeatherArray(0,xIdx))%>"><%cwStr(xWeatherArray(1,xIdx))%></option>
				<%End If%>
			<%Next%>
				</select>
		<%Else%>
			<%For xIdx = 0 To Ubound(xWeatherArray,2)
				If Cstr(xWeatherArray(0,xIdx)) = Cstr(apstrTblData(P_CON_TENKOU,0)) Then%>
					<label><%cwStr(xWeatherArray(1,xIdx))%></label>
			<%	End If
			Next%>
		<%End If%>
		</td>
	</tr>
	<%'* 総売上 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">総売上</td>
		<td nowrap class="cell_field cell_right">&nbsp;</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtSouuri" maxlength=11 class="txtNum11" value="<%cwStr(apstrTblData(P_CON_SOU_URI,0))%>"
			 onchange="afSetUriage(<%cwStr(apintHasuu)%>);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円<% = cfIIf(cfEqDeviceType(G_CON_DEVICE_PC),"<br>","") %></div>
				<div id="lblSouuri" class="numberArea number11"><% cwStr(apstrTblData(P_CON_SOU_URI,0))%></div>
				<input type="hidden" id="txtSouuri" name="txtSouuri"  value="<% cwStr(apstrTblData(P_CON_SOU_URI,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 割引 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">&nbsp;&nbsp;&nbsp;&nbsp;割引</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtWaribikiKumi" maxlength=7 class="txtNum7" value="<%cwStr(apstrTblData(P_CON_WARIBIKI_KENSU,0))%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;組&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">組</div>
				<div id="lblWaribikiKumi" class="numberArea number7"><% cwStr(apstrTblData(P_CON_WARIBIKI_KENSU,0))%></div>
				<input type="hidden" id="txtWaribikiKumi" name="txtWaribikiKumi"  value="<% cwStr(apstrTblData(P_CON_WARIBIKI_KENSU,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtWaribiki" maxlength=11 class="txtNum11" value="<%cwStr(apstrTblData(P_CON_WARIBIKI_KINGAKU,0))%>"
			 onchange="afSetUriage(<%cwStr(apintHasuu)%>);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblWaribiki" class="numberArea number11"><% cwStr(apstrTblData(P_CON_WARIBIKI_KINGAKU,0))%></div>
				<input type="hidden" id="txtWaribiki" name="txtWaribiki"  value="<% cwStr(apstrTblData(P_CON_WARIBIKI_KINGAKU,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 値引 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">&nbsp;&nbsp;&nbsp;&nbsp;値引</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtNebikiKumi" maxlength=7 class="txtNum7" value="<%cwStr(apstrTblData(P_CON_NEBIKI_KENSU,0))%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;組&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">組</div>
				<div id="lblNebikiKumi" class="numberArea number7"><% cwStr(apstrTblData(P_CON_NEBIKI_KENSU,0))%></div>
				<input type="hidden" id="txtNebikiKumi" name="txtNebikiKumi"  value="<% cwStr(apstrTblData(P_CON_NEBIKI_KENSU,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtNebiki" maxlength=11 class="txtNum11" value="<%cwStr(apstrTblData(P_CON_NEBIKI_KINGAKU,0))%>"
			 onchange="afSetUriage(<%cwStr(apintHasuu)%>);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblNebiki" class="numberArea number11"><% cwStr(apstrTblData(P_CON_NEBIKI_KINGAKU,0))%></div>
				<input type="hidden" id="txtNebiki" name="txtNebiki"  value="<% cwStr(apstrTblData(P_CON_NEBIKI_KINGAKU,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 販促券 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">&nbsp;&nbsp;&nbsp;&nbsp;販促券</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtHansokuKumi" maxlength=7 class="txtNum7" value="<%cwStr(apstrTblData(P_CON_HANSOKU_KENSU,0))%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;枚&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">枚</div>
				<div id="lblHansokuKumi" class="numberArea number7"><% cwStr(apstrTblData(P_CON_HANSOKU_KENSU,0))%></div>
				<input type="hidden" id="txtHansokuKumi" name="txtHansokuKumi"  value="<% cwStr(apstrTblData(P_CON_HANSOKU_KENSU,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtHansoku" maxlength=11 class="txtNum11" value="<%cwStr(apstrTblData(P_CON_HANSOKU_KINGAKU,0))%>"
			 onchange="afSetUriage(<%cwStr(apintHasuu)%>);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblHansoku" class="numberArea number11"><% cwStr(apstrTblData(P_CON_HANSOKU_KINGAKU,0))%></div>
				<input type="hidden" id="txtHansoku" name="txtHansoku"  value="<% cwStr(apstrTblData(P_CON_HANSOKU_KINGAKU,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 値引後売上 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">値引後売上</td>
		<td nowrap class="cell_field cell_right">
		<%if CLng(apintHasuu) = 1 then%>
			<span class = "color-red">端数値引後</span>
		<%end if%>
		&nbsp;</td>
		<td nowrap class="cell_field cell_right">
			<label style="margin-right:1px" id="txtNebikigo"><%cwStr(cfFormatCommaNumber(cfTryCLng(apstrGoukeiData(0,0),0),0))%></label>&nbsp;円&nbsp;
		</td>
	</tr>
	<%'* ｻｰﾋﾞｽ料 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">ｻｰﾋﾞｽ料</td>
		<td nowrap class="cell_field cell_right">&nbsp;</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtService" maxlength=11 class="txtNum11" value="<%cwStr(apstrTblData(P_CON_SERVICE,0))%>"
             onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblService" class="numberArea number11"><% cwStr(apstrTblData(P_CON_SERVICE,0))%></div>
				<input type="hidden" id="txtService" name="txtService"  value="<% cwStr(apstrTblData(P_CON_SERVICE,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 純売上 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">純売上</td>
		<td nowrap class="cell_field cell_right">&nbsp;</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtJyunuri" maxlength=11 class="txtNum11" value="<%cwStr(apstrTblData(P_CON_JUN_URI,0))%>"
                <% If apintReducedTaxRateFlg Then %>
			        onchange="afSetGoukeiReduced();"
			        onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
                <% Else %>
			        onchange="afSetGoukei();"
			        onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
                <% End If %>
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblJyunuri" class="numberArea number11"><% cwStr(apstrTblData(P_CON_JUN_URI,0))%></div>
				<input type="hidden" id="txtJyunuri" name="txtJyunuri"  value="<% cwStr(apstrTblData(P_CON_JUN_URI,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
    <%'* 外税対象売上 *%>
    <tr height="24px">
        <td nowrap class="cell_header cell_left">外税対象売上</td>
        <td nowrap class="cell_field">&nbsp;</td>
        <td nowrap class="cell_field cell_right">
            <% If apintReducedTaxRateFlg Then %>
                <label style="margin-right: 1px" id="lblSumSoto"><%cwStr(cfFormatCommaNumber(cfTryCLng(apstrGoukeiData(4,0),0),0))%></label>&nbsp;円&nbsp;
            <% Else %>
                <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
                    <input type="text" name="txtSoto" maxlength="11" class="txtNum11" value="<%cwStr(apstrTblData(P_CON_SOTO_ZEI_TAISHO,0))%>"
                        onchange="afCanmaFormat(this);"
                        onkeydown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
                <% Else %>
                    <div class="clearfix">
                        <div class="textTani">円</div>
                        <div id="lblSoto" class="numberArea number11"><% cwStr(apstrTblData(P_CON_SOTO_ZEI_TAISHO,0))%></div>
                        <input type="hidden" id="txtSoto" name="txtSoto" value="<% cwStr(apstrTblData(P_CON_SOTO_ZEI_TAISHO,0))%>" />
                    </div>
                <% End If %>
            <% End If %>
        </td>
    </tr>
    <%'* 標準税率分(外税対象売上) *%>
    <tr height="24px" <% If apintReducedTaxRateFlg = 0 Then %>style="display:none" <% End If %>>
        <td nowrap class="cell_header cell_left">&nbsp;&nbsp;&nbsp;&nbsp;標準税率分</td>
        <td nowrap class="cell_field">&nbsp;</td>
        <td nowrap class="cell_field cell_right">
            <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
            <input type="text" name="txtSotoStandard" maxlength="11" class="txtNum11" value="<%cwStr(apstrTblData(P_CON_SOTO_ZEI_TAISHO_STANDARD,0))%>"
                onchange="afSetSumSoto();"
                onkeydown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
            <div class="clearfix">
                <div class="textTani">円</div>
                <div id="lblSotoStandard" class="numberArea number11"><% cwStr(apstrTblData(P_CON_SOTO_ZEI_TAISHO_STANDARD,0))%></div>
                <input type="hidden" id="txtSotoStandard" name="txtSotoStandard" value="<% cwStr(apstrTblData(P_CON_SOTO_ZEI_TAISHO_STANDARD,0))%>" />
            </div>
            <% End If %>
        </td>
    </tr>
    <%'* 軽減税率分(外税対象売上) *%>
    <tr height="24px" <% If apintReducedTaxRateFlg = 0 Then %>style="display:none" <% End If %>>
        <td nowrap class="cell_header cell_left">&nbsp;&nbsp;&nbsp;&nbsp;軽減税率分</td>
        <td nowrap class="cell_field">&nbsp;</td>
        <td nowrap class="cell_field cell_right">
            <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
            <input type="text" name="txtSotoReduced" maxlength="11" class="txtNum11" value="<%cwStr(apstrTblData(P_CON_SOTO_ZEI_TAISHO_REDUCED,0))%>"
                onchange="afSetSumSoto();"
                onkeydown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
            <div class="clearfix">
                <div class="textTani">円</div>
                <div id="lblSotoReduced" class="numberArea number11"><% cwStr(apstrTblData(P_CON_SOTO_ZEI_TAISHO_REDUCED,0))%></div>
                <input type="hidden" id="txtSotoReduced" name="txtSotoReduced" value="<% cwStr(apstrTblData(P_CON_SOTO_ZEI_TAISHO_REDUCED,0))%>" />
            </div>
            <% End If %>
        </td>
    </tr>
    <%'* 内税対象売上 *%>
    <tr height="24px">
        <td nowrap class="cell_header cell_left">内税対象売上</td>
        <td nowrap class="cell_field">&nbsp;</td>
        <td nowrap class="cell_field cell_right">
            <% If apintReducedTaxRateFlg Then %>
                <label style="margin-right: 1px" id="lblSumUchi"><%cwStr(cfFormatCommaNumber(cfTryCLng(apstrGoukeiData(5,0),0),0))%></label>&nbsp;円&nbsp;
            <% Else %>
                <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
                    <input type="text" name="txtUchi" maxlength="11" class="txtNum11" value="<%cwStr(apstrTblData(P_CON_UCHI_ZEI_TAISHO,0))%>"
                        onchange="afCanmaFormat(this);"
                        onkeydown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
                <% Else %>
                    <div class="clearfix">
                        <div class="textTani">円</div>
                        <div id="lblUchi" class="numberArea number11"><% cwStr(apstrTblData(P_CON_UCHI_ZEI_TAISHO,0))%></div>
                        <input type="hidden" id="txtUchi" name="txtUchi" value="<% cwStr(apstrTblData(P_CON_UCHI_ZEI_TAISHO,0))%>" />
                    </div>
                <% End If %>
            <% End If %>
        </td>
    </tr>
    <%'* 標準税率分(内税対象売上) *%>
    <tr height="24px" <% If apintReducedTaxRateFlg = 0 Then %>style="display:none" <% End If %>>
        <td nowrap class="cell_header cell_left">&nbsp;&nbsp;&nbsp;&nbsp;標準税率分</td>
        <td nowrap class="cell_field">&nbsp;</td>
        <td nowrap class="cell_field cell_right">
            <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
            <input type="text" name="txtUchiStandard" maxlength="11" class="txtNum11" value="<%cwStr(apstrTblData(P_CON_UCHI_ZEI_TAISHO_STANDARD,0))%>"
                onchange="afSetSumUchi();"
                onkeydown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
            <div class="clearfix">
                <div class="textTani">円</div>
                <div id="lblUchiStandard" class="numberArea number11"><% cwStr(apstrTblData(P_CON_UCHI_ZEI_TAISHO_STANDARD,0))%></div>
                <input type="hidden" id="txtUchiStandard" name="txtUchiStandard" value="<% cwStr(apstrTblData(P_CON_UCHI_ZEI_TAISHO_STANDARD,0))%>" />
            </div>
            <% End If %>
        </td>
    </tr>
    <%'* 軽減税率分(内税対象売上) *%>
    <tr height="24px" <% If apintReducedTaxRateFlg = 0 Then %>style="display:none" <% End If %>>
        <td nowrap class="cell_header cell_left">&nbsp;&nbsp;&nbsp;&nbsp;軽減税率分</td>
        <td nowrap class="cell_field">&nbsp;</td>
        <td nowrap class="cell_field cell_right">
            <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
            <input type="text" name="txtUchiReduced" maxlength="11" class="txtNum11" value="<%cwStr(apstrTblData(P_CON_UCHI_ZEI_TAISHO_REDUCED,0))%>"
                onchange="afSetSumUchi();"
                onkeydown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
            <div class="clearfix">
                <div class="textTani">円</div>
                <div id="lblUchiReduced" class="numberArea number11"><% cwStr(apstrTblData(P_CON_UCHI_ZEI_TAISHO_REDUCED,0))%></div>
                <input type="hidden" id="txtUchiReduced" name="txtUchiReduced" value="<% cwStr(apstrTblData(P_CON_UCHI_ZEI_TAISHO_REDUCED,0))%>" />
            </div>
            <% End If %>
        </td>
    </tr>
    <%'* 非課税対象売上 *%>
    <tr height="24px">
        <td nowrap class="cell_header cell_left">非課税対象売上</td>
        <td nowrap class="cell_field">&nbsp;</td>
        <td nowrap class="cell_field cell_right">
            <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
            <input type="text" name="txtHika" maxlength="11" class="txtNum11" value="<%cwStr(apstrTblData(P_CON_HI_KAZEI_TAISHO,0))%>"
                onchange="afCanmaFormat(this);"
                onkeydown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
		<% Else %>
            <div class="clearfix">
                <div class="textTani">円</div>
                <div id="lblHika" class="numberArea number11"><% cwStr(apstrTblData(P_CON_HI_KAZEI_TAISHO,0))%></div>
                <input type="hidden" id="txtHika" name="txtHika" value="<% cwStr(apstrTblData(P_CON_HI_KAZEI_TAISHO,0))%>" />
            </div>
            <% End If %>
        </td>
    </tr>
    <%'* 消費税 *%>
    <tr height="24px">
        <td nowrap class="cell_header cell_left">消費税</td>
        <td nowrap class="cell_field">&nbsp;</td>
        <td nowrap class="cell_field cell_right">
            <% If apintReducedTaxRateFlg Then %>
                <label style="margin-right: 1px" id="lblSumSyouhi"><%cwStr(cfFormatCommaNumber(cfTryCLng(apstrGoukeiData(6,0),0),0))%></label>&nbsp;円&nbsp;
                <input type="hidden" id="txtSyouhi" name="txtSyouhi" value="<% cwStr(apstrTblData(P_CON_SHOHIZEI,0))%>" />
            <% Else %>
                <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
                    <input type="text" name="txtSyouhi" maxlength="11" class="txtNum11" value="<%cwStr(apstrTblData(P_CON_SHOHIZEI,0))%>"
                        onchange="afSetGoukei();"
                        onkeydown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
                <% Else %>
                    <div class="clearfix">
                        <div class="textTani">円</div>
                        <div id="lblSyouhi" class="numberArea number11"><% cwStr(apstrTblData(P_CON_SHOHIZEI,0))%></div>
                        <input type="hidden" id="txtSyouhi" name="txtSyouhi" value="<% cwStr(apstrTblData(P_CON_SHOHIZEI,0))%>" />
                    </div>
                <% End If %>
            <% End If %>
        </td>
    </tr>
    <%'* 標準税率分(消費税) *%>
    <tr height="24px" <% If apintReducedTaxRateFlg = 0 Then %>style="display:none" <% End If %>>
        <td nowrap class="cell_header cell_left">&nbsp;&nbsp;&nbsp;&nbsp;標準税率分</td>
        <td nowrap class="cell_field">&nbsp;</td>
        <td nowrap class="cell_field cell_right">
            <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
            <input type="text" name="txtSyouhiStandard" maxlength="11" class="txtNum11" value="<%cwStr(apstrTblData(P_CON_SHOHIZEI_STANDARD,0))%>"
                onchange="afSetSumSyouhi();"
                onkeydown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
            <div class="clearfix">
                <div class="textTani">円</div>
                <div id="lblSyouhiStandard" class="numberArea number11"><% cwStr(apstrTblData(P_CON_SHOHIZEI_STANDARD,0))%></div>
                <input type="hidden" id="txtSyouhiStandard" name="txtSyouhiStandard" value="<% cwStr(apstrTblData(P_CON_SHOHIZEI_STANDARD,0))%>" />
            </div>
            <% End If %>
        </td>
    </tr>
    <%'* 軽減税率分(消費税) *%>
    <tr height="24px" <% If apintReducedTaxRateFlg = 0 Then %>style="display:none" <% End If %>>
        <td nowrap class="cell_header cell_left">&nbsp;&nbsp;&nbsp;&nbsp;軽減税率分</td>
        <td nowrap class="cell_field">&nbsp;</td>
        <td nowrap class="cell_field cell_right">
            <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
            <input type="text" name="txtSyouhiReduced" maxlength="11" class="txtNum11" value="<%cwStr(apstrTblData(P_CON_SHOHIZEI_REDUCED,0))%>"
                onchange="afSetSumSyouhi();"
                onkeydown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
            <div class="clearfix">
                <div class="textTani">円</div>
                <div id="lblSyouhiReduced" class="numberArea number11"><% cwStr(apstrTblData(P_CON_SHOHIZEI_REDUCED,0))%></div>
                <input type="hidden" id="txtSyouhiReduced" name="txtSyouhiReduced" value="<% cwStr(apstrTblData(P_CON_SHOHIZEI_REDUCED,0))%>" />
            </div>
            <% End If %>
        </td>
    </tr>
    <%'* 内税消費税 *%>
    <tr height="24px">
        <td nowrap class="cell_header cell_left">(内税消費税)</td>
        <td nowrap class="cell_field">&nbsp;</td>
        <td nowrap class="cell_field cell_right">
            <% If apintReducedTaxRateFlg Then %>
                <label style="margin-right: 1px" id="lblSumUchiSyouhi"><%cwStr(cfFormatCommaNumber(cfTryCLng(apstrGoukeiData(7,0),0),0))%></label>&nbsp;円&nbsp;
            <% Else %>
                <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
                        <input type="text" name="txtUchiSyouhi" maxlength="11" class="txtNum11" value="<%cwStr(apstrTblData(P_CON_UCHI_ZEI_SHOHIZEI,0))%>"
                            onchange="afCanmaFormat(this);"
                            onkeydown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
                <% Else %>
                    <div class="clearfix">
                        <div class="textTani">円</div>
                        <div id="lblUchiSyouhi" class="numberArea number11"><% cwStr(apstrTblData(P_CON_UCHI_ZEI_SHOHIZEI,0))%></div>
                        <input type="hidden" id="txtUchiSyouhi" name="txtUchiSyouhi" value="<% cwStr(apstrTblData(P_CON_UCHI_ZEI_SHOHIZEI,0))%>" />
                    </div>
                <% End If %>
            <% End If %>
        </td>
    </tr>
    <%'* 標準税率分(内税消費税) *%>
    <tr height="24px" <% If apintReducedTaxRateFlg = 0 Then %>style="display:none" <% End If %>>
        <td nowrap class="cell_header cell_left">&nbsp;&nbsp;&nbsp;&nbsp;標準税率分</td>
        <td nowrap class="cell_field">&nbsp;</td>
        <td nowrap class="cell_field cell_right">
            <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
            <input type="text" name="txtUchiSyouhiStandard" maxlength="11" class="txtNum11" value="<%cwStr(apstrTblData(P_CON_UCHI_ZEI_SHOHIZEI_STANDARD,0))%>"
                onchange="afSetSumUchiSyouhi();"
                onkeydown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
            <div class="clearfix">
                <div class="textTani">円</div>
                <div id="lblUchiSyouhiStandard" class="numberArea number11"><% cwStr(apstrTblData(P_CON_UCHI_ZEI_SHOHIZEI_STANDARD,0))%></div>
                <input type="hidden" id="txtUchiSyouhiStandard" name="txtUchiSyouhiStandard" value="<% cwStr(apstrTblData(P_CON_UCHI_ZEI_SHOHIZEI_STANDARD,0))%>" />
            </div>
            <% End If %>
        </td>
    </tr>
    <%'* 軽減税率分(内税消費税) *%>
    <tr height="24px" <% If apintReducedTaxRateFlg = 0 Then %>style="display:none" <% End If %>>
        <td nowrap class="cell_header cell_left">&nbsp;&nbsp;&nbsp;&nbsp;軽減税率分</td>
        <td nowrap class="cell_field">&nbsp;</td>
        <td nowrap class="cell_field cell_right">
            <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
            <input type="text" name="txtUchiSyouhiReduced" maxlength="11" class="txtNum11" value="<%cwStr(apstrTblData(P_CON_UCHI_ZEI_SHOHIZEI_REDUCED,0))%>"
                onchange="afSetSumUchiSyouhi();"
                onkeydown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
            <div class="clearfix">
                <div class="textTani">円</div>
                <div id="lblUchiSyouhiReduced" class="numberArea number11"><% cwStr(apstrTblData(P_CON_UCHI_ZEI_SHOHIZEI_REDUCED,0))%></div>
                <input type="hidden" id="txtUchiSyouhiReduced" name="txtUchiSyouhiReduced" value="<% cwStr(apstrTblData(P_CON_UCHI_ZEI_SHOHIZEI_REDUCED,0))%>" />
            </div>
            <% End If %>
        </td>
    </tr>
	<%'* 値割引税 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">値割引税</td>
		<td nowrap class="cell_field cell_right">&nbsp;</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtNewaribikiZei" maxlength=11 class="txtNum11" value="<%cwStr(apstrTblData(P_CON_NEWARI_ZEI,0))%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblNewaribikiZei" class="numberArea number11"><% cwStr(apstrTblData(P_CON_NEWARI_ZEI,0))%></div>
				<input type="hidden" id="txtNewaribikiZei" name="txtNewaribikiZei"  value="<% cwStr(apstrTblData(P_CON_NEWARI_ZEI,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 合計 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">合計</td>
		<td nowrap class="cell_field">&nbsp;</td>
		<td nowrap class="cell_field cell_right">
			<label style="margin-right:1px" id="txtGoukei"><%cwStr(cfFormatCommaNumber(cfTryCLng(apstrGoukeiData(1,0),0),0))%></label>&nbsp;円&nbsp;
		</td>
	</tr>
	<%'* 組数 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">組数</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtKumi" maxlength=7 class="txtNum7" value="<%cwStr(apstrTblData(P_CON_KUMI_SUU,0))%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;組&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">組</div>
				<div id="lblKumi" class="numberArea number7"><% cwStr(apstrTblData(P_CON_KUMI_SUU,0))%></div>
				<input type="hidden" id="txtKumi" name="txtKumi"  value="<% cwStr(apstrTblData(P_CON_KUMI_SUU,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field">&nbsp;</td>
	</tr>
	<%'* 客数 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">客数</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtKyaku" maxlength=7 class="txtNum7" value="<%cwStr(apstrTblData(P_CON_KYAKU_SUU,0))%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;名&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">名</div>
				<div id="lblKyaku" class="numberArea number7"><% cwStr(apstrTblData(P_CON_KYAKU_SUU,0))%></div>
				<input type="hidden" id="txtKyaku" name="txtKyaku"  value="<% cwStr(apstrTblData(P_CON_KYAKU_SUU,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field">&nbsp;</td>
	</tr>
	<%'* 支払内訳 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">支払内訳</td>
		<td nowrap class="cell_field">&nbsp;</td>
		<td nowrap class="cell_field">&nbsp;</td>
	</tr>
	<%'* 現金 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">&nbsp;&nbsp;&nbsp;&nbsp;現金</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtGenkumi" maxlength=7 class="txtNum7" value="<%cwStr(apstrTblData(P_CON_GENKIN_URI_KENSU,0))%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;件&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">件</div>
				<div id="lblGenkumi" class="numberArea number7"><% cwStr(apstrTblData(P_CON_GENKIN_URI_KENSU,0))%></div>
				<input type="hidden" id="txtGenkumi" name="txtGenkumi"  value="<% cwStr(apstrTblData(P_CON_GENKIN_URI_KENSU,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtGen" maxlength=11 class="txtNum11" value="<%cwStr(apstrTblData(P_CON_GENKIN__URI_KINGAKU,0))%>"
			 onchange="afGenkin();"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblGen" class="numberArea number11"><% cwStr(apstrTblData(P_CON_GENKIN__URI_KINGAKU,0))%></div>
				<input type="hidden" id="txtGen" name="txtGen"  value="<% cwStr(apstrTblData(P_CON_GENKIN__URI_KINGAKU,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* クレジット *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">&nbsp;&nbsp;&nbsp;&nbsp;クレジット</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtCrekumi" maxlength=7 class="txtNum7" value="<%cwStr(apstrTblData(P_CON_CREDIT_URI_KENSU,0))%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;件&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">件</div>
				<div id="lblCrekumi" class="numberArea number7"><% cwStr(apstrTblData(P_CON_CREDIT_URI_KENSU,0))%></div>
				<input type="hidden" id="txtCrekumi" name="txtCrekumi"  value="<% cwStr(apstrTblData(P_CON_CREDIT_URI_KENSU,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtCre" maxlength=11 class="txtNum11" value="<%cwStr(apstrTblData(P_CON_CREDIT_URI_KINGAKU,0))%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblCre" class="numberArea number11"><% cwStr(apstrTblData(P_CON_CREDIT_URI_KINGAKU,0))%></div>
				<input type="hidden" id="txtCre" name="txtCre"  value="<% cwStr(apstrTblData(P_CON_CREDIT_URI_KINGAKU,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 金券 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">&nbsp;&nbsp;&nbsp;&nbsp;金券</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtKinkumi" maxlength=7 class="txtNum7" value="<%cwStr(apstrTblData(P_CON_KIN_KEN_URI_KENSU,0))%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;件&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">件</div>
				<div id="lblKinkumi" class="numberArea number7"><% cwStr(apstrTblData(P_CON_KIN_KEN_URI_KENSU,0))%></div>
				<input type="hidden" id="txtKinkumi" name="txtKinkumi"  value="<% cwStr(apstrTblData(P_CON_KIN_KEN_URI_KENSU,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtKin" maxlength=11 class="txtNum11" value="<%cwStr(apstrTblData(P_CON_KIN_KEN_URI_KINGAKU,0))%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblKin" class="numberArea number11"><% cwStr(apstrTblData(P_CON_KIN_KEN_URI_KINGAKU,0))%></div>
				<input type="hidden" id="txtKin" name="txtKin"  value="<% cwStr(apstrTblData(P_CON_KIN_KEN_URI_KINGAKU,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* ｸｰﾎﾟﾝ(釣銭有) *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">&nbsp;&nbsp;&nbsp;&nbsp;ｸｰﾎﾟﾝ
			<%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%><br>&nbsp;&nbsp;&nbsp;&nbsp;<%End If%>(釣銭有)</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtCTAkumi" maxlength=7 class="txtNum7" value="<%cwStr(apstrTblData(P_CON_COUPON_ARI_KENSU,0))%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;件&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">件</div>
				<div id="lblCTAkumi" class="numberArea number7"><% cwStr(apstrTblData(P_CON_COUPON_ARI_KENSU,0))%></div>
				<input type="hidden" id="txtCTAkumi" name="txtCTAkumi"  value="<% cwStr(apstrTblData(P_CON_COUPON_ARI_KENSU,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtCTA" maxlength=11 class="txtNum11" value="<%cwStr(apstrTblData(P_CON_COUPON_ARI_KINGAKU,0))%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblCTA" class="numberArea number11"><% cwStr(apstrTblData(P_CON_COUPON_ARI_KINGAKU,0))%></div>
				<input type="hidden" id="txtCTA" name="txtCTA"  value="<% cwStr(apstrTblData(P_CON_COUPON_ARI_KINGAKU,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* ｸｰﾎﾟﾝ(釣銭無) *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">&nbsp;&nbsp;&nbsp;&nbsp;ｸｰﾎﾟﾝ
			<%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%><br>&nbsp;&nbsp;&nbsp;&nbsp;<%End If%>(釣銭無)</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtCTNkumi" maxlength=7 class="txtNum7" value="<%cwStr(apstrTblData(P_CON_COUPON_NASI_KENSU,0))%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;件&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">件</div>
				<div id="lblCTNkumi" class="numberArea number7"><% cwStr(apstrTblData(P_CON_COUPON_NASI_KENSU,0))%></div>
				<input type="hidden" id="txtCTNkumi" name="txtCTNkumi"  value="<% cwStr(apstrTblData(P_CON_COUPON_NASI_KENSU,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtCTN" maxlength=11 class="txtNum11" value="<%cwStr(apstrTblData(P_CON_COUPON_NASI_KINGAKU,0))%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblCTN" class="numberArea number11"><% cwStr(apstrTblData(P_CON_COUPON_NASI_KINGAKU,0))%></div>
				<input type="hidden" id="txtCTN" name="txtCTN"  value="<% cwStr(apstrTblData(P_CON_COUPON_NASI_KINGAKU,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 掛売 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">&nbsp;&nbsp;&nbsp;&nbsp;掛売</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtKakekumi" maxlength=7 class="txtNum7" value="<%cwStr(apstrTblData(P_CON_KAKE_URI_KENSU,0))%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;件&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">件</div>
				<div id="lblKakekumi" class="numberArea number7"><% cwStr(apstrTblData(P_CON_KAKE_URI_KENSU,0))%></div>
				<input type="hidden" id="txtKakekumi" name="txtKakekumi"  value="<% cwStr(apstrTblData(P_CON_KAKE_URI_KENSU,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtKake" maxlength=11 class="txtNum11" value="<%cwStr(apstrTblData(P_CON_KAKE_URI_KINGAKU,0))%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblKake" class="numberArea number11"><% cwStr(apstrTblData(P_CON_KAKE_URI_KINGAKU,0))%></div>
				<input type="hidden" id="txtKake" name="txtKake"  value="<% cwStr(apstrTblData(P_CON_KAKE_URI_KINGAKU,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 端数値引 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">&nbsp;&nbsp;&nbsp;&nbsp;端数値引</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtHasukumi" maxlength=7 class="txtNum7" value="<%cwStr(apstrTblData(P_CON_HASUU_NEBIKI_KENSU,0))%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;件&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">件</div>
				<div id="lblHasukumi" class="numberArea number7"><% cwStr(apstrTblData(P_CON_HASUU_NEBIKI_KENSU,0))%></div>
				<input type="hidden" id="txtHasukumi" name="txtHasukumi"  value="<% cwStr(apstrTblData(P_CON_HASUU_NEBIKI_KENSU,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtHasu" maxlength=11 class="txtNum11" value="<%cwStr(apstrTblData(P_CON_HASUU_NEBIKI_KINGAKU,0))%>"
			 onchange="afSetUriage(<%cwStr(apintHasuu)%>);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblHasu" class="numberArea number11"><% cwStr(apstrTblData(P_CON_HASUU_NEBIKI_KINGAKU,0))%></div>
				<input type="hidden" id="txtHasu" name="txtHasu"  value="<% cwStr(apstrTblData(P_CON_HASUU_NEBIKI_KINGAKU,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 取消 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">取消</td>
		<td nowrap class="cell_field">&nbsp;</td>
		<td nowrap class="cell_field">&nbsp;</td>
	</tr>
	<%'* ﾊﾝﾃﾞｨﾒﾆｭｰ取消 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">
            <div style="padding-left:17px">
                <%= cfIIF(cfEqDeviceType(G_CON_DEVICE_SMARTPHONE),"ﾊﾝﾃﾞｨﾒﾆｭｰ<br>取消","ﾊﾝﾃﾞｨﾒﾆｭｰ取消")%>
            </div>
		</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtHandyken" maxlength=7 class="txtNum7" value="<%cwStr(apstrTbl2Data(P_CON_HANDY_KENSU_2,0))%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;件&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">件</div>
				<div id="lblHandyken" class="numberArea number7"><% cwStr(apstrTbl2Data(P_CON_HANDY_KENSU_2,0))%></div>
				<input type="hidden" id="txtHandyken" name="txtHandyken"  value="<% cwStr(apstrTbl2Data(P_CON_HANDY_KENSU_2,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtHandy" maxlength=11 class="txtNum11" value="<%cwStr(apstrTbl2Data(P_CON_HANDY_KINGAKU_2,0))%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblHandy" class="numberArea number11"><% cwStr(apstrTbl2Data(P_CON_HANDY_KINGAKU_2,0))%></div>
				<input type="hidden" id="txtHandy" name="txtHandy"  value="<% cwStr(apstrTbl2Data(P_CON_HANDY_KINGAKU_2,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* POSﾒﾆｭｰ取消 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">
            <div style="padding-left:17px">
               <%= cfIIF(cfEqDeviceType(G_CON_DEVICE_SMARTPHONE),"POSﾒﾆｭｰ<br>取消","POSﾒﾆｭｰ取消")%>
            </div>
		</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtTeiken" maxlength=7 class="txtNum7" value="<%cwStr(apstrTblData(P_CON_TEISEI_KENSU,0))%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;件&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">件</div>
				<div id="lblTeiken" class="numberArea number7"><% cwStr(apstrTblData(P_CON_TEISEI_KENSU,0))%></div>
				<input type="hidden" id="txtTeiken" name="txtTeiken"  value="<% cwStr(apstrTblData(P_CON_TEISEI_KENSU,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtTei" maxlength=11 class="txtNum11" value="<%cwStr(apstrTblData(P_CON_TEISEI_KINGAKU,0))%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblTei" class="numberArea number11"><% cwStr(apstrTblData(P_CON_TEISEI_KINGAKU,0))%></div>
				<input type="hidden" id="txtTei" name="txtTei"  value="<% cwStr(apstrTblData(P_CON_TEISEI_KINGAKU,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 会計前一括取消 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">
            <div style="padding-left:17px">
                <%= cfIIF(cfEqDeviceType(G_CON_DEVICE_SMARTPHONE),"会計前<br>一括取消","会計前一括取消")%>
            </div>
		</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtBeforeKaikeiken" maxlength=7 class="txtNum7" value="<%cwStr(apstrTbl2Data(P_CON_TORIKESI_KENSU_2,0))%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;件&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">件</div>
				<div id="lblBeforeKaikeiken" class="numberArea number7"><% cwStr(apstrTbl2Data(P_CON_TORIKESI_KENSU_2,0))%></div>
				<input type="hidden" id="txtBeforeKaikeiken" name="txtBeforeKaikeiken"  value="<% cwStr(apstrTbl2Data(P_CON_TORIKESI_KENSU_2,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtBeforeKaikei" maxlength=11 class="txtNum11" value="<%cwStr(apstrTbl2Data(P_CON_TORIKESI_KINGAKU_2,0))%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblBeforeKaikei" class="numberArea number11"><% cwStr(apstrTbl2Data(P_CON_TORIKESI_KINGAKU_2,0))%></div>
				<input type="hidden" id="txtBeforeKaikei" name="txtBeforeKaikei"  value="<% cwStr(apstrTbl2Data(P_CON_TORIKESI_KINGAKU_2,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 会計後一括取消 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">
            <div style="padding-left:17px">
                <%= cfIIF(cfEqDeviceType(G_CON_DEVICE_SMARTPHONE),"会計後<br>一括取消","会計後一括取消")%>
            </div>
		</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtModoken" maxlength=7 class="txtNum7" value="<%cwStr(apstrTblData(P_CON_MODOSI_KENSU,0))%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;件&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">件</div>
				<div id="lblModoken" class="numberArea number7"><% cwStr(apstrTblData(P_CON_MODOSI_KENSU,0))%></div>
				<input type="hidden" id="txtModoken" name="txtModoken"  value="<% cwStr(apstrTblData(P_CON_MODOSI_KENSU,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtModo" maxlength=11 class="txtNum11" value="<%cwStr(apstrTblData(P_CON_MODOSI_KINGAKU,0))%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblModo" class="numberArea number11"><% cwStr(apstrTblData(P_CON_MODOSI_KINGAKU,0))%></div>
				<input type="hidden" id="txtModo" name="txtModo"  value="<% cwStr(apstrTblData(P_CON_MODOSI_KINGAKU,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 準備金 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">準備金</td>
		<td nowrap class="cell_field">&nbsp;</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtJyunbi" maxlength=11 class="txtNum11" value="<%cwStr(apstrTblData(P_CON_JUNBI_KIN,0))%>"
			 onchange="afSetRiron();"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblJyunbi" class="numberArea number11"><% cwStr(apstrTblData(P_CON_JUNBI_KIN,0))%></div>
				<input type="hidden" id="txtJyunbi" name="txtJyunbi"  value="<% cwStr(apstrTblData(P_CON_JUNBI_KIN,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 現金売上 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">現金売上</td>
		<td nowrap class="cell_field">&nbsp;</td>
		<td nowrap class="cell_field cell_right">
			<label style="margin-right:1px" id="txtGenuri"><%cwStr(cfFormatCommaNumber(apstrTblData(P_CON_GENKIN__URI_KINGAKU,0),0))%></label>&nbsp;円&nbsp;
		</td>
	</tr>
	<%'* 入金 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">入金</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtNyuken" maxlength=7 class="txtNum7" value="<%cwStr(apstrTblData(P_CON_NYUKIN_KENSU,0))%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;件&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">件</div>
				<div id="lblNyuken" class="numberArea number7"><% cwStr(apstrTblData(P_CON_NYUKIN_KENSU,0))%></div>
				<input type="hidden" id="txtNyuken" name="txtNyuken"  value="<% cwStr(apstrTblData(P_CON_NYUKIN_KENSU,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtNyu" maxlength=11 class="txtNum11" value="<%cwStr(apstrTblData(P_CON_NYUKIN_KINGAKU,0))%>"
			 onchange="afSetRiron();"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblNyu" class="numberArea number11"><% cwStr(apstrTblData(P_CON_NYUKIN_KINGAKU,0))%></div>
				<input type="hidden" id="txtNyu" name="txtNyu"  value="<% cwStr(apstrTblData(P_CON_NYUKIN_KINGAKU,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 出金 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">出金</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtSyuken" maxlength=7 class="txtNum7" value="<%cwStr(apstrTblData(P_CON_SHUKKIN_KENSU,0))%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;件&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">件</div>
				<div id="lblSyuken" class="numberArea number7"><% cwStr(apstrTblData(P_CON_SHUKKIN_KENSU,0))%></div>
				<input type="hidden" id="txtSyuken" name="txtSyuken"  value="<% cwStr(apstrTblData(P_CON_SHUKKIN_KENSU,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtSyu" maxlength=11 class="txtNum11" value="<%cwStr(apstrTblData(P_CON_SHUKKIN_KINGAKU,0))%>"
			 onchange="afSetRiron();"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblSyu" class="numberArea number11"><% cwStr(apstrTblData(P_CON_SHUKKIN_KINGAKU,0))%></div>
				<input type="hidden" id="txtSyu" name="txtSyu"  value="<% cwStr(apstrTblData(P_CON_SHUKKIN_KINGAKU,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 返金 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">返金</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtHenken" maxlength=7 class="txtNum7" value="<%cwStr(apstrTblData(P_CON_HENKIN_KENSU,0))%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;件&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">件</div>
				<div id="lblHenken" class="numberArea number7"><% cwStr(apstrTblData(P_CON_HENKIN_KENSU,0))%></div>
				<input type="hidden" id="txtHenken" name="txtHenken"  value="<% cwStr(apstrTblData(P_CON_HENKIN_KENSU,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtHen" maxlength=11 class="txtNum11" value="<%cwStr(apstrTblData(P_CON_HENKIN_KINGAKU,0))%>"
			 onchange="afSetRiron();"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblHen" class="numberArea number11"><% cwStr(apstrTblData(P_CON_HENKIN_KINGAKU,0))%></div>
				<input type="hidden" id="txtHen" name="txtHen"  value="<% cwStr(apstrTblData(P_CON_HENKIN_KINGAKU,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 理論残高 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">理論残高</td>
		<td nowrap class="cell_field">&nbsp;</td>
		<td nowrap class="cell_field cell_right">
			<label style="margin-right:1px" id="txtRiron"><%cwStr(cfFormatCommaNumber(cfTryCLng(apstrGoukeiData(2,0),0),0))%></label>&nbsp;円&nbsp;
		</td>
	</tr>
	<%'* レジ残高 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">レジ残高</td>
		<td nowrap class="cell_field">&nbsp;</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtRejiZan" maxlength=11 class="txtNum11" value="<%cwStr(apstrTblData(P_CON_REJI_ZANDAKA,0))%>"
			 onchange="afSetNyukin();"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblRejiZan" class="numberArea number11"><% cwStr(apstrTblData(P_CON_REJI_ZANDAKA,0))%></div>
				<input type="hidden" id="txtRejiZan" name="txtRejiZan"  value="<% cwStr(apstrTblData(P_CON_REJI_ZANDAKA,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 過不足 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">過不足</td>
		<td nowrap class="cell_field">&nbsp;</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtKabu" maxlength=11 class="txtNum11" value="<%cwStr(apstrTblData(P_CON_KABUSOKU,0))%>"
             onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblKabu" class="numberArea number11"><% cwStr(apstrTblData(P_CON_KABUSOKU,0))%></div>
				<input type="hidden" id="txtKabu" name="txtKabu"  value="<% cwStr(apstrTblData(P_CON_KABUSOKU,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
<%If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
  'PC・ﾀﾌﾞﾚｯﾄ時は区切る%>
	</table>
	</td>
	
	<td valign="top">
	<table width="100%" class="tbl_radius tbl_border">

<%End If%>
	<%'* レジ残金 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left" width="110px">レジ残金</td>
		<td nowrap class="cell_field" width="130px">&nbsp;</td>
		<td nowrap class="cell_field cell_right" width="130px">
			<label style="margin-right:1px" id="txtZan"><%cwStr(cfFormatCommaNumber(cfTryCLng(apstrTblData(P_CON_REJI_ZANDAKA,0),0),0))%></label>&nbsp;円&nbsp;
		</td>
	</tr>
	<%'* 仕入準備金 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">仕入準備金</td>
		<td nowrap class="cell_field">&nbsp;</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtShiireJ" maxlength=11 class="txtNum11" value="<%cwStr(apstrTblData(P_CON_SHIIRE_JUNBI_KIN,0))%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblShiireJ" class="numberArea number11"><% cwStr(apstrTblData(P_CON_SHIIRE_JUNBI_KIN,0))%></div>
				<input type="hidden" id="txtShiireJ" name="txtShiireJ"  value="<% cwStr(apstrTblData(P_CON_SHIIRE_JUNBI_KIN,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 仕入金 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">仕入金</td>
		<td nowrap class="cell_field">&nbsp;</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtShiire" maxlength=11 class="txtNum11" value="<%cwStr(apstrTblData(P_CON_SHIIRE_KIN,0))%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblShiire" class="numberArea number11"><% cwStr(apstrTblData(P_CON_SHIIRE_KIN,0))%></div>
				<input type="hidden" id="txtShiire" name="txtShiire"  value="<% cwStr(apstrTblData(P_CON_SHIIRE_KIN,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 繰越準備金 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">繰越準備金</td>
		<td nowrap class="cell_field">&nbsp;</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtKuri" maxlength=11 class="txtNum11" value="<%cwStr(apstrTblData(P_CON_KURIKOSI_JUNBI_KIN,0))%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblKuri" class="numberArea number11"><% cwStr(apstrTblData(P_CON_KURIKOSI_JUNBI_KIN,0))%></div>
				<input type="hidden" id="txtKuri" name="txtKuri"  value="<% cwStr(apstrTblData(P_CON_KURIKOSI_JUNBI_KIN,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 釣銭回収額 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">釣銭回収額</td>
		<td nowrap class="cell_field">&nbsp;</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtTuri" maxlength=11 class="txtNum11" value="<%cwStr(apstrTblData(P_CON_TURISEN_GAKU,0))%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblTuri" class="numberArea number11"><% cwStr(apstrTblData(P_CON_TURISEN_GAKU,0))%></div>
				<input type="hidden" id="txtTuri" name="txtTuri"  value="<% cwStr(apstrTblData(P_CON_TURISEN_GAKU,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 銀行入金額 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">銀行入金額</td>
		<td nowrap class="cell_field">&nbsp;</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtGinnyu" maxlength=11 class="txtNum11" value="<%cwStr(apstrTblData(P_CON_GINKOU_NYUKIN_GAKU,0))%>"
			 onchange="afSetNyukin();"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblGinnyu" class="numberArea number11"><% cwStr(apstrTblData(P_CON_GINKOU_NYUKIN_GAKU,0))%></div>
				<input type="hidden" id="txtGinnyu" name="txtGinnyu"  value="<% cwStr(apstrTblData(P_CON_GINKOU_NYUKIN_GAKU,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 入金後過不足 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">入金後過不足</td>
		<td nowrap class="cell_field">&nbsp;</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtNyukabu" maxlength=11 class="txtNum11" value="<%cwStr(apstrTblData(P_CON_NYUKIN_GO_KABUSOKU,0))%>"
             onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblNyukabu" class="numberArea number11"><% cwStr(apstrTblData(P_CON_NYUKIN_GO_KABUSOKU,0))%></div>
				<input type="hidden" id="txtNyukabu" name="txtNyukabu"  value="<% cwStr(apstrTblData(P_CON_NYUKIN_GO_KABUSOKU,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	</table>

<%If Cstr(apintInputControl) = "0" Then%>
	<br>
	<table>
	<tr><td>
	<%'* 反映ﾎﾞﾀﾝ *%>
	<img src="<%cwStr(P_CON_SET_FOR_GINKOU)%>" id="imgGinkou" name="imgGinkou" alt="金種合計金額を銀行入金額に反映します"
	 border="0" class="img_button img_left" onclick="afSetHanneiKinsyu(0);">
	<img src="<%cwStr(P_CON_SET_FOR_REJIZAN)%>" id="imgRejizan" name="imgRejizan" alt="金種合計金額をレジ残高に反映します"
	 border="0" class="img_button img_right" onclick="afSetHanneiKinsyu(1);">
	</td></tr>
	</table>
<%End If%>
	<br>

	<table width="100%" class="tbl_radius tbl_border">
	<%'* 銀行入金内訳 *%>
	<tr height="24px">
        <%If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
            'PC・ﾀﾌﾞﾚｯﾄ時%>
            <td nowrap class="cell_header cell_left" width="110px">銀行入金内訳</td>
		    <td nowrap class="cell_header cell_center" width="130px">数量</td>
		    <td nowrap class="cell_header cell_center" width="130px">金額</td>
        <%
        Else 'SmartPhone%>
            <td nowrap class="cell_header cell_left" width="35%">銀行入金内訳</td>
		    <td nowrap class="cell_header cell_center" width="25%">数量</td>
		    <td nowrap class="cell_header cell_center" width="40%">金額</td>
        <%End If%>
	</tr>
	<%'* 金種10000 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">金種10000</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txt10000" maxlength=4 class="txtNum5" value="<%cwStr(apstrTblData(P_CON_KINSHU_10000,0))%>"
			 onchange="afSetKinsyu(document.frmMeisai.txt10000,txt10000KG,10000);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;枚&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">枚</div>
				<div id="lbl10000" class="numberArea number5"><% cwStr(apstrTblData(P_CON_KINSHU_10000,0))%></div>
				<input type="hidden" id="txt10000" name="txt10000"  value="<% cwStr(apstrTblData(P_CON_KINSHU_10000,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<label style="margin-right:1px" id="txt10000KG"><%cwStr(cfFormatCommaNumber(cfTryCLng(apstrTblData(P_CON_KINSHU_10000,0),0)*10000,0))%></label>&nbsp;円&nbsp;
		</td>
	</tr>
	<%'* 金種5000 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">金種5000</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txt5000" maxlength=4 class="txtNum5" value="<%cwStr(apstrTblData(P_CON_KINSHU_5000,0))%>"
			 onchange="afSetKinsyu(document.frmMeisai.txt5000,txt5000KG,5000);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;枚&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">枚</div>
				<div id="lbl5000" class="numberArea number5"><% cwStr(apstrTblData(P_CON_KINSHU_5000,0))%></div>
				<input type="hidden" id="txt5000" name="txt5000"  value="<% cwStr(apstrTblData(P_CON_KINSHU_5000,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<label style="margin-right:1px" id="txt5000KG"><%cwStr(cfFormatCommaNumber(cfTryCLng(apstrTblData(P_CON_KINSHU_5000,0),0)*5000,0))%></label>&nbsp;円&nbsp;
		</td>
	</tr>
	<%'* 金種2000 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">金種2000</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txt2000" maxlength=4 class="txtNum5" value="<%cwStr(apstrTblData(P_CON_KINSHU_2000,0))%>"
			 onchange="afSetKinsyu(document.frmMeisai.txt2000,txt2000KG,2000);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;枚&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">枚</div>
				<div id="lbl2000" class="numberArea number5"><% cwStr(apstrTblData(P_CON_KINSHU_2000,0))%></div>
				<input type="hidden" id="txt2000" name="txt2000"  value="<% cwStr(apstrTblData(P_CON_KINSHU_2000,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<label style="margin-right:1px" id="txt2000KG"><%cwStr(cfFormatCommaNumber(cfTryCLng(apstrTblData(P_CON_KINSHU_2000,0),0)*2000,0))%></label>&nbsp;円&nbsp;
		</td>
	</tr>
	<%'* 金種1000 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">金種1000</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txt1000" maxlength=4 class="txtNum5" value="<%cwStr(apstrTblData(P_CON_KINSHU_1000,0))%>"
			 onchange="afSetKinsyu(document.frmMeisai.txt1000,txt1000KG,1000);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;枚&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">枚</div>
				<div id="lbl1000" class="numberArea number5"><% cwStr(apstrTblData(P_CON_KINSHU_1000,0))%></div>
				<input type="hidden" id="txt1000" name="txt1000"  value="<% cwStr(apstrTblData(P_CON_KINSHU_1000,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<label style="margin-right:1px" id="txt1000KG"><%cwStr(cfFormatCommaNumber(cfTryCLng(apstrTblData(P_CON_KINSHU_1000,0),0)*1000,0))%></label>&nbsp;円&nbsp;
		</td>
	</tr>
	<%'* 金種500 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">金種500</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txt500" maxlength=4 class="txtNum5" value="<%cwStr(apstrTblData(P_CON_KINSHU_500,0))%>"
			 onchange="afSetKinsyu(document.frmMeisai.txt500,txt500KG,500);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;枚&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">枚</div>
				<div id="lbl500" class="numberArea number5"><% cwStr(apstrTblData(P_CON_KINSHU_500,0))%></div>
				<input type="hidden" id="txt500" name="txt500"  value="<% cwStr(apstrTblData(P_CON_KINSHU_500,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<label style="margin-right:1px" id="txt500KG"><%cwStr(cfFormatCommaNumber(cfTryCLng(apstrTblData(P_CON_KINSHU_500,0),0)*500,0))%></label>&nbsp;円&nbsp;
		</td>
	</tr>
	<%'* 金種100 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">金種100</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txt100" maxlength=4 class="txtNum5" value="<%cwStr(apstrTblData(P_CON_KINSHU_100,0))%>"
			 onchange="afSetKinsyu(document.frmMeisai.txt100,txt100KG,100);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;枚&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">枚</div>
				<div id="lbl100" class="numberArea number5"><% cwStr(apstrTblData(P_CON_KINSHU_100,0))%></div>
				<input type="hidden" id="txt100" name="txt100"  value="<% cwStr(apstrTblData(P_CON_KINSHU_100,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<label style="margin-right:1px" id="txt100KG"><%cwStr(cfFormatCommaNumber(cfTryCLng(apstrTblData(P_CON_KINSHU_100,0),0)*100,0))%></label>&nbsp;円&nbsp;
		</td>
	</tr>
	<%'* 金種50 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">金種50</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txt50" maxlength=4 class="txtNum5" value="<%cwStr(apstrTblData(P_CON_KINSHU_50,0))%>"
			 onchange="afSetKinsyu(document.frmMeisai.txt50,txt50KG,50);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;枚&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">枚</div>
				<div id="lbl50" class="numberArea number5"><% cwStr(apstrTblData(P_CON_KINSHU_50,0))%></div>
				<input type="hidden" id="txt50" name="txt50"  value="<% cwStr(apstrTblData(P_CON_KINSHU_50,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<label style="margin-right:1px" id="txt50KG"><%cwStr(cfFormatCommaNumber(cfTryCLng(apstrTblData(P_CON_KINSHU_50,0),0)*50,0))%></label>&nbsp;円&nbsp;
		</td>
	</tr>
	<%'* 金種10 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">金種10</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txt10" maxlength=4 class="txtNum5" value="<%cwStr(apstrTblData(P_CON_KINSHU_10,0))%>"
			 onchange="afSetKinsyu(document.frmMeisai.txt10,txt10KG,10);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;枚&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">枚</div>
				<div id="lbl10" class="numberArea number5"><% cwStr(apstrTblData(P_CON_KINSHU_10,0))%></div>
				<input type="hidden" id="txt10" name="txt10"  value="<% cwStr(apstrTblData(P_CON_KINSHU_10,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<label style="margin-right:1px" id="txt10KG"><%cwStr(cfFormatCommaNumber(cfTryCLng(apstrTblData(P_CON_KINSHU_10,0),0)*10,0))%></label>&nbsp;円&nbsp;
		</td>
	</tr>
	<%'* 金種5 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">金種5</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txt5" maxlength=4 class="txtNum5" value="<%cwStr(apstrTblData(P_CON_KINSHU_5,0))%>"
			 onchange="afSetKinsyu(document.frmMeisai.txt5,txt5KG,5);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;枚&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">枚</div>
				<div id="lbl5" class="numberArea number5"><% cwStr(apstrTblData(P_CON_KINSHU_5,0))%></div>
				<input type="hidden" id="txt5" name="txt5"  value="<% cwStr(apstrTblData(P_CON_KINSHU_5,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<label style="margin-right:1px" id="txt5KG"><%cwStr(cfFormatCommaNumber(cfTryCLng(apstrTblData(P_CON_KINSHU_5,0),0)*5,0))%></label>&nbsp;円&nbsp;
		</td>
	</tr>
	<%'* 金種1 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">金種1</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txt1" maxlength=5 class="txtNum6" value="<%cwStr(apstrTblData(P_CON_KINSHU_1,0))%>"
			 onchange="afSetKinsyu(document.frmMeisai.txt1,txt1KG,1);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;枚&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">枚</div>
				<div id="lbl1" class="numberArea number6"><% cwStr(apstrTblData(P_CON_KINSHU_1,0))%></div>
				<input type="hidden" id="txt1" name="txt1"  value="<% cwStr(apstrTblData(P_CON_KINSHU_1,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<label style="margin-right:1px" id="txt1KG"><%cwStr(cfFormatCommaNumber(cfTryCLng(apstrTblData(P_CON_KINSHU_1,0),0),0))%></label>&nbsp;円&nbsp;
		</td>
	</tr>
	<tr height="24px">
		<td colspan="2" nowrap class="cell_header cell_left">合計</td>
		<td nowrap class="cell_field cell_right">
			<label style="margin-right:1px" id="txtKG"><%cwStr(cfFormatCommaNumber(cfTryCLng(apstrGoukeiData(3,0),0),0))%></label>&nbsp;円&nbsp;
		</td>
	</tr>
	</table>

	<br>
	<br>

	<table width="100%" class="tbl_radius tbl_border">
	<%'* 販促対象売上 *%>
	<tr height="24px">

    <%If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
        'PC・ﾀﾌﾞﾚｯﾄ時%>
        <td nowrap class="cell_header cell_left" width="110px">販促対象売上</td>
		<td nowrap class="cell_field" width="130px">&nbsp;</td>
		<td nowrap class="cell_field cell_right" width="130px">
    <%
    Else 'SmartPhone%>
        <td nowrap class="cell_header cell_left" width="30%">販促対象売上</td>
		<td nowrap class="cell_field" width="25%">&nbsp;</td>
		<td nowrap class="cell_field cell_right" width="40%">
    <%End If%>
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtHansokuTaishoUriage" maxlength="11" class="txtNum11" value="<%cwStr(apstrTbl2Data(P_CON_HANSOKU_TAISHO_URI_2,0))%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblHansokuTaishoUriage" class="numberArea number11"><% cwStr(apstrTbl2Data(P_CON_HANSOKU_TAISHO_URI_2,0))%></div>
				<input type="hidden" id="txtHansokuTaishoUriage" name="txtHansokuTaishoUriage"  value="<% cwStr(apstrTbl2Data(P_CON_HANSOKU_TAISHO_URI_2,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 立替金 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">立替金</td>
		<td nowrap class="cell_field">&nbsp;</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtTatekaeKin" maxlength="11" class="txtNum11" value="<%cwStr(apstrTbl2Data(P_CON_TATEKAE_KIN_2,0))%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblTatekaeKin" class="numberArea number11"><% cwStr(apstrTbl2Data(P_CON_TATEKAE_KIN_2,0))%></div>
				<input type="hidden" id="txtTatekaeKin" name="txtTatekaeKin"  value="<% cwStr(apstrTbl2Data(P_CON_TATEKAE_KIN_2,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 領収証発行金額 *%>
		<td nowrap class="cell_header cell_left">領収証発行金額</td>
		<td nowrap class="cell_field">&nbsp;</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtRyoshushoHakkouKingaku" maxlength="11" class="txtNum11" value="<%cwStr(apstrTbl2Data(P_CON_RYOSHUSHO_KINGAKU_2,0))%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblRyoshushoHakkouKingaku" class="numberArea number11"><% cwStr(apstrTbl2Data(P_CON_RYOSHUSHO_KINGAKU_2,0))%></div>
				<input type="hidden" id="txtRyoshushoHakkouKingaku" name="txtRyoshushoHakkouKingaku"  value="<% cwStr(apstrTbl2Data(P_CON_RYOSHUSHO_KINGAKU_2,0))%>" />
			</div>
			<% End If %>
		</td>
	</table>

		<input type="hidden" name="hidTicCnt"	value="-1">
		<input type="hidden" name="hidSelTenpoCd" value="<%cwStr(aplngSelTenpo)%>">		<%'店舗CD%>
		<input type="hidden" name="selTenpo"      value="<%cwStr(aplngSelIndx)%>">		<%'店舗Index%>
		<input type="hidden" name="hidShoriMode">	<!-- 処理ﾓｰﾄﾞ -->
		
		<%'検索ひきつぎ%>
		<input type="hidden" name="Taisyo_Year"  value="<%cwStr(Left(apstrSelUriage,4))%>">
		<input type="hidden" name="Taisyo_Month" value="<%cwStr(Mid(apstrSelUriage,6,2))%>">
		<input type="hidden" name="Taisyo_Day"   value="<%cwStr(Right(apstrSelUriage,2))%>">
		<!-- Reset用hidden項目 -->
        <input type="hidden" name="hidResetTenpoIdx" value="<%cwStr(aplngResetTenpoIdx)%>">
		<input type="hidden" name="hidResetUriage"   value="<%cwStr(apstrResetUriage)%>">
		<input type="hidden" name="hidResetYear"     value="<%cwStr(Left(apstrResetUriage,4))%>">
		<input type="hidden" name="hidResetMonth"    value="<%cwStr(Mid(apstrResetUriage,6,2))%>">
		<input type="hidden" name="hidResetDay"      value="<%cwStr(Right(apstrResetUriage,2))%>">
		<%'セッションチェック用hidden項目
		Call csSessionCheck_hiddenHtml()%>
        <%'登録・更新用項目%>
        <input type="hidden" name="hidSoto">
        <input type="hidden" name="hidSotoStandard">
        <input type="hidden" name="hidSotoReduced">
        <input type="hidden" name="hidUchi">
        <input type="hidden" name="hidUchiStandard">
        <input type="hidden" name="hidUchiReduced">
        <input type="hidden" name="hidSyouhi">
        <input type="hidden" name="hidSyouhiStandard">
        <input type="hidden" name="hidSyouhiReduced">
        <input type="hidden" name="hidUchiSyouhi">
        <input type="hidden" name="hidUchiSyouhiStandard">
        <input type="hidden" name="hidUchiSyouhiReduced">
	</td>
</tr>
</table>
</form>

<script language="javascript">
<!--

    //更新ﾎﾞﾀﾝを使用可能に
    $("#imgUpdate").toggle(true);
	
    //検索部を非表示に
    asChangeKensakuDisplay("off");

    <%If Cstr(apintInputControl) = 1 Then%>
        <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
		    //PCの場合：TextBoxを入力不可に
		    $("#divMeisai").find('input[type="text"]').each(function(){
		        $(this).attr("readonly","readonly");
		        $(this).css("border","none");
		        $(this).css("background-color","transparent");
		    });
    <% Else %>
        //スマホ・タブレットの場合：InputNumberを無効に
        $("#divMeisai").find(".numberArea").each(function(){
            $(this).removeClass("numberArea");
            $(this).removeClass("number5");
            $(this).removeClass("number6");
            $(this).removeClass("number7");
            $(this).removeClass("number11");
            $(this).addClass("labelnumberArea");
        });
    <% End If %>

    //更新ﾎﾞﾀﾝを使用不可に
    $("#imgUpdate").toggle(false);
    <%End If%>

	afSetUriage(<%cwStr(apintHasuu)%>);	//値引後売上の値ｾｯﾄ
    afSetGoukei();					    //合計の値ｾｯﾄ
    afSetRiron();					    //理論残高の値ｾｯﾄ
    afSetKinsyuGoukei();			    //金種合計の値ｾｯﾄ
    afSetNyukin();					    //レジ残金・銀行入金額の値ｾｯﾄ
    <% If apintReducedTaxRateFlg Then %>
    afSetSumSoto();                     //外税対象売上(軽減税率開始日以降)の値ｾｯﾄ
    afSetSumUchi();                     //内税対象売上(軽減税率開始日以降)の値ｾｯﾄ
    afSetSumSyouhi();                   //消費税(軽減税率開始日以降)の値ｾｯﾄ
    afSetSumUchiSyouhi();               //内税消費税(軽減税率開始日以降)の値ｾｯﾄ
    <% End If %>

    //-->
</script>

<%
End Sub

Function afKanaFormat(vValue)
'************************************************************************
'*  関数名　　　: Function afKanaFormat()
'*  機能概要　　: カンマ編集(9桁まで)
'*  引数　　　　: vValue（編集対象変数)
'*  戻り値　　　: 変換後文字列
'*  備考　　　　: 
'*  更新履歴　　: Rev 18.1.23 No.17_084 売上日報、金種入力対応(s-812) 新規作成 by 吉村み
'************************************************************************
Dim xResult
Dim xLength

	Select Case Len(vValue)
		Case 1,2,3
			xResult = vValue
		Case 6,5,4
			xLength = Len(vValue) - 3
			xResult = Left(vValue,xLength) & "," & Right(vValue,3)				
		Case 7,8,9
			xLength = Len(vValue) - 6
			xResult = Left(vValue,xLength) & "," & Mid(vValue,xLength + 1,3) & "," & Right(vValue,3)
	End Select 
	afKanaFormat = xResult

End Function
%>
