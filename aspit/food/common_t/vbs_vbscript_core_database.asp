<!-- Rev 23.2.15 vbs_vbscript_core_database.asp -->
<%
'************************************************************************
'*  ファイル名  : vbs_vbscript_core_database.asp
'*  機能概要    : VBScriptデータベース操作API
'*  備考        : 既存ＤＢアクセス部品・ログ出力部品を使うため、include_core.aspのINCLUDEが前提
'*              : SQL_NGの詳細判定処理は、DBResult.SetValues()内に実装
'*  更新履歴    : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規作成 by 吉村
'*              : Rev 15.10.9  No.15_050 実行結果レコード配列のコピー先配列を初期化 by 末永
'*              : Rev 15.10.20 件数がint型の範囲外になった場合に発生する不具合を修正 by 末永
'*              : Rev 16.1.12  csWriteSqlLogにOPTION(RECOMPILE)句の付与処理を追加 by 吉村
'*              : Rev 16.2.2   csWriteSqlLogにRecompileOption追加対応 by 吉村
'*              : Rev 16.3.4   更新系SQLを連続実行するcfExecuteTwoSqlを追加 by 吉村
'*              : Rev 16.3.9   SQL実行時 エラーコード:-2147467259 をタイムアウトと判断しないよう修正(デッドロックの場合あり)
'*              :              タイムアウト:-2147217871 キー重複:-2147217873 削除(エラー内容からの文言判断のみとする)  by tamura
'*              : Rev 16.3.18  cfTwoSqlToOneSqlを新規追加・cfExecuteTwoSqlは単なるショートカット関数に変更 by 吉村
'*              : Rev 21.10.13 No.243 勤怠シフトアプリの開発 パラメータ化クエリとアドホッククエリ混在時にエラーが検出されるケースがあったので対処 by 吉村
'*              : Rev 23.2.15  V2A9-458 請求システムID発行・紐付け機能の開発（s-1203） by 吉村
'************************************************************************
'グローバル定数のメモ（food/common/const.aspで定義）
'○SQL実行結果
'Const SQL_SUCCESS          = 0     '成功（データあり）
'Const SQL_DATA_NONE        = -100  'データ無し
'Const SQL_DATA_DEL         = -400  'データ無し（他ユーザからの削除あり）
'Const SQL_NG               = -99   '下記以外のDBエラー
'Const SQL_NG_TIMEOUT       = -98   'タイムアウト
'Const SQL_NG_DEADLOCK      = -97   'デッドロック
'Const SQL_NG_DUPLICATE_KEY = -96   'キー重複
'Const BUTTON_NONE          = 100   'ボタン表示無し
'Const BUTTON_NEXT          = 200   '次データあり
'Const BUTTON_BACK          = 300   '前データあり
'Const BUTTON_BOTH          = 400   '前データ＆次データあり


'******
'*----- 引数が既存互換のＤＢアクセス共通部品
'******

Function cfSelectFirstData_CPT(ByVal vSql, ByVal vParameterList, ByRef rResult, ByVal vPlaceName, ByVal vstrLogName, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfSelectFirstData_CPT
'*  機能概要    : ＤＢレコードデータ取得処理（単一）
'*  引数        : ByVal vSql           : SQL文(IN)
'*              : ByVal vParameterList : ParameterListオブジェクト(IN)
'*              : ByRef rResult        : 結果が格納される変数(OUT)
'*              : ByVal vPlaceName     : ログ出力箇所（"関数名(aspファイル名)"）(IN)
'*              : ByVal vstrLogName    : LogName(IN)
'*              : ByVal vblnLogFlg     : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : SQL_SUCCESS     : 成功(データあり)
'*              : SQL_DATA_NONE   : データ無し
'*              : SQL_NG_TIMEOUT  : 異常終了(タイムアウト)
'*              : SQL_NG_DEADLOCK : 異常終了(デッドロック)
'*              : SQL_NG          : 異常終了(その他のエラー)
'*  備考        : cfGetSearchData_Param（Rev 13.7.25）の移植版
'*              : 事前にDB接続を行うこと
'*  更新履歴    : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規作成 by 吉村
'************************************************************************
    Dim xstrLogName_Backup
    Dim xblnDebugMode_Backup
    Dim xDBResult
    xstrLogName_Backup   = agstrLogName
    xblnDebugMode_Backup = agblnDebugMode
    agstrLogName   = vstrLogName
    agblnDebugMode = vblnLogFlg
    Set xDBResult = cfSelectFirstData(vSql, vParameterList, vPlaceName)
    cfSelectFirstData_CPT = xDBResult.DetailCode
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rResult = xDBResult.FirstData
    Case SQL_DATA_NONE
    Case SQL_NG
    End Select
    agstrLogName   = xstrLogName_Backup
    agblnDebugMode = xblnDebugMode_Backup
End Function

Function cfSelectArrayData_CPT(ByVal vSql, ByVal vParameterList, ByRef rRcdCount, ByRef rResultTbl(), ByVal vPlaceName, ByVal vstrLogName, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfSelectArrayData_CPT
'*  機能概要    : ＤＢレコードデータ取得処理（複数）
'*  引数        : ByVal vSql           : SQL文(IN)
'*              : ByVal vParameterList : ParameterListオブジェクト(IN)
'*              : ByRef rRcdCount      : 検索結果レコード数(OUT)
'*              : ByRef rResultTbl     : 結果が格納される配列(OUT)
'*              : ByVal vPlaceName     : ログ出力箇所（"関数名(aspファイル名)"）(IN)
'*              : ByVal vstrLogName    : LogName(IN)
'*              : ByVal vblnLogFlg     : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : SQL_SUCCESS     : 成功(データあり)
'*              : SQL_DATA_NONE   : データ無し
'*              : SQL_NG_TIMEOUT  : 異常終了(タイムアウト)
'*              : SQL_NG_DEADLOCK : 異常終了(デッドロック)
'*              : SQL_NG          : 異常終了(その他のエラー)
'*  備考        : cfMkArraySearchData_Param（Rev 13.7.25）の移植版
'*              : 事前にDB接続を行うこと
'*  更新履歴    : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規作成 by 吉村
'************************************************************************
    Dim xstrLogName_Backup
    Dim xblnDebugMode_Backup
    Dim xDBResult
    xstrLogName_Backup   = agstrLogName
    xblnDebugMode_Backup = agblnDebugMode
    agstrLogName   = vstrLogName
    agblnDebugMode = vblnLogFlg
    Set xDBResult = cfSelectArrayData(vSql, vParameterList, vPlaceName)
    cfSelectArrayData_CPT = xDBResult.DetailCode
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rRcdCount = xDBResult.RecordCnt
        Call xDBResult.CopyRecordTbl(rResultTbl)
    Case SQL_DATA_NONE
        rRcdCount = 0
        Erase rResultTbl
    Case SQL_NG
    End Select
    agstrLogName   = xstrLogName_Backup
    agblnDebugMode = xblnDebugMode_Backup
End Function

Function cfSelectPageData_CPT(ByVal vSql, ByVal vParameterList, ByRef vPageHoukou, ByVal vMax, ByRef rRcdNumber, ByRef rRcdCount, ByRef rResultTbl(), ByVal vPlaceName, ByVal vstrLogName, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfSelectPageData_CPT
'*  機能概要    : ＤＢレコードデータ取得処理（ページ制御あり）
'*  引数        : ByVal vSql           : SQL文(IN)
'*              : ByVal vParameterList : ParameterListオブジェクト(IN)
'*              : ByVal vPageHoukou    : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : ByVal vMax           : 1ページ最大表示件数(IN)
'*              : ByRef rRcdNumber     : 検索開始レコード位置(IN/OUT)
'*              : ByRef rRcdCount      : 検索結果レコード数(OUT)
'*              : ByRef rResultTbl     : 結果が格納される配列(OUT)
'*              : ByVal vPlaceName     : ログ出力箇所（"関数名(aspファイル名)"）(IN)
'*              : ByVal vstrLogName    : LogName(IN)
'*              : ByVal vblnLogFlg     : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : BUTTON_NONE     : 成功(ボタン表示無し)
'*              : BUTTON_BACK     : 成功(前データあり)
'*              : BUTTON_BOTH     : 成功(前データ＆次データあり)
'*              : BUTTON_NEXT     : 成功(次データあり)
'*              : SQL_DATA_NONE   : データ無し
'*              : SQL_DATA_DEL    : データ無し（他ユーザからの削除あり）
'*              : SQL_NG_TIMEOUT  : 異常終了(タイムアウト)
'*              : SQL_NG_DEADLOCK : 異常終了(デッドロック)
'*              : SQL_NG          : 異常終了(その他のエラー)
'*  備考        : cfMkSearchTbl_Param（Rev 13.7.25）の移植版・使用非推奨
'*              : 事前にDB接続を行うこと
'*  更新履歴    : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規作成 by 吉村
'************************************************************************
    Dim xstrLogName_Backup
    Dim xblnDebugMode_Backup
    Dim xDBResult
    xstrLogName_Backup   = agstrLogName
    xblnDebugMode_Backup = agblnDebugMode
    agstrLogName   = vstrLogName
    agblnDebugMode = vblnLogFlg
    Set xDBResult = cfSelectPageData(vSql, vParameterList, vPlaceName, vPageHoukou, vMax, rRcdNumber)
    cfSelectPageData_CPT = xDBResult.DetailCode
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rRcdCount = xDBResult.RecordCnt
        Call xDBResult.CopyRecordTbl(rResultTbl)
        rRcdNumber = xDBResult.RecordNumber
    Case SQL_DATA_NONE,SQL_DATA_DEL
        rRcdCount = 0
        Erase rResultTbl
        rRcdNumber = 0
    Case SQL_NG
    End Select
    agstrLogName   = xstrLogName_Backup
    agblnDebugMode = xblnDebugMode_Backup
End Function

Function cfIsExistData_CPT(ByVal vSql, ByVal vParameterList, ByVal vPlaceName, ByVal vstrLogName, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistData_CPT
'*  機能概要    : ＤＢレコード存在チェック処理
'*  引数        : ByVal vSql           : SQL文(IN)
'*              : ByVal vParameterList : ParameterListオブジェクト(IN)
'*              : ByVal vPlaceName     : ログ出力箇所（"関数名(aspファイル名)"）(IN)
'*              : ByVal vstrLogName    : LogName(IN)
'*              : ByVal vblnLogFlg     : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : SQL_SUCCESS     : データあり
'*              : SQL_DATA_NONE   : データ無し
'*              : SQL_NG_TIMEOUT  : 異常終了(タイムアウト)
'*              : SQL_NG_DEADLOCK : 異常終了(デッドロック)
'*              : SQL_NG          : 異常終了(その他のエラー)
'*  備考        : cfIsExistData_Param（Rev 13.6.17）の移植版
'*              : 事前にDB接続を行うこと
'*  更新履歴    : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規作成 by 吉村
'************************************************************************
    Dim xstrLogName_Backup
    Dim xblnDebugMode_Backup
    Dim xDBResult
    xstrLogName_Backup   = agstrLogName
    xblnDebugMode_Backup = agblnDebugMode
    agstrLogName   = vstrLogName
    agblnDebugMode = vblnLogFlg
    Set xDBResult = cfIsExistData(vSql, vParameterList, vPlaceName)
    cfIsExistData_CPT = xDBResult.DetailCode
    agstrLogName   = xstrLogName_Backup
    agblnDebugMode = xblnDebugMode_Backup
End Function

Function cfExecuteSql_CPT(ByVal vSql, ByVal vParameterList, ByRef rRcdCount, ByVal vPlaceName, ByVal vstrLogName, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfExecuteSql_CPT
'*  機能概要    : 更新系SQL実行処理
'*  引数        : ByVal vSql           : SQL文(IN)
'*              : ByVal vParameterList : ParameterListオブジェクト(IN)
'*              : ByRef rRcdCount      : SQL実行結果レコード数(OUT)
'*              : ByVal vPlaceName     : ログ出力箇所（"関数名(aspファイル名)"）(IN)
'*              : ByVal vstrLogName    : LogName(IN)
'*              : ByVal vblnLogFlg     : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : SQL_SUCCESS          : 成功
'*              : SQL_NG_TIMEOUT       : 異常終了(タイムアウト)
'*              : SQL_NG_DEADLOCK      : 異常終了(デッドロック)
'*              : SQL_NG_DUPLICATE_KEY : 異常終了(キー重複)
'*              : SQL_NG               : 異常終了(その他のエラー)
'*  備考        : cfExecSql_Param（Rev 13.7.25）の移植版
'*              : 事前にDB接続を行うこと
'*  更新履歴    : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規作成 by 吉村
'************************************************************************
    Dim xstrLogName_Backup
    Dim xblnDebugMode_Backup
    Dim xDBResult
    xstrLogName_Backup   = agstrLogName
    xblnDebugMode_Backup = agblnDebugMode
    agstrLogName   = vstrLogName
    agblnDebugMode = vblnLogFlg
    Set xDBResult = cfExecuteSql(vSql, vParameterList, vPlaceName)
    cfExecuteSql_CPT = xDBResult.DetailCode
    rRcdCount = xDBResult.RecordCnt
    agstrLogName   = xstrLogName_Backup
    agblnDebugMode = xblnDebugMode_Backup
End Function



'******
'*----- ＤＢアクセス共通部品
'******


Function cfSelectFirstData(ByVal vSql, ByVal vParameterList, ByVal vPlaceName)
'************************************************************************
'*  関数名      : Function cfSelectFirstData
'*  機能概要    : ＤＢレコードデータ取得処理（単一）
'*  引数        : ByVal vSql           : SQL文(IN)
'*              : ByVal vParameterList : ParameterListオブジェクト(IN)
'*              : ByVal vPlaceName     : ログ出力箇所（"関数名(aspファイル名)"）(IN)
'*  戻り値      : DBResultオブジェクト
'*  備考        : DBResult.Codeは、SQL_SUCCESS or SQL_DATA_NONE or SQL_NG
'*              : DBResult.DetailCode（SQL_NG時）は、SQL_NG_TIMEOUT or SQL_NG_DEADLOCK or SQL_NG
'*              : DBResult.FirstDataより、結果データ取得可能
'*              : cfGetSearchData_Param（Rev 13.7.25）の移植版
'*              : 事前にDB接続を行うこと
'*  更新履歴    : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規作成 by 吉村
'************************************************************************
    Dim objCommand
    Dim xDBResultCode
    Dim xDBResultRecordCnt
    Dim xDBResultRecordTbl()
    Dim xDBResultRecordNumber
    
    xDBResultCode = SQL_NG
    xDBResultRecordCnt = 0
    Erase xDBResultRecordTbl
    xDBResultRecordNumber = 0
    
On Error Resume Next
    
    Set objCommand = cfGetADODBCommand_Param(vSql, vParameterList, vPlaceName, agstrLogName, agblnDebugMode)
    
    'SQL発行
    Set objRS = objCommand.Execute
    apErrNumber_Param      = Err.Number
    apErrDescription_Param = Err.Description
    apErrSource_Param      = Err.Source
    
    If apErrNumber_Param<>0 Then
        Set cfSelectFirstData = cfCreateDBErrorResultWithReportError(xDBResultRecordCnt, xDBResultRecordTbl, xDBResultRecordNumber, apErrNumber_Param, apErrDescription_Param, vPlaceName, vSql, vParameterList)
        Exit Function
    End If
    
    If objRS.EOF Then
        'データ無し
        xDBResultCode = SQL_DATA_NONE
    Else
        '変数にデータを格納
        Redim Preserve xDBResultRecordTbl(0, 0)
        xDBResultRecordTbl(0, 0) = objRS(0)
        xDBResultRecordCnt = 1
        xDBResultCode = SQL_SUCCESS
    End If
    
    apErrNumber_Param      = Err.Number
    apErrDescription_Param = Err.Description
    apErrSource_Param      = Err.Source
    If apErrNumber_Param<>0 Then
        Set cfSelectFirstData = cfCreateDBErrorResultWithReportError(xDBResultRecordCnt, xDBResultRecordTbl, xDBResultRecordNumber, apErrNumber_Param, apErrDescription_Param, vPlaceName, vSql, vParameterList)
        Exit Function
    End If
    
    objRS.Close
    
    Set objCommand = Nothing
    Set cfSelectFirstData = cfCreateDBResult(xDBResultCode, xDBResultRecordCnt, xDBResultRecordTbl, xDBResultRecordNumber)
End Function


Function cfSelectArrayData(ByVal vSql, ByVal vParameterList, ByVal vPlaceName)
'************************************************************************
'*  関数名      : Function cfSelectArrayData
'*  機能概要    : ＤＢレコードデータ取得処理（複数）
'*  引数        : ByVal vSql           : SQL文(IN)
'*              : ByVal vParameterList : ParameterListオブジェクト(IN)
'*              : ByVal vPlaceName     : ログ出力箇所（"関数名(aspファイル名)"）(IN)
'*  戻り値      : DBResultオブジェクト
'*  備考        : DBResult.Codeは、SQL_SUCCESS or SQL_DATA_NONE or SQL_NG
'*              : DBResult.DetailCode（SQL_NG時）は、SQL_NG_TIMEOUT or SQL_NG_DEADLOCK or SQL_NG
'*              : DBResult.RecordCntより、結果レコード数を取得可能
'*              : DBResult.RecordTblより、結果レコード配列取得可能
'*              : cfMkArraySearchData_Param（Rev 13.7.25）の移植版
'*              : 事前にDB接続を行うこと
'*  更新履歴    : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規作成 by 吉村
'************************************************************************
    Dim objCommand
    Dim xDBResultCode
    Dim xDBResultRecordCnt
    Dim xDBResultRecordTbl()
    Dim xDBResultRecordNumber
    Dim xMaxColIndex
    Dim xColIndex
    
    xDBResultCode = SQL_NG
    xDBResultRecordCnt = 0
    Erase xDBResultRecordTbl
    xDBResultRecordNumber = 0
    
On Error Resume Next
    
    Set objCommand = cfGetADODBCommand_Param(vSql, vParameterList, vPlaceName, agstrLogName, agblnDebugMode)
    
    'SQL発行
    Set objRS = objCommand.Execute
    apErrNumber_Param      = Err.Number
    apErrDescription_Param = Err.Description
    apErrSource_Param      = Err.Source
    
    If apErrNumber_Param<>0 Then
        Set cfSelectArrayData = cfCreateDBErrorResultWithReportError(xDBResultRecordCnt, xDBResultRecordTbl, xDBResultRecordNumber, apErrNumber_Param, apErrDescription_Param, vPlaceName, vSql, vParameterList)
        Exit Function
    End If
    
    If objRS.EOF Then
        'データ無し
        xDBResultCode = SQL_DATA_NONE
    Else
        '配列にデータを格納
        xMaxColIndex = objRS.Fields.Count - 1  'フィールド列数-1 → 結果格納配列のMAX列INDEX
        xDBResultRecordCnt = 0
        Do Until objRS.EOF
            Redim Preserve xDBResultRecordTbl(xMaxColIndex, xDBResultRecordCnt)
            For xColIndex = 0 to xMaxColIndex
                xDBResultRecordTbl(xColIndex, xDBResultRecordCnt) = objRS(xColIndex)
            Next
            xDBResultRecordCnt = xDBResultRecordCnt + 1
            objRS.MoveNext
        Loop
        xDBResultCode = SQL_SUCCESS
    End If
    
    apErrNumber_Param      = Err.Number
    apErrDescription_Param = Err.Description
    apErrSource_Param      = Err.Source
    If apErrNumber_Param<>0 Then
        Set cfSelectArrayData = cfCreateDBErrorResultWithReportError(xDBResultRecordCnt, xDBResultRecordTbl, xDBResultRecordNumber, apErrNumber_Param, apErrDescription_Param, vPlaceName, vSql, vParameterList)
        Exit Function
    End If
    
    objRS.Close
    
    Set objCommand = Nothing
    Set cfSelectArrayData = cfCreateDBResult(xDBResultCode, xDBResultRecordCnt, xDBResultRecordTbl, xDBResultRecordNumber)
End Function


Function cfSelectPageData(ByVal vSql, ByVal vParameterList, ByVal vPlaceName, ByVal vPageHoukou, ByVal vMax, ByVal vRcdNumber)
'************************************************************************
'*  関数名      : Function cfSelectPageData
'*  機能概要    : ＤＢレコードデータ取得処理（ページ制御あり）
'*  引数        : ByVal vSql           : SQL文(IN)
'*              : ByVal vParameterList : ParameterListオブジェクト(IN)
'*              : ByVal vPlaceName     : ログ出力箇所（"関数名(aspファイル名)"）(IN)
'*              : ByVal vPageHoukou    : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : ByVal vMax           : 1ページ最大表示件数(IN)
'*              : ByVal vRcdNumber     : 検索開始レコード位置(IN)
'*  戻り値      : DBResultオブジェクト
'*  備考        : DBResult.Codeは、SQL_SUCCESS or SQL_DATA_NONE or SQL_DATA_DEL or SQL_NG
'*              : DBResult.DetailCode（SQL_SUCCESS）は、BUTTON_NONE or BUTTON_NEXT or BUTTON_BACK or BUTTON_BOTH
'*              : DBResult.DetailCode（SQL_NG）は、SQL_NG_TIMEOUT or SQL_NG_DEADLOCK or SQL_NG
'*              : DBResult.RecordNumberより、結果レコード位置を取得可能
'*              : DBResult.RecordCntより、結果レコード数を取得可能
'*              : DBResult.RecordTblより、結果レコード配列取得可能
'*              : cfMkSearchTbl_Param（Rev 13.7.25）の移植版・使用非推奨
'*              : DBResult.RecordCntはDBResult.RecordTblの行数でなく、全件数
'*              : 事前にDB接続を行うこと
'*  更新履歴    : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規作成 by 吉村
'************************************************************************
    Dim objCommand
    Dim xDBResultCode
    Dim xDBResultRecordCnt
    Dim xDBResultRecordTbl()
    Dim xDBResultRecordNumber
    Dim xMaxColIndex
    Dim xColIndex
    Dim xRowIndex
    
    xDBResultCode = SQL_NG
    xDBResultRecordCnt = 0
    Erase xDBResultRecordTbl
    xDBResultRecordNumber = 0
    
On Error Resume Next
    
    Set objCommand = cfGetADODBCommand_Param(vSql, vParameterList, vPlaceName, agstrLogName, agblnDebugMode)
    
    'SQL発行
    Set objRS = objCommand.Execute
    apErrNumber_Param      = Err.Number
    apErrDescription_Param = Err.Description
    apErrSource_Param      = Err.Source
    
    If apErrNumber_Param<>0 Then
        Set cfSelectPageData = cfCreateDBErrorResultWithReportError(xDBResultRecordCnt, xDBResultRecordTbl, xDBResultRecordNumber, apErrNumber_Param, apErrDescription_Param, vPlaceName, vSql, vParameterList)
        Exit Function
    End If
    
    If objRS.EOF Then
        'データ無し
        xDBResultCode = SQL_DATA_NONE
    Else
        xDBResultRecordCnt = objRS.RecordCount
        
        'レコード位置の設定
        Select Case CInt(vPageHoukou)
        Case 0      '検索初回時
            xDBResultRecordNumber = 0
        Case 1      '次ページボタン押下検索
            xDBResultRecordNumber = CLng(vRcdNumber) + CLng(vMax)
        Case Else   '戻ページ押下検索
            xDBResultRecordNumber = CLng(vRcdNumber) - CLng(vMax)
        End Select
        
        '指定レコードまで移動
        objRS.Move xDBResultRecordNumber
        
        If objRS.EOF Or objRS.BOF Then
            '他ユーザからの削除あり
            xDBResultCode = SQL_DATA_DEL
            If CInt(vPageHoukou) = 1 Then
                '次ページ押下時は前のレコードの取得を試みる
                objRS.Close
                Set cfSelectPageData = cfSelectPageData(vSql, vParameterList, vPlaceName, 2, vMax, xDBResultRecordNumber)
                Exit Function
            End If
        Else
            If xDBResultRecordNumber = 0 Then
                xDBResultCode = BUTTON_NEXT
            Else
                xDBResultCode = BUTTON_BOTH
            End If
            
            '配列にデータを格納
            xMaxColIndex = objRS.Fields.Count - 1  'フィールド列数-1 → 結果格納配列のMAX列INDEX
            xDBResultRecordCnt = xDBResultRecordNumber
            For xRowIndex = 0 To vMax - 1
                Redim Preserve xDBResultRecordTbl(xMaxColIndex, xRowIndex)
                For xColIndex = 0 to xMaxColIndex
                    xDBResultRecordTbl(xColIndex, xRowIndex) = objRS(xColIndex)
                Next
                xDBResultRecordCnt = xDBResultRecordCnt + 1
                objRS.MoveNext
                
                If objRS.EOF Then
                    If xDBResultCode = BUTTON_NEXT Then
                        xDBResultCode = BUTTON_NONE
                    Else
                        xDBResultCode = BUTTON_BACK
                    End If
                    Exit For
                End If
            Next
            
            Do Until objRS.EOF 'レコード数カウント
                objRS.MoveNext
                xDBResultRecordCnt = xDBResultRecordCnt + 1
            Loop
        End If
    End If
    
    apErrNumber_Param      = Err.Number
    apErrDescription_Param = Err.Description
    apErrSource_Param      = Err.Source
    If apErrNumber_Param<>0 Then
        Set cfSelectPageData = cfCreateDBErrorResultWithReportError(xDBResultRecordCnt, xDBResultRecordTbl, xDBResultRecordNumber, apErrNumber_Param, apErrDescription_Param, vPlaceName, vSql, vParameterList)
        Exit Function
    End If
    
    objRS.Close
    
    Set objCommand = Nothing
    Set cfSelectPageData = cfCreateDBResult(xDBResultCode, xDBResultRecordCnt, xDBResultRecordTbl, xDBResultRecordNumber)
End Function


Function cfIsExistData(ByVal vSql, ByVal vParameterList, ByVal vPlaceName)
'************************************************************************
'*  関数名      : Function cfIsExistData
'*  機能概要    : ＤＢレコード存在チェック処理
'*  引数        : ByVal vSql           : SQL文(IN)
'*              : ByVal vParameterList : ParameterListオブジェクト(IN)
'*              : ByVal vPlaceName     : ログ出力箇所（"関数名(aspファイル名)"）(IN)
'*  戻り値      : DBResultオブジェクト
'*  備考        : DBResult.Codeは、SQL_SUCCESS or SQL_DATA_NONE or SQL_NG
'*              : DBResult.DetailCode（SQL_NG時）は、SQL_NG_TIMEOUT or SQL_NG_DEADLOCK or SQL_NG
'*              : cfIsExistData_Param（Rev 13.6.17）の移植版
'*              : 事前にDB接続を行うこと
'*  更新履歴    : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規作成 by 吉村
'************************************************************************
    Dim objCommand
    Dim xDBResultCode
    Dim xDBResultRecordCnt
    Dim xDBResultRecordTbl()
    Dim xDBResultRecordNumber
    
    xDBResultCode = SQL_NG
    xDBResultRecordCnt = 0
    Erase xDBResultRecordTbl
    xDBResultRecordNumber = 0
    
On Error Resume Next
    
    Set objCommand = cfGetADODBCommand_Param(vSql, vParameterList, vPlaceName, agstrLogName, agblnDebugMode)
    
    'SQL発行
    Set objRS = objCommand.Execute
    apErrNumber_Param      = Err.Number
    apErrDescription_Param = Err.Description
    apErrSource_Param      = Err.Source
    
    If apErrNumber_Param<>0 Then
        Set cfIsExistData = cfCreateDBErrorResultWithReportError(xDBResultRecordCnt, xDBResultRecordTbl, xDBResultRecordNumber, apErrNumber_Param, apErrDescription_Param, vPlaceName, vSql, vParameterList)
        Exit Function
    End If
    
    If objRS.EOF Then
        'データ無し
        xDBResultCode = SQL_DATA_NONE
    Else
        'データあり
        xDBResultCode = SQL_SUCCESS
    End If
    
    apErrNumber_Param      = Err.Number
    apErrDescription_Param = Err.Description
    apErrSource_Param      = Err.Source
    If apErrNumber_Param<>0 Then
        Set cfIsExistData = cfCreateDBErrorResultWithReportError(xDBResultRecordCnt, xDBResultRecordTbl, xDBResultRecordNumber, apErrNumber_Param, apErrDescription_Param, vPlaceName, vSql, vParameterList)
        Exit Function
    End If
    
    objRS.Close
    
    Set objCommand = Nothing
    Set cfIsExistData = cfCreateDBResult(xDBResultCode, xDBResultRecordCnt, xDBResultRecordTbl, xDBResultRecordNumber)
End Function


Function cfExecuteSql(ByVal vSql, ByVal vParameterList, ByVal vPlaceName)
'************************************************************************
'*  関数名      : Function cfExecuteSql
'*  機能概要    : 更新系SQL実行処理
'*  引数        : ByVal vSql           : SQL文(IN)
'*              : ByVal vParameterList : ParameterListオブジェクト(IN)
'*              : ByVal vPlaceName     : ログ出力箇所（"関数名(aspファイル名)"）(IN)
'*  戻り値      : DBResultオブジェクト
'*  備考        : DBResult.Codeは、SQL_SUCCESS or SQL_NG
'*              : DBResult.DetailCode（SQL_NG時）は、SQL_NG_TIMEOUT or SQL_NG_DEADLOCK or SQL_NG_DUPLICATE_KEY or SQL_NG
'*              : cfExecSql_Param（Rev 13.7.25）の移植版
'*              : 事前にDB接続を行うこと
'*  更新履歴    : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規作成 by 吉村
'*              : Rev 15.10.20 件数がint型の範囲外になった場合に発生する不具合を修正 by 末永
'************************************************************************
    Dim objCommand
    Dim xDBResultCode
    Dim xDBResultRecordCnt
    Dim xDBResultRecordTbl()
    Dim xDBResultRecordNumber
    
    xDBResultCode = SQL_NG
    xDBResultRecordCnt = CLng(0)
    Erase xDBResultRecordTbl
    xDBResultRecordNumber = 0
    
On Error Resume Next
    
    Set objCommand = cfGetADODBCommand_Param(vSql, vParameterList, vPlaceName, agstrLogName, agblnDebugMode)
    
    'SQL発行
    Call objCommand.Execute(xDBResultRecordCnt)
    apErrNumber_Param      = Err.Number
    apErrDescription_Param = Err.Description
    apErrSource_Param      = Err.Source
    
    If apErrNumber_Param<>0 Then
        Set cfExecuteSql = cfCreateDBErrorResultWithReportError(xDBResultRecordCnt, xDBResultRecordTbl, xDBResultRecordNumber, apErrNumber_Param, apErrDescription_Param, vPlaceName, vSql, vParameterList)
        Exit Function
    End If
    
    xDBResultCode = SQL_SUCCESS
    
    Set objCommand = Nothing
    Set cfExecuteSql = cfCreateDBResult(xDBResultCode, xDBResultRecordCnt, xDBResultRecordTbl, xDBResultRecordNumber)
End Function


Function cfExecuteTwoSql(ByVal vSql1, ByVal vSql2, ByVal vParameterList, ByVal vPlaceName)
'************************************************************************
'*  関数名      : Function cfExecuteTwoSql
'*  機能概要    : 更新系SQL連続実行処理（２個まで）
'*  引数        : ByVal vSql1          : SQL文（１つ目）(IN)
'*              : ByVal vSql2          : SQL文（２つ目）(IN)
'*              : ByVal vParameterList : ParameterListオブジェクト(IN)
'*              : ByVal vPlaceName     : ログ出力箇所（"関数名(aspファイル名)"）(IN)
'*  戻り値      : DBResultオブジェクト
'*  備考        : ２つのSQL文はどちらも更新系のSQLとすること
'*              : DBResult.Codeは、SQL_SUCCESS or SQL_NG
'*              : DBResult.DetailCode（SQL_NG時）は、SQL_NG_TIMEOUT or SQL_NG_DEADLOCK or SQL_NG_DUPLICATE_KEY or SQL_NG
'*              : 事前にDB接続を行うこと
'*  更新履歴    : Rev 16.3.4   新規作成 by 吉村
'*              : Rev 16.3.18  cfTwoSqlToOneSqlの作成に合わせて修正 by 吉村
'************************************************************************
    
    Set cfExecuteTwoSql = cfExecuteSql(cfTwoSqlToOneSql(vSql1, vSql2, vParameterList), vParameterList, vPlaceName)
    
End Function


Function cfTwoSqlToOneSql(ByVal vSql1, ByVal vSql2, ByVal vParameterList)
'************************************************************************
'*  関数名      : Function cfTwoSqlToOneSql
'*  機能概要    : ２個のＳＱＬを１個にする（1回だけ使用可能）
'*  引数        : ByVal vSql1          : SQL文（１つ目）(IN)
'*              : ByVal vSql2          : SQL文（２つ目）(IN)
'*              : ByVal vParameterList : ParameterListオブジェクト(IN)
'*  戻り値      : SQL文字列
'*  備考        : １つ目のSQL文は一時テーブルにデータを登録するSQLとすること
'*              : この関数で取得したＳＱＬを以下のＤＢアクセス系ＡＰＩに渡して良い
'*              : ・cfSelectFirstData
'*              : ・cfSelectArrayData
'*              : ・cfSelectPageData
'*              : ・cfIsExistData
'*              : ・cfExecuteSql
'*  更新履歴    : Rev 16.3.18  新規作成 by 吉村
'************************************************************************
    Dim xSql
    
    xSql = ""
    If InStr(vSql1, "SET NOCOUNT") = 0 Then
        xSql = xSql & "SET NOCOUNT ON "
    End If
    xSql = xSql & cfAddSqlToOptionRecompile(vSql1, vParameterList)
    xSql = xSql & ";"
    If InStr(vSql2, "SET NOCOUNT") = 0 Then
        xSql = xSql & "SET NOCOUNT OFF "
    End If
    xSql = xSql & cfAddSqlToOptionRecompile(vSql2, vParameterList)
    
    cfTwoSqlToOneSql = xSql
    
End Function


Function cfCreateDBResult(ByVal vCode, ByVal vRecordCnt, ByVal vRecordTbl(), ByVal vRecordNumber)
'************************************************************************
'*  関数名      : Function cfCreateDBResult
'*  機能概要    : ＤＢアクセス共通部品用のDBResultオブジェクト作成処理
'*  引数        : ByVal vCode          : DBアクセス処理の結果コード(IN)
'*              : ByVal vRecordCnt     : DBアクセス実行結果レコード数(IN)
'*              : ByVal vRecordTbl     : DBアクセス実行結果レコード配列(IN)
'*              : ByVal vRecordNumber  : レコード位置情報(IN)
'*  戻り値      : DBResultオブジェクト
'*  備考        : 内部用
'*  更新履歴    : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規作成 by 吉村
'************************************************************************
    Dim xDBResult
    Set xDBResult = New DBResult
    Call xDBResult.SetValues(vCode, vRecordCnt, vRecordTbl, vRecordNumber)
    Set cfCreateDBResult = xDBResult
End Function


Function cfCreateDBErrorResultWithReportError(ByVal vRecordCnt, ByVal vRecordTbl(), ByVal vRecordNumber, ByVal vErrCode, ByVal vErrDetail, ByVal vPlaceName, ByVal vSql, ByVal vParameterList)
'************************************************************************
'*  関数名      : Function cfCreateDBErrorResultWithReportError
'*  機能概要    : ＤＢアクセス共通部品用のエラー後処理ロジック
'*  引数        : ByVal vRecordCnt     : DBアクセス実行結果レコード数(IN)
'*              : ByVal vRecordTbl     : DBアクセス実行結果レコード配列(IN)
'*              : ByVal vRecordNumber  : レコード位置情報(IN)
'*              : ByVal vErrCode       : エラーコード(IN)
'*              : ByVal vErrDetail     : エラー詳細情報(IN)
'*              : ByVal vPlaceName     : ログ出力箇所（"関数名(aspファイル名)"）(IN)
'*              : ByVal vSql           : SQL(IN)
'*              : ByVal vParameterList : ParameterListオブジェクト(IN)
'*              : ByVal vstrErrorType  : "Error"ｴﾗｰ;"Debug"ﾃﾞﾊﾞｯｸﾞ(IN)
'*  戻り値      : DBResultオブジェクト
'*  備考        : 内部用
'*  更新履歴    : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規作成 by 吉村
'************************************************************************
    Dim xDBResult
    Set xDBResult = New DBResult
    Call xDBResult.SetValues(SQL_NG, vRecordCnt, vRecordTbl, vRecordNumber)
    Call csOutputErrorInfo(vPlaceName, xDBResult)
    Call csWriteSqlLog(vErrCode, vErrDetail, vPlaceName, vSql, vParameterList, "Error")
    
    Set cfCreateDBErrorResultWithReportError = xDBResult
End Function



'******
'*----- ＤＢアクセス共通部品の結果オブジェクト
'******

Class DBResult
'************************************************************************
'*  クラス名    : Class DBResult
'*  機能概要    : ＤＢアクセス共通部品の結果オブジェクト用クラス
'*  備考        : 
'*  更新履歴    : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規作成 by 吉村
'*              : Rev 16.3.9   SQL実行時 エラーコード:-2147467259 をタイムアウトと判断しないよう修正(デッドロックの場合あり)
'*              :              タイムアウト:-2147217871 キー重複:-2147217873 削除(エラー内容からの文言判断のみとする)  by tamura
'*              : Rev 21.10.13 No.243 勤怠シフトアプリの開発 パラメータ化クエリとアドホッククエリ混在時にエラーが検出されるケースがあったので対処 by 吉村
'************************************************************************
    Private m_Code          'DBアクセス処理の結果コード
    Private m_DetailCode    'DBアクセス処理の詳細コード
    Private m_RecordCnt     'DBアクセス実行結果レコード数
    Public RecordTbl()      'DBアクセス実行結果レコード配列
    Private m_RecordNumber  'レコード位置情報
    
    Public Sub Class_Initialize() '初期化処理（定義必須）
    End Sub
    
    Public Sub Class_Terminate() '後処理（定義必須）
        Erase RecordTbl
    End Sub
    
    Public Sub SetValues(ByVal vCode, ByVal vRecordCnt, ByVal vRecordTbl(), ByVal vRecordNumber) '引数を受け取る初期化
        Dim xRow, xCol
        Select Case vCode
        Case SQL_SUCCESS, BUTTON_NONE, BUTTON_NEXT, BUTTON_BACK, BUTTON_BOTH
            m_Code = SQL_SUCCESS
            m_DetailCode = vCode
        Case SQL_DATA_NONE, SQL_DATA_DEL
            m_Code = vCode
            m_DetailCode = vCode
        Case SQL_NG
            m_Code = SQL_NG
            If InStr(apErrDescription_Param, "クエリが時間切れ") > 0 Then
                'タイムアウト
                m_DetailCode = SQL_NG_TIMEOUT
            ElseIf InStr(apErrDescription_Param, "デッドロック") > 0 Then
                'デッドロック
                m_DetailCode = SQL_NG_DEADLOCK
            ElseIf InStr(apErrDescription_Param, "PRIMARY_KEY_違反") > 0 Then
                'キー重複
                m_DetailCode = SQL_NG_DUPLICATE_KEY
            Else
                '上記以外のDBエラー
                m_DetailCode = SQL_NG
            End If
        End Select
        m_RecordCnt = vRecordCnt
        m_RecordNumber = vRecordNumber
        If m_Code = SQL_SUCCESS Then
            Dim xMaxRow
            Dim xMaxCol
            On Error Resume Next
            xMaxRow = UBound(vRecordTbl, 2)
            xMaxCol = UBound(vRecordTbl, 1)
            If err = 0 Then
                For xRow = 0 To xMaxRow
                    Redim Preserve RecordTbl(xMaxCol, xRow)
                    For xCol = 0 To xMaxCol
                        RecordTbl(xCol, xRow) = vRecordTbl(xCol, xRow)
                    Next
                Next
            End If
            'cfExecuteSqlの場合、エラーになるためリセットする
            Err.Clear
        End If
    End Sub
    
    Public Property Get Code()
    '************************************************************************
    '*  関数名      : Public Property Get Code
    '*  機能概要    : DBアクセス処理の結果コードの取得
    '*  引数        : 無し
    '*  戻り値      : SQL_SUCCESS   : 成功（データあり）
    '*              : SQL_DATA_NONE : データ無し
    '*              : SQL_DATA_DEL  : データ無し（他ユーザからの削除あり）
    '*              : SQL_NG        : DBエラー
    '************************************************************************
        Code = m_Code
    End Property
    
    Public Property Get DetailCode()
    '************************************************************************
    '*  関数名      : Public Property Get DetailCode
    '*  機能概要    : DBアクセス処理の詳細コードの取得
    '*  引数        : 無し
    '*  戻り値      : SQL_SUCCESS時
    '*              :   SQL_SUCCESS : 通常の成功
    '*              :   BUTTON_NONE : ボタン表示無し
    '*              :   BUTTON_BACK : 前データあり
    '*              :   BUTTON_BOTH : 前データ＆次データあり
    '*              :   BUTTON_NEXT : 次データあり
    '*              : SQL_DATA_NONE時 … SQL_DATA_NONE
    '*              : SQL_DATA_DEL時  … SQL_DATA_DEL
    '*              : SQL_NG時
    '*              :   SQL_NG_TIMEOUT       : タイムアウト
    '*              :   SQL_NG_DEADLOCK      : デッドロック
    '*              :   SQL_NG_DUPLICATE_KEY : キー重複
    '*              :   SQL_NG               : その他のエラー
    '************************************************************************
        DetailCode = m_DetailCode
    End Property
    
    Public Property Get EnablePrevButton()
    '************************************************************************
    '*  関数名      : Public Property Get EnablePrevButton
    '*  機能概要    : 前のデータボタンが有効か否かの取得
    '*  引数        : 無し
    '*  戻り値      : True  : 前のデータボタンが有効(BUTTON_BACK or BUTTON_BOTH)
    '*              : False : 上記以外
    '************************************************************************
        If m_DetailCode = BUTTON_BACK Or m_DetailCode = BUTTON_BOTH Then
            EnablePrevButton = True
        Else
            EnablePrevButton = False
        End If
    End Property
    
    Public Property Get EnableNextButton()
    '************************************************************************
    '*  関数名      : Public Property Get EnableNextButton
    '*  機能概要    : 次のデータボタンが有効か否かの取得
    '*  引数        : 無し
    '*  戻り値      : True  : 次のデータボタンが有効(BUTTON_NEXT or BUTTON_BOTH)
    '*              : False : 上記以外
    '************************************************************************
        If m_DetailCode = BUTTON_NEXT Or m_DetailCode = BUTTON_BOTH Then
            EnableNextButton = True
        Else
            EnableNextButton = False
        End If
    End Property
    
    Public Property Get IsSystemRetryPossible()
    '************************************************************************
    '*  関数名      : Public Property Get IsSystemRetryPossible
    '*  機能概要    : システム標準のリトライ可能コードかそれ以外かの取得
    '*  引数        : 無し
    '*  戻り値      : True  : DBアクセス処理の詳細コードがシステム標準のリトライ可能コードの場合
    '*              : False : 上記以外
    '*  備考        : SQL_SUCCESSやSQL_DATA_NONEなどもFalseなので、SQL_NG系コードに対して呼び出すこと。
    '************************************************************************
        IsSystemRetryPossible = cfSystemRetryPossible(m_DetailCode)
    End Property
    
    Public Property Get FirstData()
    '************************************************************************
    '*  関数名      : Public Property Get FirstData
    '*  機能概要    : DBアクセス実行結果先頭レコードの第1項目の取得
    '*  引数        : 無し
    '*  戻り値      : 先頭レコードの第1項目
    '************************************************************************
        FirstData = RecordTbl(0, 0)
    End Property
    
    Public Property Get RecordCnt()
    '************************************************************************
    '*  関数名      : Public Property Get RecordCnt
    '*  機能概要    : DBアクセス実行結果レコード数の取得
    '*  引数        : 無し
    '*  戻り値      : レコード数（数値）
    '************************************************************************
        RecordCnt = m_RecordCnt
    End Property
    
    Public Sub CopyRecordTbl(ByRef rRecordTbl)
    '************************************************************************
    '*  関数名      : Public Property Get RecordCnt
    '*  機能概要    : DBアクセス実行結果レコード配列のコピー
    '*  引数        : ByRef rRecordTbl : DBアクセス実行結果レコード配列のコピー先(OUT)
    '************************************************************************
        Dim xRow, xCol
        Erase rRecordTbl
        For xRow = 0 To UBound(RecordTbl, 2)
            Redim Preserve rRecordTbl(UBound(RecordTbl, 1), xRow)
            For xCol = 0 To UBound(RecordTbl, 1)
                rRecordTbl(xCol, xRow) = RecordTbl(xCol, xRow)
            Next
        Next
    End Sub
    
    Public Property Get RecordNumber()
    '************************************************************************
    '*  関数名      : Public Property Get RecordNumber
    '*  機能概要    : DBアクセス実行結果レコード位置情報（ページ制御用）の取得
    '*  引数        : 無し
    '*  戻り値      : レコード位置情報（ページ制御用）
    '************************************************************************
        RecordNumber = m_RecordNumber
    End Property
    
End Class



'******
'*----- リトライ可能判断
'******

Function cfSystemRetryPossible(ByVal vDetailCode)
'************************************************************************
'*  関数名      : Function cfSystemRetryPossible
'*  機能概要    : DBアクセス処理の詳細コードがシステム標準のリトライ可能コードかそれ以外かを判断する
'*  引数        : ByVal vDetailCode : DBアクセス処理の詳細コード(IN)
'*  戻り値      : True  : DBアクセス処理の詳細コードがシステム標準のリトライ可能コードの場合
'*              : False : 上記以外
'*  備考        : SQL_SUCCESSやSQL_DATA_NONEなどもFalseなので、異常終了系コードに対して呼び出すこと。
'*              : Rev 15.8.27では、以下をシステム標準のリトライ可能コードとする。
'*              : ・SQL_NG_TIMEOUT
'*              : ・SQL_NG_DEADLOCK
'*  更新履歴    : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規作成 by 吉村
'************************************************************************
    If vDetailCode = SQL_NG_TIMEOUT Or vDetailCode = SQL_NG_DEADLOCK Then
        cfSystemRetryPossible = True
    Else
        cfSystemRetryPossible = False
    End If
End Function



'******
'*----- エラー検知機能対応
'******

Sub csOutputErrorInfo(ByVal vPlaceName, ByVal vDBResult)
'************************************************************************
'*  関数名      : Sub csOutputErrorInfo
'*  機能概要    : エラー情報出力処理
'*  引数        : ByVal vPlaceName     : ログ出力箇所（"関数名(aspファイル名)"）(IN)
'*              : ByVal vDBResult      : DBResultオブジェクト(IN)
'*  備考        : 
'*  更新履歴    : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規作成 by 吉村
'*              : Rev 23.2.15  V2A9-458 請求システムID発行・紐付け機能の開発（s-1203） by 吉村
'************************************************************************
    Dim xobjConn
    Dim xobjCommand
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xIdx
    
On Error Resume Next
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [L_エラー情報F] "
    xSql = xSql & "([発生日時]"
    xSql = xSql & ",[エラー区分]"
    xSql = xSql & ",[エラーコード]"
    xSql = xSql & ",[エラー詳細]"
    xSql = xSql & ",[エラーソース]"
    xSql = xSql & ",[発生個所]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[ログオン企業CD]"
    xSql = xSql & ",[ログオンユーザID]"
    xSql = xSql & ",[ログオン利用者区分]"
    xSql = xSql & ",[管理者ユーザID]"
    xSql = xSql & ",[クライアントIP]"
    xSql = xSql & ",[SESSIONID]"
    xSql = xSql & ",[プログラムID]"
    xSql = xSql & ",[利用者区分]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ") VALUES "
    xSql = xSql & "(?"
    Call xParameterList.AddVarchar(cfFormatDateTime(Now), 19)                       '発生日時, varchar(19)
    xSql = xSql & ",2"                                                              'エラー区分, numeric(1,0)
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(apErrNumber_Param, 10, 0)                        'エラーコード, numeric(10,0)
    xSql = xSql & ",?"
    Dim xErrDescription
    Select Case vDBResult.DetailCode
    Case SQL_NG_TIMEOUT
        xErrDescription = "（タイムアウト秒数：" & objConn.CommandTimeout & "）"
        xErrDescription = Left(apErrDescription_Param, 200 - Len(xErrDescription)) & xErrDescription
    Case Else
        xErrDescription = Left(apErrDescription_Param, 200)
    End Select
    Call xParameterList.AddVarchar(xErrDescription, 200)                            'エラー詳細, varchar(200)
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(Left(apErrSource_Param, 100), 100)               'エラーソース, varchar(100)
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(Left(vPlaceName, 100), 100)                      '発生個所, varchar(100)
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(cfGetServerName(), 20)                           'サーバー名, varchar(20)
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(cfNullToDefault(Session("ComCD"), 0), 8, 0)      'ログオン企業CD, numeric(8,0)
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(CStr(Session("LogonID")), 8)                     'ログオンユーザID, varchar(8)
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(cfNullToDefault(Session("ComType"), 0), 1, 0)    'ログオン利用者区分, numeric(1,0)
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(CStr(Session("Admin_LogonID")), 8)               '管理者ユーザID, varchar(8)
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(Request.ServerVariables("REMOTE_ADDR"), 20)      'クライアントIP, varchar(20)
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)                           'SESSIONID, varchar(20)
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(Left(CStr(Session("PROCID")), 8), 8)             'プログラムID, varchar(8)
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(cfNullToDefault(Session("WK_ComType"), 0), 1, 0) '利用者区分, numeric(1,0)
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(cfNullToDefault(Session("WK_ComCD"), 0), 8, 0)   '企業CD, numeric(8,0)
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(cfNullToDefault(Session("WK_BrcCD"), 0), 8, 0)   '店舗CD, numeric(8,0)
    xSql = xSql & ")"
    If err <> 0 Then
        Call csWriteErrorLog(vPlaceName, "SQL構築エラー : " & Err.Description)
        Exit Sub
    End If
    
    Set xobjConn = CreateObject("ADODB.Connection")
    xobjConn.Provider = "SQLOLEDB"
    xobjConn.ConnectionString = DB_CONNECTSTRING_MSSQL
    xobjConn.Open
    If err <> 0 Then
        Call csWriteErrorLog(vPlaceName, "DB接続エラー : " & Err.Description)
        Exit Sub
    End If
    Set xobjCommand = CreateObject("ADODB.Command")
    Set xobjCommand.activeconnection = xobjConn
    xobjCommand.CommandText = xSql
    xobjCommand.CommandType = 1
    xobjCommand.Prepared = True
    For xIdx = 0 To xParameterList.Count - 1
        xobjCommand.Parameters.Append xParameterList.CreateParameter(xobjCommand, xIdx)
    Next
    
    'SQL実行
    Call xobjCommand.Execute(xRcdCount)
    If err <> 0 Then
        Call csWriteSqlErrorLog(vPlaceName, xSql, xParameterList)
    Else
        Call csWriteSqlDebugLog(vPlaceName, xSql, xParameterList)
    End If
    Set xobjCommand = Nothing
    xobjConn.Close
    Set xobjConn = Nothing
End Sub



'******
'*----- ＤＢアクセス周り向けに使いやすくしたログ出力関数
'******

Sub csWriteSqlErrorLog(ByVal vPlaceName, ByVal vSql, ByVal vParameterList)
'************************************************************************
'*  関数名      : Sub csWriteSqlErrorLog
'*  機能概要    : SQL文字列の"Error"エラーログ出力処理（簡易版）
'*  引数        : ByVal vPlaceName     : ログ出力箇所（"関数名(aspファイル名)"）(IN)
'*              : ByVal vSql           : SQL(IN)
'*              : ByVal vParameterList : ParameterListオブジェクト(IN)
'*  備考        : strErrorTypeは"Error"固定
'*              : LogNameはagstrLogName固定
'*  更新履歴    : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規作成 by 吉村
'************************************************************************
    apErrNumber_Param      = Err.Number
    apErrDescription_Param = Err.Description
    apErrSource_Param      = Err.Source
    Call csWriteSqlLog(apErrNumber_Param, apErrDescription_Param, vPlaceName, vSql, vParameterList, "Error")
End Sub

Sub csWriteSqlDebugLog(ByVal vPlaceName, ByVal vSql, ByVal vParameterList)
'************************************************************************
'*  関数名      : Sub csWriteSqlDebugLog
'*  機能概要    : SQL文字列の"Debug"エラーログ出力処理（簡易版）
'*  引数        : ByVal vPlaceName     : ログ出力箇所（"関数名(aspファイル名)"）(IN)
'*              : ByVal vSql           : SQL(IN)
'*              : ByVal vParameterList : ParameterListオブジェクト(IN)
'*  備考        : strErrorTypeは"Debug"固定
'*              : LogNameはagstrLogName固定
'*              : agblnDebugModeによる出力判定あり
'*  更新履歴    : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規作成 by 吉村
'************************************************************************
    If Not(agblnDebugMode) Then
        Exit Sub
    End If
    apErrNumber_Param      = Err.Number
    apErrDescription_Param = Err.Description
    apErrSource_Param      = Err.Source
    Call csWriteSqlLog(apErrNumber_Param, apErrDescription_Param, vPlaceName, vSql, vParameterList, "Debug")
End Sub

Sub csWriteSqlLog(ByVal vErrCode, ByVal vErrDetail, ByVal vPlaceName, ByVal vSql, ByVal vParameterList, ByVal vstrErrorType)
'************************************************************************
'*  関数名      : Sub csWriteSqlLog
'*  機能概要    : SQL文字列のログ出力処理
'*  引数        : ByVal vErrCode       : エラーコード(IN)
'*              : ByVal vErrDetail     : エラー詳細情報(IN)
'*              : ByVal vPlaceName     : ログ出力箇所（"関数名(aspファイル名)"）(IN)
'*              : ByVal vSql           : SQL(IN)
'*              : ByVal vParameterList : ParameterListオブジェクト(IN)
'*              : ByVal vstrErrorType  : "Error"ｴﾗｰ;"Debug"ﾃﾞﾊﾞｯｸﾞ(IN)
'*  備考        : LogNameはagstrLogName固定
'*              : csOutputLogTxtはfood/common/putlog.aspの関数
'*  更新履歴    : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規作成 by 吉村
'*              : Rev 16.1.12  OPTION(RECOMPILE)句の付与処理を追加 by 吉村
'*              : Rev 16.2.2   RecompileOption追加対応 by 吉村
'************************************************************************
    Dim xRecompileOption
    Dim xSql
    Dim xPos
    Dim xIdx
    xSql = cfAddSqlToOptionRecompile(vSql, vParameterList)
    If Not(vParameterList Is Nothing) Then
        If vParameterList.Count > 0 Then
            For xIdx = 0 To vParameterList.Count - 1
                xPos = InStr(xSql, "?")
                If xPos = 0 Then
                    Exit For
                End If
                xSql = Left(xSql, xPos - 1) & vParameterList.GetValue(xIdx) & Mid(xSql, xPos + 1)
            Next
        End If
        If vParameterList.CommandTimeout > 0 Then
            Call csOutputLogTxt(vErrCode, vPlaceName & ":" & vErrDetail & "【Timeout】" & vParameterList.CommandTimeout & "【SQL】" & xSql, vstrErrorType, agstrLogName)
        Else
            Call csOutputLogTxt(vErrCode, vPlaceName & ":" & vErrDetail & "【SQL】" & xSql, vstrErrorType, agstrLogName)
        End If
    Else
        Call csOutputLogTxt(vErrCode, vPlaceName & ":" & vErrDetail & "【SQL】" & xSql, vstrErrorType, agstrLogName)
    End If
End Sub
%>
