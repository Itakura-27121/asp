<!-- Rev 16.12.19 vbs_vbscript_sub.asp -->
<%
'************************************************************************
'*  モジュール名    : vbScript汎用関数（任意追加機能）
'*  機能概要        : 
'*  備考            : 他のvbs_vbscript_***.aspに属さない関数を実装
'*                  : 主に、特定の機能のみでしか使用しない関数
'*  更新履歴        : Rev 14.7.9   vbs_vbscript.aspのRev 14.6.11から分離 by 吉村
'*                  : Rev 15.6.22  デバイス判定対応 by 樋野
'*                  : Rev 15.8.24  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*                  : Rev 15.9.18  関数名を変更 cfConvertDecimalToSexagesimal、cfConvertDecimalToSexagesimalSql by 佐藤
'*                  : Rev 15.11.9  計算方法を修正 cfGetMonthWeekNumber by 森川
'*                  : Rev 16.1.12  ブラウザ制限変更(IE8以下不可) by tamura
'*                  : Rev 16.5.27  端数の計算結果が60となる場合の不具合修正 cfConvertDecimalToSexagesimal、cfConvertDecimalToSexagesimalSql by 森川
'*                  : Rev 16.12.19 以下の関数を追加（※ファイルアップロードは利用画面が限られるのでcoreでなくsubに追加） by 吉村
'*                  :     ○ファイルアップロード部品
'*                  :       ・cfInsertUploadFile
'*                  :       ・cfDeleteUploadFile
'************************************************************************

'******
'*----- 新システム向けいろいろ
'******

Function cfUseDescrioption(ByVal vstrId)
'************************************************************************
'*  関数名      : Function cfUseDescrioption
'*  機能概要    : 項目説明レイヤの使用判定関数
'*  引数        : ByVal vstrId      : ID(IN)
'*  戻り値      : 使用する場合True
'*  備考        : 2014.7.7より不要
'*  更新履歴    : Rev 13.10.31 新規作成 by 吉村
'************************************************************************
    On Error Resume Next
    
    cfUseDescrioption = False
    
    If apDescriptionAll Then
        cfUseDescrioption = True
    Else
        If apDescriptionIdList Is Nothing Then
            cfUseDescrioption = False
        Else
            If apDescriptionIdList(vstrId) = 1 Then
                cfUseDescrioption = True
            End If
        End If
    End If
End Function



'******
'*----- ファイルアップロード部品
'******

Function cfInsertUploadFile(ByVal vstrProgramId, ByVal vstrWorkFolder, ByVal vstrFileName, ByRef rstrFileId, ByRef rstrFilePath)
'************************************************************************
'*  関数名      : Function cfInsertUploadFile
'*  機能概要    : アップロードファイルの登録処理（ファイルサーバへの配置）
'*  引数        : ByVal vstrProgramId  : プログラムID(IN)
'*              : ByVal vstrWorkFolder : 仮アップロードの作業フォルダ(IN)
'*              : ByVal vstrFileName   : 仮アップロードのファイル名(IN)
'*              : ByRef rstrFileId     : アップロードファイルID(OUT)
'*              : ByRef rstrFilePath   : アップロードファイルパス(OUT)
'*  戻り値      : G_CON_RESULT_CODE_SUCCESSFUL        : 成功(ファイルサーバへの配置成功)
'*              : G_CON_RESULT_CODE_NO_DATA           : 異常終了(指定ファイルなし)
'*              : G_CON_RESULT_CODE_NG_RETRY_POSSIBLE : 異常終了(タイムアウト)
'*              : G_CON_RESULT_CODE_NG                : 異常終了(その他のエラー)
'*  備考        : 事前にDB接続を行うこと
'*  更新履歴    : Rev 16.12.19 新規追加 by 吉村
'************************************************************************
    Dim xstrFilePath     '仮アップロードのファイルパス
    Dim xstrDestPath     '配置先フォルダパス（ファイルサーバパス）
    Dim xstrFileName     'オリジナルファイル名
    Dim xstrExtension    '拡張子
    Dim objFSO
    Dim objFile
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    cfInsertUploadFile = G_CON_RESULT_CODE_NG
    
    If IsNull(vstrProgramId) Or vstrProgramId = "" Then
        Exit Function
    End If
    
    If IsNull(vstrWorkFolder) Or vstrWorkFolder = "" Then
        Exit Function
    End If
    
    If IsNull(vstrFileName) Or vstrFileName = "" Then
        Exit Function
    End If
    
On Error Resume Next
    
    Set objFSO  = Server.CreateObject("Scripting.FileSystemObject")
    
    'ファイル存在チェック
    xstrFilePath = Server.MapPath(LOAD_MAPPATH & "/tmpfile") & "\" & vstrWorkFolder & "\" & vstrFileName
    Call csWriteDebugLog("cfInsertUploadFile(vbs_vbscript_sub.asp)", "xstrFilePath=" & xstrFilePath)
    If Not(objFSO.FileExists(xstrFilePath)) Then
        cfInsertUploadFile = G_CON_RESULT_CODE_NO_DATA
        Set objFSO = Nothing
        Exit Function
    End If
    
    '配置先フォルダパス取得
    xstrDestPath = G_CON_FILE_UPLOAD_FOLDER & "\" & vstrProgramId
    If Not(objFSO.FolderExists(xstrDestPath)) Then
        objFSO.CreateFolder(xstrDestPath)
    End If
    If err <> 0 Then
        Call csWriteErrorLog("cfInsertUploadFile(vbs_vbscript_sub.asp)", "作業フォルダ作成失敗:" & xstrDestPath & ":" & err.Description)
        Set objFSO = Nothing
        Exit Function
    End If
    
    'ファイルオブジェクト取得
    Set objFile = objFSO.GetFile(xstrFilePath)
    xstrFileName = Mid(objFile.Name, 11) '"tmp_99999_(オリジナルファイル名)"のため11文字目から取得
    xstrExtension = ""
    If InstrRev(xstrFileName, ".") <> 0 Then
        If xstrFileName <> Mid(xstrFileName, InstrRev(xstrFileName, ".")) Then
            xstrExtension = "." & Mid(xstrFileName, InstrRev(xstrFileName, ".") + 1)
        End If
    End If
    Set objFile = Nothing
    
On Error Goto 0
    
    Set xParameterList = New ParameterList
    'SQL文(レコード登録 兼 採番処理)
    xSql = ""
    xSql = xSql & "INSERT INTO [M_アップロードファイル管理] "
    xSql = xSql & "([ファイル名]"
    xSql = xSql & ",[アップロード日時]"
    xSql = xSql & ",[アップロードユーザ企業CD]"
    xSql = xSql & ",[アップロードユーザID]"
    xSql = xSql & ",[プログラムID]"
    xSql = xSql & ",[ﾕｰｻﾞID]"
    xSql = xSql & ",[更新日付]"
    xSql = xSql & ")"
    xSql = xSql & " VALUES"
    xSql = xSql & "(?"
    Call xParameterList.AddVarchar(xstrFileName, 100)           'ファイル名:Varchar(100)
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)         'アップロード日時:Varchar(19)
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)   'アップロードユーザ企業CD:Numeric(8, 0)
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(Session("LogonId"), 8)       'アップロードユーザID:Varchar(8)
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(vstrProgramId, 8)            'プログラムID:Varchar(8)
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(Session("LogonId"), 8)       'ﾕｰｻﾞID:Varchar(8)
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)         '更新日付:Varchar(19)
    xSql = xSql & ")"
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "cfInsertUploadFile(vbs_vbscript_sub.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Set objFSO = Nothing
        If xDBResult.IsSystemRetryPossible() Then
            cfInsertUploadFile = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            cfInsertUploadFile = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select
    xParameterList.Clear()
    
    'SQL文(IDの取得)
    xSql = "SELECT @@IDENTITY FROM [M_アップロードファイル管理]"
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "cfInsertUploadFile(vbs_vbscript_sub.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rstrFileId = CStr(xDBResult.FirstData)
    Case Else
        'SQL_NG & SQL_DATA_NONE
        Set xParameterList = Nothing
        Set objFSO = Nothing
        If xDBResult.IsSystemRetryPossible() Then
            cfInsertUploadFile = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            cfInsertUploadFile = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select
    xParameterList.Clear()
    
    'アップロードファイルパス名生成
    rstrFilePath = xstrDestPath & "\" & Right("00000000000000000000000000000000" & rstrFileId, 32) & xstrExtension
    
    'SQL文(ファイルパスの登録)
    xSql = ""
    xSql = xSql & "UPDATE [M_アップロードファイル管理]"
    xSql = xSql & " SET [ファイルパス] = ?"
    xSql = xSql & " WHERE [ファイルID] = ?"
    Call xParameterList.AddVarchar(rstrFilePath, 300)  'ファイルパス:Varchar(300)
    Call xParameterList.AddNumeric(rstrFileId, 32, 0)  'ファイルID:Numeric(32, 0)
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "cfInsertUploadFile(vbs_vbscript_sub.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Set objFSO = Nothing
        If xDBResult.IsSystemRetryPossible() Then
            cfInsertUploadFile = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            cfInsertUploadFile = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    
On Error Resume Next
    
    'ファイル移動処理
    Call csWriteDebugLog("cfInsertUploadFile(vbs_vbscript_sub.asp)", "objFso.MoveFile(""" & xstrFilePath & """, """ & rstrFilePath & """)")
    Call objFso.MoveFile(xstrFilePath, rstrFilePath)
    If err <> 0 Then
        cfInsertUploadFile = G_CON_RESULT_CODE_NG
        Call csWriteErrorLog("cfInsertUploadFile(vbs_vbscript_sub.asp)", "ファイル移動失敗:" & rstrFilePath & ":" & err.Description)
        Set objFSO = Nothing
        
        Set xParameterList = New ParameterList
        'SQL文(レコードの削除)
        xSql = ""
        xSql = xSql & "DELETE FROM [M_アップロードファイル管理]"
        xSql = xSql & " WHERE [ファイルID] = ?"
        Call xParameterList.AddNumeric(rstrFileId, 32, 0)  'ファイルID:Numeric(32, 0)
        'DELETE実行
        Set xDBResult = cfExecuteSql(xSql, xParameterList, "cfInsertUploadFile(vbs_vbscript_sub.asp)")
        Set xParameterList = Nothing
        rstrFileId = ""
        rstrFilePath = ""
        Exit Function
    End If
    Set objFSO = Nothing
    
    cfInsertUploadFile = G_CON_RESULT_CODE_SUCCESSFUL
    
End Function

Function cfLoadUploadedFile(ByVal vstrWorkCreateDate, ByVal vstrFileId, ByRef rstrFileName, ByRef rstrFileSize, ByRef rstrReferUrl)
'************************************************************************
'*  関数名      : Function cfLoadUploadedFile
'*  機能概要    : アップロード済みファイルのローカルへの読み込み（ファイルサーバからのコピー）
'*  引数        : ByVal vstrWorkCreateDate  : ワーク作成日時(IN)
'*              : ByVal vstrFileId          : ファイルID(IN)
'*              : ByRef rstrFileName        : ファイル名(OUT)
'*              : ByRef rstrFileSize        : ファイルサイズ(OUT)
'*              : ByRef rstrReferUrl        : 参照用URL(OUT)
'*  戻り値      : G_CON_RESULT_CODE_SUCCESSFUL        : 成功(ローカルへの配置成功)
'*              : G_CON_RESULT_CODE_NO_DATA           : 対象無し
'*              : G_CON_RESULT_CODE_NG_RETRY_POSSIBLE : 異常終了(タイムアウト)
'*              : G_CON_RESULT_CODE_NG                : 異常終了(その他のエラー)
'*  備考        : 事前にDB接続を行うこと
'*  更新履歴    : Rev 17.1.6   新規追加 by 吉村
'************************************************************************
    Dim xstrWorkDir      '作業フォルダ名
    Dim xstrWorkPath     '作業フォルダパス
    Dim xstrFileName     '作業ファイル名
    Dim objFSO
    Dim objFile
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xSource
    Dim xDest
    
    cfLoadUploadedFile = G_CON_RESULT_CODE_NG
    
    Set xParameterList = New ParameterList
    'SQL文(ファイル情報取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [ファイルパス]"
    xSql = xSql & ",[ファイル名]"
    xSql = xSql & " FROM [M_アップロードファイル管理] WITH(NOLOCK)"
    xSql = xSql & " WHERE [ファイルID] = ?"
    Call xParameterList.AddNumeric(vstrFileId, 32, 0)  'ファイルID:Numeric(32, 0)
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "cfLoadUploadedFile(vbs_vbscript_sub.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        cfLoadUploadedFile = G_CON_RESULT_CODE_NO_DATA
        Call csOutputSqlLogError_Param("cfLoadUploadedFile(vbs_vbscript_sub.asp):対象無し", xSql, xParameterList)
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            cfLoadUploadedFile = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            cfLoadUploadedFile = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = New ParameterList
    
    '作業フォルダパス取得（『/tmpfile/ワーク作成日時_SessionID』。）
    xstrWorkPath = cfGetUploadWorkPath(vstrWorkCreateDate, xstrWorkDir)
On Error Resume Next
    '作業フォルダ作成
    Set objFSO  = Server.CreateObject("Scripting.FileSystemObject")
    If Not(objFSO.FolderExists(xstrWorkPath)) Then
        objFSO.CreateFolder(xstrWorkPath)
    End If
    
    Set objFile = objFSO.GetFile(xDBResult.RecordTbl(0, 0))
    xstrFileName = objFile.Name
    Set objFile = Nothing
    If objFSO.FileExists(xstrWorkPath & xstrFileName) Then
        '既に存在する場合コピー済みとみなす
    Else
        'ファイルコピー処理
        xSource = xDBResult.RecordTbl(0, 0)
        xDest = xstrWorkPath
        Call objFso.CopyFile(xSource, xDest, True)
        If err <> 0 Then
            cfLoadUploadedFile = G_CON_RESULT_CODE_NG
            Call csWriteErrorLog("cfLoadUploadedFile(vbs_vbscript_sub.asp)", "ファイルコピー失敗:" & xSource & " -> " & xDest & ":" & err.Description)
            Set objFSO = Nothing
            Exit Function
        End If
    End If
    Set objFile = objFSO.GetFile(xstrWorkPath & xstrFileName)
    rstrFileName = xDBResult.RecordTbl(1, 0)
    rstrFileSize = objFile.Size
    rstrReferUrl = cfGetUploadWorkReferUrl(xstrWorkDir, xstrFileName)
    Set objFile = Nothing
    Set objFSO = Nothing
On Error GoTo 0
    
    cfLoadUploadedFile = G_CON_RESULT_CODE_SUCCESSFUL
    
End Function

Function cfDeleteUploadFile(ByVal vstrFileId, ByVal vstrFilePath)
'************************************************************************
'*  関数名      : Function cfDeleteUploadFile
'*  機能概要    : アップロードファイルの削除処理（ファイルサーバからの削除）
'*  引数        : ByVal vstrFileId     : アップロードファイルID(IN)
'*              : ByVal vstrFilePath   : アップロードファイルパス(IN)
'*              : ※引数二つはどちらかが必須・両方指定がある場合IDが優先
'*  戻り値      : G_CON_RESULT_CODE_SUCCESSFUL        : 成功(ファイルサーバからの削除成功)
'*              : G_CON_RESULT_CODE_NO_DATA           : 対象無し
'*              : G_CON_RESULT_CODE_NG_RETRY_POSSIBLE : 異常終了(タイムアウト)
'*              : G_CON_RESULT_CODE_NG                : 異常終了(その他のエラー)
'*  備考        : 事前にDB接続を行うこと
'*  更新履歴    : Rev 16.12.19 新規追加 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim objFSO
    
    cfDeleteUploadFile = G_CON_RESULT_CODE_NG
    
    If (IsNull(vstrFileId) Or vstrFileId = "") And (IsNull(vstrFilePath) Or vstrFilePath = "") Then
        Exit Function
    End If
    
    Set xParameterList = New ParameterList
    'SQL文(ファイル情報取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [ファイルID]"
    xSql = xSql & ",[ファイルパス]"
    xSql = xSql & " FROM [M_アップロードファイル管理] WITH(NOLOCK)"
    If Not (IsNull(vstrFileId) Or vstrFileId = "") Then
        xSql = xSql & " WHERE [ファイルID] = ?"
        Call xParameterList.AddNumeric(vstrFileId, 32, 0)  'ファイルID:Numeric(32, 0)
    Else
        xSql = xSql & " WHERE [ファイルパス] = ?"
        Call xParameterList.AddVarchar(vstrFilePath, 300)  'ファイルパス:Varchar(300)
    End If
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "cfDeleteUploadFile(vbs_vbscript_sub.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        cfDeleteUploadFile = G_CON_RESULT_CODE_NO_DATA
        Call csWriteDebugLog("cfDeleteUploadFile(vbs_vbscript_sub.asp)", "対象無し:" & vstrFileId & ":" & vstrFilePath)
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            cfDeleteUploadFile = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            cfDeleteUploadFile = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
On Error Resume Next
    
    'ファイル削除処理
    Set objFSO  = Server.CreateObject("Scripting.FileSystemObject")
    Call csWriteDebugLog("cfDeleteUploadFile(vbs_vbscript_sub.asp)", "objFso.DeleteFile(""" & xDBResult.RecordTbl(1, 0) & """, True)")
    Call objFso.DeleteFile(xDBResult.RecordTbl(1, 0), True)
    If err <> 0 Then
        cfDeleteUploadFile = G_CON_RESULT_CODE_NG
        Call csWriteErrorLog("cfDeleteUploadFile(vbs_vbscript_sub.asp)", "ファイル削除失敗:" & xDBResult.RecordTbl(1, 0) & ":" & err.Description)
        Set objFSO = Nothing
        Set xParameterList = Nothing
        Exit Function
    End If
    Set objFSO = Nothing
    
    
    'SQL文(レコードの削除)
    xSql = ""
    xSql = xSql & "DELETE FROM [M_アップロードファイル管理]"
    xSql = xSql & " WHERE [ファイルID] = ?"
    Call xParameterList.AddNumeric(xDBResult.RecordTbl(0, 0), 32, 0)  'ファイルID:Numeric(32, 0)
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "cfDeleteUploadFile(vbs_vbscript_sub.asp)")
    Set xParameterList = Nothing
    
    cfDeleteUploadFile = G_CON_RESULT_CODE_SUCCESSFUL
    
End Function

Function cfGetUploadWorkPath(ByVal vstrWorkCreateDate, ByRef rstrWorkFolder)
'************************************************************************
'*  関数名      : Function cfGetUploadWorkPath
'*  機能概要    : 作業フォルダパス取得
'*  引数        : ByVal vstrWorkCreateDate  : ワーク作成日時(IN)
'*              : ByRef rstrWorkFolder      : 仮アップロードの作業フォルダ(OUT)
'*  戻り値      : 作業フォルダパス
'*  備考        : 
'*  更新履歴    : Rev 17.1.6   新規追加 by 吉村
'************************************************************************
    '作業フォルダパス取得（『/tmpfile/ワーク作成日時_SessionID』）
    
    rstrWorkFolder = vstrWorkCreateDate & "_" & Session.SessionID
    rstrWorkFolder = Replace(rstrWorkFolder, "/", "")
    rstrWorkFolder = Replace(rstrWorkFolder, " ", "")
    rstrWorkFolder = Replace(rstrWorkFolder, ":", "")
    rstrWorkFolder = Replace(rstrWorkFolder, "\", "")
    rstrWorkFolder = Replace(rstrWorkFolder, "*", "")
    rstrWorkFolder = Replace(rstrWorkFolder, "?", "")
    rstrWorkFolder = Replace(rstrWorkFolder, """", "")
    rstrWorkFolder = Replace(rstrWorkFolder, "<", "")
    rstrWorkFolder = Replace(rstrWorkFolder, ">", "")
    rstrWorkFolder = Replace(rstrWorkFolder, "|", "")
    
    cfGetUploadWorkPath = Server.MapPath(LOAD_MAPPATH & "/tmpfile") & "\" & rstrWorkFolder & "\"
End Function

Function cfGetUploadWorkReferUrl(ByVal vstrWorkFolder, ByVal vstrFileName)
'************************************************************************
'*  関数名      : Function cfGetUploadWorkReferUrl
'*  機能概要    : 作業フォルダの参照用URL取得
'*  引数        : ByVal vstrWorkFolder : 仮アップロードの作業フォルダ(OUT)
'*              : ByVal vstrFileName   : ファイル名(OUT)
'*  戻り値      : 作業フォルダの参照用URL
'*  備考        : 
'*  更新履歴    : Rev 17.1.6   新規追加 by 吉村
'************************************************************************
    cfGetUploadWorkReferUrl = LOAD_MAPPATH & "/tmpfile/" & vstrWorkFolder & "/" & vstrFileName
End Function


'******
'*----- パラメータ化クエリ対応関数群
'******

Function cfMkSearchTbl_Param(ByVal vSql, ByVal vParameterList, ByRef vPageHoukou, ByVal vMax, ByRef rRcdNumber, ByRef rRcdCount, ByRef rResultTbl(), _
                             ByVal vPlaceName, ByVal vstrLogName, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfMkSearchTbl_Param
'*  機能概要    : SQL検索結果をページ制御あり配列変数に格納（パラメータ化クエリ対応版）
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
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE ﾃﾞｰﾀ無し
'*              : SQL_DATA_DEL  ﾃﾞｰﾀ無し(他ユーザにより削除等)
'*              : BUTTON_NONE 成功(ボタン表示無し)
'*              : BUTTON_NEXT 成功(次ページボタン要)
'*              : BUTTON_BACK 成功(戻ページボタン要)
'*              : BUTTON_BOTH 成功(次戻ページボタン要)
'*  備考        : ★★★★★ 今後使用禁止 ★★★★★
'*              : vbs_vbscript_core_database.aspの「cfSelectPageData_CPT」に差し替えること。
'*              : 事前にDB接続を行うこと
'*              : 使用割合低下
'*              : ★★★★★ 今後使用禁止 ★★★★★
'*  更新履歴    : Rev 13.5.28  新規作成 by 吉村
'*              : Rev 13.6.14  パラメータリストをParameterListオブジェクトに変更 by 吉村
'*              : Rev 13.6.17  引数「ByVal vPlaceName, ByVal vstrLogName, ByVal vblnLogFlg」を追加 by 吉村
'*              : Rev 13.7.25  エラー情報をグローバル変数に保持するように修正 by 吉村
'************************************************************************
    Dim objCommand
    Dim xColCount
    Dim xRow
    Dim xIdx
    
    cfMkSearchTbl_Param = SQL_NG
    
    Erase rResultTbl
    
On Error Resume Next
    
    Set objCommand = cfGetADODBCommand_Param(vSql, vParameterList, vPlaceName, vstrLogName, vblnLogFlg)
    
    'SQL発行
    Set objRS = objCommand.Execute
    
    apErrNumber_Param      = Err.Number
    apErrDescription_Param = Err.Description
    apErrSource_Param      = Err.Source
    If apErrNumber_Param<>0 Then
        'DBアクセスエラー
        cfMkSearchTbl_Param = SQL_NG
        Call csOutputSqlLog_Param(apErrNumber_Param, apErrDescription_Param, vPlaceName, vSql, vParameterList, "Error", vstrLogName, True)
        Exit Function
    End If
    
    If objRS.EOF Then
        'データ無し
        cfMkSearchTbl_Param = SQL_DATA_NONE
        rRcdCount = 0
    Else
        rRcdCount = objRS.RecordCount
        
        '現在のレコードナンバー設定
        Select Case CInt(vPageHoukou)
        Case 0      '検索初回時
            rRcdNumber = 0
        Case 1      '次ページボタン押下検索
            rRcdNumber = CLng(rRcdNumber) + CLng(vMax)
        Case Else   '戻ページ押下検索
            rRcdNumber = CLng(rRcdNumber) - CLng(vMax)
        End Select
        
        '指定レコードまで移動
        objRS.Move rRcdNumber
        
        '他ユーザからの削除チェック
        If (objRS.EOF = true) or (objRS.BOF = true) Then
            If CInt(vPageHoukou) = 1 Then
                '次ページボタン押下時にデータが1件も無い時
                objRS.Close
                '一つ前のレコードナンバーでデータ取得
                cfMkSearchTbl_Param = cfMkSearchTbl_Param(vSql, vParameterList, 2, vMax, rRcdNumber, rRcdCount, rResultTbl, vPlaceName, vstrLogName, vblnLogFlg)
                Exit Function
            Else
                cfMkSearchTbl_Param = SQL_DATA_DEL
            End If
        Else
            If rRcdNumber = 0 Then
                cfMkSearchTbl_Param = BUTTON_NEXT
            Else
                cfMkSearchTbl_Param = BUTTON_BOTH
            End If
            
            '配列にデータを格納
            rRcdCount = rRcdNumber
            xColCount = objRS.Fields.Count - 1  '結果格納配列の列数設定
            For xRow = 0 To vMax - 1
                Redim Preserve rResultTbl(xColCount,xRow)
                For xIdx = 0 to xColCount
                    rResultTbl(xIdx, xRow) = objRS(xIdx)
                Next
                rRcdCount = rRcdCount + 1
                objRS.MoveNext
                If objRS.EOF Then
                    If rRcdNumber = 0 Then
                        '検索初回時の設定
                        cfMkSearchTbl_Param = BUTTON_NONE
                    Else
                        cfMkSearchTbl_Param = BUTTON_BACK
                    End If
                    Exit For
                End If
            Next
            Do Until objRS.EOF
                objRS.MoveNext 
                rRcdCount = rRcdCount + 1
            Loop
        End If
    End If
    
    apErrNumber_Param      = Err.Number
    apErrDescription_Param = Err.Description
    apErrSource_Param      = Err.Source
    If apErrNumber_Param<>0 Then
        cfMkSearchTbl_Param = SQL_NG
        Call csOutputSqlLog_Param(apErrNumber_Param, apErrDescription_Param, vPlaceName, vSql, vParameterList, "Error", vstrLogName, True)
    End If
    
    objRS.Close
    
    Set objCommand = Nothing
    
End Function

Function cfMkSearchTblWithKeyIdx_Param(ByVal vSql, ByVal vParameterList, ByRef vPageHoukou, ByRef vKeyIdx, ByVal vMax, ByRef rRcdNumber, ByRef rRcdCount, ByRef rResultTbl(), _
                                       ByVal vPlaceName, ByVal vstrLogName, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfMkSearchTblWithKeyIdx_Param
'*  機能概要    : cfMkSearchTbl_Paramのカスタム改変版。vKeyIdxのレコード値が変化したときだけ、行が進むものと扱う。
'*  引数        : ByVal vSql           : SQL文(IN)
'*              : ByVal vParameterList : ParameterListオブジェクト(IN)
'*              : ByVal vPageHoukou    : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : ByVal vKeyIdx        : キー項目のINDEX(IN)
'*              : ByVal vMax           : 1ページ最大表示件数(IN)
'*              : ByRef rRcdNumber     : 検索開始レコード位置(IN/OUT)
'*              : ByRef rRcdCount      : 検索結果レコード数(OUT)
'*              : ByRef rResultTbl     : 結果が格納される配列(OUT)
'*              : ByVal vPlaceName     : ログ出力箇所（"関数名(aspファイル名)"）(IN)
'*              : ByVal vstrLogName    : LogName(IN)
'*              : ByVal vblnLogFlg     : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE ﾃﾞｰﾀ無し
'*              : SQL_DATA_DEL  ﾃﾞｰﾀ無し(他ユーザにより削除等)
'*              : BUTTON_NONE 成功(ボタン表示無し)
'*              : BUTTON_NEXT 成功(次ページボタン要)
'*              : BUTTON_BACK 成功(戻ページボタン要)
'*              : BUTTON_BOTH 成功(次戻ページボタン要)
'*  備考        : ★★★★★ 今後使用禁止 ★★★★★
'*              : SQLを見直し、vbs_vbscript_core_database.aspの「cfSelectPageData_CPT」に差し替えること。
'*              : 事前にDB接続を行うこと
'*              : 使用割合低
'*              : ★★★★★ 今後使用禁止 ★★★★★
'*  更新履歴    : Rev 13.7.11  新規作成 by 吉村
'*              : Rev 13.7.25  エラー情報をグローバル変数に保持するように修正 by 吉村
'************************************************************************
    Dim objCommand
    Dim xColCount
    Dim xKey
    Dim xRow
    Dim xRowIdx
    Dim xColIdx
    
    cfMkSearchTblWithKeyIdx_Param = SQL_NG
    
    Erase rResultTbl
    
On Error Resume Next
    
    Set objCommand = cfGetADODBCommand_Param(vSql, vParameterList, vPlaceName, vstrLogName, vblnLogFlg)
    
    'SQL発行
    Set objRS = objCommand.Execute
    
    apErrNumber_Param      = Err.Number
    apErrDescription_Param = Err.Description
    apErrSource_Param      = Err.Source
    If apErrNumber_Param<>0 Then
        'DBアクセスエラー
        cfMkSearchTblWithKeyIdx_Param = SQL_NG
        Call csOutputSqlLog_Param(apErrNumber_Param, apErrDescription_Param, vPlaceName, vSql, vParameterList, "Error", vstrLogName, True)
        Exit Function
    End If
    
    If objRS.EOF Then
        'データ無し
        cfMkSearchTblWithKeyIdx_Param = SQL_DATA_NONE
        rRcdCount = 0
    Else
        rRcdCount = objRS.RecordCount
        
        '現在のレコードナンバー設定
        Select Case CInt(vPageHoukou)
        Case 0      '検索初回時
            rRcdNumber = 0
        Case 1      '次ページボタン押下検索
            rRcdNumber = CLng(rRcdNumber) + CLng(vMax)
        Case Else   '戻ページ押下検索
            rRcdNumber = CLng(rRcdNumber) - CLng(vMax)
        End Select
        
        If rRcdNumber = 0 Then
            cfMkSearchTblWithKeyIdx_Param = BUTTON_NEXT
        Else
            '指定レコードまで移動
            For xRow = 0 To rRcdNumber - 1
                xKey = CStr(objRS(vKeyIdx))
                Do While xKey = CStr(objRS(vKeyIdx))
                    objRS.MoveNext
                    '他ユーザからの削除チェック
                    If (objRS.EOF = true) or (objRS.BOF = true) Then
                        If CInt(vPageHoukou) = 1 Then
                            '次ページボタン押下時にデータが1件も無い時
                            objRS.Close
                            '一つ前のレコードナンバーでデータ取得
                            cfMkSearchTblWithKeyIdx_Param = cfMkSearchTblWithKeyIdx_Param(vSql, vParameterList, 2, vMax, rRcdNumber, rRcdCount, rResultTbl, vDBcon)
                        Else
                            cfMkSearchTblWithKeyIdx_Param = SQL_DATA_DEL
                            apErrNumber_Param      = Err.Number
                            apErrDescription_Param = Err.Description
                            apErrSource_Param      = Err.Source
                            If apErrNumber_Param<>0 Then
                                cfMkSearchTblWithKeyIdx_Param = SQL_NG
                                Call csOutputSqlLog_Param(apErrNumber_Param, apErrDescription_Param, vPlaceName, vSql, vParameterList, "Error", vstrLogName, True)
                            End If
                            objRS.Close
                        End If
                        Exit Function
                    End If
                Loop
            Next
            cfMkSearchTblWithKeyIdx_Param = BUTTON_BOTH
        End If
        
        '配列にデータを格納
        rRcdCount = rRcdNumber
        xColCount = objRS.Fields.Count - 1  '結果格納配列の列数設定
        xRowIdx = 0
        For xRow = 0 To vMax - 1
            xKey = CStr(objRS(vKeyIdx))
            rRcdCount = rRcdCount + 1
            Do While xKey = CStr(objRS(vKeyIdx))
                Redim Preserve rResultTbl(xColCount,xRowIdx)
                For xColIdx = 0 to xColCount
                    rResultTbl(xColIdx, xRowIdx) = objRS(xColIdx)
                Next
                objRS.MoveNext
                xRowIdx = xRowIdx + 1
                If objRS.EOF Then
                    If rRcdNumber = 0 Then
                        '検索初回時の設定
                        cfMkSearchTblWithKeyIdx_Param = BUTTON_NONE
                    Else
                        cfMkSearchTblWithKeyIdx_Param = BUTTON_BACK
                    End If
                    Exit For
                End If
            Loop
        Next
        If Not objRS.EOF Then
            xKey = CStr(objRS(vKeyIdx))
        End If
        Do Until objRS.EOF
            objRS.MoveNext
            If objRS.EOF Then
                rRcdCount = rRcdCount + 1
            Else
                If xKey <> CStr(objRS(vKeyIdx)) Then
                    rRcdCount = rRcdCount + 1
                    xKey = CStr(objRS(vKeyIdx))
                End If
            End If
        Loop
    End If
    
    apErrNumber_Param      = Err.Number
    apErrDescription_Param = Err.Description
    apErrSource_Param      = Err.Source
    If apErrNumber_Param<>0 Then
        cfMkSearchTblWithKeyIdx_Param = SQL_NG
        Call csOutputSqlLog_Param(apErrNumber_Param, apErrDescription_Param, vPlaceName, vSql, vParameterList, "Error", vstrLogName, True)
    End If
    
    objRS.Close
    
    Set objCommand = Nothing
    
End Function


'******
'*----- パラメータ化クエリ対応ログ出力支援関数群
'******

Sub csOutputSqlLogError(ByVal vPlaceName, ByVal vSql)
'************************************************************************
'*  関数名      : Sub csOutputSqlLogError
'*  機能概要    : SQL文字列出力用エラーログ
'*  引数        : ByVal vPlaceName     : ログ出力箇所（"関数名(aspファイル名)"）(IN)
'*              : ByVal vSql           : SQL(IN)
'*  備考        : strErrorTypeは"Error"固定
'*              : LogNameはSESSION("PROCID")固定
'*  更新履歴    : Rev 13.5.28 新規作成 by 吉村
'************************************************************************
    Call csOutputLogTxt(err.number, vPlaceName & ":" & err.Description & "【SQL】" & vSql, "Error", SESSION("PROCID"))
End Sub

Sub csOutputSqlLogDebug_Param(ByVal vPlaceName, ByVal vSql, ByVal vParameterList, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Sub csOutputSqlLogDebug_Param
'*  機能概要    : SQL文字列出力用デバッグログ
'*  引数        : ByVal vPlaceName     : ログ出力箇所（"関数名(aspファイル名)"）(IN)
'*              : ByVal vSql           : SQL(IN)
'*              : ByVal vParameterList : ParameterListオブジェクト(IN)
'*              : ByVal vblnLogFlg     : ログ出力フラグ(True時のみログ出力)(IN)
'*  備考        : strErrorTypeは"Debug"固定
'*              : LogNameはSESSION("PROCID")固定
'*  更新履歴    : Rev 13.5.28  新規作成 by 吉村
'*              : Rev 13.6.14  パラメータリストをParameterListオブジェクトに変更 by 吉村
'*              : Rev 13.7.25  エラー情報をグローバル変数に保持するように修正 by 吉村
'*              : Rev 13.11.26 LogNameに"_DebugMode"の付与を追加 by 吉村
'************************************************************************
Dim xstrLogName
    If vblnLogFlg Then
        xstrLogName = SESSION("PROCID") & "_DebugMode"
    Else
        xstrLogName = SESSION("PROCID")
    End If
    apErrNumber_Param      = Err.Number
    apErrDescription_Param = Err.Description
    apErrSource_Param      = Err.Source
    Call csOutputSqlLog_Param(apErrNumber_Param, apErrDescription_Param, vPlaceName, vSql, vParameterList, "Debug", xstrLogName, vblnLogFlg)
End Sub

Sub csOutputSqlLogDebug(ByVal vPlaceName, ByVal vSql, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Sub csOutputSqlLogDebug
'*  機能概要    : SQL文字列出力用デバッグログ
'*  引数        : ByVal vPlaceName     : ログ出力箇所（"関数名(aspファイル名)"）(IN)
'*              : ByVal vSql           : SQL(IN)
'*              : ByVal vblnLogFlg     : ログ出力フラグ(True時のみログ出力)(IN)
'*  備考        : strErrorTypeは"Debug"固定
'*              : LogNameはSESSION("PROCID")固定
'*  更新履歴    : Rev 13.5.28 新規作成 by 吉村
'*              : Rev 13.11.26 LogNameに"_DebugMode"の付与を追加 by 吉村
'************************************************************************
Dim xstrLogName
    If vblnLogFlg Then
        xstrLogName = SESSION("PROCID") & "_DebugMode"
        Call csOutputLogTxt(err.number, vPlaceName & ":【SQL】" & vSql, "Debug", xstrLogName)
    End If
End Sub


'******
'*----- Request値をTrim＆型変換して取得する関数群
'******

Function cfRequestToCStr(vName)
'************************************************************************
'*  関数名      : Function cfRequestToCStr
'*  機能概要    : vNameで取得したRequest値をTrim後に禁止文字を除去した文字列で返却する
'*  引数        : vName:Request名
'*  戻り値      : Trim(CStr(Request(vName))) から禁止文字除去
'*  備考        : ★★★★★ 今後使用禁止 ★★★★★
'*              : RequestDataMapを使用すること
'*              : ★★★★★ 今後使用禁止 ★★★★★
'*  更新履歴    : Rev 13.5.28 新規作成 by 吉村
'************************************************************************
Dim xValue
    xValue = Trim(CStr(Request(vName)))
    xValue = Replace(xValue, """", "")
    xValue = Replace(xValue, "'", "")
    cfRequestToCStr = CStr(xValue)
End Function

Function cfRequestToCStrWithBASP(vName, objBASP)
'************************************************************************
'*  関数名      : Function cfRequestToCStrWithBASP
'*  機能概要    : vNameで取得したRequest値をTrim後に禁止文字を除去した文字列で返却する(Ajax日本語対応用)
'*  引数        : vName:Request名
'*              : objBASP:BASP21のオブジェクト
'*  戻り値      : objBASP.Base64(Trim(CStr(Request(vName))), 5) から禁止文字除去
'*  備考        : ★★★★★ 今後使用禁止 ★★★★★
'*              : RequestDataMapを使用すること
'*              : ★★★★★ 今後使用禁止 ★★★★★
'*  更新履歴    : Rev 13.5.28 新規作成 by 吉村
'************************************************************************
Dim xValue
    xValue = objBASP.Base64(Trim(CStr(Request(vName))), 5)
    xValue = Replace(xValue, """", "")
    xValue = Replace(xValue, "'", "")
    cfRequestToCStrWithBASP = CStr(xValue)
End Function

Function cfRequestToCInt(vName, vDefault)
'************************************************************************
'*  関数名      : Function cfRequestToCInt
'*  機能概要    : vNameで取得したRequest値がIsNumeric判定でFalseの場合にvDefaultを返却する
'*  引数        : vName:Request名
'*              : vDefault:デフォルト値
'*  戻り値      : CInt(Trim(CStr(Request(vName))))、またはvDefault
'*  備考        : ★★★★★ 今後使用禁止 ★★★★★
'*              : RequestDataMapを使用すること
'*              : ★★★★★ 今後使用禁止 ★★★★★
'*  更新履歴    : Rev 13.5.28 新規作成 by 吉村
'************************************************************************
Dim xValue
    xValue = Trim(CStr(Request(vName)))
    If IsNumeric(xValue) Then
        cfRequestToCInt = CInt(xValue)
    Else
        cfRequestToCInt = vDefault
    End If
End Function

Function cfRequestToCLng(vName, vDefault)
'************************************************************************
'*  関数名      : Function cfRequestToCLng
'*  機能概要    : vNameで取得したRequest値がIsNumeric判定でFalseの場合にvDefaultを返却する
'*  引数        : vName:Request名
'*              : vDefault:デフォルト値
'*  戻り値      : CLng(Trim(CStr(Request(vName))))、またはvDefault
'*  備考        : ★★★★★ 今後使用禁止 ★★★★★
'*              : RequestDataMapを使用すること
'*              : ★★★★★ 今後使用禁止 ★★★★★
'*  更新履歴    : Rev 13.5.28 新規作成 by 吉村
'************************************************************************
Dim xValue
    xValue = Trim(CStr(Request(vName)))
    If IsNumeric(xValue) Then
        cfRequestToCLng = CLng(xValue)
    Else
        cfRequestToCLng = vDefault
    End If
End Function

Function cfRequestToCCur(vName, vDefault)
'************************************************************************
'*  関数名      : Function cfRequestToCCur
'*  機能概要    : vNameで取得したRequest値がIsNumeric判定でFalseの場合にvDefaultを返却する
'*  引数        : vName:Request名
'*              : vDefault:デフォルト値
'*  戻り値      : CCur(Trim(CStr(Request(vName))))、またはvDefault
'*  備考        : ★★★★★ 今後使用禁止 ★★★★★
'*              : RequestDataMapを使用すること
'*              : ★★★★★ 今後使用禁止 ★★★★★
'*  更新履歴    : Rev 13.5.28 新規作成 by 吉村
'************************************************************************
Dim xValue
    xValue = Trim(CStr(Request(vName)))
    If IsNumeric(xValue) Then
        cfRequestToCCur = CCur(xValue)
    Else
        cfRequestToCCur = vDefault
    End If
End Function


'******
'*----- 変換系関数群
'******

Function cfCommaEditing(ByVal vValue, ByVal vKeta)
'************************************************************************
'*  関数名      : Function cfCommaEditing
'*  機能概要    : カンマ編集処理
'*  引数        : ByRef vValue：編集対象値(IN)
'*              : ByRef vKeta：小数部桁数(0～)(IN)
'*  戻り値      : カンマ編集後の値
'*  備考        : ★★★★★ 今後使用禁止 ★★★★★
'*              : cfFormatCommaNumberを使用すること
'*              : ★★★★★ 今後使用禁止 ★★★★★
'*              : 小数部0埋めは行わない
'*  更新履歴    : Rev 11.10.27 新規作成 by 吉村
'************************************************************************
Dim xIntValue
Dim xStrTmp
Dim xCurTmp
Dim xIntTmp
Dim xPow
Dim xDecTmp
    cfCommaEditing = ""
    
    xStrTmp = CStr(vValue)
    
    If xStrTmp <> "" Then
        xCurTmp = CCur(xStrTmp)
        xIntTmp = Fix(xCurTmp)
        '整数部
        cfCommaEditing = cfChgKingaku(xIntTmp)
        
        xPow = 10^CInt(vKeta)
        '小数部
        xDecTmp = Fix(CCur((xCurTmp * xPow) - (xIntTmp * xPow)))
        If xDecTmp > 0 Then
            cfCommaEditing = cfCommaEditing & "." & CStr(xDecTmp)
        End If
    End If
    
End Function

Function cfBoolToJs(vBool)
'************************************************************************
'*  関数名      : Function cfBoolToJs
'*  機能概要    : Trueを"true"に、Falseを"false"に変換する
'*              : ASPの値をJavaScriptに渡す際に使用できます
'*  引数        : vBool：Bool値
'*  戻り値      : "true"または"false"
'*  備考        :
'*  更新履歴    : Rev 11.5.20  新規作成 by 吉村
'************************************************************************
    cfBoolToJs = cfIIf(vBool, "true", "false")
End Function

Function cfZeroToNull(vNumValue)
'************************************************************************
'*  関数名      : Function cfZeroToNull
'*  機能概要    : ゼロの場合に""を返却する
'*  引数        : vNumValue:比較文字列
'*  戻り値      : 元の値、または""
'*  備考        :
'*  更新履歴    : Rev 11.5.20  新規作成 by 吉村
'*              : Rev 12.1.13  型エラー回避対応 by 吉村
'************************************************************************
Dim xValue
    xValue = cfNullToZero(vNumValue)
    cfZeroToNull = cfIIf(xValue = 0, "", xValue)
End Function

Function cfNullToZero(vValue)
'************************************************************************
'*  関数名      : Function cfNullToZero
'*  機能概要    : vValueがNullまたは""の場合に0を返却する
'*  引数        : vValue:元の値
'*  戻り値      : 元の値、または0
'*  備考        :
'*  更新履歴    : Rev 11.5.20  新規作成 by 吉村
'************************************************************************
    cfNullToZero = cfIIf(IsNull(vValue) Or vValue = "", 0, vValue)
End Function

Function cfCheckNullToDefault(vCheck, vValue, vDefault)
'************************************************************************
'*  関数名      : Function cfCheckNullToDefault
'*  機能概要    : vCheckがNullまたは""の場合にvDefaultを返却する
'*  引数        : vCheck:判定用の値
'*              : vValue:通常時の値
'*              : vDefault:Null時の値
'*  戻り値      : 元の値、またはデフォルト値
'*  備考        :
'*  更新履歴    : Rev 11.5.20  新規作成 by 吉村
'************************************************************************
    cfCheckNullToDefault = cfIIf(IsNull(vCheck) Or vCheck = "", vDefault, vValue)
End Function



'******
'*----- 日時操作向け関数群
'******

Function cfFormatDateTime_NenGatsuHi_HH_MM(ByVal vDate)
'************************************************************************
'*  関数名      : Function cfFormatDateTime_NenGatsuHi_HH_MM
'*  機能概要    : 入力されたDate型オブジェクトを"yyyy年MM月dd日 HH:mm"形式文字列で取得する
'*  引数        : ByVal vDate:Date型オブジェクト(IN)
'*  戻り値      : "yyyy年MM月dd日 HH:mm"
'*  備考        : コンピュータの設定に依存しない
'*  更新履歴    : Rev 14.4.22  新規作成 by 吉村
'************************************************************************
    cfFormatDateTime_NenGatsuHi_HH_MM = DatePart("yyyy",vDate) & "年" & Right("0" & DatePart("m",vDate), 2) & "月" & Right("0" & DatePart("d",vDate), 2) & "日 " & Right("0" & DatePart("h",vDate), 2) & ":" & Right("0" & DatePart("n",vDate), 2)
End Function

Sub csConvertDateToYMD(ByVal vDate, ByRef rYear, ByRef rMonth, ByRef rDay)
'************************************************************************
'*  関数名      : Sub csConvertDateToYMD
'*  機能概要    : 入力された日付（YYYY/MM/DD）を年月日に分割して返却する
'*  引数        : ByVal vDate:日付文字列(IN)
'*              : ByRef rYear:年(OUT)
'*              : ByRef rMonth:月(OUT)
'*              : ByRef rDay:日(OUT)
'*  備考        :
'*  更新履歴    : Rev 11.5.20  新規作成 by 吉村
'************************************************************************
On Error Resume Next
Dim xTemp
    rYear = ""
    rMonth = ""
    rDay = ""
    xTemp = Split(vDate, "/")
    If UBound(xTemp) >= 0 Then
        rYear = xTemp(0)
    End If
    If UBound(xTemp) >= 1 Then
        rMonth = xTemp(1)
    End If
    If UBound(xTemp) >= 2 Then
        rDay = xTemp(2)
    End If
End Sub

Sub csConvertTimeToHM(ByVal vTime, ByRef rHour, ByRef rMinute)
'************************************************************************
'*  関数名      : Sub csConvertTimeToHM
'*  機能概要    : 入力された時刻（HH:MM）を時分に分割して返却する
'*  引数        : ByVal vTime:時刻文字列(IN)
'*              : ByRef rHour:時(OUT)
'*              : ByRef rMinute:分(OUT)
'*  備考        :
'*  更新履歴    : Rev 11.5.20  新規作成 by 吉村
'************************************************************************
On Error Resume Next
Dim xTemp
    rHour = ""
    rMinute = ""
    xTemp = Split(vTime, ":")
    If UBound(xTemp) >= 0 Then
        rHour = xTemp(0)
    End If
    If UBound(xTemp) >= 1 Then
        rMinute = xTemp(1)
    End If
End Sub

Function cfGetMonthWeekNumber(vstrDateTime)
'************************************************************************
'*  関数名      : Function cfGetMonthWeekNumber
'*  機能概要    : 指定日付が月の第何曜日(1～5)かを取得する
'*  引数        : vstrDateTime:日付文字列(YYYY/MM/DD)
'*  戻り値      : 第何曜日
'*  備考        :
'*  更新履歴    : Rev 13.11.29  新規作成 by 内田
'*              : Rev 15.11.9 計算方法を修正 (7日を第１○曜日と判断するよう修正) by 森川
'************************************************************************
    
    cfGetMonthWeekNumber = (Day(vstrDateTime) + 6) \ 7
    
End Function

Function cfGetMonthWeeklyNumber(vstrDateTime)
'************************************************************************
'*  関数名      : Function cfGetMonthWeeklyNumber
'*  機能概要    : 指定日付が月の第何週かを取得する
'*  引数        : vstrDateTime:日付文字列(YYYY/MM/DD)
'*  戻り値      : 第何曜日
'*  備考        :
'*  更新履歴    : Rev 13.11.29  新規作成 by 内田
'************************************************************************
    Dim xintWeekNum
    Dim xintRet
    
    xintWeekNum = Day(vstrDateTime) - WeekDay(vstrDateTime, 1) + 7
    xintRet = xintWeekNum \ 7
    
    If (xintWeekNum Mod 7) > 0 Then
        xintRet = xintRet + 1
    End If
    
    cfGetMonthWeeklyNumber = xintRet
    
End Function

Function cfCheckSpecialHoliday(vstrDateTime)
'************************************************************************
'*  関数名      : Function cfCheckSpecialHoliday
'*  機能概要    : 指定日付が祝祭日かチェックする
'*  引数        : vstrDateTime:日付文字列(YYYY/MM/DD)
'*  戻り値      : SQL_SUCCESS : 祝祭日
'*              : SQL_DATA_NONE : 祝祭日でない
'*              : SQL_NG : データベースエラー
'*  備考        : ★★★★★ 今後使用禁止 ★★★★★
'*              : こういった１項目単位の処理でＤＢアクセスする共通部品を作ると
'*              : 思わぬ性能劣化を呼び起こすため。
'*              : ★★★★★ 今後使用禁止 ★★★★★
'*  更新履歴    : Rev 13.11.29  新規作成 by 内田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTemp
    
    cfCheckSpecialHoliday = SQL_NG
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = "SELECT"
    xSql = xSql & " [年月日]"
    xSql = xSql & " FROM [M_祝祭日]"
    xSql = xSql & " WHERE [年月日] = ?"
    Call xParameterList.AddVarchar(vstrDateTime, 10)
    
    Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "cfCheckSpecialHoliday(search_vbs.asp)", SESSION("PROCID"), false)
    Case SQL_NG
        cfCheckSpecialHoliday = SQL_NG
    Case SQL_DATA_NONE
        cfCheckSpecialHoliday = SQL_DATA_NONE
    Case Else
        'SQL_SUCCESS
        cfCheckSpecialHoliday = SQL_SUCCESS
    End Select
    
    Set xParameterList = Nothing
    
End Function

Function cfConvertDecimalToSexagesimal(ByVal vDecimalTime)
'************************************************************************
'*  関数名      : Function cfConvertDecimalToSexagesimal()
'*  機能概要    : 時間表示を10進法から60進法に変換
'*  引数        : vDecimalTime:10進法の時間
'*  戻り値      : 60進法の時間
'*  備考        :
'*  更新履歴    : Rev 15.8.24 新規作成 by 佐藤
'*              : Rev 15.9.18 関数名を変更 cfConvertDecimalToHexadecimal⇒cfConvertDecimalToSexagesimal by 佐藤
'*              : Rev 16.5.27 端数の計算結果が60となる場合の不具合修正 by 森川
'************************************************************************

    If IsNull(vDecimalTime) or (vDecimalTime = "") or (vDecimalTime = 0) Then
        cfConvertDecimalToSexagesimal = "0:00"
    Else
        If cfRoundFormatNumber(((vDecimalTime - Fix(vDecimalTime)) * 0.6),2) = 0.60 Then
            cfConvertDecimalToSexagesimal = replace(cfRoundFormatNumber(cfRoundFormatNumber(vDecimalTime  ,1),2),".",":")
        Else
            cfConvertDecimalToSexagesimal = replace(cfRoundFormatNumber(Fix(vDecimalTime) + ((vDecimalTime - Fix(vDecimalTime)) * 0.6),2),".",":")
        End If
    End if

End  Function

Function cfConvertDecimalToSexagesimalSql(ByVal vDecimalTimeItem, ByVal vDecimalTimeItemName)
'************************************************************************
'*  関数名      : Function cfConvertDecimalToSexagesimalSql()
'*  機能概要    : 時間表示を10進法から60進法に変換するSQLを返却
'*  引数        : vDecimalTimeItem:10進法の時間項目
'*              : vDecimalTimeItemName:ASの項目名
'*  戻り値      : 60進表示の変換SQL
'*  備考        :
'*  更新履歴    : Rev 15.8.24 新規作成 by 佐藤
'*              : Rev 15.9.18 関数名を変更 cfConvertDecimalToHexadecimalSql⇒cfConvertDecimalToSexagesimalSql by 佐藤
'*              : Rev 16.5.27 端数の計算結果が60となる場合の不具合修正 by 森川
'************************************************************************
    Dim xSql

    xSql = " CASE WHEN ROUND((ISNULL(" & vDecimalTimeItem & ",0) - ROUND(ISNULL(" & vDecimalTimeItem & ",0),0,1)) * 0.6,2) = 0.60"
    xSql = xSql & " THEN ROUND(ROUND(ISNULL(" & vDecimalTimeItem & ",0),1),2)"
    xSql = xSql & " ELSE ROUND(ISNULL(" & vDecimalTimeItem & ",0),0,1) + ROUND((ISNULL(" & vDecimalTimeItem & ",0) - ROUND(ISNULL(" & vDecimalTimeItem & ",0),0,1)) * 0.6,2) "
    xSql = xSql & " END"

    If (vDecimalTimeItemName <> "") Then
        xSql = xSql & " as " & vDecimalTimeItemName & " "
    End If

    cfConvertDecimalToSexagesimalSql = xSql

End  Function


'******
'*----- デバイス判定関数群
'******


'************************************************************************
'*  関数名      : Sub cfEqAndroid2
'*  機能概要    : デバイスがAndroid 2.x系か否かを判定する。
'*  引数        : なし
'*  戻り値      : デバイスがAndroid 2.x系の場合True
'*  備考        : タブレット形状のAndroid 2.x系で問題が多発したため作成
'*  更新履歴    : Rev 11.6.30  新規作成 by 吉村
'************************************************************************
Function cfEqAndroid2()
    If InStr(1, Request.ServerVariables("HTTP_USER_AGENT"), "Android 2") Then
        cfEqAndroid2 = True
    Else
        cfEqAndroid2 = False
    End If
End Function


Function cfGetDeviceTypeWithoutOS()
'************************************************************************
'*  関数名      : cfGetDeviceTypeWithoutOS
'*  機能概要    : デバイス種別を取得する（OSは区別しない）
'*  引数        : なし
'*  戻り値      : 以下の値のいずれか
'*              : ・G_CON_DEVICE_PC
'*              : ・G_CON_DEVICE_SMARTPHONE
'*              : ・G_CON_DEVICE_TABLET
'*  備考        : ★★★★★ 今後使用禁止 ★★★★★
'*              : vbs_vbscript_core.aspの「cfEqDeviceType」を使用すること。
'*              : ★★★★★ 今後使用禁止 ★★★★★
'*  更新履歴    : Rev 11.12. 3 新規作成 by 田坂
'*              : Rev 14. 1.10 G_CON_DEVICE_ANDROID_VX_100を追加 by 田坂
'*              : Rev 15. 6.22 デバイス判定対応 by 樋野
'************************************************************************

    'スマートフォンかどうか判定 
    If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
        cfGetDeviceTypeWithoutOS = G_CON_DEVICE_SMARTPHONE
        Exit Function
    End If

    'タブレットかどうか判定 
    If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
        cfGetDeviceTypeWithoutOS = G_CON_DEVICE_TABLET
        Exit Function
    End If

    'それ以外はＰＣ
    cfGetDeviceTypeWithoutOS = G_CON_DEVICE_PC

End Function


'******
'*----- ブラウザ関連
'******

Function cfGetBrowserName()
'************************************************************************
'*  関数名      : Function cfGetBrowserName
'*  機能概要    : ブラウザ名称を取得する
'*  引数        : 無し
'*  戻り値      : ブラウザ名称
'*  備考        : portalで使用。共通部品ではなく、画面個別でよかった可能性大
'*  更新履歴    : Rev 13.03.28 新規作成 by 田坂
'*              : Rev 13.11.19 IE11対応 by 吉村
'************************************************************************
    Dim xUserAgent
    Dim xBrouwserName
    
    xUserAgent = Request.ServerVariables("HTTP_USER_AGENT")
    
    If InStr(xUserAgent,"MSIE") Then
        xBrouwserName = "Internet Explorer"
    ElseIf InStr(xUserAgent,"Trident") Then
        xBrouwserName = "Internet Explorer"
    ElseIf InStr(xUserAgent,"Firefox") Then
        xBrouwserName = "FireFox"
    ElseIf InStr(xUserAgent,"Opera") Then
        xBrouwserName = "Opera"
    ElseIf InStr(xUserAgent,"Safari") Then
        If InStr(xUserAgent,"Chrome") Then
            xBrouwserName = "Chrome"
        Else
            xBrouwserName = "Safari"
        End If
    End If
    
    If xBrouwserName = "" Then
        xBrouwserName = "不明"
    End If
    
    cfGetBrowserName = xBrouwserName
    
End Function

Function cfGetBrowserVersion(vBrowserName)
'************************************************************************
'*  関数名      : Function cfGetBrowserVersion
'*  機能概要    : ブラウザバージョンを取得する
'*  引数        : ブラウザ名
'*  戻り値      : ブラウザバージョン
'*  備考        : portalで使用。共通部品ではなく、画面個別でよかった可能性大
'*  更新履歴    : Rev 13.03.28 新規作成 by 田坂
'*              : Rev 13.11.19 IE11対応 by 吉村
'*              : Rev 14.03.04 ログオン画面エラー対応 by 田坂
'************************************************************************
    Dim xUserAgent
    Dim xStart
    Dim xEnd
    Dim xEnd2
    Dim xTemp
    Dim xBrouwserVersion
    
    xUserAgent = Request.ServerVariables("HTTP_USER_AGENT")
    
    Select Case vBrowserName
        Case "Internet Explorer"
            xStart = InStr(xUserAgent,"MSIE")
            If xStart > 0 Then
                xEnd = InStr(xStart,xUserAgent,";")
                xTemp = 5 '「MSIE」＋半角スペース
                xBrouwserVersion = Mid(xUserAgent,xStart + xTemp,xEnd-xStart - xTemp)
            Else
                xStart = InStr(xUserAgent,"rv")
                xTemp = 3 '「rv」＋「:」
                xEnd = InStr(xStart + xTemp,xUserAgent,")")
                xEnd2 = InStr(xStart + xTemp,xUserAgent,";")    'Yahooツールバー、Googleツールバーが入っている場合
                If xEnd2 <> 0 And xEnd2 < xEnd Then
                    xEnd = xEnd2
                End If
                xBrouwserVersion = Mid(xUserAgent, xStart + xTemp,xEnd-xStart - xTemp)
            End If
        Case "FireFox"
            xStart = InStr(xUserAgent,"Firefox")
            xTemp = 8 '「Firefox」＋「/」
            xBrouwserVersion = Mid(xUserAgent,xStart+xTemp,xTemp)
        Case "Opera"
            xStart = InStr(xUserAgent,"Version")
            xTemp = 8 '「Version」＋「/」
            xBrouwserVersion = Mid(xUserAgent,xStart+xTemp,xTemp)
        Case "Chrome"
            xStart = InStr(xUserAgent,"Chrome")
            xEnd = InStr(xStart,xUserAgent," ")
            xTemp = 7 '「Chrome」＋「/」
            xBrouwserVersion = Mid(xUserAgent,xStart + xTemp,xEnd-xStart - xTemp)
        Case "Safari"
            If cfEqDeviceType(G_CON_DEVICE_PC) Then
                xStart = InStr(xUserAgent,"Version")
                xTemp = 8 '「Version」＋「/」
                xEnd = InStr(xStart,xUserAgent," ")
                xBrouwserVersion = Mid(xUserAgent,xStart + xTemp,xEnd-xStart - xTemp)
            Else
                xStart = InStr(xUserAgent,"Safari")
                xTemp = 7 '「Safari」＋「/」
                xEnd = InStr(xStart,xUserAgent," ")
                xBrouwserVersion = Mid(xUserAgent,xStart+xTemp)
                'xBrouwserVersion = xUserAgent
            End If
    End Select
    
    cfGetBrowserVersion = xBrouwserVersion
    
End Function

Function cfGetInternetExplorerBit()
'************************************************************************
'*  関数名      : Function cfGetInternetExplorerBit
'*  機能概要    : Internet ExplorerのBit数を取得する
'*  引数        : 無し
'*  戻り値      : Bit数
'*  備考        : portalで使用。共通部品ではなく、画面個別でよかった可能性大
'*  更新履歴    : Rev 13.04.02 新規作成 by 田坂
'************************************************************************
    Dim xUserAgent
    Dim xBit

    xUserAgent = Request.ServerVariables("HTTP_USER_AGENT")

    If InStr(xUserAgent,"Win64") Then
        xBit = 64
    Else
        xBit = 32
    End If

    cfGetInternetExplorerBit = xBit
    
End Function

Function cfIsOperationGuaranteedBrowser()
'************************************************************************
'*  関数名      : Function cfIsOperationGuaranteedBrowser
'*  機能概要    : 動作保証ブラウザかどうか判断する
'*  引数        : 無し
'*  戻り値      : True：動作保証ブラウザ、False：動作保証外ブラウザ
'*  備考        : portalで使用。共通部品ではなく、画面個別でよかった可能性大
'*  更新履歴    : Rev 13.06.26 新規作成 by 田坂
'*              : Rev 13.07.19 IE10対応 by 田坂
'*              : Rev 13.11.19 IE11対応 by 吉村
'*              : Rev 14.03.04 ログオン画面エラー対応 by 田坂
'*              : Rev 16.1.12  IE8以下不可対応 by tamura
'************************************************************************
    Dim xBrowserName
    Dim xBrowserVersion

    'Internet Explorer以外は動作保証外
    xBrowserName = cfGetBrowserName
    If xBrowserName <> "Internet Explorer" Then
        cfIsOperationGuaranteedBrowser = False
        Exit Function
    End If

    'バージョンを取得
    xBrowserVersion = cfGetBrowserVersion(xBrowserName)

    'バージョンが数値でない場合は動作保証外
    If Not IsNumeric(xBrowserVersion) Then
        'IEで想定外のユーザーエージェントの場合、ログ出力
        Call csOutputLogTxt("想定外ユーザーエージェント",Request.ServerVariables("HTTP_USER_AGENT"),"Error","login")
        cfIsOperationGuaranteedBrowser = False
        Exit Function
    End If

    'バージョン9～11以外は動作保証外
    If xBrowserVersion < 9 Or 11 < xBrowserVersion then
        cfIsOperationGuaranteedBrowser = False
        Exit Function
    End If

    '32bit以外は動作保証外
    If cfGetInternetExplorerBit <> 32 Then
        cfIsOperationGuaranteedBrowser = False
        Exit Function
    End If

    cfIsOperationGuaranteedBrowser = True
End Function

'******
'*----- その他
'******

Sub csSetBackURL(ByVal vKensakuOn,ByVal vBackFlg,ByVal cookieSeniMot,ByVal apStrBackURL,ByRef apStrSeniMotoURL)
'************************************************************************
'*  関数名      : Sub csSetBackURL
'*  機能概要    : 戻り先URLの設定処理
'*  引数        : ByVal vKensakuOn      ：検索実行フラグ(自画面)
'*              : ByVal vBackFlg        ：戻りフラグ
'*              : ByVal cookieSeniMot   ：遷移元URL(cookie値)
'*              : ByVal apStrBackURL    ：戻り先URL
'*              : ByRef apStrSeniMotoURL：戻り先URL(戻り値)
'*  備考        : ta系でのみ使用
'*  更新履歴    : Rev 11.7.21 新規作成 by T.Yamamura
'************************************************************************
    If request("hidDispCount") <> "" And vKensakuOn <> "1" And vBackFlg <> "1" Then
        apStrSeniMotoURL = request("hidBackUrl")
    ElseIf  request("hidDispCount") <> "" And vKensakuOn = "1" And vBackFlg <> "1"Then
        apStrSeniMotoURL = request("hidSeniMot")
    ElseIf  vBackFlg = 1 Then
        apStrSeniMotoURL = cookieSeniMot
    Else
        apStrSeniMotoURL = apStrBackURL
    End If
End Sub

Function cfUseSubHF_Check(ByVal vShiiresakiCd, ByVal vSysDate, ByRef rUseSubHF_Flg, vstrLogName, vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfUseSubHF_Check
'*  機能概要    : ログイン仕入先が"S_***ｻﾌﾞHF"を参照可能かチェックする
'*  引数        : ByVal vShiiresakiCd   : 仕入先CD
'*              : ByVal vSysDate        : システム日付(YYYY/MM/DD)
'*              : ByRef rUseSubHF_Flg   : (OUT)ｻﾌﾞHF使用可能ﾌﾗｸﾞ(0:使用不可 1:使用可能)
'*              : ByVal vstrLogName     : LogName
'*              : ByVal vblnLogFlg      : デバッグログ出力フラグ(True時のみデバッグログ出力)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : M_取引設定を参照し取引が終了していない企業が存在する且つ
'*              : その企業が全てデータ移行済み(M_発注ｺﾝﾄﾛｰﾙに存在する)の場合
'*              : ｻﾌﾞHFを参照可能とする
'*  更新履歴    : Rev 14.2.14  新規作成 by 内田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xIdx
    Dim xTorihikiList()
    Dim xTorihikiListCnt
    Dim xKigyoList()
    Dim xKigyoListCnt
    
    cfUseSubHF_Check = False
    rUseSubHF_Flg = 0
    
    Set xParameterList = New ParameterList
    
    '取引可能な企業を取得
    xSql = ""   
    xSql = xSql & "SELECT 企業CD "
    xSql = xSql & "FROM M_取引設定 "
    xSql = xSql & "WHERE 仕入先CD = ? "
    xSql = xSql & "AND   取引終了日 >= ? "
    Call xParameterList.AddNumeric(vShiiresakiCd, 8, 0)     '仕入先CD:Numeric(8, 0)
    Call xParameterList.AddVarchar(vSysDate, 10)            'システム日付…Varchar(10)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTorihikiListCnt, xTorihikiList, "cfUseSubHF_Check(vbs_vbscript.asp)", vstrLogName, vblnLogFlg)
    Case SQL_NG
        'DB接続エラー
        Exit Function
    Case SQL_DATA_NONE
        rUseSubHF_Flg = 0
    Case Else
        'SQL_SUCCESS
        xParameterList.Clear()
        
        '取得した企業でM_発注ｺﾝﾄﾛｰﾙにデータが存在する(データ移行済み先)件数を取得
        xSql = ""
        xSql = xSql & "SELECT 企業CD "
        xSql = xSql & "FROM M_発注ｺﾝﾄﾛｰﾙ "
        xSql = xSql & "WHERE 企業CD IN ("
        For xIdx = 0 To UBound(xTorihikiList, 2)
            If xIdx = 0 Then
                xSql = xSql & "?"
            Else
                xSql = xSql & ", ?"
            End If
            Call xParameterList.AddNumeric(CLng(Trim(xTorihikiList(0, xIdx))), 8, 0)    '企業CD:Numeric(8, 0)
        Next
        xSql = xSql & ")"
        
        Select Case cfMkArraySearchData_Param(xSql, xParameterList, xKigyoListCnt, xKigyoList, "cfUseSubHF_Check(vbs_vbscript.asp)", vstrLogName, vblnLogFlg)
        Case SQL_NG
            'DB接続エラー
            Exit Function
        Case SQL_DATA_NONE
            rUseSubHF_Flg = 0
        Case Else
            'SQL_SUCCESS
            If xTorihikiListCnt = xKigyoListCnt Then
                '取得した企業が全て移行済み先の場合
                rUseSubHF_Flg = 1
            Else
                rUseSubHF_Flg = 0
            End If
        End Select
    End Select
    
    cfUseSubHF_Check = True
    
End Function
%>
