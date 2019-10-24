<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
%>
<!--#INCLUDE FILE="../tmfk40/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_copyLayer.asp
'*  機能概要    : 複写登録レイヤの検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************


    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    agstrLogName                = apRequestDataMap.GetStr("strLogName")
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId_Fukusha")
    aplngTenpoIdx_FukushaMoto   = apRequestDataMap.GetLng("lngTenpoCode_FukushaMoto", 0)
    apstrTenpoName_FukushaMoto  = apRequestDataMap.GetStr("strTenpoName_FukushaMoto")
    aplngGyotaiCode_FukushaMoto = apRequestDataMap.GetLng("lngGyotaiCode_FukushaMoto", 0)
    apstrGyotaiName_FukushaMoto = apRequestDataMap.GetStr("strGyotaiName_FukushaMoto")
    aplngSetteiKensu_FukushaMoto = apRequestDataMap.GetLng("lngFukushaMotoSetteiKensu", 0)
    aplngGyotaiCode_FukushaSaki = apRequestDataMap.GetLng("idGyotaiSelector", 0)
    apstrTenpoIdx_FukushaSaki   = apRequestDataMap.GetStr("lngTenpoCode_FukushaSaki")
    aplngSetteiJokyo            = apRequestDataMap.GetLng("rdoSetteiJokyo_Fukusha", P_CON_SETTEI_JOKYO_ALL)
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate_Fukusha", cfSetDatetime())
    aplngCurrentPage            = apRequestDataMap.GetInt("intCurrentPage_Fukusha", 1)
    apintDisplayCount           = apRequestDataMap.GetInt("intDisplayCount_Fukusha", 15)
    apFukushaMeisaiCheckedFlg   = apRequestDataMap.GetInt("intFukushaMeisaiCheckedFlg", 0)
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL

    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
         'DB接続エラー
        aplngResultCode = G_CON_RESULT_CODE_NG
    Else
        '--------------------------------------------------
        ' メイン処理
        '--------------------------------------------------
        Call asMain_MeisaiSearch()
    
        '--------------------------------------------------
        ' DB接続解除
        '--------------------------------------------------
        Call cfCloseDatabase
           
    End If
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_MeisaiSearch()
    Else
        Call asCreateHtml_MeisaiSearch_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
Dim xIdx
    
    '店舗インデックスより、店舗コードを取得する
    aplngTenpoCode_FukushaMoto = cfGetTenpoCd_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, "", aplngLogonKigyoCd, aplngTenpoIdx_FukushaMoto, agblnDebugMode)

    If apstrSourceId = "" Then
        '--------------------------------------------------------
        ' 複写元店舗CDのインデックスより、複写元店舗の設定件数を取得
        '--------------------------------------------------------
        If Not afGetFukushaMotoTenpoInfo() Then
            Exit Sub
        End If

        '--------------------------------------------------------
        ' ワークテーブル内のデータ事前削除
        '--------------------------------------------------------
        If Not afDeleteWork_MeisaiSearch() Then
            Exit Sub
        End If
        
        '--------------------------------------------------------
        ' 検索結果を全てワークテーブルに登録
        '--------------------------------------------------------
        If Not afInsertWork_MeisaiSearch() Then
            Exit Sub
        End If
    Else
        '--------------------------------------------------------
        ' 画面の内容をワークテーブルに反映
        '--------------------------------------------------------
        If Not afUpdateWork_Input() Then
            Exit Sub
        End If
    End If
    

    If apstrSourceId = "imgUpdate_Copy" Then   '複写登録押下時
        '--------------------------------------------------------
        ' 処理結果表示用データを取得
        '--------------------------------------------------------
        If Not afGetWorkDataList_ForInsert() Then
            Exit Sub
        End If

        '--------------------------------------------------------
        ' 複写登録処理
        '--------------------------------------------------------
        apblnFukushaError = False
        For xIdx = 0 to apMeisaiDBResult.RecordCnt -1
            objConn.BeginTrans
            If afInsert_Fukusya(xIdx) Then
                objConn.CommitTrans
            Else
                objConn.RollbackTrans
                apblnFukushaError = True
            End If
        Next

        '--------------------------------------------------------
        ' 処理結果表示用データを取得
        '--------------------------------------------------------
        If Not afGetWorkDataList_ForInsert() Then
            Exit Sub
        End If
    Else
        '--------------------------------------------------------
        ' 明細表示用データを取得
        '--------------------------------------------------------
        If Not afGetWorkDataList() Then
            Exit Sub
        End If
        If apstrSourceId = "" And aplngDataCount = 0 Then
            aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        End If     
    End If


End Sub


Function afGetWorkDataList_ForInsert()
'************************************************************************
'*  関数名      : Function afGetWorkDataList_ForInsert
'*  機能概要    : 複写登録対象データをワークより取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xIdx
    Dim xResultCode
    
    afGetWorkDataList_ForInsert = False
    
    Set xParameterList = New ParameterList    
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [業態CD]"            '0
    xSql = xSql & ",[業態名]"            '1
    xSql = xSql & ",[店舗CD]"            '2
    xSql = xSql & ",[店舗名]"            '3
    xSql = xSql & ",[使用ﾒﾆｭｰ区分]"      '4
    xSql = xSql & ",[生産管理登録件数]"  '5
    xSql = xSql & ",[複写対象区分]"      '6
    xSql = xSql & ",[複写後登録件数]"    '7
    xSql = xSql & " FROM [WM_生産管理対象ﾒﾆｭｰ_複写先店舗]"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & "   AND [作成日時] = ?"
    xSql = xSql & "   AND [ｻｰﾊﾞｰ名] = ?"
    xSql = xSql & "   AND [複写対象区分] = 1"
    xSql = xSql & " ORDER BY [業態CD],[店舗CD]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'ｻｰﾊﾞｰ名   , varchar(20)

    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList_ForInsert(kensakuAjax_copyLayer.asp)")
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If apMeisaiDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select    
    xParameterList.Clear()

    Set xParameterList = Nothing
    
    afGetWorkDataList_ForInsert = True
    
End Function

Function afInsert_Fukusya(vIdx)
'************************************************************************
'*  関数名      : Function afInsert_Fukusya
'*  機能概要    : 複写登録処理
'*  引数        : vIdx インデックス
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xIdx
    Dim xDBResult
    
    Const IDX_GYOTAI_CODE             = 0
    Const IDX_GYOTAI_NAME             = 1
    Const IDX_TENPO_CODE              = 2
    Const IDX_TENPO_NAME              = 3
    Const IDX_MENU_KUBUN              = 4
    Const IDX_TOUROKU_KENSU           = 5
    Const IDX_FUKUSHA_TAISYOU_KUBUN   = 6
    

    afInsert_Fukusya = False
    
    Set xParameterList = New ParameterList    

    '対象店舗のデータ削除
    xSql = ""
    xSql = xSql & "DELETE FROM [M_生産管理対象ﾒﾆｭｰ]"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & "   AND [店舗CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                 '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(CLng(apMeisaiDBResult.RecordTbl(IDX_TENPO_CODE,vIdx)), 4, 0)  '複写先店舗CD, numeric(4, 0)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsert_Fukusya(kensakuAjax_copyLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Exit Function
    End Select
    
    xParameterList.Clear()

    '複写元の対象メニューの中で、処理中店舗で使用可能なメニューCDのみ登録
    xSql = ""
    xSql = xSql & " INSERT INTO [M_生産管理対象ﾒﾆｭｰ]"
    xSql = xSql & " ([企業CD]"
    xSql = xSql & " ,[店舗CD]"
    xSql = xSql & " ,[ﾒﾆｭｰCD]"
    xSql = xSql & " ,[管理区分]"
    xSql = xSql & " ,[持込み食材CD]"
    xSql = xSql & " ,[ﾕｰｻﾞID]"
    xSql = xSql & " ,[更新日付])"
    xSql = xSql & " SELECT "
    xSql = xSql & " [企業CD]"
    xSql = xSql & " ,? as [店舗CD]"
    Call xParameterList.AddNumeric(CLng(apMeisaiDBResult.RecordTbl(IDX_TENPO_CODE,vIdx)), 4, 0)  '複写先店舗CD, numeric(4, 0)
    xSql = xSql & " ,[ﾒﾆｭｰCD]"
    xSql = xSql & " ,[管理区分]"
    xSql = xSql & " ,[持込み食材CD]"
    xSql = xSql & " ,?"
    xSql = xSql & " ,?"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)                     'ﾕｰｻﾞID    , varchar(8)
    Call xParameterList.AddVarchar(cfSetDatetime(), 20)                     '更新日付  , varchar(19)
    xSql = xSql & " FROM [M_生産管理対象ﾒﾆｭｰ]"
    xSql = xSql & " WHERE 企業CD=?"
    xSql = xSql & "   AND 店舗CD=?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                 '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCode_FukushaMoto, 4, 0)        '複写元店舗CD, numeric(4, 0)
    If CLng(apMeisaiDBResult.RecordTbl(IDX_MENU_KUBUN,vIdx)) = P_CON_MENUCDKUBUN_GYOTAI Then 
        xSql = xSql & "   AND [ﾒﾆｭｰCD] IN ("
        xSql = xSql & "       SELECT [ﾒﾆｭｰCD] FROM M_ﾒﾆｭｰ"
        xSql = xSql & "       WHERE 企業CD=?"
        xSql = xSql & "         AND 業態CD=?"
        xSql = xSql & " )"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                     '企業CD, numeric(8, 0)
        Call xParameterList.AddNumeric(CLng(apMeisaiDBResult.RecordTbl(IDX_GYOTAI_CODE,vIdx)), 4, 0)  '複写先業態CD, numeric(4, 0)
    Else
        xSql = xSql & "   AND [ﾒﾆｭｰCD] IN ("
        xSql = xSql & "       SELECT [ﾒﾆｭｰCD] FROM M_店舗ﾒﾆｭｰ"
        xSql = xSql & "       WHERE 企業CD=?"
        xSql = xSql & "         AND 店舗CD=?"
        xSql = xSql & " )"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                     '企業CD, numeric(8, 0)
        Call xParameterList.AddNumeric(CLng(apMeisaiDBResult.RecordTbl(IDX_TENPO_CODE,vIdx)), 4, 0)   '複写先店舗CD, numeric(4, 0)
    End If

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsert_Fukusya(kensakuAjax_copyLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Exit Function
    End Select
    
    xParameterList.Clear()

    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WM_生産管理対象ﾒﾆｭｰ_複写先店舗] SET "
    xSql = xSql & " [複写後登録件数] = ?"
    Call xParameterList.AddNumeric(xDBResult.RecordCnt, 9, 0)          '複写後登録件数, numeric(9, 0)
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & "   AND [作成日時] = ?"
    xSql = xSql & "   AND [ｻｰﾊﾞｰ名] = ?"
    xSql = xSql & "   AND [店舗CD] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'ｻｰﾊﾞｰ名 , varchar(20)
    Call xParameterList.AddNumeric(CLng(apMeisaiDBResult.RecordTbl(IDX_TENPO_CODE,vIdx)), 4, 0)   '複写先店舗CD, numeric(4, 0)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsert_Fukusya(kensakuAjax_copyLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Exit Function
    End Select

    Set xParameterList = Nothing
    
    afInsert_Fukusya = True
    
End Function

Function afGetFukushaMotoTenpoInfo()
'************************************************************************
'*  関数名      : Function afGetFukushaMotoTenpoInfo
'*  機能概要    : 複写元店舗の情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xIdx
    Dim xDBResult
    
    afGetFukushaMotoTenpoInfo = False
    
    Set xParameterList = New ParameterList    
    'SQL文(表示用リスト取得)

    xParameterList.Clear()

    xSql = ""
    xSql = xSql & " SELECT M_店舗.店舗名称" 
    xSql = xSql & " ,M_業態.業態名称"
    xSql = xSql & " ,CASE WHEN M_店舗ﾒﾆｭｰ.店舗CD IS NULL THEN 1 ELSE 2 END AS ﾒﾆｭｰ区分"
    xSql = xSql & " ,ISNULL(M_生産管理対象ﾒﾆｭｰ.登録件数,0)"
    xSql = xSql & " ,M_業態.業態CD"
    xSql = xSql & " FROM M_店舗"
    xSql = xSql & " LEFT JOIN M_業態 "
    xSql = xSql & "     ON  M_店舗.企業CD=M_業態.企業CD "
    xSql = xSql & "     AND M_店舗.業態CD=M_業態.業態CD"
    xSql = xSql & " LEFT JOIN (select distinct 企業CD, 業態CD from M_ﾒﾆｭｰ) M_ﾒﾆｭｰ "
    xSql = xSql & "     ON  M_店舗.企業CD=M_ﾒﾆｭｰ.企業CD "
    xSql = xSql & "     AND M_店舗.業態CD=M_ﾒﾆｭｰ.業態CD"
    xSql = xSql & " LEFT JOIN (select distinct 企業CD, 店舗CD from M_店舗ﾒﾆｭｰ) M_店舗ﾒﾆｭｰ "
    xSql = xSql & "     ON  M_店舗.企業CD=M_店舗ﾒﾆｭｰ.企業CD "
    xSql = xSql & "     AND M_店舗.店舗CD=M_店舗ﾒﾆｭｰ.店舗CD"
    xSql = xSql & " LEFT JOIN (select 企業CD, 店舗cd, COUNT(*) 登録件数 from M_生産管理対象ﾒﾆｭｰ group by 企業cd,店舗cd) M_生産管理対象ﾒﾆｭｰ" 
    xSql = xSql & "     ON  M_店舗.企業CD=M_生産管理対象ﾒﾆｭｰ.企業CD "
    xSql = xSql & "     AND M_店舗.店舗CD=M_生産管理対象ﾒﾆｭｰ.店舗CD"
    xSql = xSql & " WHERE M_店舗.企業CD=? "
    xSql = xSql & "     AND M_店舗.店舗CD=?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                 '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCode_FukushaMoto, 4, 0)        '複写元店舗CD, numeric(4, 0)

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetFukushaMotoTenpoInfo(kensakuAjax_copyLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
       'SQL_SUCCESS
       aplngGyotaiCode_FukushaMoto = CStr(xDBResult.RecordTbl(4,0))
       apstrGyotaiName_FukushaMoto = CStr(xDBResult.RecordTbl(1,0))
       aplngGyotaiTenpoMenuKubun = CLng(xDBResult.RecordTbl(2,0))
       aplngSetteiKensu_FukushaMoto = CLng(xDBResult.RecordTbl(3,0))
       '生産管理対象ﾒﾆｭｰ件数が0件はエラー
       If aplngSetteiKensu_FukushaMoto = 0 Then 
           aplngResultCode = P_CON_RESULT_CODE_NO_DATA_FUKUSYA
           Set xParameterList = Nothing
           Exit Function
       End If
    Case SQL_DATA_NONE
       aplngResultCode =G_CON_RESULT_CODE_NO_DATA
       Set xParameterList = Nothing
       Exit Function
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    
    afGetFukushaMotoTenpoInfo = True
    
End Function


Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WM_生産管理対象ﾒﾆｭｰ_複写先店舗] "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & "   AND [作成日時]  = ?"
    xSql = xSql & "   AND [ｻｰﾊﾞｰ名]   = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時 , varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'ｻｰﾊﾞｰ名  , varchar(20)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteWork_MeisaiSearch(kensakuAjax_copyLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afDeleteWork_MeisaiSearch = True
    
End Function


Function afInsertWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xArray
    Dim xIdx
    Dim xDBResult
    
    afInsertWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WM_生産管理対象ﾒﾆｭｰ_複写先店舗] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[ｻｰﾊﾞｰ名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[業態CD]"
    xSql = xSql & ",[業態名]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名]"
    xSql = xSql & ",[使用ﾒﾆｭｰ区分]"
    xSql = xSql & ",[生産管理登録件数]"
    xSql = xSql & ",[複写対象区分]"
    xSql = xSql & ",[複写後登録件数]"
    xSql = xSql & ",[ﾕｰｻﾞID]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [SESSIONID]"
    xSql = xSql & ",? AS [作成日時]"
    xSql = xSql & ",? AS [ｻｰﾊﾞｰ名]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時 , varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'ｻｰﾊﾞｰ名  , varchar(20)
    xSql = xSql & ",M_店舗.企業CD"
    xSql = xSql & ",M_業態.業態CD"
    xSql = xSql & ",M_業態.業態名称 "
    xSql = xSql & ",M_店舗.店舗CD"
    xSql = xSql & ",M_店舗.店舗名称"
    xSql = xSql & ",CASE WHEN M_店舗ﾒﾆｭｰ.店舗CD IS NULL THEN 1 ELSE 2 END AS 使用ﾒﾆｭｰ区分 "
    xSql = xSql & ",ISNULL(M_生産管理対象ﾒﾆｭｰ.登録件数,0) AS 生産管理登録件数"
    xSql = xSql & ",0 AS 複写対象区分"
    xSql = xSql & ",-1 AS 複写後登録件数"
    xSql = xSql & ", ?"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)            'ﾕｰｻﾞID, varchar(8)

    xSql = xSql & " FROM M_店舗  WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN M_業態 "
    xSql = xSql & "   ON  M_店舗.企業CD=M_業態.企業CD"
    xSql = xSql & "   AND M_店舗.業態CD=M_業態.業態CD"
    xSql = xSql & " LEFT JOIN (select distinct 企業CD, 業態CD from M_ﾒﾆｭｰ) M_ﾒﾆｭｰ   "   
    xSql = xSql & "   ON  M_店舗.企業CD=M_ﾒﾆｭｰ.企業CD      "
    xSql = xSql & "   AND M_店舗.業態CD=M_ﾒﾆｭｰ.業態CD "
    xSql = xSql & " LEFT JOIN (select distinct 企業CD, 店舗CD from M_店舗ﾒﾆｭｰ) M_店舗ﾒﾆｭｰ "     
    xSql = xSql & "   ON  M_店舗.企業CD=M_店舗ﾒﾆｭｰ.企業CD"
    xSql = xSql & "   AND M_店舗.店舗CD=M_店舗ﾒﾆｭｰ.店舗CD"
    xSql = xSql & " LEFT JOIN (select 企業CD, 店舗cd, COUNT(*) 登録件数 from M_生産管理対象ﾒﾆｭｰ group by 企業cd,店舗cd) M_生産管理対象ﾒﾆｭｰ"  
    xSql = xSql & "   ON  M_店舗.企業CD=M_生産管理対象ﾒﾆｭｰ.企業CD"
    xSql = xSql & "   AND M_店舗.店舗CD=M_生産管理対象ﾒﾆｭｰ.店舗CD"
    xSql = xSql & " LEFT JOIN [M_店舗詳細] "
    xSql = xSql & "   ON  [M_店舗].[企業CD] = [M_店舗詳細].[企業CD] "
    xSql = xSql & "   AND [M_店舗].[店舗CD] = [M_店舗詳細].[店舗CD] "
    xSql = xSql & " LEFT JOIN [M_企業修正] "
    xSql = xSql & "   ON  [M_店舗].[企業CD] = [M_企業修正].[企業CD] "
    xSql = xSql & " LEFT JOIN [MT_店舗選択表示] "
    xSql = xSql & "   ON  [M_店舗].[企業CD] = [MT_店舗選択表示].[表示企業CD] "
    xSql = xSql & "   AND [M_店舗].[店舗CD] = [MT_店舗選択表示].[表示店舗CD] "

    xSql = xSql & " WHERE M_店舗.企業CD=?"
    xSql = xSql & "   AND M_店舗.店舗CD<>?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                 '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCode_FukushaMoto, 4, 0)        '複写元店舗CD, numeric(4, 0)
    xSql = xSql & "   AND CASE "
    xSql = xSql & "       WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99' "
    xSql = xSql & "       THEN CONVERT(VARCHAR,DATEADD(MONTH, M_企業修正.終了店舗表示期間, M_店舗詳細.aspitデータ終了日付),111) "
    xSql = xSql & "       ELSE '9999/99/99' "
    xSql = xSql & "       END > ? "
    Call xParameterList.AddVarchar(LEFT(cfSetDatetime(),10), 10) 'システム日付, varchar(10)
    xSql = xSql & "   AND NOT (M_店舗ﾒﾆｭｰ.店舗CD IS NULL AND M_ﾒﾆｭｰ.業態CD IS NULL)"
    xSql = xSql & "   AND M_店舗.店舗区分<>1"
        
    '----------検索条件----------
    If aplngGyotaiCode_FukushaSaki <> 0 Then
        xSql = xSql & "   AND M_店舗.業態CD = ?"
        Call xParameterList.AddNumeric(aplngGyotaiCode_FukushaSaki, 4, 0)   '複写先業態CD, numeric(4, 0)
    End if

    xArray = Split(apstrTenpoIdx_FukushaSaki, ",")
    If xArray(0) > "0" Then
        xSql = xSql & " AND [MT_店舗選択表示].[表示順] IN ("
        For xIdx = 0 To UBound(xArray)
            If xIdx > 0 Then
                xSql = xSql & ", ?"
            Else
                xSql = xSql & "?"
            End If
            Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 4, 0)        '複写先店舗CD, numeric(4, 0)
        Next
        xSql = xSql & ")"
    End If

    Select Case aplngSetteiJokyo
    Case P_CON_SETTEI_JOKYO_ZUMI
        xSql = xSql & " AND ISNULL(M_生産管理対象ﾒﾆｭｰ.登録件数,0) <> 0 "
    Case P_CON_SETTEI_JOKYO_MISETTEI
        xSql = xSql & " AND ISNULL(M_生産管理対象ﾒﾆｭｰ.登録件数,0) = 0  "
    Case P_CON_SETTEI_JOKYO_ALL
    End Select
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch(kensakuAjax_copyLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select
    
    Set xParameterList = Nothing
    
    afInsertWork_MeisaiSearch = True
    
End Function


Function afUpdateWork_Input()
'************************************************************************
'*  関数名      : Function afUpdateWork_Input
'*  機能概要    : 画面の内容をワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    Dim xlngRecordCnt
    Dim xIdx
    
    afUpdateWork_Input = False
    
    xlngRecordCnt = apRequestDataMap.GetLng("lngRecordCnt_Fukusha", 0)
    Call csOutputLogDebug("afUpdateWork_Input(kensakuAjax_copyLayer.asp)", err.Description & ":xlngRecordCnt=" & xlngRecordCnt, agblnDebugMode)
    If xlngRecordCnt > 0 Then
        For xIdx = 0 To xlngRecordCnt - 1
            If Not afUpdateWork_Input_Sub(xIdx) Then
                Exit Function
            End If
        Next
    End If
    
    afUpdateWork_Input = True
    
End Function


Function afUpdateWork_Input_Sub(ByVal vIdx)
'************************************************************************
'*  関数名      : Function afUpdateWork_Input_Sub
'*  機能概要    : 画面の内容をワークテーブルに反映(レコード単位の処理)
'*  引数        : ByVal vIdx : 行INDEX
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************

    Dim xlngBushoHyojijun
    Dim xintSentakuFlg
    Dim xlngTenpoCode
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_Input_Sub = False
    
    xintSentakuFlg          = apRequestDataMap.GetInt("blnFukushaSentakuFlg_" & vIdx, 0)
    xlngTenpoCode           = apRequestDataMap.GetLng("lngFukushaSakiTenpoCode_" & vIdx, 0)

    'チェックが選択されていたら、入力チェック用のhidden値へのﾌﾗｸﾞを更新する
    If xIntSentakuFlg = 1 Then
        apFukushaMeisaiCheckedFlg = 1
    End If
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WM_生産管理対象ﾒﾆｭｰ_複写先店舗] SET"
    xSql = xSql & " [複写対象区分] = ? "
    Call xParameterList.AddNumeric(xintSentakuFlg, 1, 0)        '複写      , numeric(1, 0)
    xSql = xSql & " WHERE [SESSIONID] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID , varchar(20)
    xSql = xSql & " AND [作成日時] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時  , varchar(19)
    xSql = xSql & " AND [ｻｰﾊﾞｰ名] = ?"
    Call xParameterList.AddVarchar(apstrServerName, 20)         'ｻｰﾊﾞｰ名   , varchar(20)
    xSql = xSql & " AND [企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD, numeric(8, 0)
    xSql = xSql & " AND [店舗CD] = ? " 
    Call xParameterList.AddNumeric(xlngTenpoCode, 4, 0)        '店舗CD, numeric(4, 0)

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_Input_Sub(kensakuAjax_copyLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select 
       
    Set xParameterList = Nothing
    
    afUpdateWork_Input_Sub = True
    
End Function

Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    Dim xlngRecordFrom              '検索行番号開始
    Dim xlngRecordTo                '検索行番号開始
    Dim xSql
    Dim xParameterList
    Dim xIdx
    Dim xDBResult
    
    afGetWorkDataList = False
    
    xlngRecordFrom = apintDisplayCount * (aplngCurrentPage - 1) + 1
    xlngRecordTo   = apintDisplayCount * aplngCurrentPage
    
    Set xParameterList = New ParameterList
    'SQL文(件数取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " COUNT(*) AS 件数"
    xSql = xSql & " FROM [WM_生産管理対象ﾒﾆｭｰ_複写先店舗] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & "   AND [作成日時]  = ?"
    xSql = xSql & "   AND [ｻｰﾊﾞｰ名]   = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'ｻｰﾊﾞｰ名   , varchar(20)

    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetWorkDataList(kensakuAjax_copyLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_SUCCESS
        aplngDataCount = CLng(xDBResult.FirstData)
    End Select
    xParameterList.Clear()
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT * FROM ( SELECT"
    xSql = xSql & " [業態CD]"            '0
    xSql = xSql & ",[業態名]"            '1
    xSql = xSql & ",[店舗CD]"            '2
    xSql = xSql & ",[店舗名]"            '3
    xSql = xSql & ",[使用ﾒﾆｭｰ区分]"      '4
    xSql = xSql & ",[生産管理登録件数]"  '5
    xSql = xSql & ",[複写対象区分]"      '6
    xSql = xSql & ",[複写後登録件数]"    '7
    xSql = xSql & ",ROW_NUMBER() OVER (PARTITION BY [WM_生産管理対象ﾒﾆｭｰ_複写先店舗].[企業CD] ORDER BY [業態CD],[店舗CD]) 行番号"
    xSql = xSql & " FROM [WM_生産管理対象ﾒﾆｭｰ_複写先店舗] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & "   AND [作成日時] = ?"
    xSql = xSql & "   AND [ｻｰﾊﾞｰ名]   = ? ) WK"
    xSql = xSql & " WHERE [行番号] BETWEEN ? AND ?"
    xSql = xSql & " ORDER BY [行番号]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'ｻｰﾊﾞｰ名   , varchar(20)
    Call xParameterList.AddNumeric(xlngRecordFrom, 4, 0)    '行番号, numeric(4, 0)
    Call xParameterList.AddNumeric(xlngRecordTo, 4, 0)      '行番号, numeric(4, 0)


    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList(kensakuAjax_copyLayer.asp)")
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apMeisaiDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select    
    
    afGetWorkDataList = True
    
End Function


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
Dim xShiyouMenuName
Dim xResultMessage

    If apstrSourceId = ""  Or apstrSourceId = "imgUpdate_Copy" Then
        '検索ボタン押下時

        If aplngGyotaiTenpoMenuKubun = P_CON_MENUCDKUBUN_GYOTAI Then
            xShiyouMenuName = "業態(" & apstrGyotaiName_FukushaMoto & ")"
        Else
            xShiyouMenuName = "店舗"
        End If
%>
<div>
	<table style="width:580px;">
<%
If apstrSourceId = "imgUpdate_Copy" Then   '複写登録押下時→処理結果表示
    If apblnFukushaError = False Then
        xResultMessage = ""
    Else
        xResultMessage = "※複写登録に失敗した店舗が存在します。再検索ボタンを押下し、再度複写登録処理を行ってください。"
    End If
      
%>
    <tr style="height:35px;">
        <td colspan="4">
			<img src="<% cwStr(G_CON_IMG_BTN_SUB_SEARCH_AGAIN) %>" 
                id="imgSearchAgain_Copy" name="imgSearchAgain_Copy" title="再検索"  alt="再検索" class="img_right img_button" 
             />
        </td>
    </tr>
    <tr >
        <td colspan="4" class="forMessage" style="color:red; line-height:16px;text-align:center;" >
			複写登録が完了しました。
        </td>
    </tr>
    <tr style="height:35px;">
        <td colspan="4" class="forMessage" style="color:red; text-align:left;" >
            <% cwStr(xResultMessage) %>
        </td>
    </tr>
<%
End If
%>
	<tr>
		<td colspan="4" class="common_search_cell_header cell_center">■複写元</td>
	</tr>
	<tr>
        <td class="cell_header cell_left" width="120px">
            店舗名
        </td>
        <td class="cell_field cell_left" style="padding: 3px; width:460px;" colspan="3" >
            <% cwStr(apstrTenpoName_FukushaMoto) %>
        </td>
	</tr>
	<tr>
        <td class="cell_header cell_left">
            使用メニュー
        </td>
        <td class="cell_field cell_left" style="padding: 3px;width:240px"  >
            <% cwStr(xShiyouMenuName) %>
        </td>
        <td class="cell_header cell_left"  style="padding: 3px;width:120px">
            設定件数
        </td>
        <td class="cell_field cell_right" style="padding: 3px;" >
            <% cwStr(cfFormatCommaNumber(cLng(aplngSetteiKensu_FukushaMoto),0) & "件") %>
        </td>
	</tr>
<%
If apstrSourceId <> "imgUpdate_Copy" Then   '複写登録押下時以外  
%>
    <tr style="height:35px;">
        <td colspan="4">
			<img src="<% cwStr(G_CON_IMG_BTN_SUB_SEARCH_AGAIN) %>" id="imgSearchAgain_Copy"  name="imgSearchAgain_Copy"
                alt="再検索" title="再検索" class="img_right img_button" />
        </td>
    </tr>
    <tr style="height:35px;">
        <td colspan="4" style="color:red; line-height:16px;">
			複写登録は、現在の設定内容を全て削除し、複写元の設定内容で上書きされます。<br>（使用ﾒﾆｭｰが同一かどうかは関係なく、ﾒﾆｭｰｺｰﾄﾞで判断して複写を行います）
        </td>
    </tr>
<%
Else
%>
    <tr style="height:10px;">
        <td colspan="4" style="color:red; line-height:16px;">
        </td>
    </tr>
<%
End If
%>
	</table>
</div>
<div id="divResult_FukushaSearch">
<% Call asCreateHtml_MeisaiSearch_Result() %>
</div>
<%
    Else
        'ページ遷移時
        Call asCreateHtml_MeisaiSearch_Result()
    End If
End Sub

Sub asCreateHtml_MeisaiSearch_Result()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Result()
'*  機能概要    : 検索処理結果HTMLを出力する(検索条件部以外)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    Dim xIdx
%>
<table class="tbl_radius tbl_shadow tbl_border" width="580px">
<%
Call asCreateHtml_MeisaiSearch_TableHeader()
If apMeisaiDBResult.RecordCnt > 0 Then
    For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
        Call asCreateHtml_MeisaiSearch_TableField(xIdx)
    Next
End If
%>
</table>
<%
    If apstrSourceId <> "imgUpdate_Copy" Then   '複写登録押下時以外
%>
<table width="580px">
    <tr style="height:35px;">
        <td style="text-align:right;">
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL) %>" id="imgSelectAllCancel_MeisaiSearch" class="img_button" alt="全選択解除" title="全選択解除"
             onclick="$('#divResult_FukushaSearch input.blnFukushaSentakuFlg').prop('checked', false);" />
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_SELECT_ALL) %>" id="imgSelectAll_MeisaiSearch" class="img_button" alt="全選択" title="全選択"
             onclick="$('#divResult_FukushaSearch input.blnFukushaSentakuFlg').prop('checked', true);" />
        </td>
    </tr>
</table>
<%
    End If
%>
<input type="hidden" id="hidMeisaiSearchResult_Fukusha" value="0" />
<input type="hidden" id="strWorkCreateDate_Fukusha"     value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="lngRecordCnt_Fukusha"          value="<% cwStr(apMeisaiDBResult.RecordCnt) %>" />
<input type="hidden" id="hidCurrentPage_Fukusha"        value="<% cwStr(aplngCurrentPage) %>" />
<input type="hidden" id="intMeisaiDisplayCount_Fukusha" value="<% cwStr(apintDisplayCount) %>" />
<input type="hidden" id="lngTenpoCode_FukushaMoto"      value="<% cwStr(aplngTenpoCode_FukushaMoto) %>" />
<input type="hidden" id="strTenpoName_FukushaMoto"      value="<% cwStr(apstrTenpoName_FukushaMoto) %>" />
<input type="hidden" id="lngGyotaiCode_FukushaMoto"     value="<% cwStr(aplngGyotaiCode_FukushaMoto) %>" />
<input type="hidden" id="strGyotaiName_FukushaMoto"     value="<% cwStr(apstrGyotaiName_FukushaMoto) %>" />
<input type="hidden" id="lngFukushaMotoSetteiKensu"     value="<% cwStr(aplngSetteiKensu_FukushaMoto) %>" />
<input type="hidden" id="intFukushaMeisaiCheckedFlg"    value="<% cwStr(apFukushaMeisaiCheckedFlg) %>" />
<input type="hidden" id="lngGyotaiTenpoMenuKubun"       value="<% cwStr(aplngGyotaiTenpoMenuKubun) %>" />
<input type="hidden" id="strSourceId_Fukusha" />
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    Dim xMaxPage            '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xIdx
   

If apstrSourceId <> "imgUpdate_Copy" Then   '複写登録押下時以外   

    ' 総ページ数
    xMaxPage = (aplngDataCount + apintDisplayCount - 1) \ apintDisplayCount
    xVisibleBtnPrev = "hidden"
    xVisibleBtnNext = "hidden"
    If aplngCurrentPage > 1 Then
        xVisibleBtnPrev = "visible"
    End If
    If apMeisaiDBResult.RecordCnt > 0 And aplngCurrentPage < xMaxPage Then
        xVisibleBtnNext = "visible"
    End If
%>
<tr>
    <td class="cell_header cell_center" colspan="5" nowrap>
        <table>
            <tr>
                <td width="100px" style="text-align:left;">
                    <img src="<% cwStr(G_CON_IMG_BTN_SUB_PREV_DATA) %>" id="imgPagePrev_MeisaiSearch" class="img_button left" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="前のデータ" title="前のデータ"
                     onclick="asReDisplay_FukushaSearch(this);" />
                </td>
                <td width="380px" class="cell_center">
                    <select id="intCurrentPage_Fukusha" class="selNum4" onfocus="this.prevValue=this.value;" onchange="asReDisplay_FukushaSearch(this);">
                    <% If apMeisaiDBResult.RecordCnt > 0 Then %>
                    <%  For xIdx = 1 To xMaxPage %>
                        <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(xIdx, aplngCurrentPage)) %>><% cwStr(xIdx) %></option>
                    <%  Next %>
                    <% Else %>
                        <option value="0" selected>0</option>
                    <% End If %>
                    </select>
                    <span style="color:white;">/<% cwStr(xMaxPage) %>ページ</span>
                </td>
                <td width="100px" style="text-align:right;">
                    <img src="<% cwStr(G_CON_IMG_BTN_SUB_NEXT_DATA) %>" id="imgPageNext_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="次のデータ" title="次のデータ"
                     onclick="asReDisplay_FukushaSearch(this);" />  
                </td>
            </tr>
        </table>
        <input type="hidden" id="hidMaxPage_Fukusha"            value="<% cwStr(xMaxPage) %>" />
    </td>
</tr>
<tr>
    <td class="cell_header cell_center" colspan="5" nowrap>■複写先</td>
</tr>
<tr>
    <td class="cell_header cell_center" colspan="2" width="290px" nowrap>店舗</td>
    <td class="cell_header cell_center" width="80px" nowrap>使用ﾒﾆｭｰ</td>
    <td class="cell_header cell_center" width="80px" nowrap>設定件数</td>
    <td class="cell_header cell_center" width="50px" nowrap>複写</td>
</tr>
<%
Else
%>
<tr>
    <td class="cell_header cell_center" colspan="5" nowrap>■複写先</td>
</tr>
<tr>
    <td class="cell_header cell_center" colspan="2" width="240px" nowrap>店舗</td>
    <td class="cell_header cell_center" width="60px" nowrap>使用ﾒﾆｭｰ</td>
    <td class="cell_header cell_center" width="100px" nowrap>複写前設定件数</td>
    <td class="cell_header cell_center" width="100px" nowrap>複写後設定件数</td>
</tr>
<%
End If

End Sub


Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    Const IDX_GYOTAI_CODE             = 0
    Const IDX_GYOTAI_NAME             = 1
    Const IDX_TENPO_CODE              = 2
    Const IDX_TENPO_NAME              = 3
    Const IDX_MENU_KUBUN              = 4
    Const IDX_TOUROKU_KENSU           = 5
    Const IDX_FUKUSHA_TAISYOU_KUBUN   = 6
    Const IDX_FUKUSHAGO_KENSU         = 7
    
    Dim xstrShiyouMenu
    Dim xFukusyagoKensu
    
    If Clng(apMeisaiDBResult.RecordTbl(IDX_MENU_KUBUN, vIdx)) = P_CON_MENUCDKUBUN_GYOTAI Then 
        xstrShiyouMenu = "業態"
    Else
        xstrShiyouMenu = "店舗"
    End If
       
    If vIdx = 0 Then 
        aplngGyotaiCode_FukushaSaki_Old = 0
    End If
    If aplngGyotaiCode_FukushaSaki_Old <> CLng(apMeisaiDBResult.RecordTbl(IDX_GYOTAI_CODE, vIdx)) Then
        aplngGyotaiCode_FukushaSaki_Old = CLng(apMeisaiDBResult.RecordTbl(IDX_GYOTAI_CODE, vIdx))
    
%>
<tr>
    <td class="cell_field cell_field_orange cell_left" nowrap colspan="5">
         （<% cwStr(apMeisaiDBResult.RecordTbl(IDX_GYOTAI_CODE, vIdx)) %>）<% cwStr(apMeisaiDBResult.RecordTbl(IDX_GYOTAI_NAME, vIdx)) %>
    </td>
</tr>
<%
    End If
%>
<tr>
    <td class="cell_field cell_right" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_TENPO_CODE, vIdx)) %>
        <input type="hidden" id="lngFukushaSakiTenpoCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_TENPO_CODE, vIdx)) %>" />
    </td>
    <td class="cell_field cell_left" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_TENPO_NAME, vIdx)) %>
    </td>
    <td class="cell_field cell_center" nowrap>
        <% cwStr(xstrShiyouMenu) %>
        <input type="hidden" id="lngFukushaSakiShiyouMenuKubun_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_TENPO_CODE, vIdx)) %>" />
    </td>
    <td class="cell_field cell_right" nowrap>
        <% cwStr(cfFormatCommaNumber(cLng(apMeisaiDBResult.RecordTbl(IDX_TOUROKU_KENSU, vIdx)),0)) %>
    </td>
<%
    If apstrSourceId <> "imgUpdate_Copy" Then   '複写登録押下時以外
%>
    <td class="cell_field cell_center" nowrap>
        <input type="checkbox" id="blnFukushaSentakuFlg_<% cwStr(vIdx) %>" value="1" class="blnFukushaSentakuFlg"
         <% cwStr(cfCompareToChecked(CLng(apMeisaiDBResult.RecordTbl(IDX_FUKUSHA_TAISYOU_KUBUN, vIdx)), "1")) %> />
    </td>
<%
    Else
        If cLng(apMeisaiDBResult.RecordTbl(IDX_FUKUSHAGO_KENSU, vIdx)) = -1 Then
%>    
            <td class="cell_field cell_center" style="color:red;" nowrap>
                複写登録失敗
            </td>
<%
        Else
%>    
            <td class="cell_field cell_right" style="color:red;" nowrap>
                <% cwStr(cfFormatCommaNumber(cLng(apMeisaiDBResult.RecordTbl(IDX_FUKUSHAGO_KENSU, vIdx)),0)) %>
            </td>
<%
        End If

    End If
%>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult_Fukusha" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
