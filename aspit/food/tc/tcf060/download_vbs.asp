<!-- download_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : download_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 16.2.16  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
'************************************************************************

Sub asInitialize_Download()
'************************************************************************
'*  関数名      : Function asInitialize_Download()
'*  機能概要    : ダウンロード画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.2.16  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
'************************************************************************
    
    Call csCollectOperationLog("ダウンロード実行")
    Call csWriteDebugLog("asInitialize_Download(download_vbs.asp)", "ダウンロード画面")

    Dim xTempFrom
    DIm xTempTo
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    aplngDataKbn                = cfRequestToCLng("rdoDataKubun", P_CON_KBN_DATA_SEISAN_KEIKAKU)
    aplngKessanDay              = cfRequestToCLng("idKessanDay", 0)
    aplngGatsudoFlg             = cfRequestToCLng("idGatsudoFlg", 0)
    apstrKitenDay               = cfRequestToCStr("idSelect_Common_KitenDay")
    apstrDLFileName             = cfRequestToCStr("idDLFileName")
    apstrDefaultDLFileName      = cfRequestToCStr("hidDefaultFileName")
    apstrMenuCodeFrom           = cfRequestToCStr("strMenuCodeFrom")
    apstrMenuCodeTo             = cfRequestToCStr("strMenuCodeTo")
    apstrMenuCode               = cfRequestToCStr("strMenuCode")
    apstrMenuCodeList           = Split(apstrMenuCode,vbCrLf,-1,1)
    aplngMenuCodeMethod         = cfRequestToCLng("lngMenuCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
    apstrMenuName               = cfRequestToCStr("strMenuName")
    aplngHyojiTanniKbn          = cfRequestToCLng("rdoHyojiTanniKubun", P_CON_KBN_HYOJI_TANNI_HIDUKE)
    aplngSelectChikuCd          = cfRequestToCLng("lngChiku", 0)
    aplngSelectGyotaiCd         = cfRequestToCLng("lngGyotai", 0)
    apstrSelectTenpoCdCsv       = cfRequestToCStr("lngTenpo")
    aplngSelectTenpoCdList      = Split(apstrSelectTenpoCdCsv,",",-1,1)
    aplngSelectMenuGroupCd      = CLng(Left(cfRequestToCStr("lngMenuGroup"),4))
    aplngSelectMenuBumonCd      = CLng(Left(cfRequestToCStr("lngMenuBumon"),4))
    aplngKikanKbn               = cfRequestToCLng("rdoKikanKubun", P_CON_KBN_KIKAN_GATSUDO)
    aplngShiteiKbn              = cfRequestToCLng("rdoShiteiKubun", P_CON_KBN_SHITEI_SINGLE)
    apdateRangeDateFrom         = cfRequestToCStr("hidRangeDateFrom")
    apdateRangeDateTo           = cfRequestToCStr("hidRangeDateTo")
    apstrKijiName               = cfRequestToCStr("strKijiName")
    aplngHyojiKbn               = cfRequestToCLng("rdoHyojiJun", 1)
    aplngSortKbn                = cfRequestToCLng("rdoSortJun", 1)
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())

    If aplngKikanKbn = P_CON_KBN_KIKAN_GATSUDO Then
        '月度開始日を取得
        If aplngShiteiKbn = P_CON_KBN_SHITEI_SINGLE Then
            Call csGetGetudoDate(apdateRangeDateFrom, aplngKessanDay, aplngGatsudoFlg, apdateRangeDateFrom, apdateRangeDateTo)
        Else
            Call csGetGetudoDate(apdateRangeDateFrom, aplngKessanDay, aplngGatsudoFlg, apdateRangeDateFrom, xTempTo)
            Call csGetGetudoDate(apdateRangeDateTo, aplngKessanDay, aplngGatsudoFlg, xTempFrom, apdateRangeDateTo)
        End If
    Else
        If aplngShiteiKbn = P_CON_KBN_SHITEI_SINGLE Then
            apdateRangeDateTo = apdateRangeDateFrom
        End If
    End If


    '検索条件をワークテーブルに登録
    If Not afInsertWorkKensakuJoken() Then
		Exit Sub
    End If

    '処理状況をワークテーブルに登録
    If Not afInsertWorkShoriJokyo() Then
		Exit Sub
    End If

    'バッチ起動
    If Not afExecuteBatch() Then
        Exit Sub
    End If

End Sub

Function afInsertWorkKensakuJoken()
'************************************************************************
'*  関数名      : Function afInsertWorkKensakuJoken()
'*  機能概要    : 検索条件をワークに登録
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.2.16  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
'************************************************************************
    Dim xSql 
    Dim xDBResult
    Dim xParameterList
    Dim xIdx

    afInsertWorkKensakuJoken = False

    Set xParameterList = New ParameterList


    '①指定条件の登録
    xSql = ""
    xSql = xSql & " INSERT INTO WC_生産管理DL_検索条件"
    xSql = xSql & " ("
    xSql = xSql & " [SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[対象データ]"
    xSql = xSql & ",[対象期間From]"
    xSql = xSql & ",[対象期間To]"
    xSql = xSql & ",[表示単位]"
    xSql = xSql & ",[DLﾌｧｲﾙ名]"
    xSql = xSql & ",[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD]"
    xSql = xSql & ",[ﾒﾆｭｰ部門CD]"
    xSql = xSql & ",[生地食材名称]"
    xSql = xSql & ",[ﾒﾆｭｰCD_指定区分]"
    xSql = xSql & ",[ﾒﾆｭｰCD_開始]"
    xSql = xSql & ",[ﾒﾆｭｰCD_終了]"
    xSql = xSql & ",[ﾒﾆｭｰ名称]"
    xSql = xSql & ",[表示順_項目]"
    xSql = xSql & ",[表示順_昇降]"
    xSql = xSql & ",[ﾕｰｻﾞID]"
    xSql = xSql & " ) VALUES ( "
    xSql = xSql & " ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apstrServerName, 19)             'サーバー名, varchar(20)
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD, numeric(8, 0)
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(aplngDataKbn, 1, 0)              '対象データ, numeric(1, 0)
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apdateRangeDateFrom,10)          '対象期間From, varchar(10)
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apdateRangeDateTo,10)            '対象期間To, varchar(10)
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(aplngHyojiTanniKbn, 1, 0)        '表示単位, numeric(1, 0)
    xSql = xSql & ",?"
    If apstrDLFileName <> "" Then
        Call xParameterList.AddVarchar(apstrDLFileName, 50)    'DLﾌｧｲﾙ名, varchar(50)
    Else
        Call xParameterList.AddVarchar(apstrDefaultDLFileName, 50)      'DLﾌｧｲﾙ名, varchar(50)
    End If
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(aplngSelectMenuGroupCd, 4, 0)    'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, numeric(4, 0)
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(aplngSelectMenuBumonCd, 4, 0)    'ﾒﾆｭｰ部門CD, numeric(4, 0)
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apstrKijiName, 50)               '生地食材名称, varchar(50)
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(aplngMenuCodeMethod, 1, 0)       'ﾒﾆｭｰCD_指定区分, numeric(1, 0)
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apstrMenuCodeFrom, 20)           'ﾒﾆｭｰCD_開始, varchar(20)
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apstrMenuCodeTo, 20)             'ﾒﾆｭｰCD_終了, varchar(20)
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apstrMenuName, 50)               'ﾒﾆｭｰ名称, varchar(50)
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(aplngHyojiKbn, 2, 0)             '表示順_項目, numeric(2, 0)
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(aplngSortKbn, 1, 0)              '表示順_昇降, numeric(1, 0)
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)             'ﾕｰｻﾞID, varchar(8)
    xSql = xSql & ")"

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWorkKensakuJoken(download_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWorkKensakuJoken = True
    Case Else
        'SQL_NG
        afInsertWorkKensakuJoken = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select

    xParameterList.Clear()

    '②店舗リストにDL対象店舗を全て登録
    xSql = ""
    xSql = xSql & "INSERT INTO [WC_生産管理DL_検索条件_対象店舗]"
    xSql = xSql & " ("
    xSql = xSql & " [SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & " )"
    xSql = xSql & " SELECT"
    xSql = xSql & " ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apstrServerName, 19)             'サーバー名, varchar(20)
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD, numeric(8, 0)
    If apblnIsTenpo Then
        xSql = xSql & ",?"
        Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)         '店舗CD, numeric(8, 0)
    Else
        xSql = xSql & ",WK_店舗.[店舗CD]"
        xSql = xSql & " FROM ("
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, apstrSelectTenpoCdCsv, xParameterList)
        xSql = xSql & ") AS WK_店舗"
        xSql = xSql & " LEFT JOIN M_店舗"
        xSql = xSql & " ON [M_店舗].[企業CD] = WK_店舗.[企業CD]"
        xSql = xSql & " AND [M_店舗].[店舗CD] = WK_店舗.[店舗CD]"
        xSql = xSql & " WHERE WK_店舗.[企業CD] = ?"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD, numeric(8, 0)
        '選択地区CDで絞込
        If aplngSelectChikuCd <> 0 Then
            xSql = xSql &" AND 地区CD = ?"
            Call xParameterList.AddNumeric(aplngSelectChikuCd, 4, 0)         '地区CD, numeric(4, 0)
        End If

        '選択業態CDで絞込
        If aplngSelectGyotaiCd <> 0 Then
            xSql = xSql & " AND 業態CD = ?" 
            Call xParameterList.AddNumeric(aplngSelectGyotaiCd, 4, 0)         '業態CD, numeric(4, 0)
        End If
    End If




    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWorkKensakuJoken(download_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWorkKensakuJoken = True
    Case Else
        'SQL_NG
        afInsertWorkKensakuJoken = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select

    xParameterList.Clear()

    '③メニューコードで「複数指定」が選択された場合、入力メニューコード情報を登録
    If aplngMenuCodeMethod = G_CON_SHITEI_METHOD_MULTIPLE And UBound(apstrMenuCodeList, 1) > 0 Then

        xSql = ""
        xSql = xSql & " INSERT INTO WC_生産管理DL_検索条件_対象ﾒﾆｭｰｺｰﾄﾞ"
        xSql = xSql & " ("
        xSql = xSql & " [SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[サーバー名]"
        xSql = xSql & ",[ﾒﾆｭｰCD]"
        xSql = xSql & " )"
        For xIdx = 0 To UBound(apstrMenuCodeList, 1)
            If xIdx <> 0 Then
                xSql = xSql & " UNION ALL"
            End If
            xSql = xSql & " SELECT "
            xSql = xSql & " ?"
            Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
            xSql = xSql & ",?"
            Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
            xSql = xSql & ",?"
            Call xParameterList.AddVarchar(apstrServerName, 19)             'サーバー名, varchar(20)
            xSql = xSql & ",?"
            Call xParameterList.AddVarchar(apstrMenuCodeList(xIdx), 14)         'ﾒﾆｭｰCD, numeric(14)
        Next 

    
        'INSERT実行
        Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWorkKensakuJoken(download_vbs.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
            afInsertWorkKensakuJoken = True
        Case Else
            'SQL_NG
            afInsertWorkKensakuJoken = False
            If xDBResult.IsSystemRetryPossible() Then
                aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                aplngErrorCode = G_CON_RESULT_CODE_NG
            End If
            Exit Function
        End Select

    End If



    Set xParameterList = Nothing



End Function

Function afInsertWorkShoriJokyo()
'************************************************************************
'*  関数名      : Function afInsertWorkKensakuJoken()
'*  機能概要    : 処理状況をワークに登録
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.2.16  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
'************************************************************************
    Dim xSql 
    Dim xDBResult
    Dim xParameterList

    afInsertWorkShoriJokyo = False

    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & " INSERT INTO WT_処理状況2"
    xSql = xSql & " ("
    xSql = xSql & " [SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[処理率]"
    xSql = xSql & ",[ﾌｧｲﾙ名]"
    xSql = xSql & ",[保存先ﾊﾟｽ]"
    xSql = xSql & ") VALUES ("
    xSql = xSql & " ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    xSql = xSql & ",0"
    xSql = xSql & ",NULL"
    xSql = xSql & ",NULL"
    xSql = xSql & ")"

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWorkShoriJokyo(download_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWorkShoriJokyo = True
    Case Else
        'SQL_NG
        afInsertWorkShoriJokyo = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing

End Function

Function afExecuteBatch()
'************************************************************************
'*  関数名      : Function afInsertWorkKensakuJoken()
'*  機能概要    : バッチ起動処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.2.16  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
'************************************************************************
	Dim xExe
	Dim xWshShell

On Error Resume Next 'バッチ起動のため On Error Resume Next を追加

    afExecuteBatch = False
	' バッチ処理EXEを実行
	xExe = ""
	xExe = xExe & SERVER_EXEPATH & "\BATCH\TCP070\TCP070.exe"
	xExe = xExe & " """ & Session.SessionID & """"
	xExe = xExe & " """ & apstrWorkCreateDate & """"
    xExe = xExe & " """ & apstrServerName & """"


	'EXE実行
	Set xWshShell = Server.CreateObject("WScript.Shell")
	xWshShell.Run xExe
	Set xWshShell = Nothing
	If err <> 0 Then
		aplngErrorCode = G_CON_RESULT_CODE_NG
        Call csOutputLogTxt(err.number, "afExecuteBatch(download_vbs.asp):" & err.Description, "Error", Session("PROCID"))
		Exit Function
	End If

    afExecuteBatch = True 
End Function

%>
