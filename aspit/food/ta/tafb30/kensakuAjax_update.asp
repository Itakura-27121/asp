<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tafb30/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_update.asp
'*  機能概要    : 明細更新処理時のajax処理
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************

    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfSessionCheck_t) Then
        Response.End
    End If

    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName                = apRequestDataMap.GetStr("strLogName")
    apstrWorkCreateDate         = apRequestDataMap.GetStr("strWorkCreateDate")
    aplngKigyoCd                = apRequestDataMap.GetLng("hidlngKigyoCd",0)
    apintGyotaiCd               = apRequestDataMap.GetInt("hidintGyotaiCd",0)
    apintTenpoCd                = apRequestDataMap.GetInt("hidintTenpoCd",0)
    apdateUriageDate            = apRequestDataMap.GetStr("hiddateUriageDate")
    apstrStartDay_Week          = apRequestDataMap.GetStr("hiddateStartDay_Week")
    apstrEndDay_Week            = apRequestDataMap.GetStr("hiddateEndDay_Week")
    apstrStartDay_Month         = apRequestDataMap.GetStr("hiddateStartDay_Month")
    apstrEndDay_Month           = apRequestDataMap.GetStr("hiddateEndDay_Month")
    apintUpdate_UriageComment_DayFlg   = apRequestDataMap.GetInt("hidintUpdate_UriageComment_DayFlg",0)
    apintUpdate_UriageComment_WeekFlg  = apRequestDataMap.GetInt("hidintUpdate_UriageComment_WeekFlg",0)
    apintUpdate_UriageComment_MonthFlg = apRequestDataMap.GetInt("hidintUpdate_UriageComment_MonthFlg", 0)
    apintUpdate_UriageMeisaiFlg        = apRequestDataMap.GetBool("hidintUpdate_UriageMeisaiFlg")
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL

    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If

    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    objConn.BeginTrans
    If afMain_Update() Then
        objConn.CommitTrans
    Else
        objConn.RollbackTrans
        apintResultCode = G_CON_RESULT_CODE_NG
    End If

    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase


    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Call asCreateJSON_MeisaiUpdate()
    Set apRequestDataMap = Nothing

Function afMain_Update()
'************************************************************************
'*  関数名      : Function afMain_Update()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
Dim xIdx
    afMain_Update = False
    
    Call csMonitorLog("kensakuAjax_update.asp", "afMain_Update:BEGIN")
    
    '--------------------------------------------------------
    ' ヘッダーテーブル新規登録・更新チェック
    '--------------------------------------------------------
    Select Case afValidate_Exist_HeaderF()
    Case SQL_NG
        Exit Function
    Case SQL_DATA_NONE
        '--------------------------------------------------------
        ' ヘッダーテーブルの登録
        '--------------------------------------------------------
        Call csMonitorLog("kensakuAjax_update.asp", "afInsertHeaderTable")
        If Not afInsertHeaderTable() Then
            Exit Function
        End If
    Case Else
        '--------------------------------------------------------
        ' ヘッダーテーブルの更新
        '--------------------------------------------------------
        Call csMonitorLog("kensakuAjax_update.asp", "afUpdateHeaderTable")
        If Not afUpdateHeaderTable() Then
            Exit Function
        End If
    End Select
    
    For xIdx = 1 To 3
        '--------------------------------------------------------
        ' 売上コメント実テーブルの削除
        '--------------------------------------------------------
        If Not afDeleteUriageComment(xIdx) Then
            Exit Function
        End If

        '--------------------------------------------------------
        ' 売上コメント実テーブルの登録
        '--------------------------------------------------------
        Call csMonitorLog("kensakuAjax_update.asp", "afInsertUriageComment")
        If Not afInsertUriageComment(xIdx) Then
            Exit Function
        End If
    Next
    
    If apintUpdate_UriageMeisaiFlg Then
	    '--------------------------------------------------------
	    ' 営業日報_明細ファイルの削除
	    '--------------------------------------------------------
	    If Not afDeleteUriageMeisaiTable() Then
	        Exit Function
	    End If

	    '--------------------------------------------------------
	    ' 営業日報_明細ファイルの登録
	    '--------------------------------------------------------
	    Call csMonitorLog("kensakuAjax_update.asp", "afInsertUriageMeisaiTable")
	     If Not afInsertUriageMeisaiTable() Then
	        Exit Function
	    End If
	End If

    Call csMonitorLog("kensakuAjax_update.asp", "afMain_Update:END" & vbCrLf)

    afMain_Update = True
End Function

Function afInsertHeaderTable()
'************************************************************************
'*  関数名      : Function afInsertHeaderTable
'*  機能概要    : ヘッダーテーブルの登録
'*  引数        :
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xUpdateTime

    afInsertHeaderTable = False
    xUpdateTime = cfSetDatetime()

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " INSERT INTO A_営業日報_ﾍｯﾀﾞｰF "
    xSql = xSql & "       ( "
    xSql = xSql & "         企業CD "
    xSql = xSql & "       , 店舗CD "
    xSql = xSql & "       , 売上日 "
    xSql = xSql & "       , 記入者企業CD "
    xSql = xSql & "       , 記入者ﾕｰｻﾞID "
    xSql = xSql & "       , 更新日付 "
    xSql = xSql & "       ) "
    xSql = xSql & " VALUES "
    xSql = xSql & "       ( "
    xSql = xSql & "         ? "
    xSql = xSql & "       , ? "
    xSql = xSql & "       , ? "
    xSql = xSql & "       , ? "
    xSql = xSql & "       , ? "
    xSql = xSql & "       , ? "
    xSql = xSql & "       ) "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)          '店舗CD, numeric(4, 0)
    Call xParameterList.AddVarchar(apdateUriageDate, 10)        '売上日, varchar(10)
    Call xParameterList.AddNumeric(aplngAllLogonKigyoCd, 8, 0)  '更新ﾕｰｻﾞ企業CD, numeric(8, 0)
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)         'ﾕｰｻﾞID, varchar(8)
    Call xParameterList.AddVarchar(xUpdateTime, 19)             '更新日付, varchar(19)

    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertHeaderTable(kensaku_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
        Set xParameterList = Nothing
        Exit Function
    End If

    Set xParameterList = Nothing
    afInsertHeaderTable = True

End Function

Function afUpdateHeaderTable()
'************************************************************************
'*  関数名      : Function afUpdateHeaderTable
'*  機能概要    : ヘッダーテーブルの更新
'*  引数        :
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xUpdateTime

    afUpdateHeaderTable = False
    xUpdateTime = cfSetDatetime()

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " UPDATE A_営業日報_ﾍｯﾀﾞｰF "
    xSql = xSql & "    SET 記入者企業CD = ? "
    xSql = xSql & "       , 記入者ﾕｰｻﾞID = ? "
    xSql = xSql & "       , 更新日付 = ?"
    Call xParameterList.AddNumeric(aplngAllLogonKigyoCd, 8, 0)  '更新ﾕｰｻﾞ企業CD, numeric(8, 0)
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)         'ﾕｰｻﾞID, varchar(8)
    Call xParameterList.AddVarchar(xUpdateTime, 19)             '更新日付, varchar(19)
    xSql = xSql & " WHERE 企業CD = ? "
    xSql = xSql & "   AND 店舗CD = ? "
    xSql = xSql & "   AND 売上日 = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)          '店舗CD, numeric(4, 0)
    Call xParameterList.AddVarchar(apdateUriageDate, 10)        '売上日, varchar(10)

    'UPDATE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateHeaderTable(kensaku_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
        Set xParameterList = Nothing
        Exit Function
    End If

    Set xParameterList = Nothing
    afUpdateHeaderTable = True

End Function

Function afDeleteUriageComment(ByVal vColKbn)
'************************************************************************
'*  関数名      : Function afDeleteUriageComment
'*  機能概要    : テーブルの削除（売上コメント）
'*  引数        : vColKbn : 列区分
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xUpdateTime
    
     Select Case vColKbn
        Case P_CON_COLKBN_DAY
        '日ｺﾒﾝﾄ
            If apintUpdate_UriageComment_DayFlg = 0 Then
                afDeleteUriageComment = True
                Exit Function
            End If
        Case P_CON_COLKBN_WEEK
        '週ｺﾒﾝﾄ
            If apintUpdate_UriageComment_WeekFlg = 0 Then
                afDeleteUriageComment = True
                Exit Function
            End If
        Case P_CON_COLKBN_MONTH
        '月ｺﾒﾝﾄ
            If apintUpdate_UriageComment_MonthFlg = 0 Then
                afDeleteUriageComment = True
                Exit Function
            End If
    End Select
    
    xUpdateTime = cfSetDatetime()

    afDeleteUriageComment = False
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    Select Case vColKbn
        Case P_CON_COLKBN_DAY
        '日ｺﾒﾝﾄ
            xSql = xSql & " DELETE FROM A_営業日報_ｺﾒﾝﾄ_日F "

        Case P_CON_COLKBN_WEEK
        '週ｺﾒﾝﾄ
            xSql = xSql & " DELETE FROM A_営業日報_ｺﾒﾝﾄ_週F "
        Case P_CON_COLKBN_MONTH
        '月ｺﾒﾝﾄ
            xSql = xSql & " DELETE FROM A_営業日報_ｺﾒﾝﾄ_月F "
    End Select
    xSql = xSql & "  WHERE 企業CD = ? "
    xSql = xSql & "    AND 店舗CD = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)            '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)            '店舗CD, numeric(4, 0)
    Select Case vColKbn
        Case P_CON_COLKBN_DAY
        '日ｺﾒﾝﾄ
            xSql = xSql & "    AND 売上日 = ? "
            Call xParameterList.AddVarchar(apdateUriageDate, 10)          '売上日, varchar(10)
        Case P_CON_COLKBN_WEEK
        '週ｺﾒﾝﾄ
            xSql = xSql & "    AND 週開始日 = ? "
            Call xParameterList.AddVarchar(apstrStartDay_Week, 10)        '週開始日, varchar(10)
        Case P_CON_COLKBN_MONTH
        '月ｺﾒﾝﾄ
            xSql = xSql & "    AND 月開始日 = ? "
            Call xParameterList.AddVarchar(apstrStartDay_Month, 10)     '月開始日, varchar(10)
    End Select

    'DELETE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteUriageComment(kensakuAjax_update_uriagecomment.asp)", apstrLogName, apblnConst_DebugMode) Then
        Set xParameterList = Nothing
        Exit Function
    End If

    Set xParameterList = Nothing

    afDeleteUriageComment = True

End Function

Function afInsertUriageComment(vColKbn)
'************************************************************************
'*  関数名      : Function afInsertUriageComment
'*  機能概要    : テーブルの登録（売上コメント）
'*  引数        : vColKbn : 列区分
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xUpdateTime

     Select Case vColKbn
        Case P_CON_COLKBN_DAY
        '日ｺﾒﾝﾄ
            If apintUpdate_UriageComment_DayFlg = 0 Then
                afInsertUriageComment = True
                Exit Function
            End If
        Case P_CON_COLKBN_WEEK
        '週ｺﾒﾝﾄ
            If apintUpdate_UriageComment_WeekFlg = 0 Then
                afInsertUriageComment = True
                Exit Function
            End If
        Case P_CON_COLKBN_MONTH
        '月ｺﾒﾝﾄ
            If apintUpdate_UriageComment_MonthFlg = 0 Then
                afInsertUriageComment = True
                Exit Function
            End If
    End Select
    
    xUpdateTime = cfSetDatetime()

    afInsertUriageComment = False
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    Select Case vColKbn
        Case P_CON_COLKBN_DAY
        '日ｺﾒﾝﾄ
            xSql = xSql & " INSERT INTO A_営業日報_ｺﾒﾝﾄ_日F "
        Case P_CON_COLKBN_WEEK
        '週ｺﾒﾝﾄ
            xSql = xSql & " INSERT INTO A_営業日報_ｺﾒﾝﾄ_週F "
        Case P_CON_COLKBN_MONTH
        '月ｺﾒﾝﾄ
            xSql = xSql & " INSERT INTO A_営業日報_ｺﾒﾝﾄ_月F "
    End Select
    xSql = xSql & "  ( "
    xSql = xSql & "     企業CD "
    xSql = xSql & "   , 店舗CD "
    Select Case vColKbn
        Case P_CON_COLKBN_DAY
        '日ｺﾒﾝﾄ
            xSql = xSql & "   , 売上日 "
        Case P_CON_COLKBN_WEEK
        '週ｺﾒﾝﾄ
            xSql = xSql & "   , 週開始日 "
            xSql = xSql & "   , 週終了日 "
        Case P_CON_COLKBN_MONTH
        '月ｺﾒﾝﾄ
            xSql = xSql & "   , 月開始日 "
            xSql = xSql & "   , 月終了日 "
    End Select
    xSql = xSql & "   , ｺﾒﾝﾄ1"
    xSql = xSql & "   , ｺﾒﾝﾄ2"
    xSql = xSql & "   , ｺﾒﾝﾄ3"
    xSql = xSql & "   , ｺﾒﾝﾄ4"
    xSql = xSql & "   , ｺﾒﾝﾄ5"
    xSql = xSql & "   , ｺﾒﾝﾄ6"
    xSql = xSql & "   , 更新ﾕｰｻﾞ企業CD"
    xSql = xSql & "   , ﾕｰｻﾞID"
    xSql = xSql & "   , 更新日付"
    xSql = xSql & "  ) "

    xSql = xSql & " SELECT "
    xSql = xSql & "     企業CD "
    xSql = xSql & "   , 店舗CD "
    Select Case vColKbn
        Case P_CON_COLKBN_DAY
        '日ｺﾒﾝﾄ
            xSql = xSql & "   , 売上日 "
        Case P_CON_COLKBN_WEEK
        '週ｺﾒﾝﾄ
            xSql = xSql & "   , 週開始日 "
            xSql = xSql & "   , 週終了日 "
        Case P_CON_COLKBN_MONTH
        '月ｺﾒﾝﾄ
            xSql = xSql & "   , 月開始日 "
            xSql = xSql & "   , 月終了日 "
    End Select
    xSql = xSql & "   , ｺﾒﾝﾄ1"
    xSql = xSql & "   , ｺﾒﾝﾄ2"
    xSql = xSql & "   , ｺﾒﾝﾄ3"
    xSql = xSql & "   , ｺﾒﾝﾄ4"
    xSql = xSql & "   , ｺﾒﾝﾄ5"
    xSql = xSql & "   , ｺﾒﾝﾄ6"
    xSql = xSql & "   , ? "
    xSql = xSql & "   , ? "
    xSql = xSql & "   , ? "
    Call xParameterList.AddNumeric(aplngAllLogonKigyoCd, 8, 0)    '更新ﾕｰｻﾞ企業CD, numeric(8, 0)
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)           'ﾕｰｻﾞID, varchar(8)
    Call xParameterList.AddVarchar(xUpdateTime, 19)               '更新日付, varchar(19)
    Select Case vColKbn
        Case P_CON_COLKBN_DAY
        '日ｺﾒﾝﾄ
            xSql = xSql & " FROM WTA_営業日報_ｺﾒﾝﾄ_日F "
        Case P_CON_COLKBN_WEEK
        '週ｺﾒﾝﾄ
            xSql = xSql & " FROM WTA_営業日報_ｺﾒﾝﾄ_週F "
        Case P_CON_COLKBN_MONTH
        '月ｺﾒﾝﾄ
            xSql = xSql & " FROM WTA_営業日報_ｺﾒﾝﾄ_月F "
    End Select
    xSql = xSql & " WHERE SESSIONID = ? "
    xSql = xSql & "   AND 作成日時 = ? "
    xSql = xSql & "   AND ｻｰﾊﾞｰ名 = ? "
    xSql = xSql & "   AND 企業CD = ? "
    xSql = xSql & "   AND 店舗CD = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
	Call xParameterList.AddVarchar(cfGetServerName(), 20)           'サーバ名, varchar(19)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)              '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)              '店舗CD, Numeric(4,0)
    Select Case vColKbn
        Case P_CON_COLKBN_DAY
        '日ｺﾒﾝﾄ
             xSql = xSql & "  AND 売上日 = ? "
             Call xParameterList.AddVarchar(apdateUriageDate, 10)   '売上日, varchar(10)
         Case P_CON_COLKBN_WEEK
        '週ｺﾒﾝﾄ
            xSql = xSql & "   AND 週開始日 = ? "
            Call xParameterList.AddVarchar(apstrStartDay_Week, 10)  '週開始日, varchar(10)
        Case P_CON_COLKBN_MONTH
        '月ｺﾒﾝﾄ
            xSql = xSql & "   AND 月開始日 = ? "
            Call xParameterList.AddVarchar(apstrStartDay_Month, 10) '月開始日, varchar(10)
    End Select
    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertUriageComment(kensakuAjax_update_uriagecomment.asp)", apstrLogName, apblnConst_DebugMode) Then
        Set xParameterList = Nothing
        Exit Function
    End If

    Set xParameterList = Nothing

    afInsertUriageComment = True

End Function

Function afDeleteUriageMeisaiTable()
'************************************************************************
'*  関数名      : Function afDeleteUriageMeisaiTable
'*  機能概要    : 営業日報_明細ファイルの削除
'*  引数        : ByVal vIdx : 行INDEX
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount

    afDeleteUriageMeisaiTable = False
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " DELETE FROM A_営業日報_明細F "
    xSql = xSql & " WHERE 企業CD = ? "
    xSql = xSql & "   AND 店舗CD = ? "
    xSql = xSql & "   AND 売上日 = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)          '店舗CD, numeric(4, 0)
    Call xParameterList.AddVarchar(apdateUriageDate, 10)        '売上日, varchar(10)

    'DELETE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteUriageMeisaiTable(kensakuAjax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
        Set xParameterList = Nothing
        Exit Function
    End If

    Set xParameterList = Nothing

    afDeleteUriageMeisaiTable = True

End Function

Function afInsertUriageMeisaiTable()
'************************************************************************
'*  関数名      : Function afInsertUriageMeisaiTable
'*  機能概要    : 営業日報_明細ファイルの登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xlngRecordCnt
    Dim xIdx

    afInsertUriageMeisaiTable = False

    xlngRecordCnt = apRequestDataMap.GetInt("intUriageMeisaiCnt",-1)   '売上明細件数

        For xIdx = 0 To xlngRecordCnt - 1
            If Not afInsertUriageMeisaiTable_Sub(xIdx) Then
                Exit Function
            End If
        Next

    afInsertUriageMeisaiTable = True

End Function


Function afInsertUriageMeisaiTable_Sub(ByVal vIdx)
'************************************************************************
'*  関数名      : Function afInsertUriageMeisaiTable_Sub
'*  機能概要    : 営業日報_明細ファイルの登録(レコード単位の処理)
'*  引数        : ByVal vIdx : 行INDEX
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount

    '登録項目
    Dim xintKoumokuId
    Dim xstrFreeSettingFlg
    Dim xintMenuGroup
    Dim xintMenuBumon
    Dim xstrMenuCd
    Dim xstrItemName
    Dim xstrTani
    Dim xlngSuryoText
    Dim xintHyojijun
    Dim xUpdateTime

    afInsertUriageMeisaiTable_Sub = False

    xUpdateTime = cfSetDatetime()
    xintKoumokuId       = apRequestDataMap.GetInt("intUriageMeisaiKoumokuId_" & vIdx, 0)
    xstrFreeSettingFlg  = apRequestDataMap.GetStr("intUriageMeisaiFreeSettingFlg_" & vIdx)
    xintMenuGroup       = apRequestDataMap.GetInt("intUriageMeisaiMenuGroup_" & vIdx, 0)
    xintMenuBumon       = apRequestDataMap.GetInt("intUriageMeisaiMenuBumon_" & vIdx, 0)
    xstrMenuCd          = apRequestDataMap.GetStr("strUriageMeisaiMenuCd_" & vIdx)
    xstrItemName        = apRequestDataMap.GetStr("strUriageMeisaiItemName_" & vIdx)
    xstrTani            = apRequestDataMap.GetStr("strUriageMeisaiTani_" & vIdx)
    xlngSuryoText       = apRequestDataMap.GetLng("lngUriageMeisaiSuryoText_" & vIdx, NULL)
    xintHyojijun        = apRequestDataMap.GetInt("intUriageMeisaiHyojijun_" & vIdx, 0)

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO A_営業日報_明細F"
    xSql = xSql & "    ( "
    xSql = xSql & "       企業CD "
    xSql = xSql & "     , 店舗CD "
    xSql = xSql & "     , 売上日 "
    xSql = xSql & "     , 明細項目ID "
    xSql = xSql & "     , 自由設定項目ﾌﾗｸﾞ "
    If xstrFreeSettingFlg = "False" Then
    '【自由設定】以外
        xSql = xSql & " , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
        xSql = xSql & " , ﾒﾆｭｰ部門CD "
        xSql = xSql & " , ﾒﾆｭｰCD "
        xSql = xSql & " , 単位名称 "
    Else
    '【自由設定】
        xSql = xSql & " , 項目名称 "
        xSql = xSql & " , 単位名称 "
        xSql = xSql & " , 数量 "
    End If
    xSql = xSql & "     , 表示順 "
    xSql = xSql & "     , 更新ﾕｰｻﾞ企業CD "
    xSql = xSql & "     , ﾕｰｻﾞID "
    xSql = xSql & "     , 更新日付 "
    xSql = xSql & "    ) "
    xSql = xSql & " VALUES "
    xSql = xSql & "    ( "
    xSql = xSql & "       ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD, numeric(8, 0)
    xSql = xSql & "     , ? "
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)          '店舗CD, numeric(4, 0)
    xSql = xSql & "     , ? "
    Call xParameterList.AddVarchar(apdateUriageDate, 10)        '売上日, varchar(10)
    xSql = xSql & "     , ? "
    Call xParameterList.AddNumeric(xintKoumokuId, 2, 0)         '明細項目ID, numeric(2, 0)
    xSql = xSql & "     , ? "
    Call xParameterList.AddVarchar(xstrFreeSettingFlg, 7)       '自由設定項目ﾌﾗｸﾞ, varchar(7)
    If xstrFreeSettingFlg = "False" Then
    '【自由設定】以外
        xSql = xSql & " , ? "
        Call xParameterList.AddNumeric(xintMenuGroup, 4, 0)      'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, numeric(4, 0)
        xSql = xSql & " , ? "
        Call xParameterList.AddNumeric(xintMenuBumon, 4, 0)      'ﾒﾆｭｰ部門CD, numeric(4, 0)
        xSql = xSql & " , ? "
        Call xParameterList.AddVarchar(xstrMenuCd, 20)           'ﾒﾆｭｰCD, varchar(20)
        xSql = xSql & " , ? "
        Call xParameterList.AddVarchar(xstrTani, 8)              '単位名称, varchar(8)
    Else
    '【自由設定】
        xSql = xSql & " , ? "
        Call xParameterList.AddVarchar(xstrItemName, 50)         '項目名称, varchar(50)
        xSql = xSql & " , ? "
        Call xParameterList.AddVarchar(xstrTani, 8)              '単位名称, varchar(8)
        xSql = xSql & " , ? "
        Call xParameterList.AddNumeric(xlngSuryoText, 8, 0)      '数量, numeric(8, 0)
    End If
    xSql = xSql & "    , ? "
    Call xParameterList.AddNumeric(xintHyojijun, 2, 0)           '表示順, numeric(2, 0)
    xSql = xSql & "     , ? "
    Call xParameterList.AddNumeric(aplngAllLogonKigyoCd, 8, 0)   '更新ﾕｰｻﾞ企業CD, numeric(8, 0)
    xSql = xSql & "     , ? "
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)          'ﾕｰｻﾞID, varchar(8)
    xSql = xSql & "     , ? "
    Call xParameterList.AddVarchar(xUpdateTime, 19)              '更新日付, varchar(19)
    xSql = xSql & "    ) "


    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertUriageMeisaiTable_Sub(kensakuAjax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
        Set xParameterList = Nothing
        Exit Function
    End If

    Set xParameterList = Nothing

    afInsertUriageMeisaiTable_Sub = True

End Function

Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xMessage
    Select Case apintResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        '"更新が終了しました。"
        xMessage = MSG_INF003
    Case Else
        '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
        xMessage = MSG_ERR001
    End Select

    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "intResultCode"    : <% cwStr(apintResultCode) %>
,"strResultMessage" : "<% Response.Write xMessage %>"
}
<%
End Sub
%>
