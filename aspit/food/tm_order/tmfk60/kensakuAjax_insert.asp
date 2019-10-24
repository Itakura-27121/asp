<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfk60/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_insert.asp
'*  機能概要    : 登録処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
    Dim apShiiresakiGroupCode_Insert    
    Dim apShiiresakiGroupName_Insert
    Dim apSelectShiiresaki
    Dim aplngSelectTenpoCode
    Dim aplngSelectTenpoDisplayCode
    Dim apInsertMode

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
    agstrLogName                         = apRequestDataMap.GetStr("strLogName")
    apShiiresakiGroupCode_Insert         = apRequestDataMap.GetStr("idShiiresakiGroupCode_Insert")          '仕入先ｸﾞﾙｰﾌﾟｺｰﾄﾞ
    apShiiresakiGroupName_Insert         = apRequestDataMap.GetStr("idShiiresakiGroupName_Insert")          '仕入先ｸﾞﾙｰﾌﾟ名
    apSelectShiiresaki                   = apRequestDataMap.GetStr("hidSelectShiiresaki")                   '選択仕入先ｸﾞﾙｰﾌﾟｺｰﾄﾞ
    aplngSelectTenpoDisplayCode          = apRequestDataMap.GetLng("lngTenpo_Insert", aplngLogonTenpoCd)    '選択店舗表示順
    apInsertMode                         = apRequestDataMap.GetLng("hidInsertMode", 1)                      'モード 1:登録 2:更新
    aplngResultCode      = G_CON_RESULT_CODE_NG
    
    Call csCollectOperationLog("明細データ登録")
    
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        'メイン処理呼び出し
        Call asAjaxMain()
        
        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Call asCreateJSON_MeisaiUpdate()
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
    
    'トランザクション前処理
    If Not afPreTransLogic() Then
        Exit Sub
    End If
    
    'トランザクション主処理 ※トランザクション範囲は仕様に合わせて実装を調整すること
    objConn.BeginTrans
    If afMainTransLogic() Then
        objConn.CommitTrans
    Else
        objConn.RollbackTrans
        Exit Sub
    End If
    
    'トランザクション後処理
    If Not afPostTransLogic() Then
        Exit Sub
    End If
    
End Sub

Function afPreTransLogic()
'************************************************************************
'*  関数名      : Function afPreTransLogic()
'*  機能概要    : トランザクション前処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
    
    afPreTransLogic = False
    

    '店舗CD取得
    If Not apblnIsTenpo Then    
        aplngSelectTenpoCode = afGetTenpoCd(aplngLogonKigyoCd, aplngSelectTenpoDisplayCode)
    Else
        aplngSelectTenpoCode = aplngLogonTenpoCd
    End If
    
    afPreTransLogic = True
    
End Function

Function afMainTransLogic()
'************************************************************************
'*  関数名      : Function afMainTransLogic()
'*  機能概要    : トランザクション主処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
    
    afMainTransLogic = False
    
    '--------------------------------------------------------
    ' 重複チェック
    '--------------------------------------------------------
    If apInsertMode = 1 Then
        If Not afValidate_Exist_ForInsert() Then
            '重複あり or エラー
            Exit Function
        End If
    End If
    
    '--------------------------------------------------------
    ' 実テーブルへの登録
    '--------------------------------------------------------
    If Not afInsertTable() Then
        Exit Function
    End If
    
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    afMainTransLogic = True
    
End Function

Function afPostTransLogic()
'************************************************************************
'*  関数名      : Function afPostTransLogic()
'*  機能概要    : トランザクション後処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
    
    afPostTransLogic = False
    
    '何か処理あれば
    If False Then
        'エラー時は必要に応じてaplngResultCodeにエラーコードを設定すること
        Exit Function
    End If
    
    afPostTransLogic = True
    
End Function


Function afValidate_Exist_ForInsert()
'************************************************************************
'*  関数名      : Function afValidate_Exist_ForInsert
'*  機能概要    : 重複チェック
'*  引数        : 無し
'*  戻り値      : True:重複なし(OK)、False:何らかの異常時
'*  備考        :
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
    Dim xlngGroupCode
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afValidate_Exist_ForInsert = False
    
    xlngGroupCode       = apRequestDataMap.GetLng("lngGroupCode_Insert", 0)
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = "SELECT"
    xSql = xSql & " *"
    xSql = xSql & " FROM M_発注用仕入先ｸﾞﾙｰﾌﾟ"
    xSql = xSql & " WHERE M_発注用仕入先ｸﾞﾙｰﾌﾟ.企業CD = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                 '企業CD, numeric(8, 0)
    xSql = xSql & " AND M_発注用仕入先ｸﾞﾙｰﾌﾟ.店舗CD = ?"    
    Call xParameterList.AddNumeric(aplngSelectTenpoCode, 4, 0)              '店舗CD, numeric(4, 0)
    xSql = xSql & " AND M_発注用仕入先ｸﾞﾙｰﾌﾟ.仕入先ｸﾞﾙｰﾌﾟCD = ?"    
    Call xParameterList.AddNumeric(apShiiresakiGroupCode_Insert, 4, 0)      '仕入先ｸﾞﾙｰﾌﾟCD, numeric(4, 0)
    
    Set xDBResult = cfIsExistData(xSql, xParameterList, "afValidate_Exist_ForInsert(kensakuAjax_insert.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '重複あり
        aplngResultCode = G_CON_RESULT_CODE_DUPLICATE
    Case SQL_DATA_NONE
        'OK
        afValidate_Exist_ForInsert = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afInsertTable()
'************************************************************************
'*  関数名      : Function afInsertTable
'*  機能概要    : 実テーブルへの登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xSelectShiiresakiSplit
    Dim xSelectShiiresakiSingle
    Dim xSelectShiiresaki
    Dim xShiiresakiKbn
    Dim xDBResult
    
    afInsertTable = False
        
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & " DELETE FROM M_発注用仕入先ｸﾞﾙｰﾌﾟ "
    xSql = xSql & " WHERE M_発注用仕入先ｸﾞﾙｰﾌﾟ.企業CD = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                 '企業CD, numeric(8, 0)
    xSql = xSql & " AND M_発注用仕入先ｸﾞﾙｰﾌﾟ.店舗CD = ?"    
    Call xParameterList.AddNumeric(aplngSelectTenpoCode, 4, 0)              '店舗CD, numeric(4, 0)
    xSql = xSql & " AND M_発注用仕入先ｸﾞﾙｰﾌﾟ.仕入先ｸﾞﾙｰﾌﾟCD = ?"    
    Call xParameterList.AddNumeric(apShiiresakiGroupCode_Insert, 4, 0)      '仕入先ｸﾞﾙｰﾌﾟCD, numeric(4, 0)

    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertTable(kensakuAjax_insert.asp)")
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
    xParameterList.Clear()
    
    xSelectShiiresakiSplit = split(apSelectShiiresaki, P_CON_DELIMITER)

    For Each xSelectShiiresakiSingle In xSelectShiiresakiSplit

        If xSelectShiiresakiSingle <> "" Then

            If xSelectShiiresakiSingle > 200000000 Then
                xShiiresakiKbn = 2                  '(配送)店舗CD
                xSelectShiiresaki = CLng(xSelectShiiresakiSingle) - 200000000
            Else
                xShiiresakiKbn = 1                  '仕入先CD
                xSelectShiiresaki = CLng(xSelectShiiresakiSingle) - 100000000
            End If
    
            xSql = ""
            xSql = xSql & " INSERT INTO M_発注用仕入先ｸﾞﾙｰﾌﾟ( "
            xSql = xSql & "   企業CD "
            xSql = xSql & "   , 店舗CD "
            xSql = xSql & "   , 仕入先ｸﾞﾙｰﾌﾟCD "
            xSql = xSql & "   , 仕入先CD "
            xSql = xSql & "   , 仕入先区分 "
            xSql = xSql & "   , 仕入先ｸﾞﾙｰﾌﾟ名称 "
            xSql = xSql & "   , ﾕｰｻﾞID "
            xSql = xSql & "   , 更新日付 "
            xSql = xSql & " ) "
            xSql = xSql & " VALUES ( "
            xSql = xSql & "   ? "
            xSql = xSql & "   , ? "
            xSql = xSql & "   , ? "
            xSql = xSql & "   , ? "
            xSql = xSql & "   , ? "
            xSql = xSql & "   , ? "
            xSql = xSql & "   , ? "
            xSql = xSql & "   , ? "
            xSql = xSql & " ) "
    
            Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                 '企業CD, numeric(8, 0)
            Call xParameterList.AddNumeric(aplngSelectTenpoCode, 4, 0)              '店舗CD, numeric(4, 0)
            Call xParameterList.AddNumeric(apShiiresakiGroupCode_Insert, 4, 0)      '仕入先ｸﾞﾙｰﾌﾟCD, numeric(4, 0)
            Call xParameterList.AddNumeric(xSelectShiiresaki, 8, 0)                 '仕入先CD, numeric(8, 0)
            Call xParameterList.AddNumeric(xShiiresakiKbn, 1, 0)                    '仕入先区分, numeric(1, 0)
            Call xParameterList.AddVarchar(apShiiresakiGroupName_Insert, 50)        '仕入先ｸﾞﾙｰﾌﾟ名称, Varchar(50)
            Call xParameterList.AddVarchar(apstrLogonUserId, 8)                     'ﾕｰｻﾞID
            Call xParameterList.AddVarchar(cfFormatDateTime(Now), 19)               'システム日付
    
    
            Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertTable(kensakuAjax_insert.asp)")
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

            xParameterList.Clear()
    
        End If

    Next


    afInsertTable = True
    
End Function


Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
    Dim xMessage
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        '"更新が終了しました。"
        xMessage = MSG_INF001
    Case G_CON_RESULT_CODE_DUPLICATE
        '"コード「{1}」は登録済みです。"
        xMessage = Replace(Replace("店舗コード「{0}」、仕入先グループコード「{1}」はすでに登録済みです。", "{0}", aplngSelectTenpoCode), "{1}", apShiiresakiGroupCode_Insert)
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
        xMessage = MSG_ERR001
    Case Else
        '"サーバーエラーです。"
        xMessage = MSG_ERR057
    End Select
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "lngResultCode"    : <% cwStr(aplngResultCode) %>
,"strResultMessage" : "<% Response.Write xMessage %>"
}
<%
End Sub
%>
