<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfk90/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_regist.asp
'*  機能概要    : 登録処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 17.2.20 新規作成 by酒匂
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
    agstrLogName         = apRequestDataMap.GetStr("strLogName")
    aplngRegistMode      = apRequestDataMap.GetLng("lngRegistMode", 9)
    aplngTenpoCode       = apRequestDataMap.GetLng("lngTenpoCode", 0)
    
    aplngBikoRowNumber   = apRequestDataMap.GetLng("hidBikoRowNumber", 0)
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
'*  更新履歴    : Rev 17.2.20 新規作成 by酒匂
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
'*  更新履歴    : Rev 17.2.20 新規作成 by酒匂
'************************************************************************
    Dim xTenpoCodeCopySaki

    afPreTransLogic = False
    
    '複写登録時、複写先店舗CDのチェック
    If aplngRegistMode = P_CON_REGIST_MODE_COPY Then
        xTenpoCodeCopySaki   = cfGetTenpoCd_Param(G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, "", aplngLogonKigyoCd, apRequestDataMap.GetLng("lngTenpoCopy", 0), agblnDebugMode)
        '複写元＝複写先はエラー
        If xTenpoCodeCopySaki = aplngTenpoCode Then
            aplngResultCode = P_CON_RESULT_CODE_TENPO_SAME
            Exit Function
        End If
        aplngTenpoCode = xTenpoCodeCopySaki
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
'*  更新履歴    : Rev 17.2.20 新規作成 by酒匂
'************************************************************************
    Dim xTenpoCodeCopySaki

    afMainTransLogic = False

    
    '--------------------------------------------------------
    ' 重複チェック（新規登録・複写登録時）
    '--------------------------------------------------------
    If aplngRegistMode <> P_CON_REGIST_MODE_UPDATE Then
        If Not afValidate_Exist_ForInsert() Then
            '重複あり or エラー
            Exit Function
        End If
    End If

    
    '--------------------------------------------------------
    ' M_備考の削除（更新時）
    '--------------------------------------------------------
    If aplngRegistMode = P_CON_REGIST_MODE_UPDATE Then
        If Not afDeleteTable() Then
            Exit Function
        End If
    End If

    '--------------------------------------------------------
    ' M_備考への登録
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
'*  更新履歴    : Rev 17.2.20 新規作成 by酒匂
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
'*  更新履歴    : Rev 17.2.20 新規作成 by酒匂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afValidate_Exist_ForInsert = False
      
    Set xParameterList = New ParameterList
    'SQL文
    xSql = "SELECT"
    xSql = xSql & " *"
    xSql = xSql & " FROM [M_備考] WITH(NOLOCK)"
	xSql = xSql & " WHERE [M_備考].[企業CD] = ? "
	xSql = xSql & "   AND [M_備考].[店舗CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)              '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)	             '店舗CD: numeric(4, 0)
    
    Set xDBResult = cfIsExistData(xSql, xParameterList, "afValidate_Exist_ForInsert(kensakuAjax_regist.asp)")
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

Function afDeleteTable()
'************************************************************************
'*  関数名      : Function afDeleteTable
'*  機能概要    : M_備考の削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.20 新規作成 by酒匂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xDBResult

    
    afDeleteTable = False
    
    Set xParameterList = New ParameterList

    xSql = "DELETE FROM [M_備考] "
	xSql = xSql & " WHERE [M_備考].[企業CD] = ? "
	xSql = xSql & "   AND [M_備考].[店舗CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)              '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)	             '店舗CD: numeric(4, 0)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteTable(kensakuAjax_regist.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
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
    

    afDeleteTable = True
    
End Function

Function afInsertTable()
'************************************************************************
'*  関数名      : Function afInsertTable
'*  機能概要    : M_備考への登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.20 新規作成 by酒匂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xDBResult

    Dim xstrBiko_Regist
    Dim xlngHyojijun_Regist
    Dim xblnDelete_Regist
    Dim xIdx
    
    afInsertTable = False
    
    For xIdx =  0 To aplngBikoRowNumber
        xstrBiko_Regist      = apRequestDataMap.GetStr("strBiko_Regist" & xIdx)
        xlngHyojijun_Regist  = apRequestDataMap.GetLng("lngHyojijun_Regist" & xIdx, 9)
        xblnDelete_Regist    = apRequestDataMap.GetStr("blnDelete_Regist" & xIdx)
      
        '削除対象行以外をINSERT
        If xblnDelete_Regist = "false" Then
            Set xParameterList = New ParameterList

            xSql = "INSERT INTO [M_備考] ( "
            xSql = xSql & "     [企業CD] "
            xSql = xSql & "    ,[店舗CD] "
            xSql = xSql & "    ,[備考] "
            xSql = xSql & "    ,[表示順] "
            xSql = xSql & "    ,[ﾕｰｻﾞID] "
            xSql = xSql & "    ,[更新日付] "
            xSql = xSql & ") VALUES ( "
	        xSql = xSql & "    ?,?,?,?,?,?"
            xSql = xSql & ")"
            Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD, numeric(8, 0)
            Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)	    '店舗CD: numeric(4, 0)
	        Call xParameterList.AddVarchar(xstrBiko_Regist, 50)			'備考  : Varchar(50)	
            Call xParameterList.AddNumeric(xlngHyojijun_Regist, 2, 0)	'表示順: numeric(2, 0)
	        Call xParameterList.AddVarchar(apstrLogonUserId, 8)			'ﾕｰｻﾞID…Varchar(8)	
	        Call xParameterList.AddVarchar(cfSetDateTime(), 19)			'更新日付…Varchar(19)	

            Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertTable(kensakuAjax_regist.asp)")
            Select Case xDBResult.Code
            Case SQL_SUCCESS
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
'*  更新履歴    : Rev 17.2.20 新規作成 by酒匂
'************************************************************************
    Dim xMessage
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        If aplngRegistMode <> P_CON_REGIST_MODE_UPDATE Then
            '"登録が終了しました。"
            xMessage = MSG_INF001
        Else
            '"更新が終了しました。"
            xMessage = MSG_INF003
        End If
    Case G_CON_RESULT_CODE_DUPLICATE
        '"店舗コード「{1}」は登録済みです。"
        xMessage = Replace(Replace(MSG_ERR042, "{0}", "店舗"), "{1}", aplngTenpoCode)
    Case P_CON_RESULT_CODE_TENPO_SAME
        '"複写元店舗と同一の店舗は選択できません。"
        xMessage = "複写元店舗と同一の店舗は選択できません。"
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
