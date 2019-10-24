<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfk40/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_update.asp
'*  機能概要    : 明細更新処理時のajax処理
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
    apstrWorkCreateDate         = apRequestDataMap.GetStr("strWorkCreateDate")
    aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE

    
    Call csCollectOperationLog("明細更新")
    
    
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
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    
    'トランザクション前処理
    If Not afPreTransLogic() Then
        Exit Sub
    End If
    
    'トランザクション主処理 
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
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    
    afPreTransLogic = False
    
    '--------------------------------------------------------
    ' 画面の内容をワークテーブルに反映
    '--------------------------------------------------------
    If Not afUpdateWork_Input() Then
        Exit Function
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
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    
    afMainTransLogic = False
    
    '--------------------------------------------------------
    ' 実テーブルの更新・削除
    '--------------------------------------------------------
    If Not afUpdateTable() Then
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
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    
    afPostTransLogic = False
    
    '何か処理あれば
    If False Then
        'エラー時は必要に応じてaplngResultCodeにエラーコードを設定すること
        Exit Function
    End If
    
    afPostTransLogic = True
    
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
    
    xlngRecordCnt = apRequestDataMap.GetLng("lngRecordCnt", 0)
    Call csOutputLogDebug("afUpdateWork_Input(kensakuAjax_update.asp)", err.Description & ":xlngRecordCnt=" & xlngRecordCnt, agblnDebugMode)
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
    Dim xstrMenuCode
    Dim xlngKanriTaisyo
    Dim xlngMochikomiAri
    Dim xlngMochidashiAri
    Dim xstrSyokuzaiCode
    Dim xstrSyokuzaiName
    Dim xKanriKubun
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_Input_Sub = False
    
    xstrMenuCode         = apRequestDataMap.GetStrNullToDefault("lngMenuCode_" & vIdx, "")
    xlngKanriTaisyo      = apRequestDataMap.GetInt("lngKanriTaisyo_" & vIdx, 0)
    xlngMochikomiAri     = apRequestDataMap.GetLng("blnMochikomiAri_" & vIdx, 0)
    xlngMochidashiAri    = apRequestDataMap.GetInt("blnMochidashiAri_" & vIdx, 0)
    xstrSyokuzaiCode     = apRequestDataMap.GetStrNullToDefault("hidSyokuzaiCode_" & vIdx, "")
    xstrSyokuzaiName     = apRequestDataMap.GetStrNullToDefault("hidSyokuzaiName_" & vIdx, "")
    
    xKanriKubun = xlngKanriTaisyo
    If xlngKanriTaisyo = P_CON_KANRITAISYO_TENPOSEISAN Then
        If xlngMochikomiAri = 1 Then
            xKanriKubun = P_CON_KANRITAISYO_TENPOSEISANMOCHIKOMI
        End If
        If xlngMochidashiAri = 1 Then
            xKanriKubun = P_CON_KANRITAISYO_TENPOSEISANMOCHIDASHI
        End If
    End If

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WM_生産管理対象ﾒﾆｭｰ] SET"
    xSql = xSql & " [管理区分] = ?"
    Call xParameterList.AddNumeric(xKanriKubun, 1, 0)           '管理区分, numeric(1, 0)
    xSql = xSql & ",[持込み用食材CD] = ?"
    Call xParameterList.AddVarchar(xstrSyokuzaiCode, 13)        '食材CD, varchar(13)
    xSql = xSql & ",[食材名称] = ?"
    Call xParameterList.AddVarchar(xstrSyokuzaiName, 50)        '食材名称, varchar(50)
    xSql = xSql & " WHERE [SESSIONID] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    xSql = xSql & " AND [作成日時] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    xSql = xSql & " AND [ｻｰﾊﾞｰ名] = ?"
    Call xParameterList.AddVarchar(apstrServerName, 20)         'ｻｰﾊﾞｰ名   , varchar(20)
    xSql = xSql & " AND [ﾒﾆｭｰCD] = ?"
    Call xParameterList.AddVarchar(xstrMenuCode, 14)            'ﾒﾆｭｰCD, varchar(14)
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_Input_Sub(kensakuAjax_update.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_Input_Sub = True
    Case Else
        'SQL_NG
        afUpdateWork_Input_Sub = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afUpdateTable()
'************************************************************************
'*  関数名      : Function afUpdateTable
'*  機能概要    : 実テーブルの更新・削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afUpdateTable = False

    Set xParameterList = New ParameterList
    'ワークとキー項目が一致する本テーブルデータを一旦削除
    xSql = ""
    xSql = xSql & "DELETE [M_生産管理対象ﾒﾆｭｰ]"
    xSql = xSql & " FROM [M_生産管理対象ﾒﾆｭｰ] "
    xSql = xSql & " INNER JOIN "
    xSql = xSql & "(SELECT * FROM [WM_生産管理対象ﾒﾆｭｰ]"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [ｻｰﾊﾞｰ名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID,20)        'SESSIONID,Varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate,19)      '作成日時 ,Varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'ｻｰﾊﾞｰ名  ,varchar(20)
    xSql = xSql & ") AS WM_生産管理対象ﾒﾆｭｰ"
    xSql = xSql & " ON  M_生産管理対象ﾒﾆｭｰ.[企業CD] = WM_生産管理対象ﾒﾆｭｰ.[企業CD]"
    xSql = xSql & " AND M_生産管理対象ﾒﾆｭｰ.[店舗CD] = WM_生産管理対象ﾒﾆｭｰ.[店舗CD]"
    xSql = xSql & " AND M_生産管理対象ﾒﾆｭｰ.[ﾒﾆｭｰCD] = WM_生産管理対象ﾒﾆｭｰ.[ﾒﾆｭｰCD]"

    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateTable(kensakuAjax_update.asp)")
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

    xParameterList.clear()

    'ワークの「管理区分>0」のメニューデータを本テーブルに登録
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
    xSql = xSql & "  [企業CD]"
    xSql = xSql & " ,[店舗CD]"
    xSql = xSql & " ,[ﾒﾆｭｰCD]"
    xSql = xSql & " ,[管理区分]"
    xSql = xSql & " ,[持込み用食材CD]"
    xSql = xSql & " ,?"
    xSql = xSql & " ,?"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)         'ﾕｰｻﾞID    , varchar(8)
    Call xParameterList.AddVarchar(cfSetDatetime(), 20)         '更新日付  , varchar(19)
    xSql = xSql & " FROM [WM_生産管理対象ﾒﾆｭｰ]"
    xSql = xSql & " WHERE SESSIONID=?"
    xSql = xSql & "   AND 作成日時=?"
    xSql = xSql & "   AND ｻｰﾊﾞｰ名=?"
    xSql = xSql & "   AND 管理区分>0"
    Call xParameterList.AddVarchar(Session.SessionID,20)        'SESSIONID,Varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate,19)      '作成日時 ,Varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'ｻｰﾊﾞｰ名  ,varchar(20)

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateTable(kensakuAjax_update.asp)")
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

    xParameterList.clear()
    Set xParameterList = Nothing

    afUpdateTable = True
    
End Function


Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    Dim xMessage
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        '"更新が終了しました。"
        xMessage = MSG_INF003
    Case G_CON_RESULT_CODE_UPDATED_OTHER
        '"他ユーザからの更新があったため更新できませんでした。<br />検索処理から再度行ってください。"
        xMessage = MSG_ERR052
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"現在アクセスが集中しているか、・・・・"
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
