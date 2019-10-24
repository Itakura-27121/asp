<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfk80/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_requestPreview.asp
'*  機能概要    : プレビュー要求のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim apblnIsCopy     'True:複写、False:編集
    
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
    aplngLayoutCode      = apRequestDataMap.GetLng("lngLayoutCode", 0)
    apstrLayoutName      = apRequestDataMap.GetStr("strLayoutName")
    aplngBaseLayoutCode  = apRequestDataMap.GetLng("lngBaseLayoutCode", 0)
    apstrWorkCreateDate  = apRequestDataMap.GetStr("strWorkCreateDate")
    aplngResultCode      = G_CON_RESULT_CODE_SUCCESSFUL
    
    Call csCollectOperationLog("プレビュー要求")
    
    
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
    Call asCreateJSON_Result()
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    
    If apstrWorkCreateDate = "" Then
        apblnIsCopy = False
        apstrWorkCreateDate  = cfSetDatetime()
        'ワークテーブル[WM_調理工程帳票レイアウト]・[WM_調理工程帳票レイアウト詳細]の作成
        If Not afInsertWork() Then
            Exit Sub
        End If
        'ワークテーブル[WM_調理工程帳票レイアウト]・[WM_調理工程帳票レイアウト詳細]の存在チェック
        If Not afSelectExistsWork() Then
            Exit Sub
        End If
    Else
        '画面入力内容をワークテーブルに反映する。
        If Not afUpdateWork() Then
            Exit Sub
        End If
    End If
    
End Sub

Function afSelectExistsWork()
'************************************************************************
'*  関数名      : Function afSelectExistsWork
'*  機能概要    : ワークテーブル[WM_調理工程帳票レイアウト]・[WM_調理工程帳票レイアウト詳細]情報の取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afSelectExistsWork = False
    
    Set xParameterList = New ParameterList
    'SQL文(ワークテーブル[WM_調理工程帳票レイアウト]情報の取得)
    xSql = ""
    xSql = xSql & "SELECT * FROM [WM_調理工程帳票レイアウト] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    
    'SELECT実行
    Set xDBResult = cfIsExistData(xSql, xParameterList, "afSelectExistsWork(kensakuAjax_requestPreview.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        'OK
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_UPDATED_OTHER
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
    xParameterList.Clear()
    
    'SQL文(ワークテーブル[WM_調理工程帳票レイアウト詳細]情報の取得)
    xSql = ""
    xSql = xSql & "SELECT TOP 1 * FROM [WM_調理工程帳票レイアウト詳細] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    
    'SELECT実行
    Set apLayoutDetailDBResult = cfSelectArrayData(xSql, xParameterList, "afSelectExistsWork(kensakuAjax_requestPreview.asp)")
    Select Case apLayoutDetailDBResult.Code
    Case SQL_SUCCESS
        'OK
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_UPDATED_OTHER
        Set xParameterList = Nothing
    Case Else
        'SQL_NG
        If apLayoutDetailDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afSelectExistsWork = True
    
End Function

Sub asCreateJSON_Result()
'************************************************************************
'*  関数名      : Sub asCreateJSON_Result()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xMessage
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        xMessage = ""
    Case G_CON_RESULT_CODE_UPDATED_OTHER
        xMessage = "レイアウト「" & apstrLayoutName & "」は他のユーザによって削除済みです。"
    Case Else
        xMessage = afGetMessage(aplngResultCode)
    End Select
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "lngResultCode"     : <% cwStr(aplngResultCode) %>
,"strResultMessage"  : "<% Response.Write xMessage %>"
,"strWorkCreateDate" : "<% cwStr(apstrWorkCreateDate) %>"
}
<%
End Sub
%>
