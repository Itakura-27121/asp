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
'*  ファイル名  : kensakuAjax_verifyDuplication.asp
'*  機能概要    : レイアウト名重複チェックのajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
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
    aplngLayoutCode      = apRequestDataMap.GetLng("lngLayoutCode", 0)
    apstrLayoutName      = apRequestDataMap.GetStr("strLayoutName")
    aplngResultCode      = G_CON_RESULT_CODE_SUCCESSFUL
    Call csWriteDebugLog("(kensakuAjax_verifyDuplication.asp)", "apstrLayoutName＝" & apstrLayoutName)
    
    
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
    
    'レイアウト名重複チェック
    Call afVerifyDuplication()
    
End Sub

Function afVerifyDuplication()
'************************************************************************
'*  関数名      : Function afVerifyDuplication
'*  機能概要    : レイアウト名重複チェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afVerifyDuplication = False
    
    Set xParameterList = New ParameterList
    'SQL文(レイアウトCD取得)
    xSql = ""
    xSql = xSql & "SELECT * FROM [M_調理工程帳票レイアウト] WITH(NOLOCK)"
    xSql = xSql & " WHERE [レイアウトCD] <> ?"
    xSql = xSql & " AND [レイアウト名称] = ?"
    xSql = xSql & " AND [企業CD] IN (0, ?)"
    Call xParameterList.AddNumeric(aplngLayoutCode, 8, 0)   'レイアウトCD, numeric(8,0)
    Call xParameterList.AddVarchar(apstrLayoutName, 50)     'レイアウト名称, varchar(50)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD:Numeric(8, 0)
    
    'SELECT実行
    Set xDBResult = cfIsExistData(xSql, xParameterList, "afVerifyDuplication(kensakuAjax_verifyDuplication.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '重複してしまう
        aplngResultCode = G_CON_RESULT_CODE_DUPLICATE
    Case SQL_DATA_NONE
        'ＯＫ
        aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afVerifyDuplication = True
    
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
    Case Else
        xMessage = Replace(afGetMessage(aplngResultCode), "<br>", "\n")
    End Select
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "lngResultCode"     : <% cwStr(aplngResultCode) %>
,"strResultMessage"  : "<% Response.Write xMessage %>"
}
<%
End Sub
%>
