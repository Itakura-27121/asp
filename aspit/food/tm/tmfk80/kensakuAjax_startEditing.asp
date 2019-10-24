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
'*  ファイル名  : kensakuAjax_startEditing.asp
'*  機能概要    : 編集開始時のajax処理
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
    apblnIsCopy          = apRequestDataMap.GetBool("blnIsCopy")
    apstrWorkCreateDate  = cfSetDatetime()
    aplngResultCode      = G_CON_RESULT_CODE_SUCCESSFUL
    Call csWriteDebugLog("(kensakuAjax_startEditing.asp)", "aplngLayoutCode＝" & aplngLayoutCode)
    Call csWriteDebugLog("(kensakuAjax_startEditing.asp)", "apblnIsCopy＝" & apblnIsCopy)
    
    Call csCollectOperationLog("編集開始")
    
    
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
    
    'ワークテーブル[WM_調理工程帳票レイアウト]・[WM_調理工程帳票レイアウト詳細]の作成
    If Not afInsertWork() Then
        Exit Sub
    End If
    
    'ワークテーブル[WM_調理工程帳票レイアウト]・[WM_調理工程帳票レイアウト詳細]情報の取得
    If Not afSelectWork() Then
        Exit Sub
    End If
    
End Sub

Function afSelectWork()
'************************************************************************
'*  関数名      : Function afSelectWork
'*  機能概要    : ワークテーブル[WM_調理工程帳票レイアウト]・[WM_調理工程帳票レイアウト詳細]情報の取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afSelectWork = False
    
    Set xParameterList = New ParameterList
    'SQL文(ワークテーブル[WM_調理工程帳票レイアウト]情報の取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [レイアウトCD]"
    xSql = xSql & ",[レイアウト名称]"
    xSql = xSql & ",[標準レイアウトCD]"
    xSql = xSql & " FROM [WM_調理工程帳票レイアウト] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    
    'SELECT実行
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afSelectWork(kensakuAjax_startEditing.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngLayoutCode     = CLng(xDBResult.RecordTbl(0,0))
        apstrLayoutName     = CStr(xDBResult.RecordTbl(1,0))
        aplngBaseLayoutCode = CLng(xDBResult.RecordTbl(2,0))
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
    xSql = xSql & "SELECT"
    xSql = xSql & " [帳票項目ID]"
    xSql = xSql & ",[項目No]"
    xSql = xSql & ",[項目非表示化]"
    xSql = xSql & ",[表示内容ID]"
    xSql = xSql & ",[帳票項目名]"
    xSql = xSql & ",[表示位置]"
    xSql = xSql & ",[端数処理区分]"
    xSql = xSql & ",[端数処理有効桁数]"
    xSql = xSql & ",[出力書式]"
    xSql = xSql & ",[店舗非表示化]"
    xSql = xSql & ",[未入力時非表示化]"
    xSql = xSql & " FROM [WM_調理工程帳票レイアウト詳細] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    
    'SELECT実行
    Set apLayoutDetailDBResult = cfSelectArrayData(xSql, xParameterList, "afSelectWork(kensakuAjax_startEditing.asp)")
    Select Case apLayoutDetailDBResult.Code
    Case SQL_SUCCESS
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
    
    afSelectWork = True
    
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
    Dim xIdx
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
<%
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
%>
,"lngLayoutCode"     : <% cwStr(aplngLayoutCode) %>
,"strLayoutName"     : "<% cwStr(apstrLayoutName) %>"
,"lngBaseLayoutCode" : <% cwStr(aplngBaseLayoutCode) %>
,"strWorkCreateDate" : "<% cwStr(apstrWorkCreateDate) %>"
,"layoutDetail"      : 
[
<%
        For xIdx = 0 To apLayoutDetailDBResult.RecordCnt - 1
            If xIdx > 0 Then
                Response.Write ","
            End If
%>
{"strColumnId"       : "<% cwStr(apLayoutDetailDBResult.RecordTbl(0, xIdx)) %>"
,"lngColumnNumber"   :  <% cwStr(apLayoutDetailDBResult.RecordTbl(1, xIdx)) %>
,"lngHideColumn"     :  <% cwStr(cfIIf(apLayoutDetailDBResult.RecordTbl(2, xIdx), 1, 0)) %>
,"strContentsType"   : "<% cwStr(apLayoutDetailDBResult.RecordTbl(3, xIdx)) %>"
,"strColumnLabel"    : "<% cwStr(apLayoutDetailDBResult.RecordTbl(4, xIdx)) %>"
,"lngPosition"       :  <% cwStr(apLayoutDetailDBResult.RecordTbl(5, xIdx)) %>
,"lngRoundingMethod" :  <% cwStr(apLayoutDetailDBResult.RecordTbl(6, xIdx)) %>
,"lngRoundingDigit"  :  <% cwStr(apLayoutDetailDBResult.RecordTbl(7, xIdx)) %>
,"lngOutputFormat"   :  <% cwStr(apLayoutDetailDBResult.RecordTbl(8, xIdx)) %>
,"lngHideFromTenpo"  :  <% cwStr(cfIIf(apLayoutDetailDBResult.RecordTbl(9, xIdx), 1, 0)) %>
,"lngHideIfNoInput"  :  <% cwStr(cfIIf(apLayoutDetailDBResult.RecordTbl(10, xIdx), 1, 0)) %>
}
<%
        Next
%>
]
<%
    End If
%>
}
<%
End Sub
%>
