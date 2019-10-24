<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tcf010/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : menu_meisai_ajax_sync.asp
'*  機能概要    : データメンテナンス用のajax処理
'*  備考        : 数量入力テキストの変更イベントを起点に、画面の情報をDBに反映する。
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim apstrMenuCd
    Dim apstrColId
    Dim aplngAmount
    Dim apstrKey
    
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
    agstrLogName            = apRequestDataMap.GetStr("strLogName")
    apstrMenuWorkCreateDate = apRequestDataMap.GetStr("strMenuWorkCreateDate")
    apstrMenuCd             = apRequestDataMap.GetStr("strMenuCd")
    apstrColId              = apRequestDataMap.GetStr("strColId")
    aplngAmount             = apRequestDataMap.GetLng("lngAmount", 0)
    apstrKey                = apRequestDataMap.GetStr("strKey")
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        'メイン処理呼び出し
        Call asMain_Sync()
        
        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Call asCreateJSON_Sync()
    Set apRequestDataMap = Nothing
    
Sub asMain_Sync()
'************************************************************************
'*  関数名      : Sub asMain_Sync()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    '--------------------------------------------------------
    ' 変更内容をDBに反映する
    '--------------------------------------------------------
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WC_日別生産計画] SET"
    Select Case apstrColId
    Case "MochikomiAmount"
        xSql = xSql & " [持込み数] = ?"
    Case "SeisanAmount1"
        xSql = xSql & " [時間帯1生産数] = ?"
    Case "SeisanAmount2"
        xSql = xSql & " [時間帯2生産数] = ?"
    Case "SeisanAmount3"
        xSql = xSql & " [時間帯3生産数] = ?"
    Case "SeisanAmount4"
        xSql = xSql & " [時間帯4生産数] = ?"
    Case "SeisanAmount5"
        xSql = xSql & " [時間帯5生産数] = ?"
    Case "SeisanAmount6"
        xSql = xSql & " [時間帯6生産数] = ?"
    Case "SeisanAmount7"
        xSql = xSql & " [時間帯7生産数] = ?"
    Case "SeisanAmount8"
        xSql = xSql & " [時間帯8生産数] = ?"
    Case "SeisanAmount9"
        xSql = xSql & " [時間帯9生産数] = ?"
    Case "TeppanAmount1"
        xSql = xSql & " [時間帯1鉄板数] = ?"
    Case "TeppanAmount2"
        xSql = xSql & " [時間帯2鉄板数] = ?"
    Case "TeppanAmount3"
        xSql = xSql & " [時間帯3鉄板数] = ?"
    Case "TeppanAmount4"
        xSql = xSql & " [時間帯4鉄板数] = ?"
    Case "TeppanAmount5"
        xSql = xSql & " [時間帯5鉄板数] = ?"
    Case "TeppanAmount6"
        xSql = xSql & " [時間帯6鉄板数] = ?"
    Case "TeppanAmount7"
        xSql = xSql & " [時間帯7鉄板数] = ?"
    Case "TeppanAmount8"
        xSql = xSql & " [時間帯8鉄板数] = ?"
    Case "TeppanAmount9"
        xSql = xSql & " [時間帯9鉄板数] = ?"
    Case "MochidashiAmount"
        xSql = xSql & " [持出し数] = ?"
    End Select
    Call xParameterList.AddNumeric(aplngAmount, 5, 0)   '？？？数:Numeric(5, 0)
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [ﾒﾆｭｰCD] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrMenuWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    Call xParameterList.AddVarchar(apstrMenuCd, 20)             'ﾒﾆｭｰCD, varchar(20)
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "asMain_Sync(menu_meisai_ajax_sync.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Sub


Sub asCreateJSON_Sync()
'************************************************************************
'*  関数名      : Sub asCreateJSON_Sync()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "lngResultCode"    : <% cwStr(aplngResultCode) %>
,"strKey"           : "<% cwStr(apstrKey) %>"
}
<%
End Sub
%>
