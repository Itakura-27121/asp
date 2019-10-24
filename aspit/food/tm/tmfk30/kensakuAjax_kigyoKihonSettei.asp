<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfk30/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_kigyoKihonSettei.asp
'*  機能概要    : 企業基本設定のajax処理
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
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")

    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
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
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_KigyoKihonSettei()
    Else
        Call asCreateHtml_KigyoKihonSettei_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    

    If apstrSourceId = "" Then
        '--------------------------------------------------------
        ' 企業基本設定データ取得
        '--------------------------------------------------------
        If Not afGetKigyoKihonData() Then
            Exit Sub
        End If
    Else

    End If
    
End Sub


Function afGetKigyoKihonData()
'************************************************************************
'*  関数名      : Function afGetKigyoKihonData
'*  機能概要    : M_生産時間帯の企業基本設定を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    Dim xIdxS
    
    afGetKigyoKihonData = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & " [時間帯1使用有無]"
    xSql = xSql & ",[時間帯1名称]"
    xSql = xSql & ",[時間帯1開始時刻]"
    xSql = xSql & ",[時間帯1終了時刻]"
    xSql = xSql & ",[時間帯2使用有無]"
    xSql = xSql & ",[時間帯2名称]"
    xSql = xSql & ",[時間帯2開始時刻]"
    xSql = xSql & ",[時間帯2終了時刻]"
    xSql = xSql & ",[時間帯3使用有無]"
    xSql = xSql & ",[時間帯3名称]"
    xSql = xSql & ",[時間帯3開始時刻]"
    xSql = xSql & ",[時間帯3終了時刻]"
    xSql = xSql & ",[時間帯4使用有無]"
    xSql = xSql & ",[時間帯4名称]"
    xSql = xSql & ",[時間帯4開始時刻]"
    xSql = xSql & ",[時間帯4終了時刻]"
    xSql = xSql & ",[時間帯5使用有無]"
    xSql = xSql & ",[時間帯5名称]"
    xSql = xSql & ",[時間帯5開始時刻]"
    xSql = xSql & ",[時間帯5終了時刻]"
    xSql = xSql & ",[時間帯6使用有無]"
    xSql = xSql & ",[時間帯6名称]"
    xSql = xSql & ",[時間帯6開始時刻]"
    xSql = xSql & ",[時間帯6終了時刻]"
    xSql = xSql & ",[時間帯7使用有無]"
    xSql = xSql & ",[時間帯7名称]"
    xSql = xSql & ",[時間帯7開始時刻]"
    xSql = xSql & ",[時間帯7終了時刻]"
    xSql = xSql & ",[時間帯8使用有無]"
    xSql = xSql & ",[時間帯8名称]"
    xSql = xSql & ",[時間帯8開始時刻]"
    xSql = xSql & ",[時間帯8終了時刻]"
    xSql = xSql & ",[時間帯9使用有無]"
    xSql = xSql & ",[時間帯9名称]"
    xSql = xSql & ",[時間帯9開始時刻]"
    xSql = xSql & ",[時間帯9終了時刻]"
    xSql = xSql & " FROM [M_生産時間帯] WITH(NOLOCK)"
    xSql = xSql & " WHERE [M_生産時間帯].企業CD=?"
    xSql = xSql & "   AND [M_生産時間帯].業態CD=0"
    xSql = xSql & "   AND [M_生産時間帯].店舗CD=0"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                 '企業CD, numeric(8, 0)
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetKigyoKihonData(kensakuAjax_kigyoKihonSettei.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        For xIdx = 0 To 8
            aplngJikantaiFlag(xIdx) = Clng(xDBResult.RecordTbl(4 * xIdx , 0))
            apstrJikantaiName(xIdx) = xDBResult.RecordTbl(4 * xIdx + 1 , 0)
            apstrJikantaiStartTime(xIdx) = xDBResult.RecordTbl(4 * xIdx + 2 , 0)
            apstrJikantaiEndTime(xIdx) = xDBResult.RecordTbl(4 * xIdx + 3 ,0)
        Next
    Case SQL_DATA_NONE
        For xIdx = 0 To 8
            aplngJikantaiFlag(xIdx) = 0
            apstrJikantaiName(xIdx) = ""
            apstrJikantaiStartTime(xIdx) = ""
            apstrJikantaiEndTime(xIdx) = ""
        Next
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
    
    afGetKigyoKihonData = True
    
End Function


Sub asCreateHtml_KigyoKihonSettei_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_KigyoKihonSettei_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult_KigyoKihonSettei" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>

