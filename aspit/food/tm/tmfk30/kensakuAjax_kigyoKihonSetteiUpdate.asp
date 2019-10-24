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
'*  ファイル名  : kensakuAjax_kigyoKihonSetteiUpdate.asp
'*  機能概要    : 企業基本設定データ登録or更新処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    
Dim xIdx_J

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
    aplngResultCode      = G_CON_RESULT_CODE_NG
    For xIdx_J = 0 To 8
        apstrJikantaiName(xIdx_J)          = apRequestDataMap.GetStr("strJikantaiName_"& xIdx_J)
        aplngJikantaiFlag_Old(xIdx_J)      = apRequestDataMap.GetLng("hidJikantaiFlag_Old_"& xIdx_J, 0)
        If apRequestDataMap.GetStr("intStartTimeH_"& xIdx_J) <> "NOSELECT" Then
            apstrJikantaiStartTime(xIdx_J) = apRequestDataMap.GetStr("intStartTimeH_"& xIdx_J) & ":" & apRequestDataMap.GetStr("intStartTimeM_"& xIdx_J)
            apstrJikantaiEndTime(xIdx_J)   = apRequestDataMap.GetStr("intEndTimeH_"& xIdx_J) & ":" & apRequestDataMap.GetStr("intEndTimeM_"& xIdx_J)
        Else
            apstrJikantaiStartTime(xIdx_J) = ""
            apstrJikantaiEndTime(xIdx_J)   = ""
        End If    
        If apstrJikantaiName(xIdx_J)       = "" Then
            aplngJikantaiFlag(xIdx_J)      = 0
        Else
            aplngJikantaiFlag(xIdx_J)      = 1
        End If
    Next


    Call csCollectOperationLog("企業基本設定データ登録or更新")
    
    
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
    Call asCreateJSON_KigyoKihonSetteiUpdate()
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
    ' 今回空白に変更した時間帯を使っている業態or店舗が存在するか(あれば更新不可)
    '--------------------------------------------------------
    If Not afCheckGyotaiTenpo() Then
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
    ' M_生産時間帯への登録・更新 (MERGE)
    '--------------------------------------------------------
    If Not afMergeTable() Then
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
    
    '--------------------------------------------------------
    ' 今回空白に変更した時間帯に対して、実績データが存在しているかチェック
    '--------------------------------------------------------
    If Not afCheckDeleteData() Then
        Exit Function
    End If
    
    afPostTransLogic = True
    
End Function

Function afCheckGyotaiTenpo()
'************************************************************************
'*  関数名      : Function afCheckGyotaiTenpo
'*  機能概要    : 今回空白に変更した時間帯を使っている業態or店舗が存在するか
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    Dim xSqlDeleteJikantai

    afCheckGyotaiTenpo = False

    Set xParameterList = New ParameterList

    For xIdx = 0 to 8
        If aplngJikantaiFlag(xIdx) = 0 And aplngJikantaiFlag_Old(xIdx) = 1 Then
            If xSqlDeleteJikantai <> "" Then
                xSqlDeleteJikantai = xSqlDeleteJikantai & " OR "
            End If
            xSqlDeleteJikantai = xSqlDeleteJikantai & " 時間帯" & xIdx + 1 & "使用有無 = 1 "
        End If
    Next

    '今回削除された時間帯なし
    If xSqlDeleteJikantai = "" Then
        afCheckGyotaiTenpo = True
        Exit Function
    End If

    'SQL文　
    xSql = ""
    xSql = xSql & "SELECT * FROM [M_生産時間帯] WITH(NOLOCK)"
    xSql = xSql & " WHERE 企業CD = ?"
    xSql = xSql & "   AND (業態CD <> 0 OR 店舗CD <> 0)"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
    xSql = xSql & "   AND ( " & xSqlDeleteJikantai & ")"
    
    Set xDBResult =  cfIsExistData(xSql, xParameterList, "afCheckGyotaiTenpo(kensakuAjax_kigyoKihonSetteiUpdate.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '削除された時間帯に業態or店舗設定あり→更新不可
        aplngResultCode = P_CON_RESULT_CODE_NG_GYOTAITENPO_USE
        Exit Function
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select
    
	Set xParameterList = Nothing

    afCheckGyotaiTenpo = True
    
End Function
    

Function afMergeTable()
'************************************************************************
'*  関数名      : Function afMergeTable
'*  機能概要    : M_生産時間帯への登録・更新(MERGE)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    afMergeTable = False

    Set xParameterList = New ParameterList

    xSql = xSql & "MERGE INTO M_生産時間帯"
    xSql = xSql & "    USING ("
    xSql = xSql & "        SELECT "
    xSql = xSql & "              ?  AS 企業CD "
    xSql = xSql & "            , 0  AS 業態CD "
    xSql = xSql & "            , 0  AS 店舗CD "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                 '企業CD, numeric(8, 0)
    For xIdx = 1 to 9                                
        xSql = xSql & "        , ?  AS [時間帯" & xIdx & "使用有無]"
        xSql = xSql & "        , ?  AS [時間帯" & xIdx & "名称]"
        xSql = xSql & "        , ?  AS [時間帯" & xIdx & "開始時刻]"
        xSql = xSql & "        , ?  AS [時間帯" & xIdx & "終了時刻]"
        Call xParameterList.AddNumeric(aplngJikantaiFlag(xIdx -1), 1, 0)             '時間帯n使用有無  , numeric(1, 0)
        Call xParameterList.AddVarchar(apstrJikantaiName(xIdx -1), 16)               '時間帯n名称      , varchar(16)
        Call xParameterList.AddVarchar(apstrJikantaiStartTime(xIdx -1), 5)           '時間帯n開始時刻  , varchar(5)
        Call xParameterList.AddVarchar(apstrJikantaiEndTime(xIdx -1), 5)             '時間帯n終了時刻  , varchar(5)
    Next
    xSql = xSql & "            ,?  AS ﾕｰｻﾞID"
    xSql = xSql & "            ,?  AS 更新日付"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)                           'ﾕｰｻﾞID    , varchar(8)
    Call xParameterList.AddVarchar(cfSetDatetime(), 20)                           '更新日付  , varchar(19)
    xSql = xSql & "    ) AS SOURCE  "
    xSql = xSql & "        ON (  "
    xSql = xSql & "                M_生産時間帯.企業CD = SOURCE.企業CD "
    xSql = xSql & "            AND M_生産時間帯.業態CD = SOURCE.業態CD "
    xSql = xSql & "            AND M_生産時間帯.店舗CD = SOURCE.店舗CD "
    xSql = xSql & "        ) "
    xSql = xSql & "WHEN MATCHED THEN UPDATE  "
    xSql = xSql & "    SET "
    xSql = xSql & "          M_生産時間帯.[ﾕｰｻﾞID]   = SOURCE.[ﾕｰｻﾞID] "
    xSql = xSql & "        , M_生産時間帯.[更新日付] = SOURCE.[更新日付] "
    For xIdx = 1 to 9       
        xSql = xSql & "    , M_生産時間帯.[時間帯" & xIdx & "使用有無] = SOURCE.[時間帯" & xIdx & "使用有無] "
        xSql = xSql & "    , M_生産時間帯.[時間帯" & xIdx & "名称]     = SOURCE.[時間帯" & xIdx & "名称]     "
        xSql = xSql & "    , M_生産時間帯.[時間帯" & xIdx & "開始時刻] = SOURCE.[時間帯" & xIdx & "開始時刻] "
        xSql = xSql & "    , M_生産時間帯.[時間帯" & xIdx & "終了時刻] = SOURCE.[時間帯" & xIdx & "終了時刻] "
    Next
    xSql = xSql & "WHEN NOT MATCHED THEN  "
    xSql = xSql & "    INSERT VALUES (  "
    xSql = xSql & "          SOURCE.企業CD "
    xSql = xSql & "        , SOURCE.業態CD "
    xSql = xSql & "        , SOURCE.店舗CD "
    For xIdx = 1 to 9       
        xSql = xSql & "    , SOURCE.[時間帯" & xIdx & "使用有無]" 
        xSql = xSql & "    , SOURCE.[時間帯" & xIdx & "名称]    "
        xSql = xSql & "    , SOURCE.[時間帯" & xIdx & "開始時刻]" 
        xSql = xSql & "    , SOURCE.[時間帯" & xIdx & "終了時刻]"
    Next 
    xSql = xSql & "        , SOURCE.ﾕｰｻﾞID"
    xSql = xSql & "        , SOURCE.更新日付"
    xSql = xSql & "    ) "
    xSql = xSql & " OPTION(RECOMPILE);"

	
	'MERGE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afMergeTable(kensakuAjax_kigyoKihonSetteiUpdate.asp)")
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
    
    afMergeTable = True
    
End Function


Function afCheckDeleteData()
'************************************************************************
'*  関数名      : Function afCheckDeleteData
'*  機能概要    : 今回空白に変更した時間帯に対して、実績データが存在しているかチェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    Dim xSqlDeleteJikantai

    afCheckDeleteData = False

    Set xParameterList = New ParameterList

    For xIdx = 0 to 8
        If aplngJikantaiFlag(xIdx) = 0 And aplngJikantaiFlag_Old(xIdx) = 1 Then
            If xSqlDeleteJikantai <> "" Then
                xSqlDeleteJikantai = xSqlDeleteJikantai & " OR "
            End If
            xSqlDeleteJikantai = xSqlDeleteJikantai & " 時間帯" & xIdx + 1 & "生産数 > 0 "
        End If
    Next

    '今回削除された時間帯なし
    If xSqlDeleteJikantai = "" Then
        afCheckDeleteData = True
        Exit Function
    End If

    'SQL文　(C_日別生産計画Fをチェック)
    xSql = ""
    xSql = xSql & "SELECT * FROM [C_日別生産計画F] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & "   AND [年月日] > ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
    Call xParameterList.AddVarchar(cfFormatDateYMD(DateAdd("yyyy", -1, Now)), 10)'システム日付の１年前
    xSql = xSql & "   AND ( " & xSqlDeleteJikantai & ")"
    
    Set xDBResult =  cfIsExistData(xSql, xParameterList, "afCheckDeleteData(kensakuAjax_kigyoKihonSetteiUpdate.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '削除された時間帯に実績あり
        aplngResultCode = P_CON_RESULT_CODE_SUCCESSFUL_JISSEKIARI
        afCheckDeleteData = True
        Exit Function
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select

    xParameterList.clear()

    'SQL文　(C_日別生産実績Fをチェック)
    xSql = ""
    xSql = xSql & "SELECT * FROM [C_日別生産実績F] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & "   AND [年月日] > ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
    Call xParameterList.AddVarchar(cfFormatDateYMD(DateAdd("yyyy", -1, Now)), 10)'システム日付の１年前
    xSql = xSql & "   AND ( " & xSqlDeleteJikantai & ")"
    
    Set xDBResult =  cfIsExistData(xSql, xParameterList, "afCheckDeleteData(kensakuAjax_kigyoKihonSetteiUpdate.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '削除された時間帯に実績あり
        aplngResultCode = P_CON_RESULT_CODE_SUCCESSFUL_JISSEKIARI
        afCheckDeleteData = True
        Exit Function
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select
    
	Set xParameterList = Nothing

    afCheckDeleteData = True
    
End Function

Sub asCreateJSON_KigyoKihonSetteiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_KigyoKihonSetteiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    Dim xMessage
    xMessage = ""

    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        '"更新が終了しました。"
        xMessage = MSG_INF003
    Case P_CON_RESULT_CODE_SUCCESSFUL_JISSEKIARI
        '"更新が終了しました。"
        xMessage = MSG_INF003
        xMessage = xMessage & "<br><br>※削除した時間帯に対して生産数が入力されています。 <br>各入力画面や帳票には表示されませんのでご注意ください。"
    Case P_CON_RESULT_CODE_NG_GYOTAITENPO_USE
        '業態店舗設定がある時間帯を削除しようとしたためエラー
        xMessage ="削除した時間帯を使用している店舗が存在するため更新できませんでした。<br><br>"
        xMessage = xMessage & "時間帯を削除したい場合、業態もしくは店舗設定の該当時間帯の設定をOFFにし、再度設定を行ってください。 "
    Case G_CON_RESULT_CODE_DUPLICATE
        '"コード「{1}」は登録済みです。"
        xMessage = Replace(Replace(MSG_ERR042, "{0}", ""), "{1}", apRequestDataMap.GetLng("lngPrototypeCode_Insert", 0))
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
