<!-- default_vbsfunction.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_vbsfunction.asp
'*  機能概要    : プログラム固有の画面共通関数VBScript
'*  備考        : 
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
'************************************************************************

Function afGetMessage(ByVal vErrorCode)
'************************************************************************
'*  関数名      : Function afGetMessage
'*  機能概要    : エラーメッセージを取得
'*  引数        : ByVal vErrorCode : エラーコード(IN)
'*  戻り値      : エラーメッセージ
'*  備考        :
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
'************************************************************************
    Dim xMessage
    
    Select Case vErrorCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        xMessage = ""
    Case P_CON_RESULT_CODE_KIGYO_MASTER_NONE
        '"企業マスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "企業")
    Case P_CON_RESULT_CODE_TENPO_MASTER_NONE
        '"店舗マスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "店舗")
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"現在アクセスが集中しているか、処理に時間がかかっている可能性があります。<br>大変申し訳ありませんが、 しばらく時間をあけてから再度実行してください。<br>※検索条件がある場合は項目を絞り込んでから再度実行してください。"
        xMessage = MSG_ERR001
    Case Else
        '"内部的なエラーが発生しているため<br>データベースサーバーに接続できません。<br>大変申し訳ありませんが、しばらく時間をあけて頂くか<br>ヘルプデスク（0120-453-016）までご連絡ください。"
        xMessage = MSG_ERR057
    End Select
    
    afGetMessage = xMessage
    
End Function

Sub asCreateHtml_Common_Message()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Common_Message() 
'*  機能概要    : メッセージ表示用のHTMLを生成する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
'************************************************************************
%>
<div id="idCommonMessageBlock" class="nodisp messageBlock" style="margin-top:20px; margin-bottom:20px;">
    <div class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center;"></div>
</div>
<%
End Sub

Function afGetKessanDayGatsudoFlg(ByVal vlngKigyoCd, ByRef rlngKessanDay, ByRef rlngGatsudoFlg)
'************************************************************************
'*  関数名      : Function afGetKessanDayGatsudoFlg
'*  機能概要    : 決算日と月度ﾌﾗｸﾞを取得
'*  引数        : ByVal vlngKigyoCd    : 企業CD(OUT)
'*              : ByRef rlngKessanDay  : 決算日(OUT)
'*              : ByRef rlngGatsudoFlg : 月度ﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetKessanDayGatsudoFlg = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [M_企業].[決算日]"
    xSql = xSql & ",[M_企業].[月度ﾌﾗｸﾞ]"
    xSql = xSql & " FROM [M_企業] WITH(NOLOCK)"
    If vlngKigyoCd > 0 Then
        xSql = xSql & " WHERE [企業CD] = ?"
        Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
    Else
        xSql = xSql & " WHERE EXISTS "
        xSql = xSql & "(SELECT * FROM ("
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, 0, "0", xParameterList)
        xSql = xSql & ") AS WK_店舗"
        xSql = xSql & " WHERE WK_店舗.企業CD = [M_企業].[企業CD]"
        xSql = xSql & ")"
        xSql = xSql & " ORDER BY [M_企業].[企業CD]"
    End If
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetKessanDayGatsudoFlg(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rlngKessanDay     = CLng(xDBResult.RecordTbl(0,0))
        rlngGatsudoFlg    = CLng(xDBResult.RecordTbl(1,0))
        afGetKessanDayGatsudoFlg = True
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(default_vbsfunction.asp):SQL_DATA_NONE", xSql, xParameterList)
    Case Else
        'SQL_NG
    End Select
    Set xParameterList = Nothing
    
End Function

Function afGetTenpoCd(ByVal vKigyoCd, ByVal vTenpoIdx)
'************************************************************************
'*  関数名      : Function afGetTenpoCd
'*  機能概要    : 表示順からの店舗CDの取得処理
'*  引数        : ByVal vKigyoCd     :企業CD(IN)
'*              : ByVal vTenpoIdx    :店舗表示順(IN)
'*  戻り値      : 店舗CD
'*  備考        :
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
'************************************************************************
Dim xSql
Dim xParameterList
Dim xDBResult
	
    Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " TMP_店舗.[店舗CD]"
	xSql = xSql & " FROM ("
	xSql = xSql & cfGetTenpoSelectSqlSubQuery_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, xParameterList)
	xSql = xSql & ") TMP_店舗"
	xSql = xSql & " WHERE TMP_店舗.企業CD = ? "
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
	xSql = xSql &   " AND TMP_店舗.表示順 = ? "
    Call xParameterList.AddNumeric(vTenpoIdx, 4, 0)      '店舗CD, numeric(4, 0)
	
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetTenpoCd(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afGetTenpoCd = CLng(xDBResult.FirstData)
    Case Else
        'SQL_NG & SQL_DATA_NONE
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    Set xParameterList = Nothing
	
End Function

Function afSelectTenpoShortName(ByVal vKigyoCode, ByVal vTenpoCode)
'************************************************************************
'*  関数名      : Function afSelectTenpoShortName
'*  機能概要    : 店舗略称を取得する
'*  引数        : ByVal vTenpoCode   :   店舗CD
'*  戻り値      : 店舗略称
'*  備考        :
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  店舗名称 "
    xSql = xSql & "FROM M_店舗 WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "  企業CD = ? "
    xSql = xSql & "  AND 店舗CD = ? "
    Call xParameterList.AddNumeric(vKigyoCode, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(vTenpoCode, 4, 0)      '店舗CD, numeric(4, 0)

    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afSelectTenpoShortName(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afSelectTenpoShortName = CStr(xDBResult.FirstData)
    Case Else
        'SQL_NG & SQL_DATA_NONE
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

End Function
    
Function afGetYoubi(ByVal vDate)
'************************************************************************
'*  関数名      : Function afGetYoubi
'*  機能概要    : 日付から曜日を返す
'*  引数        : ByVal vDate : 日付(IN)
'*  戻り値      : 曜日
'*  備考        :
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
'************************************************************************
    Dim xlngYoubi

    xlngYoubi = Weekday(vDate)
    Select Case xlngYoubi
    Case 1
        afGetYoubi = "(日)"
    Case 2
        afGetYoubi = "(月)"
    Case 3
        afGetYoubi = "(火)"
    Case 4
        afGetYoubi = "(水)"
    Case 5
        afGetYoubi = "(木)"
    Case 6
        afGetYoubi = "(金)"
    Case 7
        afGetYoubi = "(土)"
    End Select


End Function


%>
