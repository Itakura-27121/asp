<!-- default_vbsfunction.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_vbsfunction.asp
'*  機能概要    : プログラム固有の画面共通関数VBScript
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'*              : Rev 19.05.31 No.19_007  イートアンド新受発注対応 by 土井
'************************************************************************

Function afGetMessage(ByVal vErrorCode)
'************************************************************************
'*  関数名      : Function afGetMessage
'*  機能概要    : エラーメッセージを取得
'*  引数        : ByVal vErrorCode : エラーコード(IN)
'*  戻り値      : エラーメッセージ
'*  備考        :
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'*              : Rev 19.05.31 No.19_007  イートアンド新受発注対応 by 土井
'************************************************************************
    Dim xMessage
    
    Select Case vErrorCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        xMessage = ""
    Case 101
        xMessage = Replace(MSG_INF005, "{0}", "企業")
    Case 102
        xMessage = Replace(MSG_INF005, "{0}", "店舗")
    Case P_CON_ERROR_CODE_NODATA_BUSTURYUCENTER_SELECT
        xMessage = Replace(MSG_INF006, "{0}", "物流センターマスタ")
    Case P_CON_ERROR_CODE_NODATA_SHIIRESAKI_SELECT
        xMessage = Replace(MSG_INF006, "{0}", "店舗仕入先選択マスタ、または物流センター関連付けマスタ")
    Case P_CON_ERROR_CODE_NODATA_DAIBUNRUI_SELECT
        xMessage = Replace(MSG_INF005, "{0}", "大分類")
    Case P_CON_ERROR_CODE_NODATA_HACCHUKIHON
        xMessage = Replace(MSG_INF005, "{0}", "発注基本")
    Case Else
        xMessage = MSG_ERR001
    End Select
    
    afGetMessage = xMessage
    
End Function

Sub asCreateHtml_Common_Message()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Common_Message() 
'*  機能概要    : メッセージ表示用のHTMLを生成する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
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
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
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

'************************************************************************
'*  関数名      : asSetColor_TheoryStockCount
'*  機能概要    : 理論在庫数の背景色を設定する
'*  引数        : vIdx_X：横(表示対象期間)のインデックス
'*              : vIdx_Y：縦(行)のインデックス
'*              : vAddDays：日付加算用インデックス
'*              : vIdx_OrderCommendationCount：発注勧告数のインデックス
'*              : rClassRowColor_OrderRecommendation：背景色クラス
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
Sub asSetColor_TheoryStockCount(ByVal vIdx_X _
                               ,ByVal vIdx_Y _
                               ,ByVal vAddDays _
                               ,ByVal vIdx_OrderCommendationCount _
                               ,ByRef rClassRowColor_OrderRecommendation _
                               )
    Dim xTempDate

    rClassRowColor_OrderRecommendation = ""

    xTempDate = DateAdd("d",vAddDays,apdateDisplayPeriodCoveredFrom)    '表示対象期間From + インデックスの日付

    If apdateReferenceDate <= cfFormatDateYMD(xTempDate) Then
        '基準日以降の場合
        If apMeisaiDBResult_TheoryStockCount.RecordTbl(vIdx_X, vIdx_Y) < apMeisaiDBResult.RecordTbl(vIdx_OrderCommendationCount, vIdx_Y) Then
            '理論在庫数が発注勧告数を割っている場合、発注勧告用の背景色を設定する
            rClassRowColor_OrderRecommendation = " OrderRecommendation_BackgroundColor"
        End If
    End If
End Sub

%>
