<!-- default_vbsfunction.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_vbsfunction.asp
'*  機能概要    : プログラム固有の画面共通関数VBScript
'*  備考        : 
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'*              : Rev 21.8.11  No.253 接続APサーバー切替り対応_ASP発注入力 SESSIONID削除 AspitID追加 by 横尾  
'************************************************************************

Function afGetMessage(ByVal vErrorCode)
'************************************************************************
'*  関数名      : Function afGetMessage
'*  機能概要    : エラーメッセージを取得
'*  引数        : ByVal vErrorCode : エラーコード(IN)
'*  戻り値      : エラーメッセージ
'*  備考        :
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
    Dim xMessage
    
    Select Case vErrorCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        xMessage = ""
    Case P_CON_RESULT_CODE_HACCCHU_CONTROL_MASTER_NONE
        '"発注基本マスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "発注基本")
    Case P_CON_RESULT_CODE_TENPO_MASTER_NONE
        '"店舗マスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "店舗")
    Case P_CON_RESULT_CODE_SHIIRESAKI_MASTER_NONE
        '"仕入先マスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "仕入先")
    Case P_CON_RESULT_CODE_DAIBUNRUI_MASTER_NONE
        '"大分類マスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "大分類")
    Case P_CON_RESULT_CODE_GYOTAI_MASTER_NONE
        '"業態マスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "業態")
    Case P_CON_RESULT_CODE_CHIKU_MASTER_NONE
        '"地区マスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "地区")
    Case P_CON_RESULT_CODE_NO_TENPO
        xMessage = "発注可能な店舗がありませんでした。"
    Case P_CON_RESULT_CODE_NO_HAISOU_PATTERN
        xMessage = "発注可能な配送パターンがありませんでした。"
    Case P_CON_RESULT_CODE_NO_TENPO_HAISOU_PATTERN
        xMessage = "発注可能な店舗・配送パターンがありませんでした。"
    Case P_CON_RESULT_CODE_UPDATE_DATE_PAST
        '"日付を跨いでの入力はできません。<br>検索からやり直してください。"
        xMessage = MSG_ERR048
    Case G_CON_RESULT_CODE_NO_DATA
        '"更新対象のデータがありませんでした。"
        xMessage = MSG_INF023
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
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
%>
<div id="idCommonMessageBlock" class="nodisp messageBlock" style="margin-top:20px; margin-bottom:20px;">
    <div class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center;"></div>
</div>
<%
End Sub


Function afUpdateWork_Input()
'************************************************************************
'*  関数名      : Function afUpdateWork_Input
'*  機能概要    : 画面の内容をワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : kensakuLoad_meisai.aspとkensakuLoad_update.aspから呼び出し
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
    Dim xlngMaxRowIdx
    Dim xIdx
    
    afUpdateWork_Input = False
    
    xlngMaxRowIdx = apRequestDataMap.GetLng("hidMaxRowIdx", 0)
    Call csWriteDebugLog("afUpdateWork_Input(default_vbsfunction.asp)", "xlngMaxRowIdx=" & xlngMaxRowIdx)
    For xIdx = 0 To xlngMaxRowIdx
        If Not afUpdateWork_Input_Sub(xIdx) Then
            Exit Function
        End If
    Next
    
    afUpdateWork_Input = True
    
End Function


Function afUpdateWork_Input_Sub(ByVal vIdx)
'************************************************************************
'*  関数名      : Function afUpdateWork_Input_Sub
'*  機能概要    : 画面の内容をワークテーブルに反映(レコード単位の処理)
'*  引数        : ByVal vIdx : 行INDEX
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'*             : Rev 21.8.10   No.253 SESSIONID削除 AspitID追加 by 横尾  
'************************************************************************
    Dim xcurHacchuAmount
    Dim xlngTenpoCd
    Dim xlngBumonCd
    Dim xlngShiiresakiCd
    Dim xlngKamokuCd
    Dim xlngHaisouBumonCd
    Dim xlngHaisouPatternCd
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_Input_Sub = False
    
    xcurHacchuAmount    = apRequestDataMap.GetCur("curHacchuAmount_" & vIdx, 0)
    xlngTenpoCd         = apRequestDataMap.GetLng("lngTenpoCd_" & vIdx, 0)
    xlngBumonCd         = apRequestDataMap.GetLng("lngBumonCd_" & vIdx, 0)
    xlngKamokuCd        = apRequestDataMap.GetLng("lngKamokuCd_" & vIdx, 0)
    xlngShiiresakiCd    = apRequestDataMap.GetLng("lngShiiresakiCd_" & vIdx, 0)
    xlngHaisouBumonCd   = apRequestDataMap.GetLng("lngHaisouBumonCd_" & vIdx, 0)
    xlngHaisouPatternCd = apRequestDataMap.GetLng("lngHaisouPatternCd_" & vIdx, 0)
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WH_発注入力更新2014] SET"
    xSql = xSql & " [発注量] = ?"
    xSql = xSql & ",[金額] = ROUND(? * [WH_発注入力更新2014].[発注単価] + 0.49, 0)"
    xSql = xSql & ",[更新ﾌﾗｸﾞ] = CASE WHEN [WH_発注入力更新2014].[検索時発注量] = ? THEN 0 ELSE 1 END"
    Call xParameterList.AddMoney(xcurHacchuAmount)      '発注量, money
    Call xParameterList.AddMoney(xcurHacchuAmount)      '発注量, money
    Call xParameterList.AddMoney(xcurHacchuAmount)      '発注量, money
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [AspitID] = ?"
    xSql = xSql & " AND [企業CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    xSql = xSql & " AND [部門CD] = ?"
    xSql = xSql & " AND [納品日] = ?"
    xSql = xSql & " AND [指定科目CD] = ?"
    xSql = xSql & " AND [食材CD] = ?"
    xSql = xSql & " AND [仕入先CD] = ?"
    xSql = xSql & " AND [配送部門CD] = ?"
    xSql = xSql & " AND [配送ﾊﾟﾀｰﾝCD] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID, nvarchar(60)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD, numeric(8,0)
    Call xParameterList.AddNumeric(xlngTenpoCd, 4, 0)           '店舗CD, numeric(4,0)
    Call xParameterList.AddNumeric(xlngBumonCd, 4, 0)           '部門CD, numeric(4,0)
    Call xParameterList.AddVarchar(apdateNouhinDate, 10)        '納品日, varchar(10)
    Call xParameterList.AddNumeric(xlngKamokuCd, 4, 0)          '指定科目CD, numeric(4,0)
    Call xParameterList.AddVarchar(apstrKigyoShokuzai, 13)      '食材CD, varchar(13)
    Call xParameterList.AddNumeric(xlngShiiresakiCd, 8, 0)      '仕入先CD, numeric(8,0)
    Call xParameterList.AddNumeric(xlngHaisouBumonCd, 8, 0)     '配送部門CD, numeric(8,0)
    Call xParameterList.AddNumeric(xlngHaisouPatternCd, 4, 0)   '配送ﾊﾟﾀｰﾝCD, numeric(4,0)
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_Input_Sub(default_vbsfunction.asp)")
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
%>
