<!-- default_vbsfunction.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_vbsfunction.asp
'*  機能概要    : プログラム固有の画面共通関数VBScript
'*  備考        : 
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'*              : Rev 17.7.26  No.17_042  ソフメリ発注データ取込時のキー項目 by 力久
'************************************************************************

Function afGetMessage(ByVal vErrorCode)
'************************************************************************
'*  関数名      : Function afGetMessage
'*  機能概要    : エラーメッセージを取得
'*  引数        : ByVal vErrorCode : エラーコード(IN)
'*  戻り値      : エラーメッセージ
'*  備考        :
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'*              : Rev 17.7.26  No.17_042  ソフメリ発注データ取込時のキー項目 by 力久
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
    Case P_CON_RESULT_CODE_HACCHU_BUNRUI_MASTER_NONE
        '"発注分類マスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "発注分類")
    Case P_CON_RESULT_CODE_SHIIRESAKI_MASTER_NONE
        '"仕入先マスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "仕入先")
    Case P_CON_RESULT_CODE_DAIBUNRUI_MASTER_NONE
        '"大分類マスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "大分類")
    Case P_CON_RESULT_CODE_HACCHU_DATE_PAST
        '"入力した発注日を過ぎました。<br>検索実行からやり直してください。"
        xMessage = MSG_ERR058
    Case P_CON_RESULT_CODE_UPDATE_DATE_PAST
        '"日付を跨いでの入力はできません。<br>検索からやり直してください。"
        xMessage = MSG_ERR048
    Case P_CON_RESULT_CODE_NOT_USE_SOFT_MERIT
        xMessage = "発注基本マスタでソフトメリットを使用しない設定となっています。本画面は利用出来ません。"
    Case P_CON_RESULT_CODE_EXISTS_BUMON
        xMessage = "部門が登録されています。本画面は利用出来ません。"
    Case P_CON_RESULT_CODE_HN_NUMBER_KANRI_NONE
        '"発注書兼納品書番号管理マスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "発注書兼納品書番号管理")
    Case G_CON_RESULT_CODE_DUPLICATE
        xMessage = "入力された実施日・提供時間・食種・料理名に重複があります。"
    Case P_CON_RESULT_CODE_LIMIT_EXCEEDED
        '"表示件数が、{0} 件を超えました。<br>条件を絞って検索からやり直してください。"
        xMessage = MSG_INF024
    Case G_CON_RESULT_CODE_NO_DATA
        '"検索データはありませんでした。"
        xMessage = MSG_INF007
    Case P_CON_RESULT_CODE_NO_UPDATE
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
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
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
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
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
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 田坂
'*              : Rev 17.7.26  No.17_042  ソフメリ発注データ取込時のキー項目 by 力久
'************************************************************************
    Dim xcurHacchuAmount    '発注量
    Dim xstrNouhinDate      '納品日
    Dim xstrShokuzaiCd      '食材CD
    Dim xlngShiiresakiCd    '仕入先CD
    Dim xstrJisshiDate      '実施日
    Dim xstrEatingKind      '食種名
    Dim xlngTeikyoTimeCd    '提供時間CD
    Dim xstrMenuName        '料理名

    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_Input_Sub = False

    Set xParameterList = New ParameterList
    
    '発注量を取得
    xcurHacchuAmount = apRequestDataMap.GetCur("curHacchuAmount_" & vIdx, 0)

    '更新用キー項目を取得
    xstrNouhinDate   = apRequestDataMap.GetStr("strNouhinDate_" & vIdx)
    xstrShokuzaiCd   = apRequestDataMap.GetStr("strShokuzaiCd_" & vIdx)
    xlngShiiresakiCd = apRequestDataMap.GetLng("lngShiiresakiCd_" & vIdx, 0)
    xstrJisshiDate   = apRequestDataMap.GetStr("strJisshiDate_" & vIdx)
    xstrEatingKind   = apRequestDataMap.GetStr("strEatingKind_" & vIdx)
    xlngTeikyoTimeCd = apRequestDataMap.GetStr("lngTeikyoTimeCd_" & vIdx)
    xstrMenuName     = apRequestDataMap.GetStr("strMenuName_" & vIdx)

    xSql = ""
    xSql = xSql & "UPDATE [WH_発注入力更新ソフメリ対応] SET  "
    xSql = xSql & "    [発注量] = ? "
    xSql = xSql & "    , [金額] = ROUND(? * 発注単価 + 0.49,0)"
    xSql = xSql & "    , [更新ﾌﾗｸﾞ] = CASE 検索時発注量 WHEN ? THEN 0 ELSE 1 END "
    xSql = xSql & "WHERE "
    xSql = xSql & "    [SESSIONID] = ? "
    xSql = xSql & "    AND [作成日時] = ? "
    xSql = xSql & "    AND [サーバー名] = ? "
    xSql = xSql & "    AND [納品日] = ? "
    xSql = xSql & "    AND [食材CD] = ? "
    xSql = xSql & "    AND [仕入先CD] = ? "
    xSql = xSql & "    AND [実施日] = ? "
    xSql = xSql & "    AND [食種名] = ? "
    xSql = xSql & "    AND [提供時間CD] = ? "
    xSql = xSql & "    AND [料理名] = ? "

    Call xParameterList.AddMoney(xcurHacchuAmount)          '発注量
    Call xParameterList.AddMoney(xcurHacchuAmount)          '発注量
    Call xParameterList.AddMoney(xcurHacchuAmount)          '発注量

    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名
    Call xParameterList.AddVarchar(xstrNouhinDate, 10)      '納品日
    Call xParameterList.AddVarchar(xstrShokuzaiCd, 13)      '食材CD
    Call xParameterList.AddNumeric(xlngShiiresakiCd, 8, 0)  '仕入先CD
    Call xParameterList.AddVarchar(xstrJisshiDate, 10)      '実施日
    Call xParameterList.AddVarchar(xstrEatingKind, 30)      '食種名
    Call xParameterList.AddNumeric(xlngTeikyoTimeCd, 8, 0)  '提供時間CD
    Call xParameterList.AddVarchar(xstrMenuName, 60)        '料理名

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_Input_Sub(default_vbsfunction.asp)")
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

    afUpdateWork_Input_Sub = True
    
End Function
%>
