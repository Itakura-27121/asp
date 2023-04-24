<!-- default_vbsfunction.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_vbsfunction.asp
'*  機能概要    : プログラム固有の画面共通関数VBScript
'*  備考        : 
'*  更新履歴    : Rev 23.4.20  V2A9-498 「予算実績（店舗別）」の保持期間の延長対応（s-1228） by 吉田
'************************************************************************

'TODO:参照期間用変数（このコメントは削除します）
'参照期間用項目
Dim apstrLimitMessage       '参照期間メッセージ
Dim aplngLimitNendo         '下限年度(yyyy)
Dim apstrLimitGatsudo       '下限月度(yyyy/MM)
Dim apstrLimitDate          '下限日付(yyyy/MM/dd)
Dim aplngLimitGatsudoY      '年（月度）(yyyy)
Dim aplngLimitDateY         '年（日付）(yyyy)

Function afGetLimitDate()
'************************************************************************
'*  関数名      : Function afGetLimitDate
'*  機能概要    : 参照期間の取得処理
'*  引数        : 
'*  備考        : 
'*  更新履歴　  : Rev 23.4.20  V2A9-498 「予算実績（店舗別）」の保持期間の延長対応（s-1228） by 吉田
'************************************************************************
    Dim xResultCode
    Dim xReferLimitDate
    afGetLimitDate = False
    xResultCode = cfGetReferLimitDateByKey_ForKigyoUser(apstrPGID, xReferLimitDate)
    Select Case xResultCode
    Case SQL_SUCCESS, SQL_DATA_NONE
        'SQL_OK
        If xReferLimitDate.LimitDate <> "" Then
            '参照期間の開始日付が空でない場合
            '参照期間メッセージを設定
            apstrLimitMessage = xReferLimitDate.LimitText
            '下限年度を設定(yyyy)
            aplngLimitNendo = xReferLimitDate.LimitNendo
            '下限月度を設定(yyyy/MM)
            apstrLimitGatsudo = xReferLimitDate.LimitGatsudo
            '下限日付を設定(yyyy/MM/dd)
            apstrLimitDate = xReferLimitDate.LimitDate
            '年（月度）を設定(yyyy)
            aplngLimitGatsudoY = Left(apstrLimitGatsudo, 4)
            '年（日付）を設定(yyyy)
            aplngLimitDateY = Left(apstrLimitDate, 4)
           
        End If
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            Call asErrorHTML(SQL_NG)
        Else
            Call asErrorHTML(G_CON_RESULT_CODE_NG)
        End If
        Exit Function
    End Select
    afGetLimitDate = True
End Function

%>
