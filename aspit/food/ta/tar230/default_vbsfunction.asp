<!-- default_vbsfunction.asp -->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->

<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_vbsfunction.asp
'*  機能概要    : プログラム固有の画面共通関数VBScript
'*  備考        : 
'*  更新履歴    : Rev 23.4.20  V2A9-498 「予算実績（店舗別）」の保持期間の延長対応（s-1228） by 吉田
'************************************************************************
    
'************************************************************************
' ■変数定義 
'************************************************************************
'参照期間用項目
'Dim apstrReferWorkCreateDate        'システム日付（yyyy/MM/dd hh:mm:ss）
Dim apstrLimitMessage       '参照期間メッセージ
Dim aplngLimitNendo         '下限年度(yyyy)
Dim apstrLimitGatsudo       '下限月度(yyyy/MM)
Dim apstrLimitDate          '下限日付(yyyy/MM/dd)
Dim aplngLimitGatsudoY      '年（月度）(yyyy)
Dim aplngLimitDateY         '年（日付）(yyyy)
Dim apintFcMode             '処理モード
    
'************************************************************************
' ■定数定義 
'************************************************************************
Const P_CON_TENPO_KUBUN	 = 0        '店舗区分「0：店舗/１：本部」
Const P_CON_REFER_PG_KEY = "TAR230"       'プログラム識別キー

'TODO：【障害②】引数を設定
Function afGetLimitDateForKigyoUser()
'************************************************************************
'*  関数名      : Function afGetLimitDate
'*  機能概要    : 参照期間の取得処理（企業ユーザー用）
'*  引数        : 
'*  備考        : 
'*  更新履歴　  : Rev 23.4.20  V2A9-498 「予算実績（店舗別）」の保持期間の延長対応（s-1228） by 吉田
'************************************************************************
    Dim xResultCode
    Dim xReferLimitDate
    afGetLimitDateForKigyoUser = False

    xResultCode = cfGetReferLimitDateByKey_ForKigyoUser(P_CON_REFER_PG_KEY, xReferLimitDate)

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
            apintErrorCd = SQL_NG
        Else
            apintErrorCd = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select
    afGetLimitDateForKigyoUser = True
End Function

Function afGetLimitDateWorkTable(Byval apstrReferWorkCreateDate)
'************************************************************************
'*  関数名      : Function afGetLimitDateWorkTable
'*  機能概要    : 参照期間のワークテーブル作成（FCジー／ザー・SVRユーザー用）
'*  引数        : apstrReferWorkCreateDate：ワークテーブル作成日時(yyyy/MM/dd hh:mm:ss)
'*  備考        : 
'*  更新履歴　  : Rev 23.4.20  V2A9-498 「予算実績（店舗別）」の保持期間の延長対応（s-1228） by 吉田
'************************************************************************
    Dim xResultCode
    afGetLimitDateWorkTable = False

    '処理モード（プログラムID右1桁）
    apintFcMode = CInt(Right(Session("PROCID"),1))

    'システム日付取得（参照日付用ワークテーブル作成日時に設定）
    'apstrReferWorkCreateDate = cfSetDatetime()

    'ワークテーブルの初期化
    xResultCode = cfInitializeReferLimitDateWorkTableByKey(P_CON_REFER_PG_KEY, apstrReferWorkCreateDate, apintFcMode, P_CON_TENPO_KUBUN, apstrKiten, "")

    Select Case xResultCode
    Case SQL_SUCCESS, SQL_DATA_NONE
        'SQL_OK
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintErrorCd = SQL_NG
        Else
            apintErrorCd = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select
    afGetLimitDateWorkTable = True
End Function
    
'TODO：【障害②】引数名を変更
Function afGetLimitDate(Byval apstrSelKigyo, Byval apstrReferWorkCreateDate)
'************************************************************************
'*  関数名      : Function afGetLimitDate
'*  機能概要    : 参照期間の取得処理（FCジー／ザー・SVRユーザー用）
'*  引数        : apstrPGID：プログラム識別キー
'*              : apstrSelKigyo：選択した企業CD（SVRユーザの場合と「選択無し」を指定した場合、初期表示の場合は0が入る）
'*              : apstrReferWorkCreateDate：ワークテーブル作成日時(yyyy/MM/dd hh:mm:ss)
'*  備考        : 
'*  更新履歴　  : Rev 23.4.20  V2A9-498 「予算実績（店舗別）」の保持期間の延長対応（s-1228） by 吉田
'************************************************************************
    Dim xResultCode
    Dim xReferLimitDate
    afGetLimitDate = False

    '参照日付の取得
    If apstrSelKigyo <> 0 Then
        xResultCode = cfGetReferLimitDateByKey_ByWorkTable(P_CON_REFER_PG_KEY, apstrSelKigyo, apstrReferWorkCreateDate, xReferLimitDate)   
    Else
        '選択無し、またはSVRユーザの場合
        xResultCode = cfGetReferLimitDateByKey_ByWorkTable(P_CON_REFER_PG_KEY, "", apstrReferWorkCreateDate, xReferLimitDate) 
    End If

    Select Case xResultCode
    Case SQL_SUCCESS, SQL_DATA_NONE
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
            apintErrorCd = SQL_NG
        Else
            apintErrorCd = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select
    afGetLimitDate = True
End Function

%>