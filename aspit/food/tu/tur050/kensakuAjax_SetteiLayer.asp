<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tur050/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_SetteiLayer.asp
'*  機能概要    : 金額計算設定内容レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'*              : Rev 19.8.2   No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 24.1.4   V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 吉村
'*              : Rev 24.6.13  V2A9-1000 調整伝票における科目CD、部門CD指定の件（s-1308） by 山下
'*              : Rev 25.2.3   V2A9-1010 仕入先営業所毎の消費税計算対応（s-1303） by 吉田
'************************************************************************
    Dim apDBResult
    Dim apKigyoCd
    Dim apKigyoNm
    Dim apShiiresakiCd
    dim apMenuPhase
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
    apKigyoCd               = apRequestDataMap.GetLng("lngKigyoCd", 0)
    apKigyoNm               = apRequestDataMap.GetStr("strKigyoNm")
    apShiiresakiCd          = apRequestDataMap.GetLng("lngShiiresakiCd", aplngLogonShiiresakiCd)
    aplngMenuPhase          = apRequestDataMap.GetLng("lngMenuPhase", P_CON_MENU_URIKAKE)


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
        Call asCreateHtml_KingakuSetteiLayer()
    Else
        Call asCreateHtml_KingakuSetteiLayer_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'*              : Rev 19.8.2   No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 24.1.4   V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 吉村
'*              : Rev 24.6.13  V2A9-1000 調整伝票における科目CD、部門CD指定の件（s-1308） by 山下
'*              : Rev 25.2.3   V2A9-1010 仕入先営業所毎の消費税計算対応（s-1303） by 吉田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    '--------------------------------------------------------
    ' データ取得処理
    '--------------------------------------------------------
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT "

    xSql = xSql & "CASE [M_企業仕入先].[合計端数桁数] "
    xSql = xSql & "WHEN 1 THEN  '1円' "
    xSql = xSql & "WHEN 2 THEN '10円' "
    xSql = xSql & "WHEN 3 THEN '100円' "
    xSql = xSql & "END , "
    xSql = xSql & "CASE [M_企業仕入先].[合計端数処理区分] "
    xSql = xSql & "WHEN 0 THEN '切り捨て' "
    xSql = xSql & "WHEN 1 THEN '四捨五入' "
    xSql = xSql & "WHEN 2 THEN '切り上げ'  "
    xSql = xSql & "END , "
    xSql = xSql & "CASE [M_企業仕入先].[消費税区分] "
    xSql = xSql & "WHEN 0 THEN '外税' "
    xSql = xSql & "WHEN 1 THEN '内税' "
    xSql = xSql & "WHEN 2 THEN '非課税' "
    xSql = xSql & "END , "
    xSql = xSql & "CASE [M_企業仕入先].[消費税計算区分] "
    xSql = xSql & "WHEN 0 THEN '企業請求単位' "
    xSql = xSql & "WHEN 1 THEN '伝票単位' "
    xSql = xSql & "WHEN 2 THEN '店舗請求単位' "
    xSql = xSql & "WHEN 3 THEN '部門請求単位' "
    xSql = xSql & "WHEN 4 THEN '営業所請求単位' "
    xSql = xSql & "END , "
    xSql = xSql & "CASE [M_企業仕入先].[消費税端数桁数] "
    xSql = xSql & "WHEN 1 THEN '1円' "
    xSql = xSql & "WHEN 2 THEN '10円' "
    xSql = xSql & "WHEN 3 THEN '100円' "
    xSql = xSql & "END , "
    xSql = xSql & "CASE [M_企業仕入先].[消費税端数処理区分] "
    xSql = xSql & "WHEN 0 THEN '切り捨て' "
    xSql = xSql & "WHEN 1 THEN '四捨五入' "
    xSql = xSql & "WHEN 2 THEN '切り上げ' "
    xSql = xSql & "END , "

    xSql = xSql & "CASE WHEN [M_企業仕入先].[消費税計算区分] <> 0 THEN "
    xSql = xSql & " '－' "
    xSql = xSql & "ELSE "
    xSql = xSql & " CASE WHEN ([M_企業仕入先].[調整伝票出力店舗] IS NULL OR [M_企業仕入先].[調整伝票出力店舗] = 0)  "
    xSql = xSql & " THEN [M_店舗_最小].[店舗名称] "
    xSql = xSql & " ELSE [M_店舗].[店舗名称] END "
    xSql = xSql & "END, "

    xSql = xSql & "CASE WHEN [M_企業仕入先].[消費税計算区分] <> 0 THEN "
    xSql = xSql & " '－' "
    xSql = xSql & "ELSE "
    xSql = xSql & " CASE WHEN ([M_企業仕入先].[調整伝票出力部門] IS NULL OR [M_企業仕入先].[調整伝票出力部門] = 0)  "
    xSql = xSql & " THEN '選択無し' "
    xSql = xSql & " ELSE [M_部門].[部門名称] END "
    xSql = xSql & "END, "

    xSql = xSql & "CASE WHEN [M_企業仕入先].[消費税計算区分] = 1 THEN "
    xSql = xSql & " '－' "
    xSql = xSql & "ELSE "
    xSql = xSql & " CASE WHEN ([M_企業仕入先].[調整伝票出力科目] IS NULL OR [M_企業仕入先].[調整伝票出力科目] = 0)  "
    xSql = xSql & " THEN '選択無し' "
    xSql = xSql & " ELSE [M_科目].[科目名称] END "
    xSql = xSql & "END, "

    xSql = xSql & "CASE [M_企業仕入先].[残高管理区分] "
    xSql = xSql & "WHEN 0 THEN 'しない' "
    xSql = xSql & "WHEN 1 THEN 'する' "
    xSql = xSql & "END  "

    xSql = xSql & ", REPLACE([M_企業仕入先].[消費税計算方法切替月度], '/', '年') + '月' AS 消費税計算方法切替月度 "
    xSql = xSql & ", CASE [M_企業仕入先].[消費税計算方法区分] "
    xSql = xSql & "       WHEN 1 THEN '税抜金額の積上げ' "
    xSql = xSql & "              ELSE '税込金額の積上げ' "
    xSql = xSql & "  END AS 消費税計算方法区分 "
    xSql = xSql & ", CASE [M_企業仕入先].[適格請求書発行事業者登録番号出力区分] "
    xSql = xSql & "       WHEN 0 THEN '出力しない' "
    xSql = xSql & "       WHEN 1 THEN '請求書に出力' "
    xSql = xSql & "       WHEN 2 THEN '支払通知書に出力' "
    xSql = xSql & "              ELSE '納品明細書に出力' "
    xSql = xSql & "  END AS 適格請求書発行事業者登録番号出力区分 "

    If (aplngMenuPhase = P_CON_MENU_SEIKYUSHO) Then
    '請求書の場合のみ↓
        xSql = xSql & ",CASE WHEN [M_取引設定].[自社表示名称] IS NULL OR [M_取引設定].[自社表示名称] = '' THEN [M_仕入先].[仕入先名称] " 
        xSql = xSql & " ELSE [M_取引設定].[自社表示名称] " 
        xSql = xSql & " END  "
        xSql = xSql & ",CASE [M_取引設定].[自社所在地表示区分] "
        xSql = xSql & " WHEN 0 THEN '表示しない' "
        xSql = xSql & " WHEN 1 THEN '表示する' "
        xSql = xSql & " ELSE '表示しない' "
        xSql = xSql & " END  "
        xSql = xSql & ",CASE [M_取引設定].[自社振込先表示区分] "
        xSql = xSql & " WHEN 0 THEN '表示しない' "
        xSql = xSql & " WHEN 1 THEN '表示する' "
        xSql = xSql & " ELSE '表示しない' "
        xSql = xSql & " END  "

        xSql = xSql & ",CASE [M_取引設定].[企業表示区分] "
        xSql = xSql & " WHEN 0 THEN '表示しない' "
        xSql = xSql & " WHEN 1 THEN "
        xSql = xSql & "     CASE WHEN [M_取引設定].[企業表示名称] IS NULL OR [M_取引設定].[企業表示名称] = '' THEN [M_企業].[企業名称] "
        xSql = xSql & "     ELSE [M_取引設定].[企業表示名称] END"
        xSql = xSql & " ELSE [M_企業].[企業名称] "
        xSql = xSql & " END  "

        xSql = xSql & ",CASE [M_取引設定].[FCｵｰﾅｰ企業名称表示区分] "
        xSql = xSql & " WHEN 0 THEN '表示しない' "
        xSql = xSql & " WHEN 1 THEN '表示する' "
        xSql = xSql & " ELSE '表示しない' "
        xSql = xSql & " END  "

        xSql = xSql & ",CASE [M_取引設定].[企業所在地表示区分] "
        xSql = xSql & " WHEN 0 THEN '表示しない' "
        xSql = xSql & " WHEN 1 THEN '表示する' "
        xSql = xSql & " ELSE '表示しない' "
        xSql = xSql & " END  "

        xSql = xSql & ",CASE WHEN [M_店舗_FC].[企業CD] IS NOT NULL THEN  1 ELSE 0 END "

    End If

    If apblnIsChoai Then
        xSql = xSql & ",[M_企業仕入先].[仕入先略称]"
    End If

    xSql = xSql & " FROM [M_企業仕入先] WITH(NOLOCK)"

    xSql = xSql & " LEFT JOIN [M_店舗] WITH(NOLOCK)"
    xSql = xSql & " ON  [M_企業仕入先].[企業CD] = [M_店舗].[企業CD]"
    xSql = xSql & " AND [M_企業仕入先].[調整伝票出力店舗] = [M_店舗].[店舗CD]"

    xSql = xSql & " LEFT JOIN [M_部門] WITH(NOLOCK)"
    xSql = xSql & " ON  [M_企業仕入先].[企業CD] = [M_部門].[企業CD]"
    xSql = xSql & " AND [M_企業仕入先].[調整伝票出力店舗] = [M_部門].[店舗CD]"
    xSql = xSql & " AND [M_企業仕入先].[調整伝票出力部門] = [M_部門].[部門CD]"

    xSql = xSql & " LEFT JOIN [M_科目] WITH(NOLOCK)"
    xSql = xSql & " ON  [M_企業仕入先].[企業CD] = [M_科目].[企業CD]"
    xSql = xSql & " AND [M_企業仕入先].[調整伝票出力科目] = [M_科目].[科目CD]"

    xSql = xSql & " LEFT JOIN ("
    xSql = xSql & "     SELECT TOP 1 [企業CD],[店舗名称]"
    xSql = xSql & "     FROM [M_店舗] WITH(NOLOCK)"
    xSql = xSql & "     WHERE [企業CD] = ?"
    xSql = xSql & "     AND [店舗区分] = 1"
    xSql = xSql & "     ORDER BY [店舗CD]"
    xSql = xSql & "     ) [M_店舗_最小]"
    xSql = xSql & " ON  [M_企業仕入先].[企業CD] = [M_店舗_最小].[企業CD]"
    Call xParameterList.AddNumeric(apKigyoCd, 8, 0)             '企業CD

    If (aplngMenuPhase = P_CON_MENU_SEIKYUSHO) Then
    '請求書の場合のみ
        xSql = xSql & " LEFT JOIN [M_取引設定] WITH(NOLOCK)"
        xSql = xSql & " ON  [M_企業仕入先].[企業CD] = [M_取引設定].[企業CD]"
        xSql = xSql & " AND [M_企業仕入先].[仕入先CD] = [M_取引設定].[仕入先CD]"

        xSql = xSql & " LEFT JOIN ("
        xSql = xSql & "     SELECT [企業CD]"
        xSql = xSql & "     FROM [M_店舗] WITH(NOLOCK)"
        xSql = xSql & "     WHERE [企業CD] = ?"
        xSql = xSql & "     AND [FCｵｰﾅｰ企業CD] <> 0"
        xSql = xSql & "     GROUP BY [企業CD]"
        xSql = xSql & "     ) [M_店舗_FC]"
        xSql = xSql & " ON  [M_企業仕入先].[企業CD] = [M_店舗_FC].[企業CD]"
        Call xParameterList.AddNumeric(apKigyoCd, 8, 0)             '企業CD

        xSql = xSql & " LEFT JOIN [M_企業] WITH(NOLOCK)"
        xSql = xSql & " ON  [M_企業仕入先].[企業CD] = [M_企業].[企業CD] "

        xSql = xSql & " LEFT JOIN [M_仕入先] WITH(NOLOCK)"
        xSql = xSql & " ON  [M_企業仕入先].[仕入先CD] = [M_仕入先].[仕入先CD] "

    End If

    xSql = xSql & " WHERE [M_企業仕入先].[企業CD] = ?"
    xSql = xSql & " AND [M_企業仕入先].[仕入先CD] = ?"

    Call xParameterList.AddNumeric(apKigyoCd, 8, 0)             '企業CD
    Call xParameterList.AddNumeric(apShiiresakiCd, 8, 0)        '仕入先CD

    Set apDBResult = cfSelectArrayData(xSql, xParameterList, "asAjaxMain(kensakuAjax_SetteiLayer.asp)")

    Select Case apDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Sub
    Case Else
        'SQL_NG
        If apDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Sub
    End Select
    

    Set xParameterList = Nothing
    
End Sub


Sub asCreateHtml_KingakuSetteiLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_KingakuSetteiLayer()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'*              : Rev 19.8.2   No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 24.1.4   V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 吉村
'*              : Rev 24.6.13  V2A9-1000 調整伝票における科目CD、部門CD指定の件（s-1308） by 山下
'************************************************************************

Const IDX_GOKEI_HASU_KETA                           = 0
Const IDX_GOKEI_HASU_KBN                            = 1
Const IDX_SHOHIZEI_KBN                              = 2
Const IDX_SHOHIZEI_KEISAN_KBN                       = 3
Const IDX_SHOHIZEI_HASU_KETA                        = 4
Const IDX_SHOHIZEI_HASU_KBN                         = 5
Const IDX_CHOSEI_TENPO                              = 6
Const IDX_CHOSEI_BUMON                              = 7
Const IDX_CHOSEI_KAMOKU                             = 8
Const IDX_ZANDAKA_KANRI_KBN                         = 9
Const IDX_TAX_RATE_CALCULATE_METHOD_CHANGE_GATSUDO  = 10
Const IDX_TAX_RATE_CALCULATE_METHOD_KUBUN           = 11
Const IDX_INVOICE_REGISTRATION_NUMBER               = 12

'-----------------↓↓↓請求書のみ↓↓↓-----------------
Const IDX_JISHA_HYOJI_NM                            = 13
Const IDX_JISHA_SHOZAI_KBN                          = 14
Const IDX_JISHA_HURIKOMI_KBN                        = 15
Const IDX_KIGYO_NM                                  = 16
Const IDX_FC_ORNER_KBN                              = 17
Const IDX_KIGYO_SHOZAI_KBN                          = 18
Const IDX_FC_TENPO                                  = 19
Dim   IDX_SHIIRESAKI_NAME
    If apblnIsChoai Then
        If (aplngMenuPhase = P_CON_MENU_SEIKYUSHO) Then
            IDX_SHIIRESAKI_NAME = 20
        Else
            IDX_SHIIRESAKI_NAME = 13
        End If
    End If

%>
<div id="divMain_Settei" style="margin-top: 10px;width:480px">
    <div style="text-align:left; margin-top:5px; margin-bottom:3px;">※設定変更が必要な場合は外食企業本部とご相談ください。</div>
    <table style="padding: 0px">
    <tr>
        <td class="cell_header cell_left"  width="250px">
            対象企業名
        </td>
        <td class="cell_field cell_left"  width="180px" nowrap>
            <% cwStr(apKigyoNm) %>
        </td>
    </tr>
    <% If apblnIsChoai Then %>
        <tr>
            <td class="cell_header cell_left">
                受注仕入先名
            </td>
            <td class="cell_field cell_left" nowrap>
                <% cwStr(apDBResult.RecordTbl(IDX_SHIIRESAKI_NAME, 0)) %>
            </td>
        </tr>
    <% End If %>
    <tr>
        <td class="cell_header cell_left">
            合計端数桁数
        </td>
        <td class="cell_field cell_left" nowrap>
            <% cwStr(apDBResult.RecordTbl(IDX_GOKEI_HASU_KETA, 0)) %>
        </td>
    </tr>
    <tr>
        <td class="cell_header cell_left">
            合計端数処理区分
        </td>
        <td class="cell_field cell_left" nowrap>
            <% cwStr(apDBResult.RecordTbl(IDX_GOKEI_HASU_KBN, 0)) %>
        </td>
    </tr>
    <tr>
        <td class="cell_header cell_left">
            消費税区分
        </td>
        <td class="cell_field cell_left" nowrap>
            <% cwStr(apDBResult.RecordTbl(IDX_SHOHIZEI_KBN, 0)) %>
        </td>
    </tr>
    <tr>
        <td class="cell_header cell_left">
            消費税計算区分
        </td>
        <td class="cell_field cell_left" nowrap>
            <% cwStr(apDBResult.RecordTbl(IDX_SHOHIZEI_KEISAN_KBN, 0)) %>
        </td>
    </tr>
    <tr>
        <td class="cell_header cell_left">
            消費税端数桁数
        </td>
        <td class="cell_field cell_left" nowrap>
            <% cwStr(apDBResult.RecordTbl(IDX_SHOHIZEI_HASU_KETA, 0)) %>
        </td>
    </tr>
    <tr>
        <td class="cell_header cell_left">
            消費税端数処理区分
        </td>
        <td class="cell_field cell_left" nowrap>
            <% cwStr(apDBResult.RecordTbl(IDX_SHOHIZEI_HASU_KBN, 0)) %>
        </td>
    </tr>
    <tr>
        <td class="cell_header cell_left">
            消費税計算方法切替月度
        </td>
        <td class="cell_field cell_left" nowrap>
            <% cwStr(apDBResult.RecordTbl(IDX_TAX_RATE_CALCULATE_METHOD_CHANGE_GATSUDO, 0)) %>
        </td>
    </tr>
    <tr>
        <td class="cell_header cell_left">
            消費税計算方法区分
        </td>
        <td class="cell_field cell_left" nowrap>
            <% cwStr(apDBResult.RecordTbl(IDX_TAX_RATE_CALCULATE_METHOD_KUBUN, 0)) %>
        </td>
    </tr>
    <tr>
        <td class="cell_header cell_left">
            消費税調整伝票出力店舗
        </td>
        <td class="cell_field cell_left" nowrap>
            <% cwStr(apDBResult.RecordTbl(IDX_CHOSEI_TENPO, 0)) %>
        </td>
    </tr>
    <tr>
        <td class="cell_header cell_left">
            消費税調整伝票出力部門
        </td>
        <td class="cell_field cell_left" nowrap>
            <% cwStr(apDBResult.RecordTbl(IDX_CHOSEI_BUMON, 0)) %>
        </td>
    </tr>
    <tr>
        <td class="cell_header cell_left">
            消費税調整伝票出力科目
        </td>
        <td class="cell_field cell_left" nowrap>
            <% cwStr(apDBResult.RecordTbl(IDX_CHOSEI_KAMOKU, 0)) %>
        </td>
    </tr>
    <tr>
        <td class="cell_header cell_left">
            残高管理
        </td>
        <td class="cell_field cell_left" nowrap>
            <% cwStr(apDBResult.RecordTbl(IDX_ZANDAKA_KANRI_KBN, 0)) %>
        </td>
    </tr>
    <tr>
        <td class="cell_header cell_left">
            適格請求書発行事業者登録番号出力区分
        </td>
        <td class="cell_field cell_left" nowrap>
            <% cwStr(apDBResult.RecordTbl(IDX_INVOICE_REGISTRATION_NUMBER, 0)) %>
        </td>
    </tr>
    <% If (aplngMenuPhase = P_CON_MENU_SEIKYUSHO) Then 
        '請求書の場合のみ
    %>
        <tr>
            <td class="cell_header_search cell_center" colspan="2">
                帳票出力名称設定
            </td>
        </tr>
        <tr>
            <td class="cell_header cell_left">
                自社表示名称
            </td>
            <td class="cell_field cell_left" nowrap>
                <% cwStr(apDBResult.RecordTbl(IDX_JISHA_HYOJI_NM, 0)) %>
            </td>
        </tr>
        <tr>
            <td class="cell_header cell_left">
                自社所在地の表示
            </td>
            <td class="cell_field cell_left" nowrap>
                <% cwStr(apDBResult.RecordTbl(IDX_JISHA_SHOZAI_KBN, 0)) %>
            </td>
        </tr>
        <tr>
            <td class="cell_header cell_left">
                自社振込先の表示
            </td>
            <td class="cell_field cell_left" nowrap>
                <% cwStr(apDBResult.RecordTbl(IDX_JISHA_HURIKOMI_KBN, 0)) %>
            </td>
        </tr>
        <tr>
            <td class="cell_header cell_left">
                企業名称表示
            </td>
            <td class="cell_field cell_left" nowrap>
                <% cwStr(apDBResult.RecordTbl(IDX_KIGYO_NM, 0)) %>
            </td>
        </tr>
        <% If (apDBResult.RecordTbl(IDX_FC_TENPO, 0) = 1) Then %>
            <tr>
                <td class="cell_header cell_left">
                    FCｵｰﾅｰ企業名称の表示
                </td>
                <td class="cell_field cell_left" nowrap>
                    <% cwStr(apDBResult.RecordTbl(IDX_FC_ORNER_KBN, 0)) %>
                </td>
            </tr>
        <% End If %>
        <tr>
            <td class="cell_header cell_left">
                企業所在地の表示
            </td>
            <td class="cell_field cell_left" nowrap>
                <% cwStr(apDBResult.RecordTbl(IDX_KIGYO_SHOZAI_KBN, 0)) %>
            </td>
        </tr>

    <% End If %>

    </table>
</div>
<%
End Sub

Sub asCreateHtml_KingakuSetteiLayer_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_KingakuSetteiLayer_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'************************************************************************
Dim xMessage
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        xMessage = MSG_ERR001
    Case Else
        xMessage = MSG_ERR057
    End Select
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />

<div id="idMessageBlock_Settei" class="messageBlock" style="width:100%; text-align: center; padding: 20px 20px 0px 20px;">
    <div id="spanMessage_Settei" class="forMessage"><% Response.Write xMessage %></div>
</div>
<%  
End Sub
%>
