<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfd90/include_ajax.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/bumon/BumonSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/bumon/BumonSelect_js.asp"-->
<!--#INCLUDE FILE="../tmfd90/bumon/BumonSearch.asp"-->
<!--#INCLUDE FILE="../tmfd90/bumon/BumonSearch_js.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_registLayer.asp
'*  機能概要    : 取引設定レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'*              : Rev 19.3.15 No.18_015 軽減税率対応(s-57) by 田原
'*              : Rev 23.4.17   V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 徳永
'*              : Rev 24.3.6 V2A9-949 請求書システムへのマスタ同期（s-1286） by 鶴丸
'*              : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198） by 村山
'*              : Rev 24.5.31 V2A9-869 請求書システムのFC対応（s-1268） by 山下
'*              : Rev 24.12.13 V2A9-1010 仕入先営業所毎の消費税計算対応（s-1303） by メーダーヴィ
'*              : Rev 25.2.19 V2A9-1126 請求書システムのFC対応(営業所出力パターン追加)（s-1376） by 戸田
'*              : Rev 25.4.9 V2A9-937 事業者登録番号出力先 設定仕様の変更（s-1281） by 伊藤
'*              : Rev 25.6.23 V2A9-1118 請求書システムへのマスタ同期対応(支払情報)（s-1368） by 伊藤
'*              : Rev 25.12.1 V2A9-1126 請求書システムのFC対応(営業所出力パターン追加)（s-1376） by 高柳
'************************************************************************
    Dim apBlnUseNewJyuhacchuFlg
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
    agstrLogName                     = apRequestDataMap.GetStr("strLogName")
    apstrWorkCreateDate              = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    aplngSelectedKigyoCode           = apRequestDataMap.GetStr("lngKigyoCode")
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then

        'メイン処理呼び出し
        Call asAjaxSearchMain()
        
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
        Call asCreateHtml_KigyoSettingSearch()
    Else
        Call asCreateHtml_KigyoSettingSearch_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asAjaxSearchMain()
'************************************************************************
'*  関数名      : Sub asAjaxSearchMain()
'*  機能概要    : 取引設定検索処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'*              : Rev 23.4.17   V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 徳永
'*              : Rev 24.3.6 V2A9-949 請求書システムへのマスタ同期（s-1286） by 鶴丸
'************************************************************************
    
    '--------------------------------------------------------
    ' 選択企業が新受発注を利用しているか
    '--------------------------------------------------------
    If Not afGetNewJyuHacchuFlg() Then
        Exit Sub
    End If

    '--------------------------------------------------------
    ' WM_取引設定_営業所情報_一時保存の削除
    '--------------------------------------------------------
    If Not afDeleteTempSave_EigyoshoInfoSetting() Then
        Exit Sub
    End If
        
    '--------------------------------------------------------
    ' WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定_一時保存の削除
    '--------------------------------------------------------
    If Not afDeleteTempSave_EigyoshoSetting() Then
        Exit Sub
    End If

    '--------------------------------------------------------
    ' 取引設定用データを取得
    '--------------------------------------------------------
    If Not afGetKigyoSettingData() Then
        Exit Sub
    End If
    If apstrSourceId = "" And apMeisaiDBResult.RecordCnt = 0 Then
    
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
    End If

    '--------------------------------------------------------
    ' データ取得処理(M_請求書発行個別設定)
    '--------------------------------------------------------
    If Not afCheckSeikyuInfoList() Then
        Exit Sub
    End If

    '--------------------------------------------------------
    ' データ取得処理(M_仕入先営業所)
    '--------------------------------------------------------
    If Not afGetShiiresakiEigyousyoCount() Then
        Exit Sub
    End If

    '--------------------------------------------------------
    ' データ取得処理(FCｵｰﾅｰ企業の有無)
    '--------------------------------------------------------
    If Not afExistsFcOwner() Then
        Exit Sub
    End If

    '--------------------------------------------------------
    ' 店舗単価使用区分取得(Ｎ価使用区分 非活性用)
    '--------------------------------------------------------
    If Not afBlnTenpogotoTankaUseKubunFlg(apblnTenpogotoTankaUseKubunFlg) Then
        Exit Sub
    End If

    '--------------------------------------------------------
    ' M_FTP企業管理_新の存在可否(店舗毎単価使用区分表示用)
    '--------------------------------------------------------
    If Not afBlnFTPKigyoKanriNewFlg(apblnFTPKigyoKanriNewFlg) Then
        Exit Sub
    End If
    
End Sub

Function afGetNewJyuHacchuFlg()
'************************************************************************
'*  関数名      : Function afGetNewJyuHacchuFlg
'*  機能概要    : 選択企業が新受発注を利用しているか
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetNewJyuHacchuFlg = False
    apBlnUseNewJyuhacchuFlg = False
    Set xParameterList = New ParameterList
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT  "
    xSql = xSql & "     M_発注ｺﾝﾄﾛｰﾙ.企業CD "                                          '0
    xSql = xSql & " FROM "
    xSql = xSql & "     M_発注ｺﾝﾄﾛｰﾙ "
    xSql = xSql & " WHERE "
    xSql = xSql & "     M_発注ｺﾝﾄﾛｰﾙ.企業CD = ? "
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8, 0)    '企業CD, numeric(8, 0)
    
    Set apMeisaiDBResult = cfIsExistData(xSql, xParameterList, "afGetNewJyuHacchuFlg(kensakuLoad_registLayser.asp)")
    Select Case apMeisaiDBResult.DetailCode
    Case SQL_SUCCESS
        apBlnUseNewJyuhacchuFlg = true
    Case SQL_DATA_NONE
        apBlnUseNewJyuhacchuFlg = false
    Case Else
        'SQL_NG
        If apMeisaiDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetNewJyuHacchuFlg = true
    
End Function

Function afDeleteTempSave_EigyoshoInfoSetting()
'************************************************************************
'*  関数名      : Function afDeleteTempSave_EigyoshoInfoSetting
'*  機能概要    : WM_取引設定_営業所情報_一時保存の削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteTempSave_EigyoshoInfoSetting = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM WM_取引設定_営業所情報_一時保存 "
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & " AND 作成日時 <= ?"
    xSql = xSql & " AND サーバー名 = ?"
    xSql = xSql & " AND 仕入先CD = ?"
    xSql = xSql & " AND 企業CD = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)    '仕入先CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8, 0)    '企業CD, numeric(8, 0)

    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteTempSave_EigyoshoInfoSetting(kensakuLoad_registLayser.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteTempSave_EigyoshoInfoSetting = True
    Case Else
        'SQL_NG
        afDeleteTempSave_EigyoshoInfoSetting = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afDeleteTempSave_EigyoshoSetting()
'************************************************************************
'*  関数名      : Function afDeleteTempSave_EigyoshoSetting
'*  機能概要    : WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定_一時保存の削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteTempSave_EigyoshoSetting = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定_一時保存 "
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & " AND 作成日時 <= ?"
    xSql = xSql & " AND サーバー名 = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteTempSave_EigyoshoSetting(kensakuLoad_registLayser.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteTempSave_EigyoshoSetting = True
    Case Else
        'SQL_NG
        afDeleteTempSave_EigyoshoSetting = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afGetKigyoSettingData()
'************************************************************************
'*  関数名      : Function afGetKigyoSettingData
'*  機能概要    : 取引設定用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'*              : Rev 19.3.15 No.18_015 軽減税率対応(s-57) 代表消費税率区分,消費税計算方法切替月度,消費税計算方法区分,適格請求書発行事業者登録番号出力区分追加 by田原
'*              : Rev 23.4.20   V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 徳永
'*              : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198） by 村山
'*              : Rev 25.4.9 V2A9-937 事業者登録番号出力先 設定仕様の変更（s-1281） by 伊藤
'*              : Rev 25.6.23 V2A9-1118 請求書システムへのマスタ同期対応(支払情報)（s-1368） by 伊藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetKigyoSettingData = False
    Set xParameterList = New ParameterList
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT  "
    ' ------------------取引設定情報
    xSql = xSql & "      M_企業.企業名称 "                                          '0
    xSql = xSql & "     ,M_企業.企業CD "                                            '1
    xSql = xSql & "     ,M_企業.企業略称 "                                          '2
    xSql = xSql & "     ,ISNULL(M_取引設定.自動出荷区分, 0) AS 自動出荷区分 "       '3
    xSql = xSql & "     ,CASE M_企業仕入先.検品制御区分 "           
    xSql = xSql & "          WHEN 0 THEN '無し' "
    xSql = xSql & "          WHEN 1 THEN '未出荷時は検品不可' "
    xSql = xSql & "          ELSE ''  "
    xSql = xSql & "          END AS 検品制御区分 "                                  '4
    xSql = xSql & "     ,ISNULL(M_企業仕入先.伝票制御区分, 0) 伝票制御区分 "        '5
    xSql = xSql & "     ,CASE M_企業仕入先.相場品使用区分 "
    xSql = xSql & "          WHEN 0 THEN '使用不可' "
    xSql = xSql & "          WHEN 1 THEN '使用可' "
    xSql = xSql & "          ELSE ''  "
    xSql = xSql & "          END AS 相場品使用区分 "                 '6
    xSql = xSql & "     ,ISNULL(M_取引設定.卸在庫管理使用区分, 0) AS 卸在庫管理使用区分 "                             '7
    xSql = xSql & "     ,ISNULL(M_取引設定.FTP出荷ﾃﾞｰﾀ更新区分, 0) AS FTP出荷ﾃﾞｰﾀ更新区分 "                           '8
    xSql = xSql & "     ,ISNULL(M_取引設定.発注時ｺﾒﾝﾄ使用区分, 0) AS 発注時ｺﾒﾝﾄ使用区分 "                             '9
    xSql = xSql & "     ,ISNULL(M_取引設定.発注ｺﾒﾝﾄﾒｰﾙ受信区分, 0) AS 発注ｺﾒﾝﾄﾒｰﾙ受信区分 "                           '10
    xSql = xSql & "     ,ISNULL(M_取引設定.追加配送区分, 0) AS 追加配送区分 "                                         '11
    xSql = xSql & "     ,ISNULL(M_取引設定.N価使用区分, 0) AS N価使用区分 "                                           '12
    xSql = xSql & "     ,ISNULL(M_取引設定.企業営業所設定区分, 1) AS 企業営業所設定区分 "                             '13
    xSql = xSql & "     ,ISNULL(M_取引設定.出荷ﾃﾞｰﾀ自動企業食材CD設定区分, 1) AS 出荷ﾃﾞｰﾀ自動企業食材CD設定区分 "     '14
    xSql = xSql & "     ,CASE ISNULL(M_企業仕入先.締日,0) "
    xSql = xSql & "          WHEN 0 THEN M_企業.締日 "
    xSql = xSql & "          ELSE M_企業仕入先.締日 "
    xSql = xSql & "          END AS 締日 "                           '15
    xSql = xSql & "     ,CASE M_企業仕入先.残高管理区分 "
    xSql = xSql & "          WHEN 0 THEN '残高管理しない' "
    xSql = xSql & "          WHEN 1 THEN '残高管理する' "
    xSql = xSql & "          ELSE ''  "
    xSql = xSql & "          END AS 残高管理区分 "                   '16 
    xSql = xSql & "     ,ISNULL([M_企業仕入先].[支払ｻｲﾄ] ,[M_企業].[支払ｻｲﾄ]) AS 支払ｻｲﾄ " '17
    xSql = xSql & "     ,ISNULL(M_企業仕入先.支払区分,0) AS 支払区分"                        '18
    xSql = xSql & "     ,CASE WHEN ISNULL(M_企業仕入先.支払日, 0) = 0 "
    xSql = xSql & "          THEN M_企業.支払日  "
    xSql = xSql & "          ELSE M_企業仕入先.支払日 "
    xSql = xSql & "          END AS 支払日 "                         '19
    xSql = xSql & "     ,ISNULL([M_企業仕入先].[支払方法] ,[M_企業].[支払方法]) AS 支払方法 " '20
    xSql = xSql & "     ,[M_企業仕入先].[消費税計算区分] AS 消費税計算区分 " '21
    xSql = xSql & "     ,[M_企業仕入先].[消費税区分] AS 消費税区分 "         '22
    xSql = xSql & "     ,CASE (CASE WHEN M_企業仕入先.消費税端数桁数 IS NULL THEN M_企業.消費税端数桁数 ELSE M_企業仕入先.消費税端数桁数 END) "
    xSql = xSql & "          WHEN 1 THEN '1円' "
    xSql = xSql & "          WHEN 2 THEN '10円' "
    xSql = xSql & "          WHEN 3 THEN '100円' "
    xSql = xSql & "          ELSE '' "
    xSql = xSql & "          END AS 消費税端数桁数 "                                 '23
    xSql = xSql & "     ,[M_企業仕入先].[消費税端数処理区分] AS 消費税端数処理区分 " '24
    ' ------------------請求先情報
    xSql = xSql & "     ,ISNULL(M_取引設定.企業表示区分, 1) AS 企業名表示区分 "                               '25
    xSql = xSql & "     ,ISNULL(M_取引設定.企業表示名称, M_企業.企業名称) AS 表示企業名称 "                   '26
    xSql = xSql & "     ,M_企業.企業名称 AS 表示企業名称_ﾏｽﾀ "                                                '27
    xSql = xSql & "     ,ISNULL(M_取引設定.企業所在地表示区分, 0) AS 請求先住所表示区分 "                     '28
    xSql = xSql & "     ,ISNULL(M_取引設定.請求先所在地郵便番号, M_企業.所在地郵便番号) AS 請求先郵便番号 "   '29
    xSql = xSql & "     ,ISNULL(M_取引設定.請求先所在地1, M_企業.所在地1) AS 請求先所在地1 "                  '30
    xSql = xSql & "     ,ISNULL(M_取引設定.請求先所在地2, M_企業.所在地2) AS 請求先所在地2 "                  '31
    xSql = xSql & "     ,M_企業.所在地郵便番号 AS 請求先郵便番号_ﾏｽﾀ "                                        '32
    xSql = xSql & "     ,M_企業.所在地1 AS 請求先所在地1_ﾏｽﾀ "                                                '33
    xSql = xSql & "     ,M_企業.所在地2 AS 請求先所在地2_ﾏｽﾀ "                                                '34
    xSql = xSql & "     ,ISNULL(M_取引設定.FCｵｰﾅｰ企業名称表示区分, 0) AS FCオーナー名表示設定 "               '35
    ' ------------------請求元情報
    xSql = xSql & "     ,ISNULL(M_取引設定.自社表示区分, 1) AS 自社名表示区分 "                                        '36
    xSql = xSql & "     ,ISNULL(M_取引設定.自社表示名称, M_仕入先.仕入先名称) AS 表示自社名称 "                        '37
    xSql = xSql & "     ,M_仕入先.仕入先名称 AS 表示自社名称_ﾏｽﾀ "                                                     '38
    xSql = xSql & "     ,ISNULL(M_取引設定.自社所在地表示区分, 0) AS 請求元住所表示区分 "                              '39
    xSql = xSql & "     ,ISNULL(M_取引設定.請求元所在地郵便番号, M_仕入先.所在地郵便番号) AS 請求元郵便番号 "          '40
    xSql = xSql & "     ,ISNULL(M_取引設定.請求元所在地1, M_仕入先.所在地1) AS 請求元所在地1 "                         '41
    xSql = xSql & "     ,ISNULL(M_取引設定.請求元所在地2, M_仕入先.所在地2) AS 請求元所在地2 "                         '42
    xSql = xSql & "     ,ISNULL(M_取引設定.請求元電話番号, M_仕入先.電話番号) AS 請求元電話番号 "                      '43
    xSql = xSql & "     ,ISNULL(M_取引設定.請求元FAX番号, M_仕入先.FAX番号) AS 請求元FAX番号 "                         '44
    xSql = xSql & "     ,M_仕入先.所在地郵便番号 AS 請求元郵便番号_ﾏｽﾀ "                                               '45
    xSql = xSql & "     ,M_仕入先.所在地1 AS 請求元所在地1_ﾏｽﾀ "                                                       '46
    xSql = xSql & "     ,M_仕入先.所在地2 AS 請求元所在地2_ﾏｽﾀ "                                                       '47
    xSql = xSql & "     ,M_仕入先.電話番号 AS 請求元電話番号_ﾏｽﾀ "                                                     '48
    xSql = xSql & "     ,M_仕入先.FAX番号 AS 請求元FAX番号_ﾏｽﾀ "                                                       '49
    xSql = xSql & "     ,ISNULL(M_取引設定.自社振込先表示区分, 0) AS 振込先情報表示設定 "                              '50
    xSql = xSql & "     ,ISNULL(M_取引設定.請求元取引銀行CD, M_仕入先.取引銀行CD) AS 請求元取引銀行CD "                '51
    xSql = xSql & "     ,ISNULL(M_取引設定.請求元取引銀行支店CD, M_仕入先.取引銀行支店CD) AS 請求元取引銀行支店CD "    '52
    xSql = xSql & "     ,ISNULL(M_取引設定.請求元預金種別, M_仕入先.預金種別) AS 請求元預金種別 "                      '53
    xSql = xSql & "     ,ISNULL(M_取引設定.請求元口座番号, M_仕入先.口座番号) AS 請求元口座番号 "                      '54
    xSql = xSql & "     ,ISNULL(M_取引設定.請求元口座名, M_仕入先.口座名) AS 請求元口座名 "                            '55
    xSql = xSql & "     ,M_仕入先.取引銀行CD AS 請求元取引銀行CD_ﾏｽﾀ "                                                 '56
    xSql = xSql & "     ,M_銀行.銀行名 AS 請求元取引銀行名_ﾏｽﾀ "                                                       '57
    xSql = xSql & "     ,M_仕入先.取引銀行支店CD AS 請求元取引銀行支店CD_ﾏｽﾀ "                                         '58
    xSql = xSql & "     ,M_銀行支店.支店名 AS 請求元取引銀行支店名_ﾏｽﾀ "                                               '59
    xSql = xSql & "     ,M_仕入先.預金種別 AS 請求元預金種別_ﾏｽﾀ "                                                     '60
    xSql = xSql & "     ,M_仕入先.口座番号 AS 請求元口座番号_ﾏｽﾀ "                                                     '61
    xSql = xSql & "     ,M_仕入先.口座名 AS 請求元口座名_ﾏｽﾀ "                                                         '62
    xSql = xSql & "     ,ISNULL(M_取引設定.営業所指定出力時設定区分,0) AS 営業所指定出力時設定 "                       '63
    xSql = xSql & "     ,CASE WHEN M_取引設定.企業CD IS NULL THEN 0 ELSE 1 END AS 選択企業の取引設定ﾏｽﾀの有無 "        '64
    ' ------------------請求先情報_表示制御用
    xSql = xSql & "     ,CASE WHEN ISNULL(M_取引設定.企業表示名称, '') = '' THEN 1 ELSE 0 END AS 表示企業名称ﾏｽﾀ表示ﾌﾗｸﾞ "                  '65
    xSql = xSql & "     ,CASE WHEN ISNULL(M_取引設定.請求先所在地郵便番号, '') = '' THEN 1 ELSE 0 END AS 請求先所在地ﾏｽﾀ表示ﾌﾗｸﾞ "          '66
    ' ------------------請求元情報_表示制御用
    xSql = xSql & "     ,CASE WHEN ISNULL(M_取引設定.自社表示名称, '') = '' THEN 1 ELSE 0 END AS 自社表示名称ﾏｽﾀ表示ﾌﾗｸﾞ "                  '67
    xSql = xSql & "     ,CASE WHEN ISNULL(M_取引設定.請求元所在地郵便番号, '') = '' THEN 1 ELSE 0 END AS 請求元所在地ﾏｽﾀ表示ﾌﾗｸﾞ "          '68
    xSql = xSql & "     ,CASE WHEN ISNULL(M_取引設定.請求元取引銀行CD, 0) = 0 THEN 1 ELSE 0 END AS 請求元取引銀行ﾏｽﾀ表示ﾌﾗｸﾞ "            '69
    ' ---軽減税率対応分
    xSql = xSql & "     ,ISNULL(M_取引設定.消費税率区分, ?) AS 代表消費税率区分 "                                                         '70
    Call xParameterList.AddNumeric(P_CON_KIGYO_SETTING_DATA_VALUE_DAIHYO_TAX_RATE_KUBUN_BASE_CONFORM, 1, 0)
    xSql = xSql & "     ,CONCAT(LEFT(M_企業仕入先.消費税計算方法切替月度, 4),'年',RIGHT(M_企業仕入先.消費税計算方法切替月度, 2),'月度') " '71
    xSql = xSql & "         AS 消費税計算方法切替月度 "
    xSql = xSql & "     ,CASE WHEN M_企業仕入先.消費税計算方法区分 = 1 THEN '税抜金額の積上げ' "
    xSql = xSql & "           WHEN M_企業仕入先.消費税計算方法区分 = 2 THEN '税込金額の積上げ' "
    xSql = xSql & "           ELSE '' "
    xSql = xSql & "     END AS 消費税計算方法区分 "                                                                     '72
    xSql = xSql & "     ,M_企業仕入先.適格請求書発行事業者登録番号出力区分 "                                               '73
    xSql = xSql & "     ,CASE WHEN M_企業仕入先.店舗毎単価使用区分 = 0 THEN '使用しない' "
    xSql = xSql & "           WHEN M_企業仕入先.店舗毎単価使用区分 = 1 THEN '使用する' "
    xSql = xSql & "           ELSE '使用しない' "
    xSql = xSql & "     END AS 店舗毎単価使用区分 "                                                                    '74
    '請求書システムへのマスタ同期分 
    xSql = xSql & "    ,[M_企業仕入先].[特定項目設定権限区分] "        '75
    xSql = xSql & "    ,[M_企業仕入先].[請求システム出力区分] AS 請求システム出力区分 "    '76
    xSql = xSql & "    ,CASE WHEN ISNULL([M_取引設定].[自社管理コード使用フラグ], 0) = 1 THEN 1 ELSE 0 END AS 自社管理コード使用区分 "    '77
    '適格請求書発行事業者登録番号出力区分の活性/非活性制御用
    xSql = xSql & "    ,[M_仕入先].[適格請求書発行事業者登録番号] "                               '79
    xSql = xSql & " FROM "
    xSql = xSql & "     M_企業 "
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "     M_企業仕入先 "
    xSql = xSql & " ON "
    xSql = xSql & "     M_企業仕入先.企業CD = M_企業.企業CD "
    xSql = xSql & " AND M_企業仕入先.仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)    '仕入先CD, numeric(8, 0)
    xSql = xSql & " INNER JOIN "
    xSql = xSql & "     M_仕入先 "
    xSql = xSql & " ON "
    xSql = xSql & "     M_仕入先.仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)    '仕入先CD, numeric(8, 0)
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "     M_取引設定 "
    xSql = xSql & " ON "
    xSql = xSql & "     M_取引設定.企業CD = M_企業.企業CD "
    xSql = xSql & " AND M_取引設定.仕入先CD = M_仕入先.仕入先CD "
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "     M_銀行 "
    xSql = xSql & " ON "
    xSql = xSql & "     M_銀行.銀行CD = M_仕入先.取引銀行CD "
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "     M_銀行支店 "
    xSql = xSql & " ON "
    xSql = xSql & "     M_銀行支店.銀行CD = M_仕入先.取引銀行CD "
    xSql = xSql & " AND M_銀行支店.銀行支店CD = M_仕入先.取引銀行支店CD "
    xSql = xSql & " WHERE "
    xSql = xSql & "     M_企業.企業CD = ? "
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8, 0)    '企業CD, numeric(8, 0)

    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetKigyoSettingData(kensakuLoad_registLayser.asp)")
    
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If apMeisaiDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetKigyoSettingData = True
    
End Function
%>

<%
Function afCheckSeikyuInfoList()
'************************************************************************
'*  関数名      : Function afCheckSeikyuInfoList
'*  機能概要    : M_請求書発行個別設定より必要情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*              : Rev 24.3.6 V2A9-949 請求書システムへのマスタ同期（s-1286） by 鶴丸
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xSystemDate
    xSystemDate = LEFT(cfSetDatetime(),10)
    
    afCheckSeikyuInfoList = False
    
    Set xParameterList = New ParameterList
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT * FROM " & LINK_SERVER_SEIKYU & "[M_請求書発行個別設定] WITH(NOLOCK)"

    xSql = xSql & " WHERE [M_請求書発行個別設定].[利用者区分] = 2 "
    xSql = xSql & "   AND [M_請求書発行個別設定].[階層1CD] = ? "
    xSql = xSql & "   AND [M_請求書発行個別設定].[請求書書式] = 0 "
    xSql = xSql & "   AND [M_請求書発行個別設定].[受取利用者区分] = 3 "
    xSql = xSql & "   AND [M_請求書発行個別設定].[受取階層1CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 18,0) '階層1CD, numeric(18, 0)
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 18,0) '受取階層1CD, numeric(18, 0)
    
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, aplngSeikyu_Setting, aparrSeikyu_Setting, "afCheckSeikyuInfoList(kensakuLoad_registLayser.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS

    Case SQL_DATA_NONE
        Erase aparrSeikyu_Setting
    Case Else
        'SQL_NG
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    
    afCheckSeikyuInfoList = True
    
End Function    
%>

<%
Function afGetShiiresakiEigyousyoCount()
'************************************************************************
'*  関数名      : Function afGetShiiresakiEigyousyoCount
'*  機能概要    : M_仕入先営業所より必要情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 24.2.26 V2A9-949 請求書システムへのマスタ同期（s-1286） by 鶴丸
'************************************************************************

    Dim xSql
    Dim xParameterList
    Dim xResultCode
    
    afGetShiiresakiEigyousyoCount = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT COUNT(*) FROM [M_仕入先営業所]"               
    xSql = xSql & " WHERE [M_仕入先営業所].[仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0) '仕入先CD, numeric(8, 0)    
    
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, aparrShiiresakiEigyousyo_Setting, "afGetShiiresakiEigyousyoCount(kensakuAjax_registLayer.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        aparrShiiresakiEigyousyo_Setting = CLng(aparrShiiresakiEigyousyo_Setting) 
    Case Else
        'SQL_NG
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    afGetShiiresakiEigyousyoCount = True
    
End Function    
%>

<%
Function afExistsFcOwner()
'************************************************************************
'*  関数名      : Function afExistsFcOwner
'*  機能概要    : M_店舗より必要情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 24.5.31 V2A9-869 請求書システムのFC対応（s-1268） by 山下
'************************************************************************

    Dim xSql
    Dim xParameterList
    Dim xResultCode
    
    afExistsFcOwner = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT * FROM [M_店舗]"               
    xSql = xSql & " WHERE [M_店舗].[企業CD] = ? "             
    xSql = xSql & "   AND [M_店舗].[FCｵｰﾅｰ企業CD] <> 0 "
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0) '企業CD, numeric(8, 0)   

    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afExistsFcOwner(kensakuLoad_registLayser.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        apblnExistsFcOwner = true 
    Case SQL_DATA_NONE
        apblnExistsFcOwner = false
    Case Else
        'SQL_NG
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    afExistsFcOwner = True
    
End Function
%>

<%
Function afBlnTenpogotoTankaUseKubunFlg(ByRef vExistFlgResult)
'************************************************************************
'*  関数名      : Function afBlnTenpogotoTankaUseKubunFlg
'*  機能概要    : M_企業仕入先.店舗毎単価使用区分=1の存在可否を判断
'*  引数        : vExistFlgResult : 存在フラグ (ByRef)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 23.4.20   V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 徳永
'*              : Rev 24.5.15   V2A9-470 仕入先自社管理コードの項目追加（s-1198） by 村山
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    Dim xResultCode
    
    afBlnTenpogotoTankaUseKubunFlg = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT TOP 1 * "
    xSql = xSql & " FROM [M_企業仕入先] WITH(NOLOCK)"
    xSql = xSql & " WHERE [M_企業仕入先].[企業CD] = ?"
    xSql = xSql & " AND [M_企業仕入先].[仕入先CD] = ?"
    xSql = xSql & " AND [M_企業仕入先].[店舗毎単価使用区分] = 1"
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0) '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0) '仕入先CD, numeric(8, 0)

    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afBlnTenpogotoTankaUseKubunFlg(kensakuLoad_registLayser.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        vExistFlgResult = True
    Case SQL_DATA_NONE
        vExistFlgResult = False
    Case Else
        'SQL_NG
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select

    afBlnTenpogotoTankaUseKubunFlg = True

    Set xParameterList = Nothing

End Function
%>

<%
Function afBlnFTPKigyoKanriNewFlg(ByRef vExistFlgResult)
'************************************************************************
'*  関数名      : Function afBlnFTPKigyoKanriNewFlg
'*  機能概要    : M_FTP企業管理_新の存在可否を判断
'*  引数        : vExistFlgResult : 存在フラグ (ByRef)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 23.4.20   V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 徳永
'*              : Rev 24.5.15   V2A9-470 仕入先自社管理コードの項目追加（s-1198） by 村山
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    Dim xResultCode
    
    afBlnFTPKigyoKanriNewFlg = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT TOP 1 * "
    xSql = xSql & " FROM [M_FTP企業管理_新] WITH(NOLOCK)"
    xSql = xSql & " WHERE [M_FTP企業管理_新].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0) '企業CD, numeric(8, 0)

    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afBlnFTPKigyoKanriNewFlg(kensakuLoad_registLayser.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        vExistFlgResult = True
    Case SQL_DATA_NONE
        vExistFlgResult = False
    Case Else
        'SQL_NG
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select

    afBlnFTPKigyoKanriNewFlg = True

    Set xParameterList = Nothing

End Function
%>

<%
Sub asCreateHtml_KigyoSettingSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_KigyoSettingSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'*              : Rev 19.3.15 No.18_015 軽減税率対応(s-57) 代表消費税率区分,消費税計算方法切替月度,消費税計算方法区分,適格請求書発行事業者登録番号出力区分追加 by田原
'*              : Rev 24.3.6 V2A9-949 請求書システムへのマスタ同期（s-1286） by 鶴丸
'*              : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198） by 村山
'*              : Rev 24.5.31 V2A9-869 請求書システムのFC対応（s-1268） by 山下
'*              : Rev 25.2.19 V2A9-1126 請求書システムのFC対応(営業所出力パターン追加)（s-1376） by 戸田
'*              : Rev 25.4.9 V2A9-937 事業者登録番号出力先 設定仕様の変更（s-1281） by 伊藤
'*              : Rev 25.6.23 V2A9-1118 請求書システムへのマスタ同期対応(支払情報)（s-1368） by 伊藤
'************************************************************************
    Dim xMessageHacchuKbn
    Dim xMessageHacchuKbnBody1
    Dim xMessageHacchuKbnBody21
    Dim xMessageHacchuKbnBody22
    Dim xMessageHacchuKbnBody31
    Dim xMessageHacchuKbnBody32

    Dim xSakiNameInput
    Dim xSakiZipCodeInput
    Dim xSakiAddress1Input
    Dim xSakiAddress2Input
    Dim xMotoNameInput
    Dim xMotoZipCodeInput
    Dim xMotoAddress1Input
    Dim xMotoAddress2Input
    Dim xMotoTelInput
    Dim xMotoFaxInput

    Dim xMotoBankCodeInput
    Dim xMotoBankBranchCodeInput
    Dim xMotoYokinTypeInput
    Dim xMotoBankAccountNumberInput
    Dim xMotoBankAccountNameInput

    '自社管理コード画面用
    Dim xIdx

    Select Case Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_DENPYO_SEIGYO_KBN,0))
    Case P_CON_KIGYO_SETTING_DATA_DENPYO_SEIGYO_NON
        xMessageHacchuKbn = "無し"
        xMessageHacchuKbnBody1 = "買掛締実行以後、伝票訂正できません"
        xMessageHacchuKbnBody21 = "買掛締実行以後、伝票訂正できません"
        xMessageHacchuKbnBody22 = ""
        xMessageHacchuKbnBody31 = "買掛締実行以後、伝票訂正できません"
        xMessageHacchuKbnBody32 = ""
    Case P_CON_KIGYO_SETTING_DATA_DENPYO_SEIGYO_ALWAYS
        xMessageHacchuKbn = "発注分常時"
        xMessageHacchuKbnBody1 = "常に伝票訂正(数量、金額)できません"
        xMessageHacchuKbnBody21 = "買掛締実行以後、伝票訂正できません"
        xMessageHacchuKbnBody22 = ""
        xMessageHacchuKbnBody31 = "買掛締実行以後、伝票訂正できません"
        xMessageHacchuKbnBody32 = ""
    Case P_CON_KIGYO_SETTING_DATA_DENPYO_SEIGYO_SOHO_ALWAYS
        xMessageHacchuKbn = "双方確定後（発注分常時）"
        xMessageHacchuKbnBody1 = "常に伝票訂正(数量、金額)できません"
        xMessageHacchuKbnBody21 = "出荷完了以後、伝票訂正できません"
        xMessageHacchuKbnBody22 = "出荷確定時も違算が発生する内容での伝票確定できません"
        xMessageHacchuKbnBody31 = "検品完了以後、伝票訂正できません"
        xMessageHacchuKbnBody32 = "検品時も違算が発生する内容での伝票確定できません"
    Case P_CON_KIGYO_SETTING_DATA_DENPYO_SEIGYO_SOHO
        xMessageHacchuKbn = "双方確定後"
        xMessageHacchuKbnBody1 = "出荷と検品が双方完了以後、伝票訂正できません"
        xMessageHacchuKbnBody21 = "出荷完了以後、伝票訂正できません"
        xMessageHacchuKbnBody22 = "出荷確定時も違算が発生する内容での伝票確定できません"
        xMessageHacchuKbnBody31 = "検品完了以後、伝票訂正できません"
        xMessageHacchuKbnBody32 = "検品時も違算が発生する内容での伝票確定できません"
    End Select

    IF apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_NAME,0) = "" Then
        xSakiNameInput = apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_NAME_MASTER,0)
    Else
        xSakiNameInput = apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_NAME,0)
    End If
    IF apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_ZIPCODE,0) = "" Then
        xSakiZipCodeInput = apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_ZIPCODE_MASTER,0)
    Else
        xSakiZipCodeInput = apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_ZIPCODE,0)
    End If
    IF apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_ZIPCODE,0) = "" Then
        xSakiAddress1Input = apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_ADDR1_MASTER,0)
    Else
        xSakiAddress1Input = apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_ADDR1,0)
    End If
    IF apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_ZIPCODE,0) = "" Then
        xSakiAddress2Input = apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_ADDR2_MASTER,0)
    Else
        xSakiAddress2Input = apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_ADDR2,0)
    End If

    IF apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_NAME,0) = "" Then
        xMotoNameInput = apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_NAME_MASTER,0)
    Else
        xMotoNameInput = apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_NAME,0)
    End If
    IF apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_ZIPCODE,0) = "" Then
        xMotoZipCodeInput = apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_ZIPCODE_MASTER,0)
    Else
        xMotoZipCodeInput = apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_ZIPCODE,0)
    End If
    IF apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_ZIPCODE,0) = "" Then
        xMotoAddress1Input = apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_ADDR1_MASTER,0)
    Else
        xMotoAddress1Input = apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_ADDR1,0)
    End If
    IF apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_ZIPCODE,0) = "" Then
        xMotoAddress2Input = apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_ADDR2_MASTER,0)
    Else
        xMotoAddress2Input = apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_ADDR2,0)
    End If
    IF apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_ZIPCODE,0) = "" Then
        xMotoTelInput = apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_TEL_MASTER,0)
    Else
        xMotoTelInput = apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_TEL,0)
    End If
    IF apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_ZIPCODE,0) = "" Then
        xMotoFaxInput = apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_FAX_MASTER,0)
    Else
        xMotoFaxInput = apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_FAX,0)
    End If

    IF Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_BANK_CODE,0)) = P_CON_BANK_SELECT_NON Then
        xMotoBankCodeInput = apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_BANK_CODE_MASTER,0)
    Else
        xMotoBankCodeInput = apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_BANK_CODE,0)
    End If
    IF Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_BANK_CODE,0)) = P_CON_BANK_SELECT_NON Then
        xMotoBankBranchCodeInput = apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_BANK_BRANCH_CODE_MASTER,0)
    Else
        xMotoBankBranchCodeInput = apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_BANK_BRANCH_CODE,0)
    End If
    IF Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_BANK_CODE,0)) = P_CON_BANK_SELECT_NON Then
        xMotoYokinTypeInput = apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_YOKIN_TYPE_MASTER,0)
    Else
        xMotoYokinTypeInput = apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_YOKIN_TYPE,0)
    End If
    IF Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_BANK_CODE,0)) = P_CON_BANK_SELECT_NON Then
        xMotoBankAccountNumberInput = apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_BANK_ACCOUNT_NUMBER_MASTER,0)
    Else
        xMotoBankAccountNumberInput = apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_BANK_ACCOUNT_NUMBER,0)
    End If
    IF Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_BANK_CODE,0)) = P_CON_BANK_SELECT_NON Then
        xMotoBankAccountNameInput = apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_BANK_ACCOUNT_NAME_MASTER,0)
    Else
        xMotoBankAccountNameInput = apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_BANK_ACCOUNT_NAME,0)
    End If

%>
<form id="frmKigyoSetting" name="frmKigyoSetting">
	<div id="divShiiresakiName" style="margin-top:20px;margin-bottom:10px;">
		<table>
		<tr>
            <td class="cell_header" width="720px">
                <% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_KIGYO_NAME,0)) %>
                <input id="strKigyoName_Mail" type="hidden" name="strKigyoName_Mail" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_KIGYO_NAME, 0)) %>" />
            </td>
        </tr>
        <tr class="displaySwitchMain">
            <td class="container">
                <div class="sample-container">
                <%If CDbl(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SETTEI_KENGEN_KBN,0)) = P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO Then %>
                    <div class="sample-SettingKengenKubun"></div>
                    <span>企業に設定権限がある項目です</span>
                <%End If%>
                </div>
                <div>
                    <img src="<% cwStr(G_CON_IMG_BTN_SUB_RESET) %>" name="imgReset_KigyoSetting" class="img_button right" style="margin: 10px 10px 0px 0px;" alt="入力リセット" title="入力リセット" />
                </div>
            </td>
		</tr>
		</table>
	</div>

    <div style="width: 100%">

    </div>

    <%'--自社管理コード設定レイヤを開く場合はメインタブ全体を一時的に非表示にする--%>
    <div id="divRegistLayerTab" class="displaySwitchMain">

    <%'--------- タブヘッダ部分 ---------- '%>
	<div id="divTab">
		<table width="150px" id="tab_Torihiki" class="tbl_TabHead" onClick="asChangeTab(<% cwStr(P_CON_TAB_TORIHIKI) %>);">
		<tr>
			<td class="cell_tab cell_tab_on cell_center cell_tab" id="cell_Torihiki" nowrap>取引設定情報</td>
		</tr>
		</table>
		<table width="150px" id="tab_Seikyusaki" class="tbl_TabHead" onClick="asChangeTab(<% cwStr(P_CON_TAB_SEIKYUSAKI) %>);">
		<tr>
			<td class="cell_tab cell_tab_off cell_center cell_tab" id="cell_Seikyusaki" nowrap>請求先情報</td>
		</tr>
		</table>
		<table width="150px" id="tab_Seikyumoto" class="tbl_TabHead" onClick="asChangeTab(<% cwStr(P_CON_TAB_SEIKYUMOTO) %>);">
		<tr>
			<td class="cell_tab cell_tab_off cell_center cell_tab" id="cell_Seikyumoto" nowrap>請求元情報</td>
		</tr>
		</table>
		<table width="880px" style="clear:both;">
		<tr>
			<td style="height: 1px; background-color: #ff3333; font-size: 1pt;">&nbsp</td>
		</tr>
		</table>
	</div>

    <%'--------- 取引設定情報タブ ---------- '%>
    <table width="100%" id="tbl_Torihiki" class="tbl_radius tbl_shadow tbl_border tbl_Tab">
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF400_TMFD90_SetteiKengenKubun')">
                    特定項目設定権限区分
                </span>
            </td>
            <td class="cell_field" nowrap>
                <% '管理者ログオンまたは特定項目設定権限区分が2(仕入先)の場合、ラジオボタン表示%>
                <% If apblnIsAspit Or CDbl(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SETTEI_KENGEN_KBN,0)) = P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_SHIIRESAKI Then %>
                <label for="intSetteiKengenKubunKigyo<% cwStr(P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO) %>">
                    <input type="radio" name="intSetteiKengenKubun"
                        id="intSetteiKengenKubunKigyo<% cwStr(P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO) %>"
                        value="<% cwStr(P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SETTEI_KENGEN_KBN,0), P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO)) %> />企業
                </label>
                <label for="intSetteiKengenKubunShiiresaki<% cwStr(P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_SHIIRESAKI) %>">
                    <input type="radio" name="intSetteiKengenKubun"
                        id="intSetteiKengenKubunShiiresaki<% cwStr(P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_SHIIRESAKI) %>"
                        value="<% cwStr(P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_SHIIRESAKI) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SETTEI_KENGEN_KBN,0), P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_SHIIRESAKI)) %> />仕入先
                </label>
                <% '管理者以外のログオンの場合、ラベル表示%>
                <% Else %>
                    <input id="intSetteiKengenKubun" type="hidden" name="intSetteiKengenKubun" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SETTEI_KENGEN_KBN, 0)) %>" />
                    <% If CDbl(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SETTEI_KENGEN_KBN, 0)) = P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO Then %>企業
                    <% Else %>仕入先
                    <% End If %>
                <% End If %>
                <input id="intSetteiKengenKubun_BeforeChange" type="hidden" name="intSetteiKengenKubun_BeforeChange" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SETTEI_KENGEN_KBN, 0)) %>" />
            </td>
        </tr>

        <% Call asOutputRowByArrIndex("企業コード",P_CON_KIGYO_SETTING_DATA_INDEX_KIGYO_CODE) %>
        <% Call asOutputRowByArrIndex("企業略称",P_CON_KIGYO_SETTING_DATA_INDEX_KIGYO_RYAKUSHO) %>

        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMFD90_JidoSyukkaKbn')">
                    自動出荷区分
                </span>
            </td>
            <td class="cell_field" nowrap>
                <label for="idJidoSyukkaKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_JIDO_SYUKKA_NON) %>">
                    <input type="radio" name="idJidoSyukkaKbn"
                        id="idJidoSyukkaKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_JIDO_SYUKKA_NON) %>"
                        value="<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_JIDO_SYUKKA_NON) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_JIDO_SYUKKA_KBN,0), P_CON_KIGYO_SETTING_DATA_VALUE_JIDO_SYUKKA_NON)) %>
                        />自動出荷なし
                </label>
                <label for="idJidoSyukkaKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_JIDO_SYUKKA_ON) %>">
                    <input type="radio" name="idJidoSyukkaKbn"
                        id="idJidoSyukkaKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_JIDO_SYUKKA_ON) %>"
                        value="<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_JIDO_SYUKKA_ON) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_JIDO_SYUKKA_KBN,0), P_CON_KIGYO_SETTING_DATA_VALUE_JIDO_SYUKKA_ON)) %>
                        />発注分
                </label>
                <label for="idJidoSyukkaKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_JIDO_SYUKKA_ALL) %>">
                    <input type="radio" name="idJidoSyukkaKbn"
                        id="idJidoSyukkaKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_JIDO_SYUKKA_ALL) %>"
                        value="<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_JIDO_SYUKKA_ALL) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_JIDO_SYUKKA_KBN,0), P_CON_KIGYO_SETTING_DATA_VALUE_JIDO_SYUKKA_ALL)) %>
                        />全伝票
                </label>
                <input type="hidden" id="hidJidoSyukkaKbn" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_JIDO_SYUKKA_KBN,0)) %>" />
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMFD90_KenpinSeigyoKbn')">
                    検品制御区分
                </span>
            </td>
            <td class="cell_field" nowrap>
                    <% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_KENPIN_SEIGYO_KBN,0)) %>
            </td>
        </tr>
        <tr>
            <td class="cell_header" rowspan="2">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMFD90_DenpyoSeigyoKbn')">
                    伝票制御区分
                </span>
            </td>
            <td class="cell_field" nowrap>
                    <% cwStr(xMessageHacchuKbn) %>
            </td>
        </tr>
        <tr>
            <td class="" nowrap>
                <table style="width:100.8%;margin:-1.5px -2px -2px -2px;">
                    <tbody>
                        <tr>
                            <td class="cell_field" nowrap="">
                                発注伝票
                            </td>
                            <td class="cell_field" style="width:360px;" nowrap="">
                                <% cwStr(xMessageHacchuKbnBody1) %>
                            </td>
                        </tr>
                        <tr>
                            <td class="cell_field" nowrap="">
                                企業起票新規伝票
                            </td>
                            <td class="cell_field" nowrap="">
                                <% cwStr(xMessageHacchuKbnBody21) %>
                                <% If xMessageHacchuKbnBody22 <> "" Then %>
                                    <br>
                                    <% cwStr(xMessageHacchuKbnBody22) %>
                                <% End If %>
                            </td>
                        </tr>
                        <tr>
                            <td class="cell_field" nowrap="">
                                仕入先起票新規伝票
                            </td>
                            <td class="cell_field" nowrap="">
                                <% cwStr(xMessageHacchuKbnBody31) %>
                                <% If xMessageHacchuKbnBody32 <> "" Then %>
                                    <br>
                                    <% cwStr(xMessageHacchuKbnBody32) %>
                                <% End If %>
                            </td>
                        </tr>
                    </tbody>
                </table>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMFD90_SoubahinKbn')">
                    相場品使用区分
                </span>
            </td>
            <td class="cell_field" nowrap>
                    <% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SOUBAHIN_KBN,0)) %>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMFD90_Oroshizaiko')">
                    卸在庫管理使用区分
                </span>
            </td>
            <td class="cell_field" nowrap>
                <% If apblnIsAspit Then %>
                <span class="input_kigyo_setting_oroshizaiko">
                    <label for="idOroshizaikoKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF) %>">
                        <input type="radio" name="idOroshizaikoKbn"
                            id="idOroshizaikoKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF) %>"
                            value="<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF) %>"
                            <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_OROSHIZAIKO_KBN,0), P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF)) %>
                            />使用しない
                    </label>
                    <label for="idOroshizaikoKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON) %>">
                        <input type="radio" name="idOroshizaikoKbn"
                            id="idOroshizaikoKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON) %>"
                            value="<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON) %>"
                            <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_OROSHIZAIKO_KBN,0), P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON)) %>
                            />使用する
                    </label>
                    <input type="hidden" id="hidOroshizaikoKbn" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_OROSHIZAIKO_KBN,0)) %>" />
                </span>
                <% Else %>
                <span class="lbl_kigyo_setting_oroshizaiko">
                    <% If CLng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_OROSHIZAIKO_KBN,0)) = P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON Then %>
                        使用する
                    <% Else %>
                        使用しない
                    <% End If %>
                    <input type="hidden" id="hidOroshizaikoKbn" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_OROSHIZAIKO_KBN,0)) %>" />
                </span>
                <% End If %>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMFD90_FTPDataKbn')">
                    ＦＴＰ出荷データ更新区分
                </span>
            </td>
            <td class="cell_field" nowrap>
                <label for="idFtpDataKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_FTP_JISYA) %>">
                    <input type="radio" name="idFtpDataKbn"
                        id="idFtpDataKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_FTP_JISYA) %>"
                        value="<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_FTP_JISYA) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_FTP_SYUKKA_DATA_KBN,0), P_CON_KIGYO_SETTING_DATA_VALUE_FTP_JISYA)) %>
                        />自社の単価を使用(ASPIT上の単価とのチェック有)
                </label>
                <label for="idFtpDataKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_FTP_ASPIT) %>">
                    <input type="radio" name="idFtpDataKbn"
                        id="idFtpDataKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_FTP_ASPIT) %>"
                        value="<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_FTP_ASPIT) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_FTP_SYUKKA_DATA_KBN,0), P_CON_KIGYO_SETTING_DATA_VALUE_FTP_ASPIT)) %>
                        />ASPIT上の単価を使用
                </label>
                
                    <img src="<% cwStr(G_CON_IMG_BTN_EIGYOSHO_SETTING_GRAY) %>" name="imgKigyoSettingEigyoshoSettingGray" class="img_button" alt="営業所設定" title="営業所設定" 
                        disabled="true" style="vertical-align: middle;cursor:default;
                        <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_FTP_SYUKKA_DATA_KBN,0)) = P_CON_KIGYO_SETTING_DATA_VALUE_FTP_ASPIT Then %>
                        display:none;
                        <% End If %>
                        ">
                    <img src="<% cwStr(G_CON_IMG_BTN_EIGYOSHO_SETTING) %>" name="imgKigyoSettingEigyoshoSetting" class="img_button" alt="営業所設定" title="営業所設定"
                        style="vertical-align: middle;
                        <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_FTP_SYUKKA_DATA_KBN,0)) = P_CON_KIGYO_SETTING_DATA_VALUE_FTP_JISYA Then %>
                        display:none;
                        <% End If %>
                        ">

                <input type="hidden" id="hidFtpDataKbn" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_FTP_SYUKKA_DATA_KBN,0)) %>" />
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMFD90_HacchuCommentKbn')">
                    発注時コメント使用区分
                </span>
            </td>
            <td class="cell_field" nowrap>
                <label for="idHacchuCommentKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF) %>">
                    <input type="radio" name="idHacchuCommentKbn"
                        id="idHacchuCommentKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF) %>"
                        value="<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_HACCHU_COMMENT_KBN,0), P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF)) %>
                        />使用しない
                </label>
                <label for="idHacchuCommentKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON) %>">
                    <input type="radio" name="idHacchuCommentKbn"
                        id="idHacchuCommentKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON) %>"
                        value="<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_HACCHU_COMMENT_KBN,0), P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON)) %>
                        />使用する
                </label>
                <input type="hidden" id="hidHacchuCommentKbn" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_HACCHU_COMMENT_KBN,0)) %>" />
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMFD90_HacchuCommentMail')">
                    発注コメントメール受信区分
                </span>
            </td>
            <td class="cell_field" nowrap>
                <label for="idHacchuMailKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF) %>">
                    <input type="radio" name="idHacchuMailKbn"
                        id="idHacchuMailKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF) %>"
                        value="<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_HACCHU_COMMENT_MAIL_KBN,0), P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF)) %>
                        />受信しない
                </label>
                <label for="idHacchuMailKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON) %>">
                    <input type="radio" name="idHacchuMailKbn"
                        id="idHacchuMailKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON) %>"
                        value="<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_HACCHU_COMMENT_MAIL_KBN,0), P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON)) %>
                        />受信する
                </label>
                <input type="hidden" id="hidHacchuMailKbn" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_HACCHU_COMMENT_MAIL_KBN,0)) %>" />
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMFD90_TsuikaHaisoKbn')">
                    追加配送区分
                </span>
            </td>
            <td class="cell_field" nowrap>
                <label for="idTsuikaHaisoKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF) %>">
                    <input type="radio" name="idTsuikaHaisoKbn"
                        id="idTsuikaHaisoKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF) %>"
                        value="<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_TSUIKA_HAISO_KBN,0), P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF)) %>
                        <% If apBlnUseNewJyuhacchuFlg = false Then%>
                            disabled="true"
                        <% End If %>
                        />使用しない
                </label>
                <label for="idTsuikaHaisoKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON) %>">
                    <input type="radio" name="idTsuikaHaisoKbn"
                        id="idTsuikaHaisoKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON) %>"
                        value="<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_TSUIKA_HAISO_KBN,0), P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON)) %>
                        <% If apBlnUseNewJyuhacchuFlg = false Then%>
                            disabled="true"
                        <% End If %>
                        />使用する
                </label>
                <input type="hidden" id="hidTsuikaHaisoKbn" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_TSUIKA_HAISO_KBN,0)) %>" />
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMFD90_NKaUseKbn')">
                    N価使用区分
                </span>
            </td>
            <td class="cell_field" nowrap>
                <label for="idNKaUseKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF) %>">
                    <input type="radio" name="idNKaUseKbn"
                        id="idNKaUseKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF) %>"
                        value="<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_NKA_USE_KBN,0), P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF)) %>
                        <% If apblnTenpogotoTankaUseKubunFlg = True Or (apBlnUseNewJyuhacchuFlg = false Or apblnIsAspit = false) Then%>
                            disabled="true"
                        <% End If %>
                        />使用しない
                </label>
                <label for="idNKaUseKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON) %>">
                    <input type="radio" name="idNKaUseKbn"
                        id="idNKaUseKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON) %>"
                        value="<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_NKA_USE_KBN,0), P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON)) %>
                        <% If apblnTenpogotoTankaUseKubunFlg = True Or (apBlnUseNewJyuhacchuFlg = false Or apblnIsAspit = false) Then%>
                            disabled="true"
                        <% End If %>
                        />使用する
                </label>
                <input type="hidden" id="hidNKaUseKbn" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_NKA_USE_KBN,0)) %>" />
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMFD90_KigyoEigyoshoKbn')">
                    企業営業所設定区分
                </span>
            </td>
            <td class="cell_field" nowrap>
                <label for="idKigyoEigyoshoKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF) %>">
                    <input type="radio" name="idKigyoEigyoshoKbn"
                        id="idKigyoEigyoshoKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF) %>"
                        value="<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_KIGYO_EIGYOSHO_KBN,0), P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF)) %>
                        <% If apBlnUseNewJyuhacchuFlg = false Or apblnIsAspit = false Then%>
                            disabled="true"
                        <% End If %>
                        />設定不可
                </label>
                <label for="idKigyoEigyoshoKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON) %>">
                    <input type="radio" name="idKigyoEigyoshoKbn"
                        id="idKigyoEigyoshoKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON) %>"
                        value="<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_KIGYO_EIGYOSHO_KBN,0), P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON)) %>
                        <% If apBlnUseNewJyuhacchuFlg = false Or apblnIsAspit = false Then%>
                            disabled="true"
                        <% End If %>
                        />設定可
                </label>
                <input type="hidden" id="hidKigyoEigyoshoKbn" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_KIGYO_EIGYOSHO_KBN,0)) %>" />
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMFD90_SyukkaDataAutoSyokuzaiCdKbn')">
                    出荷ﾃﾞｰﾀ自動企業食材CD設定区分
                </span>
            </td>
            <td class="cell_field" nowrap>
                <label for="idSyukkaDataAutoSyokuzaiCdKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF) %>">
                    <input type="radio" name="idSyukkaDataAutoSyokuzaiCdKbn"
                        id="idSyukkaDataAutoSyokuzaiCdKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF) %>"
                        value="<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SYUKKA_DATA_AUTO_SYOKUZAI_CD_KBN,0), P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF)) %>
                        />自動設定しない
                </label>
                <label for="idSyukkaDataAutoSyokuzaiCdKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON) %>">
                    <input type="radio" name="idSyukkaDataAutoSyokuzaiCdKbn"
                        id="idSyukkaDataAutoSyokuzaiCdKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON) %>"
                        value="<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SYUKKA_DATA_AUTO_SYOKUZAI_CD_KBN,0), P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON)) %>
                        />自動設定する
                </label>
                <input type="hidden" id="hidSyukkaDataAutoSyokuzaiCdKbn" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SYUKKA_DATA_AUTO_SYOKUZAI_CD_KBN,0)) %>" />
            </td>
        </tr>

        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMFD90_ZandakaKanriKbn')">
                    残高管理区分
                </span>
            </td>
            <td class="cell_field" nowrap>
                    <% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_ZANDAKA_KANRI_KBN,0)) %>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                代表消費税率区分
            </td>
            <td class="cell_field" nowrap>
                <label for="idDaihyoTaxRateKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_DAIHYO_TAX_RATE_KUBUN_BASE_CONFORM) %>">
                    <input type="radio" name="idDaihyoTaxRateKbn"
                        id="idDaihyoTaxRateKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_DAIHYO_TAX_RATE_KUBUN_BASE_CONFORM) %>"
                        value="<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_DAIHYO_TAX_RATE_KUBUN_BASE_CONFORM) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_DAIHYO_TAX_RATE_KUBUN,0), P_CON_KIGYO_SETTING_DATA_VALUE_DAIHYO_TAX_RATE_KUBUN_BASE_CONFORM)) %>
                        />基本設定に準拠する
                </label>
                <label for="idDaihyoTaxRateKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_DAIHYO_TAX_RATE_KUBUN_KEIGEN) %>">
                    <input type="radio" name="idDaihyoTaxRateKbn"
                        id="idDaihyoTaxRateKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_DAIHYO_TAX_RATE_KUBUN_KEIGEN) %>"
                        value="<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_DAIHYO_TAX_RATE_KUBUN_KEIGEN) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_DAIHYO_TAX_RATE_KUBUN,0), P_CON_KIGYO_SETTING_DATA_VALUE_DAIHYO_TAX_RATE_KUBUN_KEIGEN)) %>
                        />軽減税率
                </label>
                <label for="idDaihyoTaxRateKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_DAIHYO_TAX_RATE_KUBUN_HYOZYUN) %>">
                    <input type="radio" name="idDaihyoTaxRateKbn"
                        id="idDaihyoTaxRateKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_DAIHYO_TAX_RATE_KUBUN_HYOZYUN) %>"
                        value="<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_DAIHYO_TAX_RATE_KUBUN_HYOZYUN) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_DAIHYO_TAX_RATE_KUBUN,0), P_CON_KIGYO_SETTING_DATA_VALUE_DAIHYO_TAX_RATE_KUBUN_HYOZYUN)) %>
                        />標準税率
                </label>
                <input type="hidden" id="hidDaihyoTaxRateKbn" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_DAIHYO_TAX_RATE_KUBUN,0)) %>" />
            </td>

        </tr>
        <tr>
            <td class="cell_header" rowspan="2">
                請求書出力・計算設定
            </td>
        </tr>
        <tr>
            <td>
                <table style="width: 100.8%; margin: -1.5px -2px -2px -2px;">
                    <tr>
                        <%If CDbl(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SETTEI_KENGEN_KBN,0)) = P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO Then %>
                        <td class="cell_header2">
                        <% Else %>
                        <td class="cell_header">
                        <% End If %>
                            消費税区分
                        </td>
                        <td class="cell_field" nowrap>
                            <% 'cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_TAX_KBN,0)) %>
                            <% '設定権限区分が 仕入先の場合、セレクト表示 %>
                            <% Select Case CDbl(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SETTEI_KENGEN_KBN, 0)) %>
                            <% Case P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_SHIIRESAKI %>
                            <select id="selShohizeiKubun" style="HEIGHT: 22px; WIDTH: 80px">
                                <option value="<% cwStr(P_CON_SHOHIZEI_KUBUN_SOTOZEI) %>" <% cwStr(cfCompareToSelected(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_TAX_KBN,0), P_CON_SHOHIZEI_KUBUN_SOTOZEI)) %>>外税</option>
                                <option value="<% cwStr(P_CON_SHOHIZEI_KUBUN_UCHIZEI) %>" <% cwStr(cfCompareToSelected(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_TAX_KBN,0), P_CON_SHOHIZEI_KUBUN_UCHIZEI)) %>>内税</option>
                                <option value="<% cwStr(P_CON_SHOHIZEI_KUBUN_HIKAZEI) %>" <% cwStr(cfCompareToSelected(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_TAX_KBN,0), P_CON_SHOHIZEI_KUBUN_HIKAZEI)) %>>非課税</option>
                            </select>
                            <% '設定権限区分が 企業の場合、ラベル表示 %>
                            <% Case P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO %>
                            <input id="selShohizeiKubun" type="hidden" name="selShohizeiKubun" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_TAX_KBN,0)) %>" />
                             <% If CDbl(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_TAX_KBN,0)) = P_CON_SHOHIZEI_KUBUN_SOTOZEI Then %>外税
                             <% ElseIf CDbl(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_TAX_KBN,0)) = P_CON_SHOHIZEI_KUBUN_UCHIZEI Then %>内税
                             <% Else %>非課税
                             <% End If %>
                            <% End Select %>
                        </td>
                    </tr>
                    <tr>
                        <%If CDbl(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SETTEI_KENGEN_KBN,0)) = P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO Then %>
                        <td class="cell_header2">
                        <% Else %>
                        <td class="cell_header">
                        <% End If %>
                            <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMFD90_TaxCalcKbn')">
                                消費税計算区分
                            </span>
                        </td>
                        <td class="cell_field" nowrap>
                            <% '設定権限区分が 仕入先の場合、セレクト表示 %>
                            <% Select Case CDbl(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SETTEI_KENGEN_KBN, 0)) %>
                            <% Case P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_SHIIRESAKI %>
                            <select id="selShohizeiKeisanKubun" style="HEIGHT: 22px; WIDTH: 150px" onchange="asShohizeiKeisanKubunChange();">
                                <option value="<% cwStr(P_CON_SHOHIZEI_KEISAN_KUBUN_KIGYO) %>" <% cwStr(cfCompareToSelected(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_TAX_CALC_KBN,0), P_CON_SHOHIZEI_KEISAN_KUBUN_KIGYO)) %>>企業請求単位</option>
                                <option value="<% cwStr(P_CON_SHOHIZEI_KEISAN_KUBUN_TENPO) %>" <% cwStr(cfCompareToSelected(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_TAX_CALC_KBN,0), P_CON_SHOHIZEI_KEISAN_KUBUN_TENPO)) %>>店舗請求単位</option>
                                <option value="<% cwStr(P_CON_SHOHIZEI_KEISAN_KUBUN_BUMON) %>" <% cwStr(cfCompareToSelected(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_TAX_CALC_KBN,0), P_CON_SHOHIZEI_KEISAN_KUBUN_BUMON)) %>>部門請求単位</option>
                                <option value="<% cwStr(P_CON_SHOHIZEI_KEISAN_KUBUN_DENPYO) %>" <% cwStr(cfCompareToSelected(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_TAX_CALC_KBN,0), P_CON_SHOHIZEI_KEISAN_KUBUN_DENPYO)) %>>伝票単位</option>
                                 <% '営業所マスタが存在する仕入先の場合、営業所請求単位も表示%>
                                <%if aparrShiiresakiEigyousyo_Setting >= 1 then%>
                                    <option value="<% cwStr(P_CON_SHOHIZEI_KEISAN_KUBUN_EIGYOUSYO) %>" <% cwStr(cfCompareToSelected(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_TAX_CALC_KBN,0), P_CON_SHOHIZEI_KEISAN_KUBUN_EIGYOUSYO)) %>>営業所請求単位</option>
                                <%end if %>
                            </select>
                            <% '設定権限区分が 企業の場合、ラベル表示 %>
                            <% Case P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO %>
                            <input id="selShohizeiKeisanKubun" type="hidden" name="selShohizeiKeisanKubun" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_TAX_CALC_KBN,0)) %>" />
                             <% If CDbl(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_TAX_CALC_KBN,0)) = P_CON_SHOHIZEI_KEISAN_KUBUN_KIGYO Then %>企業請求単位
                             <% ElseIf CDbl(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_TAX_CALC_KBN,0)) = P_CON_SHOHIZEI_KEISAN_KUBUN_TENPO Then %>店舗請求単位
                             <% ElseIf CDbl(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_TAX_CALC_KBN,0)) = P_CON_SHOHIZEI_KEISAN_KUBUN_BUMON Then %>部門請求単位
                             <% ElseIf CDbl(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_TAX_CALC_KBN,0)) = P_CON_SHOHIZEI_KEISAN_KUBUN_EIGYOUSYO Then %>営業所請求単位
                             <% Else %>伝票単位
                             <% End If %>
                            <% End Select %>
                        </td>
                    </tr>
                    <tr>
                        <%'請求DB. [M_請求書発行個別設定] に該当する企業・仕入先のレコードが存在する場合 %>
                        <%If aplngSeikyu_Setting = 1 then %>
                        <%If CDbl(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SETTEI_KENGEN_KBN,0)) = P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO Then %>
                        <td class="cell_header2">
                        <% Else %>
                        <td class="cell_header">
                        <% End If %>
                            請求書システム出力区分
                        </td>
                        <%End if %>
                        <%'請求DB. [M_請求書発行個別設定] に該当する企業・仕入先のレコードが存在しない場合 %>
                        <%If aplngSeikyu_Setting = 0 then %>
                        <td class="cell_field" nowrap hidden>
                            <select id="strSeikyuSystemSyutsuryokuKubun" style="HEIGHT: 22px; WIDTH: 350px">
                                <option value="<% cwStr(P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_A) %>" <% cwStr(cfCompareToSelected(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SEIKYU_SYSTEM_SYUTSURYOKU_KBN,0), P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_A)) %> data-val='["0","1"]'>A：発行先企業</option>
                                <option value="<% cwStr(P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_B) %>" <% cwStr(cfCompareToSelected(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SEIKYU_SYSTEM_SYUTSURYOKU_KBN,0), P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_B)) %> data-val='["2"]'>B：発行先企業>発行先店舗</option>
                                <option value="<% cwStr(P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_C) %>" <% cwStr(cfCompareToSelected(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SEIKYU_SYSTEM_SYUTSURYOKU_KBN,0), P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_C)) %> data-val='["3"]'>C：発行先企業>発行先店舗>発行先部門</option>
                                <option value="<% cwStr(P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_D) %>" <% cwStr(cfCompareToSelected(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SEIKYU_SYSTEM_SYUTSURYOKU_KBN,0), P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_D)) %> data-val='["4"]'>D：発行元営業所>発行先企業</option>
                            </select>
                        </td>
                        <%'請求DB. [M_請求書発行個別設定] に該当する企業・仕入先のレコードが存在する場合 %>
                        <%Else %>
                        <td class="cell_field" nowrap>
                            <% '設定権限区分が 仕入先の場合、セレクト表示 %>
                            <% Select Case CDbl(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SETTEI_KENGEN_KBN, 0)) %>
                            <% Case P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_SHIIRESAKI %>
                            <select id="strSeikyuSystemSyutsuryokuKubun" style="HEIGHT: 22px; WIDTH: 450px" >
                                <option value="<% cwStr(P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_A) %>" <% cwStr(cfCompareToSelected(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SEIKYU_SYSTEM_SYUTSURYOKU_KBN,0), P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_A)) %> data-val='["0","1"]'>A：発行先企業</option>
                                <option value="<% cwStr(P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_B) %>" <% cwStr(cfCompareToSelected(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SEIKYU_SYSTEM_SYUTSURYOKU_KBN,0), P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_B)) %> data-val='["2","1"]'>B：発行先企業>発行先店舗</option>
                                <option value="<% cwStr(P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_C) %>" <% cwStr(cfCompareToSelected(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SEIKYU_SYSTEM_SYUTSURYOKU_KBN,0), P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_C)) %> data-val='["3","1"]'>C：発行先企業>発行先店舗>発行先部門</option>
                                <% '営業所マスタが存在する仕入先の場合、D～Fも表示%>
                                <%If aparrShiiresakiEigyousyo_Setting >= 1 then%>
                                <option value="<% cwStr(P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_D) %>" <% cwStr(cfCompareToSelected(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SEIKYU_SYSTEM_SYUTSURYOKU_KBN,0), P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_D)) %> data-val='["0","1","4"]'>D：発行元営業所>発行先企業</option>
                                <option value="<% cwStr(P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_E) %>" <% cwStr(cfCompareToSelected(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SEIKYU_SYSTEM_SYUTSURYOKU_KBN,0), P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_E)) %> data-val='["2","1","4"]'>E：発行元営業所>発行先企業>発行先店舗</option>
                                <option value="<% cwStr(P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_F) %>" <% cwStr(cfCompareToSelected(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SEIKYU_SYSTEM_SYUTSURYOKU_KBN,0), P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_F)) %> data-val='["3","1","4"]'>F：発行元営業所>発行先企業>発行先店舗>発行先部門</option>
                                <%End if %>
                                <% '店舗にFCオーナー企業設定が存在する場合、G～Iも表示%>
                                <%if apblnExistsFcOwner then%>
                                <option value="<% cwStr(P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_G) %>" <% cwStr(cfCompareToSelected(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SEIKYU_SYSTEM_SYUTSURYOKU_KBN,0), P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_G)) %> data-val='["0","1"]'>G：発行先FCオーナー企業</option>
                                <option value="<% cwStr(P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_H) %>" <% cwStr(cfCompareToSelected(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SEIKYU_SYSTEM_SYUTSURYOKU_KBN,0), P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_H)) %> data-val='["2","1"]'>H：発行先FCオーナー企業>発行先店舗</option>
                                <option value="<% cwStr(P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_I) %>" <% cwStr(cfCompareToSelected(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SEIKYU_SYSTEM_SYUTSURYOKU_KBN,0), P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_I)) %> data-val='["3","1"]'>I：発行先FCオーナー企業>発行先店舗>発行先部門</option>
                                <%end if %>
                                <% '営業所マスタが存在する仕入先かつ店舗にFCオーナーが存在する場合、J～Lも表示%>
                                <%If aparrShiiresakiEigyousyo_Setting >= 1 AND apblnExistsFcOwner then%>
                                <option value="<% cwStr(P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_J) %>" <% cwStr(cfCompareToSelected(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SEIKYU_SYSTEM_SYUTSURYOKU_KBN,0), P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_J)) %> data-val='["0","1","4"]'>J：発行元営業所>発行先FCオーナー企業</option>
                                <option value="<% cwStr(P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_K) %>" <% cwStr(cfCompareToSelected(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SEIKYU_SYSTEM_SYUTSURYOKU_KBN,0), P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_K)) %> data-val='["2","1","4"]'>K：発行元営業所>発行先FCオーナー企業>発行先店舗</option>
                                <option value="<% cwStr(P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_L) %>" <% cwStr(cfCompareToSelected(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SEIKYU_SYSTEM_SYUTSURYOKU_KBN,0), P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_L)) %> data-val='["3","1","4"]'>L：発行元営業所>発行先FCオーナー企業>発行先店舗>発行先部門</option>
                                <%End if %>
                            </select>
                            <% '設定権限区分が 企業の場合、ラベル表示 %>
                            <% Case P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO %>
                            <input id="strSeikyuSystemSyutsuryokuKubun" type="hidden" name="strSeikyuSystemSyutsuryokuKubun" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SEIKYU_SYSTEM_SYUTSURYOKU_KBN,0)) %>" />
                             <% If CStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SEIKYU_SYSTEM_SYUTSURYOKU_KBN,0)) = P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_A Then %>A：発行先企業
                             <% ElseIf CStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SEIKYU_SYSTEM_SYUTSURYOKU_KBN,0)) = P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_B Then %>B：発行先企業>発行先店舗
                             <% ElseIf CStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SEIKYU_SYSTEM_SYUTSURYOKU_KBN,0)) = P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_C Then %>C：発行先企業>発行先店舗>発行先部門
                             <% ElseIf CStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SEIKYU_SYSTEM_SYUTSURYOKU_KBN,0)) = P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_D Then %>D：発行元営業所>発行先企業
                             <% ElseIf CStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SEIKYU_SYSTEM_SYUTSURYOKU_KBN,0)) = P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_E Then %>E：発行元営業所>発行先企業>発行先店舗
                             <% ElseIf CStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SEIKYU_SYSTEM_SYUTSURYOKU_KBN,0)) = P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_F Then %>F：発行元営業所>発行先企業>発行先店舗>発行先部門
                             <% ElseIf CStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SEIKYU_SYSTEM_SYUTSURYOKU_KBN,0)) = P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_G Then %>G：発行先FCオーナー企業
                             <% ElseIf CStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SEIKYU_SYSTEM_SYUTSURYOKU_KBN,0)) = P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_H Then %>H：発行先FCオーナー企業>発行先店舗
                             <% ElseIf CStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SEIKYU_SYSTEM_SYUTSURYOKU_KBN,0)) = P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_I Then %>I：発行先FCオーナー企業>発行先店舗>発行先部門
                             <% ElseIf CStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SEIKYU_SYSTEM_SYUTSURYOKU_KBN,0)) = P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_J Then %>J：発行元営業所>発行先FCオーナー企業
                             <% ElseIf CStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SEIKYU_SYSTEM_SYUTSURYOKU_KBN,0)) = P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_K Then %>K：発行元営業所>発行先FCオーナー企業>発行先店舗
                             <% Else %>>L：発行元営業所>発行先FCオーナー企業>発行先店舗>発行先部門
                             <% End If %>
                            <% End Select %>
                        </td>
                        <%End if %>
                    </tr>
                    <tr>
                        <%If CDbl(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SETTEI_KENGEN_KBN,0)) = P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO Then %>
                        <td class="cell_header2">
                        <% Else %>
                        <td class="cell_header">
                        <% End If %>
                            消費税端数処理区分
                        </td>
                        <td class="cell_field" nowrap>
                            <% '設定権限区分が 仕入先の場合、セレクト表示 %>
                            <% Select Case CDbl(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SETTEI_KENGEN_KBN, 0)) %>
                            <% Case P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_SHIIRESAKI %>
                            <select id="selShohizeiHasuShoriKubun" style="HEIGHT: 22px; WIDTH: 80px">
                                <option value="<% cwStr(P_CON_HASU_SHORIKUBUN_KIRISUTE) %>" <% cwStr(cfCompareToSelected(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_TAX_HASU_EXEC_KBN,0), P_CON_HASU_SHORIKUBUN_KIRISUTE)) %>>切り捨て</option>
                                <option value="<% cwStr(P_CON_HASU_SHORIKUBUN_SHISHAGONYU) %>" <% cwStr(cfCompareToSelected(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_TAX_HASU_EXEC_KBN,0), P_CON_HASU_SHORIKUBUN_SHISHAGONYU)) %>>四捨五入</option>
                                <option value="<% cwStr(P_CON_HASU_SHORIKUBUN_KIRIAGE) %>" <% cwStr(cfCompareToSelected(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_TAX_HASU_EXEC_KBN,0), P_CON_HASU_SHORIKUBUN_KIRIAGE)) %>>切り上げ</option>
                            </select>
                            <% '設定権限区分が 企業の場合、ラベル表示 %>
                            <% Case P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO %>
                            <input id="Hidden5" type="hidden" name="selShohizeiHasuShoriKubun" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_TAX_HASU_EXEC_KBN,0)) %>" />
                             <% If CDbl(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_TAX_HASU_EXEC_KBN,0)) = P_CON_HASU_SHORIKUBUN_KIRISUTE Then %>切り捨て
                             <% ElseIf CDbl(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_TAX_HASU_EXEC_KBN,0)) = P_CON_HASU_SHORIKUBUN_SHISHAGONYU Then %>四捨五入
                             <% Else %>切り上げ
                             <% End If %>
                            <% End Select %>
                        </td>
                    </tr>
                    <tr>
                        <td class="<%=cfIIf(CInt(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SETTEI_KENGEN_KBN,0)) = P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO, "cell_header2", "cell_header") %>">
                            <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMFD90_Shimebi')">
                                締日
                            </span>
                        </td>
                        <td class="cell_field" nowrap>
                            <% '特定項目設定権限区分が 企業の場合、ラベル表示 %>
                            <% Select Case CInt(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SETTEI_KENGEN_KBN, 0)) %>
                            <% Case P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO %>
                                <% 
                                    IF apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SHIMEBI,0) = "99" THEN
                                        cwStr("月末")
                                    ELSE
                                        cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SHIMEBI,0)&"日")
                                    END IF
                                %>
                                <input id="selShimebiList" type="hidden" name="selShimebiList" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SHIMEBI,0)) %>" />
                            <% '特定項目設定権限区分が 仕入先の場合、セレクト表示 %>
                            <% Case P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_SHIIRESAKI %>
                                <select id="selShimebiList" name="selShimebiList" style="HEIGHT: 22px; WIDTH: 80px">
                                    <%= afMakeDateList(CInt(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SHIMEBI,0))) %>
                                </select>
                            <% End Select %>
                        </td>
                    </tr>
                    <tr>
                        <td class="<%=cfIIf(CInt(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SETTEI_KENGEN_KBN,0)) = P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO, "cell_header2", "cell_header") %>">
                            <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMFD90_PaymentSite')">
                                支払サイト
                            </span>
                        </td>
                        <td class="cell_field" nowrap>
                            <% '特定項目設定権限区分が 企業の場合、ラベル表示 %>
                            <% Select Case CInt(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SETTEI_KENGEN_KBN, 0)) %>
                            <% Case P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO %>
                                <%= afGetShiharaiSiteName(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_PAYMENT_SITE,0))%>
                                <input id="selShiharaiSite" type="hidden" name="selShiharaiSite" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_PAYMENT_SITE,0)) %>" />
                            <% '特定項目設定権限区分が 仕入先の場合、セレクト表示 %>
                            <% Case P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_SHIIRESAKI %>
                                <select id="selShiharaiSite" name="selShiharaiSite" style="HEIGHT: 22px; WIDTH: 80px">
                                    <%= afMakeShiharaiSiteList(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_PAYMENT_SITE,0)) %>
                                </select>
                            <% End Select %>
                        </td>
                    </tr>
                    <tr>
                        <td class="<%=cfIIf(CInt(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SETTEI_KENGEN_KBN,0)) = P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO, "cell_header2", "cell_header") %>">
                            <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMFD90_PaymentDay')">
                                支払日
                            </span>
                        </td>
                        <td class="cell_field" nowrap>
                            <% '特定項目設定権限区分が 企業の場合、ラベル表示 %>
                            <% Select Case CInt(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SETTEI_KENGEN_KBN, 0)) %>
                            <% Case P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO %>
                                <% 
                                    IF apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_PAYMENT_DAY,0) = "99" THEN
                                        cwStr("月末")
                                    ELSE
                                        cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_PAYMENT_DAY,0)&"日")
                                    END IF
                                %>
                                <%= afGetShiharaiKubunName(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_PAYMENT_KBN,0))%>
                                <input id="selShiharaibiList" type="hidden" name="selShiharaibiList" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_PAYMENT_DAY,0)) %>" />
                                <input id="intShiharaiKubun" type="hidden" name="intShiharaiKubun" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_PAYMENT_KBN,0)) %>" />
                            <% '特定項目設定権限区分が 仕入先の場合、セレクト・ラジオ表示 %>
                            <% Case P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_SHIIRESAKI %>
                                <select id="selShiharaibiList" name="selShiharaibiList" style="HEIGHT: 22px; WIDTH: 80px">
                                    <%= afMakeDateList(CInt(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_PAYMENT_DAY,0))) %>
                                </select>
                                <label for="intShiharaiKubun_<% cwStr(P_CON_KIGYO_SETTING_DATA_PAYMENT_KBN_BEFORE) %>">
                                    <input type="radio" name="intShiharaiKubun"
                                        id="intShiharaiKubun_<% cwStr(P_CON_KIGYO_SETTING_DATA_PAYMENT_KBN_BEFORE) %>"
                                        value="<% cwStr(P_CON_KIGYO_SETTING_DATA_PAYMENT_KBN_BEFORE) %>"
                                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_PAYMENT_KBN,0), P_CON_KIGYO_SETTING_DATA_PAYMENT_KBN_BEFORE)) %>
                                        />土日祝祭日前
                                </label>
                                <label for="intShiharaiKubun_<% cwStr(P_CON_KIGYO_SETTING_DATA_PAYMENT_KBN_AFTER) %>">
                                    <input type="radio" name="intShiharaiKubun"
                                        id="intShiharaiKubun_<% cwStr(P_CON_KIGYO_SETTING_DATA_PAYMENT_KBN_AFTER) %>"
                                        value="<% cwStr(P_CON_KIGYO_SETTING_DATA_PAYMENT_KBN_AFTER) %>"
                                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_PAYMENT_KBN,0), P_CON_KIGYO_SETTING_DATA_PAYMENT_KBN_AFTER)) %>
                                        />土日祝祭日明け
                                </label>
                                <label for="intShiharaiKubun_<% cwStr(P_CON_KIGYO_SETTING_DATA_PAYMENT_KBN_UNRELATED) %>">
                                    <input type="radio" name="intShiharaiKubun"
                                        id="intShiharaiKubun_<% cwStr(P_CON_KIGYO_SETTING_DATA_PAYMENT_KBN_UNRELATED) %>"
                                        value="<% cwStr(P_CON_KIGYO_SETTING_DATA_PAYMENT_KBN_UNRELATED) %>"
                                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_PAYMENT_KBN,0), P_CON_KIGYO_SETTING_DATA_PAYMENT_KBN_UNRELATED)) %>
                                        />土日祝祭日考慮しない
                                </label>
                            <% End Select %>
                        </td>
                    </tr>
                    <tr>
                        <td class="<%=cfIIf(CInt(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SETTEI_KENGEN_KBN,0)) = P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO, "cell_header2", "cell_header") %>">
                            <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMFD90_PayentMethod')">
                                支払方法
                            </span>
                        </td>
                        <td class="cell_field" nowrap>
                            <% '特定項目設定権限区分が 企業の場合、ラベル表示 %>
                            <% Select Case CInt(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SETTEI_KENGEN_KBN, 0)) %>
                            <% Case P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO %>
                                <%= afGetShiharaiHouhouName(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_PAYMENT_METHOD,0))%>
                                <input id="selShiharaiHouhou" type="hidden" name="selShiharaiHouhou" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_PAYMENT_METHOD,0)) %>" />
                            <% '特定項目設定権限区分が 仕入先の場合、セレクト表示 %>
                            <% Case P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_SHIIRESAKI %>
                                <select id="selShiharaiHouhou" style="HEIGHT: 22px; WIDTH: 80px">
                                    <%= afMakeShiharaiHouhouList(CInt(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_PAYMENT_METHOD,0)))%>
                                </select>
                            <% End Select %>
                        </td>
                    </tr>
                </table>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMFD90_TaxKeisanhouhouKirikaeGetsudo')">
                    消費税計算方法切替月度
                </span>
            </td>
            <td class="cell_field" nowrap>
                    <% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_TAX_KEISANHOUHOU_KIRIKAE_GETSUDO,0)) %>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMFD90_TaxKeisanhouhouKubun')">
                    消費税計算方法区分
                </span>
            </td>
            <td class="cell_field" nowrap>
                    <% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_TAX_KEISANHOUHOU_KUBUN,0)) %>
            </td>
        </tr>
        <tr>
            <%If CDbl(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SETTEI_KENGEN_KBN,0)) = P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO Then %>
            <td class="cell_header2">
            <% Else %>
            <td class="cell_header">
            <% End If %>
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMFD90_SeikyusyoHakkouZigyosyaNoOutputKubun')">
                    適格請求書発行事業者登録番号出力区分
                </span>
            </td>
            <td class="cell_field" nowrap>
                <%If CDbl(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SETTEI_KENGEN_KBN,0)) = P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_SHIIRESAKI Then%>
                <%' 特定項目設定権限区分が仕入先の場合、ラジオボタンを表示 '%>
                <label for="lngTekikakuSeikyushoJigyoshaNumberOutputKubun<% cwStr(G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_NOTHING) %>">
                    <input type="radio" name="lngTekikakuSeikyushoJigyoshaNumberOutputKubun"
                        id="lngTekikakuSeikyushoJigyoshaNumberOutputKubun<% cwStr(G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_NOTHING) %>"
                        value="<% cwStr(G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_NOTHING) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SEIKYUSYO_HAKKOU_ZIGYOSYA_NO_OUTPUT_KUBUN,0), G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_NOTHING)) %>
                        />出力しない
                </label>
                <label for="lngTekikakuSeikyushoJigyoshaNumberOutputKubun<% cwStr(G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_SEIKYUSHO) %>">
                    <input type="radio" name="lngTekikakuSeikyushoJigyoshaNumberOutputKubun"
                        id="lngTekikakuSeikyushoJigyoshaNumberOutputKubun<% cwStr(G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_SEIKYUSHO) %>"
                        value="<% cwStr(G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_SEIKYUSHO) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SEIKYUSYO_HAKKOU_ZIGYOSYA_NO_OUTPUT_KUBUN,0), G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_SEIKYUSHO)) %>
                        />請求書に出力
                </label>
                <label for="lngTekikakuSeikyushoJigyoshaNumberOutputKubun<% cwStr(G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_SHIHARAI_TUCHISHO) %>">
                    <input type="radio" name="lngTekikakuSeikyushoJigyoshaNumberOutputKubun"
                        id="lngTekikakuSeikyushoJigyoshaNumberOutputKubun<% cwStr(G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_SHIHARAI_TUCHISHO) %>"
                        value="<% cwStr(G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_SHIHARAI_TUCHISHO) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SEIKYUSYO_HAKKOU_ZIGYOSYA_NO_OUTPUT_KUBUN,0), G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_SHIHARAI_TUCHISHO)) %>
                        />支払通知書に出力
                </label>
                <label for="lngTekikakuSeikyushoJigyoshaNumberOutputKubun<% cwStr(G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_NOHIN_MEISAISHO) %>">
                    <input type="radio" name="lngTekikakuSeikyushoJigyoshaNumberOutputKubun"
                        id="lngTekikakuSeikyushoJigyoshaNumberOutputKubun<% cwStr(G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_NOHIN_MEISAISHO) %>"
                        value="<% cwStr(G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_NOHIN_MEISAISHO) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SEIKYUSYO_HAKKOU_ZIGYOSYA_NO_OUTPUT_KUBUN,0), G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_NOHIN_MEISAISHO)) %>
                        />納品明細書に出力
                </label>
                <%Else%>
                <%' 特定項目設定権限区分が企業の場合、ラベル表示 '%>
                <input id="lngTekikakuSeikyushoJigyoshaNumberOutputKubun" type="hidden" name="lngTekikakuSeikyushoJigyoshaNumberOutputKubun" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SEIKYUSYO_HAKKOU_ZIGYOSYA_NO_OUTPUT_KUBUN, 0)) %>" />
                    <%Select Case CDbl(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SEIKYUSYO_HAKKOU_ZIGYOSYA_NO_OUTPUT_KUBUN, 0)) %>
                    <%Case G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_NOTHING %><span>出力しない</span>
                    <%Case G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_SEIKYUSHO %><span>請求書に出力</span>
                    <%Case G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_SHIHARAI_TUCHISHO %><span>支払通知書に出力</span>
                    <%Case G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_NOHIN_MEISAISHO %><span>納品明細書に出力</span>
                    <%End Select %>
                <%End If%>
            </td>
        </tr>
        <% if apblnFTPKigyoKanriNewFlg = True Then %>
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TenpogotoTankaUseKubun')">
                    店舗毎単価使用区分
                </span>
            </td>
            <td class="cell_field" nowrap>
                    <% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_TENPOGOTO_TANKA_USE_KUBUN,0)) %>
            </td>
        </tr>
        <% End If %>
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMFD90_JishaKanriCodeUseKbn')">
                    自社管理コード使用区分
                </span>
            </td>
            <td class="cell_field" nowrap>
                <div style="display: inline-block; margin-top: 4px;"> 
                    <label for="idJishaKanriCodeUseKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF) %>">
                        <input type="radio" name="idJishaKanriCodeUseKbn" id="idJishaKanriCodeUseKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF) %>"
                            value="<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF) %>"
                            <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_JISHA_KANRI_CODE_USE_KUBUN, 0), P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF)) %>/>
                        使用しない
                    </label>
                    <label for="idJishaKanriCodeUseKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON) %>">
                        <input type="radio" name="idJishaKanriCodeUseKbn" id="idJishaKanriCodeUseKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON) %>"
                            value="<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON) %>"
                            <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_JISHA_KANRI_CODE_USE_KUBUN, 0), P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON)) %>/>
                        使用する
                    </label>
                </div>
                <img src="<% cwStr(G_CON_IMG_ICON_TMF_SETTING_GRAY) %>" name="imgJishaKanriCodeSettingGray" class="img_button right" alt="自社管理コードを使用しない" title="自社管理コードを使用しない設定ボタン" 
                    style="vertical-align: middle;cursor:default; display:none;">
                <img src="<% cwStr(G_CON_IMG_ICON_TMF_SETTING) %>" name="imgJishaKanriCodeSetting" class="img_button right" alt="自社管理コードを使用する" title="自社管理コードを使用する設定ボタン"
                    style="vertical-align: middle; display:none;">

                <input type="hidden" id="hidJishaKanriCodeUseKbn" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_JISHA_KANRI_CODE_USE_KUBUN,0)) %>" />
            </td>
        </tr>
    </table>

    <%'--------- 請求先情報タブ ---------- '%>
    <table width="100%" id="tbl_Seikyusaki" class="tbl_radius tbl_shadow tbl_border tbl_Tab nodisp">
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMFD90_SakiNameDisplayKbn')">
                    企業名称表示区分
                </span>
            </td>
            <td class="cell_field" nowrap>
                <label for="idSakiNameDisplayKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF) %>">
                    <input type="radio" name="idSakiNameDisplayKbn"
                        id="idSakiNameDisplayKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF) %>"
                        value="<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_NAME_DISPLAY_KBN,0), P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF)) %>
                        />表示しない
                </label>
                <label for="idSakiNameDisplayKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON) %>">
                    <input type="radio" name="idSakiNameDisplayKbn"
                        id="idSakiNameDisplayKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON) %>"
                        value="<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_NAME_DISPLAY_KBN,0), P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON)) %>
                        />表示する
                </label>
                <label for="idSakiNameDisplayKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_BLANK_KIGYO_NAME) %>">
                    <input type="radio" name="idSakiNameDisplayKbn"
                        id="idSakiNameDisplayKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_BLANK_KIGYO_NAME) %>"
                        value="<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_BLANK_KIGYO_NAME) %>"
                        <% 
                        IF Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_NAME_DISPLAY_KBN,0)) = P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON _
                        AND Trim(CStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_NAME,0))) = "" _
                        AND Len(CStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_NAME,0))) > 0 THEN
                         %>
                        checked
                        <% END IF %>
                        />企業名は空白で表示する
                </label>
                <input type="hidden" id="hidSakiNameDisplayKbn" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_NAME_DISPLAY_KBN,0)) %>" />
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMFD90_SakiName')">
                    表示企業名称
                </span>
                <span class="span_kigyo_setting_saki_name_display">
                    <span class="input_kigyo_setting_saki_name" 
                    <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_NAME_MASTER_DISPLAY_FLG,0)) = P_CON_KIGYO_SETTING_DATA_MASTER_DISPLAY_ON Then %>
                        style="display:none;"
                    <% End If %>
                    >
                        <img src="<% cwStr(G_CON_IMG_ICON_REQUIRED) %>" id="img1" style="margin-left:5px;"/>
                    </span>
                </span>
            </td>
            <td class="cell_field" nowrap>
                <span class="span_kigyo_setting_saki_name_display">
                    <span class="lbl_kigyo_setting_saki_name"
                    <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_NAME_MASTER_DISPLAY_FLG,0)) = P_CON_KIGYO_SETTING_DATA_MASTER_DISPLAY_OFF Then %>
                        style="display:none;"
                    <% End If %>
                    >
                        <span style="vertical-align:middle;line-height: 1.5;"><% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_NAME_MASTER,0)) %></span>
                        <img src="<% cwStr(G_CON_IMG_BTN_EDIT_GRAY_LONG) %>" name="imgKigyoSettingSakiEditNameShow" class="img_button right" style="vertical-align: middle;" alt="請求先情報名称編集" title="請求先情報名称編集">
                    </span>
                    <span class="input_kigyo_setting_saki_name" 
                    <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_NAME_MASTER_DISPLAY_FLG,0)) = P_CON_KIGYO_SETTING_DATA_MASTER_DISPLAY_ON Then %>
                        style="display:none;"
                    <% End If %>
                    >
                        <input type="text" id="idSakiName" value="<% cwStr(xSakiNameInput) %>" maxlength="50" style="width:300px;" />
                        <img src="<% cwStr(G_CON_IMG_BTN_RETURN_TO_LABEL) %>" name="imgKigyoSettingSakiEditNameHide" class="img_button right" style="vertical-align: middle;" alt="請求先情報名称をラベルに戻す" title="請求先情報名称をラベルに戻す">
                    </span>
                    <input type="hidden" id="hidSakiNameUpdateFlg" value="0" />
                </span>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMFD90_SakiAddressDisplayKbn')">
                    請求先住所表示区分
                </span>
            </td>
            <td class="cell_field" nowrap>
                <label for="idSakiAddressDisplayKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF) %>">
                    <input type="radio" name="idSakiAddressDisplayKbn"
                        id="idSakiAddressDisplayKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF) %>"
                        value="<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_ADDRESS_DISPLAY_KBN,0), P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF)) %>
                        />表示しない
                </label>
                <label for="idSakiAddressDisplayKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON) %>">
                    <input type="radio" name="idSakiAddressDisplayKbn"
                        id="idSakiAddressDisplayKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON) %>"
                        value="<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_ADDRESS_DISPLAY_KBN,0), P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON)) %>
                        />表示する
                </label>
                <input type="hidden" id="hidSakiAddressDisplayKbn" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_ADDRESS_DISPLAY_KBN,0)) %>" />
            </td>
        </tr>
        <tr>
            <td class="cell_header indent_left">
                郵便番号
                <span class="span_kigyo_setting_saki_address_display">
                    <span class="input_kigyo_setting_saki_address" 
                    <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_ADDRESS_MASTER_DISPLAY_FLG,0)) = P_CON_KIGYO_SETTING_DATA_MASTER_DISPLAY_ON Then %>
                        style="display:none;"
                    <% End If %>
                    >
                        <img src="<% cwStr(G_CON_IMG_ICON_REQUIRED) %>" id="img2" style="margin-left:5px;"/>
                    </span>
                </span>
            </td>
            <td class="cell_field" nowrap>
                <span class="span_kigyo_setting_saki_address_display">
                    <span class="lbl_kigyo_setting_saki_address"
                    <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_ADDRESS_MASTER_DISPLAY_FLG,0)) = P_CON_KIGYO_SETTING_DATA_MASTER_DISPLAY_OFF Then %>
                        style="display:none;"
                    <% End If %>
                    >
                        <span style="vertical-align:middle;line-height: 1.8;"><% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_ZIPCODE_MASTER,0)) %></span>
                        <img src="<% cwStr(G_CON_IMG_BTN_EDIT_GRAY_LONG) %>" name="imgKigyoSettingSakiEditAddressShow" class="img_button right" alt="請求先情報住所編集" title="請求先情報住所編集">
                    </span>
                    <span class="input_kigyo_setting_saki_address" 
                    <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_ADDRESS_MASTER_DISPLAY_FLG,0)) = P_CON_KIGYO_SETTING_DATA_MASTER_DISPLAY_ON Then %>
                        style="display:none;"
                    <% End If %>
                    >
                        <input type="text" id="idSakiZipCode" value="<% cwStr(xSakiZipCodeInput) %>" maxlength="8" style="width:80px;ime-mode:disabled;" />
                        <img src="<% cwStr(G_CON_IMG_BTN_RETURN_TO_LABEL) %>" name="imgKigyoSettingSakiEditAddressHide" class="img_button right" alt="請求先情報住所をラベルに戻す" title="請求先情報住所をラベルに戻す">
                    </span>
                    <input type="hidden" id="hidSakiAddressUpdateFlg" value="0" />
                </span>
            </td>
        </tr>
        <tr>
            <td class="cell_header indent_left">
                住所1
                <span class="span_kigyo_setting_saki_address_display">
                    <span class="input_kigyo_setting_saki_address" 
                    <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_ADDRESS_MASTER_DISPLAY_FLG,0)) = P_CON_KIGYO_SETTING_DATA_MASTER_DISPLAY_ON Then %>
                        style="display:none;"
                    <% End If %>
                    >
                        <img src="<% cwStr(G_CON_IMG_ICON_REQUIRED) %>" id="img3" style="margin-left:5px;"/>
                    </span>
                </span>
            </td>
            <td class="cell_field" nowrap>
                <span class="span_kigyo_setting_saki_address_display">
                    <span class="lbl_kigyo_setting_saki_address"
                    <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_ADDRESS_MASTER_DISPLAY_FLG,0)) = P_CON_KIGYO_SETTING_DATA_MASTER_DISPLAY_OFF Then %>
                        style="display:none;"
                    <% End If %>
                    >
                        <% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_ADDR1_MASTER,0)) %>
                    </span>
                    <span class="input_kigyo_setting_saki_address" 
                    <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_ADDRESS_MASTER_DISPLAY_FLG,0)) = P_CON_KIGYO_SETTING_DATA_MASTER_DISPLAY_ON Then %>
                        style="display:none;"
                    <% End If %>
                    >
                        <input type="text" id="idSakiAddress1" value="<% cwStr(xSakiAddress1Input) %>" maxlength="50" style="width:300px;" />
                    </span>
                </span>
            </td>
        </tr>
        <tr>
            <td class="cell_header indent_left">
                住所2
            </td>
            <td class="cell_field" nowrap>
                <span class="span_kigyo_setting_saki_address_display">
                    <span class="lbl_kigyo_setting_saki_address"
                    <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_ADDRESS_MASTER_DISPLAY_FLG,0)) = P_CON_KIGYO_SETTING_DATA_MASTER_DISPLAY_OFF Then %>
                        style="display:none;"
                    <% End If %>
                    >
                        <% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_ADDR2_MASTER,0)) %>
                    </span>
                    <span class="input_kigyo_setting_saki_address" 
                    <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_ADDRESS_MASTER_DISPLAY_FLG,0)) = P_CON_KIGYO_SETTING_DATA_MASTER_DISPLAY_ON Then %>
                        style="display:none;"
                    <% End If %>
                    >
                        <input type="text" id="idSakiAddress2" value="<% cwStr(xSakiAddress2Input) %>" maxlength="50" style="width:300px;" />
                    </span>
                </span>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMFD90_SakiFcKbn')">
                    FCｵｰﾅｰ名表示設定
                </span>
            </td>
            <td class="cell_field" nowrap>
                <label for="idSakiFcKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF) %>">
                    <input type="radio" name="idSakiFcKbn"
                        id="idSakiFcKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF) %>"
                        value="<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_FC_KBN,0), P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF)) %>
                        />表示しない
                </label>
                <label for="idSakiFcKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON) %>">
                    <input type="radio" name="idSakiFcKbn"
                        id="idSakiFcKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON) %>"
                        value="<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_FC_KBN,0), P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON)) %>
                        />表示する
                </label>
                <input type="hidden" id="hidSakiFcKbn" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_FC_KBN,0)) %>" />
            </td>
        </tr>
    </table>
        
    <%'--------- 請求元情報タブ ---------- '%>
    <table width="100%" id="tbl_Seikyumoto" class="tbl_radius tbl_shadow tbl_border tbl_Tab nodisp">
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMFD90_MotoNameDisplayKbn')">
                    自社名称表示区分
                </span>
            </td>
            <td class="cell_field" nowrap>
                <label for="idMotoNameDisplayKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF) %>">
                    <input type="radio" name="idMotoNameDisplayKbn"
                        id="idMotoNameDisplayKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF) %>"
                        value="<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_NAME_DISPLAY_KBN,0), P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF)) %>
                        />表示しない
                </label>
                <label for="idMotoNameDisplayKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON) %>">
                    <input type="radio" name="idMotoNameDisplayKbn"
                        id="idMotoNameDisplayKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON) %>"
                        value="<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_NAME_DISPLAY_KBN,0), P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON)) %>
                        />表示する
                </label>
                <label for="idMotoNameDisplayKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_BLANK_JISYA_NAME) %>">
                    <input type="radio" name="idMotoNameDisplayKbn"
                        id="idMotoNameDisplayKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_BLANK_JISYA_NAME) %>"
                        value="<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_BLANK_JISYA_NAME) %>"
                        <% 
                        IF Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_NAME_DISPLAY_KBN,0)) = P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON _
                        AND Trim(CStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_NAME,0))) = "" _
                        AND Len(CStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_NAME,0))) > 0 THEN
                         %>
                        checked
                        <% END IF %>
                        />自社名は空白で表示する
                </label>
                <input type="hidden" id="Hidden1" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_NAME_DISPLAY_KBN,0)) %>" />

                <input type="hidden" id="hidMotoNameDisplayKbn" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_NAME_DISPLAY_KBN,0)) %>" />
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMFD90_MotoName')">
                    表示自社名称
                </span>
                <span class="span_kigyo_setting_moto_name_display">
                    <span class="input_kigyo_setting_moto_name" 
                    <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_NAME_MASTER_DISPLAY_FLG,0)) = P_CON_KIGYO_SETTING_DATA_MASTER_DISPLAY_ON Then %>
                        style="display:none;"
                    <% End If %>
                    >
                        <img src="<% cwStr(G_CON_IMG_ICON_REQUIRED) %>" id="img4" style="margin-left:5px;"/>
                    </span>
                </span>
            </td>
            <td class="cell_field" nowrap>
                <span class="span_kigyo_setting_moto_name_display">
                    <span class="lbl_kigyo_setting_moto_name"
                    <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_NAME_MASTER_DISPLAY_FLG,0)) = P_CON_KIGYO_SETTING_DATA_MASTER_DISPLAY_OFF Then %>
                        style="display:none;"
                    <% End If %>
                    >
                        <span style="vertical-align:middle;line-height: 1.5;"><% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_NAME_MASTER,0)) %></span>
                        <img src="<% cwStr(G_CON_IMG_BTN_EDIT_GRAY_LONG) %>" name="imgKigyoSettingMotoEditNameShow" class="img_button right" alt="請求元情報名称編集" title="請求元情報名称編集">
                    </span>
                    <span class="input_kigyo_setting_moto_name" 
                    <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_NAME_MASTER_DISPLAY_FLG,0)) = P_CON_KIGYO_SETTING_DATA_MASTER_DISPLAY_ON Then %>
                        style="display:none;"
                    <% End If %>
                    >
                        <input type="text" id="idMotoName" value="<% cwStr(xMotoNameInput) %>" maxlength="50" style="width:300px;" />
                        <img src="<% cwStr(G_CON_IMG_BTN_RETURN_TO_LABEL) %>" name="imgKigyoSettingMotoEditNameHide" class="img_button right" alt="請求元情報名称をラベルに戻す" title="請求元情報名称をラベルに戻す">
                    </span>
                </span>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMFD90_MotoAddressDisplayKbn')">
                    請求元住所表示区分
                </span>
            </td>
            <td class="cell_field" nowrap>
                <label for="idMotoAddressDisplayKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF) %>">
                    <input type="radio" name="idMotoAddressDisplayKbn"
                        id="idMotoAddressDisplayKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF) %>"
                        value="<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_ADDRESS_DISPLAY_KBN,0), P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF)) %>
                        />表示しない
                </label>
                <label for="idMotoAddressDisplayKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON) %>">
                    <input type="radio" name="idMotoAddressDisplayKbn"
                        id="idMotoAddressDisplayKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON) %>"
                        value="<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_ADDRESS_DISPLAY_KBN,0), P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON)) %>
                        />表示する
                </label>
                <input type="hidden" id="hidMotoAddressDisplayKbn" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_ADDRESS_DISPLAY_KBN,0)) %>" />
            </td>
        </tr>
        <tr>
            <td class="cell_header indent_left">
                郵便番号
                <span class="span_kigyo_setting_moto_address_display">
                    <span class="input_kigyo_setting_moto_address" 
                    <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_ADDRESS_MASTER_DISPLAY_FLG,0)) = P_CON_KIGYO_SETTING_DATA_MASTER_DISPLAY_ON Then %>
                        style="display:none;"
                    <% End If %>
                    >
                        <img src="<% cwStr(G_CON_IMG_ICON_REQUIRED) %>" id="img5" style="margin-left:5px;"/>
                    </span>
                </span>
            </td>
            <td class="cell_field" nowrap>
                <span class="span_kigyo_setting_moto_address_display">
                    <span class="lbl_kigyo_setting_moto_address"
                    <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_ADDRESS_MASTER_DISPLAY_FLG,0)) = P_CON_KIGYO_SETTING_DATA_MASTER_DISPLAY_OFF Then %>
                        style="display:none;"
                    <% End If %>
                    >
                        <span style="vertical-align:middle;line-height: 1.8;"><% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_ZIPCODE_MASTER,0)) %></span>
                        <img src="<% cwStr(G_CON_IMG_BTN_EDIT_GRAY_LONG) %>" name="imgKigyoSettingMotoEditAddressShow" class="img_button right" alt="請求元情報住所編集" title="請求元情報住所編集">
                    </span>
                    <span class="input_kigyo_setting_moto_address" 
                    <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_ADDRESS_MASTER_DISPLAY_FLG,0)) = P_CON_KIGYO_SETTING_DATA_MASTER_DISPLAY_ON Then %>
                        style="display:none;"
                    <% End If %>
                    >
                        <input type="text" id="idMotoZipCode" value="<% cwStr(xMotoZipCodeInput) %>" maxlength="8" style="width:80px;ime-mode:disabled;" />
                        <img src="<% cwStr(G_CON_IMG_BTN_RETURN_TO_LABEL) %>" name="imgKigyoSettingMotoEditAddressHide" class="img_button right" alt="請求元情報住所をラベルに戻す" title="請求元情報住所をラベルに戻す">
                    </span>
                </span>
            </td>
        </tr>
        <tr>
            <td class="cell_header indent_left">
                住所1
                <span class="span_kigyo_setting_moto_address_display">
                    <span class="input_kigyo_setting_moto_address" 
                    <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_ADDRESS_MASTER_DISPLAY_FLG,0)) = P_CON_KIGYO_SETTING_DATA_MASTER_DISPLAY_ON Then %>
                        style="display:none;"
                    <% End If %>
                    >
                        <img src="<% cwStr(G_CON_IMG_ICON_REQUIRED) %>" id="img6" style="margin-left:5px;"/>
                    </span>
                </span>
            </td>
            <td class="cell_field" nowrap>
                <span class="span_kigyo_setting_moto_address_display">
                    <span class="lbl_kigyo_setting_moto_address"
                    <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_ADDRESS_MASTER_DISPLAY_FLG,0)) = P_CON_KIGYO_SETTING_DATA_MASTER_DISPLAY_OFF Then %>
                        style="display:none;"
                    <% End If %>
                    >
                        <% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_ADDR1_MASTER,0)) %>
                    </span>
                    <span class="input_kigyo_setting_moto_address" 
                    <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_ADDRESS_MASTER_DISPLAY_FLG,0)) = P_CON_KIGYO_SETTING_DATA_MASTER_DISPLAY_ON Then %>
                        style="display:none;"
                    <% End If %>
                    >
                        <input type="text" id="idMotoAddress1" value="<% cwStr(xMotoAddress1Input) %>" maxlength="50" style="width:300px;" />
                    </span>
                </span>
            </td>
        </tr>
        <tr>
            <td class="cell_header indent_left">
                住所2
            </td>
            <td class="cell_field" nowrap>
                <span class="span_kigyo_setting_moto_address_display">
                    <span class="lbl_kigyo_setting_moto_address"
                    <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_ADDRESS_MASTER_DISPLAY_FLG,0)) = P_CON_KIGYO_SETTING_DATA_MASTER_DISPLAY_OFF Then %>
                        style="display:none;"
                    <% End If %>
                    >
                        <% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_ADDR2_MASTER,0)) %>
                    </span>
                    <span class="input_kigyo_setting_moto_address" 
                    <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_ADDRESS_MASTER_DISPLAY_FLG,0)) = P_CON_KIGYO_SETTING_DATA_MASTER_DISPLAY_ON Then %>
                        style="display:none;"
                    <% End If %>
                    >
                        <input type="text" id="idMotoAddress2" value="<% cwStr(xMotoAddress2Input) %>" maxlength="50" style="width:300px;" />
                    </span>
                </span>
            </td>
        </tr>
        <tr>
            <td class="cell_header indent_left">
                電話番号
                <span class="span_kigyo_setting_moto_address_display">
                    <span class="input_kigyo_setting_moto_address" 
                    <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_ADDRESS_MASTER_DISPLAY_FLG,0)) = P_CON_KIGYO_SETTING_DATA_MASTER_DISPLAY_ON Then %>
                        style="display:none;"
                    <% End If %>
                    >
                        <img src="<% cwStr(G_CON_IMG_ICON_REQUIRED) %>" id="img7" style="margin-left:5px;"/>
                    </span>
                </span>
            </td>
            <td class="cell_field" nowrap>
                <span class="span_kigyo_setting_moto_address_display">
                    <span class="lbl_kigyo_setting_moto_address"
                    <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_ADDRESS_MASTER_DISPLAY_FLG,0)) = P_CON_KIGYO_SETTING_DATA_MASTER_DISPLAY_OFF Then %>
                        style="display:none;"
                    <% End If %>
                    >
                        <% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_TEL_MASTER,0)) %>
                    </span>
                    <span class="input_kigyo_setting_moto_address" 
                    <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_ADDRESS_MASTER_DISPLAY_FLG,0)) = P_CON_KIGYO_SETTING_DATA_MASTER_DISPLAY_ON Then %>
                        style="display:none;"
                    <% End If %>
                    >
                        <input type="text" id="idMotoTel" value="<% cwStr(xMotoTelInput) %>" maxlength="13" style="width:100px;ime-mode:disabled;" />
                    </span>
                </span>
            </td>
        </tr>
        <tr>
            <td class="cell_header indent_left">
                FAX番号
            </td>
            <td class="cell_field" nowrap>
                <span class="span_kigyo_setting_moto_address_display">
                    <span class="lbl_kigyo_setting_moto_address"
                    <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_ADDRESS_MASTER_DISPLAY_FLG,0)) = P_CON_KIGYO_SETTING_DATA_MASTER_DISPLAY_OFF Then %>
                        style="display:none;"
                    <% End If %>
                    >
                        <% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_FAX_MASTER,0)) %>
                    </span>
                    <span class="input_kigyo_setting_moto_address" 
                    <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_ADDRESS_MASTER_DISPLAY_FLG,0)) = P_CON_KIGYO_SETTING_DATA_MASTER_DISPLAY_ON Then %>
                        style="display:none;"
                    <% End If %>
                    >
                        <input type="text" id="idMotoFax" value="<% cwStr(xMotoFaxInput) %>" maxlength="13" style="width:100px;ime-mode:disabled;" />
                    </span>
                </span>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMFD90_MotoFurikomiDisplayKbn')">
                    振込先情報表示設定
                </span>
            </td>
            <td class="cell_field" nowrap>
                <label for="idMotoFurikomiDisplayKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF) %>">
                    <input type="radio" name="idMotoFurikomiDisplayKbn"
                        id="idMotoFurikomiDisplayKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF) %>"
                        value="<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_FURIKOMI_DISPLAY_KBN,0), P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF)) %>
                        />表示しない
                </label>
                <label for="idMotoFurikomiDisplayKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON) %>">
                    <input type="radio" name="idMotoFurikomiDisplayKbn"
                        id="idMotoFurikomiDisplayKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON) %>"
                        value="<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_FURIKOMI_DISPLAY_KBN,0), P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON)) %>
                        />表示する
                </label>
                <input type="hidden" id="hidMotoFurikomiDisplayKbn" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_FURIKOMI_DISPLAY_KBN,0)) %>" />
            </td>
        </tr>
        <tr>
            <td class="cell_header indent_left">
                <span style="vertical-align:middle;line-height: 1.8;">取引銀行</span>
                <span class="span_kigyo_setting_moto_bank_display">
                    <span class="input_kigyo_setting_moto_bank" 
                    <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_BANK_MASTER_DISPLAY_FLG,0)) = P_CON_KIGYO_SETTING_DATA_MASTER_DISPLAY_ON Then %>
                        style="display:none;"
                    <% End If %>
                    >
                        <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TM) %>" class="img_kigyo_setting_moto_bank_table_header img img_button" id="btnSearch_Bank_Kigyo" style="float:right;">
                    </span>
                </span>
            </td>
            <td class="cell_field" nowrap>
                <span class="span_kigyo_setting_moto_bank_display">
                    <span class="lbl_kigyo_setting_moto_bank"
                    <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_BANK_MASTER_DISPLAY_FLG,0)) = P_CON_KIGYO_SETTING_DATA_MASTER_DISPLAY_OFF Then %>
                        style="display:none;"
                    <% End If %>
                    >
                        <span style="vertical-align:middle;line-height: 1.8;"><% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_BANK_NAME_MASTER,0)) %></span>
                        <img src="<% cwStr(G_CON_IMG_BTN_EDIT_GRAY_LONG) %>" name="imgKigyoSettingMotoEditBankShow" class="img_button right" alt="請求元情報銀行編集" title="請求元情報銀行編集">
                    </span>
                    <span class="input_kigyo_setting_moto_bank" 
                    <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_BANK_MASTER_DISPLAY_FLG,0)) = P_CON_KIGYO_SETTING_DATA_MASTER_DISPLAY_ON Then %>
                        style="display:none;"
                    <% End If %>
                    >
                        <select id="idBank_Kigyo" style="float:left;width:300px;margin: 3px 0px;">
                        </select>
                        <input type="hidden" id="hidMotoBankCode" value="<% cwStr(xMotoBankCodeInput) %>" />
                        <img src="<% cwStr(G_CON_IMG_BTN_RETURN_TO_LABEL) %>" name="imgKigyoSettingMotoEditBankHide" class="img_button right" alt="請求元情報銀行をラベルに戻す" title="請求元情報銀行をラベルに戻す">
                    </span>
                </span>
            </td>
        </tr>
        <tr>
            <td class="cell_header indent_left">
                <span style="vertical-align:middle;line-height: 1.8;">取引銀行支店</span>
                <span class="span_kigyo_setting_moto_bank_display">
                    <span class="input_kigyo_setting_moto_bank"  
                    <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_BANK_MASTER_DISPLAY_FLG,0)) = P_CON_KIGYO_SETTING_DATA_MASTER_DISPLAY_ON Then %>
                        style="display:none;"
                    <% End If %>
                    >
                        <img src="<% cwStr(G_CON_IMG_ICON_REQUIRED) %>" class="img_kigyo_setting_moto_bank_table_header" id="imgKigyoSettingBankBranchRequired" style="margin-left:5px;"/>
                        <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TM) %>" class="img_kigyo_setting_moto_bank_table_header img img_button" id="btnSearch_BankBranch_Kigyo" style="float:right;">
                    </span>
                </span>
            </td>
            <td class="cell_field" nowrap>
                <span class="span_kigyo_setting_moto_bank_display">
                    <span class="lbl_kigyo_setting_moto_bank"
                    <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_BANK_MASTER_DISPLAY_FLG,0)) = P_CON_KIGYO_SETTING_DATA_MASTER_DISPLAY_OFF Then %>
                        style="display:none;"
                    <% End If %>
                    >
                        <% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_BANK_BRANCH_NAME_MASTER,0)) %>
                    </span>
                    <span class="input_kigyo_setting_moto_bank" 
                    <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_BANK_MASTER_DISPLAY_FLG,0)) = P_CON_KIGYO_SETTING_DATA_MASTER_DISPLAY_ON Then %>
                        style="display:none;"
                    <% End If %>
                    >
                        <select id="idBankBranch_Kigyo" style="float:left;width:300px;margin: 3px 0px;">
                        </select>
                        <input type="hidden" id="hidMotoBankBranchCode" value="<% cwStr(xMotoBankBranchCodeInput) %>" />
                    </span>
                </span>
            </td>
        </tr>
        <tr>
            <td class="cell_header indent_left">
                預金種別
            </td>
            <td class="cell_field" nowrap>
                <span class="span_kigyo_setting_moto_bank_display">
                    <span class="lbl_kigyo_setting_moto_bank"
                    <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_BANK_MASTER_DISPLAY_FLG,0)) = P_CON_KIGYO_SETTING_DATA_MASTER_DISPLAY_OFF Then %>
                        style="display:none;"
                    <% End If %>
                    >
                        <% If CLng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_YOKIN_TYPE_MASTER,0)) = P_CON_DATA_VALUE_YOKIN_TYPE_FUTSU Then %>
                            普通
                        <% ElseIf CLng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_YOKIN_TYPE_MASTER,0)) = P_CON_DATA_VALUE_YOKIN_TYPE_TOUZA Then %>
                            当座
                        <% End If %>
                    </span>
                    <span class="input_kigyo_setting_moto_bank" 
                    <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_BANK_MASTER_DISPLAY_FLG,0)) = P_CON_KIGYO_SETTING_DATA_MASTER_DISPLAY_ON Then %>
                        style="display:none;"
                    <% End If %>
                    >
                        <label for="idMotoYokinType_<% cwStr(P_CON_DATA_VALUE_YOKIN_TYPE_FUTSU) %>">
                            <input type="radio" name="idMotoYokinType"
                                id="idMotoYokinType_<% cwStr(P_CON_DATA_VALUE_YOKIN_TYPE_FUTSU) %>"
                                value="<% cwStr(P_CON_DATA_VALUE_YOKIN_TYPE_FUTSU) %>"
                                <% cwStr(cfCompareToChecked(xMotoYokinTypeInput, P_CON_DATA_VALUE_YOKIN_TYPE_FUTSU)) %>
                                />普通
                        </label>
                        <label for="idMotoYokinType_<% cwStr(P_CON_DATA_VALUE_YOKIN_TYPE_TOUZA) %>">
                            <input type="radio" name="idMotoYokinType"
                                id="idMotoYokinType_<% cwStr(P_CON_DATA_VALUE_YOKIN_TYPE_TOUZA) %>"
                                value="<% cwStr(P_CON_DATA_VALUE_YOKIN_TYPE_TOUZA) %>"
                                <% cwStr(cfCompareToChecked(xMotoYokinTypeInput, P_CON_DATA_VALUE_YOKIN_TYPE_TOUZA)) %>
                                />当座
                        </label>
                        <input type="hidden" id="hidMotoYokinType" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_YOKIN_TYPE,0)) %>" />
                    </span>
                </span>
            </td>
        </tr>
        <tr>
            <td class="cell_header indent_left">
                <span style="vertical-align:middle;line-height: 1.8;">口座番号</span>
                <span class="span_kigyo_setting_moto_bank_display">
                    <span class="input_kigyo_setting_moto_bank" 
                    <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_BANK_MASTER_DISPLAY_FLG,0)) = P_CON_KIGYO_SETTING_DATA_MASTER_DISPLAY_ON Then %>
                        style="display:none;"
                    <% End If %>
                    >
                        <img src="<% cwStr(G_CON_IMG_ICON_REQUIRED) %>" class="img_kigyo_setting_moto_bank_table_header" id="imgKigyoSettingKouzaNumberRequired" style="margin-left:5px;"/>
                    </span>
                </span>
            </td>
            <td class="cell_field" nowrap>
                <span class="span_kigyo_setting_moto_bank_display">
                    <span class="lbl_kigyo_setting_moto_bank"
                    <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_BANK_MASTER_DISPLAY_FLG,0)) = P_CON_KIGYO_SETTING_DATA_MASTER_DISPLAY_OFF Then %>
                        style="display:none;"
                    <% End If %>
                    >
                        <% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_BANK_ACCOUNT_NUMBER_MASTER,0)) %>
                    </span>
                    <span class="input_kigyo_setting_moto_bank" 
                    <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_BANK_MASTER_DISPLAY_FLG,0)) = P_CON_KIGYO_SETTING_DATA_MASTER_DISPLAY_ON Then %>
                        style="display:none;"
                    <% End If %>
                    >
                        <input type="text" id="idMotoBankAccountNumber" value="<% cwStr(xMotoBankAccountNumberInput) %>" maxlength="7" style="width:80px;ime-mode:disabled;" />
                    </span>
                </span>
            </td>
        </tr>
        <tr>
            <td class="cell_header indent_left">
                <span style="vertical-align:middle;line-height: 1.8;">口座名</span>
                <span class="span_kigyo_setting_moto_bank_display">
                    <span class="input_kigyo_setting_moto_bank" id="imgKigyoSettingKouzaNameRequired" 
                    <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_BANK_MASTER_DISPLAY_FLG,0)) = P_CON_KIGYO_SETTING_DATA_MASTER_DISPLAY_ON Then %>
                        style="display:none;"
                    <% End If %>
                    >
                        <img src="<% cwStr(G_CON_IMG_ICON_REQUIRED) %>" class="img_kigyo_setting_moto_bank_table_header" style="margin-left:5px;"/>
                    </span>
                </span>
            </td>
            <td class="cell_field" nowrap>
                <span class="span_kigyo_setting_moto_bank_display">
                    <span class="lbl_kigyo_setting_moto_bank"
                    <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_BANK_MASTER_DISPLAY_FLG,0)) = P_CON_KIGYO_SETTING_DATA_MASTER_DISPLAY_OFF Then %>
                        style="display:none;"
                    <% End If %>
                    >
                        <% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_BANK_ACCOUNT_NAME_MASTER,0)) %>
                    </span>
                    <span class="input_kigyo_setting_moto_bank" 
                    <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_BANK_MASTER_DISPLAY_FLG,0)) = P_CON_KIGYO_SETTING_DATA_MASTER_DISPLAY_ON Then %>
                        style="display:none;"
                    <% End If %>
                    >
                        <input type="text" id="idMotoBankAccountName" value="<% cwStr(xMotoBankAccountNameInput) %>" maxlength="50" style="width:300px;" />
                    </span>
                </span>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMFD90_MotoEigyoshoOutputKbn')">
                    営業所指定出力時設定
                </span>
            </td>
            <td class="cell_field" nowrap>
                <label for="idMotoEigyoshoOutputKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_MOTO_EIGYOSHO_OUTPUT_EIGYOSHO) %>">
                    <input type="radio" name="idMotoEigyoshoOutputKbn"
                        id="idMotoEigyoshoOutputKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_MOTO_EIGYOSHO_OUTPUT_EIGYOSHO) %>"
                        value="<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_MOTO_EIGYOSHO_OUTPUT_EIGYOSHO) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_EIGYOSHO_OUTPUT_KBN,0), P_CON_KIGYO_SETTING_DATA_VALUE_MOTO_EIGYOSHO_OUTPUT_EIGYOSHO)) %>
                        />営業所情報を表示
                </label>
                <label for="idMotoEigyoshoOutputKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_MOTO_EIGYOSHO_OUTPUT_SHIIRESAKI) %>">
                    <input type="radio" name="idMotoEigyoshoOutputKbn"
                        id="idMotoEigyoshoOutputKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_MOTO_EIGYOSHO_OUTPUT_SHIIRESAKI) %>"
                        value="<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_MOTO_EIGYOSHO_OUTPUT_SHIIRESAKI) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_EIGYOSHO_OUTPUT_KBN,0), P_CON_KIGYO_SETTING_DATA_VALUE_MOTO_EIGYOSHO_OUTPUT_SHIIRESAKI)) %>
                        />仕入先情報を表示
                </label>
                <input type="hidden" id="hidMotoEigyoshoOutputKbn" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_EIGYOSHO_OUTPUT_KBN,0)) %>" />
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMFD90_KigyoSettingEigyoshoInfo')">
                    営業所情報
                </span>
            </td>
            <td class="cell_field" nowrap>
                <img src="<% cwStr(G_CON_IMG_BTN_EIGYOSHO_INFO_SETTING) %>" name="imgKigyoSettingEigyoshoInfo" class="img_button" alt="営業所情報設定" title="営業所情報設定">
            </td>
        </tr>
    </table>
    <div class="tab_caution" style="color: red;font-weight:700;">
        <p>※この設定が参照されるのは、納品明細書と請求書のみとなります。</p>
    </div>

    <div style="width: 100%">
        <% If Clng(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_EXIST_SELECTED_KIGYO_SETTING, 0)) = P_CON_KIGYO_SETTING_UPDATE Then %>
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_DELETE) %>" name="imgKigyoSettingDelete" class="img_button right" style="margin: 10px 10px 0px 0px;"
            alt="削除" title="削除" />
        <% End If %>
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_UPDATE) %>" name="imgKigyoSettingUpdate" class="img_button right" style="margin: 10px 10px 0px 0px;"
            alt="更新" title="更新" />
    </div>
    
    </div>

    <input type="hidden" id="lngSelectedKigyoCode"                          value="<% cwStr(aplngSelectedKigyoCode) %>" />
    <input type="hidden" id="lngExistsSelectedKigyoSetting"                 value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_KIGYO_SETTING_DATA_INDEX_EXIST_SELECTED_KIGYO_SETTING, 0)) %>" />
    <input type="hidden" id="lngShiiresakiCode"                             value="<% cwStr(aplngLogonShiiresakiCd) %>" />
    <input type="hidden" id="strKigyoSettingWorkCreateDate"                 value="<% cwStr(apstrWorkCreateDate) %>" />
    <input type="hidden" id="hidKigyoSearchResult_KigyoSettingLayer"        value="<% cwStr(aplngResultCode) %>" />
    <input type="hidden" id="hidMeisaiSearchResult_bankCode_Kigyo"          value="<% cwStr(xMotoBankCodeInput) %>" />
    <input type="hidden" id="hidMeisaiSearchResult_bankBranchCode_Kigyo"    value="<% cwStr(xMotoBankBranchCodeInput) %>" />
    <input type="hidden" id="hidAspitAdmin"                                 value="<% cwStr(cfIIf(apblnIsAspit,1,0)) %>" />
    <input type="hidden" id="hidTekikakuSeikyushoJigyoshaNumber"            value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_COL_INVOICE_REGISTRATION_NUMBER, 0)) %>" />


</form>

<%'自社管理コード設定レイヤ用領域 %>
<div class="displaySwitchJishaKanri">
    <div id="divJishaKanriCodeSearchToggle">
        自社管理コード検索
        <span class="spanPMToggle">
            <img src="<% cwStr(G_CON_IMG_ICON_TREE_CLOSE) %>" id="idImgJishaKanriToggleOpen" class="img_tree_icon img_button img_nodisp"/>
            <img src="<% cwStr(G_CON_IMG_ICON_TREE_OPEN) %>" id="idImgJishaKanriToggleClose" class="img_tree_icon img_button " />
        </span>
    </div>

    <form id="frmJishaKanriSearch">
        <%'店舗・部門セレクトボックス用で非表示の企業セレクトボックスを配置 %>
        <div style="display:none">
            <select id="idKigyoSelector"></select>
            <input type="hidden" id="idKigyoSelector_InitValue"     value="<%= aplngSelectedKigyoCode %>">
            <input type="hidden" id="idKigyoSelector_FlagNoSelect"  value="0">
            <input type="hidden" id="idKigyoSelector_ValueType"     value="0">
        </div>
        <table id="tblJishaKanriCodeSearch" class="tbl_radius tbl_shadow tbl_border">
            <tr>
                <td class="cell_header" style="width:120px">
                    表示件数
                </td>
                <td colspan="3" class="cell_field">
                    <select id="lngJishaKanriCodeSettingDisplayCount" class="selNum3">
                    <% For xIdx = 0 To UBound(aparrJishaKanriCodeSearchMaxCount) %>
                        <option value="<% cwStr(aparrJishaKanriCodeSearchMaxCount(xIdx)) %>"><% cwStr(aparrJishaKanriCodeSearchMaxCount(xIdx)) %></option>
                    <% Next %>
                    </select>
                    件
                </td>
            </tr>
            <tr>
                <td class="cell_header_search TenpoSearchAreaOpenerSecond_Shiiresaki" nowrap>
                    店舗名
                    <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" class="imgSearchGrass"/>
                    <input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
                    <input type="hidden" class="LayerTop" value="" />
                    <input type="hidden" class="LayerLeft" value="50" />
                </td>
                <td class="cell_field" style="padding:3px; width:205px;">
                    <select id="idTenpoSelector" name="selTenpo" class="sel_100per"></select>
                    <input type="hidden" id="idTenpoSelector_InitValue"         value="0">
                    <input type="hidden" id="idTenpoSelector_FlagNoSelect"      value="1">
                    <input type="hidden" id="idTenpoSelector_ValueType"         value="<% = G_CON_S_TENPO_SELECT_VALUE_TYPE_CODE %>">
                    <input type="hidden" id="idTenpoSelector_NoSelectLabelType" value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_TENPO) %>">
                    <input type="hidden" id="idTenpoSelector_IdKigyoSelect"     value="idKigyoSelector">
                </td>
                <td class="cell_header_search BumonSearchAreaOpenerSecond">
                    部門名
                    <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" class="imgSearchGrass"/>
                    <input type="hidden" class="Id_SelectBox" value="idBumonSelector" />
                    <input type="hidden" class="LayerTop" value="" />
                    <input type="hidden" class="LayerLeft" value="50" />
                </td>
                <td class="cell_field" style="padding:3px; width:205px;">
                    <select id="idBumonSelector" name="selBumon" class="sel_100per">
                    </select>
                    <input type="hidden" id="idBumonSelector_InitValue"         value="0">
                    <input type="hidden" id="idBumonSelector_NoSelectLabelType" value="<% = G_CON_NOSELECT_LABEL_TYPE_EVERY_BUMON %>">
                    <input type="hidden" id="idBumonSelector_EnableNoConfige"   value="0">
                    <input type="hidden" id="idBumonSelector_FlagNoSelect"      value="2">
                    <input type="hidden" id="idBumonSelector_NoDataToNoConfig"  value="0">
                    <input type="hidden" id="idBumonSelector_IdKigyoSelect"     value="idKigyoSelector">
                    <input type="hidden" id="idBumonSelector_IdTenpoSelect"     value="idTenpoSelector">
                </td>
            </tr>
            <%'店舗・部門のセレクト・検索レイヤを使用
            Call csIncludeKigyoSelectHeader_Shiiresaki("idKigyoSelector", agblnDebugMode)
            Call csIncludeTenpoSelectHeader_Shiiresaki("idTenpoSelector", agblnDebugMode)
            Call csIncludeTenpoSearchHeader_Shiiresaki(True , agblnDebugMode)
            Call csIncludeBumonSelectHeader_Shiiresaki("idBumonSelector", agblnDebugMode)
            Call csIncludeBumonSearchHeader_Param(agblnDebugMode, agstrLogName)
            %>      
        </table>

        <div style="margin: 5px;">
            <table style="width:100%">
                <tbody><tr>
                    <td style="width: 50%; text-align: left;">
                        <img src="<% cwStr(G_CON_IMG_BTN_SUB_CLEAR) %>" class="img_button" name="imgClear_JishaKanriCodeSettingSearch" id="idPopupLayer_btnClear_JishaKanriCodeSetting" alt="クリア" title="クリア">
                    </td>
                    <td style="width: 50%; text-align: right;">
                        <img src="<% cwStr(G_CON_IMG_BTN_SUB_DOWNLOAD) %>" class="img_button" name="imgJishaKanriCodeDownload_inLayer" id="idJishaKanriCodeDownloadInLayer" alt="ポップアップレイヤ内の自社管理コードダウンロード" title="ポップアップレイヤ内の自社管理コードダウンロード">
                    </td>
                    <td style="width: 50%; text-align: right;">
                        <img src="<% cwStr(G_CON_IMG_BTN_SUB_SEARCH) %>" class="img_button" name="imgJishaKanriCodeSettingSearch" id="imgJishaKanriCodeSettingSearch" alt="検索" title="検索">
                    </td></tr>
                </tbody>
            </table>
        </div>
        <div id="divJishaKanriCodeSettingLayerMeisaiArea"></div>
        <div style="width: 100%">
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_TEMPSAVE) %>" id="idImgJishaCodeTempSave" class="img_button right" style="margin: 10px 10px 0px 0px;"
            alt="自社管理コード一時保存" title="自社管理コード一時保存" />
        </div>
        <input type="hidden" id="hidLngSelectedKigyoCode_JishaKanri" value="<% cwStr(aplngSelectedKigyoCode) %>" />
        <input type="hidden" id="hidStrJishKanriSettingWorkCreateDate" value="<% cwStr(apstrWorkCreateDate) %>" />
        <input type="hidden" id="hidLogName_JishaKanri" value="<% cwStr(agstrLogName) %>" />

    </form>
    </div>
        <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_JishaKanriCodeSetting" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 200px;">
        <div id="spanMessage_JishaKanriCodeSetting" class="forMessage"></div>
    </div>

<%

End Sub

Sub asOutputRowByArrIndex(vStrHeaderTitle,vColumnIdx)
'************************************************************************
'*  関数名      : Sub asOutputRowByArrIndex
'*  機能概要    : 取引設定レイヤのHTMLで、明細1行分(ラベル行)を出力する
'*  引数        : vStrHeaderTitle : 左のﾍｯﾀﾞ部分の文字列
'*              : vColumnIdx      : 右のﾌｨｰﾙﾄﾞ部分の値が入っている配列のカラム値
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
    <tr>
        <td class="cell_header">
            <% cwStr(vStrHeaderTitle) %>
        </td>
        <td class="cell_field" nowrap>
            <% cwStr(apMeisaiDBResult.RecordTbl(vColumnIdx, 0)) %>
        </td>
    </tr>

<%
End Sub

Sub asCreateHtml_KigyoSettingSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_KigyoSettingSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xMessage
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_NO_DATA
        '"検索データはありませんでした。"
        xMessage = MSG_INF007
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
        xMessage = afGetMessage(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE)
    Case Else
        '"サーバーエラーです。"
        xMessage = afGetMessage(G_CON_RESULT_CODE_NG)
    End Select

    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidKigyoSearchResult_KigyoSettingLayer" value="<% cwStr(aplngResultCode) %>" />

<%  
End Sub

Function afMakeDateList(vintDefault)
'************************************************************************
'*  関数名      : Function afMakeDateList
'*  機能概要    : 日付指定のリスト作成処理。1～27＆99の<option>を出力する。
'*  引数        : vstrDefault：デフォルト選択値
'*  戻り値      : optionタグ
'*  備考        : 
'*  更新履歴    : Rev 25.6.23 V2A9-1118 請求書システムへのマスタ同期対応(支払情報)（s-1368） by 伊藤
'************************************************************************
Dim xIdx
Dim xOption

    xOption = ""
    For xIdx = 1 To 27
        xOption = xOption & "<option value=""" & xIdx & """ " & cfCompareToSelected(xIdx, vintDefault) & ">" & xIdx & "</option>"
    Next
    afMakeDateList = xOption & "<option value=""99"" " & cfCompareToSelected(99, vintDefault) & ">月末</option>"
End Function

Function afMakeShiharaiSiteList(vintDefault)
'************************************************************************
'*  関数名      : Function afMakeShiharaiSiteList
'*  機能概要    : 支払いサイトリスト指定のリスト作成処理。(当月～3ヶ月後まで)
'*  引数        : vstrDefault：デフォルト選択値
'*  戻り値      : optionタグ
'*  備考        : 
'*  更新履歴    : Rev 25.6.23 V2A9-1118 請求書システムへのマスタ同期対応(支払情報)（s-1368） by 伊藤
'************************************************************************
Dim xIdx
Dim xOption

    xOption = ""
    For xIdx = 0 To 3
        Select Case xIdx
        Case P_CON_SHIHARAI_SITE_TOUGETSU
            xOption = xOption & "<option value=""" & xIdx & """ " & cfCompareToSelected(xIdx, vintDefault) & ">当月</option>"
        Case P_CON_SHIHARAI_SITE_ONE_MONTH
            xOption = xOption & "<option value=""" & xIdx & """ " & cfCompareToSelected(xIdx, vintDefault) & ">翌月</option>"
        Case P_CON_SHIHARAI_SITE_TWO_MONTHS
            xOption = xOption & "<option value=""" & xIdx & """ " & cfCompareToSelected(xIdx, vintDefault) & ">翌々月</option>"
        Case Else
            xOption = xOption & "<option value=""" & xIdx & """ " & cfCompareToSelected(xIdx, vintDefault) & ">" & xIdx & "ヶ月後</option>"
        End Select
    Next
    afMakeShiharaiSiteList = xOption
End Function

Function afMakeShiharaiHouhouList(vintDefault)
'************************************************************************
'*  関数名      : Function afMakeShiharaiHouhouList
'*  機能概要    : 支払方法指定のリスト作成処理。
'*  引数        : vstrDefault：デフォルト選択値
'*  戻り値      : optionタグ
'*  備考        : 
'*  更新履歴    : Rev 25.6.23 V2A9-1118 請求書システムへのマスタ同期対応(支払情報)（s-1368） by 伊藤
'************************************************************************
Dim xIdx
Dim xOption

    xOption = ""
    xOption = xOption & "<option value=""" & P_CON_SHIHARAI_HOUHOU_FURIKOMI & """ " & cfCompareToSelected(P_CON_SHIHARAI_HOUHOU_FURIKOMI, vintDefault) & ">振込</option>"
    xOption = xOption & "<option value=""" & P_CON_SHIHARAI_HOUHOU_GENKIN   & """ " & cfCompareToSelected(P_CON_SHIHARAI_HOUHOU_GENKIN,   vintDefault) & ">現金</option>"
    xOption = xOption & "<option value=""" & P_CON_SHIHARAI_HOUHOU_KOGITTE  & """ " & cfCompareToSelected(P_CON_SHIHARAI_HOUHOU_KOGITTE,  vintDefault) & ">小切手</option>"
    xOption = xOption & "<option value=""" & P_CON_SHIHARAI_HOUHOU_TEGATA   & """ " & cfCompareToSelected(P_CON_SHIHARAI_HOUHOU_TEGATA,   vintDefault) & ">手形</option>"
    xOption = xOption & "<option value=""" & P_CON_SHIHARAI_HOUHOU_SOUSAI   & """ " & cfCompareToSelected(P_CON_SHIHARAI_HOUHOU_SOUSAI,   vintDefault) & ">相殺</option>"
    afMakeShiharaiHouhouList = xOption
End Function

Function afGetShiharaiSiteName(ByVal vShiaraiSiteValue)
'************************************************************************
'*  関数名      : Function afGetShiharaiSiteName
'*  機能概要    : 支払サイトの文字列取得
'*  引数        : vShiaraiSiteValue：M_企業仕入先.支払ｻｲﾄ
'*  戻り値      : 取得文字列
'*  備考        : 
'*  更新履歴    : Rev 25.6.23 V2A9-1118 請求書システムへのマスタ同期対応(支払情報)（s-1368） by 伊藤
'************************************************************************
    Select Case CInt(vShiaraiSiteValue)
    Case P_CON_SHIHARAI_SITE_TOUGETSU
        afGetShiharaiSiteName = "当月"
    Case P_CON_SHIHARAI_SITE_ONE_MONTH
        afGetShiharaiSiteName = "翌月"
    Case P_CON_SHIHARAI_SITE_TWO_MONTHS
        afGetShiharaiSiteName = "翌々月"
    Case P_CON_SHIHARAI_SITE_THREE_MONTHS
        afGetShiharaiSiteName = "3ヶ月後"
    Case Else
        afGetShiharaiSiteName = ""
    End Select
End Function

Function afGetShiharaiKubunName(ByVal vShiaraiKubunValue)
'************************************************************************
'*  関数名      : Function afGetShiharaiKubunName
'*  機能概要    : 支払サイト区分の文字列取得
'*  引数        : vShiaraiSiteValue：M_企業仕入先.支払区分
'*  戻り値      : 取得文字列
'*  備考        : 
'*  更新履歴    : Rev 25.6.23 V2A9-1118 請求書システムへのマスタ同期対応(支払情報)（s-1368） by 伊藤
'************************************************************************
    Select Case CInt(vShiaraiKubunValue)
    Case P_CON_KIGYO_SETTING_DATA_PAYMENT_KBN_BEFORE
        afGetShiharaiKubunName = "（土日祝祭日前）"
    Case P_CON_KIGYO_SETTING_DATA_PAYMENT_KBN_AFTER
        afGetShiharaiKubunName = "（土日祝祭日明け）"
    Case P_CON_KIGYO_SETTING_DATA_PAYMENT_KBN_UNRELATED
        afGetShiharaiKubunName = "（土日祝祭日考慮しない）"
    Case Else
        afGetShiharaiKubunName = ""
    End Select
End Function

Function afGetShiharaiHouhouName(ByVal vShiaraiHouhouValue)
'************************************************************************
'*  関数名      : Function afGetShiharaiHouhouName
'*  機能概要    : 支払方法の文字列取得
'*  引数        : vShiaraiSiteValue：M_企業仕入先.支払方法
'*  戻り値      : 取得文字列
'*  備考        : 
'*  更新履歴    : Rev 25.6.23 V2A9-1118 請求書システムへのマスタ同期対応(支払情報)（s-1368） by 伊藤
'************************************************************************
    Select Case CInt(vShiaraiHouhouValue)
    Case P_CON_SHIHARAI_HOUHOU_FURIKOMI
        afGetShiharaiHouhouName = "振込"
    Case P_CON_SHIHARAI_HOUHOU_GENKIN
        afGetShiharaiHouhouName = "現金"
    Case P_CON_SHIHARAI_HOUHOU_KOGITTE
        afGetShiharaiHouhouName = "小切手"
    Case P_CON_SHIHARAI_HOUHOU_TEGATA
        afGetShiharaiHouhouName = "手形"
    Case P_CON_SHIHARAI_HOUHOU_SOUSAI
        afGetShiharaiHouhouName = "相殺"
    Case Else
        afGetShiharaiHouhouName = ""
    End Select
End Function
%>


