<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfd90/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_eigyoshoInfoMeisai.asp
'*  機能概要    : 営業所情報検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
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
    apstrEigyoshoCodeFrom               = apRequestDataMap.GetStr("strEigyoshoCodeFrom")
    apstrEigyoshoCodeTo                 = apRequestDataMap.GetStr("strEigyoshoCodeTo")
    apstrEigyoshoName                   = apRequestDataMap.GetStr("strEigyoshoName")
    aplngDisplayCount                   = apRequestDataMap.GetLng("lngEigyoshoInfoSettingDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    agstrLogName                        = apRequestDataMap.GetStr("strLogName") 
    apstrWorkCreateDate                 = apRequestDataMap.GetStrNullToDefault("strEigyoshoInfoSettingWorkCreateDate", cfSetDatetime())
    aplngCurrentPage                    = apRequestDataMap.GetLng("lngEigyoshoInfoSettingCurrentPage", 1)
    apstrSourceId                       = apRequestDataMap.GetStr("strSourceId")
    apstrLayerName                      = apRequestDataMap.GetStr("hidLayerName")
    aplngSelectedKigyoCode              = apRequestDataMap.GetStr("hidEigyoshoInfoSettingSelectedKigyoCide")

    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    If apstrSourceId = "" Then
        Call csCollectOperationLog("検索実行")
    End If
    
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
        Call asCreateHtml()
    Else
        Call asCreateHtml_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    
    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If apstrSourceId = "" Then
        '--------------------------------------------------------
        ' ワークテーブル内のデータ事前削除
        '--------------------------------------------------------
        If Not afDeleteWork_MeisaiSearch() Then
            Exit Sub
        End If
        
        '--------------------------------------------------------
        ' 検索結果を全てワークテーブルに登録
        '--------------------------------------------------------
        If Not afInsertWork_MeisaiSearch() Then
            Exit Sub
        End If

    Else
        '--------------------------------------------------------
        ' 画面の内容をワークテーブルに反映
        '--------------------------------------------------------
        If Not afUpdateWork_Input() Then
            Exit Sub
        End If
    End If
    
    '--------------------------------------------------------
    ' 画面指定に応じてワークテーブルの行番号を更新
    '--------------------------------------------------------
    If apstrSourceId = "" Then
        If Not afUpdateWork_RowNumber() Then
            Exit Sub
        End If
    End If
    
    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
        If Not afGetWorkDataList() Then
        Exit Sub
    End If
    If apstrSourceId = "" And aplngDataCount = 0 Then
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
    End If
    
End Sub

Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM WM_取引設定_営業所情報 "
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & " AND 作成日時 <= ?"
    xSql = xSql & " AND サーバー名 = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteWork_MeisaiSearch(kensakuLoad_eigyoshoInfoMeisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteWork_MeisaiSearch = True
    Case Else
        'SQL_NG
        afDeleteWork_MeisaiSearch = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afInsertWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    afInsertWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " INSERT INTO WM_取引設定_営業所情報 "
    xSql = xSql & " ( "
    xSql = xSql & "      SESSIONID"
    xSql = xSql & "     ,作成日時"
    xSql = xSql & "     ,サーバー名"
    xSql = xSql & "     ,仕入先CD"
    xSql = xSql & "     ,企業CD"
    xSql = xSql & "     ,営業所CD"
    xSql = xSql & "     ,営業所名称"
    xSql = xSql & "     ,営業所略称"
    xSql = xSql & "     ,所在地郵便番号"
    xSql = xSql & "     ,所在地1"
    xSql = xSql & "     ,所在地2"
    xSql = xSql & "     ,電話番号"
    xSql = xSql & "     ,FAX番号"
    xSql = xSql & "     ,取引銀行CD"
    xSql = xSql & "     ,取引銀行支店CD"
    xSql = xSql & "     ,預金種別"
    xSql = xSql & "     ,口座番号"
    xSql = xSql & "     ,口座名"
    xSql = xSql & "     ,営業所名称_ﾏｽﾀ"
    xSql = xSql & "     ,営業所略称_ﾏｽﾀ"
    xSql = xSql & "     ,所在地郵便番号_ﾏｽﾀ"
    xSql = xSql & "     ,所在地1_ﾏｽﾀ"
    xSql = xSql & "     ,所在地2_ﾏｽﾀ"
    xSql = xSql & "     ,電話番号_ﾏｽﾀ"
    xSql = xSql & "     ,FAX番号_ﾏｽﾀ"
    xSql = xSql & "     ,取引銀行CD_ﾏｽﾀ"
    xSql = xSql & "     ,取引銀行名_ﾏｽﾀ"
    xSql = xSql & "     ,取引銀行支店CD_ﾏｽﾀ"
    xSql = xSql & "     ,取引銀行支店名_ﾏｽﾀ"
    xSql = xSql & "     ,預金種別_ﾏｽﾀ"
    xSql = xSql & "     ,口座番号_ﾏｽﾀ"
    xSql = xSql & "     ,口座名_ﾏｽﾀ"
    xSql = xSql & "     ,更新対象ﾌﾗｸﾞ"
    xSql = xSql & "     ,行番号"
    xSql = xSql & " ) "
    xSql = xSql & " SELECT"
    xSql = xSql & "      ? AS SESSIONID"
    xSql = xSql & "     ,? AS 作成日時"
    xSql = xSql & "     ,? AS サーバー名"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    xSql = xSql & "     ,M_仕入先営業所.仕入先CD "
    xSql = xSql & "     ,? AS 企業CD"
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)     '企業CD, numeric(8, 0)
    xSql = xSql & "     ,M_仕入先営業所.営業所CD "
    xSql = xSql & "     ,ISNULL(WM_取引設定_営業所情報_一時保存.営業所名称, "
    xSql = xSql & "             ISNULL(M_取引設定_営業所情報.営業所名称, M_仕入先営業所.営業所名称)) AS 営業所名称 "
    xSql = xSql & "     ,ISNULL(WM_取引設定_営業所情報_一時保存.営業所略称, M_仕入先営業所.営業所略称) AS 営業所略称 "
    xSql = xSql & "     ,ISNULL(WM_取引設定_営業所情報_一時保存.所在地郵便番号, "
    xSql = xSql & "             ISNULL(M_取引設定_営業所情報.所在地郵便番号, M_仕入先営業所.所在地郵便番号)) AS 所在地郵便番号 "
    xSql = xSql & "     ,ISNULL(WM_取引設定_営業所情報_一時保存.所在地1, "
    xSql = xSql & "             ISNULL(M_取引設定_営業所情報.所在地1, M_仕入先営業所.所在地1)) AS 所在地1 "
    xSql = xSql & "     ,ISNULL(WM_取引設定_営業所情報_一時保存.所在地2, "
    xSql = xSql & "             ISNULL(M_取引設定_営業所情報.所在地2, M_仕入先営業所.所在地2)) AS 所在地2 "
    xSql = xSql & "     ,ISNULL(WM_取引設定_営業所情報_一時保存.電話番号, "
    xSql = xSql & "             ISNULL(M_取引設定_営業所情報.電話番号, M_仕入先営業所.電話番号)) AS 電話番号 "
    xSql = xSql & "     ,ISNULL(WM_取引設定_営業所情報_一時保存.FAX番号, "
    xSql = xSql & "             ISNULL(M_取引設定_営業所情報.FAX番号, M_仕入先営業所.FAX番号)) AS FAX番号 "
    xSql = xSql & "     ,ISNULL(WM_取引設定_営業所情報_一時保存.取引銀行CD, "
    xSql = xSql & "             ISNULL(M_取引設定_営業所情報.取引銀行CD, M_仕入先営業所_振込先情報.取引銀行CD)) AS 取引銀行CD "
    xSql = xSql & "     ,ISNULL(WM_取引設定_営業所情報_一時保存.取引銀行支店CD, "
    xSql = xSql & "             ISNULL(M_取引設定_営業所情報.取引銀行支店CD, M_仕入先営業所_振込先情報.取引銀行支店CD)) AS 取引銀行支店CD "
    xSql = xSql & "     ,ISNULL(WM_取引設定_営業所情報_一時保存.預金種別, "
    xSql = xSql & "             ISNULL(M_取引設定_営業所情報.預金種別, M_仕入先営業所_振込先情報.預金種別)) AS 預金種別 "
    xSql = xSql & "     ,ISNULL(WM_取引設定_営業所情報_一時保存.口座番号, "
    xSql = xSql & "             ISNULL(M_取引設定_営業所情報.口座番号, M_仕入先営業所_振込先情報.口座番号)) AS 口座番号 "
    xSql = xSql & "     ,ISNULL(WM_取引設定_営業所情報_一時保存.口座名, "
    xSql = xSql & "             ISNULL(M_取引設定_営業所情報.口座名, M_仕入先営業所_振込先情報.口座名)) AS 口座名 "
    xSql = xSql & "     ,M_仕入先営業所.営業所名称 AS 営業所名称_ﾏｽﾀ "
    xSql = xSql & "     ,M_仕入先営業所.営業所略称 AS 営業所略称_ﾏｽﾀ "
    xSql = xSql & "     ,M_仕入先営業所.所在地郵便番号 AS 所在地郵便番号_ﾏｽﾀ "
    xSql = xSql & "     ,M_仕入先営業所.所在地1 AS 所在地1_ﾏｽﾀ "
    xSql = xSql & "     ,M_仕入先営業所.所在地2 AS 所在地2_ﾏｽﾀ "
    xSql = xSql & "     ,M_仕入先営業所.電話番号 AS 電話番号_ﾏｽﾀ "
    xSql = xSql & "     ,M_仕入先営業所.FAX番号 AS FAX番号_ﾏｽﾀ "
    xSql = xSql & "     ,M_仕入先営業所_振込先情報.取引銀行CD AS 取引銀行CD_ﾏｽﾀ "
    xSql = xSql & "     ,M_銀行.銀行名 AS 取引銀行名_ﾏｽﾀ "
    xSql = xSql & "     ,M_仕入先営業所_振込先情報.取引銀行支店CD AS 取引銀行支店CD_ﾏｽﾀ "
    xSql = xSql & "     ,M_銀行支店.支店名 AS 取引銀行支店名_ﾏｽﾀ "
    xSql = xSql & "     ,M_仕入先営業所_振込先情報.預金種別 AS 預金種別_ﾏｽﾀ "
    xSql = xSql & "     ,M_仕入先営業所_振込先情報.口座番号 AS 口座番号_ﾏｽﾀ "
    xSql = xSql & "     ,M_仕入先営業所_振込先情報.口座名 AS 口座名_ﾏｽﾀ "
    If aplngSelectedKigyoCode = 0 Then
        xSql = xSql & "     , 1 AS 更新対象ﾌﾗｸﾞ "
    Else 
        xSql = xSql & "     ,ISNULL(WM_取引設定_営業所情報_一時保存.更新対象ﾌﾗｸﾞ, "
        xSql = xSql & "             CASE WHEN M_取引設定_営業所情報.営業所名称 IS NULL THEN 0 ELSE 1 END) AS 更新対象ﾌﾗｸﾞ "
    End If
    xSql = xSql & "     ,ROW_NUMBER() OVER(ORDER BY M_仕入先営業所.営業所CD) AS 行番号 "
    xSql = xSql & " FROM "
    xSql = xSql & "     M_仕入先営業所 WITH(NOLOCK) "
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "     M_仕入先営業所_振込先情報 WITH(NOLOCK) "
    xSql = xSql & " ON "
    xSql = xSql & "     M_仕入先営業所.仕入先CD = M_仕入先営業所_振込先情報.仕入先CD "
    xSql = xSql & " AND M_仕入先営業所.営業所CD = M_仕入先営業所_振込先情報.営業所CD "
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "     M_取引設定_営業所情報 WITH(NOLOCK) "
    xSql = xSql & " ON "
    xSql = xSql & "     M_仕入先営業所.仕入先CD = M_取引設定_営業所情報.仕入先CD "
    xSql = xSql & " AND M_仕入先営業所.営業所CD = M_取引設定_営業所情報.営業所CD "
    xSql = xSql & " AND M_取引設定_営業所情報.企業CD = ? "
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)     '企業CD, numeric(8, 0)
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "     M_銀行 WITH(NOLOCK) "
    xSql = xSql & " ON "
    xSql = xSql & "     M_仕入先営業所_振込先情報.取引銀行CD = M_銀行.銀行CD "
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "     M_銀行支店 WITH(NOLOCK) "
    xSql = xSql & " ON "
    xSql = xSql & "     M_仕入先営業所_振込先情報.取引銀行CD = M_銀行支店.銀行CD "
    xSql = xSql & " AND M_仕入先営業所_振込先情報.取引銀行支店CD = M_銀行支店.銀行支店CD "
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "     WM_取引設定_営業所情報_一時保存 WITH(NOLOCK) "
    xSql = xSql & " ON "
    xSql = xSql & "     WM_取引設定_営業所情報_一時保存.SESSIONID = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    xSql = xSql & " AND WM_取引設定_営業所情報_一時保存.作成日時 = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    xSql = xSql & " AND WM_取引設定_営業所情報_一時保存.サーバー名 = ? "
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    xSql = xSql & " AND WM_取引設定_営業所情報_一時保存.企業CD = ? "
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)     '企業CD, numeric(8, 0)
    xSql = xSql & " AND WM_取引設定_営業所情報_一時保存.仕入先CD = M_仕入先営業所.仕入先CD "
    xSql = xSql & " AND WM_取引設定_営業所情報_一時保存.営業所CD = M_仕入先営業所.営業所CD "

    xSql = xSql & " WHERE "
    xSql = xSql & "     M_仕入先営業所.仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)             '仕入先CD, numeric(8, 0)
    If apstrEigyoshoCodeFrom <> "" AND apstrEigyoshoCodeTo <> "" Then
        xSql = xSql & " AND M_仕入先営業所.営業所CD BETWEEN ? AND ?"
        Call xParameterList.AddNumeric(apstrEigyoshoCodeFrom, 8,0)           '営業所CD, numeric(8, 0)
        Call xParameterList.AddNumeric(apstrEigyoshoCodeTo, 8,0)             '営業所CD, numeric(8, 0)
    ElseIf apstrEigyoshoCodeFrom <> "" Then
        xSql = xSql & " AND M_仕入先営業所.営業所CD >= ? "
        Call xParameterList.AddNumeric(apstrEigyoshoCodeFrom, 8,0)           '営業所CD, numeric(8, 0)
    ElseIf apstrEigyoshoCodeTo <> "" Then
        xSql = xSql & " AND M_仕入先営業所.営業所CD <= ? "
        Call xParameterList.AddNumeric(apstrEigyoshoCodeTo, 8,0)             '営業所CD, numeric(8, 0)
    End if
    If apstrEigyoshoName <> "" Then
        If aplngSelectedKigyoCode = 0 Then
            xSql = xSql & " AND (M_仕入先営業所.営業所名称 LIKE ? OR M_仕入先営業所.営業所略称 LIKE ? OR M_仕入先営業所.営業所ｶﾅ名称 LIKE ?)"
            Call xParameterList.AddVarchar("%" & apstrEigyoshoName & "%", 52)    '営業所名称, varchar(50)
            Call xParameterList.AddVarchar("%" & apstrEigyoshoName & "%", 52)
            Call xParameterList.AddVarchar("%" & apstrEigyoshoName & "%", 52)
        ELSE
            xSql = xSql & " AND (M_仕入先営業所.営業所名称 LIKE ? OR M_仕入先営業所.営業所略称 LIKE ? OR M_仕入先営業所.営業所ｶﾅ名称 LIKE ? OR M_取引設定_営業所情報.営業所名称 LIKE ? )"
            Call xParameterList.AddVarchar("%" & apstrEigyoshoName & "%", 52)    '営業所名称, varchar(50)
            Call xParameterList.AddVarchar("%" & apstrEigyoshoName & "%", 52)
            Call xParameterList.AddVarchar("%" & apstrEigyoshoName & "%", 52)
            Call xParameterList.AddVarchar("%" & apstrEigyoshoName & "%", 52)
        End if
    End if
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch(kensakuLoad_eigyoshoInfoMeisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWork_MeisaiSearch = True
    Case Else
        'SQL_NG
        afInsertWork_MeisaiSearch = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afUpdateWork_Input()
'************************************************************************
'*  関数名      : Function afUpdateWork_Input
'*  機能概要    : 画面の内容をワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xlngRecordCnt
    Dim xIdx
    
    afUpdateWork_Input = False
    
    xlngRecordCnt = apRequestDataMap.GetLng("lngEigyoshoInfoSettingRecordCnt", 0)
    Call csOutputLogDebug("afUpdateWork_Input(kensakuLoad_eigyoshoInfoMeisai.asp)", err.Description & ":xlngRecordCnt=" & xlngRecordCnt, agblnDebugMode)
    If xlngRecordCnt > 0 Then
        For xIdx = 0 To xlngRecordCnt - 1
            If Not afUpdateWork_Input_Sub(xIdx) Then
                Exit Function
            End If
        Next
    End If
    
    afUpdateWork_Input = True
    
End Function

Function afUpdateWork_Input_Sub(ByVal vIdx)
'************************************************************************
'*  関数名      : Function afUpdateWork_Input_Sub
'*  機能概要    : 画面の内容をワークテーブルに反映(レコード単位の処理)
'*  引数        : ByVal vIdx : 行INDEX
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xlngEigyoshoCode
    Dim xstrEigyoshoName
    Dim xstrEigyoshoRyakusho
    Dim xstrEigyoshoZipCode
    Dim xstrEigyoshoAddress1
    Dim xstrEigyoshoAddress2
    Dim xstrEigyoshoTel
    Dim xstrEigyoshoFax
    Dim xlngEigyoshoBankCode
    Dim xlngEigyoshoBankBranchCode
    Dim xlngEigyoshoYokinType
    Dim xstrEigyoshoKouzaNumber
    Dim xstrEigyoshoKouzaName
    Dim xlngEigyoshoUpdateFlg
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_Input_Sub = False
    
    xlngEigyoshoCode            = apRequestDataMap.GetLng("idEigyoshoCode_" & vIdx, 0)
    xstrEigyoshoName            = apRequestDataMap.GetStr("idEigyoshoName_" & vIdx)
    xstrEigyoshoRyakusho        = apRequestDataMap.GetStr("idEigyoshoRyakusho_" & vIdx)
    xstrEigyoshoZipCode         = apRequestDataMap.GetStr("idEigyoshoZipCode_" & vIdx)
    xstrEigyoshoAddress1        = apRequestDataMap.GetStr("idEigyoshoAddress1_" & vIdx)
    xstrEigyoshoAddress2        = apRequestDataMap.GetStr("idEigyoshoAddress2_" & vIdx)
    xstrEigyoshoTel             = apRequestDataMap.GetStr("idEigyoshoTel_" & vIdx)
    xstrEigyoshoFax             = apRequestDataMap.GetStr("idEigyoshoFax_" & vIdx)
    xlngEigyoshoBankCode        = apRequestDataMap.GetLng("idEigyoshoBankCode_" & vIdx, 0)
    xlngEigyoshoBankBranchCode  = apRequestDataMap.GetLng("idEigyoshoBankBranchCode_" & vIdx, 0)
    xlngEigyoshoYokinType       = apRequestDataMap.GetLng("intEigyoshoYokinType_" & vIdx, 9)
    xstrEigyoshoKouzaNumber     = apRequestDataMap.GetStr("idEigyoshoKouzaNumber_" & vIdx)
    xstrEigyoshoKouzaName       = apRequestDataMap.GetStr("idEigyoshoKouzaName_" & vIdx)
    If aplngSelectedKigyoCode = 0 Then
        xlngEigyoshoUpdateFlg   = 1
    Else
        xlngEigyoshoUpdateFlg   = apRequestDataMap.GetLng("idEigyoshoInfoUpdateFlg_" & vIdx, 0)
    End If

    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE WM_取引設定_営業所情報 SET"
    xSql = xSql & " 営業所名称 = ?"
    Call xParameterList.AddVarchar(xstrEigyoshoName, 50)                '営業所名称, varchar(50)
    xSql = xSql & ",営業所略称 = ?"
    Call xParameterList.AddVarchar(xstrEigyoshoRyakusho, 50)            '営業所略称, varchar(50)
    xSql = xSql & ",所在地郵便番号 = ?"
    Call xParameterList.AddVarchar(xstrEigyoshoZipCode, 8)              '所在地郵便番号,varchar(8)
    xSql = xSql & ",所在地1 = ?"
    Call xParameterList.AddVarchar(xstrEigyoshoAddress1, 50)            '所在地1, varchar(50)
    xSql = xSql & ",所在地2 = ?"
    Call xParameterList.AddVarchar(xstrEigyoshoAddress2, 50)            '所在地2, varchar(50)
    xSql = xSql & ",電話番号 = ?"
    Call xParameterList.AddVarchar(xstrEigyoshoTel, 13)                 '電話番号, varchar(13)
    xSql = xSql & ",FAX番号 = ?"
    Call xParameterList.AddVarchar(xstrEigyoshoFax, 13)                 'FAX番号, varchar(13)
    xSql = xSql & ",取引銀行CD = ?"
    Call xParameterList.AddNumeric(xlngEigyoshoBankCode, 4, 0)          '取引銀行CD, numeric(4, 0)
    xSql = xSql & ",取引銀行支店CD = ?"
    Call xParameterList.AddNumeric(xlngEigyoshoBankBranchCode, 4, 0)    '取引銀行支店CD, numeric(4, 0)
    xSql = xSql & ",預金種別 = ?"
    Call xParameterList.AddNumeric(xlngEigyoshoYokinType, 1, 0)         '預金種別, numeric(1, 0)
    xSql = xSql & ",口座番号 = ?"
    Call xParameterList.AddVarchar(xstrEigyoshoKouzaNumber, 7)          '口座番号, varchar(7)
    xSql = xSql & ",口座名 = ?"
    Call xParameterList.AddVarchar(xstrEigyoshoKouzaName, 50)           '口座名, varchar(50)
    xSql = xSql & ",更新対象ﾌﾗｸﾞ = ?"
    Call xParameterList.AddNumeric(xlngEigyoshoUpdateFlg, 1, 0)         '更新対象ﾌﾗｸﾞ, numeric(1, 0)
    xSql = xSql & " WHERE SESSIONID = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)               'SESSIONID, varchar(20)
    xSql = xSql & " AND 作成日時 = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)             '作成日時, varchar(19)
    xSql = xSql & " AND サーバー名 = ?"
    Call xParameterList.AddVarchar(apstrServerName, 20)                 'サーバー名, varchar(20)
    xSql = xSql & " AND 仕入先CD = ?"
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)         '仕入先CD, numeric(8, 0)
    xSql = xSql & " AND 企業CD = ?"
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)         '企業CD, numeric(8, 0)
    xSql = xSql & " AND 営業所CD = ?"
    Call xParameterList.AddNumeric(xlngEigyoshoCode, 8,0)               '営業所CD, numeric(8, 0)

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_Input_Sub(kensakuLoad_eigyoshoInfoMeisai.asp)")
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


Function afUpdateWork_RowNumber()
'************************************************************************
'*  関数名      : Function afUpdateWork_RowNumber
'*  機能概要    : 画面指定に応じて行番号を更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_RowNumber = False
    
    Set xParameterList = New ParameterList
    
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE WM_取引設定_営業所情報 SET"
    xSql = xSql & " 行番号 = 0"
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & " AND 作成日時 = ?"
    xSql = xSql & " AND サーバー名 = ?"
    xSql = xSql & " AND 企業CD = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)     '企業CD, numeric(8, 0)
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_RowNumber(kensakuLoad_eigyoshoInfoMeisai.asp)")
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
    xParameterList.Clear()
    
    
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE WM_取引設定_営業所情報 SET"
    xSql = xSql & " 行番号 = TMP.行番号"
    xSql = xSql & " FROM"
    xSql = xSql & "(SELECT"
    xSql = xSql & " WM_取引設定_営業所情報.SESSIONID"
    xSql = xSql & ",WM_取引設定_営業所情報.作成日時"
    xSql = xSql & ",WM_取引設定_営業所情報.営業所CD"
    xSql = xSql & ",WM_取引設定_営業所情報.サーバー名"
    xSql = xSql & ",WM_取引設定_営業所情報.企業CD"
    xSql = xSql & ",ROW_NUMBER() OVER "
    xSql = xSql & "(ORDER BY"
    xSql = xSql & " WM_取引設定_営業所情報.営業所CD"
    xSql = xSql & ") AS 行番号"
    xSql = xSql & " FROM WM_取引設定_営業所情報"
    xSql = xSql & " WHERE WM_取引設定_営業所情報.SESSIONID = ?"
    xSql = xSql & " AND WM_取引設定_営業所情報.作成日時 = ?"
    xSql = xSql & " AND WM_取引設定_営業所情報.サーバー名 = ?"
    xSql = xSql & " AND WM_取引設定_営業所情報.企業CD = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)     '企業CD, numeric(8, 0)
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE TMP.SESSIONID = WM_取引設定_営業所情報.SESSIONID"
    xSql = xSql & " AND TMP.作成日時 = WM_取引設定_営業所情報.作成日時"
    xSql = xSql & " AND TMP.サーバー名 = WM_取引設定_営業所情報.サーバー名"
    xSql = xSql & " AND TMP.企業CD = WM_取引設定_営業所情報.企業CD"
    xSql = xSql & " AND TMP.営業所CD = WM_取引設定_営業所情報.営業所CD"
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_RowNumber(kensakuLoad_eigyoshoInfoMeisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_RowNumber = True
    Case Else
        afUpdateWork_RowNumber = False
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xlngRecordFrom              '検索行番号開始
    Dim xlngRecordTo                '検索行番号開始
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetWorkDataList = False
    
    xlngRecordFrom = aplngDisplayCount * (aplngCurrentPage - 1) + 1
    xlngRecordTo   = aplngDisplayCount * aplngCurrentPage
    
    Set xParameterList = New ParameterList
    'SQL文(件数取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " COUNT(*) AS 件数"
    xSql = xSql & " FROM WM_取引設定_営業所情報 WITH(NOLOCK)"
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & " AND 作成日時 = ?"
    xSql = xSql & " AND サーバー名 = ?"
    xSql = xSql & " AND 企業CD = ?"
    xSql = xSql & " AND 行番号 > 0"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)     '企業CD, numeric(8, 0)

    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_eigyoshoInfoMeisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngDataCount = CLng(xDBResult.FirstData)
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
    xParameterList.Clear()
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & "      仕入先CD "                         '0
    xSql = xSql & "     ,企業CD "                           '1
    xSql = xSql & "     ,営業所CD "                         '2
    xSql = xSql & "     ,営業所名称 "                       '3
    xSql = xSql & "     ,営業所略称 "                       '4
    xSql = xSql & "     ,所在地郵便番号 "                   '5
    xSql = xSql & "     ,所在地1 "                          '6
    xSql = xSql & "     ,所在地2 "                          '7
    xSql = xSql & "     ,電話番号 "                         '8
    xSql = xSql & "     ,FAX番号 "                          '9
    xSql = xSql & "     ,取引銀行CD "                       '10
    xSql = xSql & "     ,取引銀行支店CD "                   '11
    xSql = xSql & "     ,ISNULL(預金種別, 9) AS 預金種別 "  '12
    xSql = xSql & "     ,口座番号 "                         '13
    xSql = xSql & "     ,口座名 "                           '14
    xSql = xSql & "     ,営業所名称_ﾏｽﾀ "                       '15
    xSql = xSql & "     ,営業所略称_ﾏｽﾀ "                       '16
    xSql = xSql & "     ,所在地郵便番号_ﾏｽﾀ "                   '17
    xSql = xSql & "     ,所在地1_ﾏｽﾀ "                          '18
    xSql = xSql & "     ,所在地2_ﾏｽﾀ "                          '19
    xSql = xSql & "     ,電話番号_ﾏｽﾀ "                         '20
    xSql = xSql & "     ,FAX番号_ﾏｽﾀ "                          '21
    xSql = xSql & "     ,取引銀行CD_ﾏｽﾀ "                       '22
    xSql = xSql & "     ,取引銀行名_ﾏｽﾀ "                       '23
    xSql = xSql & "     ,取引銀行支店CD_ﾏｽﾀ "                   '24
    xSql = xSql & "     ,取引銀行支店名_ﾏｽﾀ "                   '25
    xSql = xSql & "     ,ISNULL(預金種別, 9) AS 預金種別_ﾏｽﾀ "  '26
    xSql = xSql & "     ,口座番号_ﾏｽﾀ "                         '27
    xSql = xSql & "     ,口座名_ﾏｽﾀ "                           '28
    xSql = xSql & "     ,行番号 "                           '29
    xSql = xSql & "     ,更新対象ﾌﾗｸﾞ "                     '30
    xSql = xSql & " FROM "
    xSql = xSql & "     WM_取引設定_営業所情報 WITH(NOLOCK) "
    xSql = xSql & " WHERE "
    xSql = xSql & "     SESSIONID = ? "
    xSql = xSql & " AND 作成日時 = ? "
    xSql = xSql & " AND サーバー名 = ? "
    xSql = xSql & " AND 企業CD = ? "
    xSql = xSql & " AND 行番号 BETWEEN ? AND ? "
    xSql = xSql & " ORDER BY 行番号 "
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)     '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(xlngRecordFrom, 4, 0)            '行番号, numeric(4, 0)
    Call xParameterList.AddNumeric(xlngRecordTo, 4, 0)              '行番号, numeric(4, 0)
    
    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_eigyoshoInfoMeisai.asp)")
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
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
    
    afGetWorkDataList = True
    
End Function

Sub asCreateHtml()
'************************************************************************
'*  関数名      : Sub asCreateHtml()
'*  機能概要    : 処理結果HTMLの出力処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    If apstrSourceId = "" Then
        '検索ボタン押下時
%>
    <div id="divResult_EigyoshoInfoSettingMeisaiSearch">
        <% Call asCreateHtml_Result() %>
    </div>
    <%
        Else
            'ページ遷移時
            Call asCreateHtml_Result()
        End If
    End Sub
    %>

<%

Sub asCreateHtml_Result()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Result()
'*  機能概要    : 処理結果HTMLの出力処理(検索条件部以外)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xMaxPage            '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xIdx
    
    ' 総ページ数
    xMaxPage = (aplngDataCount + aplngDisplayCount - 1) \ aplngDisplayCount
    xVisibleBtnPrev = "hidden"
    xVisibleBtnNext = "hidden"
    If aplngCurrentPage > 1 Then
        xVisibleBtnPrev = "visible"
    End If
    If apMeisaiDBResult.RecordCnt > 0 And aplngCurrentPage < xMaxPage Then
        xVisibleBtnNext = "visible"
    End If
%>
<form id="frmResult_EigyoshoInfoSettingMeisaiSearch">

<table id="tblEigyoshoInfoPageButtons">
<tr>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV2) %>" id="imgPagePrev2_EigyoshoInfoSettingMeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="先頭ページに戻る" title="先頭ページに戻る"
         onclick="asReDisplay_EigyoshoInfoSettingMeisaiSearch(this);" />
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV) %>" id="imgPagePrev_EigyoshoInfoSettingMeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="前ページに戻る" title="前ページに戻る"
         onclick="asReDisplay_EigyoshoInfoSettingMeisaiSearch(this);" />
    </td>
    <td width="140px" class="cell_right">
        <select id="lngEigyoshoInfoSettingCurrentPage" class="selNum4" onfocus="this.prevValue=this.value;" onchange="asReDisplay_EigyoshoInfoSettingMeisaiSearch(this);">
        <% If apMeisaiDBResult.RecordCnt > 0 Then %>
        <%  For xIdx = 1 To xMaxPage %>
            <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(xIdx, aplngCurrentPage)) %>><% cwStr(xIdx) %></option>
        <%  Next %>
        <% Else %>
            <option value="0" selected>0</option>
        <% End If %>
        </select>
        /<% cwStr(xMaxPage) %>ページ
    </td>
    <td width="60px" class="cell_left">
        （<% cwStr(aplngDataCount) %>件）
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT) %>" id="imgPageNext_EigyoshoInfoSettingMeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="次ページに進む" title="次ページに進む"
         onclick="asReDisplay_EigyoshoInfoSettingMeisaiSearch(this);" />
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT2) %>" id="imgPageNext2_EigyoshoInfoSettingMeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="最終ページに進む" title="最終ページに進む"
         onclick="asReDisplay_EigyoshoInfoSettingMeisaiSearch(this);" />
    </td>
    <td width="140px" class="cell_right" style="padding-right: 10px">
        表示件数
        <select id="hidEigyoshoInfoSettingDisplayCount" onfocus="this.prevValue=this.value;" onchange="asReDisplay_EigyoshoInfoSettingMeisaiSearch(this);">
        <% For xIdx = 0 To UBound(aparrEigyoshoSearchMaxCount) %>
            <option value="<% cwStr(aparrEigyoshoSearchMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrEigyoshoSearchMaxCount(xIdx))) %>><% cwStr(aparrEigyoshoSearchMaxCount(xIdx)) %></option>
        <% Next %>
        </select>
        件
    </td>
</tr>
</table>
<table id="tblResult_EigyoshoInfoSettingMeisaiSearch" class="tbl_radius tbl_shadow tbl_border">
<%
Call asCreateHtml_TableHeader()
If apMeisaiDBResult.RecordCnt > 0 Then
    For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
        Call asCreateHtml_TableField(xIdx)
    Next
End If
%>
</table>
<img src="<% cwStr(G_CON_IMG_BTN_SUB_TEMPSAVE) %>" id="imgTempSaveEigyoshoInfoSetting" name="imgTempSaveEigyoshoInfoSetting" class="img_button img_left">

<input type="hidden" id="hidEigyoshoInfoSettingMeisaiSearchResult"      value="<% cwStr(aplngResultCode) %>" />
<input type="hidden" id="hidEigyoshoInfoSettingWorkCreateDate"          value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="lngEigyoshoInfoSettingRecordCnt"               value="<% cwStr(apMeisaiDBResult.RecordCnt) %>" />
<input type="hidden" id="hidEigyoshoInfoSettingCurrentPage"             value="<% cwStr(aplngCurrentPage) %>" />
<input type="hidden" id="hidEigyoshoInfoSettingMaxPage"                 value="<% cwStr(xMaxPage) %>" />
<input type="hidden" id="hidEigyoshoInfoSettingLayerName"               value="<% cwStr(apstrLayerName) %>" />
<input type="hidden" id="hidEigyoshoInfoSettingSelectedKigyoCide"       value="<% cwStr(aplngSelectedKigyoCode) %>" />
<input type="hidden" id="strSourceId" />
</form>

<%
End Sub


Sub asCreateHtml_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_TableHeader()
'*  機能概要    : 処理結果HTMLの出力処理（テーブルヘッダ）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
<thead>
    <tr>
        <td class="cell_header cell_center tbl_eigyosho_setting_edit_kigyo" style="height:60px;" width="120px" nowrap></td>
        <td class="cell_header cell_center" width="80px" nowrap>営業所コード</td>
        <td class="cell_header cell_center" width="130px" style="height:60px;" nowrap>
            営業所名<br>（全角15文字まで）
            <p style="margin-top: 5px; margin-bottom: -5px;"><img src="<% cwStr(G_CON_IMG_ICON_REQUIRED) %>" /></p>
        </td>
        <td class="cell_header cell_center tbl_eigyosho_setting_edit_base" width="130px" nowrap>
            営業所略称<br>（全角15文字まで）
            <p style="margin-top: 5px; margin-bottom: -5px;"><img src="<% cwStr(G_CON_IMG_ICON_REQUIRED) %>" /></p>
        </td>
        <td class="cell_header cell_center" width="80px" nowrap>
            郵便番号
            <p style="margin-top: 5px; margin-bottom: -16px;"><img src="<% cwStr(G_CON_IMG_ICON_REQUIRED) %>" /></p>
        </td>
        <td class="cell_header cell_center" width="130px" nowrap>
            住所1<br>（全角25文字まで）
            <p style="margin-top: 5px; margin-bottom: -5px;"><img src="<% cwStr(G_CON_IMG_ICON_REQUIRED) %>" /></p>
        </td>
        <td class="cell_header cell_center" width="130px" nowrap>
            住所2<br>（全角25文字まで）
        </td>
        <td class="cell_header cell_center" width="80px" nowrap>
            電話番号
            <p style="margin-top: 5px; margin-bottom: -16px;"><img src="<% cwStr(G_CON_IMG_ICON_REQUIRED) %>" /></p>
        </td>
        <td class="cell_header cell_center" width="80px" nowrap>
            FAX番号
        </td>
        <td class="cell_header cell_center" width="200px" nowrap>
            取引銀行
        </td>
        <td class="cell_header cell_center" width="200px" nowrap>
            取引銀行支店
        </td>
        <td class="cell_header cell_center" width="80px" nowrap>
            預金種別
        </td>
        <td class="cell_header cell_center" width="70px" nowrap>
            口座番号
        </td>
        <td class="cell_header cell_center" width="130px" nowrap>
            口座名<br />（全角25文字まで）
        </td>
    </tr>
</thead>

<%
End Sub


Sub asCreateHtml_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_TableField()
'*  機能概要    : 処理結果HTMLの出力処理（テーブル明細）
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Const IDX_SHIIRE_CODE           = 0
    Const IDX_KIGYO_CODE            = 1
    Const IDX_EIGYOSHO_CODE         = 2
    Const IDX_EIGYOSHO_NAME         = 3
    Const IDX_EIGYOSHO_RYAKUSHO     = 4
    Const IDX_EIGYOSHO_ZIPCODE      = 5
    Const IDX_EIGYOSHO_ADDRESS1     = 6
    Const IDX_EIGYOSHO_ADDRESS2     = 7
    Const IDX_EIGYOSHO_TEL          = 8
    Const IDX_EIGYOSHO_FAX          = 9
    Const IDX_BANK_CODE             = 10
    Const IDX_BANK_BRANCH_CODE      = 11
    Const IDX_YOKIN_TYPE            = 12
    Const IDX_KOUZA_NUMBER          = 13
    Const IDX_KOUZA_NAME            = 14
    Const IDX_EIGYOSHO_NAME_MASTER      = 15
    Const IDX_EIGYOSHO_RYAKUSHO_MASTER  = 16
    Const IDX_EIGYOSHO_ZIPCODE_MASTER   = 17
    Const IDX_EIGYOSHO_ADDRESS1_MASTER  = 18
    Const IDX_EIGYOSHO_ADDRESS2_MASTER  = 19
    Const IDX_EIGYOSHO_TEL_MASTER       = 20
    Const IDX_EIGYOSHO_FAX_MASTER       = 21
    Const IDX_BANK_CODE_MASTER          = 22
    Const IDX_BANK_NAME_MASTER          = 23
    Const IDX_BANK_BRANCH_CODE_MASTER   = 24
    Const IDX_BANK_BRANCH_NAME_MASTER   = 25
    Const IDX_YOKIN_TYPE_MASTER         = 26
    Const IDX_KOUZA_NUMBER_MASTER       = 27
    Const IDX_KOUZA_NAME_MASTER         = 28
    Const IDX_ROWNUMBER             = 29
    Const IDX_UPDATE_FLG            = 30
%>
<tr>
    <td class="cell_field cell_left tbl_eigyosho_setting_edit_kigyo" nowrap style="text-align:center;">
        <span class="lbl_eigyosho_info_table_td">
            <img src="<% cwStr(G_CON_IMG_BTN_EDIT_GRAY_LONG) %>" name="imgEigyoshoInfoEditDataShow_<% cwStr(vIdx) %>" id="imgEigyoshoInfoEditDataShow_<% cwStr(vIdx) %>" class="img_button" alt="営業所情報編集" title="営業所情報編集">
        </span>
        <span class="input_eigyosho_info_table_td">
            <img src="<% cwStr(G_CON_IMG_BTN_RETURN_TO_LABEL) %>" name="imgEigyoshoInfoEditDataHide_<% cwStr(vIdx) %>" id="imgEigyoshoInfoEditDataHide_<% cwStr(vIdx) %>" class="img_button" alt="営業所情報をラベルに戻す" title="営業所情報をラベルに戻す">
        </span>
        <input type="hidden" id="idEigyoshoInfoUpdateFlg_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_UPDATE_FLG, vIdx)) %>" />
    </td>
    <td class="cell_field cell_right" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_EIGYOSHO_CODE, vIdx)) %>
    </td>
    <td class="cell_field cell_left" width="130px" >
        <span class="lbl_eigyosho_info_table_td">
            <% cwStr(apMeisaiDBResult.RecordTbl(IDX_EIGYOSHO_NAME_MASTER, vIdx)) %>
        </span>
        <span class="input_eigyosho_info_table_td">
            <input type="text" id="idEigyoshoName_<% cwStr(vIdx) %>" style="width:120px" maxlength="30" value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_EIGYOSHO_NAME, vIdx)) %>" />
        </span>
        <input type="hidden" id="idEigyoshoCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_EIGYOSHO_CODE, vIdx)) %>" />
    </td>
    <td class="cell_field cell_left tbl_eigyosho_setting_edit_base" width="130px" >
        <span class="lbl_eigyosho_info_table_td">
            <% cwStr(apMeisaiDBResult.RecordTbl(IDX_EIGYOSHO_RYAKUSHO_MASTER, vIdx)) %>
        </span>
        <span class="input_eigyosho_info_table_td">
            <input type="text" id="idEigyoshoRyakusho_<% cwStr(vIdx) %>" style="width:120px" maxlength="30" value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_EIGYOSHO_RYAKUSHO, vIdx)) %>" />
        </span>
    </td>
    <td class="cell_field cell_left" nowrap>
        <span class="lbl_eigyosho_info_table_td">
            <% cwStr(apMeisaiDBResult.RecordTbl(IDX_EIGYOSHO_ZIPCODE_MASTER, vIdx)) %>
        </span>
        <span class="input_eigyosho_info_table_td">
            <input type="text" id="idEigyoshoZipCode_<% cwStr(vIdx) %>" style="width:70px;ime-mode:disabled;" maxlength="8" value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_EIGYOSHO_ZIPCODE, vIdx)) %>" />
        </span>
    </td>
    <td class="cell_field cell_left" width="130px" >
        <span class="lbl_eigyosho_info_table_td">
            <% cwStr(apMeisaiDBResult.RecordTbl(IDX_EIGYOSHO_ADDRESS1_MASTER, vIdx)) %>
        </span>
        <span class="input_eigyosho_info_table_td">
            <input type="text" id="idEigyoshoAddress1_<% cwStr(vIdx) %>" style="width:120px" maxlength="50" value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_EIGYOSHO_ADDRESS1, vIdx)) %>" />
        </span>
    </td>
    <td class="cell_field cell_left" width="130px" >
        <span class="lbl_eigyosho_info_table_td">
            <% cwStr(apMeisaiDBResult.RecordTbl(IDX_EIGYOSHO_ADDRESS2_MASTER, vIdx)) %>
        </span>
        <span class="input_eigyosho_info_table_td">
            <input type="text" id="idEigyoshoAddress2_<% cwStr(vIdx) %>" style="width:120px" maxlength="50" value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_EIGYOSHO_ADDRESS2, vIdx)) %>" />
        </span>
    </td>
    <td class="cell_field cell_left" nowrap>
        <span class="lbl_eigyosho_info_table_td">
            <% cwStr(apMeisaiDBResult.RecordTbl(IDX_EIGYOSHO_TEL_MASTER, vIdx)) %>
        </span>
        <span class="input_eigyosho_info_table_td">
            <input type="text" id="idEigyoshoTel_<% cwStr(vIdx) %>" style="width:100px;ime-mode:disabled;" maxlength="13" value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_EIGYOSHO_TEL, vIdx)) %>" />
        </span>
    </td>
    <td class="cell_field cell_left" nowrap>
        <span class="lbl_eigyosho_info_table_td">
            <% cwStr(apMeisaiDBResult.RecordTbl(IDX_EIGYOSHO_FAX_MASTER, vIdx)) %>
        </span>
        <span class="input_eigyosho_info_table_td">
            <input type="text" id="idEigyoshoFax_<% cwStr(vIdx) %>" style="width:100px;ime-mode:disabled;" maxlength="13" value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_EIGYOSHO_FAX, vIdx)) %>" />
        </span>
    </td>
    <td class="cell_field cell_left" nowrap>
        <span class="lbl_eigyosho_info_table_td">
            <% cwStr(apMeisaiDBResult.RecordTbl(IDX_BANK_NAME_MASTER, vIdx)) %>
        </span>
        <span class="input_eigyosho_info_table_td">
            <select id="idEigyoshoBankCode_<% cwStr(vIdx) %>" style="float:left;width:150px;margin: 3px 0px;">
            </select>
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TM) %>" id="btnSearch_Bank_<% cwStr(vIdx) %>" class="img img_button" style="float:right;">
        </span>

        <input type="hidden" id="hidMeisaiSearchResult_bankCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_BANK_CODE, vIdx)) %>">
    </td>
    <td class="cell_field cell_left" nowrap>
        <span class="lbl_eigyosho_info_table_td">
            <% cwStr(apMeisaiDBResult.RecordTbl(IDX_BANK_BRANCH_NAME_MASTER, vIdx)) %>
        </span>
        <span class="input_eigyosho_info_table_td">
            <select id="idEigyoshoBankBranchCode_<% cwStr(vIdx) %>" style="float:left;width:150px;margin: 3px 0px;">
            </select>
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TM) %>" id="btnSearch_BankBranch_<% cwStr(vIdx) %>" class="img img_button" style="float:right;">
        </span>

        <input type="hidden" id="hidMeisaiSearchResult_bankBranchCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_BANK_BRANCH_CODE, vIdx)) %>">
        
    </td>
    <td class="cell_field cell_left" nowrap>
        <span class="lbl_eigyosho_info_table_td">
            <% If CLng(apMeisaiDBResult.RecordTbl(IDX_YOKIN_TYPE_MASTER, vIdx)) = P_CON_DATA_VALUE_YOKIN_TYPE_FUTSU Then %>
                普通
            <% ElseIf CLng(apMeisaiDBResult.RecordTbl(IDX_YOKIN_TYPE_MASTER, vIdx)) = P_CON_DATA_VALUE_YOKIN_TYPE_TOUZA Then %>
                当座
            <% End If %>
        </span>
        <span class="input_eigyosho_info_table_td">
            <label for="intEigyoshoYokinType_<% cwStr(P_CON_DATA_VALUE_YOKIN_TYPE_FUTSU) %>_<% cwStr(vIdx) %>">
                <input type="radio" name="intEigyoshoYokinType_<% cwStr(vIdx) %>"
                    id="intEigyoshoYokinType_<% cwStr(P_CON_DATA_VALUE_YOKIN_TYPE_FUTSU) %>_<% cwStr(vIdx) %>"
                    value="<% cwStr(P_CON_DATA_VALUE_YOKIN_TYPE_FUTSU) %>"
                    <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(IDX_YOKIN_TYPE, vIdx), P_CON_DATA_VALUE_YOKIN_TYPE_FUTSU)) %>
                    />普通
            </label>
            <label for="intEigyoshoYokinType_<% cwStr(P_CON_DATA_VALUE_YOKIN_TYPE_TOUZA) %>_<% cwStr(vIdx) %>">
                <input type="radio" name="intEigyoshoYokinType_<% cwStr(vIdx) %>"
                    id="intEigyoshoYokinType_<% cwStr(P_CON_DATA_VALUE_YOKIN_TYPE_TOUZA) %>_<% cwStr(vIdx) %>"
                    value="<% cwStr(P_CON_DATA_VALUE_YOKIN_TYPE_TOUZA) %>"
                    <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(IDX_YOKIN_TYPE, vIdx), P_CON_DATA_VALUE_YOKIN_TYPE_TOUZA)) %>
                    />当座
            </label>
        </span>
        <input type="hidden" id="hidEigyoshoYokinType_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_YOKIN_TYPE,vIdx)) %>" />

    </td>
    <td class="cell_field cell_left" nowrap>
        <span class="lbl_eigyosho_info_table_td">
            <% cwStr(apMeisaiDBResult.RecordTbl(IDX_KOUZA_NUMBER_MASTER, vIdx)) %>
        </span>
        <span class="input_eigyosho_info_table_td">
            <input type="text" id="idEigyoshoKouzaNumber_<% cwStr(vIdx) %>" style="width:60px;ime-mode:disabled;" maxlength="7" value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_KOUZA_NUMBER, vIdx)) %>" />
        </span>
    </td>
    <td class="cell_field cell_left" width="130px">
        <span class="lbl_eigyosho_info_table_td">
            <% cwStr(apMeisaiDBResult.RecordTbl(IDX_KOUZA_NAME_MASTER, vIdx)) %>
        </span>
        <span class="input_eigyosho_info_table_td">
            <input type="text" id="idEigyoshoKouzaName_<% cwStr(vIdx) %>" style="width:120px" maxlength="50" value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_KOUZA_NAME, vIdx)) %>" />
        </span>
    </td>
</tr>

<%
End Sub

Sub asCreateHtml_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Error()
'*  機能概要    : 処理結果HTMLの出力処理（エラー時）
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
<div class="messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
    <div class="forMessage" style="width:100%; text-align:center;"><% Response.Write xMessage %></div>
</div>
<input type="hidden" id="hidEigyoshoInfoSettingMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
