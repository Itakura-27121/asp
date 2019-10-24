<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<%
'************************************************************************
'*  モジュール名    : JugyoinSearch_ajax.asp
'*  機能概要        : 企業食材検索レイヤーの検索処理を行う
'*  備考            : 
'*  更新履歴        : Rev 14.9.11  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*                  : Rev 14.9.24  ドキュメントモードが「IE=5」の場合に幅がおかしくなる件を修正 by 吉村
'*			        : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'*                  : Rev 16.4.5   No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 佐藤
'*                  : Rev 19.3.11  No.17_088 勤怠大改修PJ_2次 [表示用社員CD]に対応 by 力久
'************************************************************************
    
    Call asMain()
    
Sub asMain()
    '■変数宣言
    '・引継パラメータ
    Dim xstrLabelId             'ラベルのID
    Dim xstrValueId             'value値のID
    Dim xintMode                'モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
    Dim xlngLogonKigyoCd        'ログオン企業CD
    Dim xstrLogonUserId         'ログオンユーザID
    Dim xintTenpoKubun          '表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
    Dim xstrKitenDay            '基点日
    Dim xintDispMaxCnt          '1ページ最大表示件数
    Dim xlngKigyoCd             '検索条件 - 企業（呼出元画面）
    Dim xstrTenpo               '検索条件 - 店舗
    Dim xstrBusho               '検索条件 - 部署
    Dim xstrCodeFrom            '検索条件 - 社員CD From
    Dim xstrCodeTo              '検索条件 - 社員CD To
    Dim xintCodeShiteiMethod    '検索条件 - 社員CD 指定方法
    Dim xstrName                '検索条件 - 氏名
    Dim xintNameShiteiMethod    '検索条件 - 氏名 指定方法
    Dim xstrKijunDate           '検索条件 - 基準日
    Dim xintDispType            '検索条件 - 表示対象
    Dim xintPageHoukou          '初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)
    Dim xlngRcdNumber           '検索開始レコード位置
    Dim xstrSecond              '二番目のレイヤの場合"Second"
    Dim xblnDebugMode           'デバッグモードフラグ
    '・その他
    Dim xobjBASP
    Dim xDataListCnt
    Dim xDataListTbl()
    Dim xResult
    Dim xSql
    Dim xParameterList
    Dim xOwnerKigyoCd
    Dim xArray
    Dim xIdx
    Dim xResultCode
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfSessionCheck_t_Select_Param()) Then
        Call csOutputLogTxt(err.number, "cfSessionCheck_t_Select_Param(JugyoinSearch_ajax.asp):" & err.Description, "Error", "selectbox_param")
        Response.End()
        Exit Sub
    End If

    '--------------------------------------------------------
    ' 引継値取得
    '--------------------------------------------------------
    Set xobjBASP = Server.CreateObject("BASP21")
    xstrLabelId                 = cfRequestToCStr("strLabelId")
    xstrValueId                 = cfRequestToCStr("strValueId")
    xintMode                    = cfRequestToCLng("intMode", 0)
    xlngLogonKigyoCd            = cfRequestToCLng("lngLogonKigyoCd", 0)
    xstrLogonUserId             = cfRequestToCStr("strLogonUserId")
    xintTenpoKubun              = cfRequestToCLng("intTenpoKubun", G_CON_TENPO_KBN_ALL)
    xintDispMaxCnt              = cfRequestToCLng("intDispMaxCnt", 10)
    xlngKigyoCd                 = cfRequestToCLng("lngKigyoCd", 0)
    xstrTenpo                   = cfRequestToCStr("strTenpo")
    xstrBusho                   = cfRequestToCStr("strBusho")
    xstrCodeFrom                = cfRequestToCStr("strCodeFrom")
    xstrCodeTo                  = cfRequestToCStr("strCodeTo")
    xintCodeShiteiMethod        = cfRequestToCLng("intCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
    xstrName                    = cfRequestToCStrWithBASP("strName", xobjBASP)
    xintNameShiteiMethod        = cfRequestToCLng("intNameShiteiMethod", G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH)
    xstrKijunDate               = cfRequestToCStr("strKijunDate")
    xintDispType                = cfRequestToCLng("intDispType", G_CON_JUGYOIN_DISP_TYPE_BELONG)
    xintPageHoukou              = cfRequestToCLng("intPageHoukou", 0)
    xlngRcdNumber               = cfRequestToCLng("lngRcdNumber", 0)
    xstrSecond                  = cfRequestToCStr("strSecond")
    xblnDebugMode               = (cfRequestToCStr("blnDebugMode") = "True")
    Set xobjBASP = Nothing

    If (xintPageHoukou = 0) Then
        'アクセスログの出力
        Call csWriteAccessLog("従業員検索")
    End If

    '--------------------------------------------------------
    ' 表示企業食材リスト取得
    '--------------------------------------------------------
    'DB接続
    If Not(cfConnectDatabase) Then
        Call csOutputLogTxt(err.number, "cfConnectDatabase(JugyoinSearch_ajax.asp):" & err.Description, "Error", "selectbox_param")
        Response.End()
        Exit Sub
    End If
    
    Set xParameterList = New ParameterList
    If CStr(Session("wk_ComType")) = CON_TENPO Then
        xSql = ""
        xSql = xSql & "SELECT"
        xSql = xSql & " [FCｵｰﾅｰ企業CD]"
        xSql = xSql & " FROM [M_店舗] WITH(NOLOCK)"
        xSql = xSql & " WHERE [企業CD] = ?"
        xSql = xSql & " AND [店舗CD] = ?"
        Call xParameterList.AddNumeric(Session("WK_ComCd"), 8, 0)   '企業CD…Numeric(8, 0)
        Call xParameterList.AddNumeric(Session("WK_BrcCd"), 4, 0)   '店舗CD…Numeric(4, 0)
        'SQL実行

        xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xOwnerKigyoCd, "(JugyoinSearch_ajax.asp)", "selectbox_param", xblnDebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
            'SQL_SUCCESS
        Case Else
            'SQL_NG SQL_DATA_NONE
            xParameterList.Clear()
            Response.End()
            Exit Sub
        End Select
        xParameterList.Clear()
    End If
    
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [社員CD]"
    xSql = xSql & ",[氏名]"
    xSql = xSql & ",所属区分"
    xSql = xSql & " FROM "
    xSql = xSql & "("
    If xintDispType = G_CON_JUGYOIN_DISP_TYPE_BELONG Or xintDispType = G_CON_JUGYOIN_DISP_TYPE_ALL Then
        '所属従業員'
        xSql = xSql & cfGetJugyoinSelectSqlSubQuery(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xlngKigyoCd, xstrTenpo, xstrBusho, xstrKijunDate, xOwnerKigyoCd, xParameterList)
    End If
    If xintDispType = G_CON_JUGYOIN_DISP_TYPE_ALL Then
        xSql = xSql & " "
        xSql = xSql & "UNION ALL"
        xSql = xSql & " "
    End If
    If xintDispType = G_CON_JUGYOIN_DISP_TYPE_OUEN Or xintDispType = G_CON_JUGYOIN_DISP_TYPE_ALL Then
        '応援従業員'
        xSql = xSql & cfGetOuenSelectSqlSubQuery(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xlngKigyoCd, xstrTenpo, xstrBusho, xstrKijunDate, xOwnerKigyoCd, xParameterList)
    End If
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE [入社年月日] <= ?"
    xSql = xSql & " AND [退社年月日] >= ?"
    Call xParameterList.AddVarchar(xstrKijunDate, 10)       '基準日…Varchar(10)
    Call xParameterList.AddVarchar(xstrKijunDate, 10)       '基準日…Varchar(10)
    Select Case xintCodeShiteiMethod
    Case G_CON_SHITEI_METHOD_VALUE
        If xstrCodeFrom <> "" Then
            xSql = xSql & " AND [社員CD] = ?"
            Call xParameterList.AddNumeric(xstrCodeFrom, 8, 0)  '社員CD…Numeric(8, 0)
        End If
    Case G_CON_SHITEI_METHOD_RANGE
        If xstrCodeFrom <> "" Then
            xSql = xSql & " AND [社員CD] >= ?"
            Call xParameterList.AddNumeric(xstrCodeFrom, 8, 0)  '社員CD…Numeric(8, 0)
        End If
        If xstrCodeTo <> "" Then
            xSql = xSql & " AND [社員CD] <= ?"
            Call xParameterList.AddNumeric(xstrCodeTo, 8, 0)    '社員CD…Numeric(8, 0)
        End If
    End Select
    If xstrName <> "" Then
        If xintNameShiteiMethod = G_CON_NAME_SHITEI_METHOD_EXACT_MATCH Then
            xSql = xSql & " AND ([氏名] = ?"
            Call xParameterList.AddVarchar(xstrName, 20)    '氏名…Varchar(20)
            xSql = xSql & " OR [ｶﾅ氏名] = ? )"
            Call xParameterList.AddVarchar(xstrName, 20)    '氏名…Varchar(20)
        Else
            xSql = xSql & " AND ([氏名] LIKE ?"
            Select Case xintNameShiteiMethod
            Case G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH
                Call xParameterList.AddVarchar("%" & xstrName & "%", 22)    '氏名…Varchar(20)
            Case G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH
                Call xParameterList.AddVarchar(xstrName & "%", 21)          '氏名…Varchar(20)
            Case G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH
                Call xParameterList.AddVarchar("%" & xstrName, 21)          '氏名…Varchar(20)
            End Select
            xSql = xSql & " OR [ｶﾅ氏名] LIKE ? )"
            Select Case xintNameShiteiMethod
            Case G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH
                Call xParameterList.AddVarchar("%" & xstrName & "%", 22)    '氏名…Varchar(20)
            Case G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH
                Call xParameterList.AddVarchar(xstrName & "%", 21)          '氏名…Varchar(20)
            Case G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH
                Call xParameterList.AddVarchar("%" & xstrName, 21)          '氏名…Varchar(20)
            End Select
        End If
    End If
    xSql = xSql & " ORDER BY"
    xSql = xSql & " 所属区分"
    xSql = xSql & ",[社員CD]"
    xSql = xSql & ",(CASE WHEN TMP.[企業CD] = ? THEN 0 ELSE TMP.[企業CD] END)"
    Call xParameterList.AddNumeric(xlngLogonKigyoCd, 8, 0)  '企業CD…Numeric(8, 0)
    'SQL実行
    xResultCode = cfSelectPageData_CPT(xSql, xParameterList, xintPageHoukou, xintDispMaxCnt, xlngRcdNumber, xDataListCnt, xDataListTbl,  "(JugyoinSearch_ajax.asp)", "selectbox_param", xblnDebugMode)
    Set xParameterList = Nothing
    
    'DB接続解除
    Call cfCloseDatabase
    
    '--------------------------------------------------------
    ' HTML作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"

    Select Case xResultCode
    Case BUTTON_NONE, BUTTON_BACK, BUTTON_BOTH, BUTTON_NEXT

        If (xintPageHoukou = 0) Then
            'データ取得成功時アクセスログの出力
            Call csWriteAccessLogSuccess("従業員検索")
        End If

        '明細HTMLを出力
        Call csJugyoinSearch_CreateMeisaiHtml(xResultCode, xintDispMaxCnt, xlngRcdNumber, xDataListCnt, xDataListTbl, xstrLabelId, xstrValueId, xstrSecond)
    Case SQL_DATA_NONE
        '検索データはありませんでした。
        Call csJugyoinSearch_CreateMessageHtml(MSG_INF007)
    Case SQL_DATA_DEL
        'ユーザによりデータが削除されています。<br>検索をやり直してください。
        Call csJugyoinSearch_CreateMessageHtml(MSG_ERR002)
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            '現在アクセスが集中しているか、処理に時間がかかっている可能性があります。<br>大変申し訳ありませんが、 しばらく時間をあけてから再度実行してください。<br>※検索条件がある場合は項目を絞り込んでから再度実行してください。
            Call csJugyoinSearch_CreateMessageHtml(MSG_ERR001)
        Else
            '内部的なエラーが発生しているため<br>データベースサーバーに接続できません。<br>大変申し訳ありませんが、しばらく時間をあけて頂くか<br>ヘルプデスク（0120-453-016）までご連絡ください。
            Call csJugyoinSearch_CreateMessageHtml(MSG_ERR057)
        End If
    End Select
    
End Sub

Function cfGetJugyoinSelectSqlSubQuery(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, _
                                       ByVal vintTenpoKbn, ByVal vlngSelectedKigyoCd, ByVal vstrSelectedTenpoIndex, ByVal vstrBushoCd, _
                                       ByVal vstrKijunDate, ByVal vOwnerKigyoCd, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function cfGetJugyoinSelectSqlSubQuery()
'*  機能概要    : 所属従業員セレクトのサブクエリを生成
'*  引数        : ByVal vintMode               : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd       : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId        : ログオンユーザID(IN)
'*              : ByVal vintTenpoKbn           : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vlngSelectedKigyoCd    : 選択企業CD(IN)
'*              : ByVal vstrSelectedTenpoIndex : 選択店舗表示順(IN)
'*              : ByVal vstrBushoCd            : 選択部署CD(IN)
'*              : ByVal vstrKijunDate         : 基準日(IN)
'*              : ByVal vOwnerKigyoCd          : オーナー企業CD(IN)
'*              : ByRef rParameterList         : ParameterListオブジェクト(IN/OUT)
'*  戻り値      : SQL文字列（パラメータ化クエリ対応版）
'*  備考        : 
'*  更新履歴    : Rev 14.9.11  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*			    : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'*              : Rev 19.3.11  No.17_088 勤怠大改修PJ_2次 [表示用社員CD]に対応 by 力久
'************************************************************************
    Dim xSql
    
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " 0 AS 所属区分"
    xSql = xSql & ",[M_社員].[企業CD]"
    xSql = xSql & ", CASE WHEN 自企業勤怠マスタ.勤怠使用区分 >= 2 "
    xSql = xSql & "       THEN [M_社員].[表示用社員CD] "
    xSql = xSql & "       ELSE [M_社員].[社員CD] "
    xSql = xSql & "  END AS 社員CD " '勤怠2018以降を使用している場合、表示用社員CDを使用
    xSql = xSql & ",[M_社員].[氏名]"
    xSql = xSql & ",[M_社員].[ｶﾅ氏名]"
    xSql = xSql & ",[M_社員].[応援区分]"
    xSql = xSql & ",[M_社員].[入社年月日]"
    xSql = xSql & ",[M_社員].[退社年月日]"
    xSql = xSql & " FROM [M_社員] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [M_勤怠基本] AS 自企業勤怠マスタ WITH(NOLOCK)"
    xSql = xSql & "   ON 自企業勤怠マスタ.[企業CD] = [M_社員].[企業CD] " '勤怠使用区分取得用につき、FC設定は加味しない
    xSql = xSql & " WHERE EXISTS "
    If CStr(Session("wk_ComType")) = CON_TENPO Then
        xSql = xSql & "(SELECT * FROM [M_店舗] WITH(NOLOCK)"
        xSql = xSql & " WHERE [M_店舗].[企業CD] = [M_社員].[企業CD]"
        xSql = xSql & " AND [M_店舗].[店舗CD] = CASE WHEN [M_社員].[新店舗開始日] > ? THEN [M_社員].[店舗CD] ELSE [M_社員].[新店舗CD] END"
        Call rParameterList.AddVarchar(vstrKijunDate, 10)       '新店舗開始日…Varchar(10)
        xSql = xSql & " AND [M_店舗].[企業CD] = ?"
        xSql = xSql & " AND [M_店舗].[店舗CD] = ?"
        Call rParameterList.AddNumeric(Session("WK_ComCd"), 8, 0)   '企業CD…Numeric(8, 0)
        Call rParameterList.AddNumeric(Session("WK_BrcCd"), 4, 0)   '店舗CD…Numeric(4, 0)
        xSql = xSql & ")"
    Else
        xSql = xSql & "(SELECT * FROM ("
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKbn, vstrKijunDate, vlngSelectedKigyoCd, vstrSelectedTenpoIndex, rParameterList)
        xSql = xSql & ") AS TMP_店舗"
        xSql = xSql & " WHERE TMP_店舗.企業CD = [M_社員].[企業CD]"
        xSql = xSql & " AND TMP_店舗.店舗CD = CASE WHEN [M_社員].[新店舗開始日] > ? THEN [M_社員].[店舗CD] ELSE [M_社員].[新店舗CD] END"
        Call rParameterList.AddVarchar(vstrKijunDate, 10)       '新店舗開始日…Varchar(10)
        xSql = xSql & ")"
    End If
    If cfTryCLng(vstrBushoCd, 0) > 0 Then
        xSql = xSql & " AND (CASE WHEN [M_社員].[新店舗開始日] > ? THEN [M_社員].[部署CD] ELSE [M_社員].[新部署CD] END) = ?"
        Call rParameterList.AddVarchar(vstrKijunDate, 10)       '新店舗開始日…Varchar(10)
        Call rParameterList.AddNumeric(vstrBushoCd, 4, 0)       '部署CD…Numeric(4, 0)
    End If
    
    '生成SQLを返却
    cfGetJugyoinSelectSqlSubQuery = xSql
    
End Function

Function cfGetOuenSelectSqlSubQuery(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, _
                                    ByVal vintTenpoKbn, ByVal vlngSelectedKigyoCd, ByVal vstrSelectedTenpoIndex, ByVal vstrBushoCd, _
                                    ByVal vstrKijunDate, ByVal vOwnerKigyoCd, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function cfGetOuenSelectSqlSubQuery()
'*  機能概要    : 応援従業員セレクトのサブクエリを生成
'*  引数        : ByVal vintMode               : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd       : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId        : ログオンユーザID(IN)
'*              : ByVal vintTenpoKbn           : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vlngSelectedKigyoCd    : 選択企業CD(IN)
'*              : ByVal vstrSelectedTenpoIndex : 選択店舗表示順(IN)
'*              : ByVal vstrBushoCd            : 選択部署CD(IN)
'*              : ByVal vstrKijunDate         : 基準日(IN)
'*              : ByVal vOwnerKigyoCd          : オーナー企業CD(IN)
'*              : ByRef rParameterList         : ParameterListオブジェクト(IN/OUT)
'*  戻り値      : SQL文字列（パラメータ化クエリ対応版）
'*  備考        : 
'*  更新履歴    : Rev 14.9.11  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*			    : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'*              : Rev 19.3.11  No.17_088 勤怠大改修PJ_2次 [表示用社員CD]に対応 by 力久
'************************************************************************
    Dim xSql
    Dim xTmpTenpoIdx
    Dim xTmpBushoCd
    xTmpTenpoIdx = cfTryCLng(vstrSelectedTenpoIndex, 0)
    xTmpBushoCd = cfTryCLng(vstrBushoCd, 0)
    
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " 1 AS 所属区分"
    xSql = xSql & ",[M_社員].[企業CD]"
    xSql = xSql & ", CASE WHEN 自企業勤怠マスタ.勤怠使用区分 >= 2 "
    xSql = xSql & "       THEN [M_社員].[表示用社員CD] "
    xSql = xSql & "       ELSE [M_社員].[社員CD] "
    xSql = xSql & "  END AS 社員CD " '勤怠2018以降を使用している場合、表示用社員CDを使用
    xSql = xSql & ",[M_社員].[氏名]"
    xSql = xSql & ",[M_社員].[ｶﾅ氏名]"
    xSql = xSql & ",[M_社員].[応援区分]"
    xSql = xSql & ",[M_社員].[入社年月日]"
    xSql = xSql & ",[M_社員].[退社年月日]"
    xSql = xSql & " FROM [M_社員] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [M_勤怠基本] AS 自企業勤怠マスタ WITH(NOLOCK)"
    xSql = xSql & "   ON 自企業勤怠マスタ.[企業CD] = [M_社員].[企業CD] " '勤怠使用区分取得用につき、FC設定は加味しない
    xSql = xSql & " WHERE [M_社員].[応援区分] = 1"
    If xTmpTenpoIdx > 0 Then
        xSql = xSql & " AND (EXISTS "
        xSql = xSql & "(SELECT * FROM [M_従業員別応援先店舗]"
        xSql = xSql & " WHERE [M_従業員別応援先店舗].[企業CD] = [M_社員].[企業CD]"
        xSql = xSql & " AND [M_従業員別応援先店舗].[社員CD] = [M_社員].[社員CD]"
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM ("
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKbn, vstrKijunDate, vlngSelectedKigyoCd, vstrSelectedTenpoIndex, rParameterList)
        xSql = xSql & ") AS 応援先店舗"
        xSql = xSql & " WHERE 応援先店舗.[企業CD] = [M_社員].[企業CD]"
        xSql = xSql & " AND 応援先店舗.[店舗CD] = [M_従業員別応援先店舗].[応援先店舗CD]"
        xSql = xSql & ")"
        xSql = xSql & ") OR NOT EXISTS"
        xSql = xSql & "(SELECT * FROM [M_従業員別応援先店舗]"
        xSql = xSql & " WHERE [M_従業員別応援先店舗].[企業CD] = [M_社員].[企業CD]"
        xSql = xSql & " AND [M_従業員別応援先店舗].[社員CD] = [M_社員].[社員CD]"
        xSql = xSql & ")"
        xSql = xSql & ")"
    End If
    If vintMode = G_CON_FC_MODE_SVR Then
        'SVR
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM ("
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKbn, vstrKijunDate, "0", vstrSelectedTenpoIndex, rParameterList)
        xSql = xSql & ") AS TMP_従業員所属店舗"
        xSql = xSql & " WHERE TMP_従業員所属店舗.企業CD = [M_社員].[企業CD]"
        xSql = xSql & ")"
        xSql = xSql & " AND NOT EXISTS "
        xSql = xSql & "(SELECT * FROM ("
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKbn, vstrKijunDate, vlngSelectedKigyoCd, vstrSelectedTenpoIndex, rParameterList)
        xSql = xSql & ") AS TMP_店舗_指定応援先"
        xSql = xSql & " WHERE TMP_店舗_指定応援先.企業CD = [M_社員].[企業CD]"
        xSql = xSql & " AND TMP_店舗_指定応援先.[店舗CD] = CASE WHEN [M_社員].[新店舗開始日] > ? THEN [M_社員].[店舗CD] ELSE [M_社員].[新店舗CD] END"
        Call rParameterList.AddVarchar(vstrKijunDate, 10)       '新店舗開始日…Varchar(10)
        If xTmpBushoCd > 0 Then
            xSql = xSql & " AND (CASE WHEN [M_社員].[新店舗開始日] > ? THEN [M_社員].[部署CD] ELSE [M_社員].[新部署CD] END) = ?"
            Call rParameterList.AddVarchar(vstrKijunDate, 10)           '新店舗開始日…Varchar(10)
            Call rParameterList.AddNumeric(xTmpBushoCd, 4, 0)           '部署CD…Numeric(4, 0)
        End If
        xSql = xSql & ")"
    ElseIf CStr(Session("wk_ComType")) = CON_TENPO Then
        '店舗
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM ("
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKbn, vstrKijunDate, "0", "0", rParameterList)
        xSql = xSql & ") AS TMP_店舗"
        xSql = xSql & " WHERE TMP_店舗.企業CD = [M_社員].[企業CD]"
        xSql = xSql & " AND TMP_店舗.[店舗CD] = CASE WHEN [M_社員].[新店舗開始日] > ? THEN [M_社員].[店舗CD] ELSE [M_社員].[新店舗CD] END"
        Call rParameterList.AddVarchar(vstrKijunDate, 10)           '新店舗開始日…Varchar(10)
        xSql = xSql & " AND TMP_店舗.企業CD = ?"
        Call rParameterList.AddNumeric(Session("WK_ComCd"), 8, 0)   '企業CD…Numeric(8, 0)
        If xTmpBushoCd > 0 Then
            xSql = xSql & " AND (TMP_店舗.店舗CD <> ? OR (CASE WHEN [M_社員].[新店舗開始日] > ? THEN [M_社員].[部署CD] ELSE [M_社員].[新部署CD] END) <> ?)"
            Call rParameterList.AddNumeric(Session("WK_BrcCd"), 4, 0)   '店舗CD…Numeric(4, 0)
            Call rParameterList.AddVarchar(vstrKijunDate, 10)           '新店舗開始日…Varchar(10)
            Call rParameterList.AddNumeric(xTmpBushoCd, 4, 0)           '部署CD…Numeric(4, 0)
        Else
            xSql = xSql & " AND TMP_店舗.店舗CD <> ?"
            Call rParameterList.AddNumeric(Session("WK_BrcCd"), 4, 0)   '店舗CD…Numeric(4, 0)
        End If
        If CLng(vOwnerKigyoCd) <> 0 Then
            xSql = xSql & " AND EXISTS "
            xSql = xSql & "(SELECT * FROM [M_店舗]"
            xSql = xSql & " WHERE [M_店舗].[企業CD] = TMP_店舗.企業CD"
            xSql = xSql & " AND [M_店舗].[店舗CD] = TMP_店舗.店舗CD"
            xSql = xSql & " AND [M_店舗].[FCｵｰﾅｰ企業CD] = ?"
            xSql = xSql & ")"
            Call rParameterList.AddNumeric(vOwnerKigyoCd, 8, 0) 'FCｵｰﾅｰ企業CD…Numeric(8, 0)
        End If
        xSql = xSql & ")"
    Else
        'その他（本部orFCジーorFCザー）
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM ("
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKbn, vstrKijunDate, "0", vstrSelectedTenpoIndex, rParameterList)
        xSql = xSql & ") AS TMP_従業員所属店舗"
        xSql = xSql & " WHERE TMP_従業員所属店舗.企業CD = [M_社員].[企業CD]"
        xSql = xSql & ")"
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM ("
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKbn, vstrKijunDate, "0", "0", rParameterList)
        xSql = xSql & ") AS TMP_店舗_指定応援先"
        xSql = xSql & " WHERE TMP_店舗_指定応援先.企業CD = [M_社員].[企業CD]"
        xSql = xSql & " AND TMP_店舗_指定応援先.[店舗CD] = CASE WHEN [M_社員].[新店舗開始日] > ? THEN [M_社員].[店舗CD] ELSE [M_社員].[新店舗CD] END"
        Call rParameterList.AddVarchar(vstrKijunDate, 10)       '新店舗開始日…Varchar(10)
        If vlngSelectedKigyoCd > 0 Then
            xSql = xSql & " AND TMP_店舗_指定応援先.企業CD = ?"
            Call rParameterList.AddNumeric(vlngSelectedKigyoCd, 8, 0)   '企業CD…Numeric(8, 0)
        End If
        If xTmpTenpoIdx > 0 Or xTmpBushoCd > 0 Then
            If xTmpTenpoIdx > 0 And xTmpBushoCd > 0 Then
                xSql = xSql & " AND (TMP_店舗_指定応援先.表示順 <> ? OR (CASE WHEN [M_社員].[新店舗開始日] > ? THEN [M_社員].[部署CD] ELSE [M_社員].[新部署CD] END) <> ?)"
                Call rParameterList.AddInteger(xTmpTenpoIdx)    '表示順
                Call rParameterList.AddVarchar(vstrKijunDate, 10)   '新店舗開始日…Varchar(10)
                Call rParameterList.AddNumeric(xTmpBushoCd, 4, 0)   '部署CD…Numeric(4, 0)
            Else
                If xTmpTenpoIdx > 0 Then
                    xSql = xSql & " AND TMP_店舗_指定応援先.表示順 <> ?"
                    Call rParameterList.AddInteger(xTmpTenpoIdx)    '表示順
                Else
                    xSql = xSql & " AND (CASE WHEN [M_社員].[新店舗開始日] > ? THEN [M_社員].[部署CD] ELSE [M_社員].[新部署CD] END) <> ?"
                    Call rParameterList.AddVarchar(vstrKijunDate, 10)   '新店舗開始日…Varchar(10)
                    Call rParameterList.AddNumeric(xTmpBushoCd, 4, 0)   '部署CD…Numeric(4, 0)
                End If
            End If
        End If
        xSql = xSql & ")"
    End If
    
    '生成SQLを返却
    cfGetOuenSelectSqlSubQuery = xSql
    
End Function

Sub csJugyoinSearch_CreateMessageHtml(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub csJugyoinSearch_CreateMessageHtml
'*  機能概要    : メッセージ表示HTMLを出力
'*  引数        : ByVal vMessage : メッセージ(IN)
'*  備考        : 
'*  更新履歴    : Rev 14.9.11  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
<table align="center" width="100%">
<tr>
    <td class="forMessage" align="center"><%= vMessage %></td>
</tr>
</table>
<%
End Sub

Sub csJugyoinSearch_CreateMeisaiHtml(ByVal vResult, ByVal vintDispMaxCnt, ByVal vlngRcdNumber, ByVal vDataListCnt, ByVal vDataListTbl(), ByVal vstrLabelId, ByVal vstrValueId, ByVal vSecond)
'************************************************************************
'*  関数名      : Sub csJugyoinSearch_CreateMeisaiHtml
'*  機能概要    : 明細HTMLを出力
'*  引数        : ByVal vResult         : 検索結果(IN)
'*              : ByVal vintDispMaxCnt  : 1ページ最大表示件数(IN)
'*              : ByVal vlngRcdNumber   : 検索開始レコード位置(IN)
'*              : ByVal vDataListCnt    : データ件数(IN)
'*              : ByVal vDataListTbl    : データリスト(IN)
'*              : ByVal vstrLabelId     : ラベルのID(IN)
'*              : ByVal vstrValueId     : value値のID(IN)
'*              : ByVal vSecond         : 二番目のレイヤの場合"Second"(IN)
'*  備考        : 
'*  更新履歴    : Rev 14.9.11  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 14.9.24  ドキュメントモードが「IE=5」の場合に幅がおかしくなる件を修正 by 吉村
'************************************************************************
    Dim xCurrentPage    '現在ページ
    Dim xMaxPage        '総ページ数
    Dim xLabel
    Dim xValue
    Dim xFieldClass
    Dim xIdx
    xCurrentPage = CLng(vlngRcdNumber)/CLng(vintDispMaxCnt) + 1
    xMaxPage = (CLng(vDataListCnt) + CLng(vintDispMaxCnt) - 1) \ CLng(vintDispMaxCnt)
%>

<%'次へ、前へボタン%>
<table align="center" width="100%">
<tr>
    <td align="center" width="50%">
        <% If (vResult = BUTTON_BOTH) Or (vResult = BUTTON_BACK) Then %>
        <img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" onclick="cfExecuteJugyoinSearch<% = vSecond %>_Param(2, <% = vlngRcdNumber %>);">
        <% End If%>
    </td>
    <td align="center" width="50%">
        <% If (vResult = BUTTON_BOTH) Or (vResult = BUTTON_NEXT) Then %>
        <img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" onclick="cfExecuteJugyoinSearch<% = vSecond %>_Param(1, <% = vlngRcdNumber %>);">
        <% End If %>
    </td>
</tr>
</table>

<%'明細部%>
<table id="idJugyoinSearchArea<% = vSecond %>_Param_MeisaiTable" style="width:100%; margin:10px 0px;">
<colgroup>
	<col width="90px" />
	<col width="*" />
</colgroup>
<tr>
    <td class="cell_header" style="text-align:center;" colspan="2">
        件数：<strong><% = vDataListCnt %></strong>件（
        <select onchange="cfExecuteJugyoinSearch<% = vSecond %>_Param(1, (<% = vintDispMaxCnt %> * (this.value - 2)));">
            <% For xIdx = 1 To xMaxPage %>
            <option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xCurrentPage) %>><% = xIdx %></option>
            <% Next %>
        </select>
         / <% = xMaxPage %>ページ）
    </td>
</tr>
<tr>
    <td class="cell_header" width="90px">コード</td>
    <td class="cell_header" width="*">名称</td>
</tr>
<% For xIdx = 0 To UBound(vDataListTbl, 2)
    xValue = vDataListTbl(0, xIdx)
    xLabel = vDataListTbl(1, xIdx)
    Select Case vDataListTbl(2, xIdx)
    Case 0
        xFieldClass = "cell_field"
    Case 1
        xFieldClass = "cell_field cell_ouen"
    End Select
%>
<tr>
    <td class="<% = xFieldClass %> cell_right">
        <span class="forLinkText" onclick="cfOnClickLink_JugyoinSearch<% = vSecond %>_Param('<% = vstrLabelId %>', '<% = vstrValueId %>', '<% = xLabel %>', '<% = xValue %>');">
            <%= xValue %>
        </span>
    </td>
    <td class="<% = xFieldClass %> cell_left">
        <span class="forLinkText" onclick="cfOnClickLink_JugyoinSearch<% = vSecond %>_Param('<% = vstrLabelId %>', '<% = vstrValueId %>', '<% = xLabel %>', '<% = xValue %>');">
            <%= cfHtmlEncode(xLabel) %>
        </span>
    </td>
</tr>
<% Next %>
<%
End Sub
%>
