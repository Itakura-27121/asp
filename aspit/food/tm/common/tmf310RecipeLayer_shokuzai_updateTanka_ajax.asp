<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : tmf310RecipeLayer_shokuzai_updateTanka_ajax.asp
'*  機能概要    : 半製品の単価更新用に単価を取得するajax処理
'*  備考        : この機能がDB上の値をUPDATEするわけではない
'*  更新履歴    : Rev 17.1.11 廃棄率・振替単価を金額に加味するための処理を追加・新規作成 by 吉村
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
    Dim aplngKigyoCd        '企業CD
    Dim aplngGyotaiCd       '業態CD
    Dim aplngTenpo          '店舗指定
    Dim aplngTenpoCd        '店舗CD
    Dim apstrTargetDate     '対象日
    Dim aplngGyoTenFlg      '業態店舗からの遷移フラグ 0:遷移なし 1:遷移あり (店舗指定を表示順としてみるのかの判断)
    Dim apstrSyokuzaiCd     '企業食材CD
    Dim apstrTanka          '単価
    Dim aplngHanseihinKbn   '半製品区分
    Dim apRequestDataMap
    Dim apintZeiHyojiKbn    '税表示区分 1:税込 2:税抜 0:レシピマスタ画面以外からの呼出時
    Dim apstrNewReserveDay  '新予約日
    Dim aplngNewOldKbn      '共通、新区分 0:共通 2:新
    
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
    agstrLogName        = apRequestDataMap.GetStr("strLogName")
    aplngKigyoCd        = apRequestDataMap.GetLng("lngKigyoCd", Session("wk_ComCd"))
    aplngGyotaiCd       = apRequestDataMap.GetLng("lngGyotaiCd", 0)
    aplngTenpo          = apRequestDataMap.GetLng("lngTenpo", 0)
    apstrTargetDate     = apRequestDataMap.GetStr("strTargetDate")
    aplngGyoTenFlg      = apRequestDataMap.GetLng("lngGyoTenFlg", 0)
    apstrSyokuzaiCd     = apRequestDataMap.GetStr("strSyokuzaiCd")
    apstrTanka          = apRequestDataMap.GetStr("strTanka")
    aplngHanseihinKbn   = apRequestDataMap.GetStr("lngHanseihinKbn")
    agblnDebugMode      = apRequestDataMap.GetBool("blnDebugMode")
    apintZeiHyojiKbn    = apRequestDataMap.GetInt("intZeiHyojiKbn", 0)
    apstrNewReserveDay  = apRequestDataMap.GetStr("strNewReserveDay")
    aplngNewOldKbn      = apRequestDataMap.GetLng("lngNewOldKbn", 0)
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        'メイン処理呼び出し
        'agblnDebugMode = True
        Call asAjaxMain()
        'agblnDebugMode = False
        
        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
    End If
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    Response.Write apstrTanka
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.1.11 廃棄率・振替単価を金額に加味するための処理を追加・新規作成 by 吉村
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
    Dim xblnNecessity   'レシピ展開要否
    
    If aplngGyoTenFlg = 1 Then
        aplngTenpoCd = aplngTenpo
    Else
        If aplngTenpo > 0 Then
            aplngTenpoCd = cfGetTenpoCd_Param(G_CON_FC_MODE_NORMAL, Session("wk_ComCd"), Session("LogonId"), G_CON_TENPO_KBN_ALL, apstrTargetDate, aplngKigyoCd, aplngTenpo, agblnDebugMode)
        Else
            aplngTenpoCd = 0
        End If
    End If
    
    If aplngHanseihinKbn = 1 Then
        '半製品の場合
        '半製品のレシピ展開要否チェック
        If Not afGetNecessityOfExpandRecipe(xblnNecessity) Then
            Exit Sub
        End If
        If xblnNecessity Then
            'レシピ展開実行
            Call afExpandRecipe()
        End If
        '半製品の単価を取得する
        If Not afGetHanseihinTanka() Then
            Exit Sub
        End If
        '取得した単価を税込/税抜に変換する
        If Not afGetZeihyojiHanseihinTanka(apstrTanka) Then
            Exit Sub
        End If
    Else
        '企業食材の単価を取得する
        If Not afGetShokuzaiTanka() Then
            Exit Sub
        End If
    End If
    
End Sub


Function afGetNecessityOfExpandRecipe(ByRef rblnNecessity)
'************************************************************************
'*  関数名      : Function afGetNecessityOfExpandRecipe
'*  機能概要    : 半製品のレシピ展開要否チェック
'*  引数        : ByRef rblnNecessity : レシピ展開要否(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.1.11 廃棄率・振替単価を金額に加味するための処理を追加・新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetNecessityOfExpandRecipe = False
    rblnNecessity = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT * FROM [M_企業食材]"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [企業食材CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddVarchar(apstrSyokuzaiCd, 13)     '企業食材CD, varchar(13)
    xSql = xSql & " AND (EXISTS "
    xSql = xSql & "(SELECT * FROM [M_ﾚｼﾋﾟ] AS レシピ WITH(NOLOCK)"
    xSql = xSql & " WHERE レシピ.[企業CD] = [M_企業食材].[企業CD]"
    xSql = xSql & " AND レシピ.[ﾒﾆｭｰCD] = [M_企業食材].[企業食材CD]"
    xSql = xSql & " AND レシピ.[業態CD] = 0"
    xSql = xSql & " AND レシピ.[ﾒﾆｭｰ区分] = 1"
    xSql = xSql & " AND レシピ.[新旧区分] IN (0, 2)"
    xSql = xSql & " AND NOT EXISTS "
    xSql = xSql & "(SELECT * FROM [TMP_レシピ展開_半製品] WITH(NOLOCK)"
    xSql = xSql & " WHERE [TMP_レシピ展開_半製品].[企業CD] = [M_企業食材].[企業CD]"
    xSql = xSql & " AND [TMP_レシピ展開_半製品].[店舗CD] = 0"
    xSql = xSql & " AND [TMP_レシピ展開_半製品].[半製品企業食材CD] = [M_企業食材].[企業食材CD]"
    xSql = xSql & ")"
    xSql = xSql & ")"
    If aplngTenpoCd > 0 Then
        xSql = xSql & " OR EXISTS "
        xSql = xSql & "(SELECT * FROM [M_店舗ﾚｼﾋﾟ] AS レシピ WITH(NOLOCK)"
        xSql = xSql & " WHERE レシピ.[企業CD] = [M_企業食材].[企業CD]"
        xSql = xSql & " AND レシピ.[ﾒﾆｭｰCD] = [M_企業食材].[企業食材CD]"
        xSql = xSql & " AND レシピ.[店舗CD] = ?"
        xSql = xSql & " AND レシピ.[ﾒﾆｭｰ区分] = 1"
        xSql = xSql & " AND レシピ.[新旧区分] IN (0, 2)"
        xSql = xSql & " AND NOT EXISTS "
        xSql = xSql & "(SELECT * FROM [TMP_レシピ展開_半製品] WITH(NOLOCK)"
        xSql = xSql & " WHERE [TMP_レシピ展開_半製品].[企業CD] = [M_企業食材].[企業CD]"
        xSql = xSql & " AND [TMP_レシピ展開_半製品].[店舗CD] = ?"
        xSql = xSql & " AND [TMP_レシピ展開_半製品].[半製品企業食材CD] = [M_企業食材].[企業食材CD]"
        xSql = xSql & ")"
        xSql = xSql & ")"
        Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
        Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    End If
    xSql = xSql & ")"
    
    Set xDBResult = cfIsExistData(xSql, xParameterList, "afGetNecessityOfExpandRecipe(tmf310RecipeLayer_shokuzai_updateTanka_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rblnNecessity = True
    Case SQL_DATA_NONE
        rblnNecessity = False
    Case Else
        'SQL_NG
        Response.Write("err")
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetNecessityOfExpandRecipe = True
    
End Function


Function afExpandRecipe()
'************************************************************************
'*  関数名      : Function afExpandRecipe
'*  機能概要    : レシピ展開実行
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.1.11 廃棄率・振替単価を金額に加味するための処理を追加・新規作成 by 吉村
'************************************************************************
    Dim xObjRecipe
    Dim xMessage
    Dim xResult
    
    afExpandRecipe = False
    
    On Error Resume Next 'Require 'On Error Resume Next' for ExpandRecipe_Hanseihin
    Set xObjRecipe = Server.CreateObject(P_CON_COM_NAME_RECIPE)
    If err <> 0 Then
        xMessage = "【CreateObjectエラー】Server.CreateObject(""{P_CON_COM_NAME_RECIPE}"")"
        xMessage = Replace(xMessage, "{P_CON_COM_NAME_RECIPE}", P_CON_COM_NAME_RECIPE)
        Call csWriteErrorLog("afExpandRecipe(tmf310RecipeLayer_shokuzai_updateTanka_ajax.asp)", xMessage)
        Exit Function
    End If
    
    Call xObjRecipe.Initialize(DB_CONNECTSTRING_MSSQL)
    If err <> 0 Then
        xMessage = "【Initializeエラー】xObjRecipe.Initialize(""{DB_CONNECTSTRING_MSSQL}"")"
        xMessage = Replace(xMessage, "{DB_CONNECTSTRING_MSSQL}", DB_CONNECTSTRING_MSSQL)
        Call csWriteErrorLog("afExpandRecipe(tmf310RecipeLayer_shokuzai_updateTanka_ajax.asp)", xMessage)
        Exit Function
    End If
    
    Call xObjRecipe.InitializeLogSetting(Server.MapPath("/errlog/"), agblnDebugMode)
    If err <> 0 Then
        xMessage = "【InitializeLogSettingエラー】xObjRecipe.InitializeLogSetting(""{vLogFolder}"", {vDebugMode})"
        xMessage = Replace(xMessage, "{vLogFolder}", Server.MapPath("/errlog/"))
        xMessage = Replace(xMessage, "{vDebugMode}", agblnDebugMode)
        Call csWriteErrorLog("afExpandRecipe(tmf310RecipeLayer_shokuzai_updateTanka_ajax.asp)", xMessage)
        Exit Function
    End If
    
    '半製品レシピ展開実行
    xMessage = "xObjRecipe.ExpandRecipe_Hanseihin(""{vSessionId}"", ""{vCreateDate}"", {vKigyoCode}, {vTenpoCode}, ""{vKigyoShokuzaiCode}"")"
    xMessage = Replace(xMessage, "{vSessionId}", Session.SessionID)
    xMessage = Replace(xMessage, "{vCreateDate}", apstrWorkCreateDate)
    xMessage = Replace(xMessage, "{vKigyoCode}", aplngKigyoCd)
    xMessage = Replace(xMessage, "{vTenpoCode}", aplngTenpoCd)
    xMessage = Replace(xMessage, "{vKigyoShokuzaiCode}", apstrSyokuzaiCd)
    Call csWriteDebugLog("afExpandRecipe(tmf310RecipeLayer_shokuzai_updateTanka_ajax.asp)", xMessage)
    xResult = xObjRecipe.ExpandRecipe_Hanseihin(Session.SessionID, apstrWorkCreateDate, aplngKigyoCd, aplngTenpoCd, apstrSyokuzaiCd)
    If err <> 0 Or xResult <> 0 Then
        xMessage = "【半製品レシピ展開エラー:" & xResult & "】" & xMessage
        Call csWriteErrorLog("afExpandRecipe(tmf310RecipeLayer_shokuzai_updateTanka_ajax.asp)", xMessage)
        Exit Function
    End If
    Set xObjRecipe = Nothing
    On Error GoTo 0
    
    afExpandRecipe = True
    
End Function


Function afGetHanseihinTanka()
'************************************************************************
'*  関数名      : Function afGetHanseihinTanka
'*  機能概要    : 半製品の単価取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.1.11 廃棄率・振替単価を金額に加味するための処理を追加・新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetHanseihinTanka = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    '売価を求めるサブクエリ…VB.Netの「Recipe_Rev」の「ControlWKGenkaUpdateTarget.vb」の「UpdateHanseihinGenka」のＳＱＬを参考
    '（SUM((基本売価 * 振替単価乗算係数 + 振替単価加算係数) * 食材利用量)/調理倍率…みたいな式。食材利用量で既にレシピ中の調理倍率と廃棄率加味）
    xSql = xSql & "SELECT"
    xSql = xSql & " ISNULL((CASE WHEN [TMP_レシピ展開_半製品].[半製品企業食材CD] IS NULL "
    xSql = xSql & " THEN CASE WHEN 半製品企業食材.[新半製品開始日] <= ? THEN 半製品企業食材.[新半製品原価] ELSE 半製品企業食材.[半製品原価] END"
    Call xParameterList.AddVarchar(apstrTargetDate, 10)   '新半製品開始日
    xSql = xSql & " ELSE"
    xSql = xSql & " SUM(ISNULL(CASE [TMP_レシピ展開_半製品].[半製品区分]"
    xSql = xSql & " WHEN 0"
    xSql = xSql & " THEN"
    If aplngTenpoCd > 0 Or aplngGyotaiCd > 0 Then
        If aplngTenpoCd = 0 Then
            '■ 業態メニュー
            xSql = xSql & " CASE WHEN [VM_企業業態食材].[新仕入先開始日] < '9999/99/99' AND [VM_企業業態食材].[新仕入先開始日] <= ?"
            xSql = xSql & " THEN (CASE WHEN [VM_企業業態食材].[新新単価開始日] < '9999/99/99' AND [VM_企業業態食材].[新新単価開始日] <= ? THEN [VM_企業業態食材].[新店舗新売価] ELSE [VM_企業業態食材].[新店舗旧売価] END)"
            xSql = xSql & " ELSE (CASE WHEN [VM_企業業態食材].[新単価開始日] < '9999/99/99' AND [VM_企業業態食材].[新単価開始日] <= ? THEN [VM_企業業態食材].[店舗新売価] ELSE [VM_企業業態食材].[店舗旧売価] END)"
            xSql = xSql & " END"
            Call xParameterList.AddVarchar(apstrTargetDate, 10)   '新仕入先開始日
            Call xParameterList.AddVarchar(apstrTargetDate, 10)   '新新単価開始日
            Call xParameterList.AddVarchar(apstrTargetDate, 10)   '新単価開始日
        Else
            '■ 店舗メニュー
            xSql = xSql & "   CASE WHEN [VM_店舗使用食材一覧].[新単価開始日] < '9999/99/99' AND [VM_店舗使用食材一覧].[新単価開始日] <= ?"
            xSql = xSql & "   THEN [VM_店舗使用食材一覧].[店舗新売価]"
            xSql = xSql & "   ELSE [VM_店舗使用食材一覧].[店舗旧売価]"
            xSql = xSql & "   END"
            Call xParameterList.AddVarchar(apstrTargetDate, 10)   '新単価開始日
        End If
    Else
        '■ 半製品
        xSql = xSql & "   CASE WHEN 企業食材WK.[新仕入先開始日] < '9999/99/99' AND 企業食材WK.[新仕入先開始日] <= ?"
        xSql = xSql & "   THEN (CASE WHEN 企業食材WK.[新新単価開始日] < '9999/99/99' AND 企業食材WK.[新新単価開始日] <= ? THEN 企業食材WK.[新店舗新売価] ELSE 企業食材WK.[新店舗旧売価] END)"
        xSql = xSql & "   ELSE (CASE WHEN 企業食材WK.[新単価開始日] < '9999/99/99' AND 企業食材WK.[新単価開始日] <= ? THEN 企業食材WK.[店舗新売価] ELSE 企業食材WK.[店舗旧売価] END)"
        xSql = xSql & "   END"
        Call xParameterList.AddVarchar(apstrTargetDate, 10)   '新仕入先開始日
        Call xParameterList.AddVarchar(apstrTargetDate, 10)   '新新単価開始日
        Call xParameterList.AddVarchar(apstrTargetDate, 10)   '新単価開始日
    End If
    xSql = xSql & " WHEN 1"
    xSql = xSql & " THEN"
    xSql = xSql & "   CASE WHEN [M_企業食材].[新半製品開始日] <= ? THEN [M_企業食材].[新半製品原価] ELSE [M_企業食材].[半製品原価] END"
    xSql = xSql & " END"
    Call xParameterList.AddVarchar(apstrTargetDate, 10)   '新半製品開始日
    xSql = xSql & " * "
    xSql = xSql & "(CASE WHEN(CASE WHEN [M_企業食材].[配送区分] = 1 THEN IsNull([M_配送店舗設定].[配送部門CD], 0) ELSE [M_企業食材].[配送部門CD] END) = 0"
    xSql = xSql & " THEN 1"
    xSql = xSql & " ELSE"
    xSql = xSql & "   CASE WHEN [M_企業食材].[新振替単価開始日] <= ?"
    xSql = xSql & "   THEN"
    xSql = xSql & "     CASE [M_企業食材].[新振替単価適用区分]"
    xSql = xSql & "     WHEN 0 THEN ((100 + [M_企業食材].[新振替単価]) / 100)"
    xSql = xSql & "     WHEN 1 THEN 1"
    xSql = xSql & "     WHEN 2 THEN 0"
    xSql = xSql & "     END"
    xSql = xSql & "   ELSE"
    xSql = xSql & "     CASE [M_企業食材].[振替単価適用区分]"
    xSql = xSql & "     WHEN 0 THEN ((100 + [M_企業食材].[振替単価]) / 100)"
    xSql = xSql & "     WHEN 1 THEN 1"
    xSql = xSql & "     WHEN 2 THEN 0"
    xSql = xSql & "     END"
    xSql = xSql & "   END"
    xSql = xSql & " END)"
    Call xParameterList.AddVarchar(apstrTargetDate, 10)   '新振替単価開始日
    xSql = xSql & " +"
    xSql = xSql & "(CASE WHEN(CASE WHEN [M_企業食材].[配送区分] = 1 THEN IsNull([M_配送店舗設定].[配送部門CD], 0) ELSE [M_企業食材].[配送部門CD] END) = 0"
    xSql = xSql & " THEN 0"
    xSql = xSql & " ELSE"
    xSql = xSql & "   CASE WHEN [M_企業食材].[新振替単価開始日] <= ?"
    xSql = xSql & "   THEN"
    xSql = xSql & "     CASE [M_企業食材].[新振替単価適用区分]"
    xSql = xSql & "     WHEN 0 THEN 0"
    xSql = xSql & "     WHEN 1 THEN [M_企業食材].[新振替単価]"
    xSql = xSql & "     WHEN 2 THEN [M_企業食材].[新振替単価]"
    xSql = xSql & "     END"
    xSql = xSql & "   ELSE"
    xSql = xSql & "     CASE [M_企業食材].[振替単価適用区分]"
    xSql = xSql & "     WHEN 0 THEN 0"
    xSql = xSql & "     WHEN 1 THEN [M_企業食材].[振替単価]"
    xSql = xSql & "     WHEN 2 THEN [M_企業食材].[振替単価]"
    xSql = xSql & "     END"
    xSql = xSql & "   END"
    xSql = xSql & " END)"
    Call xParameterList.AddVarchar(apstrTargetDate, 10)   '新振替単価開始日
    xSql = xSql & ", 0) * [TMP_レシピ展開_半製品].[食材利用量])"
    xSql = xSql & " END"
    xSql = xSql & " * "
    xSql = xSql & "(CASE WHEN(CASE WHEN 半製品企業食材.[配送区分] = 1 THEN IsNull(半製品配送店舗設定.[配送部門CD], 0) ELSE 半製品企業食材.[配送部門CD] END) = 0"
    xSql = xSql & " THEN 1"
    xSql = xSql & " ELSE"
    xSql = xSql & "   CASE WHEN 半製品企業食材.[新振替単価開始日] <= ?"
    xSql = xSql & "   THEN"
    xSql = xSql & "     CASE 半製品企業食材.[新振替単価適用区分]"
    xSql = xSql & "     WHEN 0 THEN ((100 + 半製品企業食材.[新振替単価]) / 100)"
    xSql = xSql & "     WHEN 1 THEN 1"
    xSql = xSql & "     WHEN 2 THEN 0"
    xSql = xSql & "     END"
    xSql = xSql & "   ELSE"
    xSql = xSql & "     CASE 半製品企業食材.[振替単価適用区分]"
    xSql = xSql & "     WHEN 0 THEN ((100 + 半製品企業食材.[振替単価]) / 100)"
    xSql = xSql & "     WHEN 1 THEN 1"
    xSql = xSql & "     WHEN 2 THEN 0"
    xSql = xSql & "     END"
    xSql = xSql & "   END"
    xSql = xSql & " END)"
    Call xParameterList.AddVarchar(apstrTargetDate, 10)   '新振替単価開始日
    xSql = xSql & " + "
    xSql = xSql & "(CASE WHEN(CASE WHEN 半製品企業食材.[配送区分] = 1 THEN IsNull(半製品配送店舗設定.[配送部門CD], 0) ELSE 半製品企業食材.[配送部門CD] END) = 0"
    xSql = xSql & " THEN 0"
    xSql = xSql & " ELSE"
    xSql = xSql & "   CASE WHEN 半製品企業食材.[新振替単価開始日] <= ?"
    xSql = xSql & "   THEN"
    xSql = xSql & "     CASE 半製品企業食材.[新振替単価適用区分]"
    xSql = xSql & "     WHEN 0 THEN 0"
    xSql = xSql & "     WHEN 1 THEN 半製品企業食材.[新振替単価]"
    xSql = xSql & "     WHEN 2 THEN 半製品企業食材.[新振替単価]"
    xSql = xSql & "     END"
    xSql = xSql & "   ELSE"
    xSql = xSql & "     CASE 半製品企業食材.[振替単価適用区分]"
    xSql = xSql & "     WHEN 0 THEN 0"
    xSql = xSql & "     WHEN 1 THEN 半製品企業食材.[振替単価]"
    xSql = xSql & "     WHEN 2 THEN 半製品企業食材.[振替単価]"
    xSql = xSql & "     END"
    xSql = xSql & "   END"
    xSql = xSql & " END)"
    Call xParameterList.AddVarchar(apstrTargetDate, 10)   '新振替単価開始日
    xSql = xSql & ") / NULLIF(半製品企業食材.[調理倍率], 0), 0)"
    xSql = xSql & " AS 売価"
    '売価ココマデ
    xSql = xSql & " FROM [M_企業食材] AS 半製品企業食材 WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [M_配送店舗設定] AS 半製品配送店舗設定 WITH(NOLOCK)"
    xSql = xSql & " ON 半製品配送店舗設定.[企業CD] = 半製品企業食材.[企業CD]"
    xSql = xSql & " AND 半製品配送店舗設定.[店舗CD] = ?"
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)   '店舗CD, numeric(4, 0)
    xSql = xSql & " LEFT JOIN [TMP_レシピ展開_半製品] WITH(NOLOCK)"
    xSql = xSql & " ON [TMP_レシピ展開_半製品].[企業CD] = 半製品企業食材.[企業CD]"
    xSql = xSql & " AND [TMP_レシピ展開_半製品].[店舗CD] = ?"
    xSql = xSql & " AND [TMP_レシピ展開_半製品].[半製品企業食材CD] = 半製品企業食材.[企業食材CD]"
    xSql = xSql & " AND [TMP_レシピ展開_半製品].[開始日] <= ?"
    xSql = xSql & " AND [TMP_レシピ展開_半製品].[終了日] > ?"
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)   '店舗CD, numeric(4, 0)
    Call xParameterList.AddVarchar(apstrTargetDate, 10)   '開始日
    Call xParameterList.AddVarchar(apstrTargetDate, 10)   '終了日
    xSql = xSql & " AND (([TMP_レシピ展開_半製品].[半製品区分] = 0 AND [TMP_レシピ展開_半製品].[上位配送部門設定区分] = 0)"
    xSql = xSql & " OR ([TMP_レシピ展開_半製品].[半製品区分] = 1 AND [TMP_レシピ展開_半製品].[配送部門設定区分] = 1 AND [TMP_レシピ展開_半製品].[上位配送部門設定区分] = 0))"
    If aplngTenpoCd > 0 Or aplngGyotaiCd > 0 Then
        If aplngTenpoCd = 0 Then
            '■ 業態メニュー
            xSql = xSql & " LEFT JOIN [VM_企業業態食材] WITH(NOLOCK)"
            xSql = xSql & " ON [VM_企業業態食材].[企業CD] = [TMP_レシピ展開_半製品].[企業CD]"
            xSql = xSql & " AND [VM_企業業態食材].[業態CD] = ?"
            xSql = xSql & " AND [VM_企業業態食材].[企業食材CD] = [TMP_レシピ展開_半製品].[企業食材CD]"
            xSql = xSql & " AND [VM_企業業態食材].[半製品区分] = 0"
            Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)   '業態CD, numeric(4, 0)
        Else
            '■ 店舗メニュー
            xSql = xSql & " LEFT JOIN [VM_店舗使用食材一覧] WITH(NOLOCK)"
            xSql = xSql & " ON  [VM_店舗使用食材一覧].[企業CD] = [TMP_レシピ展開_半製品].[企業CD]"
            xSql = xSql & " AND [VM_店舗使用食材一覧].[店舗CD] = [TMP_レシピ展開_半製品].[店舗CD]"
            xSql = xSql & " AND [VM_店舗使用食材一覧].[企業食材CD] = [TMP_レシピ展開_半製品].[企業食材CD]"
            xSql = xSql & " AND [VM_店舗使用食材一覧].[半製品区分] = 0"
            xSql = xSql & " AND [VM_店舗使用食材一覧].[開始日] <= ?"
            xSql = xSql & " AND [VM_店舗使用食材一覧].[終了日] > ?"
            Call xParameterList.AddVarchar(apstrTargetDate, 10)   '開始日
            Call xParameterList.AddVarchar(apstrTargetDate, 10)   '終了日
        End If
    Else
        '■ 半製品
        xSql = xSql & " LEFT JOIN (" & afGetSQLQueryOfKigyoShokuzaiWK(apstrTargetDate, xParameterList) & ") AS 企業食材WK "
        xSql = xSql & " ON 企業食材WK.[企業CD] = [TMP_レシピ展開_半製品].[企業CD]"
        xSql = xSql & " AND 企業食材WK.[企業食材CD] = [TMP_レシピ展開_半製品].[企業食材CD]"
        xSql = xSql & " AND 企業食材WK.[半製品区分] = 0"
    End If
    xSql = xSql & " LEFT JOIN [M_企業食材] WITH(NOLOCK)"
    xSql = xSql & " ON [M_企業食材].[企業CD] = [TMP_レシピ展開_半製品].[企業CD]"
    xSql = xSql & " AND [M_企業食材].[企業食材CD] = [TMP_レシピ展開_半製品].[企業食材CD]"
    xSql = xSql & " LEFT JOIN [M_配送店舗設定] WITH(NOLOCK)"
    xSql = xSql & " ON [M_配送店舗設定].[企業CD] = 半製品企業食材.[企業CD]"
    xSql = xSql & " AND [M_配送店舗設定].[店舗CD] = ?"
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    xSql = xSql & ""
    xSql = xSql & " WHERE 半製品企業食材.[企業CD] = ?"
    xSql = xSql & " AND 半製品企業食材.[企業食材CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddVarchar(apstrSyokuzaiCd, 13)     '企業食材CD, varchar(13)
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [TMP_レシピ展開_半製品].[半製品企業食材CD]"
    xSql = xSql & ",半製品企業食材.[新半製品開始日]"
    xSql = xSql & ",半製品企業食材.[半製品原価]"
    xSql = xSql & ",半製品企業食材.[新半製品原価]"
    xSql = xSql & ",半製品企業食材.[配送区分]"
    xSql = xSql & ",半製品企業食材.[配送部門CD]"
    xSql = xSql & ",半製品企業食材.[新振替単価開始日]"
    xSql = xSql & ",半製品企業食材.[振替単価適用区分]"
    xSql = xSql & ",半製品企業食材.[新振替単価適用区分]"
    xSql = xSql & ",半製品企業食材.[振替単価]"
    xSql = xSql & ",半製品企業食材.[新振替単価]"
    xSql = xSql & ",半製品企業食材.[調理倍率]"
    xSql = xSql & ",半製品配送店舗設定.[配送部門CD]"
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetHanseihinTanka(tmf310RecipeLayer_shokuzai_updateTanka_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '単価取得
        apstrTanka = xDBResult.FirstData
    Case Else
        'SQL_DATA_NONE, SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetHanseihinTanka = True
    
End Function


Function afGetShokuzaiTanka()
'************************************************************************
'*  関数名      : Function afGetShokuzaiTanka
'*  機能概要    : 企業食材の単価取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.1.11 廃棄率・振替単価を金額に加味するための処理を追加・新規作成 by 吉村
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xStartDate
    
    afGetShokuzaiTanka = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " CASE WHEN ? = 2 AND 企業食材WK.消費税区分 = 1"
    Call xParameterList.AddNumeric(apintZeiHyojiKbn, 1, 0)	'税表示区分
    xSql = xSql & "       THEN ROUND(" & afGetBaikaSQL(xParameterList) & " * 100 / (100 + (CASE WHEN 企業食材WK.消費税率区分 = 0 THEN M_ｺﾝﾄﾛｰﾙ_税率.軽減税率 ELSE M_ｺﾝﾄﾛｰﾙ_税率.消費税率 END)), 2)"
    xSql = xSql & "       WHEN ? = 1 AND 企業食材WK.消費税区分 = 0"
    Call xParameterList.AddNumeric(apintZeiHyojiKbn, 1, 0)	'税表示区分
    xSql = xSql & "       THEN ROUND(" & afGetBaikaSQL(xParameterList) & " * (100 + (CASE WHEN 企業食材WK.消費税率区分 = 0 THEN M_ｺﾝﾄﾛｰﾙ_税率.軽減税率 ELSE M_ｺﾝﾄﾛｰﾙ_税率.消費税率 END)) / 100, 2)"
    xSql = xSql & "       ELSE " & afGetBaikaSQL(xParameterList) & ""
    xSql = xSql & " END AS 売価"
    If aplngNewOldKbn = 2 Then
        xStartDate = "'" & apstrNewReserveDay & "'"
    Else
        xStartDate = "CAST(GETDATE() as date)"
    End If
    '売価ココマデ
    xSql = xSql & " FROM (SELECT CASE WHEN " & xStartDate & " >= M_ｺﾝﾄﾛｰﾙ.新消費税開始日"
	xSql = xSql & "                   THEN M_ｺﾝﾄﾛｰﾙ.新軽減税率"
	xSql = xSql & "                   ELSE M_ｺﾝﾄﾛｰﾙ.旧軽減税率"
	xSql = xSql & "              END AS 軽減税率,"
	xSql = xSql & "              CASE WHEN " & xStartDate & " >= M_ｺﾝﾄﾛｰﾙ.新消費税開始日"
	xSql = xSql & "                   THEN M_ｺﾝﾄﾛｰﾙ.新消費税率"
	xSql = xSql & "                   ELSE M_ｺﾝﾄﾛｰﾙ.旧消費税率"
	xSql = xSql & "              END AS 消費税率"
	xSql = xSql & "              FROM M_ｺﾝﾄﾛｰﾙ) AS M_ｺﾝﾄﾛｰﾙ_税率,"
    xSql = xSql & " [M_企業食材] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [M_配送店舗設定] WITH(NOLOCK)"
    xSql = xSql & " ON [M_配送店舗設定].[企業CD] = [M_企業食材].[企業CD]"
    xSql = xSql & " AND [M_配送店舗設定].[店舗CD] = ?"
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)   '店舗CD, numeric(4, 0)
    xSql = xSql & " LEFT JOIN (" & afGetSQLQueryOfKigyoShokuzaiWK(apstrTargetDate, xParameterList) & ") AS 企業食材WK "
    xSql = xSql & " ON 企業食材WK.[企業CD] = [M_企業食材].[企業CD]"
    xSql = xSql & " AND 企業食材WK.[企業食材CD] = [M_企業食材].[企業食材CD]"
    xSql = xSql & " WHERE [M_企業食材].[企業CD] = ?"
    xSql = xSql & " AND [M_企業食材].[企業食材CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddVarchar(apstrSyokuzaiCd, 13)     '企業食材CD, varchar(13)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetShokuzaiTanka(tmf310RecipeLayer_shokuzai_updateTanka_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '単価取得
        apstrTanka = xDBResult.FirstData
    Case Else
        'SQL_DATA_NONE, SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetShokuzaiTanka = True
    
End Function



Function afGetSQLQueryOfKigyoShokuzaiWK(ByVal vstrTargetDate, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function afGetSQLQueryOfKigyoShokuzaiWK
'*  機能概要    : 「企業食材WK」なサブクエリSQLの取得
'*  引数        : ByVal vstrTargetDate : 対象日(IN)
'*              : ByRef rParameterList : (IN/OUT)
'*  戻り値      : サブクエリSQL文字列
'*  備考        :
'*  更新履歴    : Rev 17.1.11 廃棄率・振替単価を金額に加味するための処理を追加・新規作成 by 吉村
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
    Dim xSql
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " VM_企業食材WK.企業CD"
    xSql = xSql & ",VM_企業食材WK.企業食材CD"
    xSql = xSql & ",VM_企業食材WK.半製品区分"
    xSql = xSql & ",VM_企業食材WK.新仕入先開始日"
    xSql = xSql & ",旧_業者企業食材.新単価開始日"
    xSql = xSql & ",新_業者企業食材.新単価開始日 AS 新新単価開始日"
    xSql = xSql & ",CASE 旧_業者企業食材.店舗旧単価適用区分 "
    xSql = xSql & " WHEN 0 THEN ROUND(旧_業者企業食材.本部旧売価*(1+旧_業者企業食材.店舗旧売価/100)*100,0)/100"
    xSql = xSql & " WHEN 1 THEN 旧_業者企業食材.店舗旧売価+旧_業者企業食材.本部旧売価"
    xSql = xSql & " ELSE 旧_業者企業食材.店舗旧売価"
    xSql = xSql & " END AS 店舗旧売価 "
    xSql = xSql & ",CASE 旧_業者企業食材.店舗新単価適用区分 "
    xSql = xSql & " WHEN 0 THEN ROUND(旧_業者企業食材.本部新売価*(1+旧_業者企業食材.店舗新売価/100)*100,0)/100"
    xSql = xSql & " WHEN 1 THEN 旧_業者企業食材.店舗新売価+旧_業者企業食材.本部新売価"
    xSql = xSql & " ELSE 旧_業者企業食材.店舗新売価"
    xSql = xSql & " END AS 店舗新売価 "
    xSql = xSql & ",CASE 新_業者企業食材.店舗旧単価適用区分 "
    xSql = xSql & " WHEN 0 THEN ROUND(新_業者企業食材.本部旧売価*(1+新_業者企業食材.店舗旧売価/100)*100,0)/100"
    xSql = xSql & " WHEN 1 THEN 新_業者企業食材.店舗旧売価+新_業者企業食材.本部旧売価"
    xSql = xSql & " ELSE 新_業者企業食材.店舗旧売価"
    xSql = xSql & " END AS 新店舗旧売価 "
    xSql = xSql & ",CASE 新_業者企業食材.店舗新単価適用区分 "
    xSql = xSql & " WHEN 0 THEN ROUND(新_業者企業食材.本部新売価*(1+新_業者企業食材.店舗新売価/100)*100,0)/100"
    xSql = xSql & " WHEN 1 THEN 新_業者企業食材.店舗新売価+新_業者企業食材.本部新売価"
    xSql = xSql & " ELSE 新_業者企業食材.店舗新売価"
    xSql = xSql & " END AS 新店舗新売価 "
    xSql = xSql & ",VM_企業食材WK.消費税区分"
    xSql = xSql & ",VM_企業食材WK.消費税率区分 "
    xSql = xSql & " FROM [M_業者企業食材] AS 新_業者企業食材 WITH(NOLOCK)"
    xSql = xSql & " RIGHT JOIN [M_業者企業食材] AS 旧_業者企業食材 WITH(NOLOCK)"
    xSql = xSql & " RIGHT JOIN"
    xSql = xSql & "(SELECT "
    xSql = xSql & " M_企業食材.企業CD"
    xSql = xSql & ",M_企業食材.企業食材CD"
    xSql = xSql & ",M_企業食材.半製品区分"
    xSql = xSql & ",M_企業食材.新仕入先開始日"
    xSql = xSql & ",M_企業食材.旧食材ID"
    xSql = xSql & ",M_企業食材.新食材ID"
    xSql = xSql & ",CASE WHEN M_業者企業食材.新消費税区分開始日 <> '9999/99/99' THEN case when M_業者企業食材.新消費税区分開始日 <= ?"
    Call rParameterList.AddVarchar(apstrTargetDate, 10)	'開始日
    xSql = xSql & " THEN M_業者企業食材.新消費税区分 ELSE M_業者企業食材.消費税区分 END ELSE M_業者企業食材.消費税区分 END AS 消費税区分 "
    xSql = xSql & ",M_業者企業食材.消費税率区分"
    xSql = xSql & " FROM [M_企業食材] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [M_業者企業食材] WITH(NOLOCK)"
    xSql = xSql & " ON [M_企業食材].企業CD = [M_業者企業食材].企業CD"
    xSql = xSql & " AND CASE WHEN 新仕入先開始日 <= ? THEN [M_企業食材].新食材ID ELSE [M_企業食材].旧食材ID END = [M_業者企業食材].食材ID"
    xSql = xSql & " AND [M_企業食材].企業食材CD = [M_業者企業食材].企業食材CD"
    Call rParameterList.AddVarchar(vstrTargetDate, 10)   '新仕入先開始日
    xSql = xSql & ") AS VM_企業食材WK"
    xSql = xSql & " ON 旧_業者企業食材.食材ID = VM_企業食材WK.旧食材ID "
    xSql = xSql & " AND 旧_業者企業食材.企業CD = VM_企業食材WK.企業CD"
    xSql = xSql & " ON 新_業者企業食材.食材ID = VM_企業食材WK.新食材ID "
    xSql = xSql & " AND 新_業者企業食材.企業CD = VM_企業食材WK.企業CD"
    xSql = xSql & " WHERE"
    xSql = xSql & " ((旧_業者企業食材.業者食材CD IS NOT NULL AND 旧_業者企業食材.業者食材CD <> '')"
    xSql = xSql & " AND (旧_業者企業食材.業者食材名称 IS NOT NULL AND 旧_業者企業食材.業者食材名称 <> ''))"
    xSql = xSql & " OR ((新_業者企業食材.業者食材CD IS NOT NULL AND 新_業者企業食材.業者食材CD <> '') "
    xSql = xSql & " AND (新_業者企業食材.業者食材名称 IS NOT NULL AND 新_業者企業食材.業者食材名称 <> ''))"
    
    afGetSQLQueryOfKigyoShokuzaiWK = xSql
    
End Function

Function afGetZeihyojiHanseihinTanka(ByRef apstrTanka)
'************************************************************************
'*  関数名      : Function afGetZeihyojiHanseihinTanka
'*  機能概要    : 単価 税込/税抜計算(半製品食材)
'*  引数        : ByRef apstrTanka:単価
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
    Dim xSql
    Dim xDBResult
    Dim xParameterList
    Dim xTable
    Dim xStartDate
    
    Set xParameterList = New ParameterList

    afGetZeihyojiHanseihinTanka = False

    If aplngTenpoCd > 0 Or aplngGyotaiCd > 0 Then
        If aplngTenpoCd = 0 Then
            '■ 業態メニュー
            xTable = "業者企業食材"
        Else
            '■ 店舗メニュー
            xTable = "店舗使用食材一覧"
        End If
    Else
        '■ 半製品
        xTable = "業者企業食材"
    End If

    'SQL文
    xSql = xSql & "SELECT"
    xSql = xSql & " CASE WHEN ? = 2 AND " & xTable & ".消費税区分 = 1"
    Call xParameterList.AddNumeric(apintZeiHyojiKbn, 1, 0)	'税表示区分
    xSql = xSql & "      THEN ROUND(" & apstrTanka & " * 100 / (100 + (CASE WHEN " & xTable & ".消費税率区分 = 0 THEN M_ｺﾝﾄﾛｰﾙ_税率.軽減税率 ELSE M_ｺﾝﾄﾛｰﾙ_税率.消費税率 END)), 2)"
    xSql = xSql & "      WHEN ? = 1 AND " & xTable & ".消費税区分 = 0"
    Call xParameterList.AddNumeric(apintZeiHyojiKbn, 1, 0)	'税表示区分
    xSql = xSql & "      THEN ROUND(" & apstrTanka & " * (100 + (CASE WHEN " & xTable & ".消費税率区分 = 0 THEN M_ｺﾝﾄﾛｰﾙ_税率.軽減税率 ELSE M_ｺﾝﾄﾛｰﾙ_税率.消費税率 END)) / 100, 2)"
    xSql = xSql & "      ELSE " & apstrTanka & ""
    xSql = xSql & " END AS 単価"
    If aplngNewOldKbn = 2 Then
        xStartDate = "'" & apstrNewReserveDay & "'"
    Else
        xStartDate = "CAST(GETDATE() as date)"
    End If
	xSql = xSql & " FROM (SELECT CASE WHEN " & xStartDate & " >= M_ｺﾝﾄﾛｰﾙ.新消費税開始日"
	xSql = xSql & "                   THEN M_ｺﾝﾄﾛｰﾙ.新軽減税率"
	xSql = xSql & "                   ELSE M_ｺﾝﾄﾛｰﾙ.旧軽減税率"
	xSql = xSql & "              END AS 軽減税率,"
	xSql = xSql & "              CASE WHEN " & xStartDate & " >= M_ｺﾝﾄﾛｰﾙ.新消費税開始日"
	xSql = xSql & "                   THEN M_ｺﾝﾄﾛｰﾙ.新消費税率"
	xSql = xSql & "                   ELSE M_ｺﾝﾄﾛｰﾙ.旧消費税率"
	xSql = xSql & "              END AS 消費税率"
	xSql = xSql & "              FROM M_ｺﾝﾄﾛｰﾙ) AS M_ｺﾝﾄﾛｰﾙ_税率,"
    xSql = xSql & "M_企業食材"
    If aplngTenpoCd > 0 Or aplngGyotaiCd > 0 Then
        If aplngTenpoCd = 0 Then
            '■ 業態メニュー
            xSql = xSql & " LEFT JOIN ( "
            xSql = xSql & "	     SELECT 食材ID, 企業CD, 消費税率区分"
            xSql = xSql & "            ,CASE WHEN 新消費税区分開始日 <> '9999/99/99' THEN case when 新消費税区分開始日 <= ?"
            Call xParameterList.AddVarchar(apstrTargetDate, 10)	'開始日
            xSql = xSql & "             THEN 新消費税区分 ELSE 消費税区分 END ELSE 消費税区分 END AS 消費税区分 "
            xSql = xSql & "	FROM M_業者企業食材) AS 業者企業食材"
            xSql = xSql & " ON 業者企業食材.企業CD = M_企業食材.企業CD "
            xSql = xSql & " AND 業者企業食材.食材ID = (CASE WHEN 新仕入先開始日 >= ? THEN 旧食材ID ELSE 新食材ID END) "
            Call xParameterList.AddVarchar(apstrTargetDate, 10)  '開始日
            xSql = xSql & " LEFT JOIN M_業態 "
            xSql = xSql & " ON M_業態.企業CD = M_企業食材.企業CD "
        Else
            '■ 店舗メニュー
            xSql = xSql & " LEFT JOIN ("
            xSql = xSql & "	     SELECT 企業CD, 店舗CD, 企業食材CD, 半製品区分, 開始日, 終了日, 消費税率区分"
            xSql = xSql & "            ,CASE WHEN 新消費税区分開始日 <> '9999/99/99' THEN case when 新消費税区分開始日 <= ?"
            Call xParameterList.AddVarchar(apstrTargetDate, 10)	'開始日
            xSql = xSql & "             THEN 新消費税区分 ELSE 消費税区分 END ELSE 消費税区分 END AS 消費税区分 "
            xSql = xSql & "	VM_店舗使用食材一覧 WITH(NOLOCK)) AS 店舗使用食材一覧"
            xSql = xSql & " ON  店舗使用食材一覧.[企業CD] = M_企業食材.企業CD"
            xSql = xSql & " AND 店舗使用食材一覧.[店舗CD] = ?"
            xSql = xSql & " AND 店舗使用食材一覧.[企業食材CD] = ?"
            xSql = xSql & " AND 店舗使用食材一覧.[半製品区分] = 0"
            xSql = xSql & " AND 店舗使用食材一覧.[開始日] <= ?"
            xSql = xSql & " AND 店舗使用食材一覧.[終了日] > ?"
            Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)    '店舗CD, numeric(4, 0)
            Call xParameterList.AddVarchar(apstrSyokuzaiCd, 13)   '企業食材CD, varchar(13)
            Call xParameterList.AddVarchar(apstrTargetDate, 10)   '開始日
            Call xParameterList.AddVarchar(apstrTargetDate, 10)   '終了日
        End If
    Else
        '■ 半製品
        xSql = xSql & " LEFT JOIN ( "
        xSql = xSql & "	     SELECT 食材ID, 企業CD, 消費税率区分"
        xSql = xSql & "            ,CASE WHEN 新消費税区分開始日 <> '9999/99/99' THEN case when 新消費税区分開始日 <= ?"
        Call xParameterList.AddVarchar(apstrTargetDate, 10)	'開始日
        xSql = xSql & "             THEN 新消費税区分 ELSE 消費税区分 END ELSE 消費税区分 END AS 消費税区分 "
        xSql = xSql & "	FROM M_業者企業食材) AS 業者企業食材"
        xSql = xSql & " ON 業者企業食材.企業CD = M_企業食材.企業CD "
        xSql = xSql & " AND 業者企業食材.食材ID = (CASE WHEN 新仕入先開始日 >= ? THEN 旧食材ID ELSE 新食材ID END) "
        Call xParameterList.AddVarchar(apstrTargetDate, 10)  '開始日
        xSql = xSql & " LEFT JOIN M_業態 "
        xSql = xSql & " ON M_業態.企業CD = M_企業食材.企業CD "
    End If

    xSql = xSql & " WHERE M_企業食材.企業CD = ?"
    xSql = xSql & " AND M_企業食材.企業食材CD = ?"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddVarchar(apstrSyokuzaiCd, 13)     '企業食材CD, varchar(13)
    
    If aplngTenpoCd > 0 Or aplngGyotaiCd > 0 Then
        If aplngTenpoCd = 0 Then
            '■ 業態メニュー
            xSql = xSql & " AND M_業態.業態CD = ?"
            Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)   '業態CD, numeric(4, 0)
        Else
            '■ 店舗メニュー
        End If
    Else
        '■ 半製品
        xSql = xSql & " AND M_業態.業態CD = ?"
        Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)   '業態CD, numeric(4, 0)
    End If
    

    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetZeihyojiHanseihinTanka(tmf310RecipeLayer_shokuzai_updateTanka_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '単価取得
        apstrTanka = xDBResult.FirstData
    Case Else
        'SQL_DATA_NONE, SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetZeihyojiHanseihinTanka = True

end function

function afGetBaikaSQL(xParameterList)
'************************************************************************
'*	ファイル名	: Sub afGetBaikaSQL
'*	版数		: 001
'*	機能概要	: 売価情報SQL(企業食材)
'*	備考		: 
'*  更新履歴    : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************

Dim xSql

    'SQL文	
	xSql = "  "
    xSql = xSql & " ISNULL("
    xSql = xSql & "(CASE WHEN 企業食材WK.[新仕入先開始日] < '9999/99/99' AND 企業食材WK.[新仕入先開始日] <= ?"
    xSql = xSql & " THEN (CASE WHEN 企業食材WK.[新新単価開始日] < '9999/99/99' AND 企業食材WK.[新新単価開始日] <= ? THEN 企業食材WK.[新店舗新売価] ELSE 企業食材WK.[新店舗旧売価] END)"
    xSql = xSql & " ELSE (CASE WHEN 企業食材WK.[新単価開始日] < '9999/99/99' AND 企業食材WK.[新単価開始日] <= ? THEN 企業食材WK.[店舗新売価] ELSE 企業食材WK.[店舗旧売価] END)"
    xSql = xSql & " END"
    Call xParameterList.AddVarchar(apstrTargetDate, 10)   '新仕入先開始日
    Call xParameterList.AddVarchar(apstrTargetDate, 10)   '新新単価開始日
    Call xParameterList.AddVarchar(apstrTargetDate, 10)   '新単価開始日
    xSql = xSql & " * "
    xSql = xSql & "(CASE WHEN(CASE WHEN [M_企業食材].[配送区分] = 1 THEN IsNull([M_配送店舗設定].[配送部門CD], 0) ELSE [M_企業食材].[配送部門CD] END) = 0"
    xSql = xSql & " THEN 1"
    xSql = xSql & " ELSE"
    xSql = xSql & "   CASE WHEN [M_企業食材].[新振替単価開始日] <= ?"
    xSql = xSql & "   THEN"
    xSql = xSql & "     CASE [M_企業食材].[新振替単価適用区分]"
    xSql = xSql & "     WHEN 0 THEN ((100 + [M_企業食材].[新振替単価]) / 100)"
    xSql = xSql & "     WHEN 1 THEN 1"
    xSql = xSql & "     WHEN 2 THEN 0"
    xSql = xSql & "     END"
    xSql = xSql & "   ELSE"
    xSql = xSql & "     CASE [M_企業食材].[振替単価適用区分]"
    xSql = xSql & "     WHEN 0 THEN ((100 + [M_企業食材].[振替単価]) / 100)"
    xSql = xSql & "     WHEN 1 THEN 1"
    xSql = xSql & "     WHEN 2 THEN 0"
    xSql = xSql & "     END"
    xSql = xSql & "   END"
    xSql = xSql & " END)"
    Call xParameterList.AddVarchar(apstrTargetDate, 10)   '新振替単価開始日
    xSql = xSql & " + "
    xSql = xSql & "(CASE WHEN(CASE WHEN [M_企業食材].[配送区分] = 1 THEN IsNull([M_配送店舗設定].[配送部門CD], 0) ELSE [M_企業食材].[配送部門CD] END) = 0"
    xSql = xSql & " THEN 0"
    xSql = xSql & " ELSE"
    xSql = xSql & "   CASE WHEN [M_企業食材].[新振替単価開始日] <= ?"
    xSql = xSql & "   THEN"
    xSql = xSql & "     CASE [M_企業食材].[新振替単価適用区分]"
    xSql = xSql & "     WHEN 0 THEN 0"
    xSql = xSql & "     WHEN 1 THEN [M_企業食材].[新振替単価]"
    xSql = xSql & "     WHEN 2 THEN [M_企業食材].[新振替単価]"
    xSql = xSql & "     END"
    xSql = xSql & "   ELSE"
    xSql = xSql & "     CASE [M_企業食材].[振替単価適用区分]"
    xSql = xSql & "     WHEN 0 THEN 0"
    xSql = xSql & "     WHEN 1 THEN [M_企業食材].[振替単価]"
    xSql = xSql & "     WHEN 2 THEN [M_企業食材].[振替単価]"
    xSql = xSql & "     END"
    xSql = xSql & "   END"
    xSql = xSql & " END)"
    Call xParameterList.AddVarchar(apstrTargetDate, 10)   '新振替単価開始日
    xSql = xSql & ") / NULLIF([M_企業食材].[調理倍率], 0), 0)"

    afGetBaikaSQL = xSql

end function

%>
