<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tsr110/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_meisai.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
'*                Rev 24.8.27 V2A9-991 食材別推移表のCSV出力対応 by 高柳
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
    agstrLogName                = apRequestDataMap.GetStr("strLogName")

    aplngFcMode                 = apRequestDataMap.GetLng("idSelect_Common_Mode", 0)
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    aplngDefault_ShoriMode      = apRequestDataMap.GetStr("intShoriMode")
    
    If apstrSourceId = "" Then
        apdateShiireDateFrom    = apRequestDataMap.GetStr("dateShiireDateFrom_Y") & "/" & apRequestDataMap.GetStr("dateShiireDateFrom_M")
        apdateShiireDateTo      = apRequestDataMap.GetStr("dateShiireDateTo_Y") & "/" & apRequestDataMap.GetStr("dateShiireDateTo_M")
        aplngMonthCnt           = DateDiff("m",apdateShiireDateFrom,apdateShiireDateTo) + 1
    Else
        apdateShiireDateFrom    = apRequestDataMap.GetStr("hiddateShiireDateFrom")
        apdateShiireDateTo      = apRequestDataMap.GetStr("hiddateShiireDateTo")
        aplngMonthCnt           = apRequestDataMap.GetLng("hidLngMonthCnt", 0)
    End If
    aplngSyutsuryokuTanni       = apRequestDataMap.GetLng("lngSyutsuryokuTanni",P_CON_SYUTSURYOKU_CHIKUBETSU)
    aplngMeisaiTanni            = apRequestDataMap.GetLng("hidMeisaiTanni",apRequestDataMap.GetLng("lngMeisaiTanni",P_CON_MEISAI_TENPO))
    aplngChikuKei               = apRequestDataMap.GetLng("lngChikuKei",P_CON_CHIKUKEI_ARI)
    aplngSouGoukei              = apRequestDataMap.GetLng("lngSouGoukei",P_CON_SOUGOUKEI_ARI)
    apblnJisseki_Kingaku        = (apRequestDataMap.GetLng("hidblnJisseki_Kingaku",apRequestDataMap.GetLng("blnIsCheck_JissekiSyubetsuKingaku",1))=1)
    apblnJisseki_Suryo          = (apRequestDataMap.GetLng("hidblnJisseki_Suryo",apRequestDataMap.GetLng("blnIsCheck_JissekiSyubetsuSuryo",1))=1)
    apblnJisseki_HeikinTanka    = (apRequestDataMap.GetLng("hidblnJisseki_HeikinTanka",apRequestDataMap.GetLng("blnIsCheck_JissekiSyubetsuHeikinTanka",1))=1)
    aplngKigyoCode              = apRequestDataMap.GetLng("lngKigyo", 0)
    aplngShiiresakiCode         = apRequestDataMap.GetLng("lngShiiresaki", 0)
    apstrShiiresakiName         = cfNulltodefault(apRequestDataMap.GetStr("hidShiiresakiName"),apRequestDataMap.GetStr("strShiiresakiName"))
    apstrTenpoCodeCsv           = cfNulltodefault(apRequestDataMap.GetStr("arrMultiTenpo"),aplngLogonTenpoCd)
    apstrDaiBunruiCodeCsv       = cfNulltodefault(apRequestDataMap.GetStr("hidMultiDaiBunrui"),apRequestDataMap.GetStr("arrMultiDaiBunrui"))
    apstrDaiBunruiNameCsv       = cfNulltodefault(apRequestDataMap.GetStr("hidMultiDaiBunruiName"),apRequestDataMap.GetStr("arrMultiDaiBunruiName"))
    apstrShokuzaiCodeFrom       = apRequestDataMap.GetStr("strShokuzaiCodeFrom")
    apstrShokuzaiCodeTo         = apRequestDataMap.GetStr("strShokuzaiCodeTo")
    apstrShokuzaiCode           = apRequestDataMap.GetStr("strShokuzaiCode")
    aplngShokuzaiCodeMethod     = apRequestDataMap.GetLng("lngShokuzaiCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
    apstrShokuzaiName           = apRequestDataMap.GetStr("strShokuzaiName")
    aplngKouseihi               = apRequestDataMap.GetLng("hidlngKouseihi", apRequestDataMap.GetLng("lngKouseihi", P_CON_KOUSEIHI_TENPO_TANNI))
    aplngHyojijun               = apRequestDataMap.GetLng("hidHyojijun", apRequestDataMap.GetLng("lngHyojijun",P_CON_HYOJIJUN_SHOKUZAI_CODE))
    apblnHyojiTanka_Honbu       = apRequestDataMap.GetLng("hidblnHyojiTanka_Honbu",apRequestDataMap.GetLng("blnIsCheck_HyojiTankaHonbu",1))
    apblnHyojiTanka_Tenpo       = apRequestDataMap.GetLng("hidblnHyojiTanka_Tenpo",apRequestDataMap.GetLng("blnIsCheck_HyojiTankaTenpo",1))
    apblnHyojiTanka_Flag        = apRequestDataMap.GetStr("hidblnHyojiTanka_Flag")
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    apstrMeisaiSelect_TenpoKeyCode = cfNulltodefault(apRequestDataMap.GetStr("strTenpoCd_Meisai"),"")
    apstrMeisaiSelect_BumonCode    = cfNulltodefault(apRequestDataMap.GetStr("strBumonCd_Meisai"),"")

    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    If apstrSourceId = "" Then
        Call csCollectOperationLog("検索実行")
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        If apstrSourceId = "" Then
            '操作監視履歴作成処理（開始）
            Call cfSrchWriteLog_Param(apstrWorkCreateDate)
        End If

        'メイン処理呼び出し
        Call asAjaxMain()
        
        If apstrSourceId = "" Then
            '操作監視履歴作成処理（終了）
            Call cfSrchWriteEndLog_Param(apstrWorkCreateDate)
        End If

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

    '処理モードがダウンロードの時
    If CInt(aplngDefault_ShoriMode) = P_CON_SHORI_MODE_DOWNLOAD Then
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_NG
        Response.Write("err")
    Case G_CON_RESULT_CODE_NO_DATA
        Response.Write("data_none")
    Case G_CON_RESULT_CODE_SUCCESSFUL
        Call asCreateJavascript_Download()
    End Select
    Response.End
    End If

    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_MeisaiSearch()
    Else
        Call asCreateHtml_MeisaiSearch_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
'************************************************************************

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

    End If

    '--------------------------------------------------------
    ' 明細上部の店舗セレクトセット用データを取得
    '--------------------------------------------------------
    If Not afGetTenpoSelectDataList() Then
        Exit Sub
    End If

    '--------------------------------------------------------
    ' 明細上部の部門セレクトセット用データを取得
    '--------------------------------------------------------
    If Not afGetBumonSelectDataList() Then
        Exit Sub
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

Function afGetTenpoSelectDataList()
'************************************************************************
'*  関数名      : Function afGetTenpoSelectDataList
'*  機能概要    : 明細上部の店舗セレクトセット用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetTenpoSelectDataList = False
    
    Set xParameterList = New ParameterList

    'SQL文(明細上部店舗リスト取得)
    xSql = ""
    xSql = xSql & "SELECT DISTINCT "
    xSql = xSql & "  RIGHT ('0000000' + CONVERT(varchar, SVS_食材別仕入高推移_2016.[企業CD]), 8) + "
    xSql = xSql & "  RIGHT (   '0000' + CONVERT(varchar, SVS_食材別仕入高推移_2016.[地区CD]), 5) + "
    xSql = xSql & "  RIGHT (   '0000' + CONVERT(varchar, SVS_食材別仕入高推移_2016.[店舗CD]), 5) AS [KeyCode] "
    xSql = xSql & "  , CASE WHEN SVS_食材別仕入高推移_2016.[店舗CD] <> 99999 "
    xSql = xSql & "         THEN SVS_食材別仕入高推移_2016.[店舗名] "
    xSql = xSql & "         ELSE CASE WHEN SVS_食材別仕入高推移_2016.[地区CD] <> 99999 "
    xSql = xSql & "                   THEN SVS_食材別仕入高推移_2016.[地区名] + '計' "
    xSql = xSql & "                   ELSE ? + [地区名] + ? "
    Call xParameterList.AddVarchar(P_CON_STR_STAR, 2)   '★マーク, varchar(2)
    Call xParameterList.AddVarchar(P_CON_STR_STAR, 2)   '★マーク, varchar(2)
    xSql = xSql & "         END "
    xSql = xSql & "    END AS [KeyName] "
    xSql = xSql & " FROM SVS_食材別仕入高推移_2016 "
    xSql = xSql & " WHERE SVS_食材別仕入高推移_2016.[SESSIONID] = ?"
    xSql = xSql & "   AND SVS_食材別仕入高推移_2016.[作成日時] = ? "
    xSql = xSql & "   AND SVS_食材別仕入高推移_2016.[ｻｰﾊﾞｰ名] = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)   'ｻｰﾊﾞｰ名, varchar(20)
    xSql = xSql & " ORDER BY "
    xSql = xSql & "  RIGHT ('0000000' + CONVERT(varchar, SVS_食材別仕入高推移_2016.[企業CD]), 8) + "
    xSql = xSql & "  RIGHT (   '0000' + CONVERT(varchar, SVS_食材別仕入高推移_2016.[地区CD]), 5) + "
    xSql = xSql & "  RIGHT (   '0000' + CONVERT(varchar, SVS_食材別仕入高推移_2016.[店舗CD]), 5)"

    Set apTenpoListMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetTenpoSelectDataList(kensakuLoad_meisai.asp)")
    Select Case apTenpoListMeisaiDBResult.Code
    Case SQL_SUCCESS
        If apstrSourceId = "" Then
            apstrMeisaiSelect_TenpoKeyCode = apTenpoListMeisaiDBResult.FirstData
        End If
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apTenpoListMeisaiDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    afGetTenpoSelectDataList = True

End Function

Function afGetBumonSelectDataList()
'************************************************************************
'*  関数名      : Function afGetBumonSelectDataList
'*  機能概要    : 明細上部の部門セレクトセット用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetBumonSelectDataList = False

    If apTenpoListMeisaiDBResult.RecordCnt = 0 Then
        afGetBumonSelectDataList = True
        Exit Function
    End If
    
    Set xParameterList = New ParameterList

    'SQL文(明細上部部門リスト取得)
    xSql = ""
    xSql = xSql & "SELECT DISTINCT "
    xSql = xSql & "    [部門CD] AS [KeyCode] "
    xSql = xSql & "  , CASE WHEN [部門CD] = 0  "
    xSql = xSql & "         THEN '部門無し' "
    xSql = xSql & "         ELSE CASE WHEN [部門CD] <> 99999 "
    xSql = xSql & "                   THEN [部門名] "
    xSql = xSql & "                   ELSE [店舗名] + '計' "
    xSql = xSql & "              END "
    xSql = xSql & "         END AS [KeyName] "
    xSql = xSql & " FROM SVS_食材別仕入高推移_2016 "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & "   AND [作成日時] = ? "
    xSql = xSql & "   AND [ｻｰﾊﾞｰ名] = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)   'ｻｰﾊﾞｰ名, varchar(20)
    If apstrMeisaiSelect_TenpoKeyCode <> "" Then
        xSql = xSql & "   AND [企業CD] = ? "
        Call xParameterList.AddNumeric(MID(apstrMeisaiSelect_TenpoKeyCode, 1,8), 8,0) '企業CD, numeric(8,0)
        xSql = xSql & "   AND [地区CD] = ? "
        Call xParameterList.AddNumeric(MID(apstrMeisaiSelect_TenpoKeyCode, 9,5), 5,0) '地区CD, numeric(5,0)
        xSql = xSql & "   AND [店舗CD] = ? "
        Call xParameterList.AddNumeric(MID(apstrMeisaiSelect_TenpoKeyCode,14,5), 5,0) '店舗CD, numeric(5,0)
    End If
    xSql = xSql & "   AND [店舗CD] <> 99999 "
    xSql = xSql & " ORDER BY 部門CD "

    Set apBumonListMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetBumonSelectDataList(kensakuLoad_meisai.asp)")
    Select Case apBumonListMeisaiDBResult.Code
    Case SQL_SUCCESS
        '部門CDが引き継がれていない場合（初期時、または店舗セレクトの値が変わった時）
        If apstrMeisaiSelect_BumonCode = "" Then
            If apstrSourceId = "imgPrevData" Then
                '前のデータ押下-->部門セレクト初期値:セレクトの最後の値
                apstrMeisaiSelect_BumonCode = apBumonListMeisaiDBResult.RecordTbl(P_CON_COL_MEISAI_BUMON_CODE,apBumonListMeisaiDBResult.RecordCnt-1)
            Else
                'それ以外の押下-->部門セレクト初期値:セレクトの最初の値
                apstrMeisaiSelect_BumonCode = apBumonListMeisaiDBResult.RecordTbl(P_CON_COL_MEISAI_BUMON_CODE,0)
            End If
        End If
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apBumonListMeisaiDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    afGetBumonSelectDataList = True

End Function

Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
'*                Rev 24.8.27 V2A9-991 食材別推移表のCSV出力対応 by 高柳
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetWorkDataList = False
    
    Set xParameterList = New ParameterList

    'SQL文(件数取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " COUNT(*) AS 件数"
    xSql = xSql & " FROM [SVS_食材別仕入高推移_2016] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & "   AND [作成日時] = ? "
    xSql = xSql & "   AND [ｻｰﾊﾞｰ名] = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)   'ｻｰﾊﾞｰ名, varchar(20)
    If apstrMeisaiSelect_TenpoKeyCode <> "" Then
        xSql = xSql & "   AND [企業CD] = ? "
        Call xParameterList.AddNumeric(MID(apstrMeisaiSelect_TenpoKeyCode, 1,8), 8,0) '企業CD, numeric(8,0)
        xSql = xSql & "   AND [地区CD] = ? "
        Call xParameterList.AddNumeric(MID(apstrMeisaiSelect_TenpoKeyCode, 9,5), 5,0) '地区CD, numeric(5,0)
        xSql = xSql & "   AND [店舗CD] = ? "
        Call xParameterList.AddNumeric(MID(apstrMeisaiSelect_TenpoKeyCode,14,5), 5,0) '店舗CD, numeric(5,0)
    End If
    If apstrMeisaiSelect_BumonCode <> "" Then
        xSql = xSql & "   AND [部門CD] = ? "
        Call xParameterList.AddNumeric(apstrMeisaiSelect_BumonCode, 5,0) '部門CD, numeric(5,0)
    End If
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")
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
    xSql = xSql & "SELECT "
    xSql = xSql & "    [企業CD] "         '0
    xSql = xSql & "  , [企業名称] "
    xSql = xSql & "  , [企業CDL] "
    xSql = xSql & "  , [企業名称L] "
    xSql = xSql & "  , [地区CD] "
    xSql = xSql & "  , [地区名] "
    xSql = xSql & "  , [店舗CD] "
    xSql = xSql & "  , [店舗名] "
    xSql = xSql & "  , [企業名称R] "
    xSql = xSql & "  , [部門CD] "
    xSql = xSql & "  , [部門名] "       '10
    xSql = xSql & "  , [大分類CD] "
    xSql = xSql & "  , [中分類CD] "
    xSql = xSql & "  , [食材CD] "
    xSql = xSql & "  , [食材名称] "
    xSql = xSql & "  , [構成比母数金額] "
    xSql = xSql & "  , [店舗構成比母数金額] "
    xSql = xSql & "  , [本部構成比母数金額] "
    xSql = xSql & "  , [月01計金額] "
    xSql = xSql & "  , [月02計金額] "
    xSql = xSql & "  , [月03計金額] "     '20
    xSql = xSql & "  , [月04計金額] "
    xSql = xSql & "  , [月05計金額] "
    xSql = xSql & "  , [月06計金額] "
    xSql = xSql & "  , [月07計金額] "
    xSql = xSql & "  , [月08計金額] "
    xSql = xSql & "  , [月09計金額] "
    xSql = xSql & "  , [月10計金額] "
    xSql = xSql & "  , [月11計金額] "
    xSql = xSql & "  , [月12計金額] "
    xSql = xSql & "  , [月13計金額] "     '30
    xSql = xSql & "  , [月01計店舗金額] "
    xSql = xSql & "  , [月02計店舗金額] "
    xSql = xSql & "  , [月03計店舗金額] "
    xSql = xSql & "  , [月04計店舗金額] "
    xSql = xSql & "  , [月05計店舗金額] "     
    xSql = xSql & "  , [月06計店舗金額] "
    xSql = xSql & "  , [月07計店舗金額] "
    xSql = xSql & "  , [月08計店舗金額] "
    xSql = xSql & "  , [月09計店舗金額] "
    xSql = xSql & "  , [月10計店舗金額] " '40
    xSql = xSql & "  , [月11計店舗金額] "
    xSql = xSql & "  , [月12計店舗金額] "
    xSql = xSql & "  , [月13計店舗金額] "
    xSql = xSql & "  , [月01計本部金額] "
    xSql = xSql & "  , [月02計本部金額] "
    xSql = xSql & "  , [月03計本部金額] "
    xSql = xSql & "  , [月04計本部金額] "
    xSql = xSql & "  , [月05計本部金額] "
    xSql = xSql & "  , [月06計本部金額] "
    xSql = xSql & "  , [月07計本部金額] " '50
    xSql = xSql & "  , [月08計本部金額] "
    xSql = xSql & "  , [月09計本部金額] "
    xSql = xSql & "  , [月10計本部金額] "
    xSql = xSql & "  , [月11計本部金額] "
    xSql = xSql & "  , [月12計本部金額] "
    xSql = xSql & "  , [月13計本部金額] "
    xSql = xSql & "  , [月01計数量] "
    xSql = xSql & "  , [月02計数量] "     
    xSql = xSql & "  , [月03計数量] "
    xSql = xSql & "  , [月04計数量] "     '60
    xSql = xSql & "  , [月05計数量] " 
    xSql = xSql & "  , [月06計数量] "
    xSql = xSql & "  , [月07計数量] "
    xSql = xSql & "  , [月08計数量] "
    xSql = xSql & "  , [月09計数量] "
    xSql = xSql & "  , [月10計数量] "
    xSql = xSql & "  , [月11計数量] "
    xSql = xSql & "  , [月12計数量] "     
    xSql = xSql & "  , [月13計数量] "
    xSql = xSql & "  , [月01計平均単価] "  '70
    xSql = xSql & "  , [月02計平均単価] "
    xSql = xSql & "  , [月03計平均単価] "
    xSql = xSql & "  , [月04計平均単価] "
    xSql = xSql & "  , [月05計平均単価] "
    xSql = xSql & "  , [月06計平均単価] "
    xSql = xSql & "  , [月07計平均単価] "
    xSql = xSql & "  , [月08計平均単価] "
    xSql = xSql & "  , [月09計平均単価] " 
    xSql = xSql & "  , [月10計平均単価] "
    xSql = xSql & "  , [月11計平均単価] "  '80
    xSql = xSql & "  , [月12計平均単価] "
    xSql = xSql & "  , [月13計平均単価] "
    xSql = xSql & "  , [月01計平均店舗単価] "
    xSql = xSql & "  , [月02計平均店舗単価] "
    xSql = xSql & "  , [月03計平均店舗単価] "
    xSql = xSql & "  , [月04計平均店舗単価] "
    xSql = xSql & "  , [月05計平均店舗単価] "
    xSql = xSql & "  , [月06計平均店舗単価] "
    xSql = xSql & "  , [月07計平均店舗単価] "
    xSql = xSql & "  , [月08計平均店舗単価] " '90
    xSql = xSql & "  , [月09計平均店舗単価] "
    xSql = xSql & "  , [月10計平均店舗単価] "
    xSql = xSql & "  , [月11計平均店舗単価] "
    xSql = xSql & "  , [月12計平均店舗単価] "
    xSql = xSql & "  , [月13計平均店舗単価] "
    xSql = xSql & "  , [月01計平均本部単価] "
    xSql = xSql & "  , [月02計平均本部単価] "
    xSql = xSql & "  , [月03計平均本部単価] "
    xSql = xSql & "  , [月04計平均本部単価] "
    xSql = xSql & "  , [月05計平均本部単価] " '100
    xSql = xSql & "  , [月06計平均本部単価] "
    xSql = xSql & "  , [月07計平均本部単価] " 
    xSql = xSql & "  , [月08計平均本部単価] "
    xSql = xSql & "  , [月09計平均本部単価] "
    xSql = xSql & "  , [月10計平均本部単価] "
    xSql = xSql & "  , [月11計平均本部単価] "
    xSql = xSql & "  , [月12計平均本部単価] "
    xSql = xSql & "  , [月13計平均本部単価] "
    xSql = xSql & "  , ROUND([構成比],2) AS 構成比 "
    xSql = xSql & "  , ROUND([店舗構成比],2) AS 店舗構成比 " '110
    xSql = xSql & "  , ROUND([本部構成比],2) AS 本部構成比 "
    xSql = xSql & "  , [月01] "
    xSql = xSql & "  , [月02] "
    xSql = xSql & "  , [月03] "
    xSql = xSql & "  , [月04] "
    xSql = xSql & "  , [月05] "           
    xSql = xSql & "  , [月06] "
    xSql = xSql & "  , [月07] "
    xSql = xSql & "  , [月08] "
    xSql = xSql & "  , [月09] "               '120
    xSql = xSql & "  , [月10] "
    xSql = xSql & "  , [月11] "
    xSql = xSql & "  , [月12] "
    xSql = xSql & "  , [月13] "
    xSql = xSql & "  , [単価] "
    xSql = xSql & "  , [種別名称] "       
    xSql = xSql & "  , [明細名称] "
    xSql = xSql & "  , [合計金額] "
    xSql = xSql & "  , [合計店舗金額] "
    xSql = xSql & "  , [合計本部金額] "       '130
    xSql = xSql & "  , [合計数量] "
    xSql = xSql & "  , [単位] "
    xSql = xSql & "  , [規格] "
    xSql = xSql & " FROM [SVS_食材別仕入高推移_2016] "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & "   AND [作成日時] = ? "
    xSql = xSql & "   AND [ｻｰﾊﾞｰ名] = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)   'ｻｰﾊﾞｰ名, varchar(20)
    
    If apstrMeisaiSelect_TenpoKeyCode <> "" Then
        xSql = xSql & "   AND [企業CD] = ? "
        Call xParameterList.AddNumeric(MID(apstrMeisaiSelect_TenpoKeyCode, 1,8), 8,0) '企業CD, numeric(8,0)
        xSql = xSql & "   AND [地区CD] = ? "
        Call xParameterList.AddNumeric(MID(apstrMeisaiSelect_TenpoKeyCode, 9,5), 5,0) '地区CD, numeric(5,0)
        xSql = xSql & "   AND [店舗CD] = ? "
        Call xParameterList.AddNumeric(MID(apstrMeisaiSelect_TenpoKeyCode,14,5), 5,0) '店舗CD, numeric(5,0)
    End If
    If apstrMeisaiSelect_BumonCode <> "" Then
        xSql = xSql & "   AND [部門CD] = ? "
        Call xParameterList.AddNumeric(apstrMeisaiSelect_BumonCode, 5,0) '部門CD, numeric(5,0)
    End If

    xSql = xSql & "ORDER BY "
    xSql = xSql & "    [企業CD] "
    xSql = xSql & "  , [企業名称L] "
    xSql = xSql & "  , [地区CD] "
    xSql = xSql & "  , [店舗CD] "
    xSql = xSql & "  , [部門CD] "
    Select Case aplngHyojijun
    Case P_CON_HYOJIJUN_KINGAKU
        xSql = xSql & "  , [合計金額] DESC "
    Case P_CON_HYOJIJUN_SURYO
        xSql = xSql & "  , [合計数量] DESC "
    End Select
    xSql = xSql & "  , [大分類CD] "
    xSql = xSql & "  , [中分類CD] "
    xSql = xSql & "  , [食材CD] "
    
    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")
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


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
'*                Rev 24.8.27 V2A9-991 食材別推移表のCSV出力対応 by 高柳
'************************************************************************
%>
<div id="divResult_MeisaiSearch">
<div style="margin-top:5px;">
    <table>
        <tr>
            <td style="width:105px;">
	            <img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA%>" id="imgPrevData" class="img_button" onclick="asReDisplay_MeisaiSearch(this);" 
                    style="display:none;" alt="前のデータ" title="前のデータ">
            </td>
            <td style="width:105px;">
	            <img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA%>" id="imgNextData" class="img_button" onclick="asReDisplay_MeisaiSearch(this);"
                    style="display:none;" alt="次のデータ" title="次のデータ">
            </td>
        </tr>
    </table>
</div>
<div class="clearfix">
    <div class="divKensakuFrame left" style="width:800px;margin : 5px 0px 5px 0px;">
        <table>
        <tr style="height:22px;">
            <td width="100px">
                仕入日
            </td>
            <td>：</td>
            <td width="300px">
                <% cwStr(Year(apdateShiireDateFrom) & "年" & Month(apdateShiireDateFrom) & "月" _
                     & "  ～  " & Year(apdateShiireDateTo) & "年" & Month(apdateShiireDateTo) & "月") %>
            </td>
            <td width="100px">
                明細単位
            </td>
            <td>：</td>
            <td width="300px">
                <% Select Case aplngMeisaiTanni %>
                <% Case P_CON_MEISAI_TENPO %>
                    店舗
                <% Case P_CON_MEISAI_BUMON %>
                    部門
                <% Case P_CON_MEISAI_TENPOBUMON %>
                    店舗/部門
                <% Case Else %>
                    無し
                <% End Select %>
            </td>
        </tr>
        <% If aplngFcMode = G_CON_FC_MODE_SEE Or aplngFcMode = G_CON_FC_MODE_SER Then %>
        <tr style="height:22px;">
            <td>
                企業(<% cwStr(cfIIf(aplngFcMode = G_CON_FC_MODE_SEE,"R","E")) %>)
            </td>
            <td>：</td>
            <td colspan="3">
                <% cwStr(apMeisaiDBResult.RecordTbl(IDX_KIGYO_NAME, 0)) %>
            </td>
        </tr>
        <% End If %>
        <tr style="height:22px;">
            <td>
                仕入先名
            </td>
            <td>：</td>
            <td>
                <% cwStr(apstrShiiresakiName) %>
            </td>
            <td>
                食材大分類
            </td>
            <td>：</td>
            <td>
                <% cwStr(apstrDaiBunruiNameCsv) %><% cwStr(cfIIf(UBound(Split(apstrDaiBunruiCodeCsv,",")) > 0 AND LEFT(apstrDaiBunruiCodeCsv,1) <> "0","　他" & UBound(Split(apstrDaiBunruiCodeCsv,",")) & "件","")) %>
            </td>
        </tr>
        <tr>
            <% If Not apblnIsTenpo Then %>
            <td>
                店舗名
            </td>
            <td>：</td>
            <td style="padding:3px;">
                <% If apTenpoListMeisaiDBResult.RecordCnt > 1 Then %>
                <select id="strTenpoCd_Meisai" style="width:90%" onChange="asReDisplay_MeisaiSearch(this);" >
                    <% Call csMakeList(apTenpoListMeisaiDBResult.RecordTbl,0,1,apstrMeisaiSelect_TenpoKeyCode,False,apTenpoListMeisaiDBResult.RecordCnt) %>
                </select>
                <% Else %>
                    <% cwStr(apTenpoListMeisaiDBResult.RecordTbl(P_CON_COL_MEISAI_TENPO_NAME,0)) %>
                    <input type="hidden" id="strTenpoCd_Meisai" value="<% cwStr(apTenpoListMeisaiDBResult.RecordTbl(P_CON_COL_MEISAI_TENPO_CODE,0)) %>" >
                <% End If %>
            </td>
            <% Else %>
                <input type="hidden" id="strTenpoCd_Meisai" value="<% cwStr(apTenpoListMeisaiDBResult.RecordTbl(P_CON_COL_MEISAI_TENPO_CODE,0)) %>" >
            <% End If %>
            <% If (aplngMeisaiTanni = P_CON_MEISAI_TENPOBUMON Or aplngMeisaiTanni = P_CON_MEISAI_BUMON) And apBumonListMeisaiDBResult.RecordCnt > 0  Then  %>
            <td>
                部門名
            </td>
            <td>：</td>
            <td style="padding:3px;">
                <% If apBumonListMeisaiDBResult.RecordCnt > 1  Then  %>
                <select id="strBumonCd_Meisai" style="width:90%" onChange="asReDisplay_MeisaiSearch(this);" >
                    <% Call csMakeList(apBumonListMeisaiDBResult.RecordTbl,0,1,apstrMeisaiSelect_BumonCode,False,apBumonListMeisaiDBResult.RecordCnt) %>
                </select>
                <% Else %>
                    <% cwStr(apBumonListMeisaiDBResult.RecordTbl(P_CON_COL_MEISAI_BUMON_NAME,0)) %>
                    <input type="hidden" id="strBumonCd_Meisai" value="<% cwStr(apTenpoListMeisaiDBResult.RecordTbl(P_CON_COL_MEISAI_BUMON_CODE,0)) %>" >
                <% End If %>
            </td>
            <input type="hidden" id="hidIsExistMeisaiBumonSelect"     value="<% cwStr(P_CON_BUMON_SELECT_DISP_ON) %>" />
            <% Else %>
            <input type="hidden" id="hidIsExistMeisaiBumonSelect"     value="<% cwStr(P_CON_BUMON_SELECT_DISP_OFF) %>" />
            <% End If %>
        </tr>
        <tr style="height:22px;">
            <td>表示順</td>
            <td>：</td>
            <td>
            <% Select Case aplngHyojijun %>
            <% Case P_CON_HYOJIJUN_SHOKUZAI_CODE %>
                食材CD順
            <% Case P_CON_HYOJIJUN_KINGAKU %>
                金額順
            <% Case Else %>
                数量順
            <% End Select %>
            </td>
            <%call asCreateHtml_SearchConditionsHyojiTanka()%>
        </tr>
        </table>
    </div>
</div>
<% Call asCreateHtml_MeisaiSearch_Result() %>
</div>
<%
End Sub


Sub asCreateHtml_SearchConditionsHyojiTanka()
'************************************************************************
'*  関数名      : Sub asCreateHtml_SearchConditionsHyojiTanka()
'*  機能概要    : 検索条件に表示単価を表示する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 24.8.27 V2A9-991 食材別推移表のCSV出力対応 by 高柳
'************************************************************************
%>
<%If apblnHyojiTanka_Flag Then%>
<td>
    表示単価
</td>
<td>：</td>
<td style="padding:3px;">
    <%If apblnHyojiTanka_Honbu Then%>
        本部単価
        <%If apblnHyojiTanka_Tenpo Then%>
            、店舗単価
        <%End If%>
    <%ElseIf apblnHyojiTanka_Tenpo Then%>
        店舗単価
    <%End If%>
</td>
<%End If %>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_Result()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Result()
'*  機能概要    : 検索処理結果HTMLを出力する(検索条件部以外)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
'*                Rev 24.8.27 V2A9-991 食材別推移表のCSV出力対応 by 高柳
'************************************************************************
    Dim xIdx
%>
<table id="tblPageButtons" style="margin-bottom:5px;">
<tr>
    <td style="width:140px;">
        <img src="<% = G_CON_IMG_BTN_ALLDATA_PDF %>" id="imgAllDataPreview" name="imgAllDataPreview" class="img_button"
            alt="全データ出力" title="全データ出力" onclick="asPreview(this);" />
    </td>
    <td style="width:140px;">
        <img src="<% = G_CON_IMG_BTN_SELECTDATA_PDF %>" id="imgSelectDataPreview" name="imgSelectDataPreview" class="img_button"
            alt="選択データ出力" title="選択データ出力" onclick="asPreview(this);" />
    </td>
</tr>
</table>
<table class="tbl_radius tbl_shadow">
<%
Call asCreateHtml_MeisaiSearch_TableHeader()
If apMeisaiDBResult.RecordCnt > 0 Then
    '明細単位合計用変数の初期化
    ReDim aplngMeisaiKingakuSum(aplngMonthCnt - 1)
    ReDim aplngMeisaiHonbuKingakuSum(aplngMonthCnt - 1)
    ReDim aplngMeisaiTenpoKingakuSum(aplngMonthCnt - 1)
    For xIdx = 0 to aplngMonthCnt - 1
        aplngMeisaiKingakuSum(xIdx) = 0
        aplngMeisaiHonbuKingakuSum(xIdx) = 0
        aplngMeisaiTenpoKingakuSum(xIdx) = 0
    Next
    aplngMeisaiKingakuSum_Soukei = 0
    aplngMeisaiHonbuKingakuSum_Soukei = 0
    aplngMeisaiTenpoKingakuSum_Soukei = 0
    aplngMeisaiKingakuSum_Kouseihi = 0
    aplngMeisaiHonbuKingakuSum_Kouseihi = 0
    aplngMeisaiTenpoKingakuSum_Kouseihi = 0

    For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
        Call asCreateHtml_MeisaiSearch_TableField(xIdx)
    Next
    If apblnJisseki_Kingaku Then
        Call asCreateHtml_MeisaiSearch_TableFooter()
    End If
End If
%>
</table>
<table>

<input type="hidden" id="hidMeisaiSearchResult" value="0" />
<input type="hidden" id="strWorkCreateDate"     value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="lngRecordCnt"          value="<% cwStr(apMeisaiDBResult.RecordCnt) %>" />
<input type="hidden" id="hidLngMonthCnt"            value="<% cwStr(aplngMonthCnt) %>" />
<input type="hidden" id="hidblnJisseki_Suryo"        value="<% cwStr(cfIIf(apblnJisseki_Suryo,1,0)) %>" />
<input type="hidden" id="hidblnJisseki_Kingaku"      value="<% cwStr(cfIIf(apblnJisseki_Kingaku,1,0)) %>" />
<input type="hidden" id="hidblnJisseki_HeikinTanka"  value="<% cwStr(cfIIf(apblnJisseki_HeikinTanka,1,0)) %>" />
<input type="hidden" id="hidblnHyojiTanka_Honbu"  value="<% cwStr(cfIIf(apblnHyojiTanka_Honbu,1,0)) %>" />
<input type="hidden" id="hidblnHyojiTanka_Tenpo"  value="<% cwStr(cfIIf(apblnHyojiTanka_Tenpo,1,0)) %>" />

<%' 検索条件保持 '%>
<input type="hidden" id="hiddateShiireDateFrom"  value="<% cwStr(apdateShiireDateFrom) %>" />
<input type="hidden" id="hiddateShiireDateTo"  value="<% cwStr(apdateShiireDateTo) %>" />
<input type="hidden" id="hidShiiresakiName"  value="<% cwStr(apstrShiiresakiName) %>" />
<input type="hidden" id="hidMultiDaiBunrui"  value="<% cwStr(apstrDaiBunruiCodeCsv) %>" />
<input type="hidden" id="hidMultiDaiBunruiName"  value="<% cwStr(apstrDaiBunruiNameCsv) %>" />
<input type="hidden" id="hidHyojijun"  value="<% cwStr(aplngHyojijun) %>" />
<input type="hidden" id="hidMeisaiTanni"  value="<% cwStr(aplngMeisaiTanni) %>" />
<input type="hidden" id="hidlngKouseihi"  value="<% cwStr(aplngKouseihi) %>" />

<input type="hidden" id="strSourceId" />
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
'*                Rev 24.8.27 V2A9-991 食材別推移表のCSV出力対応 by 高柳
'************************************************************************
Dim xIdx
%>
<tr>
    <td class="cell_header cell_left"   width="150px" nowrap style="line-height:130%">食材CD/現在単価/単位<br />食材名称(規格)</td>
    <td class="cell_header cell_center" width="70px" nowrap></td>
    <% For xIdx = 0 to aplngMonthCnt - 1 %>
        <td class="cell_header cell_center" width="70px" nowrap><% cwStr(apMeisaiDBResult.RecordTbl(IDX_TSUKI_01 + xIdx, 0)) %>月</td>
    <% Next %>
    <% If apblnJisseki_Kingaku Then %>
        <td class="cell_header cell_center" width="100px" colspan="2" nowrap>合計/構成比</td>
    <% Else %>
        <td class="cell_header cell_center" width="70px" colspan="2" nowrap>合計</td>
    <% End If %>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
'*                Rev 24.8.27 V2A9-991 食材別推移表のCSV出力対応 by 高柳
'************************************************************************
    Dim xIdx
    Dim xRowSpan
    Dim xCount
    xRowSpan = 0
    If apblnJisseki_Kingaku Then
        xRowSpan = xRowSpan + 1
        If apblnHyojiTanka_Honbu and apblnHyojiTanka_Tenpo Then
            xRowSpan = xRowSpan + 1
        End If
    End If
    If apblnJisseki_Suryo Then
        xRowSpan = xRowSpan + 1
    End If
    If apblnJisseki_HeikinTanka Then
        xRowSpan = xRowSpan + 1
        If apblnHyojiTanka_Honbu and apblnHyojiTanka_Tenpo Then
            xRowSpan = xRowSpan + 1
        End If
    End If

    aplngMeisaiKingakuSum_Soukei = aplngMeisaiKingakuSum_Soukei + CDbl(apMeisaiDBResult.RecordTbl(IDX_GOUKEI_KIN, vIdx))
    aplngMeisaiHonbuKingakuSum_Soukei = aplngMeisaiHonbuKingakuSum_Soukei + CDbl(apMeisaiDBResult.RecordTbl(IDX_HONBU_GOUKEI_KIN, vIdx))
    aplngMeisaiTenpoKingakuSum_Soukei = aplngMeisaiTenpoKingakuSum_Soukei + CDbl(apMeisaiDBResult.RecordTbl(IDX_TENPO_GOUKEI_KIN, vIdx))
    aplngMeisaiKingakuSum_Kouseihi = aplngMeisaiKingakuSum_Kouseihi + CDbl(apMeisaiDBResult.RecordTbl(IDX_KOUSEI_HI, vIdx))
    aplngMeisaiHonbuKingakuSum_Kouseihi = aplngMeisaiHonbuKingakuSum_Kouseihi + CDbl(apMeisaiDBResult.RecordTbl(IDX_HONBU_KOUSEI_HI, vIdx))
    aplngMeisaiTenpoKingakuSum_Kouseihi = aplngMeisaiTenpoKingakuSum_Kouseihi + CDbl(apMeisaiDBResult.RecordTbl(IDX_TENPO_KOUSEI_HI, vIdx))
%>
<tr>
    <td class="cell_field cell_left" rowspan="<% cwStr(xRowSpan) %>" style="line-height:150%" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_SHOKUZAI_CODE, vIdx) _
             & "/" & apMeisaiDBResult.RecordTbl(IDX_GENZAI_TANKA, vIdx) _
             & "/" & apMeisaiDBResult.RecordTbl(IDX_TANNI, vIdx)) %><br />
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_SHOKUZAI_NAME, vIdx) _
            & cfIIf(apMeisaiDBResult.RecordTbl(IDX_KIKAKU, vIdx)<>"","(" & apMeisaiDBResult.RecordTbl(IDX_KIKAKU, vIdx) & ")","")) %>
        <input type="hidden" id="lngProtoTypeCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_SHOKUZAI_CODE, vIdx)) %>" />
    </td>
    <% If apblnJisseki_Kingaku Then %>
        <%If apblnHyojiTanka_Honbu and apblnHyojiTanka_Tenpo Then%>
            <td class="cell_field cell_left" nowrap>
                本部金額
            </td>
            <% For xIdx = 0 to aplngMonthCnt - 1 %>
                <td class="cell_field cell_right" nowrap>
                    <% cwStr(cfFormatCommaNumber(CDbl(apMeisaiDBResult.RecordTbl(IDX_HONBU_KEI_KINGAKU_01 + xIdx, vIdx)),0)) %>
                </td>
                <% aplngMeisaiHonbuKingakuSum(xIdx) = aplngMeisaiHonbuKingakuSum(xIdx) + CDbl(apMeisaiDBResult.RecordTbl(IDX_HONBU_KEI_KINGAKU_01 + xIdx, vIdx)) %>
            <% Next %>
            <td class="cell_field cell_right" nowrap><% cwStr(cfFormatCommaNumberTrimZero(CDbl(apMeisaiDBResult.RecordTbl(IDX_HONBU_GOUKEI_KIN, vIdx)),2)) %></td>
            <td class="cell_field cell_right" nowrap><% cwStr(CDbl(apMeisaiDBResult.RecordTbl(IDX_HONBU_KOUSEI_HI, vIdx)) & "%") %></td>
        </tr>
        <tr>
        <td class="cell_field cell_left" nowrap>
                店舗金額
            </td>
            <% For xIdx = 0 to aplngMonthCnt - 1 %>
                <td class="cell_field cell_right" nowrap>
                    <% cwStr(cfFormatCommaNumber(CDbl(apMeisaiDBResult.RecordTbl(IDX_TENPO_KEI_KINGAKU_01 + xIdx, vIdx)),0)) %>
                </td>
                <% aplngMeisaiTenpoKingakuSum(xIdx) = aplngMeisaiTenpoKingakuSum(xIdx) + CDbl(apMeisaiDBResult.RecordTbl(IDX_TENPO_KEI_KINGAKU_01 + xIdx, vIdx)) %>
            <% Next %>
            <td class="cell_field cell_right" nowrap><% cwStr(cfFormatCommaNumberTrimZero(CDbl(apMeisaiDBResult.RecordTbl(IDX_TENPO_GOUKEI_KIN, vIdx)),2)) %></td>
            <td class="cell_field cell_right" nowrap><% cwStr(CDbl(apMeisaiDBResult.RecordTbl(IDX_TENPO_KOUSEI_HI, vIdx)) & "%") %></td>
        </tr>
        <tr>
        <%ElseIf apblnHyojiTanka_Honbu Then%>
            <td class="cell_field cell_left" nowrap>
                金額
            </td>
            <% For xIdx = 0 to aplngMonthCnt - 1 %>
                <td class="cell_field cell_right" nowrap>
                    <% cwStr(cfFormatCommaNumber(CDbl(apMeisaiDBResult.RecordTbl(IDX_HONBU_KEI_KINGAKU_01 + xIdx, vIdx)),0)) %>
                </td>
                <% aplngMeisaiHonbuKingakuSum(xIdx) = aplngMeisaiHonbuKingakuSum(xIdx) + CDbl(apMeisaiDBResult.RecordTbl(IDX_HONBU_KEI_KINGAKU_01 + xIdx, vIdx)) %>
            <% Next %>
            <td class="cell_field cell_right" nowrap><% cwStr(cfFormatCommaNumberTrimZero(CDbl(apMeisaiDBResult.RecordTbl(IDX_HONBU_GOUKEI_KIN, vIdx)),2)) %></td>
            <td class="cell_field cell_right" nowrap><% cwStr(CDbl(apMeisaiDBResult.RecordTbl(IDX_HONBU_KOUSEI_HI, vIdx)) & "%") %></td>
        </tr>
        <tr>
        <%ElseIf apblnHyojiTanka_Tenpo Then%>
            <td class="cell_field cell_left" nowrap>
                金額
            </td>
            <% For xIdx = 0 to aplngMonthCnt - 1 %>
                <td class="cell_field cell_right" nowrap>
                    <% cwStr(cfFormatCommaNumber(CDbl(apMeisaiDBResult.RecordTbl(IDX_TENPO_KEI_KINGAKU_01 + xIdx, vIdx)),0)) %>
                </td>
                <% aplngMeisaiTenpoKingakuSum(xIdx) = aplngMeisaiTenpoKingakuSum(xIdx) + CDbl(apMeisaiDBResult.RecordTbl(IDX_TENPO_KEI_KINGAKU_01 + xIdx, vIdx)) %>
            <% Next %>
            <td class="cell_field cell_right" nowrap><% cwStr(cfFormatCommaNumberTrimZero(CDbl(apMeisaiDBResult.RecordTbl(IDX_TENPO_GOUKEI_KIN, vIdx)),2)) %></td>
            <td class="cell_field cell_right" nowrap><% cwStr(CDbl(apMeisaiDBResult.RecordTbl(IDX_TENPO_KOUSEI_HI, vIdx)) & "%") %></td>
        </tr>
        <tr>
        <%Else%>

            <td class="cell_field cell_left" nowrap>
                金額
            </td>
            <% For xIdx = 0 to aplngMonthCnt - 1 %>
                <td class="cell_field cell_right" nowrap>
                    <% cwStr(cfFormatCommaNumber(CDbl(apMeisaiDBResult.RecordTbl(IDX_KEI_KINGAKU_01 + xIdx, vIdx)),0)) %>
                </td>
                <% aplngMeisaiKingakuSum(xIdx) = aplngMeisaiKingakuSum(xIdx) + CDbl(apMeisaiDBResult.RecordTbl(IDX_KEI_KINGAKU_01 + xIdx, vIdx)) %>
            <% Next %>
            <td class="cell_field cell_right" nowrap><% cwStr(cfFormatCommaNumberTrimZero(CDbl(apMeisaiDBResult.RecordTbl(IDX_GOUKEI_KIN, vIdx)),2)) %></td>
            <td class="cell_field cell_right" nowrap><% cwStr(CDbl(apMeisaiDBResult.RecordTbl(IDX_KOUSEI_HI, vIdx)) & "%") %></td>
        </tr>
        <tr>
    <% End If %>
    <% End If %>
    <% If apblnJisseki_Suryo Then %>
        <td class="cell_field cell_left" nowrap>
            数量
        </td>
        <% For xIdx = 0 to aplngMonthCnt - 1 %>
            <td class="cell_field cell_right" nowrap>
                <% cwStr(cfFormatCommaNumberTrimZero(CDbl(apMeisaiDBResult.RecordTbl(IDX_KEI_SURYO_01 + xIdx, vIdx)),2)) %>
            </td>
        <% Next %>
        <td class="cell_field cell_right" nowrap><% cwStr(cfFormatCommaNumberTrimZero(CDbl(apMeisaiDBResult.RecordTbl(IDX_GOUKEI_SURYO, vIdx)),2)) %></td>
        <td class="cell_field cell_right" nowrap></td>
    </tr>
    <tr>
    <% End If %>
    <% If apblnJisseki_HeikinTanka Then %>
        <%If apstrComType = CON_HONBU or apstrComType = CON_SV Then %>
        <%If apblnHyojiTanka_Honbu and apblnHyojiTanka_Tenpo Then%>
        <td class="cell_field cell_left" nowrap>
            平均本部単価
        </td>
        <% For xIdx = 0 to aplngMonthCnt - 1 %>
            <td class="cell_field cell_right" nowrap>
                <% cwStr(apMeisaiDBResult.RecordTbl(IDX_HEIKIN_TANKA_01 + xIdx, vIdx)) %>
            </td>
        <% Next %>
        <td class="cell_field cell_right" nowrap></td>
        <td class="cell_field cell_right" nowrap></td>
        </tr>
        <tr>
        <td class="cell_field cell_left" nowrap>
            平均店舗単価
        </td>
        <% For xIdx = 0 to aplngMonthCnt - 1 %>
            <td class="cell_field cell_right" nowrap>
                <% cwStr(apMeisaiDBResult.RecordTbl(IDX_HEIKIN_TANKA_01 + xIdx, vIdx)) %>
            </td>
        <% Next %>
        <td class="cell_field cell_right" nowrap></td>
        <td class="cell_field cell_right" nowrap></td>
        </tr>
        <tr>
        <%ElseIf apblnHyojiTanka_Honbu Then%>
        <td class="cell_field cell_left" nowrap>
            平均単価
        </td>
        <% For xIdx = 0 to aplngMonthCnt - 1 %>
            <td class="cell_field cell_right" nowrap>
                <% cwStr(apMeisaiDBResult.RecordTbl(IDX_HEIKIN_TANKA_01 + xIdx, vIdx)) %>
            </td>
        <% Next %>
        <td class="cell_field cell_right" nowrap></td>
        <td class="cell_field cell_right" nowrap></td>
        </tr>
        <tr>
        <%Else %>
        <td class="cell_field cell_left" nowrap>
            平均単価
        </td>
        <% For xIdx = 0 to aplngMonthCnt - 1 %>
            <td class="cell_field cell_right" nowrap>
                <% cwStr(apMeisaiDBResult.RecordTbl(IDX_HEIKIN_TANKA_01 + xIdx, vIdx)) %>
            </td>
        <% Next %>
        <td class="cell_field cell_right" nowrap></td>
        <td class="cell_field cell_right" nowrap></td>
        </tr>
        <tr>
        <%End If %>
        <%Else%>
        <td class="cell_field cell_left" nowrap>
            平均単価
        </td>
        <% For xIdx = 0 to aplngMonthCnt - 1 %>
            <td class="cell_field cell_right" nowrap>
                <% cwStr(apMeisaiDBResult.RecordTbl(IDX_HEIKIN_TANKA_01 + xIdx, vIdx)) %>
            </td>
        <% Next %>
        <td class="cell_field cell_right" nowrap></td>
        <td class="cell_field cell_right" nowrap></td>
        <%End If %>
    <% End If %>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableFooter()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableFooter()
'*  機能概要    : 検索処理結果のテーブルフッタHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
'*                Rev 24.8.27 V2A9-991 食材別推移表のCSV出力対応 by 高柳
'************************************************************************
Dim xIdx
%>

<tr>
    <td style="height:25px;"></td>
</tr>
<%If apblnHyojiTanka_Honbu and apblnHyojiTanka_Tenpo Then%>
<tr>
    <td class="cell_header cell_left" rowspan="2"><% cwStr(apMeisaiDBResult.RecordTbl(IDX_MEISAI_NAME, 0)) %>合計</td>
    <td class="cell_field cell_left" nowrap>本部金額</td>
    <% For xIdx = 0 to aplngMonthCnt - 1 %>
        <td class="cell_field cell_right" width="70px" nowrap><% cwStr(cfFormatCommaNumberTrimZero(aplngMeisaiHonbuKingakuSum(xIdx),0)) %></td>
    <% Next %>
    <td class="cell_field cell_right" nowrap><% cwStr(cfFormatCommaNumberTrimZero(CDbl(aplngMeisaiHonbuKingakuSum_Soukei),2)) %></td>
    <td class="cell_field cell_right" nowrap><% cwStr(CDbl(aplngMeisaiHonbuKingakuSum_Kouseihi) & "%") %></td>
</tr>
<tr>
    <td class="cell_field cell_left" nowrap>店舗金額</td>
    <% For xIdx = 0 to aplngMonthCnt - 1 %>
        <td class="cell_field cell_right" width="70px" nowrap><% cwStr(cfFormatCommaNumberTrimZero(aplngMeisaiTenpoKingakuSum(xIdx),0)) %></td>
    <% Next %>
    <td class="cell_field cell_right" nowrap><% cwStr(cfFormatCommaNumberTrimZero(CDbl(aplngMeisaiTenpoKingakuSum_Soukei),2)) %></td>
    <td class="cell_field cell_right" nowrap><% cwStr(CDbl(aplngMeisaiTenpoKingakuSum_Kouseihi) & "%") %></td>
</tr>
<%ElseIf apblnHyojiTanka_Honbu Then%>
<tr>
    <td class="cell_header cell_left"><% cwStr(apMeisaiDBResult.RecordTbl(IDX_MEISAI_NAME, 0)) %>合計</td>
    <td class="cell_field cell_left" nowrap>金額</td>
    <% For xIdx = 0 to aplngMonthCnt - 1 %>
        <td class="cell_field cell_right" width="70px" nowrap><% cwStr(cfFormatCommaNumberTrimZero(aplngMeisaiHonbuKingakuSum(xIdx),0)) %></td>
    <% Next %>
    <td class="cell_field cell_right" nowrap><% cwStr(cfFormatCommaNumberTrimZero(CDbl(aplngMeisaiHonbuKingakuSum_Soukei),2)) %></td>
    <td class="cell_field cell_right" nowrap><% cwStr(CDbl(aplngMeisaiHonbuKingakuSum_Kouseihi) & "%") %></td>
</tr>
<%ElseIf apblnHyojiTanka_Tenpo Then%>
<tr>
    <td class="cell_header cell_left"><% cwStr(apMeisaiDBResult.RecordTbl(IDX_MEISAI_NAME, 0)) %>合計</td>
    <td class="cell_field cell_left" nowrap>金額</td>
    <% For xIdx = 0 to aplngMonthCnt - 1 %>
        <td class="cell_field cell_right" width="70px" nowrap><% cwStr(cfFormatCommaNumberTrimZero(aplngMeisaiTenpoKingakuSum(xIdx),0)) %></td>
    <% Next %>
    <td class="cell_field cell_right" nowrap><% cwStr(cfFormatCommaNumberTrimZero(CDbl(aplngMeisaiTenpoKingakuSum_Soukei),2)) %></td>
    <td class="cell_field cell_right" nowrap><% cwStr(CDbl(aplngMeisaiTenpoKingakuSum_Kouseihi) & "%") %></td>
</tr>
<%Else %>
<tr>
    <td class="cell_header cell_left"><% cwStr(apMeisaiDBResult.RecordTbl(IDX_MEISAI_NAME, 0)) %>合計</td>
    <td class="cell_field cell_left" nowrap>金額</td>
    <% For xIdx = 0 to aplngMonthCnt - 1 %>
        <td class="cell_field cell_right" width="70px" nowrap><% cwStr(cfFormatCommaNumberTrimZero(aplngMeisaiKingakuSum(xIdx),0)) %></td>
    <% Next %>
    <td class="cell_field cell_right" nowrap><% cwStr(cfFormatCommaNumberTrimZero(CDbl(aplngMeisaiKingakuSum_Soukei),2)) %></td>
    <td class="cell_field cell_right" nowrap><% cwStr(CDbl(aplngMeisaiKingakuSum_Kouseihi) & "%") %></td>
</tr>
<%End if %>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"

%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<%
End Sub


Sub asCreateJavascript_Download()
'************************************************************************
'*  関数名      : Sub asCreateJavascript_Download()
'*  機能概要    : ダウンロード用の抽出条件をhidden項目にセットする
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 24.9.2 V2A9-991 食材別推移表のCSV出力対応 by 高柳
'************************************************************************
    Dim xDate
    xDate = Year(apdateShiireDateFrom) & "年" & Month(apdateShiireDateFrom) & "月 ～ " & Year(apdateShiireDateTo) & "年" & Month(apdateShiireDateTo) & "月"
%>
   <input type="hidden" id="hidblnHyojiTanka_Honbu"  value="<% cwStr(cfIIf(apblnHyojiTanka_Honbu,1,0)) %>" />
   <input type="hidden" id="hidblnHyojiTanka_Tenpo"  value="<% cwStr(cfIIf(apblnHyojiTanka_Tenpo,1,0)) %>" />
   <script type="text/javascript">
    $(function() {
        $("#hidMonthCnt").val("<%=aplngMonthCnt %>");
        $("#hidWorkCreateDate").val("<%=apstrWorkCreateDate %>");
        $("#hidJissekiKingaku").val("<%=apblnJisseki_Kingaku %>");
        $("#hidJissekiSuryo").val("<%=apblnJisseki_Suryo %>");
        $("#hidJissekiHeikinTanka").val("<%=apblnJisseki_HeikinTanka %>");
        $("#hidblnHyojiTanka_Honbu").val("<%=apblnHyojiTanka_Honbu %>");
        $("#hidblnHyojiTanka_Tenpo").val("<%=apblnHyojiTanka_Tenpo %>");
        $("#hidSyuturyokuTanni").val("<%=aplngSyutsuryokuTanni %>");
        $("#hidDay").val("<%=xDate %>"); 
    }
    )
    </script>
<%  
End Sub
%>
