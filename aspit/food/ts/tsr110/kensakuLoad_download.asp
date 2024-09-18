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
'*  ファイル名  : kensakuLoad_download.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : ダウンロードの為にkensakuLoad_meisai.aspをコピーして作成
'*  更新履歴    : Rev 24.8.27 V2A9-991 食材別推移表のCSV出力対応 by 高柳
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
        Call csCollectOperationLog("ダウンロード実行")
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

    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_NG
        Response.Write("err")
    Case G_CON_RESULT_CODE_NO_DATA
        Response.Write("data_none")
    Case G_CON_RESULT_CODE_SUCCESSFUL
        Call asCreateForm_Download()
    End Select

    Set apRequestDataMap = Nothing

    Response.End
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 24.8.27 V2A9-991 食材別推移表のCSV出力対応 by 高柳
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
    ' csvダウンロードデータの存在チェック
    '--------------------------------------------------------
    If Not afCheckWorkDataList() Then
        Exit Sub
    End If
    If apstrSourceId = "" And aplngDataCount = 0 Then
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
    End If
    
End Sub


Function afCheckWorkDataList()
'************************************************************************
'*  関数名      : Function afCheckWorkDataList
'*  機能概要    : csvダウンロードデータの存在チェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 24.8.27 V2A9-991 食材別推移表のCSV出力対応 by 高柳
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afCheckWorkDataList = False
    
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
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afCheckWorkDataList(kensakuLoad_download.asp)")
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

    'SQL文(存在チェック)
    xSql = ""
    xSql = xSql & "SELECT *"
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
        If apblnIsTenpo Then
            xSql = xSql & "  , [合計金額] DESC "
        ElseIf apblnHyojiTanka_Honbu Then
            xSql = xSql & "  , [合計本部金額] DESC "
        ElseIf apblnHyojiTanka_Tenpo Then
            xSql = xSql & "  , [合計店舗金額] DESC "
        End If
    Case P_CON_HYOJIJUN_SURYO
        xSql = xSql & "  , [合計数量] DESC "
    End Select
    xSql = xSql & "  , [大分類CD] "
    xSql = xSql & "  , [中分類CD] "
    xSql = xSql & "  , [食材CD] "
    
    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afCheckWorkDataList(kensakuLoad_download.asp)")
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
    
    afCheckWorkDataList = True
    
End Function



Sub asCreateForm_Download()
'************************************************************************
'*  関数名      : Sub asCreateForm_Download()
'*  機能概要    : ダウンロード用の抽出条件をformにセットする
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 24.9.2 V2A9-991 食材別推移表のCSV出力対応 by 高柳
'************************************************************************
    Dim xDate
    xDate = Year(apdateShiireDateFrom) & "年" & Month(apdateShiireDateFrom) & "月 ～ " & Year(apdateShiireDateTo) & "年" & Month(apdateShiireDateTo) & "月"
%>
<form name="frmDownload" action="../tsr110/download.asp" method="POST" target="_self" onsubmit="return false">
    <input type="hidden" id="hidblnHyojiTanka_Honbu" name="hidblnHyojiTanka_Honbu" value="<% cwStr(cfIIf(apblnHyojiTanka_Honbu,1,0)) %>" />
    <input type="hidden" id="hidblnHyojiTanka_Tenpo" name="hidblnHyojiTanka_Tenpo" value="<% cwStr(cfIIf(apblnHyojiTanka_Tenpo,1,0)) %>" />
    <input type="hidden" id="hidblnHyojiTanka_Flag" name="hidblnHyojiTanka_Flag" value="<%=apblnHyojiTanka_Flag %>">
    <input type="hidden" id="hidMonthCnt" name="hidMonthCnt" value="<%=aplngMonthCnt %>">
    <input type="hidden" id="hidWorkCreateDate" name="hidWorkCreateDate" value="<%=apstrWorkCreateDate %>">
    <input type="hidden" id="hidJissekiKingaku" name="hidJissekiKingaku" value="<%=apblnJisseki_Kingaku %>">
    <input type="hidden" id="hidJissekiSuryo" name="hidJissekiSuryo" value="<%=apblnJisseki_Suryo %>">
    <input type="hidden" id="hidJissekiHeikinTanka" name="hidJissekiHeikinTanka" value="<%=apblnJisseki_HeikinTanka %>">
    <input type="hidden" id="hidSyuturyokuTanni" name="hidSyuturyokuTanni" value="<%=aplngSyutsuryokuTanni %>">
    <input type="hidden" id="hidDay" name="hidDay" value="<%=xDate %>">
    <input type="hidden" id="hidMeisaiTanni" name="hidMeisaiTanni" value="<%=aplngMeisaiTanni %>">
</form>
<%  
End Sub
%>
