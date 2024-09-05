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
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetWorkDataList() Then
        Exit Sub
    End If
    If apstrSourceId = "" And aplngDataCount = 0 Then
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
    End If
    
End Sub


Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 24.8.27 V2A9-991 食材別推移表のCSV出力対応 by 高柳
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
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_download.asp)")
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
    
    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_download.asp)")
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
   <input type="hidden" id="hidblnHyojiTanka_Honbu"  value="<% cwStr(cfIIf(apblnHyojiTanka_Honbu,1,0)) %>" />
   <input type="hidden" id="hidblnHyojiTanka_Tenpo"  value="<% cwStr(cfIIf(apblnHyojiTanka_Tenpo,1,0)) %>" />
   <input type="hidden" id="hidMonthCnt" name="hidMonthCnt" value="<%=aplngMonthCnt %>">
   <input type="hidden" id="hidWorkCreateDate" name="hidWorkCreateDate" value="<%=apstrWorkCreateDate %>">
   <input type="hidden" id="hidJissekiKingaku" name="hidJissekiKingaku" value="<%=apblnJisseki_Kingaku %>">
   <input type="hidden" id="hidJissekiSuryo" name="hidJissekiSuryo" value="<%=apblnJisseki_Suryo %>">
   <input type="hidden" id="hidJissekiHeikinTanka" name="hidJissekiHeikinTanka" value="<%=apblnJisseki_HeikinTanka %>">
   <input type="hidden" id="hidSyuturyokuTanni" name="hidSyuturyokuTanni" value="<%=aplngSyutsuryokuTanni %>">
   <input type="hidden" id="hidDay" name="hidDay" value="<%=xDate %>">
</form>
<%  
End Sub
%>
