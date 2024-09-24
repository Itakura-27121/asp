<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspとsvfAccessor.aspとformat.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tsr110/include_ajax.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"--> <% 'SVF帳票操作クラスファイル %>
<!--#INCLUDE FILE="../../../food/common/format.asp"-->      <% 'svfAccessor.asp内で必須 %>
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_preview.asp
'*  機能概要    : 帳票出力処理時のajax処理
'*  備考        : このサンプルでは２つの帳票を１つのASPにまとめているが、
'*              : 帳票ごとにASPを分割してもよい。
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
    agstrLogName        = apRequestDataMap.GetStr("strLogName")
    apstrPdfType        = apRequestDataMap.GetStr("strPdfType")
    apstrPdfName        = ""
    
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
    apstrKigyoName              = apRequestDataMap.GetStr("strKigyoName")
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
    aplngCurrentPage            = apRequestDataMap.GetLng("hidCurrentPage", 1)
    apstrMeisaiSelect_TenpoKeyCode = cfNulltodefault(apRequestDataMap.GetStr("strTenpoCd_Meisai"),"")
    apstrMeisaiSelect_BumonCode    = cfNulltodefault(apRequestDataMap.GetStr("strBumonCd_Meisai"),"")
    aplngFormatPage       = apRequestDataMap.GetLng("hidFormatPage",P_CON_FORMAT_PAGE_PAGENUM_AND_ALLPAGENUM)
    aplngFormatDate       = apRequestDataMap.GetLng("hidFormatDate",P_CON_FORMAT_DATE_NENGAPPI)
    aplngFormatTime       = apRequestDataMap.GetLng("hidFormatTime",P_CON_FORMAT_TIME_HH24MM)

    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    Call csCollectOperationLog("帳票出力")
    Call csWriteDebugLog("(kensakuAjax_preview.asp)", "apstrPdfType＝【" & apstrPdfType & "】")
    
    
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
    Call asCreateJSON_Preview()
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
'*              : Rev 24.9.3 V2A9-991 食材別推移表のCSV出力対応 by 高柳
'************************************************************************
    Dim xSql
    Dim xDBResult
    Dim xWhichRpt
    Dim xobjSvfAccessor
    Dim xRowSpan
    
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
    ' ワーク抽出ＳＱＬ構築
    ' 【注意】
    '   ワーク抽出SQLはSVFに渡すため、パラメータ化クエリを使わない。
    '   また、SQLが長すぎるとエラーとなるため"*"を活用すること。
    '--------------------------------------------------------
    xSql = afGetSQL_ForPDF()
    
    '--------------------------------------------------------
    ' データ存在チェック
    '--------------------------------------------------------
    Set xDBResult = cfIsExistData(xSql, Nothing, "asAjaxMain(kensakuAjax_preview.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        Exit Sub
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Sub
    End Select

    '--------------------------------------------------------
    ' 帳票出力のパターンを決定
    '--------------------------------------------------------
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
    
    '--------------------------------------------------------
    ' 帳票出力処理実行
    '--------------------------------------------------------
    Set xobjSvfAccessor = New SvfAccessor
    xobjSvfAccessor.pLayoutFileName = "tsr110_" & xRowSpan & ".xml"
    xobjSvfAccessor.pSql = xSql
    xobjSvfAccessor.SetFormat aplngFormatPage, aplngFormatDate, aplngFormatTime
    
    xobjSvfAccessor.AddItemAssign "実績種別_金額" , cfIIf(apblnJisseki_Kingaku,1,0)
    xobjSvfAccessor.AddItemAssign "実績種別_数量" , cfIIf(apblnJisseki_Suryo,1,0)
    xobjSvfAccessor.AddItemAssign "実績種別_平均単価" , cfIIf(apblnJisseki_HeikinTanka,1,0)
    xobjSvfAccessor.AddItemAssign "表示単価_本部単価" , cfIIf(apblnHyojiTanka_Honbu,1,0)
    xobjSvfAccessor.AddItemAssign "表示単価_店舗単価" , cfIIf(apblnHyojiTanka_Tenpo,1,0)
    xobjSvfAccessor.AddItemAssign "表示単価_表示" , cfIIf(apblnHyojiTanka_Flag,1,0)
	xobjSvfAccessor.AddItemAssign "仕入日",Year(apdateShiireDateFrom) & "年" & Month(apdateShiireDateFrom) & "月 ～ " & Year(apdateShiireDateTo) & "年" & Month(apdateShiireDateTo) & "月"
    xobjSvfAccessor.AddItemAssign "構成比条件" , cfIIf(aplngKouseihi=P_CON_KOUSEIHI_TENPO_TANNI,P_CON_STR_KOUSEIHI_TENPO,P_CON_STR_KOUSEIHI_KENSAKU)

    apstrPdfName = xobjSvfAccessor.Execute()
    xWhichRpt = CLng(Request.QueryString("cboReport"))
    Call csWriteDebugLog("asAjaxMain(kensakuAjax_preview.asp)", "apstrPdfName=" & apstrPdfName & ",xWhichRpt=" & xWhichRpt)
    Set xobjSvfAccessor = Nothing
    
    If apstrPdfName = "" Then
        '出力エラー
        aplngResultCode = G_CON_RESULT_CODE_REPORT_SERVER_ERROR
        Call csInsErrRepLog(err.Description,err.number)
        Call csInsErrLog(1,err.Description)
    Else
        '正常終了
    End If
End Sub

Function afGetSQL_ForPDF()
'************************************************************************
'*  関数名      : Function afGetSQL_ForPDF()
'*  機能概要    : ワーク抽出ＳＱＬ構築
'*  引数        : 無し
'*  戻り値      : ワーク抽出ＳＱＬ
'*  備考        : ワーク抽出SQLはSVFに渡すため、パラメータ化クエリを使わない。
'*              : また、SQLが長すぎるとエラーとなるため"*"を活用すること。
'*              : ※"sample_1"は長いが、動作確認した結果セーフ
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
'************************************************************************
    Dim xSql
    xSql = ""
    xSql = xSql & " SELECT *,明細名称 AS 明細名称ヘッダ用,ROUND(構成比,2) AS 表示用構成比 "
    xSql = xSql & " ,ROW_NUMBER() OVER (  "
    xSql = xSql & "   PARTITION BY "
    xSql = xSql & "    [企業CD] "
    xSql = xSql & "  , [企業名称L] "
    xSql = xSql & "  , [地区CD] "
    xSql = xSql & "  , [店舗CD] "
    xSql = xSql & "  , [部門CD] "
    xSql = xSql & "   ORDER BY "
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
    xSql = xSql & "  ) AS 行番号 "
    xSql = xSql & " FROM SVS_食材別仕入高推移_2016 "
    xSql = xSql & " WHERE [SESSIONID] = " & Session.SessionID
    xSql = xSql & "   AND [作成日時] = '" & apstrWorkCreateDate & "'"
    xSql = xSql & "   AND [ｻｰﾊﾞｰ名] = '" & cfGetServerName() & "'"
    If apstrSourceId = "imgSelectDataPreview" Then
        If apstrMeisaiSelect_TenpoKeyCode <> "" Then
            xSql = xSql & "   AND [企業CD] = " & MID(apstrMeisaiSelect_TenpoKeyCode, 1,8)
            xSql = xSql & "   AND [地区CD] = " & MID(apstrMeisaiSelect_TenpoKeyCode, 9,5)
            xSql = xSql & "   AND [店舗CD] = " & MID(apstrMeisaiSelect_TenpoKeyCode,14,5)
        End If
        If apstrMeisaiSelect_BumonCode <> "" Then
            xSql = xSql & "   AND [部門CD] = " & apstrMeisaiSelect_BumonCode
        End If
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

    afGetSQL_ForPDF = xSql
    
End Function


Sub asCreateJSON_Preview()
'************************************************************************
'*  関数名      : Sub asCreateJSON_Preview()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
'************************************************************************
    Dim xMessage
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        'メッセージなし
        xMessage = ""
    Case G_CON_RESULT_CODE_NO_DATA
        '"検索データはありませんでした。"
        xMessage = MSG_INF007
    Case G_CON_RESULT_CODE_REPORT_SERVER_ERROR
        '"エラー: ReportServer() の実行に失敗しました。 レポートを作成できません。<br>詳細は、サーバーのアプリケーションイベントログを確認してください。"
        xMessage = MSG_ERR055
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
        xMessage = MSG_ERR001
    Case Else
        '"サーバーエラーです。"
        xMessage = MSG_ERR057
    End Select
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "lngResultCode"    : <% cwStr(aplngResultCode) %>
,"strResultMessage" : "<% Response.Write xMessage %>"
,"strPdfType"       : "<% cwStr(apstrPdfType) %>"
,"strPdfName"       : "<% cwStr(apstrPdfName) %>"
}
<%
End Sub
%>
