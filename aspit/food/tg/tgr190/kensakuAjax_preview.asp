<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tgr190/include_ajax.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->             <% 'SVF帳票操作クラスファイル %>
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_preview.asp
'*  機能概要    : 帳票出力処理のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 16.3.14 No.15_085 棚卸記入表項目追加 By 力久
'*              : Rev 16.6.7  No.16_007 ホンダ開発 By 力久
'************************************************************************
    Dim apstrMessage		'結果メッセージ（正常時は空文字）
    
    'ﾓﾆﾀﾛｸﾞ
    Call csMonitorLog("kensakuAjax_preview.asp", "START")
    Call csCollectOperationLog("プレビュー")
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Response.End
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName                     = apRequestDataMap.GetStr("strLogName")
    apstrPdfName                     = ""
    apstrWorkCreateDate              = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    apstrSourceId                    = apRequestDataMap.GetStr("strSourceId")
    apintFcMode                      = apRequestDataMap.GetInt("idSelect_Common_Mode", G_CON_FC_MODE_NORMAL)
	apstrKitenDay                    = apRequestDataMap.GetStr("idSelect_Common_KitenDay")
	apstrTaisyoFrom                  = apRequestDataMap.GetStr("idSelect_Common_TaisyoFrom")
	apstrTaisyoTo                    = apRequestDataMap.GetStr("idSelect_Common_TaisyoTo")
    apstrdateKijunDate               = cfIIf( apRequestDataMap.GetStr("dateKijunDate") <> "0" , apRequestDataMap.GetStr("dateKijunDate") , apRequestDataMap.GetStr("dateKijunDate") )
    apintHyojijun                    = apRequestDataMap.GetInt("hidHyojijun", apRequestDataMap.GetInt("intHyojijun", P_CON_HYOJIJUN_SHOKUZAI_CODE))
    apintShuturyokuTanni             = apRequestDataMap.GetInt("hidShuturyokuTanni", apRequestDataMap.GetInt("intShuturyokuTanni", P_CON_SHUTURYOKU_TANNI_TENPO_SHOKUZAI))
    aplngKigyoCd                     = apRequestDataMap.GetLng("lngKigyo", 0)
    apintTenpoCd                     = apRequestDataMap.GetInt("intTenpo", 0)
    apintBumonListExistFlg           = apRequestDataMap.GetInt("hidBumonListExistFlg",0)
    apintBumonCd                     = apRequestDataMap.GetLng("intBumon", 0)
    apstrHacchuBunrui                = apRequestDataMap.GetStr("lngHacchuBunrui")
    apintDaiBunrui                   = apRequestDataMap.GetInt("intDaiBunrui", 0)
    apintChuBunrui                   = apRequestDataMap.GetInt("intChuBunrui", 0)
    aplngOutputConf                  = apRequestDataMap.GetInt("lngOutputConf", P_CON_OUTPUT_CONF_ENTRY_A)
    apintVarCode                     = apRequestDataMap.GetInt("intVarCode", P_CON_OUTPUT_VARCODE_TENPO)
    apblnShowOnlyZaikoPositive       = apRequestDataMap.GetInt("blnShowOnlyZaikoPositive", 0)
    apblnFilterNoUseShokuzai         = apRequestDataMap.GetInt("blnFilterNoUseShokuzai", 0)
    apintHanseihinKubun              = apRequestDataMap.GetInt("intHanseihinKubun", 0)
    aplngShowHanseihinKubun          = apRequestDataMap.GetLng("lngShowHanseihinKubun", 0)
    apintIncludeKeihiKamokuShokuzai  = apRequestDataMap.GetInt("intIncludeKeihiKamokuShokuzai", 0)
    aplngShowKeihiKamokuShokuzai     = apRequestDataMap.GetLng("lngShowKeihiKamokuShokuzai", 0)
    apintMonthOfNoUseForFilter       = apRequestDataMap.GetInt("intMonthOfNoUseForFilter", 0)
    aplngKigyoCdSvr                  = apRequestDataMap.GetLng("lngKigyoCdSvr", 0)
    
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    Call asMain_Preview()
    
    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Call asCreateJSON_Preview()
    Set apRequestDataMap = Nothing
    
	Call csMonitorLog("kensakuAjax_preview.asp", "END" & vbCrLf)
    
Sub asMain_Preview()
'************************************************************************
'*  関数名      : Sub asMain_Preview()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 16.3.14 No.15_085 棚卸記入表項目追加 By 力久
'*              : Rev 16.6.7  No.16_007 ホンダ開発 By 力久
'************************************************************************
	Dim xstrWorkCreateDate  '操作監視履歴 記録用 日時
    Dim xSql
    Dim xWhichRpt
    Dim xobjSvfAccessor
    Dim xResultCode

    'スクリプトタイムアウト秒数を事前に指定
    Server.ScriptTimeout = P_CON_TIMEOUT_SEC_PREVIEW
    
    xstrWorkCreateDate = cfSetDatetime()
    
    '--------------------------------------------------------
    '操作監視履歴に開始を記録
    '--------------------------------------------------------
    If PG_KANSHI = "ON" Then
        Call cfSrchWriteLog_Param(xstrWorkCreateDate)
    End If
    
    '--------------------------------------------------
	'M_在庫ｺﾝﾄﾛｰﾙのデータ取得
    '--------------------------------------------------
	If Not afGetZaikoControlM(apintTanaorosiJisiKubun, apintBunruiTanaorosiKubun, apintTanaorosiRironUseKubun, apstrShimeYm, apintRironZaikoDispKubun, aplngTankaTaniUseKubun, aplngBikouDispFlg) Then
        apintResultCode = apintErrorCode
		Exit Sub
	End If

    'M_在庫ｺﾝﾄﾛｰﾙ.分類別棚卸区分]=1の場合、出力単位は非表示且つ発注分類単位
    if apintBunruiTanaorosiKubun = P_CON_BUNRUI_TANAOROSI_KUBUN_PERFORM Then
        apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU
    End If
    'M_在庫ｺﾝﾄﾛｰﾙ.棚卸理論値使用区分]<>1の場合、理論在庫数＞0は非表示且つチェックなし
    if apintTanaorosiRironUseKubun <> P_CON_TANAOROSI_RIRONTI_USE_KUBUN Then
        apblnShowOnlyZaikoPositive = 0
    End If  
    
    If apstrSourceId = "" Then

        '--------------------------------------------------------
        ' 検索結果を全てワークテーブルに登録
        '--------------------------------------------------------
        If Not afInsertWork_MeisaiSearch() Then
            Exit Sub
        End If      

        If apintResultCode = G_CON_RESULT_CODE_NG Then
            Exit Sub
        End If

	End If

    '--------------------------------------------------------
    'pdfの出力タイプを決定
    '--------------------------------------------------------
    Select Case aplngOutputConf
	Case P_CON_OUTPUT_CONF_ENTRY_A
	    '記入表A
	    Select Case apintHyojijun
	    Case P_CON_HYOJIJUN_HACCHUBUNRUI
    	    '発注分類優先順位順
            If apintRironZaikoDispKubun = 1 Then
                If aplngBikouDispFlg = 1 Then
                    apstrPdfType = P_CON_PDF_TYPE_PREVIEW13
                Else
	                apstrPdfType = P_CON_PDF_TYPE_PREVIEW3
                End If
            Else
                If aplngBikouDispFlg = 1 Then
                    apstrPdfType = P_CON_PDF_TYPE_PREVIEW14
                Else
	                apstrPdfType = P_CON_PDF_TYPE_PREVIEW4
                End If
            End If        	        
	    Case P_CON_HYOJIJUN_SHOKUZAI_CODE
    	    '食材コード順
            If apintRironZaikoDispKubun = 1 Then
                If aplngBikouDispFlg = 1 Then
                    apstrPdfType = P_CON_PDF_TYPE_PREVIEW13
                Else
	                apstrPdfType = P_CON_PDF_TYPE_PREVIEW3
                End If
	        Else
                If aplngBikouDispFlg = 1 Then
                    apstrPdfType = P_CON_PDF_TYPE_PREVIEW14
                Else
	                apstrPdfType = P_CON_PDF_TYPE_PREVIEW4
                End If
            End If        	        
	    Case P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU
    	    '食材大分類中分類コード順
            If apintRironZaikoDispKubun = 1 Then
                If aplngBikouDispFlg = 1 Then
                    apstrPdfType = P_CON_PDF_TYPE_PREVIEW11
                Else
	                apstrPdfType = P_CON_PDF_TYPE_PREVIEW1
                End If
	        Else
                If aplngBikouDispFlg = 1 Then
                    apstrPdfType = P_CON_PDF_TYPE_PREVIEW12
                Else
	                apstrPdfType = P_CON_PDF_TYPE_PREVIEW2
                End If
            End If
	    End Select
	Case P_CON_OUTPUT_CONF_ENTRY_B
	    '記入表B
	    Select Case apintHyojijun
	    Case P_CON_HYOJIJUN_HACCHUBUNRUI
    	    '発注分類優先順位順
            if apintRironZaikoDispKubun = 1 Then
	            apstrPdfType = P_CON_PDF_TYPE_PREVIEW7
            Else
	            apstrPdfType = P_CON_PDF_TYPE_PREVIEW8
            End If        	        
	    Case P_CON_HYOJIJUN_SHOKUZAI_CODE
    	    '食材コード順
            if apintRironZaikoDispKubun = 1 Then
    	        apstrPdfType = P_CON_PDF_TYPE_PREVIEW7
	        Else
    	        apstrPdfType = P_CON_PDF_TYPE_PREVIEW8
            End If        	        
	    Case P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU
    	    '食材大分類中分類コード順
            if apintRironZaikoDispKubun = 1 Then
    	        apstrPdfType = P_CON_PDF_TYPE_PREVIEW5
	        Else
    	        apstrPdfType = P_CON_PDF_TYPE_PREVIEW6
            End If
	    End Select
	Case P_CON_OUTPUT_CONF_ENTRY_VARCODE_128
	    '記入表バーコードCODE128
	    Select Case apintHyojijun
	    Case P_CON_HYOJIJUN_HACCHUBUNRUI
    	    '発注分類優先順位順
        	apstrPdfType = P_CON_PDF_TYPE_PREVIEW10
	    Case P_CON_HYOJIJUN_SHOKUZAI_CODE
    	    '食材コード順
        	apstrPdfType = P_CON_PDF_TYPE_PREVIEW10
	    Case P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU
    	    '食材大分類中分類コード順
        	apstrPdfType = P_CON_PDF_TYPE_PREVIEW9
	    End Select
	Case P_CON_OUTPUT_CONF_ENTRY_VARCODE_JAN
	    '記入表バーコードJAN
	    Select Case apintHyojijun
	    Case P_CON_HYOJIJUN_HACCHUBUNRUI
    	    '発注分類優先順位順
        	apstrPdfType = P_CON_PDF_TYPE_PREVIEW10
	    Case P_CON_HYOJIJUN_SHOKUZAI_CODE
    	    '食材コード順
        	apstrPdfType = P_CON_PDF_TYPE_PREVIEW10
	    Case P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU
    	    '食材大分類中分類コード順
        	apstrPdfType = P_CON_PDF_TYPE_PREVIEW9
	    End Select
    End Select  
    
    '--------------------------------------------------------
    ' 帳票表示用データ取得＆SVF受渡し
    '--------------------------------------------------------
	xSql = "SELECT *,0 AS 改ページキー "
	xSql = xSql & ", RIGHT('0000'+ CONVERT(VARCHAR, 企業CD),8)"
	xSql = xSql & "    + RIGHT('0000'+ CONVERT(VARCHAR, 店舗CD), 4)"
	xSql = xSql & "    + RIGHT('0000'+ CONVERT(VARCHAR, 部門CD), 4)"
    xSql = xSql & "    + RIGHT('0'   + CONVERT(VARCHAR, ISNULL(登録区分, 0)), 1) "
    xSql = xSql & "    + CASE "
    xSql = xSql & "      WHEN 発注分類CD IS NULL THEN RIGHT('0000'+ CONVERT(VARCHAR, ISNULL(発注分類CD, 9999)), 4) "
    xSql = xSql & "      WHEN 発注分類CD = 0 THEN RIGHT('0000'+ 9999, 4) "
    xSql = xSql & "      ELSE RIGHT ('0000' + CONVERT(VARCHAR, 発注分類CD), 4) "
    xSql = xSql & "      END 改頁項目 "
	xSql = xSql & "," & apintHyojijun & " 表示ﾌﾗｸﾞ "
	'バーコード出力時
    Select Case aplngOutputConf
    Case P_CON_OUTPUT_CONF_ENTRY_VARCODE_128
    	xSql = xSql & ", CASE WHEN 出力設定=2 THEN 企業食材CD ELSE '' END AS CODE128食材CD "
    Case P_CON_OUTPUT_CONF_ENTRY_VARCODE_JAN
	    xSql = xSql & ", CASE WHEN 出力設定=3 AND Len(企業食材CD) = 8 AND IsNumeric(企業食材CD) = 1 "
	    xSql = xSql & "  THEN Left(企業食材CD, 7) ELSE '' END AS JAN8食材CD"
	    xSql = xSql & ", CASE WHEN Len(企業食材CD) = 13 AND IsNumeric(企業食材CD) = 1 "
	    xSql = xSql & "  THEN Left(企業食材CD, 12) ELSE '' END AS JAN13食材CD"
    End Select
    xSql = xSql & ", CASE WHEN バーコード出力区分=0 THEN ''"
    xSql = xSql & "  ELSE CASE WHEN 発注分類CD > 0 THEN Right('0000' + Convert(Varchar,発注分類CD), 4)"
    xSql = xSql &	   " ELSE '' END END AS BarCode_発注分類CD " 
	xSql = xSql & ", CASE WHEN バーコード出力区分=1 THEN '' ELSE Right('0000' + Convert(Varchar,店舗CD), 4) END AS BarCode_店舗CD "
	xSql = xSql & ", CONVERT(VARCHAR, 大分類CD) + CONVERT(VARCHAR, 中分類CD) 大中分類CD "
    '出力単位
	xSql = xSql & "," & apintShuturyokuTanni & " 出力単位 "
	xSql = xSql & ", '" & apstrLogName & "' AS プログラムID "
	xSql = xSql & "  FROM SVG_棚卸記入表2015 WITH(NOLOCK) "
	xSql = xSql & "  WHERE SESSIONID='" & Session.SessionID & "' "
	xSql = xSql & "  AND 作成日時='" & apstrWorkCreateDate & "' "
	xSql = xSql & "  ORDER BY 改頁項目 " '企業CD,店舗CD,部門CD,発注分類CD,登録区分
	'ソート順
    Select Case apintHyojijun
    Case P_CON_HYOJIJUN_HACCHUBUNRUI
    	'発注分類優先順
        xSql = xSql & ", 優先順位 "
    Case P_CON_HYOJIJUN_SHOKUZAI_CODE
    	'食材コード順
    Case P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU
    	'食材大分類/中分類順
	    xSql = xSql & ", 大分類CD "
	    xSql = xSql & ", 中分類CD "
    End Select
	xSql = xSql & ", 企業食材CD "
	xSql = xSql & ", 変換倍率, 単位CD, 単位名称"
    
    '--------------------------------------------------------
    ' データ存在チェック
    '-------------------------------------------------------


    xResultCode = cfIsExistData_CPT(xSql, Nothing, "asMain_Preview(kensakuAjax_preview.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
        Exit Sub
    Case Else
        'SQL_NG
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Exit Sub
    End Select

    '--------------------------------------------------------
    ' 帳票出力処理実行
    '--------------------------------------------------------
    Set xobjSvfAccessor = New SvfAccessor
    xobjSvfAccessor.pLayoutFileName = apstrPdfType & ".xml"
    xobjSvfAccessor.pSql = xSql
    xobjSvfAccessor.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
    xobjSvfAccessor.AddItemAssign "指定基準日"   , Left(apstrdateKijunDate, 4) & "年" & Mid(apstrdateKijunDate, 6, 2) & "月" & Right(apstrdateKijunDate, 2) & "日" & "(" & Left(WeekdayName(Weekday(apstrdateKijunDate)), 1) & ")"
    xobjSvfAccessor.AddItemAssign "単価単位使用区分"     , aplngTankaTaniUseKubun
    xobjSvfAccessor.AddItemAssign "半製品区分"           , apintHanseihinKubun
    xobjSvfAccessor.AddItemAssign "半製品区分帳票表示"   , aplngShowHanseihinKubun
    xobjSvfAccessor.AddItemAssign "経費科目食材"         , apintIncludeKeihiKamokuShokuzai
    xobjSvfAccessor.AddItemAssign "経費科目食材帳票表示" , aplngShowKeihiKamokuShokuzai
    apstrPdfName = xobjSvfAccessor.Execute()
    xWhichRpt = CLng(Request.QueryString("cboReport"))
    Call csOutputLogDebug("asMain_Preview(kensakuAjax_preview.asp)", err.Description & ":apstrPdfName=" & apstrPdfName & ",xWhichRpt=" & xWhichRpt, apblnConst_DebugMode)
    Set xobjSvfAccessor = Nothing
    
    '操作監視履歴(検索終了)
    If PG_KANSHI="ON" Then
        Call cfSrchWriteEndLog_Param(xstrWorkCreateDate)
    End If
    
    If apstrPdfName = "" Then
        '出力エラー
        apintResultCode = G_CON_RESULT_CODE_REPORT_SERVER_ERROR
        Call csInsErrRepLog(err.Description,err.number)
        Call csInsErrLog(1,err.Description)
    Else
        '正常終了
        apstrMessage = ""
    End If
    
End Sub


Sub asCreateJSON_Preview()
'************************************************************************
'*  関数名      : Sub asCreateJSON_Preview()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xMessage
    Select Case apintResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        'メッセージなし
        xMessage = ""
    Case G_CON_RESULT_CODE_NO_DATA
        '"検索データはありませんでした。"
        xMessage = MSG_INF007
    Case G_CON_RESULT_CODE_REPORT_SERVER_ERROR
        'ﾓﾆﾀﾛｸﾞ
    	Call csMonitorLog("kensakuAjax_preview.asp", "asErrEnd" & vbCrLf)
        '"エラー: ReportServer() の実行に失敗しました。 レポートを作成できません。<br>詳細は、サーバーのアプリケーションイベントログを確認してください。"
        xMessage = MSG_ERR055
    Case G_CON_RESULT_CODE_NG
        'サーバーエラーです。
        xMessage = MSG_ERR057
    Case Else
        '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
        xMessage = MSG_ERR001
    End Select
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "intResultCode"    : <% cwStr(apintResultCode) %>
,"strMessage"       : "<% Response.Write xMessage %>"
,"strPdfType"       : "<% cwStr(apstrPdfType) %>"
,"strPdfName"       : "<% cwStr(apstrPdfName) %>"
}
<%
End Sub
%>
