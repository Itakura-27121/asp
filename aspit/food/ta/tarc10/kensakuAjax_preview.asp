<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************************
' INCLUDE (include_ajax.aspとsvfAccessor.aspとformat.aspと個別INCLUDEを記載すること)
'************************************************************************************
%>
<!--#INCLUDE FILE="../tarc10/include_ajax.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"--> <% 'SVF帳票操作クラスファイル %>
<!--#INCLUDE FILE="../../../food/common/format.asp"-->      <% 'svfAccessor.asp内で必須 %>
<%
Response.Clear()
'************************************************************************************
'*  ファイル名  : kensakuAjax_preview.asp
'*  機能概要    : 帳票出力処理時のajax処理
'*  備考        : このサンプルでは２つの帳票を１つのASPにまとめているが、
'*              : 帳票ごとにASPを分割してもよい。
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    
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
    apstrPdfType                = apRequestDataMap.GetStr("strPdfType")
    apstrPdfName                = ""
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    aplngResultCode             = G_CON_RESULT_CODE_SUCCESSFUL
    aplngFcMode                 = apRequestDataMap.GetLng("idSelect_Common_Mode", G_CON_FC_MODE_NORMAL)
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    aplngShiteiTani             = apRequestDataMap.GetLng("rdoDateJyoken", P_CON_DAY)
    aplngShiteiHani             = apRequestDataMap.GetLng("rdoDateKikan", P_CON_HANI)    
    apstrYearF                  = apRequestDataMap.GetStr("idFromYear")
    apstrMonthF                 = apRequestDataMap.GetStr("idFromMonth")
    apstrDayF                   = apRequestDataMap.GetStr("idFromDay")
    apstrYearT                  = apRequestDataMap.GetStr("idToYear")
    apstrMonthT                 = apRequestDataMap.GetStr("idToMonth")
    apstrDayT                   = apRequestDataMap.GetStr("idToDay")  
    aplngShuturyokuPattern      = apRequestDataMap.GetLng("rdoShuturyokuPattern", P_CON_JIKANTAI_BETU)
    aplngShuturyokuJun          = apRequestDataMap.GetLng("rdoShuturyokuJun", P_CON_CODE_JUN)
    aplngShuturyokuKbn          = apRequestDataMap.GetLng("rdoShuturyokuKbn", P_CON_CHIKU)
    aplngShuturyokuNaiyou       = apRequestDataMap.GetLng("rdoShuturyokuNaiyou", P_CON_MEISAI)
    aplngShuturyokuTaniKyakusuu = apRequestDataMap.GetLng("rdoKyakusuuShuturyokuTani", P_CON_KYAKUSUU_TANI_1)
    aplngShuturyokuTaniKingaku  = apRequestDataMap.GetLng("rdoKingakuShuturyokuTani", P_CON_KINGAKU_TANI_1000)
    apstrSelFromHour            = apRequestDataMap.GetStr("selFromH")
    apstrSelFromMin             = apRequestDataMap.GetStr("selFromM")
    apstrSelToHour              = apRequestDataMap.GetStr("selToH")
    apstrSelToMin               = apRequestDataMap.GetStr("selToM")    
    aplngSelKyakusou            = apRequestDataMap.GetStr("idKyakusouSelector")
    aplngSelKoumoku             = apRequestDataMap.GetLng("idKoumokuSelector", 0)
    aplngKigyoSelector          = apRequestDataMap.GetLng("idKigyoSelector",0)
    apstrChikuSelectorCsv       = apRequestDataMap.GetStr("idChikuSelector")
    apstrGyotaiSelectorCsv      = apRequestDataMap.GetStr("idGyotaiSelector")
    apstrTenpoSelectorCsv       = apRequestDataMap.GetStr("idTenpoSelector")
    aplngKessanMonth            = apRequestDataMap.GetStr("lngKessanMonth")
    aplngKessanDay              = apRequestDataMap.GetStr("lngKessanDay")
    aplngNendoFlg               = apRequestDataMap.GetLng("lngNendoFlg",0)
    aplngGatsudoFlg             = apRequestDataMap.GetLng("lngGatsudoFlg",0)

    '--------------------------------------------------
    ' メイン処理をする前の準備
    '--------------------------------------------------
    Call asPrepareAjaxMain()
        
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        '操作監視履歴作成処理（開始）
        Call cfSrchWriteLog_Param(apstrWorkCreateDate)
        
        'メイン処理呼び出し
        Call asAjaxMain()
        
        '操作監視履歴作成処理（終了）
        Call cfSrchWriteEndLog_Param(apstrWorkCreateDate)
        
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
'************************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql
    Dim xDBResult
    Dim xWhichRpt
    Dim xobjSvfAccessor
    
    If Not afCommonAjaxMain() Then
        Exit Sub
    End If

	'----------------------------------------------------------
	' カテゴリ別のとき16時間レイアウトか24時間レイアウトを判断
	'----------------------------------------------------------
    If aplngShuturyokuPattern = P_CON_KOUMOKU_BETU Then
        If Not afGetUriageMstKaishiShuuryou() Then
            Exit Sub
        End If
        If Not apblnCategoryLayoutFlg Then
            apstrPdfType = "tarc10_3"
        End If
    End If
    Call csCollectOperationLog("帳票出力")
    Call csWriteDebugLog("(kensakuAjax_preview.asp)", "apstrPdfType＝【" & apstrPdfType & "】")

	'----------------------------------------------
	' 企業情報をUPDATE(帳票用)
	'----------------------------------------------
    '店舗
    If Not afUpdateWork_Kigyo_Preview(P_CON_TENPO_UPDATE) Then
        Exit Sub
    End If
    '総合計
    If aplngShuturyokuKbn = P_CON_TENPO And aplngShuturyokuNaiyou <> P_CON_MEISAI Then
        If Not afUpdateWork_Kigyo_Preview(P_CON_SOUGOUKEI_UPDATE) Then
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
    ' 帳票出力処理実行
    '--------------------------------------------------------
    Set xobjSvfAccessor = New SvfAccessor
    xobjSvfAccessor.pLayoutFileName = apstrPdfType & ".xml"
    xobjSvfAccessor.pSql = xSql
    xobjSvfAccessor.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
    If aplngShuturyokuPattern <> P_CON_KOUMOKU_BETU Then
        Dim xTitle
        Dim xLabel
        Dim xMessage
        Select Case aplngShuturyokuPattern
        Case P_CON_JIKANTAI_BETU
            xTitle   = "時間帯別客層売上"
            xLabel   = "時間帯"
            xMessage = "※構成比は「時間別売上」に対する実績の比率です。「時間別売上」のデータがないときは0となります。"
        Case P_CON_JIKAN_BETU
            xTitle   = "時間別客層売上"
            xLabel   = "時間帯"
            xMessage = "※構成比は「時間別売上」に対する実績の比率です。「時間別売上」のデータがないときは0となります。"
        Case P_CON_KYAKUSOU_BETU
            xTitle   = "時間別客層売上(客層)"
            xLabel   = "客層"
            xMessage = "※構成比は「客層別売上」に対する実績の比率です。「客層別売上」のデータがないときは0となります。"
        End Select
        xobjSvfAccessor.AddItemAssign "帳票タイトル", xTitle
        xobjSvfAccessor.AddItemAssign "出力パターンラベル", xLabel
        xobjSvfAccessor.AddItemAssign "文言", xMessage
    End If
    Dim xlblTaishoubi
    Select Case aplngShiteiTani
    Case P_CON_YEAR
        xlblTaishoubi = "対象年"
    Case P_CON_MONTH
        xlblTaishoubi = "対象月"
    Case P_CON_DAY
        xlblTaishoubi = "対象日"
    End Select
    xobjSvfAccessor.AddItemAssign "対象期間", xlblTaishoubi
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
'************************************************************************************
'*  関数名      : Function afGetSQL_ForPDF()
'*  機能概要    : ワーク抽出ＳＱＬ構築
'*  引数        : 無し
'*  戻り値      : ワーク抽出ＳＱＬ
'*  備考        : ワーク抽出SQLはSVFに渡すため、パラメータ化クエリを使わない。
'*              : また、SQLが長すぎるとエラーとなるため"*"を活用すること。
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql
    Dim xIdx
    xSql = ""
    Select Case apstrPdfType
    Case "tarc10_1"
        xSql = xSql & " SELECT"
        xSql = xSql & " *"
        If (aplngShuturyokuKbn = P_CON_CHIKU Or aplngShuturyokuKbn = P_CON_GYOTAI) And aplngShuturyokuNaiyou = P_CON_GOUKEI Then
            Select Case aplngShuturyokuPattern
            Case P_CON_JIKANTAI_BETU
                xSql = xSql & ", RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,上位CD), 4)+LEFT(出力パターン_キー項目, 2) AS 改ページキー"
            Case P_CON_JIKAN_BETU
                xSql = xSql & ", RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,上位CD), 4) AS 改ページキー"
            Case P_CON_KYAKUSOU_BETU
                xSql = xSql & ", RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,上位CD), 4)+LEFT(出力パターン_キー項目, 8) AS 改ページキー"
            End Select
        Else
            Select Case aplngShuturyokuPattern
            Case P_CON_JIKANTAI_BETU
                xSql = xSql & ", RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4)+LEFT(出力パターン_キー項目, 2) AS 改ページキー"
            Case P_CON_JIKAN_BETU
                xSql = xSql & ", RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) AS 改ページキー"
            Case P_CON_KYAKUSOU_BETU
                xSql = xSql & ", RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4)+LEFT(出力パターン_キー項目, 8) AS 改ページキー"
            End Select
        End If
        If apblnIsTenpo Then
            xSql = xSql & "," & P_CON_TENPO & " AS 出力区分"
        Else
            xSql = xSql & "," & aplngShuturyokuKbn & " AS 出力区分"
        End If
        xSql = xSql & "," & aplngShuturyokuPattern & " AS 出力ﾊﾟﾀｰﾝ"
        Select Case aplngShuturyokuJun
        Case P_CON_CODE_JUN
            xSql = xSql & ",'コード順' AS 出力順"
            If aplngShuturyokuPattern = P_CON_KYAKUSOU_BETU Then
                xSql = xSql & ",'時間順' AS 出力順"
            End If
        Case P_CON_KUMISUU_JUN
            xSql = xSql & ",'組数順' AS 出力順"
        Case P_CON_KYAKUSUU_JUN
            xSql = xSql & ",'客数順' AS 出力順"
        Case P_CON_KINGAKU_JUN
            xSql = xSql & ",'金額順' AS 出力順"
        End Select
        xSql = xSql & " FROM SVA_時間別客層売上 WITH(NOLOCK)"
        xSql = xSql & " WHERE [SESSIONID] = '" & Session.SessionID & "'"
        xSql = xSql & " AND [作成日時] = '" & apstrWorkCreateDate & "'"
        xSql = xSql & " AND [サーバー名] = '" & apstrServerName & "'"
        If apstrSourceId = "btnOutPDFSelect" Then
            If aplngSelTenpoCD <> P_CON_SOUGOUKEI Then
                xSql = xSql & " AND 企業CD = " & aplngSelKigyoCD
            End If
            If (aplngShuturyokuKbn = P_CON_CHIKU Or aplngShuturyokuKbn = P_CON_GYOTAI) And aplngShuturyokuNaiyou = P_CON_GOUKEI Then
                xSql = xSql & " AND 上位CD = " & aplngSelJouiCD
            Else
                xSql = xSql & " AND 店舗CD = " & aplngSelTenpoCD
            End If
        End If
        If apstrSourceId = "" And aplngShuturyokuKbn = P_CON_TENPO And aplngShuturyokuNaiyou = P_CON_GOUKEI Then
            xSql = xSql & " AND 店舗CD = 99999"
        End If
        xSql = xSql & " ORDER BY 企業CD"
        If (aplngShuturyokuKbn = P_CON_CHIKU Or aplngShuturyokuKbn = P_CON_GYOTAI) And aplngShuturyokuNaiyou = P_CON_GOUKEI Then
            xSql = xSql & ",上位CD"
        Else
            xSql = xSql & ",店舗CD"
        End If
        Select Case aplngShuturyokuPattern
        Case P_CON_JIKANTAI_BETU
            xSql = xSql & ",LEFT(出力パターン_キー項目, 2)"'時間帯出力順
            xSql = xSql & ",CASE WHEN LEN(出力パターン_キー項目) = 11 THEN 0 ELSE 1 END"'合計行は一番上
            Select Case aplngShuturyokuJun
            Case P_CON_KUMISUU_JUN
                xSql = xSql & ",組数 DESC"
            Case P_CON_KYAKUSUU_JUN
                xSql = xSql & ",客数 DESC"
            Case P_CON_KINGAKU_JUN
                xSql = xSql & ",金額 DESC"
            End Select
            xSql = xSql & ",RIGHT(出力パターン_キー項目, 8)"'客層CD順
        Case P_CON_JIKAN_BETU
            xSql = xSql & ",CASE WHEN LEN(出力パターン_キー項目) = 9 THEN 0 ELSE 1 END"'合計行は一番上
            Select Case aplngShuturyokuJun
            Case P_CON_KUMISUU_JUN
                xSql = xSql & ",組数 DESC"
            Case P_CON_KYAKUSUU_JUN
                xSql = xSql & ",客数 DESC"
            Case P_CON_KINGAKU_JUN
                xSql = xSql & ",金額 DESC"
            End Select
            xSql = xSql & ",出力パターン_キー項目"'客層CD順
        Case P_CON_KYAKUSOU_BETU
            xSql = xSql & ",LEFT(出力パターン_キー項目, 8)"'客層CD順
            xSql = xSql & ",CASE WHEN LEN(出力パターン_キー項目) = 11 THEN 0 ELSE 1 END"'合計行は一番上
            Select Case aplngShuturyokuJun
            Case P_CON_KUMISUU_JUN
                xSql = xSql & ",組数 DESC"
            Case P_CON_KYAKUSUU_JUN
                xSql = xSql & ",客数 DESC"
            Case P_CON_KINGAKU_JUN
                xSql = xSql & ",金額 DESC"
            End Select
            xSql = xSql & ",RIGHT(出力パターン_キー項目, 4)"'時間順
        End Select
    Case "tarc10_2","tarc10_3"
        xSql = xSql & " SELECT"
        xSql = xSql & " MAIN.*"
        If (aplngShuturyokuKbn = P_CON_CHIKU Or aplngShuturyokuKbn = P_CON_GYOTAI) And aplngShuturyokuNaiyou = P_CON_GOUKEI Then
            xSql = xSql & ", RIGHT('00000000' + CONVERT(Varchar,MAIN.企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,MAIN.上位CD), 4)+LEFT(CONVERT(VARCHAR, MAIN.項目CD), 1) AS 改ページキー"
        Else
            xSql = xSql & ", RIGHT('00000000' + CONVERT(Varchar,MAIN.企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,MAIN.店舗CD), 4)+LEFT(CONVERT(VARCHAR, MAIN.項目CD), 1) AS 改ページキー"
        End If
        If apblnIsTenpo Then
            xSql = xSql & "," & P_CON_TENPO & " AS 出力区分"
        Else
            xSql = xSql & "," & aplngShuturyokuKbn & " AS 出力区分"
        End If
        For xIdx = 0 To 23
            xSql = xSql & ",CASE WHEN 開始時間+" & xIdx & " >=24 THEN 開始時間+" & xIdx & "-24 ELSE 開始時間+" & xIdx & " END AS 時間_" & xIdx
        Next
        xSql = xSql & " FROM SVA_時間別客層売上_項目別 MAIN WITH(NOLOCK)"
        xSql = xSql & " WHERE [SESSIONID] = '" & Session.SessionID & "'"
        xSql = xSql & " AND [作成日時] = '" & apstrWorkCreateDate & "'"
        xSql = xSql & " AND [サーバー名] = '" & apstrServerName & "'"
        If apstrSourceId = "btnOutPDFSelect" Then
            If aplngSelTenpoCD <> P_CON_SOUGOUKEI Then
                xSql = xSql & " AND MAIN.企業CD = " & aplngSelKigyoCD
            End If
            If (aplngShuturyokuKbn = P_CON_CHIKU Or aplngShuturyokuKbn = P_CON_GYOTAI) And aplngShuturyokuNaiyou = P_CON_GOUKEI Then
                xSql = xSql & " AND MAIN.上位CD = " & aplngSelJouiCD
            Else
                xSql = xSql & " AND MAIN.店舗CD = " & aplngSelTenpoCD
            End If
        End If
        If apstrSourceId = "" And aplngShuturyokuKbn = P_CON_TENPO And aplngShuturyokuNaiyou = P_CON_GOUKEI Then
            xSql = xSql & " AND MAIN.店舗CD = 99999"
        End If
        xSql = xSql & " ORDER BY MAIN.企業CD"
        If (aplngShuturyokuKbn = P_CON_CHIKU Or aplngShuturyokuKbn = P_CON_GYOTAI) And aplngShuturyokuNaiyou = P_CON_GOUKEI Then
            xSql = xSql & ",MAIN.上位CD"
        Else
            xSql = xSql & ",MAIN.店舗CD"
        End If
        xSql = xSql & ",LEFT(CONVERT(VARCHAR, MAIN.項目CD), 1)"'項目CD順
        xSql = xSql & ",CASE WHEN RIGHT(CONVERT(VARCHAR, MAIN.項目CD), 1) = '9' THEN 0 ELSE 1 END"'合計行は一番上
        xSql = xSql & ",MAIN.客層CD"'客層CD順
    End Select
    
    afGetSQL_ForPDF = xSql
    
End Function

Sub asCreateJSON_Preview()
'************************************************************************************
'*  関数名      : Sub asCreateJSON_Preview()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xMessage
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        'メッセージなし
        xMessage = ""
    Case G_CON_RESULT_CODE_NO_DATA
        '"検索データはありませんでした。"
        xMessage = MSG_INF007
	Case P_CON_RESULT_CODE_JIKANTAI_MST_SOUI_ARI
		'時間帯の設定が異なりますので合計は表示できません。<br>同一条件になるように条件を絞って検索してください。
		xMessage = MSG_ERR029
	Case P_CON_RESULT_CODE_URIAGEKIHON_MST_SOUI_ARI
		xMessage = "売上基本マスタの設定が異なりますので合計は表示できません。<br>同一条件になるように条件を絞って検索してください。"
	Case P_CON_RESULT_CODE_SANSHOUKIKAN_GAI
		xMessage = "参照期間外です。<br>年度：" & CStr(apstrSanshoNendo) & "、月度：" & apstrSanshoGatudo & "、日：" & apstrSanshoDay & "以降のデータが参照可能です。"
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
    
    Dim xstrTitleBrowser
    Select Case aplngShuturyokuPattern
    Case P_CON_JIKANTAI_BETU
        xstrTitleBrowser = "時間帯別客層売上"
    Case P_CON_JIKAN_BETU
        xstrTitleBrowser = "時間別客層売上"
    Case P_CON_KYAKUSOU_BETU
        xstrTitleBrowser = "時間別客層売上(客層)"
    Case P_CON_KOUMOKU_BETU
        xstrTitleBrowser = "時間別客層売上(カテゴリ)"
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
,"strTitleBrowser"  : "<% cwStr(xstrTitleBrowser) %>"
}
<%
End Sub
%>
