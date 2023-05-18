<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tjr350/include_ajax.asp"-->
<%
'************************************************************************
'*  ファイル名  : kensakuAjax_SearchExecute.asp
'*  機能概要    : プレビュー/ダウンロード実行処理
'*  備考        : 検索画面からの実行処理
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'*              : Rev 23.5.09 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'************************************************************************
Dim apintKoumokuSelectCnt       '全出力項目リスト件数
Dim apstrShoriId                '処理ID
Dim apstrRirekiId               '履歴ID
Dim apstrMessage
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Response.Status = "error"
        Response.End
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    agstrLogName            = apRequestDataMap.GetStr("strLogName")
    apstrSessionId          = Session.SessionID
    apstrWorkCreateDate     = cfSetDatetime()
    apstrServerName         = cfGetServerName()
    apstrSabunRirekiId      = apRequestDataMap.GetLng("hidSabunRirekiId",0)

    aplngFormatPage       = apRequestDataMap.GetLng("hidFormatPage",P_CON_FORMAT_PAGE_PAGENUM_AND_ALLPAGENUM)
    aplngFormatDate       = apRequestDataMap.GetLng("hidFormatDate",P_CON_FORMAT_DATE_NENGAPPI)
    aplngFormatTime       = apRequestDataMap.GetLng("hidFormatTime",P_CON_FORMAT_TIME_HH24MM)

    aplngOutputExtensionKubun = apRequestDataMap.GetLng("lngOutputExtensionKubun",P_CON_OUTPUT_EXTENSION_KUBUN_PDF)
    aplngShoriKubun           = apRequestDataMap.GetLng("lngShoriKubun",P_CON_SHORI_KUBUN_ZENKEN)

    aplbltextNohinYoteiDate   = apRequestDataMap.GetStrNullToDefault("hidlbltextNohinYoteiDate","納品予定日")
    apdateNouhinYoteiDateFrom = apRequestDataMap.GetStr("dateNouhinYoteiDateFrom")
    apdateNouhinYoteiDateTo   = apRequestDataMap.GetStr("dateNouhinYoteiDateTo")
    aplngKigyoCode            = apRequestDataMap.GetLng("lngKigyo",0)
    apstrKigyoName            = apRequestDataMap.GetStr("strKigyoName")

    aplngSabunOutput          = apRequestDataMap.GetLng("lngSabunOutput",P_CON_SABUN_OUTPUT_ALL)
    aplngDispJoken            = apRequestDataMap.GetLng("lngDispJoken",P_CON_DISP_JOKEN_TENPO)
    If aplngSabunOutput = P_CON_SABUN_OUTPUT_ALL AND aplngDispJoken = P_CON_DISP_JOKEN_TENPO Then
        '表示条件が店舗別の場合は、出力条件は店舗単位固定
        aplngOutputKubun          = P_CON_OUTPUT_KUBUN_TENPO
    Else
        aplngOutputKubun          = apRequestDataMap.GetLng("lngOutputKubun",P_CON_OUTPUT_KUBUN_KIGYO)
    End If
    aplngDispTanni            = apRequestDataMap.GetLng("lngDispTanni",P_CON_DISP_TANNI_TANKA)

    aplngDispSearchOptionFlg  = apRequestDataMap.GetLng("lngDispSearchOptionFlg",P_CON_DISP_SEARCH_OPTION_OFF)

    apblnEigyoshoResultFlg    = apRequestDataMap.GetBool("blnEigyoshoResultFlg")
    aplngSelectEigyoshoCd     = apRequestDataMap.GetStr("idEigyoshoSelector")
    
    If aplngDispSearchOptionFlg = P_CON_DISP_SEARCH_OPTION_ON Then
    '検索オプションが開いていた時のみ以下の値を取得
        apstrGyoshaShokuzaiCodeFrom   = apRequestDataMap.GetStr("strGyoshaShokuzaiCodeFrom")
        apstrGyoshaShokuzaiCodeTo     = apRequestDataMap.GetStr("strGyoshaShokuzaiCodeTo")
        apstrGyoshaShokuzaiCode       = apRequestDataMap.GetStr("strGyoshaShokuzaiCode")
        
        '業者食材コード 指定区分に関しては、実際の指定が無かった場合は「指定無し」区分をセットする
        aplngGyoshaShokuzaiCodeMethod = apRequestDataMap.GetLng("lngGyoshaShokuzaiCodeShiteiMethod",G_CON_SHITEI_METHOD_VALUE)
        Select Case aplngGyoshaShokuzaiCodeMethod
        Case G_CON_SHITEI_METHOD_VALUE , G_CON_SHITEI_METHOD_PREFIX_SEARCH
            If apstrGyoshaShokuzaiCodeFrom = "" Then
                aplngGyoshaShokuzaiCodeMethod = P_CON_SHITEI_METHOD_NO_SHITEI
            End If
        Case G_CON_SHITEI_METHOD_MULTIPLE
            If apstrGyoshaShokuzaiCode = "" Then
                aplngGyoshaShokuzaiCodeMethod = P_CON_SHITEI_METHOD_NO_SHITEI
            End If
        Case Else
            If apstrGyoshaShokuzaiCodeFrom = "" And apstrGyoshaShokuzaiCodeTo = "" Then
                aplngGyoshaShokuzaiCodeMethod = P_CON_SHITEI_METHOD_NO_SHITEI
            End If
        End Select

        apstrGyoshaShokuzaiName       = apRequestDataMap.GetStr("strGyoshaShokuzaiName")

        aplngHaisouRouteGroup         = apRequestDataMap.GetLng("lngHaisouRouteGroupCode",0)
        aplngHaisouRoute              = apRequestDataMap.GetLng("lngHaisouRouteCode",0)
        aplngShiwakeGroup             = apRequestDataMap.GetLng("lngShiwakeGroupCode",0)

        aplngKaiPageHaisouPattern     = apRequestDataMap.GetLng("intKaiPageHaisouPattern",P_CON_KAI_PAGE_HAISOU_PATTERN_OFF)
        aplngHaisouPatternCode        = apRequestDataMap.GetLng("lngHaisouPatternCode",P_CON_HAISOU_SELECT_NO_SELECT_CODE)
    
        apstrHaisouRouteGroupName     = apRequestDataMap.GetStr("strHaisouRouteGroupName")
        apstrHaisouRouteName          = apRequestDataMap.GetStr("strHaisouRouteName")
        apstrShiwakeGroupName         = apRequestDataMap.GetStr("strShiwakeGroupName")
        apstrHaisouPatternCodeName    = apRequestDataMap.GetStr("strHaisouPatternCodeName")
    Else
    '検索オプションが閉じていた場合は検索指定が無かったものと判断し、全て初期値をセットする
        aplngGyoshaShokuzaiCodeMethod = P_CON_SHITEI_METHOD_NO_SHITEI
        apstrGyoshaShokuzaiCodeFrom   = ""
        apstrGyoshaShokuzaiCodeTo     = ""
        apstrGyoshaShokuzaiCode       = ""
        apstrGyoshaShokuzaiName       = ""

        aplngHaisouRouteGroup         = 0
        aplngHaisouRoute              = 0
        aplngShiwakeGroup             = 0

        aplngKaiPageHaisouPattern     = P_CON_KAI_PAGE_HAISOU_PATTERN_OFF
        aplngHaisouPatternCode        = P_CON_HAISOU_SELECT_NO_SELECT_CODE
    
        apstrHaisouRouteGroupName     = ""
        apstrHaisouRouteName          = ""
        apstrShiwakeGroupName         = ""
        apstrHaisouPatternCodeName    = ""
    End If

    apstrMessage = ""    
    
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
        apstrMessage = MSG_ERR001
    End If
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    Response.Write "{""strMessage"" : """ & apstrMessage & """"
    Response.Write ",""strShoriId"" : """ & apstrShoriId & """"
    Response.Write "}"
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
    Dim xIsFirst
    Dim xIdx
 
    '--------------------------------------------------
    ' 検索条件等を履歴ログテーブルに登録
    '     ・[L_受注予定検索実行履歴]
    '     ・[L_受注予定検索実行履歴_検索条件]
    '     ・[L_受注予定検索実行履歴_入力コード]
    '--------------------------------------------------
    If Not afInsertHistoryDataFromDisplay(apstrRirekiId) Then
        apstrMessage = MSG_ERR001
        Exit Sub
    End If

    '--------------------------------------------------
    ' 検索の実行状況について実行ログテーブルへ登録
    '     ・[L_受注予定出力ログ]
    '--------------------------------------------------
    If Not afInsertLogTable(apstrSessionId,apstrWorkCreateDate,apstrServerName,aplngShoriKubun,aplngOutputExtensionKubun,apstrRirekiId,apstrShoriId) Then
        apstrMessage = MSG_ERR001
        Exit Sub
    End If
    
    '--------------------------------------------------
    ' バッチ処理EXEを実行
    '--------------------------------------------------
    If Not afExecuteBatch(apstrShoriId) Then
        apstrMessage = MSG_ERR001
        Exit Sub
    End If
    
    
End Sub

Function afInsertHistoryDataFromDisplay(ByRef rstrRirekiId)
'************************************************************************
'*  関数名      : Function afInsertHistoryDataFromDisplay
'*  機能概要    : 入力された検索条件のワークテーブル登録処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
    Dim xParameterList
    Dim xSql
    Dim xResultCode
    Dim xRcdCount
    Dim xIdx
    Dim xSelChiku
	Dim xTemp
	    	
	afInsertHistoryDataFromDisplay = False
    
    '[L_受注予定検索実行履歴]の登録
    If Not afInsertHistoryDataFromDisplay_Main(rstrRirekiId) Then
        Exit Function
    End If
    
    '[L_受注予定検索実行履歴_検索条件]の登録
    If Not afInsertHistoryDataFromDisplay_KensakuJoken(rstrRirekiId) Then
        Exit Function
    End If
    
    '[L_受注予定検索実行履歴_入力コード]の登録(業者コードが[複数指定]の場合)
	If aplngGyoshaShokuzaiCodeMethod = G_CON_SHITEI_METHOD_MULTIPLE Then
        If Not afInsertHistoryDataFromDisplay_InputCode(rstrRirekiId) Then
            Exit Function
        End If
	End If

	afInsertHistoryDataFromDisplay = True
	
End Function

Function afInsertHistoryDataFromDisplay_Main(ByRef rstrRirekiId)
'************************************************************************
'*  関数名      : Function afInsertHistoryDataFromDisplay_Main
'*  機能概要    : L_受注予定検索実行履歴への登録処理
'*  引数        : rstrRirekiId : 発行履歴ID(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xRcdCount

    afInsertHistoryDataFromDisplay_Main = False

	Set xParameterList = New ParameterList
	xSql = ""
    
    xSql = xSql & "INSERT INTO [L_受注予定検索実行履歴] ( "
    xSql = xSql & "    [検索実行ﾕｰｻﾞ仕入先CD] "
    xSql = xSql & "  , [検索実行ﾕｰｻﾞ営業所CD] "
    xSql = xSql & "  , [検索実行ﾕｰｻﾞID] "
    xSql = xSql & "  , [作成日時] "
    xSql = xSql & "  , [納品日From] "
    xSql = xSql & "  , [企業CD] "
    xSql = xSql & "  , [企業名称] "
    xSql = xSql & "  , [表示条件] "
    xSql = xSql & "  , [出力区分] "
    xSql = xSql & "  , [表示単位] "
    xSql = xSql & "  , [差分出力] "
    xSql = xSql & "  , [食材コード区分] "
    xSql = xSql & "  , [食材コードFrom] "
    xSql = xSql & "  , [食材コードTo] "
    xSql = xSql & "  , [食材名称] "
    xSql = xSql & "  , [配送ルートグループ] "
    xSql = xSql & "  , [配送ルート] "
    xSql = xSql & "  , [仕分グループ] "
    xSql = xSql & "  , [配送パターン] "
    xSql = xSql & "  , [改ページ区分] "
    xSql = xSql & "  , [差分履歴ID] "
    xSql = xSql & "  , [削除ﾌﾗｸﾞ] "
    xSql = xSql & ") "
    xSql = xSql & "VALUES ( "
    xSql = xSql & " ?"
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'<検索実行ﾕｰｻﾞ仕入先CD, numeric(8,0)>"
    xSql = xSql & ",?"
    If apblnEigyoshoResultFlg <> "" Then
        Call xParameterList.AddNumeric(aplngSelectEigyoshoCd, 4, 0)	    '<選択営業所CD, numeric(4,0)>"
    Else
        Call xParameterList.AddNumeric(aplngLogonEigyoshoCd, 4, 0)	    '<検索実行ﾕｰｻﾞ営業所CD, numeric(4,0)>"
    End If
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)	            '<検索実行ﾕｰｻﾞID , varchar(8)>"
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '<作成日時, varchar(19)>
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apdateNouhinYoteiDateFrom, 10)	'<納品日From , varchar(10)>"
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)	        '<企業CD, numeric(8,0)>"
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apstrKigyoName, 50)	            '<企業名称, varchar(50)>"
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(aplngDispJoken, 1, 0)	        '<表示条件, numeric(1,0)>"
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(aplngOutputKubun, 1, 0)	        '<出力区分, numeric(1,0)>"
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(aplngDispTanni, 1, 0)	        '<表示単位, numeric(1,0)>"
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(aplngSabunOutput, 1, 0)	        '<差分出力, numeric(1,0)>"
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(aplngGyoshaShokuzaiCodeMethod, 1, 0)	 '<食材コード区分, numeric(1,0)>"
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apstrGyoshaShokuzaiCodeFrom, 13)	'<食材コードFrom , varchar(13)>"
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apstrGyoshaShokuzaiCodeTo, 13)	'<食材コードTo   , varchar(13)>"
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apstrGyoshaShokuzaiName, 50)	    '<食材名称   , varchar(50)>"
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(aplngHaisouRouteGroup, 4, 0)	 '<配送ルートグループ, numeric(4,0)>"
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(aplngHaisouRoute, 4, 0)	     '<配送ルート, numeric(4,0)>"
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(aplngShiwakeGroup, 4, 0)	     '<仕分グループ, numeric(4,0)>"
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(aplngHaisouPatternCode, 4, 0) '<配送パターン, numeric(4,0)>"
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(aplngKaiPageHaisouPattern, 1, 0)	 '<改ページ区分, numeric(1,0)>"
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(apstrSabunRirekiId, 32, 0)	     '<差分履歴ID, numeric(32,0)>"
    xSql = xSql & ",0"                                               '<削除ﾌﾗｸﾞ , numeric(1,0) >"
    xSql = xSql & ") "
    
    'INSERT実行
    xDBResult = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsertHistoryDataFromDisplay_Main(kensakuAjax_SearchExecute.asp)", agstrLogName, agblnDebugMode)
    Select Case xDBResult
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xDBResult) Then
        Else
        End If
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End Select
    xParameterList.Clear()


    'SQL文(IDの取得)
    xSql = "SELECT"
    xSql = xSql & " @@IDENTITY"
    xSql = xSql & " FROM [L_受注予定検索実行履歴]"
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afInsertHistoryDataFromDisplay_Main(kensakuAjax_SearchExecute.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rstrRirekiId = CStr(xDBResult.FirstData)
    Case Else
        'SQL_NG & SQL_DATA_NONE
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing  

    afInsertHistoryDataFromDisplay_Main = True

End Function



Function afInsertHistoryDataFromDisplay_KensakuJoken(ByVal vstrRirekiId)
'************************************************************************
'*  関数名      : Function afInsertHistoryDataFromDisplay_KensakuJoken
'*  機能概要    : L_受注予定検索実行履歴_検索条件への登録処理
'*  引数        : rstrRirekiId : 履歴ID
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
    Dim xHyojiId
    Dim xValue
    Dim xTempArr
    Dim xIsJokenShitei

    afInsertHistoryDataFromDisplay_KensakuJoken = False
    
    '---納品予定日
    xHyojiId = P_CON_HYOJI_ID_NOHIN_YOTEI_DATE
    xValue = Format(apdateNouhinYoteiDateFrom,"yyyy年mm月dd日") & " ～ " &  Format(apdateNouhinYoteiDateTo,"yyyy年mm月dd日")
    If Not afInsertKensakuJokenF(vstrRirekiId,xHyojiId,aplbltextNohinYoteiDate,xValue) Then
        Exit Function
    End If
    
    '---企業名
    xHyojiId = P_CON_HYOJI_ID_KIGYO_NAME
    If Not afInsertKensakuJokenF(vstrRirekiId,xHyojiId,"企業名",apstrKigyoName) Then
        Exit Function
    End If
    
    '---表示条件
    xHyojiId = P_CON_HYOJI_ID_DISP_JOKEN
    Select Case aplngDispJoken
    Case P_CON_DISP_JOKEN_TENPO
        xValue = "店舗別"
    Case P_CON_DISP_JOKEN_SHOKUZAI
        xValue = "食材別"
    Case ELSE
        xValue = "分類別"
    End Select
    If Not afInsertKensakuJokenF(vstrRirekiId,xHyojiId,"表示条件",xValue) Then
        Exit Function
    End If
    
    '---出力区分
    xHyojiId = P_CON_HYOJI_ID_OUTPUT_KUBUN
    Select Case aplngOutputKubun
    Case P_CON_OUTPUT_KUBUN_KIGYO
        xValue = "企業単位"
    Case ELSE
        xValue = "店舗単位"
    End Select
    If Not afInsertKensakuJokenF(vstrRirekiId,xHyojiId,"出力区分",xValue) Then
        Exit Function
    End If

    '---表示単位
    xHyojiId = P_CON_HYOJI_ID_DISP_TANNI
    Select Case aplngDispTanni
    Case P_CON_DISP_TANNI_TANKA
        xValue = "単価単位"
    Case ELSE
        xValue = "発注単位"
    End Select
    If Not afInsertKensakuJokenF(vstrRirekiId,xHyojiId,"表示単位",xValue) Then
        Exit Function
    End If

    '---差分出力
    xHyojiId = P_CON_HYOJI_ID_SABUN_OUTPUT
    Select Case aplngSabunOutput
    Case P_CON_SABUN_OUTPUT_ALL
        xValue = "全件を出力し差分を合計欄に出力"
    Case ELSE
        xValue = "差分のある食材のみを出力"
    End Select
    If Not afInsertKensakuJokenF(vstrRirekiId,xHyojiId,"差分出力",xValue) Then
        Exit Function
    End If

    '---業者食材CD
    xIsJokenShitei = False
    xHyojiId = P_CON_HYOJI_ID_GYOSHA_SHOKUZAI_CODE
    Select Case aplngGyoshaShokuzaiCodeMethod
    Case G_CON_SHITEI_METHOD_VALUE
        xValue = apstrGyoshaShokuzaiCodeFrom
        If xValue <> "" Then
            xIsJokenShitei = True
        End If
    Case G_CON_SHITEI_METHOD_MULTIPLE
        If apstrGyoshaShokuzaiCode <> "" Then
            xTempArr = Split(Replace(apstrGyoshaShokuzaiCode,vbCrLf,vbLf),vbLf)
            xValue = xTempArr(0)
            If UBound(xTempArr) > 0 Then
                xValue = xValue & "  他" & UBound(xTempArr) & "件"
            End If
            xIsJokenShitei = True
        End If
    Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
        If apstrGyoshaShokuzaiCodeFrom <> "" Then
            xValue = apstrGyoshaShokuzaiCodeFrom & "から始まる業者食材コード"
            xIsJokenShitei = True
        End If
    Case G_CON_SHITEI_METHOD_RANGE
        If apstrGyoshaShokuzaiCodeFrom <> "" Or apstrGyoshaShokuzaiCodeTo <> "" Then
            xValue = apstrGyoshaShokuzaiCodeFrom & " ～ " & apstrGyoshaShokuzaiCodeTo
            xIsJokenShitei = True
        End If
    End Select

    '条件が指定されている場合のみ登録
    If xIsJokenShitei Then
        If Not afInsertKensakuJokenF(vstrRirekiId,xHyojiId,"業者食材コード",xValue) Then
            Exit Function
        End If
    End If

    '---業者食材名称
    xHyojiId = P_CON_HYOJI_ID_GYOSHA_SHOKUZAI_NAME
    xValue = cfNullToDefault(apstrGyoshaShokuzaiName,"")
    If xValue <> "" Then
        If Not afInsertKensakuJokenF(vstrRirekiId,xHyojiId,"業者食材名称",xValue) Then
            Exit Function
        End If
    End If

    '---配送ルートグループ
    xHyojiId = P_CON_HYOJI_ID_HAISOU_ROUTE_GROUP
    xValue = cfNullToDefault(apstrHaisouRouteGroupName,"")
    If aplngHaisouRouteGroup <> 0 Then
        If Not afInsertKensakuJokenF(vstrRirekiId,xHyojiId,"配送ルートグループ",xValue) Then
            Exit Function
        End If
    End If

    '---配送ルート
    xHyojiId = P_CON_HYOJI_ID_HAISOU_ROUTE
    xValue = cfNullToDefault(apstrHaisouRouteName,"")
    If aplngHaisouRoute <> 0 Then
        If Not afInsertKensakuJokenF(vstrRirekiId,xHyojiId,"配送ルート",xValue) Then
            Exit Function
        End If
    End If


    '---仕分グループ
    xHyojiId = P_CON_HYOJI_ID_SHIWAKE_GROUP
    xValue = cfNullToDefault(apstrShiwakeGroupName,"")
    If aplngShiwakeGroup <> 0 Then
        If Not afInsertKensakuJokenF(vstrRirekiId,xHyojiId,"仕分グループ",xValue) Then
            Exit Function
        End If
    End If

    '---配送パターン
    xHyojiId = P_CON_HYOJI_ID_HAISOU_PATTERN
    xValue = cfNullToDefault(apstrHaisouPatternCodeName,"")
    If aplngHaisouPatternCode <> P_CON_HAISOU_SELECT_NO_SELECT_CODE Then
        If Not afInsertKensakuJokenF(vstrRirekiId,xHyojiId,"配送パターン",xValue) Then
            Exit Function
        End If
    End If

    '---改ページ
    xHyojiId = P_CON_HYOJI_ID_KAI_PAGE
    Select Case aplngKaiPageHaisouPattern
    Case P_CON_KAI_PAGE_HAISOU_PATTERN_OFF
        xValue = "配送パターンごとに改ページしない"
    Case ELSE
        xValue = "配送パターンごとに改ページする"
    End Select
    If Not afInsertKensakuJokenF(vstrRirekiId,xHyojiId,"改ページ",xValue) Then
        Exit Function
    End If

    afInsertHistoryDataFromDisplay_KensakuJoken = True

End Function

Function afInsertKensakuJokenF(ByVal vRirekiId , ByVal vHyojiId , ByVal vName , ByVal vValue)
'************************************************************************
'*  関数名      : Function afInsertKensakuJokenF
'*  機能概要    : [L_受注予定検索実行履歴_検索条件]へデータを1件登録
'*  引数        : ByVal vRirekiId  : 履歴ID
'*              : ByVal vHyojiId   : 表示ID
'*              : ByVal vName      : 検索条件名
'*              : ByVal vValue     : 検索条件値
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xSkipFlag
    Dim xParameterList
    Dim xDBResult

    afInsertKensakuJokenF = False

    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "INSERT INTO [L_受注予定検索実行履歴_検索条件] "
    xSql = xSql & "([履歴ID]"
    xSql = xSql & ",[表示ID]"
    xSql = xSql & ",[検索条件名]"
    xSql = xSql & ",[検索条件値]"
    xSql = xSql & ") VALUES ("
    xSql = xSql & " ?"
    Call xParameterList.AddNumeric(vRirekiId, 32, 0)
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(vHyojiId, 2, 0)
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(vName, 20)
    xSql = xSql & ",? "
    Call xParameterList.AddVarchar(vValue, 100)
    xSql = xSql & ")"
        
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertKensakuJokenF(kensakuAjax_SearchExecute.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afInsertKensakuJokenF = True

End Function


Function afInsertHistoryDataFromDisplay_InputCode(ByVal vstrRirekiId)
'************************************************************************
'*  関数名      : Function afInsertHistoryDataFromDisplay_InputCode
'*  機能概要    : L_受注予定検索実行履歴_入力コードへの登録処理
'*  引数        : vstrRirekiId : 履歴ID
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xIdx
    Dim xarrInputCode
    Dim xDBResult
    Dim xParameterList

    afInsertHistoryDataFromDisplay_InputCode = False

    xarrInputCode = Split(Replace(apstrGyoshaShokuzaiCode,vbCrLf,vbLf),vbLf)

    '入力コードが1件も無かった場合は以下のINSERTは行わない
    If UBound(xarrInputCode) < 0 Then
        afInsertHistoryDataFromDisplay_InputCode = True
        Exit Function
    End If
    
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & "INSERT INTO [L_受注予定検索実行履歴_検索条件_入力コード] "
    xSql = xSql & "([履歴ID]"
    xSql = xSql & ",[入力コード]"
    xSql = xSql & ") VALUES "
    
    '複数指定された分、業者食材コードを登録する
    For xIdx = 0 to UBound(xarrInputCode)
        If xIdx > 0 Then
            xSql = xSql & ","
        End If
        xSql = xSql & " ( ?"
        Call xParameterList.AddNumeric(vstrRirekiId, 32, 0)
        xSql = xSql & " , ? ) "
        Call xParameterList.AddVarchar(xarrInputCode(xIdx), 13)
    Next

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertHistoryDataFromDisplay_InputCode(kensakuAjax_SearchExecute.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

    afInsertHistoryDataFromDisplay_InputCode = True

End Function


%>
