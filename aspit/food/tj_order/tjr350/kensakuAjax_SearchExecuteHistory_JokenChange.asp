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
'*  ファイル名  : kensakuAjax_SearchExecuteHistory_JokenChange.asp
'*  機能概要    : 「検索条件画面に戻る」(反映)ボタンのクリック時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'*              : Rev 23.5.09 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'************************************************************************
Const IDX_RIREKI_ID           = 0
Const IDX_CREATE_DATE         = 1
Const IDX_NOHINBI_FROM        = 2
Const IDX_KIGYO_CODE          = 3
Const IDX_DISP_JOKEN          = 4
Const IDX_OUTPUT_JOKEN        = 5
Const IDX_DISP_TANNI          = 6
Const IDX_SABUN_OUTPUT        = 7
Const IDX_SHOKUZAI_CODE_KUBUN = 8
Const IDX_SHOKUZAI_CODE_FROM  = 9
Const IDX_SHOKUZAI_CODE_TO    = 10
Const IDX_SHOKUZAI_NAME       = 11
Const IDX_HAISO_ROUTE_GROUP   = 12
Const IDX_HAISO_ROUTE         = 13
Const IDX_SHIWAKE_GROUP       = 14
Const IDX_HAISO_PATTERN       = 15
Const IDX_KAI_PAGE_KUBUN      = 16
Const IDX_SABUN_RIREKI_ID     = 17
Const IDX_DELETE_FLG          = 18
Const IDX_SEARCH_OPTION_DISP_FLG = 19
Const IDX_EIGYOSHO_CODE       = 20

Dim apstrRirekiId               '履歴ID
Dim apSearchInfoDBResult        '取得結果保持変数
Dim apstrInputCodeList          '入力コード保持(文字列)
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
    apstrRirekiId           = apRequestDataMap.GetLng("strRirekiId",0)

    apstrMessage = ""    
    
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
        apstrMessage = MSG_ERR001
    End If
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    Response.Write "{""strMessage"" : """ & apstrMessage & """"
    Response.Write ",""strRirekiId"" : """ & apstrRirekiId & """"
    '正常終了の場合のみ以下の各種検索条件を返却する
    If apstrMessage = "" Then
        Response.Write ",""strCreateDate"" : """ & CStr(apSearchInfoDBResult.RecordTbl(IDX_CREATE_DATE,0)) & """"
        Response.Write ",""dateNouhinYoteiDateFrom_Y"" : """ & Left(CStr(apSearchInfoDBResult.RecordTbl(IDX_NOHINBI_FROM,0)),4) & """"
        Response.Write ",""dateNouhinYoteiDateFrom_M"" : """ & Mid(CStr(apSearchInfoDBResult.RecordTbl(IDX_NOHINBI_FROM,0)),6,2) & """"
        Response.Write ",""dateNouhinYoteiDateFrom_D"" : """ & Right(CStr(apSearchInfoDBResult.RecordTbl(IDX_NOHINBI_FROM,0)),2) & """"
        Response.Write ",""lngEigyoshoCode"" : """ & CStr(apSearchInfoDBResult.RecordTbl(IDX_EIGYOSHO_CODE,0)) & """"
        Response.Write ",""lngKigyoCode"" : """ & CStr(apSearchInfoDBResult.RecordTbl(IDX_KIGYO_CODE,0)) & """"
        Response.Write ",""lngDispJoken"" : """ & CStr(apSearchInfoDBResult.RecordTbl(IDX_DISP_JOKEN,0)) & """"
        Response.Write ",""lngOutputJoken"" : """ & CStr(apSearchInfoDBResult.RecordTbl(IDX_OUTPUT_JOKEN,0)) & """"
        Response.Write ",""lngDispTanni"" : """ & CStr(apSearchInfoDBResult.RecordTbl(IDX_DISP_TANNI,0)) & """"
        Response.Write ",""lngSabunOutput"" : """ & CStr(apSearchInfoDBResult.RecordTbl(IDX_SABUN_OUTPUT,0)) & """"
        Response.Write ",""lngGyoshaShokuzaiCodeMethod"" : """ & CStr(apSearchInfoDBResult.RecordTbl(IDX_SHOKUZAI_CODE_KUBUN,0)) & """"
        Response.Write ",""strGyoshaShokuzaiCode"" : """ & apstrInputCodeList & """"
        Response.Write ",""strGyoshaShokuzaiCodeFrom"" : """ & CStr(apSearchInfoDBResult.RecordTbl(IDX_SHOKUZAI_CODE_FROM,0)) & """"
        Response.Write ",""strGyoshaShokuzaiCodeTo"" : """ & CStr(apSearchInfoDBResult.RecordTbl(IDX_SHOKUZAI_CODE_TO,0)) & """"
        Response.Write ",""strGyoshaShokuzaiName"" : """ & CStr(apSearchInfoDBResult.RecordTbl(IDX_SHOKUZAI_NAME,0)) & """"
        Response.Write ",""lngHaisouRouteGroup"" : """ & CStr(apSearchInfoDBResult.RecordTbl(IDX_HAISO_ROUTE_GROUP,0)) & """"
        Response.Write ",""lngHaisouRoute"" : """ & CStr(apSearchInfoDBResult.RecordTbl(IDX_HAISO_ROUTE,0)) & """"
        Response.Write ",""lngShiwakeGroup"" : """ & CStr(apSearchInfoDBResult.RecordTbl(IDX_SHIWAKE_GROUP,0)) & """"
        Response.Write ",""lngHaisouPatternCode"" : """ & CStr(apSearchInfoDBResult.RecordTbl(IDX_HAISO_PATTERN,0)) & """"
        Response.Write ",""lngKaiPageHaisouPattern"" : """ & CStr(apSearchInfoDBResult.RecordTbl(IDX_KAI_PAGE_KUBUN,0)) & """"
        Response.Write ",""strSabunRirekiId"" : """ & CStr(apSearchInfoDBResult.RecordTbl(IDX_SABUN_RIREKI_ID,0)) & """"
        Response.Write ",""lngDeleteFlg"" : """ & CStr(apSearchInfoDBResult.RecordTbl(IDX_DELETE_FLG,0)) & """"
        Response.Write ",""lngSearchOptionDispFlg"" : """ & CStr(apSearchInfoDBResult.RecordTbl(IDX_SEARCH_OPTION_DISP_FLG,0)) & """"
    End If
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

    '--------------------------------------------------
    ' 指定の履歴IDの検索条件を取得する
    '--------------------------------------------------
    If Not afGetSearchInfo_HistoryData(apstrRirekiId) Then
        apstrMessage = MSG_ERR001
        Exit Sub
    End If    
    
    '--------------------------------------------------
    ' 業者食材コードの指定区分が「複数指定」の場合
    '[L_受注予定検索実行履歴_検索条件_入力コード]より対象コードリストを取得
    '--------------------------------------------------
    apstrInputCodeList = ""
    If CDbl(apSearchInfoDBResult.RecordTbl(IDX_SHOKUZAI_CODE_KUBUN,0)) = G_CON_SHITEI_METHOD_MULTIPLE Then
        If Not afGetSearchInfo_HistoryData_InputCodeList(apstrRirekiId) Then
            apstrMessage = MSG_ERR001
            Exit Sub
        End If    
    End If

End Sub
    

Function afGetSearchInfo_HistoryData(ByVal vstrRirekiId)
'************************************************************************
'*  関数名      : Function afGetSearchInfo_HistoryData
'*  機能概要    : L_受注予定検索実行履歴からの検索条件取得処理
'*  引数        : vstrRirekiId : 履歴ID
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'*              : Rev 23.5.09 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xRcdCount

    afGetSearchInfo_HistoryData = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & "    [履歴ID] "
    xSql = xSql & "  , [作成日時] "
    xSql = xSql & "  , [納品日From] "
    xSql = xSql & "  , [企業CD] "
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
    '検索オプション内の各種検索条件で１つでも初期値と違う指定が有った場合は検索オプションを展開表示しておきたいため、その表示制御用のフラグを作る
    xSql = xSql & "  , CASE WHEN ([食材コード区分] <> " & G_CON_SHITEI_METHOD_VALUE & " AND [食材コード区分] <> " & P_CON_SHITEI_METHOD_NO_SHITEI & " ) "
    xSql = xSql & "           OR [食材コードFrom] <> '' "
    xSql = xSql & "           OR [食材コードTo] <> '' "
    xSql = xSql & "           OR [食材名称] <> '' "
    xSql = xSql & "           OR [配送ルートグループ] <> 0 "
    xSql = xSql & "           OR [配送ルート] <> 0 "
    xSql = xSql & "           OR [仕分グループ] <> 0 "
    xSql = xSql & "           OR [配送パターン] <> " & P_CON_HAISOU_SELECT_NO_SELECT_CODE
    xSql = xSql & "           OR [改ページ区分] <> " & P_CON_KAI_PAGE_HAISOU_PATTERN_OFF
    xSql = xSql & "         THEN 1 ELSE 0 END AS 検索ｵﾌﾟｼｮﾝ表示ﾌﾗｸﾞ "
    xSql = xSql & "  , [検索実行ﾕｰｻﾞ営業所CD] "
    xSql = xSql & " FROM [L_受注予定検索実行履歴] WITH(NOLOCK)"
    xSql = xSql & " WHERE [L_受注予定検索実行履歴].[履歴ID] = ? "
    Call xParameterList.AddNumeric(vstrRirekiId, 32, 0)   '<履歴ID, numeric(32,0)>
    
    Set apSearchInfoDBResult = cfSelectArrayData(xSql, xParameterList, "afGetSearchInfo_HistoryData(kensakuAjax_SearchExecuteHistory_JokenChange.asp)")
    Select Case apSearchInfoDBResult.Code
    Case SQL_SUCCESS
        'OK
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    afGetSearchInfo_HistoryData = True

End Function


Function afGetSearchInfo_HistoryData_InputCodeList(ByVal vstrRirekiId)
'************************************************************************
'*  関数名      : Function afGetSearchInfo_HistoryData_InputCodeList
'*  機能概要    : L_受注予定検索実行履歴_検索条件_入力コードからの入力コードリストの取得
'*  引数        : vstrRirekiId : 履歴ID
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xIdx
    Dim xParameterList
    Dim xDBResult
    Dim xRcdCount

    afGetSearchInfo_HistoryData_InputCodeList = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT [入力コード] "
    xSql = xSql & " FROM [L_受注予定検索実行履歴_検索条件_入力コード] WITH(NOLOCK)"
    xSql = xSql & " WHERE [L_受注予定検索実行履歴_検索条件_入力コード].[履歴ID] = ? "
    Call xParameterList.AddNumeric(vstrRirekiId, 32, 0)   '<履歴ID, numeric(32,0)>
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetSearchInfo_HistoryData_InputCodeList(kensakuAjax_SearchExecuteHistory_JokenChange.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        'OK
         For xIdx = 0 to xDBResult.RecordCnt - 1
            If xIdx > 0 Then
                apstrInputCodeList = apstrInputCodeList & "\n"
            End If
            apstrInputCodeList = apstrInputCodeList & CStr(xDBResult.RecordTbl(0,xIdx))
         Next
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    afGetSearchInfo_HistoryData_InputCodeList = True

End Function
%>
