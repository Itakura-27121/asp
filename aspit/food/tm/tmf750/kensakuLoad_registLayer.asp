<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmf750/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_registLayer.asp
'*  機能概要    : 廃棄理由設定レイヤ表示のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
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
    
    aplngRegistMode             = apRequestDataMap.GetLng("lngRegistMode", 9)
    aplngHaikiKubun_Regist      = apRequestDataMap.GetLng("lngHaikiKubun_Regist", P_CON_HAIKIKUBUN_MENU)
    apstrHaikiRiyuuCode_Regist  = apRequestDataMap.GetStrNullToDefault("strHaikiRiyuuCode_Regist", "")

    aplngHaikiKubun             = apRequestDataMap.GetLng("hidlngHaikiKubun", P_CON_HAIKIKUBUN_ALL)
    apstrHaikiRiyuuCodeFrom     = apRequestDataMap.GetStr("hidstrHaikiRiyuuCodeFrom")
    apstrHaikiRiyuuCodeTo       = apRequestDataMap.GetStr("hidstrHaikiRiyuuCodeTo")
    aplngHaikiRiyuuCodeMethod   = apRequestDataMap.GetLng("hidlngHaikiRiyuuCodeMethod", G_CON_SHITEI_METHOD_VALUE)
    apstrHaikiRiyuuName         = apRequestDataMap.GetStr("hidstrHaikiRiyuuName")
    aplngDisplayCount           = apRequestDataMap.GetLng("lngDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    aplngCurrentPage            = apRequestDataMap.GetLng("lngCurrentPage", 1)
    aplngRcdNumber              = apRequestDataMap.GetLng("lngRcdNumber", 0)
    aplngPageHoukou             = apRequestDataMap.GetLng("lngPageHoukou", 0)

    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    If apstrSourceId = "" Then
        Call csCollectOperationLog("廃棄理由設定レイヤ表示のajax処理")
    End If
    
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
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_KensakuRegistLayer()
    Else
        Call asCreateHtml_KensakuRegistLayer_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************
    
    If apblnIsError Then
        'エラー動作の確認
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If
 
    If aplngRegistMode = P_CON_REGIST_MODE_INSERT Then
        '◆新規登録モード
        aplngHaikiKubun_Regist = P_CON_HAIKIKUBUN_MENU
        apstrHaikiRiyuuCode_Regist = ""
        apstrHaikiRiyuuName_Regist = ""
        aplngSyokiHyojiFlag_Regist = 0

    Else
        '◆更新・削除モード
        '--------------------------------------------------------
        ' 廃棄理由区分ごとの初期表示データを取得
        '--------------------------------------------------------
        If Not afGetHaikiRiyuuMaster_ForRegist() Then
            Exit Sub
        End If       
    End If       
    
    '--------------------------------------------------------
    ' 廃棄理由区分ごとの初期表示データを取得
    '--------------------------------------------------------
    If Not afGetSyokiHyojiHaikiRiyuuMaster() Then
        Exit Sub
    End If

    
End Sub

Function afGetHaikiRiyuuMaster_ForRegist()
'************************************************************************
'*  関数名      : Function afGetHaikiRiyuuMaster_ForRegist
'*  機能概要    : M_廃棄理由を取得する
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afGetHaikiRiyuuMaster_ForRegist = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [M_廃棄理由].[廃棄理由名称]"
    xSql = xSql & ",[M_廃棄理由].[初期表示ﾌﾗｸﾞ]"
    xSql = xSql & " FROM [M_廃棄理由] WITH(NOLOCK)"
    xSql = xSql & " WHERE [M_廃棄理由].[企業CD]     = ?"
    xSql = xSql & "   AND [M_廃棄理由].[廃棄区分]   = ?"
    xSql = xSql & "   AND [M_廃棄理由].[廃棄理由CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                  '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngHaikiKubun_Regist, 1, 0)             '廃棄区分, numeric(1, 0)
    Call xParameterList.AddNumeric(apstrHaikiRiyuuCode_Regist, 2, 0)         '廃棄理由CD, numeric(2, 0)

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetHaikiRiyuuMaster_ForRegist(kensakuLoad_registLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        apstrHaikiRiyuuName_Regist = xDBResult.RecordTbl(0,0)
        aplngSyokiHyojiFlag_Regist = CLng(xDBResult.RecordTbl(1,0))
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        aplngResultMessage = Replace(Replace(MSG_ERR043, "{0}", "廃棄理由"), "{1}", apstrHaikiRiyuuCode_Regist)
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

    afGetHaikiRiyuuMaster_ForRegist = true
    
End Function

%>