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
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/maintenance_vbs.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tgr240/const.asp"-->
<!--#INCLUDE FILE="../tgr240/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tgr240/default_html.asp"-->
<!--#INCLUDE FILE="../tgr240/WorkCreate_funcion_vbs.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_sql_shokuzai.asp"-->

<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 明細表示処理のajax処理
'*  備考        : ワークテーブルの作成関数は"WorkCreate_funcion_vbs.asp"に記載
'*  更新履歴    : Rev 15.3.6 新在庫棚卸管理システム対応 新規作成 by 森川
'*              : Rev 23.3.2 V2A9-398 棚卸関連機能の改修（先行着手分） by 村山
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    '■変数宣言
    Dim bHeaderAdded        'SendHTMLHeader内で使用するグローバル変数・
    Dim apstrPdfName        'PDFファイル名
    Dim apstrMessage        '結果メッセージ（正常時は空文字）
    
    
    
    '明細表示用
    Dim apstrTaishoKikanLabel   '対象期間
    Dim apstrMeisaiTitle        '明細項目名
    Dim apstrZaikoShimeLabel    '在庫締表示
    Dim aparrKigyoList()        '明細部企業リスト(ジー、ザーログイン時に使用)
    Dim aplngKigyoCnt           '明細部企業件数(ジー、ザーログイン時に使用)
    Dim aparrHeaderKeyList()    '第一キーリスト
    Dim aplngHeaderKeyCnt       '第一キー件数
    Dim apblnPrevDataFlg        '『前のデータ』ボタンで企業が変更になったことを判断するﾌﾗｸﾞ
        
    '初期化
    aplngKigyoCnt = 0
    aplngHeaderKeyCnt = 0
    
    Call csMonitorLog("meisai_ajax_search.asp", "START")
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfSessionCheck_t) Then
        Response.End
    End If
    
    '--------------------------------------------------
    'POSTされた値を取得
    '--------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName                = apRequestDataMap.GetStr("strLogName")
    apintFcMode                 = apRequestDataMap.GetInt("idSelect_Common_Mode",G_CON_FC_MODE_NORMAL)
    apstrKitenDay               = apRequestDataMap.GetStr("idSelect_Common_KitenDay")
    apstrPdfName                = ""
    aplngSelKigyo               = apRequestDataMap.GetLng("idKigyoSelector", 0)
    apintTenpoIndex             = apRequestDataMap.GetInt("idTenpoSelector", 0)
    apintHeaderKey_1            = apRequestDataMap.GetInt("intHeaderKey1", P_CON_HEADER_KEY_TENPO)
    apintHeaderKey_2            = apRequestDataMap.GetInt("intHeaderKey2", P_CON_HEADER_KEY_NONE)
    apintHeaderKey_3            = apRequestDataMap.GetInt("intHeaderKey3", P_CON_HEADER_KEY_NONE)
    apintKikanShiteiKubun       = apRequestDataMap.GetInt("intKikanShiteiKubun", P_CON_KIKANSHITEI_KUBUN_GATSUDO)
    apstrTaishoMonth            = Left(apRequestDataMap.GetStr("idTaishoGatsudo"),7)
    apdatePrevTanaoroshiDate    = apRequestDataMap.GetStr("datePrevTanaoroshiDate")
    apdateThisTanaoroshiDate    = apRequestDataMap.GetStr("dateThisTanaoroshiDate")
    apintNotInputDisplay        = apRequestDataMap.GetInt("intNotInputDisplay", P_CON_NOTINPUT_IGNORE)
    apintOutputFormat           = apRequestDataMap.GetInt("intOutputFormat", P_CON_OUTPUT_FORMAT_YOKO)
    apblnIsKaiPage              = apRequestDataMap.GetBool("blnIsKaiPage")
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    apstrExeKickDateTime        = apRequestDataMap.GetStr("strExeKickDateTime")
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    aplngMeisaiSelKigyo         = apRequestDataMap.GetLng("hidMeisaiSelKigyo", P_CON_MEISAI_NO_SELECT)
    apstrSelKeyCD               = apRequestDataMap.GetStrNullToDefault("hidMeisaiSelHeaderKey", CStr(P_CON_MEISAI_NO_SELECT))
    apblnPrevDataFlg            = (apRequestDataMap.GetInt("hidPrevKigyoFlg", 0)=1)
    apintResultCode = G_CON_RESULT_CODE_NG
    
    
    apstrMessage            = MSG_ERR001
    
    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    Call asMain_MeisaiSearch()
    
    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Select Case apstrSourceId
        Case "selKigyo_meisai"
            '企業セレクト変更時⇒検索条件部の再表示
            Call asCreateHtml_MeisaiSearch_Kensaku()
        Case "selHeaderKey"
            '第一キーセレクト変更時⇒結果明細部の再表示
            Call asCreateHtml_MeisaiSearch_Result()
        Case Else
            '初期表示⇒全体の表示
            Call asCreateHtml_MeisaiSearch()
        End Select
    Else
        Call asCreateHtml_MeisaiSearch_Error()
    End If
    Set apRequestDataMap = Nothing
    
    Call csMonitorLog("meisai_ajax_search.asp", "END" & vbCrLf)
    
Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.3.6 新規作成 by森川
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Dim xstrWorkCreateDate      '操作監視履歴 記録用 日時
    
    Call csMonitorLog("meisai_ajax_search.asp", "asMain_MeisaiSearch")

    '直前で在庫単価計算共通バッチが実行された場合、apstrExeKickDateTime で操作監視履歴が開始済み
    xstrWorkCreateDate = cfIIf(apstrExeKickDateTime <> "", Left(apstrExeKickDateTime, 19), cfSetDatetime())

    
    If apstrSourceId = "" Then
        '--------------------------------------------------------
        ' ワーク作成
        '--------------------------------------------------------
        
        If Not afDeleteWork_TanaoroshiShukeihyo() Then
            Exit Sub
        End If
        
        If Not afMake_WorkData() Then
            Exit Sub
        End If
    Else

        '操作監視履歴(検索開始)
        If PG_KANSHI = "ON" Then
            Call cfSrchWriteLog_Param(xstrWorkCreateDate)
        End If

    End If
    
    
    '--------------------------------------------------------
    ' セレクトボックス用データ取得
    '--------------------------------------------------------
    If apstrSourceId <> "selHeaderKey" Then
        '第一キーセレクト変更時はリストを取得する必要なし
        If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then
             'ジー、ザーログイン時⇒企業リストを取得
            If Not afGetMeisaiKigyoList() Then
                Exit Sub
            End If
        End If
        
        If apintFcMode = G_CON_FC_MODE_SVR or apblnIsKaiPage Then
            'SVRﾛｸﾞｲﾝ or 改ページあり⇒改ページキー(対象期間 or 第一キー)のリストを取得
            If Not afGetMeisaiHeaderKeyList() Then
                Exit Sub
            End If
        End If
    End If
    
    '--------------------------------------------------------
    ' 明細データ取得
    '--------------------------------------------------------
    If Not afGetWorkDataList() Then
        Exit Sub
    End If
    
    
    '操作監視履歴(検索終了)
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteEndLog_Param(xstrWorkCreateDate)
	End If
    
    
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
End Sub

Function afGetMeisaiKigyoList()
'************************************************************************
'*  関数名      : Function afGetMeisaiKigyoList()
'*  機能概要    : 企業リストデータを取得
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 15.3.6 新規作成 by森川
'*              : Rev 21.10.27 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    Call csMonitorLog("meisai_ajax_search.asp", "afGetMeisaiKigyoList")
    
    afGetMeisaiKigyoList = False
    
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & " [SVG_棚卸集計表2014].[企業CD]"
    xSql = xSql & ",[M_企業].[企業略称]"
    xSql = xSql & " FROM [SVG_棚卸集計表2014] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [M_企業] WITH(NOLOCK)"
    xSql = xSql & " ON [M_企業].[企業CD] = [SVG_棚卸集計表2014].[企業CD]"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [AspitID] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)        
    If apintOutputFormat = P_CON_OUTPUT_FORMAT_YOKO Then
        xSql = xSql &   " AND (IsNull([前回棚卸金額],0)<> 0 OR IsNull([今回棚卸金額],0)<>0 OR [仕入入庫金額]<>0 OR [振替入庫金額]<>0 OR [売上出庫金額]<>0 OR [入力出庫金額]<>0 OR [振替出庫金額]<>0 OR [廃棄出庫金額]<>0)"
    Else
        xSql = xSql &   " AND (IsNull([前々回棚卸金額],0)<> 0 OR IsNull([前回棚卸金額],0)<> 0 OR IsNull([今回棚卸金額],0)<>0 OR [仕入入庫金額]<>0 OR [振替入庫金額]<>0 )"
    End If
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [SVG_棚卸集計表2014].[企業CD]"
    xSql = xSql & ",[M_企業].[企業略称]"
    xSql = xSql & " ORDER BY [SVG_棚卸集計表2014].[企業CD]"
    
    apintResultCode = cfMkArraySearchData_Param(xSql, xParameterList, aplngKigyoCnt, aparrKigyoList, "afGetMeisaiKigyoList(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case apintResultCode
    Case SQL_NG
    Case SQL_DATA_NONE
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
    Case Else
        'SQL_SUCCESS
        If apstrSourceId = "" Then
            '初期値をセット
            aplngMeisaiSelKigyo = cfTryCLng(aparrKigyoList(0,0), 0)
        End If
        afGetMeisaiKigyoList = True
    End Select
    Set xParameterList = Nothing
    

End Function

Function afGetMeisaiHeaderKeyList()
'************************************************************************
'*  関数名      : Function afGetMeisaiHeaderKeyList()
'*  機能概要    : 第一キーのリストデータを取得
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        : SVRﾛｸﾞｲﾝで第一キーの改ページが無い場合も対象期間で改ページできるようにする
'*  更新履歴    : Rev 15.3.6 新規作成 by森川
'*              : Rev 21.10.27 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    Call csMonitorLog("meisai_ajax_search.asp", "afGetMeisaiHeaderKeyList1")
    
    afGetMeisaiHeaderKeyList = False
    
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & " [改ページキー] AS 第一キーCD"
    If Not apblnIsKaiPage Then
        xSql = xSql & ",'' AS 第一キー名称"
    Else
        Select Case apintHeaderKey_1
        Case P_CON_HEADER_KEY_TENPO
            xSql = xSql & ",[店舗名称] "
            Call csMonitorLog("meisai_ajax_search.asp", "afGetMeisaiHeaderKeyList2")
        Case P_CON_HEADER_KEY_TENPOBUMON
            If apintLogonKubun = P_CON_LOGON_KUBUN_HONBU Then
                '**本部ログイン時
                xSql = xSql & ",[店舗名称] + '/' + [部門名称] "
            Else
                '**店舗ログイン時
                xSql = xSql & ",[部門名称] "
            End If
            Call csMonitorLog("meisai_ajax_search.asp", "afGetMeisaiHeaderKeyList3")
        Case P_CON_HEADER_KEY_KAMOKU
            xSql = xSql & ",[科目名称] "
            Call csMonitorLog("meisai_ajax_search.asp", "afGetMeisaiHeaderKeyList4")
        Case P_CON_HEADER_KEY_DAIBUNRUI
            xSql = xSql & ",[大分類名称] "
            Call csMonitorLog("meisai_ajax_search.asp", "afGetMeisaiHeaderKeyList5")
        End Select
        If apintFcMode = G_CON_FC_MODE_SVR Then
            'SVRﾛｸﾞｲﾝ時は企業略称も表示
            xSql = xSql & "+  '(' + [M_企業].[企業略称] + ')'"
        End If
        xSql = xSql & " AS 第一キー名称"
    End If
    xSql = xSql & " FROM [SVG_棚卸集計表2014] WITH(NOLOCK)"
    If apintFcMode = G_CON_FC_MODE_SVR And apblnIsKaiPage Then
        'SVRﾛｸﾞｲﾝ時で第一キーで改ページする場合は企業略称を取得
        xSql = xSql & " INNER JOIN [M_企業] WITH(NOLOCK)"
        xSql = xSql & " ON [M_企業].[企業CD] = [SVG_棚卸集計表2014].[企業CD]"
    End If
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [AspitID] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)       
    If apintOutputFormat = P_CON_OUTPUT_FORMAT_YOKO Then
        xSql = xSql &   " AND (IsNull([前回棚卸金額],0)<> 0 OR IsNull([今回棚卸金額],0)<>0 OR [仕入入庫金額]<>0 OR [振替入庫金額]<>0 OR [売上出庫金額]<>0 OR [入力出庫金額]<>0 OR [振替出庫金額]<>0 OR [廃棄出庫金額]<>0)"
        Call csMonitorLog("meisai_ajax_search.asp", "afGetMeisaiHeaderKeyList6")
    Else
        xSql = xSql &   " AND (IsNull([前々回棚卸金額],0)<> 0 OR IsNull([前回棚卸金額],0)<> 0 OR IsNull([今回棚卸金額],0)<>0 OR [仕入入庫金額]<>0 OR [振替入庫金額]<>0 )"
        Call csMonitorLog("meisai_ajax_search.asp", "afGetMeisaiHeaderKeyList7")
    End If
    If aplngMeisaiSelKigyo <> P_CON_MEISAI_NO_SELECT Then
        '企業CDで絞り込み
        xSql = xSql & " AND [企業CD] = ?"
        Call xParameterList.AddNumeric(aplngMeisaiSelKigyo, 8, 0)
        Call csMonitorLog("meisai_ajax_search.asp", "afGetMeisaiHeaderKeyList8")
    End If
    
    xSql = xSql & " GROUP BY"
    If apintFcMode = G_CON_FC_MODE_SVR Then
        xSql = xSql & " [自企業棚卸日フラグ],"
        If apblnIsKaiPage Then
            xSql = xSql & " [M_企業].[企業略称],"
        End If
    End If
    xSql = xSql & " [改ページキー]"
    If apblnIsKaiPage Then
        Select Case apintHeaderKey_1
        Case P_CON_HEADER_KEY_TENPO
            xSql = xSql & ",[店舗名称]"
            Call csMonitorLog("meisai_ajax_search.asp", "afGetMeisaiHeaderKeyList9")
        Case P_CON_HEADER_KEY_TENPOBUMON
            xSql = xSql & ",[店舗名称]"
            xSql = xSql & ",[部門名称]"
            Call csMonitorLog("meisai_ajax_search.asp", "afGetMeisaiHeaderKeyList10")
        Case P_CON_HEADER_KEY_KAMOKU
            xSql = xSql & ",[科目名称]"
            Call csMonitorLog("meisai_ajax_search.asp", "afGetMeisaiHeaderKeyList11")
        Case P_CON_HEADER_KEY_DAIBUNRUI
            xSql = xSql & ",[大分類名称]"
            Call csMonitorLog("meisai_ajax_search.asp", "afGetMeisaiHeaderKeyList12")
        End Select
    End If

    xSql = xSql & " ORDER BY"
    If apintFcMode = G_CON_FC_MODE_SVR Then
        xSql = xSql & " [自企業棚卸日フラグ],"
    End If
    xSql = xSql & " [改ページキー]"

    
    Call csSQLMonitorLog("meisai_ajax_search.asp", "afGetMeisaiHeaderKeyList", xSql, xParameterList)  
    
    apintResultCode = cfMkArraySearchData_Param(xSql, xParameterList, aplngHeaderKeyCnt, aparrHeaderKeyList, "afGetMeisaiHeaderKeyList(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case apintResultCode
    Case SQL_NG
    Case SQL_DATA_NONE
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
    Case Else
        'SQL_SUCCESS
        '初期値をセット
        If apblnPrevDataFlg Then
            '『前のデータ』ボタンで企業が変更になった場合は最終レコードを初期値とする
            apstrSelKeyCD = cfTryCStr(aparrHeaderKeyList(0,UBound(aparrHeaderKeyList,2)))
        Else
            apstrSelKeyCD = cfTryCStr(aparrHeaderKeyList(0,0))
        End If
        afGetMeisaiHeaderKeyList = True
    End Select
    Set xParameterList = Nothing
    

End Function

Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList()
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        : Rev 23.3.2 において各明細表示用データを「_出力用」項目に切り替え
'*              : ※[今回棚卸金額][前回棚卸金額][前々回棚卸金額]に関しては切り替えをせずにそのままの項目に税抜区分を考慮した値がセットされている
'*  更新履歴    : Rev 15.3.6 新規作成 by森川
'*              : Rev 21.10.27 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'*              : Rev 23.3.2 V2A9-398 棚卸関連機能の改修（先行着手分） by 村山
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    Call csMonitorLog("meisai_ajax_search.asp", "afGetWorkDataList1")
    
    afGetWorkDataList = False
    
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [年月日]"
    xSql = xSql & ",[今回棚卸金額]"
    xSql = xSql & ",[前回棚卸金額]"
    xSql = xSql & ",[仕入入庫金額_出力用]"
    xSql = xSql & ",[振替入庫金額_出力用]"
    xSql = xSql & ",[売上出庫金額_出力用]"
    xSql = xSql & ",[入力出庫金額]" '現在不使用
    xSql = xSql & ",[振替出庫金額_出力用]"
    xSql = xSql & ",[廃棄出庫金額_出力用]"
    xSql = xSql & ",[生産入庫金額_出力用]"
    xSql = xSql & ",[生産出庫金額_出力用]"
    xSql = xSql & ",[在庫締表示]"
    xSql = xSql & ",[ｸﾞﾙｰﾌﾟﾍｯﾀﾞｰ1]"
    xSql = xSql & ",[ｸﾞﾙｰﾌﾟﾍｯﾀﾞｰ2]"
    xSql = xSql & ",[明細項目]"
    xSql = xSql & ",[ｸﾞﾙｰﾌﾟﾀｲﾄﾙ1]"
    xSql = xSql & ",[ｸﾞﾙｰﾌﾟﾀｲﾄﾙ2]"
    xSql = xSql & ",[明細項目ﾀｲﾄﾙ]"
    xSql = xSql & ",[前々回棚卸金額]"
    xSql = xSql & ",[棚卸計_企業]"
    xSql = xSql & ",[棚卸計_ｸﾞﾙｰﾌﾟ1]"
    xSql = xSql & ",[棚卸計_ｸﾞﾙｰﾌﾟ2]"
    xSql = xSql & ",[計算列_理論在庫金額_出力用]"
    xSql = xSql & ",[計算列_差異_出力用]"
    xSql = xSql & ",[計算列_入庫金額_出力用]"
    xSql = xSql & ",[計算列_使用金額_出力用]"
    xSql = xSql & ",[今回棚卸日]"
    xSql = xSql & ",[前回棚卸日]"
    xSql = xSql & ",[前々回棚卸日]"
    xSql = xSql & ",IsNull([理論在庫使用ﾌﾗｸﾞ], 0) AS 理論在庫使用ﾌﾗｸﾞ"
    xSql = xSql & " FROM [SVG_棚卸集計表2014] WITH(NOLOCK)"
    '===WHERE===
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [AspitID] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)       
    If apintOutputFormat = P_CON_OUTPUT_FORMAT_YOKO Then
        xSql = xSql &   " AND (IsNull([前回棚卸金額],0)<> 0 OR IsNull([今回棚卸金額],0)<>0 OR [仕入入庫金額]<>0 OR [振替入庫金額]<>0 OR [売上出庫金額]<>0 OR [入力出庫金額]<>0 OR [振替出庫金額]<>0 OR [廃棄出庫金額]<>0)"
        Call csMonitorLog("meisai_ajax_search.asp", "afGetWorkDataList2")
    Else
        xSql = xSql &   " AND (IsNull([前々回棚卸金額],0)<> 0 OR IsNull([前回棚卸金額],0)<> 0 OR IsNull([今回棚卸金額],0)<>0 OR [仕入入庫金額]<>0 OR [振替入庫金額]<>0 )"
        Call csMonitorLog("meisai_ajax_search.asp", "afGetWorkDataList3")
    End If
    If aplngMeisaiSelKigyo <> P_CON_MEISAI_NO_SELECT Then
        '企業CDで絞り込み
        xSql = xSql & " AND [企業CD] = ?"
        Call xParameterList.AddNumeric(aplngMeisaiSelKigyo, 8, 0)
        Call csMonitorLog("meisai_ajax_search.asp", "afGetWorkDataList4")
    End If
    If apstrSelKeyCD <> CStr(P_CON_MEISAI_NO_SELECT) Then
        '第一キーCDで絞り込み
        xSql = xSql & " AND [改ページキー] = ?"
        Call xParameterList.AddVarchar(apstrSelKeyCD, 34)
    End If
    
    '===ORDER BY===
    xSql = xSql & " ORDER BY"
    xSql = xSql & afCreate_OrderBySQL(apintHeaderKey_1, apintHeaderKey_2, apintHeaderKey_3)
    
    Call csSQLMonitorLog("meisai_ajax_search.asp", "afGetWorkDataList", xSql, xParameterList)  
    
    apintResultCode = cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWorkDataList(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case apintResultCode
    Case SQL_NG
    Case SQL_DATA_NONE
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
    Case Else
        'SQL_SUCCESS
        '共通項目を変数にセット
        apstrTaishoKikanLabel = cfTryCStr(aparrRecordTbl(P_CON_COL_TAISHOKIKAN,0))
        apstrMeisaiTitle      = cfTryCStr(aparrRecordTbl(P_CON_COL_MEISAIKOUMOKU_TITLE,0))
        apstrZaikoShimeLabel  = cfTryCStr(aparrRecordTbl(P_CON_COL_ZAIKOSHIME_LABEL,0))
        apdatePrevTanaoroshiDate = cfTryCStr(aparrRecordTbl(P_CON_COL_PREV_TANAOROSHI_DATE,0))
        apdateThisTanaoroshiDate = cfTryCStr(aparrRecordTbl(P_CON_COL_THIS_TANAOROSHI_DATE,0))
        apdatePrev_PrevTanaoroshidate = cfTryCStr(aparrRecordTbl(P_CON_COL_PREV_PREV_TANAOROSHI_DATE,0))
        
        afGetWorkDataList = True
    End Select
    Set xParameterList = Nothing
    

End Function
Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.3.6 新規作成 by森川
'************************************************************************
%>
<div id="divJoken_MeisaiSearch">
<%    
    '【検索条件部】
    Call asCreateHtml_MeisaiSearch_Kensaku()
%>
</div>
<div id="divResult_MeisaiSearch">
<%
    '【結果明細部】
    Call asCreateHtml_MeisaiSearch_Result()
%>   
</div>
<% 
End Sub

Sub asCreateHtml_MeisaiSearch_Result()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Result()
'*  機能概要    : 検索処理結果HTML(結果明細部)を出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.3.6 新規作成 by森川
'************************************************************************
    Dim xIdx
    Dim xCellClass
    Dim xHeaderKey1
    Dim xHeaderKey2
    Dim xGroupTitle1
    Dim xGroupTitle2
    Dim xTmpSum                 '構成比計算用の合計値(明細用)
    Dim xTmpSum_Header1         '構成比計算用の合計値(ヘッダー1用)
    Dim xTmpSum_Header2         '構成比計算用の合計値(ヘッダー2用)
    
    Dim xMessageFlg             '注意書き表示フラグ
    Dim xMessage                '注意書き
    
    '集計項目
    '--ヘッダー1項目
    Dim xcurPrevTanaSum_1       '前回棚卸
    Dim xcurShiireSum_1         '仕入入庫
    Dim xcurSeisanInSum_1       '生産入庫
    Dim xcurFurikaeInSum_1      '振替入庫
    Dim xcurUriageOutSum_1      '売上出庫
    Dim xcurSeisanOutSum_1      '生産出庫
    Dim xcurFurikaeOutSum_1     '生産出庫
    Dim xcurHaikiOutSum_1       '廃棄出庫
    Dim xcurTheoreticalSum_1    '理論在庫
    Dim xcurThisTanaSum_1       '今回棚卸
    Dim xcurDiffernceSum_1      '差異
    Dim xcurPrevPrevTanaSum_1   '前々回棚卸
    Dim xcurKingakuInSum_1      '入庫金額
    Dim xcurKingakuUseSum_1     '使用金額
    
    '--ヘッダー2項目
    Dim xcurPrevTanaSum_2       '前回棚卸
    Dim xcurShiireSum_2         '仕入入庫
    Dim xcurSeisanInSum_2       '生産入庫
    Dim xcurFurikaeInSum_2      '振替入庫
    Dim xcurUriageOutSum_2      '売上出庫
    Dim xcurSeisanOutSum_2      '生産出庫
    Dim xcurFurikaeOutSum_2     '生産出庫
    Dim xcurHaikiOutSum_2       '廃棄出庫
    Dim xcurTheoreticalSum_2    '理論在庫
    Dim xcurThisTanaSum_2       '今回棚卸
    Dim xcurDiffernceSum_2      '差異
    Dim xcurPrevPrevTanaSum_2   '前々回棚卸
    Dim xcurKingakuInSum_2      '入庫金額
    Dim xcurKingakuUseSum_2     '使用金額
    
    '--合計項目
    Dim xcurPrevTanaSum_All     '前回棚卸
    Dim xcurShiireSum_All       '仕入入庫
    Dim xcurSeisanInSum_All     '生産入庫
    Dim xcurFurikaeInSum_All    '振替入庫
    Dim xcurUriageOutSum_All    '売上出庫
    Dim xcurSeisanOutSum_All    '生産出庫
    Dim xcurFurikaeOutSum_All   '生産出庫
    Dim xcurHaikiOutSum_All     '廃棄出庫
    Dim xcurTheoreticalSum_All  '理論在庫
    Dim xcurThisTanaSum_All     '今回棚卸
    Dim xcurDiffernceSum_All    '差異
    Dim xcurPrevPrevTanaSum_All '前々回棚卸
    Dim xcurKingakuInSum_All    '入庫金額
    Dim xcurKingakuUseSum_All   '使用金額
    
    '初期値のセット
    xCellClass = ""
    xHeaderKey1 = ""
    xHeaderKey2 = ""
    xGroupTitle1 = cfTryCStr(aparrRecordTbl(P_CON_COL_GROUPHEADER_TITLE_1,0))
    xGroupTitle2 = cfTryCStr(aparrRecordTbl(P_CON_COL_GROUPHEADER_TITLE_2,0))
    xMessageFlg = False
    xMessage = ""
    
    xTmpSum = 0
    xTmpSum_Header1 = cfTryCCur(aparrRecordTbl(P_CON_COL_TANAOROSHI_SUM_KIGYO, 0), 0)
    xTmpSum_Header2 = cfTryCCur(aparrRecordTbl(P_CON_COL_TANAOROSHI_SUM_GROUP1, 0), 0)
    
    xcurPrevTanaSum_1       = 0
    xcurShiireSum_1         = 0
    xcurSeisanInSum_1       = 0
    xcurFurikaeInSum_1      = 0
    xcurUriageOutSum_1      = 0
    xcurSeisanOutSum_1      = 0
    xcurFurikaeOutSum_1     = 0
    xcurHaikiOutSum_1       = 0
    xcurTheoreticalSum_1    = 0
    xcurThisTanaSum_1       = 0
    xcurDiffernceSum_1      = 0
    xcurPrevPrevTanaSum_1   = 0
    xcurKingakuInSum_1      = 0
    xcurKingakuUseSum_1     = 0
    
    
    xcurPrevTanaSum_2       = 0
    xcurShiireSum_2         = 0
    xcurSeisanInSum_2       = 0
    xcurFurikaeInSum_2      = 0
    xcurUriageOutSum_2      = 0
    xcurSeisanOutSum_2      = 0
    xcurFurikaeOutSum_2     = 0
    xcurHaikiOutSum_2       = 0
    xcurTheoreticalSum_2    = 0
    xcurThisTanaSum_2       = 0
    xcurDiffernceSum_2      = 0
    xcurPrevPrevTanaSum_2   = 0
    xcurKingakuInSum_2      = 0
    xcurKingakuUseSum_2     = 0
    
    xcurPrevTanaSum_All     = 0 
    xcurShiireSum_All       = 0
    xcurSeisanInSum_All     = 0
    xcurFurikaeInSum_All    = 0
    xcurUriageOutSum_All    = 0
    xcurSeisanOutSum_All    = 0
    xcurFurikaeOutSum_All   = 0
    xcurHaikiOutSum_All     = 0
    xcurTheoreticalSum_All  = 0
    xcurThisTanaSum_All     = 0
    xcurDiffernceSum_All    = 0
    xcurPrevPrevTanaSum_All = 0
    xcurKingakuInSum_All    = 0
    xcurKingakuUseSum_All   = 0
    
    If apintOutputFormat = P_CON_OUTPUT_FORMAT_TATE Then
        '出力フォーマット：使用金額一覧→前々回棚卸に関する注意書き表示判断
        If apintKikanShiteiKubun = P_CON_KIKANSHITEI_KUBUN_RANGE And apintTenpoIndex = 0 Then
            '日付範囲指定で検索 And 店舗選択無し の場合→前々回棚卸の注意書きを表示
            xMessageFlg = True
            xMessage = P_CON_ATTENTION_MESSAGE_PREV_PREV_TANAOROSHI
        End If
    End If
    

%>
<table class="tbl_radius tbl_shadow">
<%
    '==テーブルヘッダー部==
    Select Case apintOutputFormat
    Case P_CON_OUTPUT_FORMAT_YOKO
        '<<実在庫理論在庫比較>>
        Call asCreateHtml_MeisaiSearch_TableHeader_Compare()
    Case P_CON_OUTPUT_FORMAT_TATE
        '<<使用金額一覧>>
        Call asCreateHtml_MeisaiSearch_TableHeader_Ichiran()
    End Select
    
    '==テーブル明細部==
    For xIdx = 0 To UBound(aparrRecordTbl, 2)
        '*明細_ヘッダー/フッター部*
        If xHeaderKey1 <> cfTryCStr(aparrRecordTbl(P_CON_COL_GROUPHEADER_1,xIdx)) Then
            If xHeaderKey1 <> "" Then
                If xHeaderKey2 <> "" Then
                    '--ﾍｯﾀﾞ2合計レコードを出力
                    Select Case apintOutputFormat
                    Case P_CON_OUTPUT_FORMAT_YOKO
                        '<<実在庫理論在庫比較>>
                        Call asCreateHtml_MeisaiTotal_Compare("cell_field_sum1", _ 
                                                               xGroupTitle2 & "計", _
                                                               xTmpSum_Header2, _
                                                               xcurPrevTanaSum_2, _
                                                               xcurShiireSum_2, _
                                                               xcurSeisanInSum_2, _
                                                               xcurFurikaeInSum_2, _
                                                               xcurUriageOutSum_2, _
                                                               xcurSeisanOutSum_2, _
                                                               xcurFurikaeOutSum_2, _
                                                               xcurHaikiOutSum_2, _
                                                               xcurTheoreticalSum_2, _
                                                               xcurThisTanaSum_2, _
                                                               xcurDiffernceSum_2)
                    Case P_CON_OUTPUT_FORMAT_TATE
                    '<<使用金額一覧>>
                        Call asCreateHtml_MeisaiTotal_Ichiran("cell_field_sum1", _ 
                                                              xGroupTitle2 & "計", _
                                                              xcurPrevPrevTanaSum_2, _
                                                              xcurPrevTanaSum_2, _
                                                              xcurKingakuInSum_2, _
                                                              xcurThisTanaSum_2, _
                                                              xcurKingakuUseSum_2)
                    End Select
                End If
                '--ﾍｯﾀﾞ1合計レコードを出力
                Select Case apintOutputFormat
                Case P_CON_OUTPUT_FORMAT_YOKO
                    '<<実在庫理論在庫比較>>
                    Call asCreateHtml_MeisaiTotal_Compare("cell_field_sum1", _ 
                                                           xGroupTitle1 & "計", _
                                                           xTmpSum_Header1, _
                                                           xcurPrevTanaSum_1, _
                                                           xcurShiireSum_1, _
                                                           xcurSeisanInSum_1, _
                                                           xcurFurikaeInSum_1, _
                                                           xcurUriageOutSum_1, _
                                                           xcurSeisanOutSum_1, _
                                                           xcurFurikaeOutSum_1, _
                                                           xcurHaikiOutSum_1, _
                                                           xcurTheoreticalSum_1, _
                                                           xcurThisTanaSum_1, _
                                                           xcurDiffernceSum_1)
                Case P_CON_OUTPUT_FORMAT_TATE
                    '<<使用金額一覧>>
                    Call asCreateHtml_MeisaiTotal_Ichiran("cell_field_sum1", _ 
                                                          xGroupTitle1 & "計", _
                                                          xcurPrevPrevTanaSum_1, _
                                                          xcurPrevTanaSum_1, _
                                                          xcurKingakuInSum_1, _
                                                          xcurThisTanaSum_1, _
                                                          xcurKingakuUseSum_1)
                End Select
            End If
            '--ｸﾞﾙｰﾌﾟﾍｯﾀﾞ1を出力
            Call asCreateHtml_MeisaiHeader(cfIIf(apintOutputFormat=P_CON_OUTPUT_FORMAT_YOKO, 14, 6), aparrRecordTbl(P_CON_COL_GROUPHEADER_1,xIdx))
            '--キーのセット
            xHeaderKey1 = cfTryCStr(aparrRecordTbl(P_CON_COL_GROUPHEADER_1,xIdx))
            xHeaderKey2 = ""
            '--構成比計算用の金額を取得
            xTmpSum_Header1 = cfTryCCur(aparrRecordTbl(P_CON_COL_TANAOROSHI_SUM_KIGYO, xIdx), 0)
            xTmpSum_Header2 = cfTryCCur(aparrRecordTbl(P_CON_COL_TANAOROSHI_SUM_GROUP1, xIdx), 0)
            '--集計項目を初期化
            xcurPrevTanaSum_1       = 0
            xcurShiireSum_1         = 0
            xcurSeisanInSum_1       = 0
            xcurFurikaeInSum_1      = 0
            xcurUriageOutSum_1      = 0
            xcurSeisanOutSum_1      = 0
            xcurFurikaeOutSum_1     = 0
            xcurHaikiOutSum_1       = 0
            xcurTheoreticalSum_1    = 0
            xcurThisTanaSum_1       = 0
            xcurDiffernceSum_1      = 0
            xcurPrevPrevTanaSum_1   = 0
            xcurKingakuInSum_1      = 0
            xcurKingakuUseSum_1     = 0
            
            xcurPrevTanaSum_2       = 0
            xcurShiireSum_2         = 0
            xcurSeisanInSum_2       = 0
            xcurFurikaeInSum_2      = 0
            xcurUriageOutSum_2      = 0
            xcurSeisanOutSum_2      = 0
            xcurFurikaeOutSum_2     = 0
            xcurHaikiOutSum_2       = 0
            xcurTheoreticalSum_2    = 0
            xcurThisTanaSum_2       = 0
            xcurDiffernceSum_2      = 0
            xcurPrevPrevTanaSum_2   = 0
            xcurKingakuInSum_2      = 0
            xcurKingakuUseSum_2     = 0
            '--背景色のリセット
            xCellClass = ""
            
        End If
        If xHeaderKey2 <> cfTryCStr(aparrRecordTbl(P_CON_COL_GROUPHEADER_2,xIdx)) Then
            If xHeaderKey2 <> "" Then
                '--ﾍｯﾀﾞ2合計レコードを出力
                Select Case apintOutputFormat
                Case P_CON_OUTPUT_FORMAT_YOKO
                    '<<実在庫理論在庫比較>>
                    Call asCreateHtml_MeisaiTotal_Compare("cell_field_sum1", _ 
                                                           xGroupTitle2 & "計", _
                                                           xTmpSum_Header2, _
                                                           xcurPrevTanaSum_2, _
                                                           xcurShiireSum_2, _
                                                           xcurSeisanInSum_2, _
                                                           xcurFurikaeInSum_2, _
                                                           xcurUriageOutSum_2, _
                                                           xcurSeisanOutSum_2, _
                                                           xcurFurikaeOutSum_2, _
                                                           xcurHaikiOutSum_2, _
                                                           xcurTheoreticalSum_2, _
                                                           xcurThisTanaSum_2, _
                                                           xcurDiffernceSum_2)
                Case P_CON_OUTPUT_FORMAT_TATE
                '<<使用金額一覧>>
                    Call asCreateHtml_MeisaiTotal_Ichiran("cell_field_sum1", _ 
                                                          xGroupTitle2 & "計", _
                                                          xcurPrevPrevTanaSum_2, _
                                                          xcurPrevTanaSum_2, _
                                                          xcurKingakuInSum_2, _
                                                          xcurThisTanaSum_2, _
                                                          xcurKingakuUseSum_2)
                End Select
            End If
            '--ｸﾞﾙｰﾌﾟﾍｯﾀﾞ2を出力
            Call asCreateHtml_MeisaiHeader(cfIIf(apintOutputFormat=P_CON_OUTPUT_FORMAT_YOKO, 14, 6), aparrRecordTbl(P_CON_COL_GROUPHEADER_2,xIdx))
            '--キーのセット
            xHeaderKey2 = cfTryCStr(aparrRecordTbl(P_CON_COL_GROUPHEADER_2,xIdx))
            '--構成比計算用の金額を取得
            xTmpSum_Header2 = cfTryCCur(aparrRecordTbl(P_CON_COL_TANAOROSHI_SUM_GROUP1, xIdx), 0)
            '--集計項目を初期化
            xcurPrevTanaSum_2       = 0
            xcurShiireSum_2         = 0
            xcurSeisanInSum_2       = 0
            xcurFurikaeInSum_2      = 0
            xcurUriageOutSum_2      = 0
            xcurSeisanOutSum_2      = 0
            xcurFurikaeOutSum_2     = 0
            xcurHaikiOutSum_2       = 0
            xcurTheoreticalSum_2    = 0
            xcurThisTanaSum_2       = 0
            xcurDiffernceSum_2      = 0
            xcurPrevPrevTanaSum_2   = 0
            xcurKingakuInSum_2      = 0
            xcurKingakuUseSum_2     = 0
            '--背景色のリセット
            xCellClass = ""
        End If
        
        '*明細_明細部*
        xCellClass = afToggleCellClass(xCellClass)
        '注意書き表示フラグのチェック(1件でも理論在庫を使用していれば表示する)
        If CBool(aparrRecordTbl(P_CON_COL_THEORETICAL_VALUE_FLG,xIdx)) Then
            xMessageFlg = True
            xMessage = P_CON_ATTENTION_MESSAGE_THEORETICALSTOCK
        End If
        
        Select Case apintOutputFormat
        Case P_CON_OUTPUT_FORMAT_YOKO
            '<<実在庫理論在庫比較>>
            '--構成比計算用の金額を取得
            If xHeaderKey2 <> "" Then
                xTmpSum = cfTryCCur(aparrRecordTbl(P_CON_COL_TANAOROSHI_SUM_GROUP2,xIdx), 0)
            ElseIf xHeaderKey1 <> "" Then
                xTmpSum = cfTryCCur(aparrRecordTbl(P_CON_COL_TANAOROSHI_SUM_GROUP1,xIdx), 0)
            Else
                xTmpSum = cfTryCCur(aparrRecordTbl(P_CON_COL_TANAOROSHI_SUM_KIGYO,xIdx), 0)
            End If
            Call asCreateHtml_Meisai_Meisai_Compare(xCellClass, xIdx, xTmpSum)
            '--集計項目を計算
            If Not apblnIsKaiPage Then
                '※全体の合計を表示するのは第一キーでの改ページが無い場合のみ
                xcurPrevTanaSum_All     = xcurPrevTanaSum_All + cfTryCCur(aparrRecordTbl(P_CON_COL_PREV_TANAOROSHI_KINGAKU,xIdx),0) 
                xcurShiireSum_All       = xcurShiireSum_All + cfTryCCur(aparrRecordTbl(P_CON_COL_SHIIRE_KINGAKU_IN,xIdx),0) 
                xcurSeisanInSum_All     = xcurSeisanInSum_All + cfTryCCur(aparrRecordTbl(P_CON_COL_SEISAN_KINGAKU_IN,xIdx),0) 
                xcurFurikaeInSum_All    = xcurFurikaeInSum_All + cfTryCCur(aparrRecordTbl(P_CON_COL_FURIKAE_KINGAKU_IN,xIdx),0) 
                xcurUriageOutSum_All    = xcurUriageOutSum_All + cfTryCCur(aparrRecordTbl(P_CON_COL_URIAGE_KINGAKU_OUT,xIdx),0) 
                xcurSeisanOutSum_All    = xcurSeisanOutSum_All + cfTryCCur(aparrRecordTbl(P_CON_COL_SEISAN_KINGAKU_OUT,xIdx),0) 
                xcurFurikaeOutSum_All   = xcurFurikaeOutSum_All + cfTryCCur(aparrRecordTbl(P_CON_COL_FURIKAE_KINGAKU_OUT,xIdx),0) 
                xcurHaikiOutSum_All     = xcurHaikiOutSum_All + cfTryCCur(aparrRecordTbl(P_CON_COL_HAIKI_KINGAKU_OUT,xIdx),0) 
                xcurTheoreticalSum_All  = xcurTheoreticalSum_All + cfTryCCur(aparrRecordTbl(P_CON_COL_CALC_TEHORETICALSTOCK,xIdx),0) 
                xcurThisTanaSum_All     = xcurThisTanaSum_All + cfTryCCur(aparrRecordTbl(P_CON_COL_THIS_TANAOROSHI_KINGAKU,xIdx),0)
                xcurDiffernceSum_All    = xcurDiffernceSum_All + cfTryCCur(aparrRecordTbl(P_CON_COL_CALC_DIFFERENCE,xIdx),0)
            End If
            
            xcurPrevTanaSum_1       = xcurPrevTanaSum_1 + cfTryCCur(aparrRecordTbl(P_CON_COL_PREV_TANAOROSHI_KINGAKU,xIdx),0)
            xcurShiireSum_1         = xcurShiireSum_1 + cfTryCCur(aparrRecordTbl(P_CON_COL_SHIIRE_KINGAKU_IN,xIdx),0) 
            xcurSeisanInSum_1       = xcurSeisanInSum_1 + cfTryCCur(aparrRecordTbl(P_CON_COL_SEISAN_KINGAKU_IN,xIdx),0) 
            xcurFurikaeInSum_1      = xcurFurikaeInSum_1 + cfTryCCur(aparrRecordTbl(P_CON_COL_FURIKAE_KINGAKU_IN,xIdx),0) 
            xcurUriageOutSum_1      = xcurUriageOutSum_1 + cfTryCCur(aparrRecordTbl(P_CON_COL_URIAGE_KINGAKU_OUT,xIdx),0) 
            xcurSeisanOutSum_1      = xcurSeisanOutSum_1 + cfTryCCur(aparrRecordTbl(P_CON_COL_SEISAN_KINGAKU_OUT,xIdx),0) 
            xcurFurikaeOutSum_1     = xcurFurikaeOutSum_1 + cfTryCCur(aparrRecordTbl(P_CON_COL_FURIKAE_KINGAKU_OUT,xIdx),0) 
            xcurHaikiOutSum_1       = xcurHaikiOutSum_1 + cfTryCCur(aparrRecordTbl(P_CON_COL_HAIKI_KINGAKU_OUT,xIdx),0) 
            xcurTheoreticalSum_1    = xcurTheoreticalSum_1 + cfTryCCur(aparrRecordTbl(P_CON_COL_CALC_TEHORETICALSTOCK,xIdx),0) 
            xcurThisTanaSum_1       = xcurThisTanaSum_1 + cfTryCCur(aparrRecordTbl(P_CON_COL_THIS_TANAOROSHI_KINGAKU,xIdx),0)
            xcurDiffernceSum_1      = xcurDiffernceSum_1 + cfTryCCur(aparrRecordTbl(P_CON_COL_CALC_DIFFERENCE,xIdx),0) 
            
            xcurPrevTanaSum_2       = xcurPrevTanaSum_2 + cfTryCCur(aparrRecordTbl(P_CON_COL_PREV_TANAOROSHI_KINGAKU,xIdx),0)
            xcurShiireSum_2         = xcurShiireSum_2 + cfTryCCur(aparrRecordTbl(P_CON_COL_SHIIRE_KINGAKU_IN,xIdx),0) 
            xcurSeisanInSum_2       = xcurSeisanInSum_2 + cfTryCCur(aparrRecordTbl(P_CON_COL_SEISAN_KINGAKU_IN,xIdx),0) 
            xcurFurikaeInSum_2      = xcurFurikaeInSum_2 + cfTryCCur(aparrRecordTbl(P_CON_COL_FURIKAE_KINGAKU_IN,xIdx),0) 
            xcurUriageOutSum_2      = xcurUriageOutSum_2 + cfTryCCur(aparrRecordTbl(P_CON_COL_URIAGE_KINGAKU_OUT,xIdx),0) 
            xcurSeisanOutSum_2      = xcurSeisanOutSum_2 + cfTryCCur(aparrRecordTbl(P_CON_COL_SEISAN_KINGAKU_OUT,xIdx),0) 
            xcurFurikaeOutSum_2     = xcurFurikaeOutSum_2 + cfTryCCur(aparrRecordTbl(P_CON_COL_FURIKAE_KINGAKU_OUT,xIdx),0) 
            xcurHaikiOutSum_2       = xcurHaikiOutSum_2 + cfTryCCur(aparrRecordTbl(P_CON_COL_HAIKI_KINGAKU_OUT,xIdx),0) 
            xcurTheoreticalSum_2    = xcurTheoreticalSum_2 + cfTryCCur(aparrRecordTbl(P_CON_COL_CALC_TEHORETICALSTOCK,xIdx),0) 
            xcurThisTanaSum_2       = xcurThisTanaSum_2 + cfTryCCur(aparrRecordTbl(P_CON_COL_THIS_TANAOROSHI_KINGAKU,xIdx),0)
            xcurDiffernceSum_2      = xcurDiffernceSum_2 + cfTryCCur(aparrRecordTbl(P_CON_COL_CALC_DIFFERENCE,xIdx),0)  
                
            
        Case P_CON_OUTPUT_FORMAT_TATE
            '<<使用金額一覧>>
            Call asCreateHtml_Meisai_Meisai_Ichiran(xCellClass, xIdx)
            '--集計項目を計算
            If Not apblnIsKaiPage Then
                '※全体の合計を表示するのは第一キーでの改ページが無い場合のみ
                xcurPrevPrevTanaSum_All = xcurPrevPrevTanaSum_All + cfTryCCur(aparrRecordTbl(P_CON_COL_PREV_PREV_TANAOROSHI_KINGAKU,xIdx),0)
                xcurPrevTanaSum_All     = xcurPrevTanaSum_All + cfTryCCur(aparrRecordTbl(P_CON_COL_PREV_TANAOROSHI_KINGAKU,xIdx),0) 
                xcurKingakuInSum_All    = xcurKingakuInSum_All + cfTryCCur(aparrRecordTbl(P_CON_COL_CALC_KINGAKU_IN,xIdx),0) 
                xcurThisTanaSum_All     = xcurThisTanaSum_All + cfTryCCur(aparrRecordTbl(P_CON_COL_THIS_TANAOROSHI_KINGAKU,xIdx),0)
                xcurKingakuUseSum_All   = xcurKingakuUseSum_All + cfTryCCur(aparrRecordTbl(P_CON_COL_CALC_KINGAKU_USE,xIdx),0) 
            End If
            
            xcurPrevPrevTanaSum_1 = xcurPrevPrevTanaSum_1 + cfTryCCur(aparrRecordTbl(P_CON_COL_PREV_PREV_TANAOROSHI_KINGAKU,xIdx),0)
            xcurPrevTanaSum_1     = xcurPrevTanaSum_1 + cfTryCCur(aparrRecordTbl(P_CON_COL_PREV_TANAOROSHI_KINGAKU,xIdx),0) 
            xcurKingakuInSum_1    = xcurKingakuInSum_1 + cfTryCCur(aparrRecordTbl(P_CON_COL_CALC_KINGAKU_IN,xIdx),0) 
            xcurThisTanaSum_1     = xcurThisTanaSum_1 + cfTryCCur(aparrRecordTbl(P_CON_COL_THIS_TANAOROSHI_KINGAKU,xIdx),0)
            xcurKingakuUseSum_1   = xcurKingakuUseSum_1 + cfTryCCur(aparrRecordTbl(P_CON_COL_CALC_KINGAKU_USE,xIdx),0)
            
            xcurPrevPrevTanaSum_2 = xcurPrevPrevTanaSum_2 + cfTryCCur(aparrRecordTbl(P_CON_COL_PREV_PREV_TANAOROSHI_KINGAKU,xIdx),0)
            xcurPrevTanaSum_2     = xcurPrevTanaSum_2 + cfTryCCur(aparrRecordTbl(P_CON_COL_PREV_TANAOROSHI_KINGAKU,xIdx),0) 
            xcurKingakuInSum_2    = xcurKingakuInSum_2 + cfTryCCur(aparrRecordTbl(P_CON_COL_CALC_KINGAKU_IN,xIdx),0) 
            xcurThisTanaSum_2     = xcurThisTanaSum_2 + cfTryCCur(aparrRecordTbl(P_CON_COL_THIS_TANAOROSHI_KINGAKU,xIdx),0)
            xcurKingakuUseSum_2   = xcurKingakuUseSum_2 + cfTryCCur(aparrRecordTbl(P_CON_COL_CALC_KINGAKU_USE,xIdx),0)
        End Select
        
    
    Next
    
    '*明細_フッター部*
    If xHeaderKey2 <> "" Then
        '--ﾍｯﾀﾞ2合計レコードを出力
        Select Case apintOutputFormat
        Case P_CON_OUTPUT_FORMAT_YOKO
            '<<実在庫理論在庫比較>>
            Call asCreateHtml_MeisaiTotal_Compare("cell_field_sum1", _ 
                                                   xGroupTitle2 & "計", _
                                                   xTmpSum_Header2, _
                                                   xcurPrevTanaSum_2, _
                                                   xcurShiireSum_2, _
                                                   xcurSeisanInSum_2, _
                                                   xcurFurikaeInSum_2, _
                                                   xcurUriageOutSum_2, _
                                                   xcurSeisanOutSum_2, _
                                                   xcurFurikaeOutSum_2, _
                                                   xcurHaikiOutSum_2, _
                                                   xcurTheoreticalSum_2, _
                                                   xcurThisTanaSum_2, _
                                                   xcurDiffernceSum_2)
        Case P_CON_OUTPUT_FORMAT_TATE
        '<<使用金額一覧>>
            Call asCreateHtml_MeisaiTotal_Ichiran("cell_field_sum1", _ 
                                                  xGroupTitle2 & "計", _
                                                  xcurPrevPrevTanaSum_2, _
                                                  xcurPrevTanaSum_2, _
                                                  xcurKingakuInSum_2, _
                                                  xcurThisTanaSum_2, _
                                                  xcurKingakuUseSum_2)
        End Select
    End If
    If xHeaderKey1 <> "" Then
        '--ﾍｯﾀﾞ1合計レコードを出力
        Select Case apintOutputFormat
        Case P_CON_OUTPUT_FORMAT_YOKO
            '<<実在庫理論在庫比較>>
            Call asCreateHtml_MeisaiTotal_Compare("cell_field_sum1", _ 
                                                   xGroupTitle1 & "計", _
                                                   xTmpSum_Header1, _
                                                   xcurPrevTanaSum_1, _
                                                   xcurShiireSum_1, _
                                                   xcurSeisanInSum_1, _
                                                   xcurFurikaeInSum_1, _
                                                   xcurUriageOutSum_1, _
                                                   xcurSeisanOutSum_1, _
                                                   xcurFurikaeOutSum_1, _
                                                   xcurHaikiOutSum_1, _
                                                   xcurTheoreticalSum_1, _
                                                   xcurThisTanaSum_1, _
                                                   xcurDiffernceSum_1)
        Case P_CON_OUTPUT_FORMAT_TATE
            '<<使用金額一覧>>
            Call asCreateHtml_MeisaiTotal_Ichiran("cell_field_sum1", _ 
                                                  xGroupTitle1 & "計", _
                                                  xcurPrevPrevTanaSum_1, _
                                                  xcurPrevTanaSum_1, _
                                                  xcurKingakuInSum_1, _
                                                  xcurThisTanaSum_1, _
                                                  xcurKingakuUseSum_1)
        End Select
    End If
    
    If Not apblnIsKaiPage Then
    '※全体の合計を表示するのは第一キーでの改ページが無い場合のみ
        '--合計レコードを出力
        Select Case apintOutputFormat
        Case P_CON_OUTPUT_FORMAT_YOKO
            '<<実在庫理論在庫比較>>
            Call asCreateHtml_MeisaiTotal_Compare("cell_field_sum2", _ 
                                                   "合計", _
                                                   -999, _
                                                   xcurPrevTanaSum_All, _
                                                   xcurShiireSum_All, _
                                                   xcurSeisanInSum_All, _
                                                   xcurFurikaeInSum_All, _
                                                   xcurUriageOutSum_All, _
                                                   xcurSeisanOutSum_All, _
                                                   xcurFurikaeOutSum_All, _
                                                   xcurHaikiOutSum_All, _
                                                   xcurTheoreticalSum_All, _
                                                   xcurThisTanaSum_All, _
                                                   xcurDiffernceSum_All)
        Case P_CON_OUTPUT_FORMAT_TATE
            '<<使用金額一覧>>
            Call asCreateHtml_MeisaiTotal_Ichiran("cell_field_sum1", _ 
                                                  "合計", _
                                                  xcurPrevPrevTanaSum_All, _
                                                  xcurPrevTanaSum_All, _
                                                  xcurKingakuInSum_All, _
                                                  xcurThisTanaSum_All, _
                                                  xcurKingakuUseSum_All)
        End Select
    End If
    
%>
</table>
<%If xMessageFlg Then %>
<br>
<table>
<tr>
    <td class="cell_left">
        <% cwStr(xMessage)%>
    </td>
</tr>
</table>
<%End If %>
<%''【引継用hidden項目】' %>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>" />
<input type="hidden" id="hidMeisaiHeaderKey1" value="<% cwStr(apintHeaderKey_1) %>" />
<input type="hidden" id="hidMeisaiHeaderKey2" value="<% cwStr(apintHeaderKey_2) %>" />
<input type="hidden" id="hidMeisaiHeaderKey3" value="<% cwStr(apintHeaderKey_3) %>" />
<input type="hidden" id="hidMeisaiOutputFormat" value="<% cwStr(apintOutputFormat) %>" />
<input type="hidden" id="hidMeisaiIsKaiPage" value="<% cwStr(cfIIf(apblnIsKaiPage,1,0)) %>" />
<input type="hidden" id="strWorkCreateDate"   value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="strSourceId"     />
<input type="hidden" id="hidMeisaiSelKigyo"     />
<input type="hidden" id="hidMeisaiSelHeaderKey"     />
<input type="hidden" id="hidPrevKigyoFlg"    value="0" /><%'※『前のデータ』ボタンで企業をまたいで戻る際にJacascirptで1にする' %>
<input type="hidden" id="hidMeisaiTaishoKikanLabel" value="<% cwStr(apstrTaishoKikanLabel) %>" /><%'※SVRﾛｸﾞｲﾝ時の対象期間ラベルの切り替え用' %>
<%'※使用金額一覧時のメッセージ表示判断用' %>
<input type="hidden" id="hidKikanShiteiKubun" value ="<%cwStr(apintKikanShiteiKubun) %>"     />
<input type="hidden" id="hidselTenpoIndex" value ="<%cwStr(apintTenpoIndex) %>"     />

<%
End Sub

Sub asCreateHtml_MeisaiSearch_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Kensaku()
'*  機能概要    : 検索処理結果HTML(検索条件部)を出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.3.6 新規作成 by森川
'************************************************************************
    Dim xVisibilityButtonPrev       '「前のデータ」ボタンのvisibility値
    Dim xVisibilityButtonNext       '「次のデータ」ボタンのvisibility値
    Dim xDisplayButtonTable         'ボタン表示領域テーブルのdisplay値
    
    Dim xVisibilityPdfButtonSelect  'PDF出力ボタンのvisibility値
    
    
    'PDF出力ボタン表示制御
    xVisibilityPdfButtonSelect = "hidden"
    If aplngKigyoCnt > 1 or aplngHeaderKeyCnt > 1 Then
        xVisibilityPdfButtonSelect = "visible"    
    End If
    

%>
<div class="clearfix" style="padding-top: 10px">
    <!-- 前へ / 次へ ボタン (※初期値は非表示・javascriptにて表示制御を行う)-->
    <table>
    <tr>
        <td width="100px;">
            <img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button img_left nodisp" id="btnPrevData" alt="前のデータ" title="前のデータ"
             onclick="asOnclick_PageMoveBtn(this.id);" />
        </td>  
        <td width="100px;">
            <img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button img_right nodisp" id="btnNextData" alt="次のデータ" title="次のデータ"
             onclick="asOnclick_PageMoveBtn(this.id);" />
        </td>
    </tr>
    </table>
    <div class="divKensakuJyoken left" style="margin : 5px;">
    <table>
        <colgroup>
            <col width="80px">
            <col width="*">
            <col width="350px">
            <col width="120px">
            <col width="*">
            <col width="150px">
        </colgroup>
        <tr>
            <td>対象期間</td>
            <td>：</td>
            <td><span id ="lblMeisaiTaishoKikan"><% cwStr(apstrTaishoKikanLabel) %></span></td>
            <td>出力フォーマット</td>
            <td>：</td>
            <td><% cwStr(afGetOutputFormatLabel(apintOutputFormat)) %></td>
        </tr>
        <%If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then %>
        <tr>
            <td><%cwStr(cfIIf(apintFcMode = G_CON_FC_MODE_SEE, "企業名(R)", "企業名(E)")) %></td>
            <td>：</td>
            <td colspan="4">
                <select id="selKigyo_meisai" name="selKigyo_meisai" class="sel_MeisaiTenpo" onchange="asReDisplay_MeisaiSearch(this.id);">
                    <% Call csMakeTblList(aparrKigyoList, aplngKigyoCnt, 0, 1, aplngMeisaiSelKigyo) %>
                </select>
            </td>
        </tr>
        <%End If %>
        <tr>
            <td>第一キー</td>
            <td>：</td>
            <td colspan="4">
                <% cwStr(afGetKeyLabel(apintHeaderKey_1))%>
                <%If aplngHeaderKeyCnt > 0 Then %>
                &nbsp;
                <select id="selHeaderKey" name="selHeaderKey" class="sel_MeisaiTenpo <%cwStr(cfIIf(apblnIsKaiPage,"","nodisp")) %>" onchange="asReDisplay_MeisaiSearch(this.id);">
                    <% Call csMakeTblList(aparrHeaderKeyList, aplngHeaderKeyCnt, 0, 1, apstrSelKeyCD) %>
                </select>
                <%End If%>
            </td>
        </tr>
        <tr>
            <td>第二キー</td>
            <td>：</td>
            <td colspan="4"><% cwStr(afGetKeyLabel(apintHeaderKey_2)) %></td>
        </tr>
        <tr>
            <td>第三キー</td>
            <td>：</td>
            <td colspan="4"><% cwStr(afGetKeyLabel(apintHeaderKey_3)) %></td>
        </tr>
        
        </table>
    </div>
</div>
<!-- PDF出力ﾎﾞﾀﾝ表示 -->
<br>
<table>
    <tr>
        <!-- 全データ出力 -->
        <td width="100px">
            <img src="<% = G_CON_IMG_BTN_ALLDATA_PDF%>" class="img_button" id="btnOutPDFAll" alt="全データPDF出力" title="全データPDF出力"
            onclick="asReDisplay_MeisaiSearch(this.id);" style="margin-right:10px;" />
        </td>
        <!-- 選択データ出力 -->
        <td width="100px">
            <img src="<% = G_CON_IMG_BTN_SELECTDATA_PDF%>" class="img_button" id="btnOutPDFSelect" alt="選択データPDF出力" title="選択データPDF出力"
             onclick="asReDisplay_MeisaiSearch(this.id);" style="visibility:<% = xVisibilityPdfButtonSelect%>;"/>
        </td>
    </tr>
</table>
<%If apintFcMode <> G_CON_FC_MODE_SVR Then    'SVR時は在庫締表示しない%>
<table style="width:750px">
<tr>
    <td></td>
    <td class="cell_right">
        <div class="divZaikoShimeText"><% cwStr(apstrZaikoShimeLabel)%></div>
    </td>
</tr>
</table>
<%End If %>
<%'ﾍﾟｰｼﾞ遷移ボタン表示制御用hidden項目' %>
<input type="hidden" id="hidMeisaiKigyoListCnt" value="<% cwStr(aplngKigyoCnt) %>" />
<input type="hidden" id="hidMeisaiKeyCDListCnt" value="<% cwStr(aplngHeaderKeyCnt) %>" />
<%
End Sub

Sub asCreateHtml_MeisaiSearch_TableHeader_Compare()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader_Compare()
'*  機能概要    : <<実在庫理論在庫比較>>のヘッダー部を出力
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.3.6 新規作成 by森川
'************************************************************************
%>
<%'棚卸日' %>
<tr>
    <td colspan="3"></td>
    <td nowrap><% cwStr("(" & apdatePrevTanaoroshiDate & ")") %></td>
    <td colspan="8"></td>
    <td nowrap><% cwStr("(" & apdateThisTanaoroshiDate & ")") %></td>
    <td></td>
</tr>
<%'ヘッダー' %>
<tr>
    <td class="cell_header cell_center" nowrap><%cwStr(apstrMeisaiTitle) %>名</td>
    <td class="cell_header cell_center" nowrap>棚卸</td>
    <td class="cell_header cell_center" nowrap>構成比</td>
    <td class="cell_header cell_center" nowrap>前回棚卸</td>
    <td class="cell_header cell_center" nowrap>仕入入庫</td>
    <td class="cell_header cell_center" nowrap>生産入庫</td>
    <td class="cell_header cell_center" nowrap>振替入庫</td>
    <td class="cell_header cell_center" nowrap>売上出庫</td>
    <td class="cell_header cell_center" nowrap>生産出庫</td>
    <td class="cell_header cell_center" nowrap>振替出庫</td>
    <td class="cell_header cell_center" nowrap>廃棄出庫</td>
    <td class="cell_header cell_center" nowrap>理論在庫</td>
    <td class="cell_header cell_center" nowrap>今回棚卸</td>
    <td class="cell_header cell_center" nowrap>差異</td>
</tr>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_TableHeader_Ichiran()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader_Ichiran()
'*  機能概要    : <<使用金額一覧>>のヘッダー部を出力
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.3.6 新規作成 by森川
'************************************************************************
%>
<%'棚卸日' %>
<tr>
    <td></td>
    <td nowrap><% cwStr(cfIIf(apdatePrev_PrevTanaoroshidate="","","(" & apdatePrev_PrevTanaoroshidate & ")")) %></td>
    <td nowrap><% cwStr("(" & apdatePrevTanaoroshiDate & ")") %></td>
    <td></td>
    <td nowrap><% cwStr("(" & apdateThisTanaoroshiDate & ")") %></td>
    <td></td>
</tr>
<%'ヘッダー' %>
<tr>
    <td class="cell_header cell_center" nowrap><%cwStr(apstrMeisaiTitle) %>名</td>
    <td class="cell_header cell_center" nowrap>前々回棚卸</td>
    <td class="cell_header cell_center" nowrap>前回棚卸</td>
    <td class="cell_header cell_center" nowrap>入庫金額</td>
    <td class="cell_header cell_center" nowrap>今回棚卸</td>
    <td class="cell_header cell_center" nowrap>使用金額</td>
</tr>
<%
End Sub

Sub asCreateHtml_MeisaiHeader(vintColspan, vText)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiHeader()
'*  機能概要    : <<実在庫理論在庫比較>>のヘッダー部を出力
'*  引数        : ByVal vintColspan : セルのColspan
'*              : ByVal vText       : ヘッダ行のテキスト
'*  備考        : 
'*  更新履歴    : Rev 15.3.6 新規作成 by森川
'************************************************************************
%>
<tr>
    <td class="cell_field cell_field_sum1 cell_left" colspan="<%cwStr(vintColspan) %>"><%cwStr(vText)%></td>
</tr>
<%
End Sub

Sub asCreateHtml_Meisai_Meisai_Compare(ByVal vCellClass, ByVal vIdx, ByVal vSum)
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Meisai_Compare()
'*  機能概要    : <<実在庫理論在庫比較>>の明細を出力
'*  引数        : ByVal vCellClass : セルのクラス
'*              : ByVal vIdx       : 行INDEX
'*              : ByVal vSum       : 構成比計算用の合計値
'*  備考        : 
'*  更新履歴    : Rev 15.3.6 新規作成 by森川
'************************************************************************
%>

<tr>
    <!--明細項目名-->
    <td class="<% =vCellClass %> cell_left" nowrap><%cwStr(aparrRecordTbl(P_CON_COL_MEISAIKOUMOKU,vIdx)) %></td>
    <!--棚卸-->
    <td class="<% =vCellClass %> cell_right" nowrap><%cwStr(cfFormatCommaNumber(aparrRecordTbl(P_CON_COL_THIS_TANAOROSHI_KINGAKU,vIdx), 0)) %></td>
    <!--構成比-->
    <td class="<% =vCellClass %> cell_right" nowrap><%cwStr(cfFormatCommaNumber(afCalcComponentRatio(aparrRecordTbl(P_CON_COL_THIS_TANAOROSHI_KINGAKU,vIdx), vSum), 2)) %></td>
    <!--前回棚卸-->
    <td class="<% =vCellClass %> cell_right" nowrap><%cwStr(cfFormatCommaNumber(aparrRecordTbl(P_CON_COL_PREV_TANAOROSHI_KINGAKU,vIdx), 0)) %></td>
    <!--仕入入庫-->
    <td class="<% =vCellClass %> cell_right" nowrap><%cwStr(cfFormatCommaNumber(aparrRecordTbl(P_CON_COL_SHIIRE_KINGAKU_IN,vIdx), 0)) %></td>
    <!--生産入庫-->
    <td class="<% =vCellClass %> cell_right" nowrap><%cwStr(cfFormatCommaNumber(aparrRecordTbl(P_CON_COL_SEISAN_KINGAKU_IN,vIdx), 0)) %></td>
    <!--振替入庫-->
    <td class="<% =vCellClass %> cell_right" nowrap><%cwStr(cfFormatCommaNumber(aparrRecordTbl(P_CON_COL_FURIKAE_KINGAKU_IN,vIdx), 0)) %></td>
    <!--売上出庫-->
    <td class="<% =vCellClass %> cell_right" nowrap><%cwStr(cfFormatCommaNumber(aparrRecordTbl(P_CON_COL_URIAGE_KINGAKU_OUT,vIdx), 0)) %></td>
    <!--生産出庫-->
    <td class="<% =vCellClass %> cell_right" nowrap><%cwStr(cfFormatCommaNumber(aparrRecordTbl(P_CON_COL_SEISAN_KINGAKU_OUT,vIdx), 0)) %></td>
    <!--振替出庫-->
    <td class="<% =vCellClass %> cell_right" nowrap><%cwStr(cfFormatCommaNumber(aparrRecordTbl(P_CON_COL_FURIKAE_KINGAKU_OUT,vIdx), 0)) %></td>
    <!--廃棄出庫-->
    <td class="<% =vCellClass %> cell_right" nowrap><%cwStr(cfFormatCommaNumber(aparrRecordTbl(P_CON_COL_HAIKI_KINGAKU_OUT,vIdx), 0)) %></td>
    <!--理論在庫-->
    <td class="<% =vCellClass %> cell_right" nowrap><%cwStr(cfFormatCommaNumber(aparrRecordTbl(P_CON_COL_CALC_TEHORETICALSTOCK,vIdx), 0)) %></td>
    <!--今回棚卸-->
    <td class="<% =vCellClass %> cell_right" nowrap><%cwStr(cfFormatCommaNumber(aparrRecordTbl(P_CON_COL_THIS_TANAOROSHI_KINGAKU,vIdx), 0)) %></td>
    <!--差異-->
    <td class="<% =vCellClass %> cell_right" nowrap><%cwStr(cfFormatCommaNumber(aparrRecordTbl(P_CON_COL_CALC_DIFFERENCE,vIdx), 0)) %></td>
</tr>
<%
End Sub

Sub asCreateHtml_Meisai_Meisai_Ichiran(ByVal vCellClass, ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Meisai_Ichiran()
'*  機能概要    : <<使用金額一覧>>の明細を出力
'*  引数        : ByVal vCellClass : セルのクラス
'*              : ByVal vIdx       : 行INDEX
'*  備考        : 
'*  更新履歴    : Rev 15.3.6 新規作成 by森川
'************************************************************************
    
%>
<tr>
    <!--明細項目名-->
    <td class="<% =vCellClass %> cell_left" nowrap><%cwStr(aparrRecordTbl(P_CON_COL_MEISAIKOUMOKU,vIdx)) %></td>
    <!--前々回棚卸-->
    <td class="<% =vCellClass %> cell_right" nowrap><%cwStr(cfFormatCommaNumber(aparrRecordTbl(P_CON_COL_PREV_PREV_TANAOROSHI_KINGAKU,vIdx), 0)) %></td>
    <!--前回棚卸-->
    <td class="<% =vCellClass %> cell_right" nowrap><%cwStr(cfFormatCommaNumber(aparrRecordTbl(P_CON_COL_PREV_TANAOROSHI_KINGAKU,vIdx), 0)) %></td>
    <!--入庫金額-->
    <td class="<% =vCellClass %> cell_right" nowrap><%cwStr(cfFormatCommaNumber(aparrRecordTbl(P_CON_COL_CALC_KINGAKU_IN,vIdx), 0)) %></td>
    <!--今回棚卸-->
    <td class="<% =vCellClass %> cell_right" nowrap><%cwStr(cfFormatCommaNumber(aparrRecordTbl(P_CON_COL_THIS_TANAOROSHI_KINGAKU,vIdx), 0)) %></td>
    <!--使用金額-->
    <td class="<% =vCellClass %> cell_right" nowrap><%cwStr(cfFormatCommaNumber(aparrRecordTbl(P_CON_COL_CALC_KINGAKU_USE,vIdx),0)) %></td>
</tr>
<%
End Sub

Sub asCreateHtml_MeisaiTotal_Compare(ByVal vCellClass, _ 
                                     ByVal vText, _
                                     ByVal vSum, _
                                     ByVal vcurPrevTana, _
                                     ByVal vcurShiireIn, _
                                     ByVal vcurSeisanIn, _
                                     ByVal vcurFurikaeIn, _
                                     ByVal vcurUriageOut, _
                                     ByVal vcurSeisanOut, _
                                     ByVal vcurFurikaeOut, _
                                     ByVal vcurHaikiOut, _
                                     ByVal vcurTheoreticalStock, _
                                     ByVal vcurThisTana, _
                                     ByVal vcurDifference)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiTotal_Compare()
'*  機能概要    : <<実在庫理論在庫比較>>の合計レコードを出力
'*  引数        : ByVal vCellClass              : セルのクラス
'*              : ByVal vText                   : ヘッダ行のテキスト
'*              : ByVal vSum                    : 構成比計算用の合計値(総合計行(=-999)の場合は空白表示)
'*              : ByVal vcurPrevTana            : 前回棚卸の集計値
'*              : ByVal vcurShiireIn            : 仕入入庫の集計値
'*              : ByVal vcurSeisanIn            : 生産入庫の集計値
'*              : ByVal vcurFurikaeIn           : 振替入庫の集計値
'*              : ByVal vcurUriageOut           : 売上出庫の集計値
'*              : ByVal vcurSeisanOut           : 生産出庫の集計値
'*              : ByVal vcurFurikaeOut          : 振替出庫の集計値
'*              : ByVal vcurHaikiOut            : 廃棄出庫の集計値
'*              : ByVal vcurTheoreticalStock    : 理論在庫の集計値
'*              : ByVal vcurThisTana            : 今回棚卸の集計値
'*              : ByVal vcurDifference          : 差異の集計値
'*  備考        : 
'*  更新履歴    : Rev 15.3.6 新規作成 by森川
'************************************************************************
%>
<tr>
    <!--明細項目名-->
    <td class="cell_field <% =vCellClass %> cell_right" nowrap><%cwStr(vText) %></td>
    <!--棚卸-->
    <td class="cell_field <% =vCellClass %> cell_right" nowrap><%cwStr(cfFormatCommaNumber(vcurThisTana,0)) %></td>
    <!--構成比-->
    <td class="cell_field <% =vCellClass %> cell_right" nowrap><%cwStr(cfFormatCommaNumber(cfIIf(vSum = -999,"",afCalcComponentRatio(vcurThisTana, vSum)),2)) %></td>
    <!--前回棚卸-->
    <td class="cell_field <% =vCellClass %> cell_right" nowrap><%cwStr(cfFormatCommaNumber(vcurPrevTana,0)) %></td>
    <!--仕入入庫-->
    <td class="cell_field <% =vCellClass %> cell_right" nowrap><%cwStr(cfFormatCommaNumber(vcurShiireIn,0)) %></td>
    <!--生産入庫-->
    <td class="cell_field <% =vCellClass %> cell_right" nowrap><%cwStr(cfFormatCommaNumber(vcurSeisanIn,0)) %></td>
    <!--振替入庫-->
    <td class="cell_field <% =vCellClass %> cell_right" nowrap><%cwStr(cfFormatCommaNumber(vcurFurikaeIn,0)) %></td>
    <!--売上出庫-->
    <td class="cell_field <% =vCellClass %> cell_right" nowrap><%cwStr(cfFormatCommaNumber(vcurUriageOut,0)) %></td>
    <!--生産出庫-->
    <td class="cell_field <% =vCellClass %> cell_right" nowrap><%cwStr(cfFormatCommaNumber(vcurSeisanOut,0)) %></td>
    <!--振替出庫-->
    <td class="cell_field <% =vCellClass %> cell_right" nowrap><%cwStr(cfFormatCommaNumber(vcurFurikaeOut,0)) %></td>
    <!--廃棄出庫-->
    <td class="cell_field <% =vCellClass %> cell_right" nowrap><%cwStr(cfFormatCommaNumber(vcurHaikiOut,0)) %></td>
    <!--理論在庫-->
    <td class="cell_field <% =vCellClass %> cell_right" nowrap><%cwStr(cfFormatCommaNumber(vcurTheoreticalStock,0)) %></td>
    <!--今回棚卸-->
    <td class="cell_field <% =vCellClass %> cell_right" nowrap><%cwStr(cfFormatCommaNumber(vcurThisTana,0)) %></td>
    <!--差異-->
    <td class="cell_field <% =vCellClass %> cell_right" nowrap><%cwStr(cfFormatCommaNumber(vcurDifference,0)) %></td>
</tr>
<%
End Sub

Sub asCreateHtml_MeisaiTotal_Ichiran(ByVal vCellClass, _ 
                                     ByVal vText, _
                                     ByVal vcurPrevPrevTana, _
                                     ByVal vcurPrevTana, _
                                     ByVal vcurKingaku_In, _
                                     ByVal vcurThisTana, _
                                     ByVal vcurKingaku_Use)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiTotal_Ichiran()
'*  機能概要    : <<使用金額一覧>>の合計レコードを出力
'*  引数        : ByVal vCellClass              : セルのクラス
'*              : ByVal vText                   : ヘッダ行のテキスト
'*              : ByVal vcurPrevPrevTana        : 前々回棚卸の集計値
'*              : ByVal vcurPrevTana            : 前回棚卸の集計値
'*              : ByVal vcurKingaku_In          : 入庫金額の集計値
'*              : ByVal vcurThisTana            : 今回棚卸の集計値
'*              : ByVal vcurKingaku_Use         : 使用金額の集計値
'*  備考        : 
'*  更新履歴    : Rev 15.3.6 新規作成 by森川
'************************************************************************
%>
<tr>
    <!--明細項目名-->
    <td class="cell_field <% =vCellClass %> cell_right" nowrap><%cwStr(vText) %></td>
    <!--前々回棚卸-->
    <td class="cell_field <% =vCellClass %> cell_right" nowrap><%cwStr(cfFormatCommaNumber(vcurPrevPrevTana,0)) %></td>
    <!--前回棚卸-->
    <td class="cell_field <% =vCellClass %> cell_right" nowrap><%cwStr(cfFormatCommaNumber(vcurPrevTana,0)) %></td>
    <!--入庫金額-->
    <td class="cell_field <% =vCellClass %> cell_right" nowrap><%cwStr(cfFormatCommaNumber(vcurKingaku_In,0)) %></td>
    <!--今回棚卸-->
    <td class="cell_field <% =vCellClass %> cell_right" nowrap><%cwStr(cfFormatCommaNumber(vcurThisTana,0)) %></td>
    <!--使用金額-->
    <td class="cell_field <% =vCellClass %> cell_right" nowrap><%cwStr(cfFormatCommaNumber(vcurKingaku_Use,0)) %></td>
</tr>
<%

End Sub
                                     

Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.3.6 新規作成 by森川
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>

<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(apintResultCode) %>" />
<%  
End Sub

'******
'*----- 変換系の関数群（DBアクセスなし）
'******

Function afGetOutputFormatLabel(ByVal vintOutputFormat)
'************************************************************************
'*  関数名      : Function afGetOutputFormatLabel()
'*  機能概要    : 出力フォーマットのラベルを返却する
'*  引数        : ByVal vintOutputFormat : 出力フォーマット
'*  戻り値      : 出力フォーマットのラベル
'*  備考        : 
'*  更新履歴    : Rev 15.3.6 新規作成 by森川
'************************************************************************
    Dim xTmp
    
    Select Case vintOutputFormat
    Case P_CON_OUTPUT_FORMAT_YOKO
        xTmp = "実在庫理論在庫比較"
    Case P_CON_OUTPUT_FORMAT_TATE
        xTmp = "使用金額一覧"
    End Select
    
    afGetOutputFormatLabel = xTmp

End function

Function afGetKeyLabel(ByVal vintKeyCode)
'************************************************************************
'*  関数名      : Function afGetKeyLabel()
'*  機能概要    : キーのラベルを返却する
'*  引数        : ByVal vintKeyCode : キーのコード
'*  戻り値      : キーのラベル
'*  備考        : 
'*  更新履歴    : Rev 15.3.6 新規作成 by森川
'************************************************************************
    Dim xTmp
    
    Select Case vintKeyCode
    Case P_CON_HEADER_KEY_NONE
        xTmp = "無し"
    Case P_CON_HEADER_KEY_TENPO
        xTmp = "店舗"
    Case P_CON_HEADER_KEY_BUMON
        xTmp = "部門"
    Case P_CON_HEADER_KEY_TENPOBUMON
        xTmp = cfIIf(apintLogonKubun = P_CON_LOGON_KUBUN_HONBU, "店舗部門", "部門")
    Case P_CON_HEADER_KEY_KAMOKU
        xTmp = "科目"
    Case P_CON_HEADER_KEY_DAIBUNRUI
        xTmp = "大分類"
    End Select
    
    afGetKeyLabel = xTmp
    
End Function

Function afToggleCellClass(ByVal vCellClass)
'************************************************************************
'*  関数名      : Function afToggleCellClass()
'*  機能概要    : セルのクラスを返却する
'*  引数        : ByVal vCellClass : セルのクラス
'*  戻り値      : セルのクラス
'*  備考        : 
'*  更新履歴    : Rev 15.3.6 新規作成 by森川
'************************************************************************
    If vCellClass = "cell_field_odd" Then
        'INDEXが奇数な行：茶色
        afToggleCellClass = "cell_field"
    Else
        'INDEXが偶数な行：白
        afToggleCellClass = "cell_field_odd"
    End If
End Function

Function afCalcComponentRatio(ByVal vKingaku, ByVal vSum)
'************************************************************************
'*  関数名      : Function afCalcComponentRatio()
'*  機能概要    : 構成比の計算を行う
'*  引数        : ByVal vKingaku : 金額
'*  引数        : ByVal vSum     : 合計
'*  戻り値      : 構成比(小数第三位で四捨五入したもの)
'*  備考        : 
'*  更新履歴    : Rev 15.3.6 新規作成 by森川
'************************************************************************
    '構成比の計算
    If cfTryCCur(vSum, 0) = 0 Then
        afCalcComponentRatio = 0
    Else
        afCalcComponentRatio = Round(cfTryCCur(vKingaku, 0)/cfTryCCur(vSum, 0),2)
    End If

End Function
%>
