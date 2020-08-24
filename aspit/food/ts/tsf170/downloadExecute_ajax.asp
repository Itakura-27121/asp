<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/maintenance_vbs.asp"-->   <%'モニターログ出力用'%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tsf170/const.asp"-->
<!--#INCLUDE FILE="../tsf170/default_vbs.asp"-->
<!--#INCLUDE FILE="../tsf170/meisai_vbs.asp"-->

<%
'************************************************************************
'*  ファイル名  : downloadExecute_ajax.asp
'*  機能概要    : ダウンロード実行処理
'*  備考        : koumokuSelect_regist_ajax.asp のロジックを多数流用
'*  更新履歴    : Rev 16.6.15  No.16_007 ホンダ開発(#208) 新規作成 by 吉村
'*              : Rev 17.2.16  IIS規定のバッファ以上の容量をDLできるよう修正、その他細かな部分を修正 by 末永
'*              : Rev 17.8.22  No.17_039 include するファイルに selectbox_param/common.asp 追加 by 松尾
'*              : Rev 20.8.19  No.130 仕入実績ダウンロード検索条件への「使用日」項目追加（s-1058） by 吉村み
'************************************************************************
Dim apintKoumokuSelectCnt       '全出力項目リスト件数
Dim apstrShoriId                '処理ID
Dim apRequestDataMap
    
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
    apintFcMode             = apRequestDataMap.GetLng("intFcMode", 0)
    apstrSessionId          = Session.SessionID
    apstrCreateDate         = apRequestDataMap.GetStr("hidDate")
    apstrServerName         = cfGetServerName()
    apintPatternCd          = apRequestDataMap.GetLng("selDownLoadPattern", 0)
    apintKoumokuSelectCnt   = apRequestDataMap.GetLng("hidKoumokuSelectCnt", 0)
    apstrDLFileName         = apRequestDataMap.GetStrNullToDefault("txtDLFileName", apRequestDataMap.GetStrNullToDefault("txtDefaultDLFileName", "tsf170"))
    apstrShokuzaiName       = apRequestDataMap.GetStrNullToDefault("txtShokuzaiName", "")
    apstrJishaKanriKoumoku  = apRequestDataMap.GetStrNullToDefault("strJishaKanriKoumoku", "")
    apstrLogName = agstrLogName
    agblnDebugMode = apblnConst_DebugMode
    apstrMessage = ""
    If agblnDebugMode Then
        Call csWriteDebugLog("(downloadExecute_ajax.asp)", "apstrCreateDate=" & apstrCreateDate)
        Call csWriteDebugLog("(downloadExecute_ajax.asp)", "apintPatternCd=" & apintPatternCd)
        Call csWriteDebugLog("(downloadExecute_ajax.asp)", "apintKoumokuSelectCnt=" & apintKoumokuSelectCnt)
    End If
    
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        Call csMonitorLog("downloadExecute_ajax.asp", "START")
        
        'メイン処理呼び出し
        Call asAjaxMain()
        
        Call csMonitorLog("downloadExecute_ajax.asp", "END")
        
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
'*  更新履歴    : Rev 16.6.15   No.16_007 ホンダ開発(#208) 新規作成 by 吉村
'************************************************************************
    Dim xIsFirst
    Dim xIdx
    
    '[ｿﾌﾒﾘ使用ﾌﾗｸﾞ]の取得
    If Not afGetUseSoftMerit(apblnUseSoftMerit) Then
        apstrMessage = MSG_ERR001
        Exit Sub
    End If
    
    '--------------------------------------------------
    ' [WS_仕入実績DLﾊﾟﾀｰﾝ詳細]への登録
    '--------------------------------------------------
    xIsFirst = True
    For xIdx = 0 To apintKoumokuSelectCnt
        If apRequestDataMap.GetLng("chkOutputTarget_" & xIdx, 0) = 1 Then
            If Not afInsertWorkDLPatternDetail(xIdx, xIsFirst) Then
                apstrMessage = MSG_ERR001
                Exit Sub
            End If
            xIsFirst = False
        End If
    Next
    '[WS_仕入実績DLﾊﾟﾀｰﾝ詳細]の項目順更新
    If Not afUpdateWorkDLPatternDetail() Then
        apstrMessage = MSG_ERR001
        Exit Sub
    End If
    
    
    '--------------------------------------------------
    ' 検索条件等をワークテーブルに登録(meisai_vbs.aspを参照)
    '--------------------------------------------------
    If Not afInsertWorkPatternSearchData() Then
        apstrMessage = MSG_ERR001
        Exit Sub
    End If
    
    '--------------------------------------------------
    ' [L_ダウンロードログF]・[L_ダウンロード検索条件F]へ登録
    '--------------------------------------------------
    If Not afInsertLogTable(apstrShoriId) Then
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


Function afInsertWorkDLPatternDetail(ByVal vIdx, ByVal vIsFirst)
'************************************************************************
'*  関数名      : Function afInsertWorkDLPatternDetail
'*  機能概要    : [WS_仕入実績DLﾊﾟﾀｰﾝ詳細]へ選択出力項目を登録する処理
'*  引数        : ByVal vIdx     : 選択項目登録用INDEX
'*              : ByVal vIsFirst : 初回の場合True
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.6.15   No.16_007 ホンダ開発(#208) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertWorkDLPatternDetail = False
    
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WS_仕入実績DLﾊﾟﾀｰﾝ詳細] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[項目CD]"
    xSql = xSql & ",[wk項目順]"
    xSql = xSql & ",[ﾍｯﾀﾞ項目名]"
    xSql = xSql & ",[対象View項目名]"
    xSql = xSql & ",[項目型]"
    xSql = xSql & ",[ｼｽﾃﾑ項目型]"
    xSql = xSql & ",[固定出力区分]"
    xSql = xSql & ",[固定出力内容]"
    xSql = xSql & ",[出力桁数]"
    xSql = xSql & ",[出力小数点桁数]"
    xSql = xSql & ",[出力ﾌｫｰﾏｯﾄ]"
    xSql = xSql & ",[集計対象]"
    xSql = xSql & ",[ﾌｫｰﾏｯﾄ形式区分]"
    xSql = xSql & ",[変換区分]"
    xSql = xSql & ",[端数処理表示ﾌﾗｸﾞ]"
    xSql = xSql & ",[端数処理桁数]"
    xSql = xSql & ",[端数処理区分]"
    xSql = xSql & ",[本部単価項目ﾌﾗｸﾞ]"
    xSql = xSql & ",[納品先項目ﾌﾗｸﾞ]"
    xSql = xSql & ",[自社管理項目ﾌﾗｸﾞ]"
    xSql = xSql & ",[ﾍｯﾀﾞﾃﾞｰﾀ区分]"
    xSql = xSql & ")"
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [SESSIONID]"
    xSql = xSql & ",? AS [作成日時]"
    xSql = xSql & ",? AS [サーバー名]"
    Call xParameterList.AddVarchar(apstrSessionId, 20)      '<SESSIONID, varchar(20),>
    Call xParameterList.AddVarchar(apstrCreateDate, 19)     '<作成日時, varchar(19),>
    Call xParameterList.AddVarchar(apstrServerName, 20)     '<サーバー名, varchar(20),>
    xSql = xSql & ",パターン詳細.[項目CD]"
    xSql = xSql & ",0 AS [wk項目順]"
    xSql = xSql & ",パターン詳細.[ﾍｯﾀﾞ項目名]"
    xSql = xSql & ",パターン詳細.[対象View項目名]"
    xSql = xSql & ",パターン詳細.[項目型]"
    xSql = xSql & ",パターン詳細.[項目型] AS [ｼｽﾃﾑ項目型]"
    xSql = xSql & ",パターン詳細.[固定出力区分]"
    xSql = xSql & ",パターン詳細.[固定出力内容]"
    xSql = xSql & ",パターン詳細.[出力桁数]"
    xSql = xSql & ",パターン詳細.[出力小数点桁数]"
    xSql = xSql & ",パターン詳細.[出力ﾌｫｰﾏｯﾄ]"
    xSql = xSql & ",CASE WHEN パターン詳細.[ﾍｯﾀﾞﾃﾞｰﾀ区分] <> 0 THEN パターン詳細.[集計対象ﾌﾗｸﾞ] ELSE ? END AS [集計対象]"
    If Request("chkSummaryTarget_" & vIdx) = "1" Then
        Call xParameterList.AddNumeric(1, 1, 0)             '<集計対象, numeric(1, 0),>
    Else
        Call xParameterList.AddNumeric(0, 1, 0)             '<集計対象, numeric(1, 0),>
    End If
    xSql = xSql & ",ISNULL(CONVERT(numeric(2,0),[M_DL項目設定].[項目型]),99) AS [ﾌｫｰﾏｯﾄ形式区分]"
    xSql = xSql & ",パターン詳細.[変換区分]"
    xSql = xSql & ",パターン詳細.[端数処理表示ﾌﾗｸﾞ]"
    xSql = xSql & ",パターン詳細.[端数処理桁数]"
    xSql = xSql & ",パターン詳細.[端数処理区分]"
    xSql = xSql & ",パターン詳細.[本部単価項目ﾌﾗｸﾞ]"
    xSql = xSql & ",パターン詳細.[納品先項目ﾌﾗｸﾞ]"
    xSql = xSql & ",パターン詳細.[自社管理項目ﾌﾗｸﾞ]"
    xSql = xSql & ",パターン詳細.[ﾍｯﾀﾞﾃﾞｰﾀ区分]"
    xSql = xSql & " FROM [M_仕入実績DLﾊﾟﾀｰﾝ詳細] AS パターン詳細 WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [M_仕入実績DLﾊﾟﾀｰﾝ] AS DLパターン WITH(NOLOCK)"
    xSql = xSql & " ON DLパターン.[ﾊﾟﾀｰﾝCD] = パターン詳細.[ﾊﾟﾀｰﾝCD]"
    xSql = xSql & " LEFT JOIN [M_DL項目設定] WITH(NOLOCK)"
    xSql = xSql & " ON [M_DL項目設定].[ﾃｰﾌﾞﾙ名] = DLパターン.[対象Viewﾃｰﾌﾞﾙ名]"
    xSql = xSql & " AND [M_DL項目設定].[項目名] = パターン詳細.[対象View項目名]"
    xSql = xSql & " WHERE パターン詳細.[ﾊﾟﾀｰﾝCD] = ?"
    If vIsFirst Then
        '初回はﾍｯﾀﾞﾃﾞｰﾀ区分が明細でないレコードもInsertする
        xSql = xSql & " AND (パターン詳細.[項目CD] = ? OR パターン詳細.[ﾍｯﾀﾞﾃﾞｰﾀ区分] <> 0)"
    Else
        xSql = xSql & " AND パターン詳細.[項目CD] = ?"
    End If
    Call xParameterList.AddNumeric(apintPatternCd, 5, 0)                    '<ﾊﾟﾀｰﾝCD, numeric(5, 0),>
    Call xParameterList.AddNumeric(Request("hidKoumokuCd_" & vIdx), 4, 0)   '<項目CD, numeric(4, 0),>
    
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWorkDLPatternDetail(downloadExecute_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afInsertWorkDLPatternDetail = True
    
End Function


Function afUpdateWorkDLPatternDetail()
'************************************************************************
'*  関数名      : Function afUpdateWorkDLPatternDetail
'*  機能概要    : [WS_仕入実績DLﾊﾟﾀｰﾝ詳細]の項目順更新処理
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.6.15   No.16_007 ホンダ開発(#208) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWorkDLPatternDetail = False
    
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WS_仕入実績DLﾊﾟﾀｰﾝ詳細] SET"
    xSql = xSql & " [項目CD] = TMP.項目順"
    xSql = xSql & ",[wk項目順] = TMP.項目順"
    xSql = xSql & " FROM "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[項目CD]"
    xSql = xSql & ",[wk項目順]"
    xSql = xSql & ",[ﾍｯﾀﾞﾃﾞｰﾀ区分]"
    xSql = xSql & ",RANK() OVER (ORDER BY [項目CD]) 項目順"
    xSql = xSql & " FROM [WS_仕入実績DLﾊﾟﾀｰﾝ詳細] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(apstrSessionId, 20)      '<SESSIONID, varchar(20),>
    Call xParameterList.AddVarchar(apstrCreateDate, 19)     '<作成日時, varchar(19),>
    Call xParameterList.AddVarchar(apstrServerName, 20)     '<サーバー名, varchar(20),>
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE [WS_仕入実績DLﾊﾟﾀｰﾝ詳細].[SESSIONID] = TMP.[SESSIONID]"
    xSql = xSql & " AND [WS_仕入実績DLﾊﾟﾀｰﾝ詳細].[作成日時] = TMP.[作成日時]"
    xSql = xSql & " AND [WS_仕入実績DLﾊﾟﾀｰﾝ詳細].[サーバー名] = TMP.[サーバー名]"
    xSql = xSql & " AND [WS_仕入実績DLﾊﾟﾀｰﾝ詳細].[項目CD] = TMP.[項目CD]"
    xSql = xSql & " AND [WS_仕入実績DLﾊﾟﾀｰﾝ詳細].[wk項目順] = TMP.[wk項目順]"
    xSql = xSql & " AND [WS_仕入実績DLﾊﾟﾀｰﾝ詳細].[ﾍｯﾀﾞﾃﾞｰﾀ区分] = TMP.[ﾍｯﾀﾞﾃﾞｰﾀ区分]"
    
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWorkDLPatternDetail(downloadExecute_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afUpdateWorkDLPatternDetail = True
    
End Function


Function afInsertLogTable(ByRef rstrShoriId)
'************************************************************************
'*  関数名      : Function afInsertLogTable
'*  機能概要    : [L_ダウンロードログF]・[L_ダウンロード検索条件F]へ登録
'*  引数        : ByRef rstrShoriId  : 処理ID(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.6.15  No.16_007 ホンダ開発(#208) 新規作成 by 吉村
'*              : Rev 17.2.16  IIS規定のバッファ以上の容量をDLできるよう修正、その他細かな部分を修正 by 末永
'*              : Rev 20.8.19  No.130 仕入実績ダウンロード検索条件への「使用日」項目追加（s-1058） by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xTemp
    Dim xTempArr
    Dim xSkipFlag
    Dim xIdx
    
    afInsertLogTable = False
    
    Set xParameterList = New ParameterList
    '--------------------------------------------------
    ' [L_ダウンロードログF]へ登録
    '--------------------------------------------------
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [L_ダウンロードログF] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[ProgramId]"
    xSql = xSql & ",[実行ﾕｰｻﾞID]"
    xSql = xSql & ",[ComType]"
    xSql = xSql & ",[ComCD]"
    xSql = xSql & ",[BrcCD]"
    xSql = xSql & ")"
    xSql = xSql & " VALUES"
    xSql = xSql & "(?"
    Call xParameterList.AddVarchar(apstrSessionId, 20)      '<SESSIONID, varchar(20),>
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apstrCreateDate, 19)     '<作成日時, varchar(19),>
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apstrServerName, 20)     '<サーバー名, varchar(20),>
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar("tsf170", 20)            '<ProgramId, varchar(8),>
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(Session("LogonId"), 8)   '<実行ﾕｰｻﾞID, varchar(8),>
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(Session("ComType"), 1, 0)    '<ComType, numeric(1,0),>
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)   '<ComCD, numeric(8,0),>
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(Session("wk_BrcCd"), 4, 0)   '<BrcCD, numeric(4,0),>
    xSql = xSql & ")"
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertLogTable(downloadExecute_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    
    'SQL文(IDの取得)
    xSql = "SELECT"
    xSql = xSql & " @@IDENTITY"
    xSql = xSql & " FROM [L_ダウンロードログF]"
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afInsertLogTable(downloadExecute_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rstrShoriId = CStr(xDBResult.FirstData)
    Case Else
        'SQL_NG & SQL_DATA_NONE
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    
    '--------------------------------------------------
    ' [L_ダウンロード検索条件F]へ登録
    '--------------------------------------------------
    For xIdx = 1 To 19
        'SQL文
        xSql = ""
        xSql = xSql & "INSERT INTO [L_ダウンロード検索条件F] "
        xSql = xSql & "([処理ID]"
        xSql = xSql & ",[表示順]"
        xSql = xSql & ",[検索条件名]"
        xSql = xSql & ",[検索条件値]"
        xSql = xSql & ") "
        xSql = xSql & "SELECT"
        xSql = xSql & " ? AS 処理ID"
        Call xParameterList.AddNumeric(rstrShoriId, 32, 0)
        xSql = xSql & ",? AS 表示順"
        Call xParameterList.AddNumeric(xIdx, 2, 0)
        Select Case xIdx
        Case 1
            xSql = xSql & ",? AS 検索条件名"
            Call xParameterList.AddVarchar("ダウンロードパターン", 20)
            xSql = xSql & ",CONVERT(varchar, [WS_仕入実績DL_検索条件].[ﾊﾟﾀｰﾝCD]) + ' : ' + [M_仕入実績DLﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝ名称] AS 検索条件値"
            xSql = xSql & " FROM [WS_仕入実績DL_検索条件] WITH(NOLOCK)"
            xSql = xSql & " LEFT JOIN [M_仕入実績DLﾊﾟﾀｰﾝ] WITH(NOLOCK)"
            xSql = xSql & " ON [M_仕入実績DLﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝCD] = [WS_仕入実績DL_検索条件].[ﾊﾟﾀｰﾝCD]"
            xSql = xSql & " WHERE [WS_仕入実績DL_検索条件].[SESSIONID] = ?"
            xSql = xSql & " AND [WS_仕入実績DL_検索条件].[作成日時] = ?"
            xSql = xSql & " AND [WS_仕入実績DL_検索条件].[サーバー名] = ?"
            Call xParameterList.AddVarchar(apstrSessionId, 20)      '<SESSIONID, varchar(20),>
            Call xParameterList.AddVarchar(apstrCreateDate, 19)     '<作成日時, varchar(19),>
            Call xParameterList.AddVarchar(apstrServerName, 20)     '<サーバー名, varchar(20),>
        Case 2
            xSql = xSql & ",? AS 検索条件名"
            Call xParameterList.AddVarchar("ダウンロードファイル名", 20)
            xSql = xSql & ",? AS 検索条件値"
            Call xParameterList.AddVarchar(cfNullToDefault(apRequestDataMap.GetStr("txtDLFileName"),apRequestDataMap.GetStr("txtDefaultDLFileName")), 100)
        Case 3
            xSql = xSql & ",? AS 検索条件名"
            Call xParameterList.AddVarchar("圧縮形式名", 20)
            xSql = xSql & ",? AS 検索条件値"
            Select Case cfTryCLng(Request("rdoPressFormat"), 0)
            Case P_CON_PRESS_CAB
                xTemp = "CAB形式"
            Case P_CON_PRESS_ZIP
                xTemp = "ZIP形式"
            Case P_CON_PRESS_OFF
                xTemp = "非圧縮"
            End Select
            Call xParameterList.AddVarchar(xTemp, 100)
        Case 4
            xSql = xSql & ",? AS 検索条件名"
            Call xParameterList.AddVarchar("対象日付", 20)
            xSql = xSql & ",? AS 検索条件値"
            Select Case cfTryCLng(Request("rdoDatetype"), 0)
            Case 1
                xTemp = "発注日"
            Case 2
                xTemp = "仕入日"
            Case 3
                xTemp = "精算仕入日"
            Case 4
                xTemp = "使用日"
            End Select
            Call xParameterList.AddVarchar(xTemp, 100)
        Case 5
            xSql = xSql & ",? AS 検索条件名"
            Call xParameterList.AddVarchar("対象期間", 20)
            xSql = xSql & ",? AS 検索条件値"
            Select Case cfTryCLng(Request("rdoDateMode"), 0)
            Case 1
                xTemp = cfNullToDefault(Request("hidDLTargetDateFrom"),"")
            Case 2
                xTemp = cfNullToDefault(Request("hidDLTargetDateFrom"),"") & "～" & cfNullToDefault(Request("hidDLTargetDateTo"),"")
            End Select
            Call xParameterList.AddVarchar(xTemp, 100)
        Case 6
            xSql = xSql & ",? AS 検索条件名"
            Call xParameterList.AddVarchar("伝票", 20)
            xSql = xSql & ",? AS 検索条件値"
            Select Case cfTryCLng(Request("rdoDenpyoKbn"), 0)
            Case 1
                xTemp = "全伝票"
            Case 2
                xTemp = "発注入力分"
            Case 3
                xTemp = "新規伝票(追加伝票+返品伝票"
            Case 4
                xTemp = "追加伝票"
            Case 5
                xTemp = "返品伝票"
            End Select
            Call xParameterList.AddVarchar(xTemp, 100)
        Case 7
            If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then
                xSql = xSql & ",? AS 検索条件名"
                Select Case apintFcMode
                Case G_CON_FC_MODE_SEE
                    Call xParameterList.AddVarchar("企業(R)", 20)
                Case G_CON_FC_MODE_SER
                    Call xParameterList.AddVarchar("企業(E)", 20)
                End Select
                xSql = xSql & ",? AS 検索条件値"
                Call xParameterList.AddVarchar(afGetSelectKigyoName(Request("selKigyo")), 100)
            End If
        Case 8
            xSql = xSql & ",? AS 検索条件名"
            Call xParameterList.AddVarchar("地区", 20)
            If Request("selChiku") <> "" And (InStr("," & Request("selChiku") & ",", ",0,") = 0) Then
                xSql = xSql & ",選択地区代表.地区名称 + CASE WHEN 選択地区.指定数 > 1 THEN '　他' + CONVERT(varchar,選択地区.指定数-1) + '地区' ELSE '' END AS 検索条件値"
                xSql = xSql & " FROM "
                xSql = xSql & "(SELECT COUNT(*) AS 指定数 FROM [WS_仕入実績DL_検索条件_選択地区] WITH(NOLOCK)"
                xSql = xSql & " WHERE [SESSIONID] = ?"
                xSql = xSql & " AND [作成日時] = ?"
                xSql = xSql & " AND [サーバー名] = ?"
                xSql = xSql & ") AS 選択地区"
                xSql = xSql & ",(SELECT TOP 1 [M_地区].[地区名称] FROM [WS_仕入実績DL_検索条件_選択地区] WITH(NOLOCK)"
                xSql = xSql & " LEFT JOIN [M_地区] WITH(NOLOCK)"
                xSql = xSql & " ON [M_地区].[企業CD] = [WS_仕入実績DL_検索条件_選択地区].[選択企業CD]"
                xSql = xSql & " AND [M_地区].[地区CD] = [WS_仕入実績DL_検索条件_選択地区].[選択地区CD]"
                xSql = xSql & " WHERE [SESSIONID] = ?"
                xSql = xSql & " AND [作成日時] = ?"
                xSql = xSql & " AND [サーバー名] = ?"
                xSql = xSql & ") AS 選択地区代表"
                Call xParameterList.AddVarchar(apstrSessionId, 20)      '<SESSIONID, varchar(20),>
                Call xParameterList.AddVarchar(apstrCreateDate, 19)     '<作成日時, varchar(19),>
                Call xParameterList.AddVarchar(apstrServerName, 20)     '<サーバー名, varchar(20),>
                Call xParameterList.AddVarchar(apstrSessionId, 20)      '<SESSIONID, varchar(20),>
                Call xParameterList.AddVarchar(apstrCreateDate, 19)     '<作成日時, varchar(19),>
                Call xParameterList.AddVarchar(apstrServerName, 20)     '<サーバー名, varchar(20),>
            Else
                xSql = xSql & ",? AS 検索条件値"
                Call xParameterList.AddVarchar("選択無し", 100)
            End If
        Case 9
            xSql = xSql & ",? AS 検索条件名"
            Call xParameterList.AddVarchar("業態", 20)
            If Request("selGyotai") <> "" And (InStr("," & Request("selGyotai") & ",", ",0,") = 0) Then
                xSql = xSql & ",選択業態代表.業態名称 + CASE WHEN 選択業態.指定数 > 1 THEN '　他' + CONVERT(varchar,選択業態.指定数-1) + '業態' ELSE '' END AS 検索条件値"
                xSql = xSql & " FROM "
                xSql = xSql & "(SELECT COUNT(*) AS 指定数 FROM [WS_仕入実績DL_検索条件_選択業態] WITH(NOLOCK)"
                xSql = xSql & " WHERE [SESSIONID] = ?"
                xSql = xSql & " AND [作成日時] = ?"
                xSql = xSql & " AND [サーバー名] = ?"
                xSql = xSql & ") AS 選択業態"
                xSql = xSql & ",(SELECT TOP 1 [M_業態].[業態名称] FROM [WS_仕入実績DL_検索条件_選択業態] WITH(NOLOCK)"
                xSql = xSql & " LEFT JOIN [M_業態] WITH(NOLOCK)"
                xSql = xSql & " ON [M_業態].[企業CD] = [WS_仕入実績DL_検索条件_選択業態].[選択企業CD]"
                xSql = xSql & " AND [M_業態].[業態CD] = [WS_仕入実績DL_検索条件_選択業態].[選択業態CD]"
                xSql = xSql & " WHERE [SESSIONID] = ?"
                xSql = xSql & " AND [作成日時] = ?"
                xSql = xSql & " AND [サーバー名] = ?"
                xSql = xSql & ") AS 選択業態代表"
                Call xParameterList.AddVarchar(apstrSessionId, 20)      '<SESSIONID, varchar(20),>
                Call xParameterList.AddVarchar(apstrCreateDate, 19)     '<作成日時, varchar(19),>
                Call xParameterList.AddVarchar(apstrServerName, 20)     '<サーバー名, varchar(20),>
                Call xParameterList.AddVarchar(apstrSessionId, 20)      '<SESSIONID, varchar(20),>
                Call xParameterList.AddVarchar(apstrCreateDate, 19)     '<作成日時, varchar(19),>
                Call xParameterList.AddVarchar(apstrServerName, 20)     '<サーバー名, varchar(20),>
            Else
                xSql = xSql & ",? AS 検索条件値"
                Call xParameterList.AddVarchar("選択無し", 100)
            End If
        Case 10
            xSql = xSql & ",? AS 検索条件名"
            Call xParameterList.AddVarchar("店舗", 20)
            If Request("selTenpo") <> "" And (InStr("," & Request("selTenpo") & ",", ",0,") = 0) Then
                xSql = xSql & ",選択店舗代表.店舗名称"
                xSql = xSql & "+CASE WHEN 選択店舗.指定数 > 1"
                xSql = xSql & " THEN '　他' + CONVERT(varchar,選択店舗.指定数-1) + '店舗'"
                xSql = xSql & " ELSE ''"
                xSql = xSql & " END"
                If cfTryCLng(Request("chkSelectTenpo_Reverse"), 0) = 1 Then
                    xSql = xSql & "+'　以外'"
                End If
                xSql = xSql & " AS 検索条件値"
                xSql = xSql & " FROM "
                xSql = xSql & "(SELECT COUNT(*) AS 指定数 FROM [WS_仕入実績DL_検索条件_選択店舗] WITH(NOLOCK)"
                xSql = xSql & " WHERE [SESSIONID] = ?"
                xSql = xSql & " AND [作成日時] = ?"
                xSql = xSql & " AND [サーバー名] = ?"
                xSql = xSql & ") AS 選択店舗"
                xSql = xSql & ",(SELECT TOP 1 [M_店舗].[店舗名称] FROM [WS_仕入実績DL_検索条件_選択店舗] WITH(NOLOCK)"
                xSql = xSql & " LEFT JOIN [M_店舗] WITH(NOLOCK)"
                xSql = xSql & " ON [M_店舗].[企業CD] = [WS_仕入実績DL_検索条件_選択店舗].[選択企業CD]"
                xSql = xSql & " AND [M_店舗].[店舗CD] = [WS_仕入実績DL_検索条件_選択店舗].[選択店舗CD]"
                xSql = xSql & " WHERE [SESSIONID] = ?"
                xSql = xSql & " AND [作成日時] = ?"
                xSql = xSql & " AND [サーバー名] = ?"
                xSql = xSql & ") AS 選択店舗代表"
                Call xParameterList.AddVarchar(apstrSessionId, 20)      '<SESSIONID, varchar(20),>
                Call xParameterList.AddVarchar(apstrCreateDate, 19)     '<作成日時, varchar(19),>
                Call xParameterList.AddVarchar(apstrServerName, 20)     '<サーバー名, varchar(20),>
                Call xParameterList.AddVarchar(apstrSessionId, 20)      '<SESSIONID, varchar(20),>
                Call xParameterList.AddVarchar(apstrCreateDate, 19)     '<作成日時, varchar(19),>
                Call xParameterList.AddVarchar(apstrServerName, 20)     '<サーバー名, varchar(20),>
            Else
                xSql = xSql & ",? AS 検索条件値"
                Call xParameterList.AddVarchar("選択無し", 100)
            End If
        Case 11
            xSql = xSql & ",? AS 検索条件名"
            Call xParameterList.AddVarchar("部門", 20)
            If Request("selBumon") <> "" And (InStr("," & Request("selBumon") & ",", ",0,") = 0) Then
                xSql = xSql & ",選択部門代表.部門名称 + CASE WHEN 選択部門.指定数 > 1 THEN '　他' + CONVERT(varchar,選択部門.指定数-1) + '部門' ELSE '' END AS 検索条件値"
                xSql = xSql & " FROM "
                xSql = xSql & "(SELECT COUNT(*) AS 指定数 FROM [WS_仕入実績DL_検索条件_選択部門] WITH(NOLOCK)"
                xSql = xSql & " WHERE [SESSIONID] = ?"
                xSql = xSql & " AND [作成日時] = ?"
                xSql = xSql & " AND [サーバー名] = ?"
                xSql = xSql & ") AS 選択部門"
                xSql = xSql & ",(SELECT TOP 1 [M_部門].[部門名称] FROM [WS_仕入実績DL_検索条件_選択部門] WITH(NOLOCK)"
                xSql = xSql & " LEFT JOIN [M_部門] WITH(NOLOCK)"
                xSql = xSql & " ON [M_部門].[企業CD] = [WS_仕入実績DL_検索条件_選択部門].[選択企業CD]"
                xSql = xSql & " AND [M_部門].[店舗CD] = [WS_仕入実績DL_検索条件_選択部門].[選択店舗CD]"
                xSql = xSql & " AND [M_部門].[部門CD] = [WS_仕入実績DL_検索条件_選択部門].[選択部門CD]"
                xSql = xSql & " WHERE [SESSIONID] = ?"
                xSql = xSql & " AND [作成日時] = ?"
                xSql = xSql & " AND [サーバー名] = ?"
                xSql = xSql & ") AS 選択部門代表"
                Call xParameterList.AddVarchar(apstrSessionId, 20)      '<SESSIONID, varchar(20),>
                Call xParameterList.AddVarchar(apstrCreateDate, 19)     '<作成日時, varchar(19),>
                Call xParameterList.AddVarchar(apstrServerName, 20)     '<サーバー名, varchar(20),>
                Call xParameterList.AddVarchar(apstrSessionId, 20)      '<SESSIONID, varchar(20),>
                Call xParameterList.AddVarchar(apstrCreateDate, 19)     '<作成日時, varchar(19),>
                Call xParameterList.AddVarchar(apstrServerName, 20)     '<サーバー名, varchar(20),>
            Else
                xSql = xSql & ",? AS 検索条件値"
                Call xParameterList.AddVarchar("選択無し", 100)
            End If
        Case 12
            xSql = xSql & ",? AS 検索条件名"
            Call xParameterList.AddVarchar("仕入先", 20)
            If Request("selShiiresaki") <> "" And (InStr("," & Request("selShiiresaki") & ",", ",0,") = 0) Then
                xSql = xSql & ",選択仕入先代表.仕入先名称 + CASE WHEN 選択仕入先.指定数 > 1 THEN '　他' + CONVERT(varchar,選択仕入先.指定数-1) + '仕入先' ELSE '' END AS 検索条件値"
                xSql = xSql & " FROM "
                xSql = xSql & "(SELECT COUNT(*) AS 指定数 FROM [WS_仕入実績DL_検索条件_選択仕入先] WITH(NOLOCK)"
                xSql = xSql & " WHERE [SESSIONID] = ?"
                xSql = xSql & " AND [作成日時] = ?"
                xSql = xSql & " AND [サーバー名] = ?"
                xSql = xSql & ") AS 選択仕入先"
                xSql = xSql & ",(SELECT TOP 1 [M_仕入先].[仕入先名称] FROM [WS_仕入実績DL_検索条件_選択仕入先] WITH(NOLOCK)"
                xSql = xSql & " LEFT JOIN [M_仕入先] WITH(NOLOCK)"
                xSql = xSql & " ON [M_仕入先].[仕入先CD] = [WS_仕入実績DL_検索条件_選択仕入先].[選択仕入先CD]"
                xSql = xSql & " WHERE [SESSIONID] = ?"
                xSql = xSql & " AND [作成日時] = ?"
                xSql = xSql & " AND [サーバー名] = ?"
                xSql = xSql & ") AS 選択仕入先代表"
                Call xParameterList.AddVarchar(apstrSessionId, 20)      '<SESSIONID, varchar(20),>
                Call xParameterList.AddVarchar(apstrCreateDate, 19)     '<作成日時, varchar(19),>
                Call xParameterList.AddVarchar(apstrServerName, 20)     '<サーバー名, varchar(20),>
                Call xParameterList.AddVarchar(apstrSessionId, 20)      '<SESSIONID, varchar(20),>
                Call xParameterList.AddVarchar(apstrCreateDate, 19)     '<作成日時, varchar(19),>
                Call xParameterList.AddVarchar(apstrServerName, 20)     '<サーバー名, varchar(20),>
            Else
                xSql = xSql & ",? AS 検索条件値"
                Call xParameterList.AddVarchar("選択無し", 100)
            End If
        Case 13
            xSql = xSql & ",? AS 検索条件名"
            Call xParameterList.AddVarchar("科目", 20)
            If Request("selKamoku") <> "" And (InStr("," & Request("selKamoku") & ",", ",0,") = 0) Then
                xSql = xSql & ",選択科目代表.科目名称 + CASE WHEN 選択科目.指定数 > 1 THEN '　他' + CONVERT(varchar,選択科目.指定数-1) + '科目' ELSE '' END AS 検索条件値"
                xSql = xSql & " FROM "
                xSql = xSql & "(SELECT COUNT(*) AS 指定数 FROM [WS_仕入実績DL_検索条件_選択科目] WITH(NOLOCK)"
                xSql = xSql & " WHERE [SESSIONID] = ?"
                xSql = xSql & " AND [作成日時] = ?"
                xSql = xSql & " AND [サーバー名] = ?"
                xSql = xSql & ") AS 選択科目"
                xSql = xSql & ",(SELECT TOP 1 [M_科目].[科目名称] FROM [WS_仕入実績DL_検索条件_選択科目] WITH(NOLOCK)"
                xSql = xSql & " LEFT JOIN [M_科目] WITH(NOLOCK)"
                xSql = xSql & " ON [M_科目].[企業CD] = [WS_仕入実績DL_検索条件_選択科目].[選択企業CD]"
                xSql = xSql & " AND [M_科目].[科目CD] = [WS_仕入実績DL_検索条件_選択科目].[選択科目CD]"
                xSql = xSql & " WHERE [SESSIONID] = ?"
                xSql = xSql & " AND [作成日時] = ?"
                xSql = xSql & " AND [サーバー名] = ?"
                xSql = xSql & ") AS 選択科目代表"
                Call xParameterList.AddVarchar(apstrSessionId, 20)      '<SESSIONID, varchar(20),>
                Call xParameterList.AddVarchar(apstrCreateDate, 19)     '<作成日時, varchar(19),>
                Call xParameterList.AddVarchar(apstrServerName, 20)     '<サーバー名, varchar(20),>
                Call xParameterList.AddVarchar(apstrSessionId, 20)      '<SESSIONID, varchar(20),>
                Call xParameterList.AddVarchar(apstrCreateDate, 19)     '<作成日時, varchar(19),>
                Call xParameterList.AddVarchar(apstrServerName, 20)     '<サーバー名, varchar(20),>
            Else
                xSql = xSql & ",? AS 検索条件値"
                Call xParameterList.AddVarchar("選択無し", 100)
            End If
        Case 14
            xSql = xSql & ",? AS 検索条件名"
            Call xParameterList.AddVarchar("食材大分類【中分類】", 20)
            If Request("idDaiChuBunruiSelector") <> "" And (InStr("," & Request("idDaiChuBunruiSelector") & ",", ",0,") = 0) Then
                xSql = xSql & ",ISNULL(選択大分類代表.大分類名称, 選択中分類代表.中分類名称)"
                xSql = xSql & "+CASE WHEN (選択大分類.指定数+選択中分類.指定数) > 1"
                xSql = xSql & " THEN '　他' + CONVERT(varchar,選択大分類.指定数+選択中分類.指定数-1) + '分類'"
                xSql = xSql & " ELSE ''"
                xSql = xSql & " END AS 検索条件値"
                xSql = xSql & " FROM "
                xSql = xSql & "(SELECT COUNT(*) AS 指定数 FROM [WS_仕入実績DL_検索条件_選択大分類] WITH(NOLOCK)"
                xSql = xSql & " WHERE [SESSIONID] = ?"
                xSql = xSql & " AND [作成日時] = ?"
                xSql = xSql & " AND [サーバー名] = ?"
                xSql = xSql & ") AS 選択大分類"
                xSql = xSql & ",(SELECT COUNT(*) AS 指定数 FROM [WS_仕入実績DL_検索条件_選択中分類] WITH(NOLOCK)"
                xSql = xSql & " WHERE [SESSIONID] = ?"
                xSql = xSql & " AND [作成日時] = ?"
                xSql = xSql & " AND [サーバー名] = ?"
                xSql = xSql & ") AS 選択中分類"
                xSql = xSql & ",(SELECT TOP 1 [M_大分類].[大分類名称] FROM [WS_仕入実績DL_検索条件_選択大分類] WITH(NOLOCK)"
                xSql = xSql & " LEFT JOIN [M_大分類] WITH(NOLOCK)"
                xSql = xSql & " ON [M_大分類].[企業CD] = [WS_仕入実績DL_検索条件_選択大分類].[選択企業CD]"
                xSql = xSql & " AND [M_大分類].[大分類CD] = [WS_仕入実績DL_検索条件_選択大分類].[選択大分類CD]"
                xSql = xSql & " WHERE [SESSIONID] = ?"
                xSql = xSql & " AND [作成日時] = ?"
                xSql = xSql & " AND [サーバー名] = ?"
                xSql = xSql & ") AS 選択大分類代表"
                xSql = xSql & ",(SELECT TOP 1 [M_大分類].[大分類名称]+'【'+[M_中分類].[中分類名称]+'】' AS 中分類名称 FROM [WS_仕入実績DL_検索条件_選択中分類] WITH(NOLOCK)"
                xSql = xSql & " LEFT JOIN [M_大分類] WITH(NOLOCK)"
                xSql = xSql & " ON [M_大分類].[企業CD] = [WS_仕入実績DL_検索条件_選択中分類].[選択企業CD]"
                xSql = xSql & " AND [M_大分類].[大分類CD] = [WS_仕入実績DL_検索条件_選択中分類].[選択大分類CD]"
                xSql = xSql & " LEFT JOIN [M_中分類] WITH(NOLOCK)"
                xSql = xSql & " ON [M_中分類].[企業CD] = [WS_仕入実績DL_検索条件_選択中分類].[選択企業CD]"
                xSql = xSql & " AND [M_中分類].[大分類CD] = [WS_仕入実績DL_検索条件_選択中分類].[選択大分類CD]"
                xSql = xSql & " AND [M_中分類].[中分類CD] = [WS_仕入実績DL_検索条件_選択中分類].[選択中分類CD]"
                xSql = xSql & " WHERE [SESSIONID] = ?"
                xSql = xSql & " AND [作成日時] = ?"
                xSql = xSql & " AND [サーバー名] = ?"
                xSql = xSql & ") AS 選択中分類代表"
                Call xParameterList.AddVarchar(apstrSessionId, 20)      '<SESSIONID, varchar(20),>
                Call xParameterList.AddVarchar(apstrCreateDate, 19)     '<作成日時, varchar(19),>
                Call xParameterList.AddVarchar(apstrServerName, 20)     '<サーバー名, varchar(20),>
                Call xParameterList.AddVarchar(apstrSessionId, 20)      '<SESSIONID, varchar(20),>
                Call xParameterList.AddVarchar(apstrCreateDate, 19)     '<作成日時, varchar(19),>
                Call xParameterList.AddVarchar(apstrServerName, 20)     '<サーバー名, varchar(20),>
                Call xParameterList.AddVarchar(apstrSessionId, 20)      '<SESSIONID, varchar(20),>
                Call xParameterList.AddVarchar(apstrCreateDate, 19)     '<作成日時, varchar(19),>
                Call xParameterList.AddVarchar(apstrServerName, 20)     '<サーバー名, varchar(20),>
                Call xParameterList.AddVarchar(apstrSessionId, 20)      '<SESSIONID, varchar(20),>
                Call xParameterList.AddVarchar(apstrCreateDate, 19)     '<作成日時, varchar(19),>
                Call xParameterList.AddVarchar(apstrServerName, 20)     '<サーバー名, varchar(20),>
            Else
                xSql = xSql & ",? AS 検索条件値"
                Call xParameterList.AddVarchar("選択無し", 100)
            End If
        Case 15
            xSql = xSql & ",? AS 検索条件名"
            Call xParameterList.AddVarchar("食材コード", 20)
            xSql = xSql & ",? AS 検索条件値"
            Select Case cfTryCLng(Request("rdoShokuzaiCodeSitei"), 0)
            Case P_CON_SHOKUZAI_CODE_VALUE
                If cfNullToDefault(Request("txtShokuzaiCodeFrom"),"") = "" Then
                    xTemp = "指定無し"
                Else
                    xTemp = cfNullToDefault(Request("txtShokuzaiCodeFrom"),"")
                End If
            Case P_CON_SHOKUZAI_CODE_MULTI
                If cfNullToDefault(Request("txtShokuzaiCodeMulti"),"") = "" Then
                    xTemp = "指定無し"
                Else
                    xTempArr = Split(Request("txtShokuzaiCodeMulti"),vbCrLf,-1,1)
                    xTemp = xTempArr(0)
                    If UBound(xTempArr) > 0 Then
                        xTemp = xTemp & "　他" & UBound(xTempArr) & "食材コード"
                    End If
                End If
            Case P_CON_SHOKUZAI_CODE_MATCH
                If cfNullToDefault(Request("txtShokuzaiCodeFrom"),"") = "" Then
                    xTemp = "指定無し"
                Else
                    xTemp = cfNullToDefault(Request("txtShokuzaiCodeFrom"),"") & "から始まる食材コード"
                End If
            Case P_CON_SHOKUZAI_CODE_RANGE
                If cfNullToDefault(Request("txtShokuzaiCodeFrom"),"") = "" And cfNullToDefault(Request("txtShokuzaiCodeTo"),"") = "" Then
                    xTemp = "指定無し"
                Else
                    xTemp = cfNullToDefault(Request("txtShokuzaiCodeFrom"),"") & "～" & cfNullToDefault(Request("txtShokuzaiCodeTo"),"")
                End If
            Case Else
                xTemp = "指定無し"
            End Select
            Call xParameterList.AddVarchar(xTemp, 100)
        Case 16
            xSql = xSql & ",? AS 検索条件名"
            Call xParameterList.AddVarchar("食材名", 20)
            xSql = xSql & ",? AS 検索条件値"
            If cfNullToDefault(apRequestDataMap.GetStr("txtShokuzaiName"),"") = "" Then
                xTemp = "指定無し"
            Else
                xTemp = cfNullToDefault(apRequestDataMap.GetStr("txtShokuzaiName"),"")
            End If
            Call xParameterList.AddVarchar(xTemp, 100)
        Case 17
            If apblnUseSoftMerit Then
                xSql = xSql & ",? AS 検索条件名"
                Call xParameterList.AddVarchar("メーカー名", 20)
                xSql = xSql & ",? AS 検索条件値"
                If apstrJishaKanriKoumoku = "" Then
                    xTemp = "指定無し"
                Else
                    xTemp = apstrJishaKanriKoumoku
                End If
                Call xParameterList.AddVarchar(xTemp, 100)
            End If
        Case 18
            If apblnUseSoftMerit Then
                xSql = xSql & ",? AS 検索条件名"
                Call xParameterList.AddVarchar("実施日", 20)
                xSql = xSql & ",? AS 検索条件値"
                xTemp = cfNullToDefault(Request("dateJisshiDateFrom"),"") & "～" & cfNullToDefault(Request("dateJisshiDateTo"),"")
                If xTemp = "～" Then
                    xTemp = "指定無し"
                End If
                Call xParameterList.AddVarchar(xTemp, 100)
            End If
        Case 19
            If apblnUseSoftMerit Then
                xSql = xSql & ",? AS 検索条件名"
                Call xParameterList.AddVarchar("提供時間", 20)
                If cfTryCLng(Request("lngTeikyoTime"), 0) = 0 Then
                    xSql = xSql & ",? AS 検索条件値"
                    xTemp = "指定無し"
                    Call xParameterList.AddVarchar(xTemp, 100)
                Else
                    xSql = xSql & ",[MNT_提供時間].[提供時間名称] AS 検索条件値"
                    xSql = xSql & " FROM [MNT_提供時間] WITH(NOLOCK)"
                    xSql = xSql & " WHERE [MNT_提供時間].[企業CD] = ?"
                    xSql = xSql & " AND [MNT_提供時間].[提供時間CD] = ?"
                    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                         '<企業CD, numeric(8, 0),>
                    Call xParameterList.AddNumeric(cfTryCLng(Request("lngTeikyoTime"), 0), 8, 0)    '<提供時間CD, numeric(8, 0),>
                End If
            End If
        End Select
        
        xSkipFlag = False
        If Not (apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER) Then
            If xIdx = 7 Then
                xSkipFlag = True    'FCジー・FCザー以外は企業を除外
            End If
        End If
        If Trim(Session("wk_ComType")) = CON_TENPO Then
            If xIdx = 8 Or xIdx = 9 Or xIdx = 10 Then
                xSkipFlag = True    '店舗ログイン時は地区・業態・店舗を除外
            End If
        End If
        If Not (apblnUseSoftMerit) Then
            If xIdx = 17 Or xIdx = 18 Or xIdx = 19 Then
                xSkipFlag = True    'ソフメリ使用の場合のみメーカー名・実施日・提供時間が有効
            End If
        End If
        
        If Not xSkipFlag Then
            'INSERT実行
            Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertLogTable(downloadExecute_ajax.asp)")
            Select Case xDBResult.Code
            Case SQL_SUCCESS
            Case Else
                'SQL_NG
                Set xParameterList = Nothing
                Exit Function
            End Select
        End If
        xParameterList.Clear()
    Next
    Set xParameterList = Nothing
    
    afInsertLogTable = True
    
End Function


Function afGetSelectKigyoName(ByVal vKigyoCode)
'************************************************************************
'*  関数名      : Function afGetSelectKigyoName
'*  機能概要    : 検索条件表示用企業名称の取得
'*  引数        : ByVal vKigyoCode : 企業CD(IN)
'*  戻り値      : 企業名称
'*  備考        :
'*  更新履歴    : Rev 16.6.15   No.16_007 ホンダ開発(#208) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetSelectKigyoName = "選択無し"
    
    If Trim(vKigyoCode) = "0" Then
        Exit Function
    End If
    
    If Trim(vKigyoCode) = Trim(Session("wk_ComCd")) Then
        afGetSelectKigyoName = "自企業"
        Exit Function
    End If
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = "SELECT [企業略称] FROM [M_企業] WITH(NOLOCK) WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(vKigyoCode, 8, 0)  '企業CD…Numeric(8, 0)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetSelectKigyoName(downloadExecute_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        'OK
        afGetSelectKigyoName = xDBResult.FirstData
    Case Else
        'SQL_DATA_NONE,SQL_NG
    End Select
    Set xParameterList = Nothing
    
End Function


Function afExecuteBatch(ByVal vstrShoriId)
'************************************************************************
'*  関数名      : Function afExecuteBatch
'*  機能概要    : バッチ処理EXEを実行
'*  引数        : ByVal vstrShoriId  : 処理ID(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.6.15   No.16_007 ホンダ開発(#208) 新規作成 by 吉村
'************************************************************************
    Dim xExe        '実行するバッチコマンドのフルパス＋引数
    Dim xWshShell   'WScript.Shellオブジェクト
    
    afExecuteBatch = False
    
    'TSP180.exe (起動タイプ) (処理ID)
    xExe = ""
    xExe = xExe & SERVER_EXEPATH & "\BATCH\TSP180\TSP180.exe"
    xExe = xExe & " """ & 1 & """"
    xExe = xExe & " """ & vstrShoriId & """"
    If agblnDebugMode Then
        Call csWriteDebugLog("afExecuteBatch(downloadExecute_ajax.asp)", "xExe=" & xExe)
    End If
    
On Error Resume Next 'Require For ExecuteBatch : バッチ起動の為に必要
    
    'EXE実行
    Set xWshShell = Server.CreateObject("WScript.Shell")
    xWshShell.Run xExe
    Set xWshShell = Nothing
    If err <> 0 Then
        Call csWriteErrorLog("afExecuteBatch(downloadExecute_ajax.asp)", "バッチ起動エラー:" & err.Description)
        Exit Function
    End If
    
    afExecuteBatch = True
    
End Function
%>
