<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->

<!--#INCLUDE FILE="../tafa60/default_Common.asp"-->
<!--#INCLUDE FILE="../tafa60/default_Control.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : download_History_Ajax.asp
'*  機能概要    : ダウンロード実行履歴レイヤのajax処理
'*  備考        : 
'*  更新履歴	: Rev 16.8.18  新規作成 by 藤本
'*              : Rev 18.7.25  No.18_034 売上データダウンロード項目追加の件②(s-853) by 松尾み
'************************************************************************
Dim apblnExistPattern           'ﾊﾟﾀｰﾝCD存在有無
Dim apstrShoriId                '処理ID
Dim apHistoryDBResult           'ダウンロード実行履歴のDBResult
Dim apHistoryJyokenDBResult     'ダウンロード実行履歴の検索条件のDBResult
Dim apRequestDataMap
Dim apstrProgramId
    
    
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
    agstrLogName    = apRequestDataMap.GetStr("strLogName")
    apstrProgramId  = apRequestDataMap.GetStr("strProgramId")
    apintFcMode     = apRequestDataMap.GetLng("intFcMode", 0)
    apstrShoriId    = apRequestDataMap.GetStr("strShoriId")
    apstrMessage    = ""
    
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
    If apstrMessage = "" Then
        Call asCreateHtml_UploadHistory()
    Else
        Call asCreateHtml_UploadHistory_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理（履歴取得処理）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴	: Rev 16.8.18  新規作成 by 藤本
'************************************************************************
    
    '--------------------------------------------------
    ' 検索条件のパターンマスタへの登録可否をチェック
    '--------------------------------------------------
    If Not afSelectHistory(apHistoryDBResult, apHistoryJyokenDBResult) Then
        apstrMessage = MSG_ERR001
        Exit Sub
    End If
    
End Sub


Function afSelectHistory(ByRef rDBResult, ByRef rJyokenDBResult)
'************************************************************************
'*  関数名      : Function afSelectHistory
'*  機能概要    : ダウンロード実行履歴の取得
'*  引数        : ByRef rDBResult       : ダウンロード実行履歴のDBResult(OUT)
'*              : ByRef rJyokenDBResult : ダウンロード実行履歴の検索条件のDBResult(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴	: Rev 16.8.18  新規作成 by 藤本
'*              : Rev 18.7.25  No.18_034 売上データダウンロード項目追加の件②(s-853) by 松尾み
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afSelectHistory = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " ログ.[処理ID]"						'0
    xSql = xSql & ",ログ.[作成日時]"					'1
    xSql = xSql & ",ログ.[実行ﾕｰｻﾞID]"					'2
    xSql = xSql & ",ログ.[処理ｽﾃｰﾀｽ]"					'3
    xSql = xSql & ",ログ.[ﾌｧｲﾙ名]"						'4
    xSql = xSql & ",ログ.[保存先ファイルパス]"			'5
    xSql = xSql & " FROM [L_ダウンロードログF] AS ログ WITH(NOLOCK)"
    xSql = xSql & " WHERE ログ.[作成日時] >= CONVERT(varchar, DATEADD(DAY, -1 * ?, GETDATE()), 111)"
    Call xParameterList.AddInteger(3)           '3日前
    xSql = xSql & " AND ログ.[ProgramId] = ?"
    Call xParameterList.AddVarchar(apstrProgramId, 20)          '<ProgramId, varchar(8),>
    If not apblnIsAspit then
        xSql = xSql & " AND ログ.[ComType] = ?"
        Call xParameterList.AddNumeric(apstrComType, 1, 0) '<ComType, numeric(1,0),>
    End If
    xSql = xSql & " AND ログ.[ComCD] = ?"
    xSql = xSql & " AND ログ.[BrcCD] = ?"
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)   '<ComCD, numeric(8,0),>
    Call xParameterList.AddNumeric(Session("wk_BrcCd"), 4, 0)   '<BrcCD, numeric(4,0),>
    If apintFcMode = G_CON_FC_MODE_SVR then
        xSql = xSql & " AND ログ.[実行ﾕｰｻﾞID] = ?"
        Call xParameterList.AddVarchar(Session("LogonId"), 8)   '<実行ﾕｰｻﾞID, varchar(8),>
    End If
    xSql = xSql & " ORDER BY ログ.[作成日時] DESC "
    
    Set rDBResult = cfSelectArrayData(xSql, xParameterList, "afSelectHistory(downloadExecuteHistory_layer_ajax.asp)")
    Select Case rDBResult.Code
    Case SQL_SUCCESS
        'OK
    Case SQL_DATA_NONE
        'OK
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear
    
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [処理ID]"		'0
    xSql = xSql & ",[表示順]"		'1
    xSql = xSql & ",[検索条件名]"	'2
    xSql = xSql & ",[検索条件値]"	'3
    xSql = xSql & " FROM [L_ダウンロード検索条件F] WITH(NOLOCK)"
    xSql = xSql & " WHERE EXISTS "
    xSql = xSql & "(SELECT * FROM [L_ダウンロードログF] AS ログ WITH(NOLOCK)"
    xSql = xSql & " WHERE ログ.[処理ID] = [L_ダウンロード検索条件F].[処理ID]"
    xSql = xSql & " AND ログ.[作成日時] >= CONVERT(varchar, DATEADD(DAY, -1 * ?, GETDATE()), 111)"
    Call xParameterList.AddInteger(3)           '3日前
    xSql = xSql & " AND ログ.[ProgramId] = ?"
    Call xParameterList.AddVarchar(apstrProgramId, 20)          '<ProgramId, varchar(8),>
    If not apblnIsAspit then
        xSql = xSql & " AND ログ.[ComType] = ?"
        Call xParameterList.AddNumeric(Session("wk_ComType"), 1, 0) '<ComType, numeric(1,0),>
    End If
    xSql = xSql & " AND ログ.[ComCD] = ?"
    xSql = xSql & " AND ログ.[BrcCD] = ?"
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)   '<ComCD, numeric(8,0),>
    Call xParameterList.AddNumeric(Session("wk_BrcCd"), 4, 0)   '<BrcCD, numeric(4,0),>
    If apintFcMode = G_CON_FC_MODE_SVR then
        xSql = xSql & " AND ログ.[実行ﾕｰｻﾞID] = ?"
        Call xParameterList.AddVarchar(Session("LogonId"), 8)   '<実行ﾕｰｻﾞID, varchar(8),>
    End If
    xSql = xSql & ")"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [処理ID] DESC"
    xSql = xSql & ",[表示順]"
    
    Set rJyokenDBResult = cfSelectArrayData(xSql, xParameterList, "afSelectHistory(downloadExecuteHistory_layer_ajax.asp)")
    Select Case rJyokenDBResult.Code
    Case SQL_SUCCESS
        'OK
    Case SQL_DATA_NONE
        'OK
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afSelectHistory = True
    
End Function

Sub asCreateHtml_UploadHistory()
'************************************************************************
'*  関数名      : Sub asCreateHtml_UploadHistory()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴	: Rev 16.8.18  新規作成 by 藤本
'*              : Rev 18.7.25  No.18_034 売上データダウンロード項目追加の件②(s-853) by 松尾み
'************************************************************************
    Const IDX_SHORI_ID          = 0
    Const IDX_SHORI_STATUS      = 3
    Dim xReloadFlg
    Dim xIdx
    
    xReloadFlg = False
    If apstrShoriId <> "0" Then
        For xIdx = 0 To apHistoryDBResult.RecordCnt - 1
            If CStr(apHistoryDBResult.RecordTbl(IDX_SHORI_ID, xIdx)) = apstrShoriId Then
                If CLng(apHistoryDBResult.RecordTbl(IDX_SHORI_STATUS, xIdx)) < 100 Then
                    '指定された[処理ID]の[処理ｽﾃｰﾀｽ]が100未満（処理中）ならば要リロード
                    xReloadFlg = True
                End If
            End If
        Next
    End If
%>
<%' 指定処理IDの処理が処理中である場合は、以下文言を出す '%>
<div style="text-align:right">直近３日分を表示</div>
<% If xReloadFlg Then %>
<div style="margin-top:10px;">この画面を閉じてもダウンロード処理は継続されます。<br />条件によってはダウンロードに時間がかかりますので、「閉じる」を押してしばらくしてから「ダウンロード実行履歴」画面から状況をご確認ください。</div>
<% End If %>
<br>
<table class="tbl_radius tbl_shadow tbl_border">
<%
Call asCreateHtml_UploadHistory_TableHeader()
If apHistoryDBResult.RecordCnt > 0 Then
    For xIdx = 0 To apHistoryDBResult.RecordCnt - 1
        Call asCreateHtml_UploadHistory_TableField(xIdx)
    Next
End If
%>
</table>
<%If apHistoryDBResult.RecordCnt > 0 Then%>
<div class="divHosoku">
    ※補足：処理ステータスの内容について</br>
    &nbsp;&nbsp;&nbsp;「件数超過」：出力件数が規定(<% cwStr(P_CON_MAX_OUTPUT) %>件)を超えています。</br>
    &nbsp;&nbsp;&nbsp;「時間切れ」：アクセスが集中しているか、処理に時間がかかっている可能性があります。</br>
    いずれの場合も、条件を絞って再度実行してください。
</div>
<% End If %>
 
<% If xReloadFlg Then %>
<input type="hidden" id="hidDownloadExecuteHistoryLayer_ReloadShoriId" value="<% cwStr(apstrShoriId) %>" />
<% Else %>
<input type="hidden" id="hidDownloadExecuteHistoryLayer_ReloadShoriId" value="0" />
<% End If %>
<%'ファイルダウンロード用フォーム%>
<form name="frmDownload_DownloadExecuteHistoryLayer" action="../tafa60/download_History_DownloadFile.asp" method="post">
    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
    <input type="hidden" name="strLogName" id="hidDownloadExecuteHistoryLayer_LogName" value="<% = agstrLogName %>" />
    <input type="hidden" name="strShoriId" id="hidDownloadExecuteHistoryLayer_ShoriId" />
</form>
<%
End Sub


Sub asCreateHtml_UploadHistory_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_UploadHistory_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴	: Rev 16.8.18  新規作成 by 藤本
'************************************************************************
%>
<tr>
    <td class="common_search_cell_header cell_center" width="130px" nowrap>DLﾌｧｲﾙ名</td>
    <td class="common_search_cell_header cell_center" width="130px" nowrap>実行日時</td>
    <td class="common_search_cell_header cell_center" width="75px" nowrap>実行ﾕｰｻﾞID</td>
    <td class="common_search_cell_header cell_center" width="90px" nowrap>処理ｽﾃｰﾀｽ</td>
    <td class="common_search_cell_header cell_center" width="95px" nowrap>詳細情報</td>
</tr>
<%
End Sub


Sub asCreateHtml_UploadHistory_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_UploadHistory_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴	: Rev 16.8.18  新規作成 by 藤本
'************************************************************************
    Const IDX_SHORI_ID          = 0
    Const IDX_EXECUTE_DATETIME  = 1
    Const IDX_EXECUTE_USERID    = 2
    Const IDX_SHORI_STATUS      = 3
    Const IDX_TARGET_FILE_NAME  = 4
    Const IDX_TARGET_FILE_PATH  = 5
    Const IDX_JYOKEN_NAME       = 2
    Const IDX_JYOKEN_VALUE      = 3
    Dim xShoriId
    Dim xlngStatus
    Dim xFileName
    Dim xFilePath
    Dim xExistFile
    Dim xCount
    Dim xJyokenIdx
    xShoriId    = CStr(apHistoryDBResult.RecordTbl(IDX_SHORI_ID, vIdx))
    xlngStatus  = cfTryCLng(apHistoryDBResult.RecordTbl(IDX_SHORI_STATUS, vIdx), 0)
    xFileName   = Trim(apHistoryDBResult.RecordTbl(IDX_TARGET_FILE_NAME, vIdx))
    xFilePath   = Trim(apHistoryDBResult.RecordTbl(IDX_TARGET_FILE_PATH, vIdx))
    xExistFile  = afIsExistFile(xFilePath)
%>
<tr>
    <%'ULﾌｧｲﾙ'%>
    <td class="sub_cell_field cell_center" nowrap>
        <%
        If xFileName <> "" Then
            If xExistFile Then
        %>
        <span class="forLinkText" onclick="asDownloadFile_DownloadExecuteHistoryLayer(<% cwStr(xShoriId) %>)">
            <% cwStr(xFileName) %>
        </span>
        <%
            Else
                cwStr(xFileName)
            End If
        End If
        %>
    </td>
    <%'実行日時'%>
    <td class="sub_cell_field cell_center" nowrap>
        <% cwStr(apHistoryDBResult.RecordTbl(IDX_EXECUTE_DATETIME, vIdx)) %>
    </td>
    <%'実行ﾕｰｻﾞID'%>
    <td class="sub_cell_field cell_center" nowrap>
        <% cwStr(apHistoryDBResult.RecordTbl(IDX_EXECUTE_USERID, vIdx)) %>
    </td>
    <%'処理ｽﾃｰﾀｽ'%>
    <td class="sub_cell_field cell_center" nowrap>
        <% Response.Write afGetStatusName(xlngStatus) %>
    </td>
    <%'詳細情報'%>
    <td class="sub_cell_field cell_center" nowrap>
        <span class="forLinkText" onclick="$('#divDownloadConditionDetail_<% cwStr(vIdx) %>').toggle();csSetPopupSize();">検索設定参照</span>
    </td>
</tr>
<tr id="divDownloadConditionDetail_<% cwStr(vIdx) %>" class="nodisp">
    <td class="sub_cell_field cell_left" colspan="5">
        <table border=1>
        <%
        For xJyokenIdx = 0 To UBound(apHistoryJyokenDBResult.RecordTbl, 2)
            If xShoriId = CStr(apHistoryJyokenDBResult.RecordTbl(IDX_SHORI_ID, xJyokenIdx)) Then
                %>
        <tr>
            <td><% cwStr(apHistoryJyokenDBResult.RecordTbl(IDX_JYOKEN_NAME, xJyokenIdx)) %></td>
            <td><% cwStr(apHistoryJyokenDBResult.RecordTbl(IDX_JYOKEN_VALUE, xJyokenIdx)) %></td>
        </tr>
                <%
            End If
        Next
        %>
        </table>
    </td>
</tr>
<%
End Sub


Function afIsExistFile(ByVal vFilePath)
'************************************************************************
'*  関数名      : Function afIsExistFile()
'*  機能概要    : ファイルの存在チェック
'*  引数        : ByVal vFilePath : ファイルパス
'*  戻り値      : 処理ｽﾃｰﾀｽの名称
'*  備考        : 
'*  更新履歴	: Rev 16.8.18  新規作成 by 藤本
'************************************************************************
    Dim objFSO
    
    afIsExistFile = False
    
    Set objFSO = Server.CreateObject("Scripting.FileSystemObject")
    If objFSO.FileExists(vFilePath) Then
        afIsExistFile = True
    End If
    
    Set objFSO = Nothing
    
End Function


Function afGetStatusName(ByVal vlngStatus)
'************************************************************************
'*  関数名      : Function afGetStatusName()
'*  機能概要    : 処理ｽﾃｰﾀｽの名称を返却する
'*  引数        : ByVal vlngStatus : 処理ｽﾃｰﾀｽ
'*  戻り値      : 処理ｽﾃｰﾀｽの名称
'*  備考        : 
'*  更新履歴	: Rev 16.8.18  新規作成 by 藤本
'*              : Rev 18.7.25  No.18_034 売上データダウンロード項目追加の件②(s-853) by 松尾み
'************************************************************************
    If vlngStatus < 100 Then
        afGetStatusName = "<span style='color:blue'>処理中(" & vlngStatus & "/5)</span>"
    Else
        Select Case vlngStatus
        Case 100
            afGetStatusName = "正常終了"
        Case 996
            afGetStatusName = "<span style='color:red'>時間切れ</span>"
        Case 997
            afGetStatusName = "<span style='color:red'>件数超過</span>"
        Case 998
            afGetStatusName = "<span style='color:red'>対象データなし</span>"
        Case Else
            afGetStatusName = "<span style='color:red'>異常終了</span>"
        End Select
    End If
    
End Function


Sub asCreateHtml_UploadHistory_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_UploadHistory_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴	: Rev 16.8.18  新規作成 by 藤本
'************************************************************************
%>
<table width="100%" height="70%" style="margin-top:20px;">
<tr>
    <td class="forMessage cell_center">
        <%
        Response.Write(apstrMessage)
        %>
    </td>
</tr>
</table>
<input type="hidden" id="hidDownloadExecuteHistoryLayer_ReloadShoriId" value="0" />
<%  
End Sub
%>
