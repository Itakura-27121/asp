<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../tmf420/const.asp"-->
<!--#INCLUDE FILE="../tmf420/default_vbs.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_historyLayer.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 藤本
'*              : Rev 17.3.24  タブレットで利用できなくなる不具合を修正 by 末永
'************************************************************************
    Dim apRequestDataMap
    Dim apstrWorkCreateDate
    Dim apstrShoriId
    Dim aplngResultCode
    Dim apblnKensakuMeisaiReloadFlg    '明細再検索フラグ(承認実行後にフラグを立てて引き継がれ、レイヤを閉じた際に、再検索を実施しフラグが落とされる）

    Dim apHistoryDBResult
    Dim apHistoryJyokenDBResult
    Dim apMishoninKensuDBResult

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
    apstrWorkCreateDate         = cfSetDatetime()
    apstrShoriId                = apRequestDataMap.GetStr("strShoriId")
	apintDefault_ShoriMode		= apRequestDataMap.GetLng("intShoriMode", P_CON_SHORI_MODE_SYONIN)
	apblnKensakuMeisaiReloadFlg	= apRequestDataMap.GetBool("KensakuMeisaiReloadFlg")
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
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
        Call asCreateHtml_MeisaiSearch()
    Else
        Call asCreateHtml_MeisaiSearch_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 藤本
'************************************************************************
    
    '--------------------------------------------------
    ' 履歴と履歴検索条件の取得
    '--------------------------------------------------
    If Not afSelectHistory(apHistoryDBResult, apHistoryJyokenDBResult) Then
        Exit Sub
    End If

    '--------------------------------------------------
    'L_食材承認実行ログ_未承認件数の取得
    '--------------------------------------------------
    If Not afGet_LShokuzaiShoninExecuteLog_MishoninKensu() Then
        Exit Sub
    End If
    
End Sub


Function afSelectHistory(ByRef rDBResult, ByRef rJyokenDBResult)
'************************************************************************
'*  関数名      : Function afSelectHistory
'*  機能概要    : L_食材承認実行ログ,L_食材承認実行ログ_検索条件の取得
'*  引数        : ByRef rDBResult       : プレビュー実行履歴のDBResult(OUT)
'*              : ByRef rJyokenDBResult : プレビュー実行履歴の検索条件のDBResult(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afSelectHistory = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " ログ.[処理ID]"						'0
    xSql = xSql & ",ログ.[実行日時]"					'1
    xSql = xSql & ",ログ.[実行ﾕｰｻﾞID]"					'2
    xSql = xSql & ",ログ.[処理ｽﾃｰﾀｽ]"					'3
    xSql = xSql & ",ログ.[保存先ﾌｧｲﾙﾊﾟｽ]"			    '4
    xSql = xSql & ",ログ.[対象件数]"			        '5
    xSql = xSql & ",ログ.[処理件数]"			        '6
    xSql = xSql & " FROM [L_食材承認実行ログ] AS ログ WITH(NOLOCK)"
    xSql = xSql & " WHERE ログ.[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     'ログオン企業CD, numeric(8, 0)
    '管理者以外の通常ユーザには管理者操作データを見せない
    If Not apblnIsAspit Then
        xSql = xSql & " AND ログ.[ComType] <> ? "
        Call xParameterList.AddNumeric(CON_ASPIT, 1, 0)     'ComType, numeric(1, 0)
    End If

    xSql = xSql & " AND ログ.[実行日時] >= CONVERT(varchar, DATEADD(DAY, -1 * ?, GETDATE()), 111)"
    Call xParameterList.AddInteger(2)           '2日前(今日+昨日+一昨日)
    xSql = xSql & " AND ログ.[処理ﾓｰﾄﾞ] = ?"
	Call xParameterList.AddNumeric(apintDefault_ShoriMode,1,0)	'処理ﾓｰﾄﾞ…Numeric(1,0)
    xSql = xSql & " ORDER BY ログ.[実行日時] DESC "
    
    Set rDBResult = cfSelectArrayData(xSql, xParameterList, "afSelectHistory(kensakuAjax_historyLayer.asp)")
    Select Case rDBResult.Code
    Case SQL_SUCCESS
        'OK
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If rDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear
    
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [処理ID]"		'0
    xSql = xSql & ",[表示ID]"		'1
    xSql = xSql & ",[検索条件名]"	'2
    xSql = xSql & ",[検索条件値]"	'3
    xSql = xSql & " FROM [L_食材承認実行ログ_検索条件] WITH(NOLOCK)"
    xSql = xSql & " WHERE EXISTS "
    xSql = xSql & "(SELECT * FROM [L_食材承認実行ログ] AS ログ WITH(NOLOCK)"
    xSql = xSql & " WHERE ログ.[処理ID] = [L_食材承認実行ログ_検索条件].[処理ID]"
    xSql = xSql & " AND ログ.[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     'ログオン企業CD, numeric(8, 0)
    '管理者以外の通常ユーザには管理者操作データを見せない
    If Not apblnIsAspit Then
        xSql = xSql & " AND ログ.[ComType] <> ? "
        Call xParameterList.AddNumeric(CON_ASPIT, 1, 0)     'ComType, numeric(1, 0)
    End If
    xSql = xSql & " AND ログ.[作成日時] >= CONVERT(varchar, DATEADD(DAY, -1 * ?, GETDATE()), 111)"
    Call xParameterList.AddInteger(3)           '3日前
    xSql = xSql & ")"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [処理ID] DESC"
    xSql = xSql & ",[表示ID]"
    
    Set rJyokenDBResult = cfSelectArrayData(xSql, xParameterList, "afSelectHistory(kensakuAjax_historyLayer.asp)")
    Select Case rJyokenDBResult.Code
    Case SQL_SUCCESS
        'OK
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If rJyokenDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afSelectHistory = True
    
End Function


Function afGet_LShokuzaiShoninExecuteLog_MishoninKensu()
'************************************************************************
'*  関数名      : Function afGet_LShokuzaiShoninExecuteLog_MishoninKensu
'*  機能概要    : L_食材承認実行ログ_未承認件数の取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afGet_LShokuzaiShoninExecuteLog_MishoninKensu = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [処理ID]"						'0
    xSql = xSql & ",[仕入先CD]"					    '1
    xSql = xSql & ",[仕入先略称]"					'2
    xSql = xSql & ",[未承認件数]"					'3
    xSql = xSql & " FROM [L_食材承認実行ログ_未承認件数] WITH(NOLOCK)"
    xSql = xSql & " WHERE EXISTS "
    xSql = xSql & "(SELECT * FROM [L_食材承認実行ログ] AS ログ WITH(NOLOCK)"
    xSql = xSql & " WHERE ログ.[処理ID] = [L_食材承認実行ログ_未承認件数].[処理ID]"
    xSql = xSql & " AND ログ.[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     'ログオン企業CD, numeric(8, 0)
    '管理者以外の通常ユーザには管理者操作データを見せない
    If Not apblnIsAspit Then
        xSql = xSql & " AND ログ.[ComType] <> ? "
        Call xParameterList.AddNumeric(CON_ASPIT, 1, 0)     'ComType, numeric(1, 0)
    End If
    xSql = xSql & " AND ログ.[作成日時] >= CONVERT(varchar, DATEADD(DAY, -1 * ?, GETDATE()), 111)"
    Call xParameterList.AddInteger(3)           '3日前
    xSql = xSql & ")"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [処理ID] DESC"
    xSql = xSql & ",[仕入先CD]"
    
    Set apMishoninKensuDBResult = cfSelectArrayData(xSql, xParameterList, "afSelectMishoninKensu(kensakuAjax_historyLayer.asp)")
    Select Case apMishoninKensuDBResult.Code
    Case SQL_SUCCESS,SQL_DATA_NONE
        'OK
    Case Else
        'SQL_NG
        If apMishoninKensuDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGet_LShokuzaiShoninExecuteLog_MishoninKensu = True
    
End Function

Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 藤本
'************************************************************************
%>
<div id="divResult_MeisaiSearch" class="divMeisaiMain">
<% Call asCreateHtml_MeisaiSearch_Result() %>
</div>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_Result()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Result()
'*  機能概要    : 検索処理結果HTMLを出力する(検索条件部以外)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 藤本
'************************************************************************
    Const IDX_SHORI_ID          = 0
    Const IDX_SHORI_STATUS      = 3
    Dim xIdx
    Dim xRirekiLayerReloadFlg
    Dim apblnKensakuMeisaiReloadFlg
    
    xRirekiLayerReloadFlg = False
    If apstrShoriId <> "0" Then
        '[処理ID]が渡っているということは承認実行後の履歴画面であるため、レイヤを閉じた際に再度検索を行うためのフラグを立てる
        apblnKensakuMeisaiReloadFlg = True

        For xIdx = 0 To apHistoryDBResult.RecordCnt - 1
            If CStr(apHistoryDBResult.RecordTbl(IDX_SHORI_ID, xIdx)) = apstrShoriId Then
                If CLng(apHistoryDBResult.RecordTbl(IDX_SHORI_STATUS, xIdx)) < P_CON_SHORI_STATUS_SUCCESS Then
                    '指定された[処理ID]の[処理ｽﾃｰﾀｽ]が処理中ならば履歴レイヤーを要リロード
                    xRirekiLayerReloadFlg = True
                End If
            End If
        Next
    End If
%>
<%' 指定処理IDの処理が処理中である場合は、以下文言を出す '%>
<% If xRirekiLayerReloadFlg Then %>
<div style="margin-left:3px;">※承認件数が多い場合は処理に時間がかかる場合がございます。</div>
<div style="margin:3px,0px,10px,18px;">時間を置いていただき、後程画面右上の「実行履歴」から結果を確認していただくことも可能です。</div>
<% End If %>
<div style="margin-bottom:5px;">※一覧画面で承認した実行履歴のみ表示されます</div>
<table class="tbl_radius tbl_shadow tbl_border">
<%
Call asCreateHtml_MeisaiSearch_TableHeader()
If apHistoryDBResult.RecordCnt > 0 Then
    For xIdx = 0 To apHistoryDBResult.RecordCnt - 1
        Call asCreateHtml_MeisaiSearch_TableField(xIdx)
    Next
End If
%>
</table>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<% If xRirekiLayerReloadFlg Then %>
<input type="hidden" id="hidExecuteHistoryLayer_ReloadShoriId" value="<% cwStr(apstrShoriId) %>" />
<% Else %>
<input type="hidden" id="hidExecuteHistoryLayer_ReloadShoriId" value="0" />
<% End If %>
<% If apblnKensakuMeisaiReloadFlg Then %>
<input type="hidden" id="hidExecuteHistoryLayer_KensakuMeisaiReloadFlg" value="1" />
<% Else %>
<input type="hidden" id="hidExecuteHistoryLayer_KensakuMeisaiReloadFlg" value="0" />
<% End If %>
<%'ファイルダウンロード用フォーム%>
<form name="frmDownload_ExecuteHistoryLayer" action="../tmf420/kensakuAjax_historyLayer_DownloadFile.asp" method="post">
    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
    <input type="hidden" name="strLogName" id="hidExecuteHistoryLayer_LogName" value="<% = agstrLogName %>" />
    <input type="hidden" name="strShoriId" id="hidExecuteHistoryLayer_ShoriId" />
</form>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 藤本
'************************************************************************
%>
<tr>
    <td class="cell_header cell_center" width="130px" nowrap>実行日時</td>
    <td class="cell_header cell_center" width="100px" nowrap>実行ﾕｰｻﾞID</td>
    <td class="cell_header cell_center" width="130px" nowrap>処理ｽﾃｰﾀｽ</td>
    <td class="cell_header cell_center" width="60px"  nowrap>処理件数</td>
    <td class="cell_header cell_center" width="110px" nowrap>エラーファイル</td>
    <td class="cell_header cell_center" width="110px" nowrap>詳細情報</td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 藤本
'************************************************************************
    Const IDX_SHORI_ID          = 0
    Const IDX_EXECUTE_DATETIME  = 1
    Const IDX_EXECUTE_USERID    = 2
    Const IDX_SHORI_STATUS      = 3
    Const IDX_SAVE_FILE_PATH    = 4
    Const IDX_TAISHO_KENSU      = 5
    Const IDX_SHORI_KENSU       = 6

    Const IDX_JYOKEN_NAME       = 2
    Const IDX_JYOKEN_VALUE      = 3
    
    Dim xstrStatus
    Dim xblnIsErrorDataExist
    Dim xJyokenIdx
    Dim xblnIsExistMishoninData

    xblnIsErrorDataExist = False

    '処理ステータスの値によって表示文言をセット
	If CLng(apHistoryDBResult.RecordTbl(IDX_SHORI_STATUS, vIdx)) < P_CON_SHORI_STATUS_SUCCESS Then
		xstrStatus = "処理中(" & CLng(apHistoryDBResult.RecordTbl(IDX_SHORI_STATUS, vIdx)) & "%)"
	Else
		Select Case CLng(apHistoryDBResult.RecordTbl(IDX_SHORI_STATUS, vIdx))
		Case P_CON_SHORI_STATUS_SUCCESS
			xstrStatus = "正常終了"
		Case P_CON_SHORI_STATUS_DATA_NONE
			xstrStatus = "対象データ無し"
		Case P_CON_SHORI_STATUS_SUCCESS_ERRDATA_EXIST
			xstrStatus = "エラーデータ有り"
            xblnIsErrorDataExist = afIsExistFile(apHistoryDBResult.RecordTbl(IDX_SAVE_FILE_PATH, vIdx))
		Case Else
			xstrStatus = "異常終了"
		End Select
	End If	
    

    xblnIsExistMishoninData = False
    If apMishoninKensuDBResult.RecordCnt > 0 Then
        For xJyokenIdx = 0 To UBound(apMishoninKensuDBResult.RecordTbl, 2)
            If CStr(apHistoryDBResult.RecordTbl(IDX_SHORI_ID, vIdx)) = CStr(apMishoninKensuDBResult.RecordTbl(IDX_SHORI_ID, xJyokenIdx)) Then
                xblnIsExistMishoninData = True
                Exit For
            End If
        Next
    End If
%>
<tr>
    <td class="cell_field cell_center" nowrap>
        <% cwStr(apHistoryDBResult.RecordTbl(IDX_EXECUTE_DATETIME, vIdx)) %>
    </td>
    <td class="cell_field cell_center" nowrap>
        <% cwStr(apHistoryDBResult.RecordTbl(IDX_EXECUTE_USERID, vIdx)) %>
    </td>
    <td class="cell_field cell_center" nowrap>
        <% '処理中の場合は青文字' %>
        <% If CLng(apHistoryDBResult.RecordTbl(IDX_SHORI_STATUS, vIdx)) < P_CON_SHORI_STATUS_SUCCESS Then %>
            <span style='color:blue'>
        <% '処理ｴﾗｰの場合は赤文字' %>
        <% ElseIf CLng(apHistoryDBResult.RecordTbl(IDX_SHORI_STATUS, vIdx)) > P_CON_SHORI_STATUS_SUCCESS Then %>
            <span style='color:red'>
        <% Else %>
            <span>
        <% End If %>
        <% cwStr(xstrStatus) %></span>
    </td>
    <td class="cell_field cell_center" nowrap>
        <% '(処理件数) / (対象件数)' %>
        <% cwStr(apHistoryDBResult.RecordTbl(IDX_SHORI_KENSU, vIdx))%>/<% cwStr(apHistoryDBResult.RecordTbl(IDX_TAISHO_KENSU, vIdx))%>
    </td>
    <td class="cell_field cell_center" nowrap>
        <% If xblnIsErrorDataExist Then %>
            <img src="<% cwStr(G_CON_IMG_BTN_FILE) %>" class="img_button" alt="詳細" title="詳細"
                    onclick="asDownloadFile_ExecuteHistoryLayer(<% cwStr(apHistoryDBResult.RecordTbl(IDX_SHORI_ID, vIdx)) %>)"/>
        <% End If %>
    </td>
    <%'詳細情報'%>
    <td class="sub_cell_field cell_center" nowrap>
        <span class="forLinkText" onclick="$('#divDownloadConditionDetail_<% cwStr(vIdx) %>').toggle();csSetPopupSize();">検索設定参照</span>
    </td>
</tr>
<tr id="divDownloadConditionDetail_<% cwStr(vIdx) %>" class="nodisp">
    <td class="cell_field cell_left" colspan="6" style="line-height:20px;">
        検索条件
        <table border="1" style="margin-left:20px;" class="tbl_border">
        <%
        If apHistoryJyokenDBResult.RecordCnt > 0 Then
            For xJyokenIdx = 0 To UBound(apHistoryJyokenDBResult.RecordTbl, 2)
                If CStr(apHistoryDBResult.RecordTbl(IDX_SHORI_ID, vIdx)) = CStr(apHistoryJyokenDBResult.RecordTbl(IDX_SHORI_ID, xJyokenIdx)) Then
                    %>
            <tr>
                <td class="cell_left" style="width:120px;"><% cwStr(apHistoryJyokenDBResult.RecordTbl(IDX_JYOKEN_NAME, xJyokenIdx)) %></td>
                <td class="cell_left" style="width:350px;"><% cwStr(apHistoryJyokenDBResult.RecordTbl(IDX_JYOKEN_VALUE, xJyokenIdx)) %></td>
            </tr>
                    <%
                End If
            Next
        End If
        %>
        </table>

        <% If xblnIsExistMishoninData Then %>
            <% If apintDefault_ShoriMode = P_CON_SHORI_MODE_SYONIN Then %>
            未承認件数
            <% Else %>
            未確認件数
            <% End If %>
            <table border="1" style="margin-left:20px;" class="tbl_border">
            <%
            If apMishoninKensuDBResult.RecordCnt > 0 Then
                For xJyokenIdx = 0 To UBound(apMishoninKensuDBResult.RecordTbl, 2)
                    If CStr(apHistoryDBResult.RecordTbl(IDX_SHORI_ID, vIdx)) = CStr(apMishoninKensuDBResult.RecordTbl(IDX_SHORI_ID, xJyokenIdx)) Then
                        %>
                <tr>
                    <td class="cell_left" style="width:350px;"><% cwStr(apMishoninKensuDBResult.RecordTbl(IDX_JYOKEN_NAME, xJyokenIdx)) %></td>
                    <td class="cell_right" style="width:120px;"><% cwStr(apMishoninKensuDBResult.RecordTbl(IDX_JYOKEN_VALUE, xJyokenIdx)) %>&nbsp;件&nbsp;</td>
                </tr>
                        <%
                    End If
                Next
            End If
            %>
            </table>
        <% End If %>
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
'*  更新履歴    : Rev 16.12.16 新規作成 by 藤本
'************************************************************************
    Dim objFSO
    
    afIsExistFile = False
    
    Set objFSO = Server.CreateObject("Scripting.FileSystemObject")
    If objFSO.FileExists(vFilePath) Then
        afIsExistFile = True
    End If
    
    Set objFSO = Nothing
    
End Function

Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 藤本
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
