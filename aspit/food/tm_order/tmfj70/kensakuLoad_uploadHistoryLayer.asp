<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfj70/const.asp"-->
<!--#INCLUDE FILE="../tmfj70/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tmfj70/default_vbs.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->

<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_uploadHistoryLayer.asp
'*  機能概要    : アップロード履歴レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 22.9.6 V2A9-352 新規作成  by 大隈
'************************************************************************
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName    = apRequestDataMap.GetStr("strLogName")
    apstrShoriId    = apRequestDataMap.GetStr("strShoriId")
    apintResultCode  = G_CON_RESULT_CODE_SUCCESSFUL
    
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
        apintResultCode  = G_CON_RESULT_CODE_NG
    End If
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If apintResultCode  = G_CON_RESULT_CODE_SUCCESSFUL Then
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
'*  更新履歴    : Rev 22.9.6 V2A9-352 新規作成  by 大隈
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim apTenpoCd 
    Dim xIdx
	Dim xFilePath
    Dim xFso
    Const IDX_FILENAME           = 7
    Const IDX_BACKUPPFILEPATH    = 8
    Const IDX_ERRORFILEPATH      = 9

    apTenpoCd = cfGetTenpoCd_Param(G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, aplngSelTenpoCd, apblnConst_DebugMode)
    Set xParameterList = New ParameterList
    apstrLogName				= apRequestDataMap.GetStr("strLogName")
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT TOP 30 "
    xSql = xSql & "[処理ID] "
    xSql = xSql & ",[実行日時] "
    xSql = xSql & ",[実行ユーザID] "
    xSql = xSql & ",[処理ｽﾃｰﾀｽ] "
    xSql = xSql & ",[対象件数] "
    xSql = xSql & ",[処理件数]"  
    xSql = xSql & ",[ｴﾗｰ件数] "
    xSql = xSql & ",[ファイル名] "
    xSql = xSql & ",[バックアップファイルパス] "
    xSql = xSql & ",ISNULL([エラーファイルパス], '') AS ｴﾗｰﾌｧｲﾙ名 "
    xSql = xSql & "FROM L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF WITH(NOLOCK) "
    xSql = xSql & "WHERE [ProgramId] = ? "
    Call xParameterList.AddVarchar(apstrLogName, 6)
    xSql = xSql & "AND [作業ユーザ企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
    xSql = xSql & "AND [作業ユーザ店舗CD] = ? "
    Call xParameterList.AddNumeric(apTenpoCd, 4, 0)
    xSql = xSql & "AND [ログオン利用者区分] = ? "
        Call xParameterList.AddNumeric(apstrComType, 4, 0)
    xSql = xSql & "ORDER BY [実行日時] DESC "

    
    Set apHistoryDBResult = cfSelectArrayData(xSql, xParameterList, "asAjaxMain(kensakuLoad_uploadHistoryLayer.asp)")
    Select Case apHistoryDBResult.Code
    Case SQL_SUCCESS
            On Error Resume Next
		    Set xFso = CreateObject("Scripting.FileSystemObject")
		    For xIdx = 0 To ubound(apHistoryDBResult.RecordTbl,2)
		        If apHistoryDBResult.RecordTbl(IDX_BACKUPPFILEPATH,xIdx) <> "" then
		            xFilePath = CStr(apHistoryDBResult.RecordTbl(IDX_BACKUPPFILEPATH,xIdx))
		            If Not xFso.FileExists(xFilePath) Then
		                apHistoryDBResult.RecordTbl(IDX_BACKUPPFILEPATH,xIdx) = ""
		            End If
		        End If
		        If apHistoryDBResult.RecordTbl(IDX_ERRORFILEPATH,xIdx) <> "" then
		            xFilePath = CStr(apHistoryDBResult.RecordTbll(IDX_ERRORFILEPATH,xIdx))
		            If Not xFso.FileExists(xFilePath) Then
		                apHistoryDBResult.RecordTbl(IDX_ERRORFILEPATH,xIdx) = ""
		            End If
		        End If
            Next
    Case SQL_DATA_NONE
        apintResultCode  = G_CON_RESULT_CODE_NO_DATA
    Case Else
        'SQL_NG
        If apHistoryDBResult.IsSystemRetryPossible() Then
            apintResultCode  = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode  = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Sub



Sub asCreateHtml_UploadHistory()
'************************************************************************
'*  関数名      : Sub asCreateHtml_UploadHistory()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 22.9.6 V2A9-352 新規作成  by 大隈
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
<div class="right">直近<% cwStr(apHistoryDBResult.RecordCnt) %>件分を表示</div>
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
<% If xReloadFlg Then %>
<input type="hidden" id="hidUploadHistoryLayer_ReloadShoriId" value="<% cwStr(apstrShoriId) %>" />
<% Else %>
<input type="hidden" id="hidUploadHistoryLayer_ReloadShoriId" value="0" />
<% End If %>
<%'ファイルダウンロード用フォーム%>
<form name="frmUploadHistoryLayer_DownloadFile" action="./default.asp" method="post" onsubmit="return false">
    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
    <input type="hidden" id="hidShoriMode" name="hidShoriMode" value="<% cwStr(P_CON_SHORI_MODE_DOWNLOAD_HISTORY) %>">
    <input type="hidden" name="strLogName"  value="<% cwStr(apstrLogName) %>" />
    <input type="hidden" name="strShoriId"  id="hidUploadHistoryLayer_DownloadFile_ShoriId" />
    <input type="hidden" name="lngFileType" id="hidUploadHistoryLayer_DownloadFile_FileType" />
</form>
<%
End Sub


Sub asCreateHtml_UploadHistory_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_UploadHistory_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 22.9.6 V2A9-352 新規作成  by 大隈
'************************************************************************
%>
<tr>
    <td class="sub_cell_header cell_center" width="130px" nowrap>ULﾌｧｲﾙ</td>
    <td class="sub_cell_header cell_center" width="130px" nowrap>実行日時</td>
    <td class="sub_cell_header cell_center" width="75px" nowrap>実行ﾕｰｻﾞID</td>
    <td class="sub_cell_header cell_center" width="90px" nowrap>処理ｽﾃｰﾀｽ</td>
    <td class="sub_cell_header cell_center" width="95px" nowrap>対象食材数</td>
    <td class="sub_cell_header cell_center" width="95px" nowrap>処理食材数</td>
    <td class="sub_cell_header cell_center" width="100px" nowrap>ｴﾗｰ食材件数</td>
    <td class="sub_cell_header cell_center" width="70px" nowrap>ｴﾗｰ情報</td>
</tr>
<%
End Sub


Sub asCreateHtml_UploadHistory_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_UploadHistory_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 22.9.6 V2A9-352 新規作成  by 大隈
'************************************************************************
    Const IDX_SHORI_ID          = 0
    Const IDX_EXECUTE_DATETIME  = 1
    Const IDX_EXECUTE_USERID    = 2
    Const IDX_SHORI_STATUS      = 3
    Const IDX_TARGET_COUNT      = 4
    Const IDX_EXECUTE_COUNT     = 5
    Const IDX_ERROR_COUNT       = 6
    Const IDX_TARGET_FILE_NAME  = 7
    Const IDX_BACKUP_FILE_NAME  = 8
    Const IDX_ERROR_FILE_NAME   = 9
    Dim xShoriId
    Dim xlngStatus
    Dim xExistBackup
    Dim xExistError
    xShoriId        = apHistoryDBResult.RecordTbl(IDX_SHORI_ID, vIdx)
    xlngStatus      = cfTryCLng(apHistoryDBResult.RecordTbl(IDX_SHORI_STATUS, vIdx), 0)
    xExistBackup    = (apHistoryDBResult.RecordTbl(IDX_BACKUP_FILE_NAME, vIdx) <> "")
    xExistError     = (xlngStatus > 100) And (apHistoryDBResult.RecordTbl(IDX_ERROR_FILE_NAME, vIdx) <> "")
%>
<tr>
    <%'ULﾌｧｲﾙ'%>
    <td class="sub_cell_field cell_center" nowrap>
        <% If xExistBackup Then %>
        <span class="forLinkText" onclick="asDownloadHistoryFile(<% cwStr(xShoriId) %>, 1);"><% cwStr(apHistoryDBResult.RecordTbl(IDX_TARGET_FILE_NAME, vIdx)) %></span>
        <% Else %>
        <%  cwStr(apHistoryDBResult.RecordTbl(IDX_TARGET_FILE_NAME, vIdx)) %>
        <% End If %>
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
    <%'対象件数'%>
    <td class="sub_cell_field cell_right" nowrap>
        <% cwStr(cfIIf(xlngStatus < 100, " ", apHistoryDBResult.RecordTbl(IDX_TARGET_COUNT, vIdx))) %>
    </td>
    <%'処理件数'%>
    <td class="sub_cell_field cell_right" nowrap>
        <% cwStr(cfIIf(xlngStatus < 100, " ", apHistoryDBResult.RecordTbl(IDX_EXECUTE_COUNT, vIdx))) %>
    </td>
    <%'ｴﾗｰ件数'%>
    <td class="sub_cell_field cell_right" nowrap>
        <% cwStr(cfIIf(xlngStatus < 100, " ", apHistoryDBResult.RecordTbl(IDX_ERROR_COUNT, vIdx))) %>
    </td>
    <%'ｴﾗｰ情報'%>
    <td class="sub_cell_field cell_center" nowrap>
        <% If xExistError Then %>
        <img src="<% cwStr(G_CON_IMG_BTN_FILE) %>" name="imgFileObRegistResult" class="img_button" alt="ｴﾗｰ情報" title="ｴﾗｰ情報" onclick="asDownloadHistoryFile(<% cwStr(xShoriId) %>, 2);">
        <% Else %>
        &nbsp;
        <% End If %>
    </td>
</tr>
<%
End Sub


Function afGetStatusName(ByVal vlngStatus)
'************************************************************************
'*  関数名      : Function afGetStatusName()
'*  機能概要    : 処理ｽﾃｰﾀｽの名称を返却する
'*  引数        : ByVal vlngStatus : 処理ｽﾃｰﾀｽ
'*  戻り値      : 処理ｽﾃｰﾀｽの名称
'*  備考        : 
'*  更新履歴    : Rev 22.9.6 V2A9-352 新規作成  by 大隈
'************************************************************************
    If vlngStatus < 100 Then
        afGetStatusName = "<span style='color:blue'>処理中(" & vlngStatus & "/5)</span>"
    Else
        Select Case vlngStatus
        Case 100
            afGetStatusName = "正常終了"
        Case 994
            afGetStatusName = "<span style='color:red'>ｴﾗｰﾃﾞｰﾀあり</span>"
        Case 995
            afGetStatusName = "<span style='color:red'>ﾌｫｰﾏｯﾄｴﾗｰ</span>"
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
'*  更新履歴    : Rev 22.9.6 V2A9-352 新規作成  by 大隈
'************************************************************************
%>
<table width="100%" height="70%">
<tr>
    <td class="forMessage cell_center">
        <%
        Response.Write(afGetMessage(apintResultCode ))
        %>
    </td>
</tr>
</table>
<input type="hidden" id="hidUploadHistoryLayer_ReloadShoriId" value="0" />
<%  
End Sub
%>
