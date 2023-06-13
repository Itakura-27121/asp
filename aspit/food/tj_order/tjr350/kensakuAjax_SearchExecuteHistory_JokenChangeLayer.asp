<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tjr350/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_SearchExecuteHistory_JokenChangeLayer.asp
'*  機能概要    : ダウンロード実行履歴(履歴確認/条件変更)レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'*              : Rev 17.4.5 文言修正　プレビュー/DLボタン修正 by 力久
'*              :Rev 23.5.09 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'************************************************************************
Dim apHistoryDBResult           '実行履歴のDBResult
Dim apstrRirekiId               '履歴ID
Dim apblnKanrenRirekiChecked    '関連履歴ラジオボタンの先頭への"checked"付与ﾌﾗｸﾞ
    
    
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
    apstrRirekiId   = apRequestDataMap.GetStr("strRirekiId")
    aplngRdoReferenceDateKubun = apRequestDataMap.GetLng("lngReferenceDateKubun",P_CON_REFERENCE_NO_DISP_AFTER_NOHIN_DATE)
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    apblnEigyoshoResultFlg    = apRequestDataMap.GetBool("blnEigyoshoResultFlg")
    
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
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************

    '--------------------------------------------------
    'MNT_特別ﾗﾍﾞﾙ置換より"納品予定日"の置換ラベル取得処理
    '--------------------------------------------------
    If Not afGetNohinDateLabelText(aplbltextNohinYoteiDate) Then
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If
    
    '--------------------------------------------------
    ' L_受注予定検索実行履歴より対象データ取得
    '--------------------------------------------------
    If Not afSelectHistory(apHistoryDBResult) Then
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If
    
End Sub


Function afSelectHistory(ByRef rDBResult)
'************************************************************************
'*  関数名      : Function afSelectHistory
'*  機能概要    : ダウンロード実行履歴の取得
'*  引数        : ByRef rDBResult       : ダウンロード実行履歴のDBResult(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'*              :Rev 23.5.09 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afSelectHistory = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " ログ.[履歴ID]"						'0
    xSql = xSql & ",ログ.[納品日From]"					'1
    xSql = xSql & ",ログ.[企業名称]"					'2
    xSql = xSql & ",ログ.[作成日時]"					'3
    xSql = xSql & ",ログ.[検索実行ﾕｰｻﾞID]"				'4
    xSql = xSql & ",ログ.[削除ﾌﾗｸﾞ]"				    '5
    xSql = xSql & ",CASE WHEN ログ.[検索実行ﾕｰｻﾞ営業所CD] = 9999 THEN '全ての営業所' WHEN ログ.[検索実行ﾕｰｻﾞ営業所CD] = 0 THEN '営業所設定無し' ELSE M_仕入先営業所.[営業所略称] END " '6
    xSql = xSql & " FROM [L_受注予定検索実行履歴] AS ログ WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN M_仕入先営業所 "
    xSql = xSql & " ON ログ.検索実行ﾕｰｻﾞ仕入先CD = M_仕入先営業所.仕入先CD "
    xSql = xSql & " AND ログ.検索実行ﾕｰｻﾞ営業所CD = M_仕入先営業所.営業所CD "
    '①ログインしているユーザの検索分だけを表示
    xSql = xSql & " WHERE ログ.[検索実行ﾕｰｻﾞ仕入先CD] = ?"
    xSql = xSql & "   AND ログ.[検索実行ﾕｰｻﾞID]       = ?"
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)   '<ComCD, numeric(8,0),>
    Call xParameterList.AddVarchar(apstrLogonUserId , 8)        '<ﾕｰｻﾞID,varchar(8),>
    If Not(apblnEigyoshoResultFlg) Then
        xSql = xSql & " AND ログ.[検索実行ﾕｰｻﾞ営業所CD] = ?"
        Call xParameterList.AddNumeric(Session("wk_BrcCd"), 4, 0)   '<ログイン営業所CD, numeric(4,0),>
    End If
    '②対象の履歴IDにおける[企業CD/納品日FROM]が同じものが対象
    xSql = xSql & "   AND EXISTS ( "
    xSql = xSql & "    SELECT * "
    xSql = xSql & "      FROM [L_受注予定検索実行履歴] TMP "
    xSql = xSql & "     WHERE TMP.[履歴ID] = ?"
    Call xParameterList.AddNumeric(apstrRirekiId, 32, 0)   '<履歴ID, numeric(32,0)>
    xSql = xSql & "       AND TMP.検索実行ﾕｰｻﾞ仕入先CD = ログ.検索実行ﾕｰｻﾞ仕入先CD "
    xSql = xSql & "       AND TMP.検索実行ﾕｰｻﾞ営業所CD = ログ.検索実行ﾕｰｻﾞ営業所CD "
    xSql = xSql & "       AND TMP.検索実行ﾕｰｻﾞID       = ログ.検索実行ﾕｰｻﾞID "
    xSql = xSql & "       AND TMP.企業CD     = ログ.企業CD "
    xSql = xSql & "       AND TMP.納品日FROM = ログ.納品日FROM "
    xSql = xSql & " ) "
    xSql = xSql & " ORDER BY ログ.作成日時 DESC "
    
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

    Set xParameterList = Nothing
    
    afSelectHistory = True
    
End Function


Sub asCreateHtml_UploadHistory()
'************************************************************************
'*  関数名      : Sub asCreateHtml_UploadHistory()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 各クラスの説明
'*              :    ・clsPreview             :プレビューを実行するボタン
'*              :    ・clsDownload            :ダウンロードを実行するボタン
'*              :    ・clsHistoryCreate       :実行時に新しく履歴を発行して出力を行うボタン
'*              :    ・clsShoriKubun_Sabun    :差分出力を行うボタン
'*              :    ・clsSabunOutputOnly     :[差分のある食材のみを出力]の差分出力区分で出力を行うボタン
'*              :    ・clsShoriKubun_Snapshot :スナップショット出力を行うボタン
'*              :    ・clsShoriKubun_Rireki   :履歴出力を行うボタン
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'*              : Rev 17.4.5 文言修正　プレビュー/DLボタン修正 by 力久
'************************************************************************
    Const IDX_RIREKI_ID         = 0
    Dim xIdx
%>
<table style="line-height:30px;">
    <tr>
        <td style="width:500px;" colspan="2">
            <span style="font-weight:bold;" >出力時に履歴が作成されます</span>
        </td>
        <td>
            <img class="img_button img_right" src="<% cwStr(G_CON_IMG_BTN_SUB_RETURN) %>" 
                alt="戻る" title="戻る" onclick="asOpenPopupSearchExecuteHistoryLayer(<% cwStr(P_CON_MODE_HISTORY_OPEN_TRIGGER_SUB_RETURN) %>);" />
        </td>
    </tr>
    <tr>
        <td colspan="3">
            <span class="forMessage">出力履歴 [ <span class="cls_OutputHistoryDate"></span> ]と、現在の受注予定食材との差分を出力します</span>
        </td>
    </tr>
    <tr>
        <td class="cell_left forLinkText"  style="padding-left:15px;" >
            <button class="clsPreview clsHistoryCreate clsShoriKubun_Sabun" type="button" name="imgSubPreview_Yoko" id="imgSubPreview_Yoko" style="width:180px;" onclick="asSearchExecuteFromLayer(this);">PDFで出力する（納品日別）</button>
        </td>
        <td class="cell_left forLinkText" style="padding-left:15px;">
            <button class="clsPreview clsHistoryCreate clsShoriKubun_Sabun clsSabunOutputOnly" type="button" name="imgSubPreview_Tate" id="imgSubPreview_Tate" style="width:180px;" onclick="asSearchExecuteFromLayer(this);">PDFで出力する（食材別）</button>
        </td>
        <td class="cell_left forLinkText" style="padding-left:15px;">
            <button class="clsDownload clsHistoryCreate clsShoriKubun_Sabun" type="button" name="imgSubDownload_Csv" id="imgSubDownload_Csv"  style="width:180px;" onclick="asSearchExecuteFromLayer(this);">CSVでダウンロードする</button>
        </td>
    </tr>
    <tr>
        <td colspan="3">
            <span style="font-weight:bold;" >出力時に履歴は作成されません</span>
        </td>
    </tr>
    <tr>
        <td colspan="3">
            <span class="forMessage">出力履歴 [ <span class="cls_OutputHistoryDate"></span> ]時点での受注予定食材の総数を出力します</span>
        </td>
    </tr>
    <tr>
        <td class="cell_left forLinkText" style="padding-left:15px;">
            <button class="clsPreview clsShoriKubun_Snapshot" type="button" name="imgSubPreview_Snapshot" id="imgSubPreview_Snapshot" style="width:180px;" onclick="asSearchExecuteFromLayer(this);">PDFで出力する</button>
        </td>
        <td></td>
        <td class="cell_left forLinkText" style="padding-left:15px;">
            <button class="clsDownload clsShoriKubun_Snapshot" type="button" name="imgSubDownload_Snapshot" id="imgSubDownload_Snapshot" style="width:180px;" onclick="asSearchExecuteFromLayer(this);">CSVでダウンロードする</button>
        </td>
    </tr>
    <tr>
        <td colspan="3">
            <span class="forMessage">出力履歴 [ <span class="cls_OutputHistoryDate"></span> ]時点で出力した情報と同じ内容を出力します</span>
        </td>
    </tr>
    <tr>
        <td class="cell_left forLinkText" style="padding-left:15px;">
            <button class="clsPreview clsShoriKubun_Rireki" type="button" name="imgSubPreview_History" id="imgSubPreview_History" style="width:180px;" onclick="asSearchExecuteFromLayer(this);">PDFで出力する</button>
        </td>
        <td></td>
        <td class="cell_left forLinkText clsDownload" style="padding-left:15px;">
            <button class="clsDownload clsShoriKubun_Rireki" type="button" name="imgSubDownload_History" id="imgSubDownload_History" style="width:180px;" onclick="asSearchExecuteFromLayer(this);">CSVでダウンロードする</button>
        </td>
    </tr>
    <tr>
        <td colspan="3">
            <span class="forMessage">出力履歴 [ <span class="cls_OutputHistoryDate"></span> ]時点と同じ条件を検索条件画面に反映します</span>
        </td>
    </tr>
    <tr>
        <td class="cell_left forLinkText" style="padding-left:15px;">
            <button type="button" name="imgReturnSearchWithHistory" id="imgReturnSearchWithHistory" style="width:180px;" onclick="asReflectSearchJoken();" >検索条件画面に戻る</button>
        </td>
        <td></td>
        <td></td>
    </tr>
    <tr>
        <td colspan="3">
            <span style="font-weight:bold;" >関連履歴</span>
        </td>
    </tr>
    <tr>
        <td colspan="3">
            <table>
            <%
            Call asCreateHtml_UploadHistory_TableHeader()
            If apHistoryDBResult.RecordCnt > 0 Then
                '関連履歴ラジオボタン選択フラグをFalseに初期化
                apblnKanrenRirekiChecked = False
                For xIdx = 0 To apHistoryDBResult.RecordCnt - 1
                    Call asCreateHtml_UploadHistory_TableField(xIdx)
                Next
            End If
            %>
            </table>
            <input type="hidden" id="lngKanrenHistoryCnt" value="<% cwStr(apHistoryDBResult.RecordCnt) %>" />
            <input type="hidden" id="hidReferenceDateKubun" value="<% cwStr(aplngRdoReferenceDateKubun) %>" />
        </td>
    </tr>
</table>
<%
End Sub


Sub asCreateHtml_UploadHistory_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_UploadHistory_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
%>
<tr>
    <td></td>
    <td class="cell_header cell_center" width="45px" nowrap>検索No</td>
    <td class="cell_header cell_center" width="100px" nowrap><% cwStr(aplbltextNohinYoteiDate) %></td>
    <% If apblnEigyoshoResultFlg Then %>
        <td class="cell_header cell_center" width="130px" nowrap>営業所名</td>
    <%End If %>
    <td class="cell_header cell_center" width="130px" nowrap>企業名</td>
    <td class="cell_header cell_center" width="130px" nowrap>実行日時</td>
    <td class="cell_header cell_center" width="75px" nowrap>実行ﾕｰｻﾞID</td>
    <td class="cell_header cell_center" width="45px" nowrap>削除</td>
</tr>
<%
End Sub


Sub asCreateHtml_UploadHistory_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_UploadHistory_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'*              : Rev 23.5.09 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'************************************************************************
    Const IDX_RIREKI_ID         = 0
    Const IDX_NOHIN_DATE_FROM   = 1
    Const IDX_KIGYO_NAME        = 2
    Const IDX_CREATE_DATE       = 3
    Const IDX_USER_ID           = 4
    Const IDX_DELETED_FLG       = 5
    Const IDX_EIGYOSHO_CD       = 6

    Dim xRirekiId
    Dim xIsDeleted
    Dim xCheckedText

    xRirekiId = CStr(apHistoryDBResult.RecordTbl(IDX_RIREKI_ID, vIdx))
    xIsDeleted = (CStr(apHistoryDBResult.RecordTbl(IDX_DELETED_FLG, vIdx)) = 1)
    '関連履歴ラジオボタンの先頭を選択するためのchecked属性を作成
    '（削除フラグが立っていないアクティブなラジオボタンの中で先頭を選択させたい）
    If (Not xIsDeleted) And (Not apblnKanrenRirekiChecked) Then
        xCheckedText = "checked"
        apblnKanrenRirekiChecked = True
    Else
        xCheckedText = ""
    End If

%>
<tr id="trKanrenHistory_<% cwStr(xRirekiId) %>">
    <input type="hidden" name="hidRirekiId" value="<% cwStr(xRirekiId) %>" />
    <%'選択ラジオボタン'%>
    <td>
        <% If Not xIsDeleted Then %>
        <input type="radio" name="rdoKanrenHistorySelect" id="rdoKanrenHistorySelect_<% cwStr(xRirekiId) %>" value="<% cwStr(xRirekiId) %>" <% cwStr(xCheckedText) %> />
        <% End If %>
    </td>
    <%'検索No(履歴ID)'%>
    <td class="cell_field cell_center <% cwStr(cfIIf(xIsDeleted,"clsDeleted","")) %>" nowrap>
        <% cwStr(apHistoryDBResult.RecordTbl(IDX_RIREKI_ID, vIdx)) %>
    </td>
    <%'納品予定日'%>
    <td class="cell_field cell_center <% cwStr(cfIIf(xIsDeleted,"clsDeleted","")) %>" nowrap>
        <% cwStr(apHistoryDBResult.RecordTbl(IDX_NOHIN_DATE_FROM, vIdx) & " ～") %>
    </td>
    <% If apblnEigyoshoResultFlg Then %>
    <%'営業所名'%>
    <td class="cell_field cell_left <% cwStr(cfIIf(xIsDeleted,"clsDeleted","")) %>" nowrap>
        <% cwStr(apHistoryDBResult.RecordTbl(IDX_EIGYOSHO_CD, vIdx)) %>
    </td>
    <%End If %>
    <%'企業名'%>
    <td class="cell_field cell_left <% cwStr(cfIIf(xIsDeleted,"clsDeleted","")) %>" nowrap>
        <% cwStr(apHistoryDBResult.RecordTbl(IDX_KIGYO_NAME, vIdx)) %>
    </td>
    <%'実行日時'%>
    <td class="cell_field cell_center <% cwStr(cfIIf(xIsDeleted,"clsDeleted","")) %>" nowrap>
        <% cwStr(apHistoryDBResult.RecordTbl(IDX_CREATE_DATE, vIdx)) %>
        <input type="hidden" id="hidKanrenHistory_ExecuteDate_<% cwStr(xRirekiId) %>" value="<% cwStr(apHistoryDBResult.RecordTbl(IDX_CREATE_DATE, vIdx)) %>" />
    </td>
    <%'実行ﾕｰｻﾞID'%>
    <td class="cell_field cell_center <% cwStr(cfIIf(xIsDeleted,"clsDeleted","")) %>" nowrap>
        <% cwStr(apHistoryDBResult.RecordTbl(IDX_USER_ID, vIdx)) %>
    </td>
    <%'削除'%>
    <td class="cell_field cell_center <% cwStr(cfIIf(xIsDeleted,"clsDeleted","")) %>" nowrap>
        <% If Not xIsDeleted Then %>
        <img class="img_button" src="<% cwStr(G_CON_IMG_BTN_SUB_DELETE_IMG) %>" id="imgDelete_<% cwStr(xRirekiId) %>"
            alt="削除" title="削除" style="height:18px;" onclick="asDeleteFlgOn_History(<% cwStr(xRirekiId) %>)" />
        <% End If %>
        <input type="hidden" id="hidIsDeleted_<% cwStr(xRirekiId) %>" value="<% cwStr(apHistoryDBResult.RecordTbl(IDX_DELETED_FLG, vIdx)) %>" />
    </td>
</tr>
<%
End Sub


Sub asCreateHtml_UploadHistory_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_UploadHistory_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
%>
<table width="100%" height="70%">
<tr>
    <td class="forMessage cell_center">
        <%
        Response.Write(afGetMessage(aplngResultCode))
        %>
    </td>
</tr>
</table>
<input type="hidden" id="hidDownloadExecuteHistoryLayer_ReloadShoriId" value="0" />
<%  
End Sub
%>
