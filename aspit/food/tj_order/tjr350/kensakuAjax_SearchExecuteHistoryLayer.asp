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
'*  ファイル名  : downloadExecuteHistory_layer_ajax.asp
'*  機能概要    : ダウンロード実行履歴レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'*              : Rev 17.4.5 文言修正　プレビュー/DLボタン修正 by 力久
'*              : Rev 23.5.09 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'************************************************************************
Dim apHistoryDBResult           'ダウンロード実行履歴のDBResult
Dim apHistoryJokenDBResult      'ダウンロード実行履歴の検索条件のDBResult
Dim aplnglngModeHistoryOpenTrigger  '履歴表示のイベント発生元区分
    
    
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
    aplngRdoReferenceDateKubun = apRequestDataMap.GetLng("lngReferenceDateKubun",P_CON_REFERENCE_NO_DISP_AFTER_NOHIN_DATE)  '参照期間ラジオボタンの引継値
    aplnglngModeHistoryOpenTrigger = apRequestDataMap.GetLng("lngModeHistoryOpenTrigger",P_CON_MODE_HISTORY_OPEN_TRIGGER_CMD_HISTORY)
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    apblnEigyoshoResultFlg    = apRequestDataMap.Getstr("blnEigyoshoResultFlg")
    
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
    ' L_受注予定検索実行履歴,L_受注予定検索実行履歴_検索条件より対象データ取得
    '--------------------------------------------------
    If Not afSelectHistory(apHistoryDBResult, apHistoryJokenDBResult) Then
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If
    
End Sub


Function afSelectHistory(ByRef rDBResult, ByRef rJokenDBResult)
'************************************************************************
'*  関数名      : Function afSelectHistory
'*  機能概要    : L_受注予定検索実行履歴,L_受注予定検索実行履歴_検索条件の取得
'*  引数        : ByRef rDBResult       : L_受注予定検索実行履歴のDBResult(OUT)
'*              : ByRef rJokenDBResult  : L_受注予定検索実行履歴_検索条件の検索条件のDBResult(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'*              : Rev 23.5.09 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afSelectHistory = False
    
    '----------------------------
    'L_受注予定検索実行履歴の取得
    '----------------------------
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " 実行履歴.[履歴ID]"						'0
    xSql = xSql & ",実行履歴.[納品日From]"					'1
    xSql = xSql & ",実行履歴.[企業名称]"					'2
    xSql = xSql & ",実行履歴.[作成日時]"					'3
    xSql = xSql & ",実行履歴.[検索実行ﾕｰｻﾞID]"				'4
    '参照期間ラジオボタン(納品予定日を既に過ぎている履歴を表示させるかどうか)の制御で必要になるフラグ
    xSql = xSql & ",CASE WHEN CONVERT(varchar, DATEADD(DAY, 6, 実行履歴.[納品日From]), 111) < CONVERT(varchar, GETDATE(), 111) THEN 1 ELSE 0 END AS 過去納品予定日ﾌﾗｸﾞ " '
    xSql = xSql & ",削除確認用ﾜｰｸ.全削除ﾌﾗｸﾞ "
    xSql = xSql & ",CASE WHEN 実行履歴.[検索実行ﾕｰｻﾞ営業所CD] = 9999 THEN '全ての営業所' WHEN 実行履歴.[検索実行ﾕｰｻﾞ営業所CD] = 0 THEN '営業所設定無し' ELSE M_仕入先営業所.[営業所略称] END " '7
    xSql = xSql & " FROM [L_受注予定検索実行履歴] 実行履歴 WITH(NOLOCK)"
    '企業CD/納品日Fromのくくりで削除フラグが全て1(すべて削除されている)の場合に立てる全削除フラグを生成(列のグレーアウト表示・各ボタン非出力の処理で使用)
    xSql = xSql & " LEFT JOIN ("
    xSql = xSql & "    SELECT "
    xSql = xSql & "        検索実行ﾕｰｻﾞ仕入先CD "
    xSql = xSql & "      , 検索実行ﾕｰｻﾞ営業所CD"
    xSql = xSql & "      , 検索実行ﾕｰｻﾞID"
    xSql = xSql & "      , 納品日From "
    xSql = xSql & "      , 企業CD "
    xSql = xSql & "      , MIN(削除ﾌﾗｸﾞ) AS 全削除ﾌﾗｸﾞ "
    xSql = xSql & "    FROM L_受注予定検索実行履歴 WITH(NOLOCK) "
    xSql = xSql & "    GROUP BY "
    xSql = xSql & "        検索実行ﾕｰｻﾞ仕入先CD "
    xSql = xSql & "      , 検索実行ﾕｰｻﾞ営業所CD"
    xSql = xSql & "      , 検索実行ﾕｰｻﾞID"
    xSql = xSql & "      , 納品日From "
    xSql = xSql & "      , 企業CD "
    xSql = xSql & " ) 削除確認用ﾜｰｸ "
    xSql = xSql & "  ON 実行履歴.検索実行ﾕｰｻﾞ仕入先CD = 削除確認用ﾜｰｸ.検索実行ﾕｰｻﾞ仕入先CD "
    xSql = xSql & " AND 実行履歴.検索実行ﾕｰｻﾞ営業所CD = 削除確認用ﾜｰｸ.検索実行ﾕｰｻﾞ営業所CD "
    xSql = xSql & " AND 実行履歴.検索実行ﾕｰｻﾞID       = 削除確認用ﾜｰｸ.検索実行ﾕｰｻﾞID "
    xSql = xSql & " AND 実行履歴.納品日From           = 削除確認用ﾜｰｸ.納品日From "
    xSql = xSql & " AND 実行履歴.企業CD               = 削除確認用ﾜｰｸ.企業CD "
    '選択営業所名を取得
    xSql = xSql & " LEFT JOIN M_仕入先営業所 "
    xSql = xSql & " ON 実行履歴.検索実行ﾕｰｻﾞ仕入先CD = M_仕入先営業所.仕入先CD "
    xSql = xSql & " AND 実行履歴.検索実行ﾕｰｻﾞ営業所CD = M_仕入先営業所.営業所CD "
    '①最大、納品日To(Fromから当日含めて7日後)が１か月前までのデータを表示
    xSql = xSql & " WHERE CONVERT(varchar, DATEADD(DAY, 6, 実行履歴.[納品日From]), 111) >= CONVERT(varchar, DATEADD(MONTH, -1, GETDATE()), 111)"
    '②ログインしているユーザの検索分だけを表示(営業所セレクトが存在する場合、営業所で絞り込みを行わない)
    xSql = xSql & " AND 実行履歴.[検索実行ﾕｰｻﾞ仕入先CD] = ?"
    xSql = xSql & " AND 実行履歴.[検索実行ﾕｰｻﾞID]       = ?"
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)   '<ComCD, numeric(8,0),>
    Call xParameterList.AddVarchar(apstrLogonUserId , 8)        '<ﾕｰｻﾞID,varchar(8),>
    If Not(apblnEigyoshoResultFlg) Then
        xSql = xSql & " AND 実行履歴.[検索実行ﾕｰｻﾞ営業所CD] = ?"
        Call xParameterList.AddNumeric(Session("wk_BrcCd"), 4, 0)   '<ログイン営業所CD, numeric(4,0),>
    End If
    '④原則削除フラグが０（削除されていないもの）のみ表示(しかし全削除フラグ=1のものはグレー表示で出すためその条件もORで追加)
    xSql = xSql & "    AND (実行履歴.削除フラグ = 0 OR 削除確認用ﾜｰｸ.全削除ﾌﾗｸﾞ = 1) "
    '③[企業CD/納品日FROM]単位で集約し、作成日時が最大のものだけを取り出す
    xSql = xSql & " AND NOT EXISTS( "
    xSql = xSql & "   SELECT * "
    xSql = xSql & "   FROM  L_受注予定検索実行履歴 TMP "
    xSql = xSql & "  WHERE TMP.[検索実行ﾕｰｻﾞ仕入先CD] = ?"
    xSql = xSql & "    AND TMP.[検索実行ﾕｰｻﾞID]       = ?"
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)   '<ComCD, numeric(8,0),>
    Call xParameterList.AddVarchar(apstrLogonUserId , 8)        '<ﾕｰｻﾞID,varchar(8),>
    xSql = xSql & "    AND TMP.[検索実行ﾕｰｻﾞ営業所CD] = 実行履歴.[検索実行ﾕｰｻﾞ営業所CD] "
    xSql = xSql & "    AND TMP.納品日From >= CONVERT(VARCHAR,DATEADD(MONTH, -1,  GETDATE()), 111) "
    xSql = xSql & "    AND TMP.納品日From  = 実行履歴.納品日From "
    xSql = xSql & "    AND TMP.企業CD      = 実行履歴.企業CD "
    xSql = xSql & "    AND TMP.削除フラグ  = 実行履歴.削除ﾌﾗｸﾞ "
    xSql = xSql & "    AND TMP.作成日時    > 実行履歴.作成日時 "
    xSql = xSql & " ) "
    xSql = xSql & "ORDER BY 実行履歴.納品日From DESC, 実行履歴.企業CD "
    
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
    
    '-------------------------------------
    'L_受注予定検索実行履歴_検索条件の取得
    '-------------------------------------
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [履歴ID]"		'0
    xSql = xSql & ",[表示ID]"		'1
    xSql = xSql & ",[検索条件名]"	'2
    xSql = xSql & ",[検索条件値]"	'3
    xSql = xSql & " FROM [L_受注予定検索実行履歴_検索条件] WITH(NOLOCK)"
    xSql = xSql & " WHERE EXISTS "
    'L_受注予定検索実行履歴をEXISTS句で繋ぎ、上のL_受注予定検索実行履歴のデータを引っ張ったものと同じ履歴IDの検索条件を取得する
    xSql = xSql & "(SELECT * FROM [L_受注予定検索実行履歴] AS ログ WITH(NOLOCK)"
    xSql = xSql & " WHERE ログ.[履歴ID] = [L_受注予定検索実行履歴_検索条件].[履歴ID]"
    '①最大、納品日To(Fromから当日含めて7日後)が１か月前までのデータを表示
    xSql = xSql & " AND CONVERT(varchar, DATEADD(DAY, 6, ログ.[納品日From]), 111) >= CONVERT(varchar, DATEADD(MONTH, -1, GETDATE()), 111)"
    '②ログインしているユーザの検索分だけを表示
    xSql = xSql & " AND ログ.[検索実行ﾕｰｻﾞ仕入先CD] = ?"
    xSql = xSql & " AND ログ.[検索実行ﾕｰｻﾞID]       = ?"
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)   '<ComCD, numeric(8,0),>
    Call xParameterList.AddVarchar(apstrLogonUserId , 8)        '<ﾕｰｻﾞID,varchar(8),>
    If Not(apblnEigyoshoResultFlg) Then
        xSql = xSql & " AND ログ.[検索実行ﾕｰｻﾞ営業所CD] = ?"
        Call xParameterList.AddNumeric(Session("wk_BrcCd"), 4, 0)   '<ログイン営業所CD, numeric(4,0),>
    End If
    '③[企業CD/納品日FROM]単位で集約し、作成日時が最大のものだけを取り出す
    xSql = xSql & " AND NOT EXISTS( "
    xSql = xSql & "   SELECT * "
    xSql = xSql & "   FROM  L_受注予定検索実行履歴 TMP "
    xSql = xSql & "  WHERE TMP.[検索実行ﾕｰｻﾞ仕入先CD] = ?"
    xSql = xSql & "    AND TMP.[検索実行ﾕｰｻﾞID]       = ?"
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)   '<ComCD, numeric(8,0),>
    Call xParameterList.AddVarchar(apstrLogonUserId , 8)        '<ﾕｰｻﾞID,varchar(8),>
    xSql = xSql & "    AND TMP.[検索実行ﾕｰｻﾞ営業所CD] = ログ.[検索実行ﾕｰｻﾞ営業所CD] "
    xSql = xSql & "    AND TMP.納品日From >= CONVERT(VARCHAR,DATEADD(MONTH, -1,  GETDATE()), 111) "
    xSql = xSql & "    AND TMP.納品日From  = ログ.納品日From "
    xSql = xSql & "    AND TMP.企業CD      = ログ.企業CD "
    xSql = xSql & "    AND TMP.作成日時    > ログ.作成日時 "
    xSql = xSql & " ) "
    xSql = xSql & ")"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [履歴ID] DESC"
    xSql = xSql & ",[表示ID]"
    
    Set rJokenDBResult = cfSelectArrayData(xSql, xParameterList, "afSelectHistory(downloadExecuteHistory_layer_ajax.asp)")
    Select Case rJokenDBResult.Code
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
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
    Const IDX_RIREKI_ID         = 0
    Dim xIdx
%>
<table>
    <tr>
        <td class="cell_header cell_center" style="width:100px;">参照期間</td>
        <td class="cell_field" style="width:630px;">
            <label for="lngReferenceDateKubun_<% cwStr(P_CON_REFERENCE_NO_DISP_AFTER_NOHIN_DATE) %>">
                <input type="radio" name="lngReferenceDateKubun"
                    id="lngReferenceDateKubun_<% cwStr(P_CON_REFERENCE_NO_DISP_AFTER_NOHIN_DATE) %>"
                    value="<% cwStr(P_CON_REFERENCE_NO_DISP_AFTER_NOHIN_DATE) %>"
                    <% cwStr(cfCompareToChecked(aplngRdoReferenceDateKubun, P_CON_REFERENCE_NO_DISP_AFTER_NOHIN_DATE)) %>
                    /><% cwStr(aplbltextNohinYoteiDate) %>を過ぎた履歴を表示しない
            </label>
            <label for="lngReferenceDateKubun_<% cwStr(P_CON_REFERENCE_DISP_A_MONTH) %>">
                <input type="radio" name="lngReferenceDateKubun"
                    id="lngReferenceDateKubun_<% cwStr(P_CON_REFERENCE_DISP_A_MONTH) %>"
                    value="<% cwStr(P_CON_REFERENCE_DISP_A_MONTH) %>"
                    <% cwStr(cfCompareToChecked(aplngRdoReferenceDateKubun, P_CON_REFERENCE_DISP_A_MONTH)) %>
                    /><% cwStr(aplbltextNohinYoteiDate) %>を過ぎた履歴を表示する(1ヶ月まで)
            </label>
         </td>
    </tr>
</table>
<table style="margin-top:20px;">
<%
Call asCreateHtml_UploadHistory_TableHeader()
If apHistoryDBResult.RecordCnt > 0 Then
    For xIdx = 0 To apHistoryDBResult.RecordCnt - 1
        Call asCreateHtml_UploadHistory_TableField(xIdx)
    Next
End If
%>
<input type="hidden" id="hidHistoryListCnt" value="<% cwStr(apHistoryDBResult.RecordCnt) %>" />
<input type="hidden" id="hidModeHistoryOpenTrigger" value="<% cwStr(aplnglngModeHistoryOpenTrigger) %>" />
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
'*              : Rev 17.4.5 文言修正　プレビュー/DLボタン修正 by 力久
'*              : Rev 23.5.09 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'************************************************************************
%>
<tr>
    <td class="cell_header cell_center" rowspan="2" width="100px" nowrap><% cwStr(aplbltextNohinYoteiDate) %></td>
    <% If apblnEigyoshoResultFlg Then %>
        <td class="cell_header cell_center" rowspan="2" width="130px" nowrap>営業所名</td>
    <%End If %>
    <td class="cell_header cell_center" rowspan="2" width="130px" nowrap>企業名</td>
    <td class="cell_header cell_center" rowspan="2" width="130px" nowrap>実行日時</td>
    <td class="cell_header cell_center" rowspan="2" width="95px" nowrap>詳細情報</td>
    <td class="cell_header cell_center" rowspan="1" colspan="2"  nowrap>差分出力</td>
    <td class="cell_header cell_center" rowspan="2" width="60px"style="line-height:15px;" nowrap>履歴確認/条件変更</td>
    <td class="cell_header cell_center" rowspan="2" width="75px" nowrap>実行ﾕｰｻﾞID</td>
    <td class="cell_header cell_center" rowspan="1" colspan="2"  nowrap>翌週分</td>
</tr>
<tr>
    <%'差分出力'%>
    <td class="cell_header cell_center" rowspan="1" width="45px" nowrap>ﾌﾟﾚﾋﾞｭｰ</td>
    <td class="cell_header cell_center" rowspan="1" width="45px" nowrap>DL</td>
    <%'翌週分'%>
    <td class="cell_header cell_center" rowspan="1" width="45px" nowrap>ﾌﾟﾚﾋﾞｭｰ</td>
    <td class="cell_header cell_center" rowspan="1" width="45px" nowrap>DL</td>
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
'*              : Rev 17.4.5 文言修正　プレビュー/DLボタン修正 by 力久
'************************************************************************
    Const IDX_RIREKI_ID         = 0
    Const IDX_NOHIN_DATE_FROM   = 1
    Const IDX_KIGYO_NAME        = 2
    Const IDX_CREATE_DATE       = 3
    Const IDX_USER_ID           = 4
    Const IDX_KAKO_NOHIN_DATE_FLG = 5
    Const IDX_ALL_DELETE_FLG    = 6
    Const IDX_EIGYOSHO_CD       = 7
    
    Const IDX_JOKEN_NAME       = 2
    Const IDX_JOKEN_VALUE      = 3

    Dim xRirekiId
    Dim xPastFlg
    Dim xDeletedFlg
    Dim xJokenIdx
    xRirekiId   = CStr(apHistoryDBResult.RecordTbl(IDX_RIREKI_ID, vIdx))

    '納品予定日が過ぎている列にcls_Pastを付与するためのフラグを設定
    If CLng(apHistoryDBResult.RecordTbl(IDX_KAKO_NOHIN_DATE_FLG, vIdx)) = 1 Then
        xPastFlg = True
    Else
        xPastFlg = False
    End If

    '削除フラグが立っている列をグレーアウト制御するためのフラグを設定
    If CLng(apHistoryDBResult.RecordTbl(IDX_ALL_DELETE_FLG, vIdx)) = 1 Then
        xDeletedFlg = True
    Else
        xDeletedFlg = False
    End If
%>
<tr class="<% cwStr(cfIIf(xPastFlg,"clsPast","")) %>">
    <%'納品予定日'%>
    <td class="cell_field cell_center <% cwStr(cfIIf(xDeletedFlg,"clsDeleted","")) %>" nowrap>
        <% cwStr(apHistoryDBResult.RecordTbl(IDX_NOHIN_DATE_FROM, vIdx) & " ～") %>
    </td>
    <% If apblnEigyoshoResultFlg Then %>
    <%'営業所名'%>
    <td class="cell_field cell_left <% cwStr(cfIIf(xDeletedFlg,"clsDeleted","")) %>" nowrap>
        <% cwStr(apHistoryDBResult.RecordTbl(IDX_EIGYOSHO_CD, vIdx)) %>
    </td>
    <%End If %>
    <%'企業名'%>
    <td class="cell_field cell_left <% cwStr(cfIIf(xDeletedFlg,"clsDeleted","")) %>" nowrap>
        <% cwStr(apHistoryDBResult.RecordTbl(IDX_KIGYO_NAME, vIdx)) %>
    </td>
    <%'実行日時'%>
    <td class="cell_field cell_center <% cwStr(cfIIf(xDeletedFlg,"clsDeleted","")) %>" nowrap>
        <% cwStr(apHistoryDBResult.RecordTbl(IDX_CREATE_DATE, vIdx)) %>
    </td>
    <%'詳細情報'%>
    <td class="cell_field cell_center <% cwStr(cfIIf(xDeletedFlg,"clsDeleted","")) %>" nowrap>
        <span class="forLinkText" onclick="$('#divDownloadConditionDetail_<% cwStr(vIdx) %>').toggle();csSetPopupSize();">検索設定参照</span>
    </td>
    <%'差分出力：プレビュー'%>
    <td class="cell_field cell_center <% cwStr(cfIIf(xDeletedFlg,"clsDeleted","")) %>" nowrap>
       <% If Not xDeletedFlg Then %>
       <img class="img_button clsPreview clsHistoryCreate clsShoriKubun_Sabun" src="<% cwStr(G_CON_IMG_BTN_SUB_PREVIEW) %>" name="imgSubPreview" id="imgSubPreview_<% cwStr(xRirekiId) %>"
           alt="プレビュー" title="プレビュー" style="height:15px;" onClick="asSearchExecuteFromLayer(this);" />
       <% End If %>
    </td>
    <%'差分出力：DL'%>
    <td class="cell_field cell_center <% cwStr(cfIIf(xDeletedFlg,"clsDeleted","")) %>" nowrap>
       <% If Not xDeletedFlg Then %>
       <img class="img_button clsDownload clsHistoryCreate clsShoriKubun_Sabun" src="<% cwStr(G_CON_IMG_BTN_SUB_DOWNLOAD_IMG) %>" name="imgSubDownload" id="imgSubDownload_<% cwStr(xRirekiId) %>"
           alt="ダウンロード" title="ダウンロード" style="height:15px;" onClick="asSearchExecuteFromLayer(this);" />
       <% End If %>
    </td>
    <%'その他'%>
    <td class="cell_field cell_center <% cwStr(cfIIf(xDeletedFlg,"clsDeleted","")) %>" nowrap>
       <% If Not xDeletedFlg Then %>
       <img class="img_button" src="<% cwStr(G_CON_IMG_BTN_SUB_JOKEN_CHANGE) %>" 
           alt="履歴確認/条件変更" title="履歴確認/条件変更" style="height:15px;" onClick="asOpenPopupSearchExecuteHistory_JokenChangeLayer(<% cwStr(apHistoryDBResult.RecordTbl(IDX_RIREKI_ID, vIdx)) %>);" />
       <% End If %>
    </td>
    <%'実行ﾕｰｻﾞID'%>
    <td class="cell_field cell_center <% cwStr(cfIIf(xDeletedFlg,"clsDeleted","")) %>" nowrap>
        <% cwStr(apHistoryDBResult.RecordTbl(IDX_USER_ID, vIdx)) %>
    </td>
    <%'翌週分：プレビュー'%>
    <td class="cell_field cell_center <% cwStr(cfIIf(xDeletedFlg,"clsDeleted","")) %>" nowrap>
       <% If Not xDeletedFlg Then %>
       <img class="img_button clsPreview clsHistoryCreate clsNextWeek clsShoriKubun_Zenken" src="<% cwStr(G_CON_IMG_BTN_SUB_PREVIEW) %>" name="imgSubPreviewNextWeek" id="imgSubPreviewNextWeek_<% cwStr(xRirekiId) %>"
           alt="翌週分をプレビュー" title="翌週分をプレビュー" style="height:15px;" onClick="asSearchExecuteFromLayer(this);" />
       <% End If %>
    </td>
    <%'翌週分：DL'%>
    <td class="cell_field cell_center <% cwStr(cfIIf(xDeletedFlg,"clsDeleted","")) %>" nowrap>
       <% If Not xDeletedFlg Then %>
       <img class="img_button clsDownload clsHistoryCreate clsNextWeek clsShoriKubun_Zenken" src="<% cwStr(G_CON_IMG_BTN_SUB_DOWNLOAD_IMG) %>" name="imgSubDownloadNextWeek" id="imgSubDownloadNextWeek_<% cwStr(xRirekiId) %>"
           alt="翌週分をダウンロード" title="翌週分をダウンロード" style="height:15px;" onClick="asSearchExecuteFromLayer(this);" />
       <% End If %>
    </td>
</tr>
<tr id="divDownloadConditionDetail_<% cwStr(vIdx) %>" class="nodisp <% cwStr(cfIIf(xPastFlg,"clsPast_Detail","")) %>">
    <td class="cell_field cell_left <% cwStr(cfIIf(xDeletedFlg,"clsDeleted","")) %>" colspan="8">
        <table border=1>
        <%
        For xJokenIdx = 0 To apHistoryJokenDBResult.RecordCnt - 1
            If xRirekiId = CStr(apHistoryJokenDBResult.RecordTbl(IDX_RIREKI_ID, xJokenIdx)) Then
                %>
        <tr>
            <td><% cwStr(apHistoryJokenDBResult.RecordTbl(IDX_JOKEN_NAME, xJokenIdx)) %></td>
            <td><% cwStr(apHistoryJokenDBResult.RecordTbl(IDX_JOKEN_VALUE, xJokenIdx)) %></td>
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
