<!-- default_dispatcher.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_dispatcher.asp
'*  機能概要    : プログラム固有処理の振り分け処理
'*  備考        : 各プログラムの製造者は最初にこのファイルを編集すること
'*              : ・asCreateHtml_Command       : コマンド部のHTMLを作成
'*              : ・asCreateHtml_Title         : タイトル部のHTMLを作成
'*              : ・asInitTitle_ByShoriMode    : タイトル変数の初期化処理
'*              : ・asInitialize_ByShoriMode   : 画面初期処理の振り分けを作成
'*              : ・asCreateHtml_ByShoriMode   : HTML作成処理の振り分けを作成
'*              : ・asCreateJavascriptHtml_ByShoriMode   : JavaScript定義処理の振り分けを作成
'*              : default_framework.aspから呼び出されます
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************

Sub asCreateHtml_Command()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Command()
'*  機能概要    : コマンド部のHTML作成処理
'*  引数        : 無し
'*  備考        : 必要があればaplngDefault_ShoriModeで判定すること
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
<div class="divImageBox divImageBox_ta">
    <%'【左側】%>
    <img class="img_left img_button CommandButton" name="imgCmdSearch" alt="検索実行" title="検索実行"
     src="<% cwStr(G_CON_IMG_CMD_SEARCHEXECUTE) %>">
    <img class="img_left img_button CommandButton" name="imgCmdSearchAgain" alt="再検索" title="再検索"
     src="<% cwStr(G_CON_IMG_CMD_SEARCH_AGAIN) %>">
    <img class="img_left img_button CommandButton" name="imgCmdInsert" alt="新規登録" title="新規登録"
     src="<% cwStr(G_CON_IMG_CMD_INSERT) %>">
    <img class="img_left img_button CommandButton" name="imgCmdRegistrationPos" alt="POS端末登録" title="POS端末登録"
     src="<% cwStr(P_CON_IMG_CMD_REGISTRATIONPOS) %>">
    <%'【右側】%>
    <%
    Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), aplngConst_SystemPortalId)
    %>
    <img class="img_right img_button CommandButton" name="imgCmdBackToList" alt="一覧表示に戻る" title="一覧表示に戻る"
     src="<% cwStr(G_CON_IMG_CMD_BACK_TO_LIST) %>">
    <img class="img_right img_button CommandButton" name="imgCmdDownloadDocuments" alt="資料DL" title="資料DL"
     src="<% cwStr(G_CON_IMG_CMD_DOWNLOAD_MATERIAL) %>">
    <img class="img_right img_button CommandButton" name="imgCmdCsvDownload" alt="CSVダウンロード" title="CSVダウンロード"
     src="<% cwStr(G_CON_IMG_CMD_DOWNLOAD) %>">
    <img class="img_right img_button CommandButton" name="imgCmdDelete" alt="削除" title="削除"
     src="<% cwStr(G_CON_IMG_CMD_DELETE) %>">
    <img class="img_right img_button CommandButton" name="imgCmdUpdate" alt="更新" title="更新"
     src="<% cwStr(G_CON_IMG_CMD_UPDATE) %>">
    <img class="img_right img_button CommandButton" name="imgCmdUpdateZenten" alt="全店準拠更新" title="全店準拠更新"
     src="<% cwStr(P_CON_IMG_CMD_UPDATE_ZENTEN) %>">
</div>
<%
End Sub

Sub asCreateHtml_Title()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Title()
'*  機能概要    : タイトル部のHTML作成処理
'*  引数        : 無し
'*  備考        : aplngDefault_ShoriModeで判定すること
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
Dim xblnButtonFlag   '検索条件表示切替ボタンの有無'
Dim xstrTableWidth   'タイトルの幅（検索領域+5pxくらい）

    xblnButtonFlag = False
    xstrTableWidth = "90%"
    Select Case aplngDefault_ShoriMode
    Case P_CON_SHORI_MODE_KENSAKU, P_CON_SHORI_MODE_TOUROKU, P_CON_SHORI_MODE_KOUSHIN, P_CON_SHORI_MODE_DOWNLOAD
        xblnButtonFlag = (aplngErrorCode = G_CON_RESULT_CODE_SUCCESSFUL)
        xstrTableWidth = "800px"
        
        '※処理モードが増えた場合はCase句を増やしてください
        '※処理モードが減った場合はCase句を減らしてください
        '※処理モードが１つでも、Select判定は残してください
    End Select
%>
<div class="divTitleBox1 divTitleBox1_ta">
    <div class="divTitleBox2 divTitleBox2_ta">
        <% If xblnButtonFlag Then %>
        <table width="<% cwStr(xstrTableWidth) %>">
        <tr>
            <td>
                <div class="divTitleBox3"><% Call csWriteTitle2(apstrTitle, apstrSubTitle, agblnDebugMode) %></div>
            </td>
            <td align="right">
                <img src="<% cwStr(P_CON_IMG_BTN_CLOSE_SEARCH_LAYER) %>" id="imgBtnSearchLayer" name="imgBtnSearchLayer"
                 class="img_button img_right" alt="検索条件を閉じる" title="検索条件を閉じる">
                <div class="divKensakuJyoken" style="text-align:center;display:none" id="idDivProgressComment">
                    <label class="forMessage" id="idlblProgressComment" style="text-align:left"></label>
                </div>
            </td>
        </tr>
        </table>
        <% Else %>
        <div class="divTitleBox3"><% Call csWriteTitle2(apstrTitle, apstrSubTitle, agblnDebugMode) %></div>
        <% End If %>
    </div>
</div>
<%
End Sub


Sub asInitTitle_ByShoriMode()
'************************************************************************
'*  関数名      : Sub asInitTitle_ByShoriMode()
'*  機能概要    : タイトル変数の初期化処理
'*  引数        : 無し
'*  備考        : aplngDefault_ShoriModeで判定すること
'*              : cfGetSubTitleはＤＢアクセスしていることに注意
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Select Case aplngDefault_ShoriMode
    Case P_CON_SHORI_MODE_KENSAKU, P_CON_SHORI_MODE_DOWNLOAD
        apstrTitle = "売上データ取込設定（検索・一覧）"
        'サブタイトルは使用しないため取得無し
    Case P_CON_SHORI_MODE_TOUROKU, P_CON_SHORI_MODE_KOUSHIN
        '登録、更新の画面はタイトルが可変なため、Callback後のjs側で制御する
        apstrTitle = "売上データ取込設定"
        'サブタイトルは使用しないため取得無し
        
        '※処理モードが増えた場合はCase句を増やしてください
        '※処理モードが減った場合はCase句を減らしてください
        '※処理モードが１つでも、Select判定は残してください
    End Select
End Sub


Sub asInitialize_ByShoriMode()
'************************************************************************
'*  関数名      : Sub asInitialize_ByShoriMode()
'*  機能概要    : 画面初期処理の呼出
'*  引数        : 無し
'*  備考        : aplngDefault_ShoriModeで判定すること
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    '処理モードによって行う処理を制御
    Select Case aplngDefault_ShoriMode
    Case P_CON_SHORI_MODE_KENSAKU
        '明細検索・表示画面の表示前処理を実行
        Call asInitialize_Kensaku()

    Case P_CON_SHORI_MODE_TOUROKU, P_CON_SHORI_MODE_KOUSHIN
        Call asInitialize_Touroku()
    
    Case P_CON_SHORI_MODE_DOWNLOAD
        Call asExecute_DownloadData()
        If aplngResultCode = G_CON_RESULT_CODE_NG Then
            Call asInitialize_Kensaku()
        End If
        '※処理モードが増えた場合はCase句を増やしてください
        '※処理モードが減った場合はCase句を減らしてください
        '※処理モードが１つでも、Select判定は残してください
    End Select
    
End Sub


Sub asCreateHtml_ByShoriMode()
'************************************************************************
'*  関数名      : Sub asCreateHtml_ByShoriMode()
'*  機能概要    : HTML作成処理の呼出
'*  引数        : 無し
'*  備考        : aplngDefault_ShoriModeで判定すること
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************

    '処理モードによって行う処理を制御
    Select Case aplngDefault_ShoriMode
    Case P_CON_SHORI_MODE_KENSAKU, P_CON_SHORI_MODE_DOWNLOAD
        '明細検索・表示画面の表示前処理を実行
        Call asCreateHtml_Kensaku()

    Case P_CON_SHORI_MODE_TOUROKU, P_CON_SHORI_MODE_KOUSHIN
        Call asCreateHtml_Touroku()
        
        '※処理モードが増えた場合はCase句を増やしてください
        '※処理モードが減った場合はCase句を減らしてください
        '※処理モードが１つでも、Select判定は残してください
    End Select
    
End Sub


Sub asCreateJavascriptHtml_ByShoriMode()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_ByShoriMode()
'*  機能概要    : JavaScript定義処理の呼出
'*  引数        : 無し
'*  備考        : aplngDefault_ShoriModeで判定すること
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    '処理モードによって行う処理を制御
    Call csOutputLogDebug("asCreateJavascriptHtml_ByShoriMode(default_dispatcher.asp)", "処理モード：" & aplngDefault_ShoriMode, agblnDebugMode)

    Select Case aplngDefault_ShoriMode
    Case P_CON_SHORI_MODE_KENSAKU, P_CON_SHORI_MODE_DOWNLOAD
        '明細検索・表示画面の表示前処理を実行
        Call asCreateJavascriptHtml_Kensaku()

    Case P_CON_SHORI_MODE_TOUROKU
        Call asCreateJavascriptHtml_Touroku(0)

    Case P_CON_SHORI_MODE_KOUSHIN
        Call asCreateJavascriptHtml_Touroku(1)

        '※処理モードが増えた場合はCase句を増やしてください
        '※処理モードが減った場合はCase句を減らしてください
        '※処理モードが１つでも、Select判定は残してください
    End Select
    
End Sub
%>
