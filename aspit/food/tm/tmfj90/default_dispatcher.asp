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
'*              : ・asCreateHtml_ByShoriMode   : JavaScript定義処理の振り分けを作成
'*              : default_framework.aspから呼び出されます
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************


Sub asCreateHtml_Command()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Command()
'*  機能概要    : コマンド部のHTML作成処理
'*  引数        : 無し
'*  備考        : 必要があればapintDefault_ShoriModeで判定すること
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
<div class="divImageBox divImageBoxRed">
    <%'【左側】%>
    <img class="img_left img_button CommandButton" name="imgCmdSearch" alt="検索実行" title="検索実行"
     src="<% cwStr(G_CON_IMG_CMD_SEARCHEXECUTE) %>">
    <img class="img_left img_button CommandButton" name="imgCmdInsert" alt="新規登録" title="新規登録"
     src="<% cwStr(G_CON_IMG_CMD_INSERT) %>">
    <img class="img_left img_button CommandButton" name="imgCmdCategory" alt="見出し設定" title="見出し設定"
     src="<% cwStr(P_CON_IMG_CMD_CAPTION) %>">
    <img class="img_left img_button CommandButton" name="imgCmdComment" alt="コメント入力見出し設定" title="コメント入力見出し設定"
     src="<% cwStr(P_CON_IMG_CMD_COMMENT) %>">
    <img class="img_left img_button CommandButton" name="imgCmdDescription" alt="明細グループ詳細設定" title="明細グループ詳細設定"
     src="<% cwStr(P_CON_IMG_CMD_DESCRIPTION) %>">
    <img class="img_left img_button CommandButton" name="imgCmdAchievements" alt="実績グループ表示設定" title="実績グループ表示設定"
     src="<% cwStr(P_CON_IMG_CMD_ACHIEVEMENTS) %>">
    <%'【右側】%>
    <%
    Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
    %>
    <%
    Select Case apintDefault_ShoriMode
    Case P_CON_SHORI_MODE_DEFAULT
        
    Case P_CON_SHORI_MODE_CATEGORY, P_CON_SHORI_MODE_COMMENT, P_CON_SHORI_MODE_ACHIEVEMENTS
        %>
        <img class="img_right img_button CommandButton" name="imgCmdUpdate" alt="更新" title="更新"
        src="<% cwStr(G_CON_IMG_CMD_UPDATE) %>">
        <%
        
        '※処理モードが増えた場合はCase句を増やしてください
        '※処理モードが減った場合はCase句を減らしてください
        '※処理モードが１つでも、Select判定は残してください
    End Select
    %>
</div>
<%
End Sub

Sub asCreateHtml_Title()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Title()
'*  機能概要    : タイトル部のHTML作成処理
'*  引数        : 無し
'*  備考        : apintDefault_ShoriModeで判定すること
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
Dim xblnButtonFlag   '検索条件表示切替ボタンの有無'
Dim xstrTableWidth   'タイトルの幅（検索領域+5pxくらい）
    xblnButtonFlag = False
    xstrTableWidth = "90%"
    Select Case apintDefault_ShoriMode
    Case P_CON_SHORI_MODE_DEFAULT
        xblnButtonFlag = false
        xstrTableWidth = "655px"
    Case P_CON_SHORI_MODE_CATEGORY
        xblnButtonFlag = false
        xstrTableWidth = "655px"
    Case P_CON_SHORI_MODE_COMMENT
        xblnButtonFlag = false
        xstrTableWidth = "655px"
    Case P_CON_SHORI_MODE_DESCRIPTION
        xblnButtonFlag = (apintErrorCode = G_CON_RESULT_CODE_SUCCESSFUL)
        xstrTableWidth = "807px"
    Case P_CON_SHORI_MODE_ACHIEVEMENTS
        xblnButtonFlag = false
        xstrTableWidth = "655px"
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
            <td nowrap>
                <div class="divTitleBox3"><% Call csWriteTitle2(apstrTitle, apstrSubTitle, apblnConst_DebugMode) %></div>
            </td>
            <td align="right">
                <img src="<% cwStr(P_CON_IMG_BTN_CLOSE_SEARCH_LAYER) %>" id="imgBtnSearchLayer" name="imgBtnSearchLayer"
                 class="img_button img_right" alt="検索条件を閉じる" title="検索条件を閉じる">
            </td>
        </tr>
        </table>
        <% Else %>
        <div class="divTitleBox3"><% Call csWriteTitle2(apstrTitle, apstrSubTitle, apblnConst_DebugMode) %></div>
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
'*  備考        : apintDefault_ShoriModeで判定すること
'*              : cfGetSubTitleはＤＢアクセスしていることに注意
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    Select Case apintDefault_ShoriMode
    Case P_CON_SHORI_MODE_DEFAULT
        apstrTitle = "営業コメント入力設定マスタ"
        apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO_DEFAULT, apstrLogName, apblnConst_DebugMode)
    Case P_CON_SHORI_MODE_CATEGORY
        apstrTitle = "営業コメント入力設定マスタ（見出し設定）"
        apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO_CATEGORY, apstrLogName, apblnConst_DebugMode)
    Case P_CON_SHORI_MODE_COMMENT
        apstrTitle = "営業コメント入力設定マスタ（コメント入力見出し設定）"
        apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO_COMMENT, apstrLogName, apblnConst_DebugMode)
    Case P_CON_SHORI_MODE_DESCRIPTION
        apstrTitle = "営業コメント入力設定マスタ（明細グループ詳細設定）"
        apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO_RECORD, apstrLogName, apblnConst_DebugMode)
    Case P_CON_SHORI_MODE_ACHIEVEMENTS
        apstrTitle = "営業コメント入力設定マスタ（実績グループ表示設定）"
        apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO_RESULT, apstrLogName, apblnConst_DebugMode)
        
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
'*  備考        : apintDefault_ShoriModeで判定すること
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    '処理モードによって行う処理を制御
    Select Case apintDefault_ShoriMode
    Case P_CON_SHORI_MODE_DEFAULT
        '明細検索・表示画面の表示前処理を実行
        Call asInitialize_Blank()
    Case P_CON_SHORI_MODE_CATEGORY
        '明細検索・表示画面の表示前処理を実行
        Call asInitialize_Category()
    Case P_CON_SHORI_MODE_COMMENT
        '明細検索・表示画面の表示前処理を実行
        Call asInitialize_Comment()
    Case P_CON_SHORI_MODE_DESCRIPTION
        '明細検索・表示画面の表示前処理を実行
        Call asInitialize_Description()
    Case P_CON_SHORI_MODE_ACHIEVEMENTS
        '明細検索・表示画面の表示前処理を実行
        Call asInitialize_Achievements()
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
'*  備考        : apintDefault_ShoriModeで判定すること
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    '処理モードによって行う処理を制御
    Select Case apintDefault_ShoriMode
    Case P_CON_SHORI_MODE_DEFAULT
        '明細検索・表示画面の表示前処理を実行
        Call asCreateHtml_Blank()
    Case P_CON_SHORI_MODE_CATEGORY
        Call asCreateHtml_Category()
    Case P_CON_SHORI_MODE_COMMENT
        Call asCreateHtml_Comment()
    Case P_CON_SHORI_MODE_DESCRIPTION
        Call asCreateHtml_Description()
    Case P_CON_SHORI_MODE_ACHIEVEMENTS
        Call asCreateHtml_Achievements()
        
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
'*  備考        : apintDefault_ShoriModeで判定すること
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    '処理モードによって行う処理を制御
    Select Case apintDefault_ShoriMode
    Case P_CON_SHORI_MODE_DEFAULT
        '明細検索・表示画面の表示前処理を実行
        Call asCreateJavascriptHtml_Common()
        Call asCreateJavascriptHtml_Blank()
    Case P_CON_SHORI_MODE_CATEGORY
        '明細検索・表示画面の表示前処理を実行
        Call asCreateJavascriptHtml_Common()
        Call asCreateJavascriptHtml_Category()
    Case P_CON_SHORI_MODE_COMMENT
        '明細検索・表示画面の表示前処理を実行
        Call asCreateJavascriptHtml_Common()
        Call asCreateJavascriptHtml_Comment()
    Case P_CON_SHORI_MODE_DESCRIPTION
        Call asCreateJavascriptHtml_Common()
        Call asCreateJavascriptHtml_Description()
    Case P_CON_SHORI_MODE_ACHIEVEMENTS
        '明細検索・表示画面の表示前処理を実行
        Call asCreateJavascriptHtml_Common()
        Call asCreateJavascriptHtml_Achievements()
        
        '※処理モードが増えた場合はCase句を増やしてください
        '※処理モードが減った場合はCase句を減らしてください
        '※処理モードが１つでも、Select判定は残してください
    End Select
    
End Sub
%>
