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
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************

Sub asCreateHtml_Command()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Command()
'*  機能概要    : コマンド部のHTML作成処理
'*  引数        : 無し
'*  備考        : 必要があればaplngDefault_ShoriModeで判定すること
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
%>
<div class="divImageBox divImageBoxRed">
    <%'【左側】%>
    <img class="img_left img_button CommandButton" name="imgCmdSearch" alt="検索実行" title="検索実行"
     src="<% cwStr(G_CON_IMG_CMD_SEARCHEXECUTE) %>">
    <img class="img_left img_button CommandButton" name="imgCmdInsert" alt="新規登録" title="新規登録"
     src="<% cwStr(G_CON_IMG_CMD_INSERT) %>">
    <%'【右側】%>
    <%
    Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), aplngConst_SystemPortalId)
    %>
    <img class="img_right img_button CommandButton" name="imgCmdUpdate" alt="更新" title="更新"
     src="<% cwStr(G_CON_IMG_CMD_UPDATE) %>">
    <img class="img_right img_button CommandButton" name="imgCmdConfirm" alt="設定状況確認" title="設定状況確認"
     src="<% cwStr(G_CON_IMG_CMD_SETTEI_JYOKYO) %>">
    <img class="img_right img_button CommandButton" name="imgCmdKigyoShokuzai" alt="企業食材一覧" title="企業食材一覧"
     src="<% cwStr(G_CON_IMG_CMD_KIGYO_SHOKUZAI) %>">
    <img class="img_right img_button CommandButton" name="imgCmdGyoshaShokuzai" alt="業者食材一覧" title="業者食材一覧"
     src="<% cwStr(G_CON_IMG_CMD_GYOSHA_SHOKUZAI) %>">
    <img class="img_right img_button CommandButton" name="imgCmdShokuzaiShonin" alt="食材承認一覧" title="食材承認一覧"
     src="<% cwStr(G_CON_IMG_CMD_SHOKUZAI_SHONIN) %>">
    <img class="img_right img_button CommandButton" name="imgCmdTenpoShiiresaki" alt="店舗仕入先選択" title="店舗仕入先選択"
     src="<% cwStr(G_CON_IMG_CMD_TENPO_SHIIRESAKI) %>">
</div>
<%
End Sub

Sub asCreateHtml_Title()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Title()
'*  機能概要    : タイトル部のHTML作成処理
'*  引数        : 無し
'*  備考        : aplngDefault_ShoriModeで判定すること
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
Dim xblnButtonFlag   '検索条件表示切替ボタンの有無'
Dim xstrTableWidth   'タイトルの幅（検索領域+5pxくらい）
    xblnButtonFlag = False
    xstrTableWidth = "90%"
    Select Case aplngDefault_ShoriMode
    Case P_CON_SHORI_MODE_KENSAKU
        xblnButtonFlag = (aplngErrorCode = G_CON_RESULT_CODE_SUCCESSFUL)
        xstrTableWidth = "655px"
        
        '※処理モードが増えた場合はCase句を増やしてください
        '※処理モードが減った場合はCase句を減らしてください
        '※処理モードが１つでも、Select判定は残してください
    End Select
%>
<div class="divTitleBox1 divTitleBox1Red">
    <div class="divTitleBox2 divTitleBox2Red">
        <% If xblnButtonFlag Then %>
        <table width="<% cwStr(xstrTableWidth) %>">
        <tr>
            <td>
                <div class="divTitleBox3"><% Call csWriteTitle2(apstrTitle, apstrSubTitle, agblnDebugMode) %></div>
            </td>
            <td align="right">
                <img src="<% cwStr(P_CON_IMG_BTN_CLOSE_SEARCH_LAYER) %>" id="imgBtnSearchLayer" name="imgBtnSearchLayer"
                 class="img_button img_right" alt="検索条件を閉じる" title="検索条件を閉じる">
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
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
    Select Case aplngDefault_ShoriMode
    Case P_CON_SHORI_MODE_KENSAKU
        apstrTitle = "食材使用可否・取扱終了設定"
        apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO, agstrLogName, agblnDebugMode)
        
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
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
    '処理モードによって行う処理を制御
    Select Case aplngDefault_ShoriMode
    Case P_CON_SHORI_MODE_KENSAKU
        '明細検索・表示画面の表示前処理を実行
        Call asInitialize_Kensaku()
        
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
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
    '処理モードによって行う処理を制御
    Select Case aplngDefault_ShoriMode
    Case P_CON_SHORI_MODE_KENSAKU
        '明細検索・表示画面の表示前処理を実行
        Call asCreateHtml_Kensaku()
        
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
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
    '処理モードによって行う処理を制御
    Select Case aplngDefault_ShoriMode
    Case P_CON_SHORI_MODE_KENSAKU
        '明細検索・表示画面の表示前処理を実行
        Call asCreateJavascriptHtml_Kensaku()
        
        '※処理モードが増えた場合はCase句を増やしてください
        '※処理モードが減った場合はCase句を減らしてください
        '※処理モードが１つでも、Select判定は残してください
    End Select
    
End Sub
%>
