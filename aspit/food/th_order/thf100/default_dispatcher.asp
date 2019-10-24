<!-- default_dispatcher.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_dispatcher.asp
'*  機能概要    : プログラム固有処理の振り分け処理
'*  備考        : command.asp、title.asp、default_vbs.asp、default_html.asp、default_js.aspより処理を移植
'*              : ・asCreateHtml_Command       : コマンド部のHTMLを作成
'*              : ・asCreateHtml_Title         : タイトル部のHTMLを作成
'*              : ・asInitTitle_ByShoriMode    : タイトル変数の初期化処理
'*              : ・asInitialize_ByShoriMode   : 画面初期処理の振り分けを作成
'*              : ・asCreateHtml_ByShoriMode   : HTML作成処理の振り分けを作成
'*              : ・asCreateHtml_ByShoriMode   : JavaScript定義処理の振り分けを作成
'*              : default_vbs.asp、default_html.asp、default_js.aspから呼び出されます
'*  更新履歴    : Rev 16.9.8   No.16_028 スマホ一発発注　他 新規作成 by 吉村
'*              : Rev 16.11.2  共通関数の引数変更対応 by 吉村
'************************************************************************

Sub asCreateHtml_Command()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Command()
'*  機能概要    : コマンド部のHTML作成処理
'*  引数        : 無し
'*  備考        : 必要があればapintDefault_ShoriModeで判定すること
'*  更新履歴    : Rev 16.9.6   No.16_028 スマホ一発発注　他 新規作成 by 吉村
'*              : Rev 16.11.2  共通関数の引数変更対応 by 吉村
'************************************************************************
%>
<div class="divImageBox">
    <%'【左側】%>
    <img class="img_left img_button CommandButton" name="imgCmdSearch" alt="検索実行" title="検索実行"
     src="<% cwStr(G_CON_IMG_CMD_SEARCHEXECUTE) %>">
    <img class="img_left img_button CommandButton" name="imgCmdGotoShiiresakiGroupMaster" alt="仕入先グループマスタ" title="仕入先グループマスタ"
     src="<% cwStr(G_CON_IMG_CMD_GOTO_SHIIRESAKI_GROUP_MASTER) %>">
    <%'【右側】%>
    <%
    Call csCommonCommandButton(apSpec.strTitleBrowser, Trim(Cstr(Request("hidStartMode"))), apSpec.lngSystemPortalId)
    %>
    <img class="img_right img_button CommandButton" name="imgCmdOrderConditionSetting" alt="発注条件設定" title="発注条件設定"
     src="<% cwStr(G_CON_IMG_CMD_ORDER_CONDITION_SETTING) %>">
    <img class="img_right img_button CommandButton" name="imgCmdOrderInput" id="imgCmdOrderInput" alt="発注入力" title="発注入力"
     src="<% cwStr(G_CON_IMG_CMD_ORDER_INPUT) %>">
</div>
<%
End Sub

Sub asCreateHtml_Title()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Title()
'*  機能概要    : タイトル部のHTML作成処理
'*  引数        : 無し
'*  備考        : apintDefault_ShoriModeで判定すること
'*  更新履歴    : Rev 16.9.6   No.16_028 スマホ一発発注　他 新規作成 by 吉村
'************************************************************************
Dim xblnButtonFlag   '検索条件表示切替ボタンの有無'
Dim xstrTableWidth   'タイトルの幅（検索領域+5pxくらい）
    xblnButtonFlag = False
    xstrTableWidth = "90%"
    Select Case apintDefault_ShoriMode
    Case P_CON_SHORI_MODE_MEISAI
        xblnButtonFlag = (apintDefault_ErrCd = G_CON_RESULT_CODE_SUCCESSFUL)
        xstrTableWidth = "928px"
        
        '※処理モードが増えた場合はCase句を増やしてください
        '※処理モードが減った場合はCase句を減らしてください
        '※処理モードが１つでも、Select判定は残してください
    End Select
%>
<div class="divTitleBox1">
    <div class="divTitleBox2">
        <% If xblnButtonFlag Then %>
        <table width="<% cwStr(xstrTableWidth) %>">
        <tr>
            <td>
                <div class="divTitleBox3"><% Call csWriteTitle2(apstrTitle, apstrSubTitle, apblnConst_DebugMode) %></div>
            </td>
            <td align="right" class="titleHacchubi">
                発注日：<span style="color:red" ><%=afFormatDateNengappiYoubi(CDate(apstrHachubi))%></span>
            </td>
            <td align="right">
                <img src="<% = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TH %>" id="idSearchLayer" name="imgSearchLayer" alt="検索条件を閉じる" title="検索条件を閉じる"
                 style="cursor:pointer;" class="<% cwStr(cfIIf(cfEqDeviceType(G_CON_DEVICE_SMARTPHONE), "img_kensaku_button", "img_button")) %> img_right"
                 onclick="asChangeKensakuDisplay();">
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
'*  更新履歴    : Rev 16.9.6   No.16_028 スマホ一発発注　他 新規作成 by 吉村
'************************************************************************
    Select Case apintDefault_ShoriMode
    Case P_CON_SHORI_MODE_MEISAI
        apstrTitle = "発注状況一覧"
        apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO, apstrLogName, apblnConst_DebugMode)
        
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
'*  更新履歴    : Rev 16.9.6   No.16_028 スマホ一発発注　他 新規作成 by 吉村
'************************************************************************
    '処理モードによって行う処理を制御
    Select Case apintDefault_ShoriMode
    Case P_CON_SHORI_MODE_MEISAI
        '明細検索・表示画面の表示前処理を実行
        Call asInitialize_Meisai()
        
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
'*  更新履歴    : Rev 16.9.6   No.16_028 スマホ一発発注　他 新規作成 by 吉村
'************************************************************************
    '処理モードによって行う処理を制御
    Select Case apintDefault_ShoriMode
    Case P_CON_SHORI_MODE_MEISAI
        '明細検索・表示画面の表示前処理を実行
        Call asCreateHtml_Meisai()
        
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
'*  更新履歴    : Rev 16.9.6   No.16_028 スマホ一発発注　他 新規作成 by 吉村
'************************************************************************
    '処理モードによって行う処理を制御
    Select Case apintDefault_ShoriMode
    Case P_CON_SHORI_MODE_MEISAI
        '明細検索・表示画面の表示前処理を実行
        Call asCreateJavascriptHtml_Meisai()
        
        '※処理モードが増えた場合はCase句を増やしてください
        '※処理モードが減った場合はCase句を減らしてください
        '※処理モードが１つでも、Select判定は残してください
    End Select
    
End Sub
%>
