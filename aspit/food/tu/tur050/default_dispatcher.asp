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
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'*              : Rev 17.3.28  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'*              : Rev 24.11.15 V2A9-1056 売掛照合と買掛照合のPHP化対応（s-1333） by 鈴木
'************************************************************************

Sub asCreateHtml_Command()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Command()
'*  機能概要    : コマンド部のHTML作成処理
'*  引数        : 無し
'*  備考        : 必要があればaplngDefault_ShoriModeで判定すること
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'*              : Rev 17.3.28  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'*              : Rev 24.11.15 V2A9-1056 売掛照合と買掛照合のPHP化対応（s-1333） by 鈴木
'************************************************************************
%>
<div class="divImageBox">
    <%'【左側】%>
    <img class="img_left img_button CommandButton" name="imgCmdSearch" alt="検索実行" title="検索実行"
     src="<% cwStr(G_CON_IMG_CMD_SEARCHEXECUTE) %>">
    <img class="img_left img_button CommandButton" name="imgCmdRireki" alt="出力履歴" title="出力履歴"
     src="<% cwStr(G_CON_IMG_CMD_OUTPUT_EXECUTEHISTORY) %>">

    <%'【右側】%>
    <%
    Call csCommonCommandButton(apstrTitle, Trim(Cstr(Request("hidStartMode"))), aplngConst_SystemPortalId)
    %>
    <%If (aplngMenuPhase = P_CON_MENU_URIKAKE) Then%>
        <img class="img_right img_button" id="imgPdfBase" alt="帳票設定" title="帳票設定"
         src="<% cwStr(G_CON_IMG_CMD_PDF) %>">

    <%End If%>

    <%If cfEqDeviceType(G_CON_DEVICE_PC) Or cfEqDeviceType(G_CON_DEVICE_TABLET) Then%>
        <img class="img_right img_button CommandButton" name="imgCmdUrikake" alt="売掛照合" title="売掛照合"
         src="<% cwStr(G_CON_IMG_CMD_GOTO_URIKAKESHOGO) %>">
        <%If (aplngMenuPhase = P_CON_MENU_SEIKYUSHO) Then%>
            <img class="img_right img_button CommandButton" name="imgCmdTorihikiSettingMaster" alt="取引設定マスタ" title="取引設定マスタ"
             src="<% cwStr(G_CON_IMG_CMD_GOTO_TORIHIKI_SETTING_MASTER) %>">
        <%End If %>
    <%End If%>

</div>
<%
End Sub

Sub asCreateHtml_Title()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Title()
'*  機能概要    : タイトル部のHTML作成処理
'*  引数        : 無し
'*  備考        : aplngDefault_ShoriModeで判定すること
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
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
<div class="divTitleBox1">
    <div class="divTitleBox2">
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
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'************************************************************************
    aplngMenuPhase = Clng(Request("hidMenuPhase"))

    Select Case aplngDefault_ShoriMode
    Case P_CON_SHORI_MODE_KENSAKU
        If aplngMenuPhase = P_CON_MENU_URIKAKE Then
            apstrTitle = "売掛元帳"
            apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO_URIKAKE, agstrLogName, agblnDebugMode)
        Else
            apstrTitle = "請求書"
            apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO_SEIKYUSHO, agstrLogName, agblnDebugMode)
        End If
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
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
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
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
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
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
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
