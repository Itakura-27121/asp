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
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************

Sub asCreateHtml_Command()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Command()
'*  機能概要    : コマンド部のHTML作成処理
'*  引数        : 無し
'*  備考        : 必要があればaplngDefault_ShoriModeで判定すること
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
<div class="divImageBox divImageBox_ta">
    <%'【左側】%>
    <%'【右側】%>
    <%
    Call csCommonCommandButtonBySpecificInfo(Trim(Request("hidStartMode")), apSpec)
    %>
    <img class="img_right img_button CommandButton" id="imgCmdUpdate" name="imgCmdUpdate" alt="更新" title="更新"
     src="<% cwStr(G_CON_IMG_CMD_UPDATE) %>">
    <img class="img_right img_button CommandButton" id="imgCmdPreviewTenpo" name="imgCmdPreviewTenpo" alt="設定したイメージを確認(店舗用)" title="設定したイメージを確認(店舗用)"
     src="<% cwStr(G_CON_IMG_CMD_PREVIEW_SETTING_IMAGE_TENPO) %>">
    <img class="img_right img_button CommandButton" id="imgCmdPreviewHonbu" name="imgCmdPreviewHonbu" alt="設定したイメージを確認(本部用)" title="設定したイメージを確認(本部用)"
     src="<% cwStr(G_CON_IMG_CMD_PREVIEW_SETTING_IMAGE_HONBU) %>">
    <img class="img_right img_button CommandButton" id="imgCmdBackToList" name="imgCmdBackToList" alt="一覧表示へ戻る" title="一覧表示へ戻る"
     src="<% cwStr(G_CON_IMG_CMD_BACK_TO_LIST) %>">
</div>
<%
End Sub

Sub asCreateHtml_Title()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Title()
'*  機能概要    : タイトル部のHTML作成処理
'*  引数        : 無し
'*  備考        : aplngDefault_ShoriModeで判定すること
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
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
<div class="divTitleBox1 divTitleBox1_ta">
    <div class="divTitleBox2 divTitleBox2_ta">
        <div class="divTitleBox3"><% Call csWriteTitle3(apstrTitle, apstrSubTitle, agblnDebugMode) %></div>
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
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Select Case aplngDefault_ShoriMode
    Case P_CON_SHORI_MODE_KENSAKU
        apstrTitle = "調理工程表レイアウト登録"
        apstrSubTitle = ""
        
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
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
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
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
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
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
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
