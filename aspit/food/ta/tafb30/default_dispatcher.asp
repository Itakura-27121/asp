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
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'*              : Rev 19.1.9  No.18_057  Be BLOOM様開発案件(s-900) by 松尾み
'************************************************************************

Sub asCreateHtml_Command()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Command()
'*  機能概要    : コマンド部のHTML作成処理
'*  引数        : 無し
'*  備考        : 必要があればapintDefault_ShoriModeで判定すること
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'*              : Rev 19.1.9  No.18_057  Be BLOOM様開発案件(s-900) by 松尾み
'************************************************************************
%>
<div class="divImageBox">
    <%'【左側】%>
    <img class="img_left img_button CommandButton" name="imgCmdSearch" alt="検索実行" title="検索実行"
     src="<% cwStr(G_CON_IMG_CMD_SEARCHEXECUTE) %>">
    <%'【右側】%>
    <%
    Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
    %>
    <img class="img_right img_button CommandButton" name="imgCmdUpdate" alt="更新" title="更新"
     src="<% cwStr(G_CON_IMG_CMD_UPDATE) %>">
   <%'更新%>
    <img class="img_right img_button CommandButton" name="imgCmdKaitoshaShitei" id="imgCmdKaitoshaShitei" alt="回答者指定" title="回答者指定"
     src="<% cwStr(P_CON_IMG_CMD_DESIGNATE_ANSWERER) %>">
  <%'戻る(売上入力)
	Call csBackCommandButton("frmDispTransition_UriageInput",apintMoveCount)%>
  <% If Trim(Cstr(Request("hidStartMode"))) <> "2" Then %>
    <%'売上時間別入力%>
      <img class="img_right img_button CommandButton" name="imgCmdTimeUriage" alt="売上時間別入力" title="売上時間別入力"
       src="<% cwStr(G_CON_IMG_CMD_URIAGETIME_INPUT) %>">
    <%'売上メニュー別入力%>
      <img class="img_right img_button CommandButton" name="imgCmdMenuUriage" alt="売上メニュー別入力" title="売上メニュー別入力"
       src="<% cwStr(G_CON_IMG_CMD_URIAGEMENU_INPUT) %>">
  <% End If %>
</div>
<%
End Sub

Sub asCreateHtml_Title()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Title()
'*  機能概要    : タイトル部のHTML作成処理
'*  引数        : 無し
'*  備考        : apintDefault_ShoriModeで判定すること
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
Dim xblnButtonFlag   '検索条件表示切替ボタンの有無'
Dim xstrTableWidth   'タイトルの幅（検索領域+5pxくらい）
    xblnButtonFlag = False
    xstrTableWidth = "90%"
    Select Case apintDefault_ShoriMode
    Case P_CON_SHORI_MODE_KENSAKU
        xblnButtonFlag = (apintErrorCode = G_CON_RESULT_CODE_SUCCESSFUL)
        xstrTableWidth = "465px"
        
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
            <td align="right">
            <%If apintMoveCount > "0" Or Left(Trim(apstrMoveFrom),5) = "tafb4" Then
            '画面遷移時%>
                <img src="<% cwStr(P_CON_IMG_BTN_OPEN_SEARCH_LAYER) %>" id="imgBtnSearchLayer" name="imgBtnSearchLayer"
                 class="img_button img_right" alt="検索条件を開く" title="検索条件を開く">
            <%Else%>
                <img src="<% cwStr(P_CON_IMG_BTN_CLOSE_SEARCH_LAYER) %>" id="imgBtnSearchLayer" name="imgBtnSearchLayer"
                 class="img_button img_right" alt="検索条件を閉じる" title="検索条件を閉じる">
            <%End If%>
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
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Select Case apintDefault_ShoriMode
    Case P_CON_SHORI_MODE_KENSAKU
        apstrTitle = "営業コメント入力"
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
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    '処理モードによって行う処理を制御
    Select Case apintDefault_ShoriMode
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
'*  備考        : apintDefault_ShoriModeで判定すること
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    '処理モードによって行う処理を制御
    Select Case apintDefault_ShoriMode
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
'*  備考        : apintDefault_ShoriModeで判定すること
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    '処理モードによって行う処理を制御
    Select Case apintDefault_ShoriMode
    Case P_CON_SHORI_MODE_KENSAKU
        '明細検索・表示画面の表示前処理を実行
        Call asCreateJavascriptHtml_Kensaku()
        
        '※処理モードが増えた場合はCase句を増やしてください
        '※処理モードが減った場合はCase句を減らしてください
        '※処理モードが１つでも、Select判定は残してください
    End Select
    
End Sub
%>
