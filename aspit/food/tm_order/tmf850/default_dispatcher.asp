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
'*  更新履歴    : Rev 15.02.20 新規作成 by 田中
'************************************************************************

Sub asCreateHtml_Command()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Command()
'*  機能概要    : コマンド部のHTML作成処理
'*  引数        : 無し
'*  備考        : 必要があればapintDefault_ShoriModeで判定すること
'*  更新履歴    : Rev 15.02.20 新規作成 by 田中
'************************************************************************
%>
<div class="divImageBox divImageBox_ta">
    <%'【左側】%>
    <img class="img_left img_button CommandButton" name="imgCmdDisplay" alt="再表示" title="再表示"
     src="<% cwStr(G_CON_IMG_CMD_RELOAD) %>">
    <%'【右側】%>
    <%
    Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
    %>
    <img class="img_right img_button CommandButton" name="imgCmdUpdate" alt="更新" title="更新"
     src="<% cwStr(G_CON_IMG_CMD_UPDATE) %>">
</div>
<%
End Sub

Sub asCreateHtml_Title()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Title()
'*  機能概要    : タイトル部のHTML作成処理
'*  引数        : 無し
'*  備考        : apintDefault_ShoriModeで判定すること
'*  更新履歴    : Rev 15.02.20 新規作成 by 田中
'************************************************************************
Dim xblnButtonFlag   '検索条件表示切替ボタンの有無'
Dim xstrTableWidth   'タイトルの幅（検索領域+5pxくらい）
    xblnButtonFlag = False
    xstrTableWidth = "90%"
    Select Case apintDefault_ShoriMode
    Case P_CON_SHORI_MODE_ZAIKO
        xblnButtonFlag = (apintErrorCode = G_CON_RESULT_CODE_SUCCESSFUL)
        xstrTableWidth = "655px"
    End Select
%>
<div class="divTitleBox1 divTitleBox1_ta">
    <div class="divTitleBox2 divTitleBox2_ta">
        <% If xblnButtonFlag Then %>
        <table width="<% cwStr(xstrTableWidth) %>">
        <tr>
            <td>
                <div class="divTitleBox3"><% Call csWriteTitle2(apstrTitle, apstrSubTitle, apblnConst_DebugMode) %></div>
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
'*  更新履歴    : Rev 15.02.20 新規作成 by 田中
'************************************************************************
    Select Case apintDefault_ShoriMode
    Case P_CON_SHORI_MODE_ZAIKO
        apstrTitle = "在庫基本マスタ"
        apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO, apstrLogName, apblnConst_DebugMode)
    End Select
End Sub


Sub asInitialize_ByShoriMode()
'************************************************************************
'*  関数名      : Sub asInitialize_ByShoriMode()
'*  機能概要    : 画面初期処理の呼出
'*  引数        : 無し
'*  備考        : apintDefault_ShoriModeで判定すること
'*  更新履歴    : Rev 15.02.20 新規作成 by 田中
'************************************************************************
    '処理モードによって行う処理を制御
    Select Case apintDefault_ShoriMode
    Case P_CON_SHORI_MODE_ZAIKO
        '明細検索・表示画面の表示前処理を実行
        Call asInitialize_Zaiko()
    End Select
    
End Sub


Sub asCreateHtml_ByShoriMode()
'************************************************************************
'*  関数名      : Sub asCreateHtml_ByShoriMode()
'*  機能概要    : HTML作成処理の呼出
'*  引数        : 無し
'*  備考        : apintDefault_ShoriModeで判定すること
'*  更新履歴    : Rev 15.02.20 新規作成 by 田中
'************************************************************************
    '処理モードによって行う処理を制御
    Select Case apintDefault_ShoriMode
    Case P_CON_SHORI_MODE_ZAIKO
        '明細検索・表示画面の表示前処理を実行
        Call asCreateHtml_Zaiko()
    End Select
    
End Sub


Sub asCreateJavascriptHtml_ByShoriMode()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_ByShoriMode()
'*  機能概要    : JavaScript定義処理の呼出
'*  引数        : 無し
'*  備考        : apintDefault_ShoriModeで判定すること
'*  更新履歴    : Rev 15.02.20 新規作成 by 田中
'************************************************************************
    '処理モードによって行う処理を制御
    Select Case apintDefault_ShoriMode
    Case P_CON_SHORI_MODE_ZAIKO
        '明細検索・表示画面の表示前処理を実行
        Call asCreateJavascriptHtml_Zaiko()
    End Select
    
End Sub
%>
