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
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************

Sub asCreateHtml_Command()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Command()
'*  機能概要    : コマンド部のHTML作成処理
'*  引数        : 無し
'*  備考        : 必要があればaplngDefault_ShoriModeで判定すること
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************
%>
<div class="divImageBox">
    <%'【左側】%>
	<img class="img_left img_button CommandButton" name="imgCmdPattern"		alt="パターン設定"		title="パターン設定"	src="<% = G_CON_IMG_CMD_PATTERN_CONFIG %>">
	<img class="img_left img_button CommandButton" name="imgCmdConvert"		alt="変換表設定"		title="変換表設定"	    src="<% = G_CON_IMG_CMD_CONVERT_CONFIG %>">	
    <%'【右側】%>
    <%
    Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), aplngConst_SystemPortalId)
    %>
    <img class="img_right img_button CommandButton" name="imgCmdFileLayoutDownload" alt="ファイルレイアウトダウンロード" title='ファイルレイアウトダウンロード' src="<% = G_CON_IMG_CMD_FILEDOWNLOAD %>">
	<img class="img_right img_button CommandButton" name="imgCmdUploadHistory"	alt="アップロード履歴"	title="アップロード履歴"	src="<%= G_CON_IMG_CMD_UPLOAD_HISTORY %>">
	<img class="img_right img_button CommandButton" name="imgCmdUpload"			alt="アップロード"		title="アップロード"		src="<%= G_CON_IMG_CMD_UPLOAD %>">
    <img class="img_right img_button CommandButton" name="imgCmdDelete"			alt="削除"		        title="削除"		        src="<%= G_CON_IMG_CMD_DELETE %>">
    <img class="img_right img_button CommandButton" name="imgCmdUpdate"			alt="更新"		        title="更新"		        src="<%= G_CON_IMG_CMD_UPDATE %>">
</div>
<%
End Sub

Sub asCreateHtml_Title()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Title()
'*  機能概要    : タイトル部のHTML作成処理
'*  引数        : 無し
'*  備考        : aplngDefault_ShoriModeで判定すること
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************
Dim xblnButtonFlag   '検索条件表示切替ボタンの有無'
Dim xstrTableWidth   'タイトルの幅（検索領域+5pxくらい）
    xblnButtonFlag = False
    xstrTableWidth = "90%"
    Select Case aplngDefault_ShoriMode
    Case P_CON_SHORI_MODE_KENSAKU, P_CON_SHORI_MODE_PATTERN, P_CON_SHORI_MODE_CONVERT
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
            <!--
            <td align="right">
                <img src="<% cwStr(G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TN) %>" id="imgBtnSearchLayer" name="imgBtnSearchLayer"
                 class="img_button img_right" alt="出力条件変更" title="出力条件変更">
            </td>
            -->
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
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************
    Select Case aplngDefault_ShoriMode
    Case P_CON_SHORI_MODE_KENSAKU   
        apstrTitle = P_CON_TITLE_BROWSER
        apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_BROWSER, agstrLogName, agblnDebugMode)
    Case P_CON_SHORI_MODE_PATTERN
        apstrTitle = P_CON_TITLE_PATTERN
        apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_PATTERN, agstrLogName, agblnDebugMode)
    Case P_CON_SHORI_MODE_CONVERT
        apstrTitle = P_CON_TITLE_CONVERT
        apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_CONVERT, agstrLogName, agblnDebugMode)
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
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************
    '処理モードによって行う処理を制御
    Select Case aplngDefault_ShoriMode
    Case P_CON_SHORI_MODE_KENSAKU
        '明細検索・表示画面の表示前処理を実行
        Call asInitialize_Kensaku()
    Case P_CON_SHORI_MODE_PATTERN
        'パターン設定画面の表示前処理を実行
        Call asInitialize_Pattern()        
    Case P_CON_SHORI_MODE_CONVERT
        '変換表設定画面の表示前処理を実行
        Call asInitialize_Convert()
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
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************
    '処理モードによって行う処理を制御
    Select Case aplngDefault_ShoriMode
    Case P_CON_SHORI_MODE_KENSAKU
        '明細検索・表示画面の表示前処理を実行
        Call asCreateHtml_Kensaku()
    Case P_CON_SHORI_MODE_PATTERN
        'パターン設定画面の表示前処理を実行
        Call asCreateHtml_Pattern()
    Case P_CON_SHORI_MODE_CONVERT
        '変換表設定画面の表示前処理を実行
        Call asCreateHtml_Convert()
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
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************
    '処理モードによって行う処理を制御
    Call asCreateJavascriptHtml_Common()
    Select Case aplngDefault_ShoriMode
    Case P_CON_SHORI_MODE_KENSAKU
        '明細検索・表示画面の表示前処理を実行
        Call asCreateJavascriptHtml_Kensaku()
    Case P_CON_SHORI_MODE_PATTERN
        'パターン設定画面の表示前処理を実行
        Call asCreateJavascriptHtml_Pattern() 
    Case P_CON_SHORI_MODE_CONVERT
        '変換表設定画面の表示前処理を実行
        Call asCreateJavascriptHtml_Convert()
        '※処理モードが増えた場合はCase句を増やしてください
        '※処理モードが減った場合はCase句を減らしてください
        '※処理モードが１つでも、Select判定は残してください
    End Select

    
End Sub
%>
