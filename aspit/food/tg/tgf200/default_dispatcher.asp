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
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'************************************************************************

Sub asCreateHtml_Command()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Command()
'*  機能概要    : コマンド部のHTML作成処理
'*  引数        : 無し
'*  備考        : 必要があればapintDefault_ShoriModeで判定すること
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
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
</div>
<%
End Sub

Sub asCreateHtml_Title()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Title()
'*  機能概要    : タイトル部のHTML作成処理
'*  引数        : 無し
'*  備考        : apintDefault_ShoriModeで判定すること
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'************************************************************************
Dim xblnButtonFlag   '検索条件表示切替ボタンの有無'
Dim xstrTableWidth   'タイトルの幅（検索領域+5pxくらい）
    xblnButtonFlag = False
    xstrTableWidth = "90%"
    Select Case apintDefault_ShoriMode
    Case P_CON_SHORI_MODE_KENSAKU
        xblnButtonFlag = (apintErrorCode = G_CON_RESULT_CODE_SUCCESSFUL)
        xstrTableWidth = "805px"
        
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

Sub asCreateHtml_HeaderLeft()
'************************************************************************
'*  関数名      : Sub asCreateHtml_HeaderLeft()
'*  機能概要    : ヘッダ部左側（タブレット・スマートフォン用）のHTML作成処理
'*  引数        : 無し
'*  備考        : 主にナビゲーション情報。
'*              : 必要があればapintDefault_ShoriModeで判定すること
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'************************************************************************
%>
<table>
<tr>
    <td>
        <div class="divArrowBtn" id="divArrowBtnTop">
            <canvas class="canvasArrowBtn" id="canvasArrowBtnTop"></canvas>
            <span class="arrowBtn">トップ</span>
        </div>
    </td>
    <td>
        <div class="divArrowBtn" id="divArrowBtnMenu">
            <canvas class="canvasArrowBtn" id="canvasArrowBtnMenu"></canvas>
            <span class="arrowBtn">メニュー</span>
        </div>
    </td>
    <td>
        <div class="divArrowBtn nodisp" id="divArrowBtnBack">
            <canvas class="canvasArrowBtn" id="canvasArrowBtnBack"></canvas>
            <span class="arrowBtn">戻　る</span>
        </div>
    </td>
</tr>
</table>
<form name="frmTop" action="<% cwStr(Application("Food_To_Portal")) %>" method="POST" onsubmit="return false">
</form>
<form name="frmMenu" action="../../../food/menu/default.asp?hidMenuType=<% cwStr(apstrWkComType) %>" method="POST" onsubmit="return false">
</form>
<%
End Sub

Sub asCreateHtml_HeaderRight()
'************************************************************************
'*  関数名      : Sub asCreateHtml_HeaderRight()
'*  機能概要    : ヘッダ部右側（タブレット・スマートフォン用）のHTML作成処理
'*  引数        : 無し
'*  備考        : 主にコマンド。
'*              : 必要があればapintDefault_ShoriModeで判定すること
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'************************************************************************
%>
<table id="idUpdate" class="tblSubmitBtn nodisp">
<tr>
    <td nowrap align="center">更　新</td>
</tr>
</table>
<%
End Sub


Sub asInitTitle_ByShoriMode()
'************************************************************************
'*  関数名      : Sub asInitTitle_ByShoriMode()
'*  機能概要    : タイトル変数の初期化処理
'*  引数        : 無し
'*  備考        : apintDefault_ShoriModeで判定すること
'*              : cfGetSubTitleはＤＢアクセスしていることに注意
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'************************************************************************
    Select Case apintDefault_ShoriMode
    Case P_CON_SHORI_MODE_KENSAKU
        apstrTitle = "棚卸入力"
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
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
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
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'************************************************************************
    If cfEqDeviceType(G_CON_DEVICE_PC) Then
        'PCの場合
        Select Case apintDefault_ShoriMode
        Case P_CON_SHORI_MODE_KENSAKU
            '明細検索・表示画面の表示前処理を実行
            Call asCreateHtml_Kensaku_pc()
            
            '※処理モードが増えた場合はCase句を増やしてください
            '※処理モードが減った場合はCase句を減らしてください
            '※処理モードが１つでも、Select判定は残してください
        End Select
    End If
    If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
        'スマートフォンの場合
        'PCの場合
        Select Case apintDefault_ShoriMode
        Case P_CON_SHORI_MODE_KENSAKU
            '明細検索・表示画面の表示前処理を実行
            Call asCreateHtml_Kensaku_smartp()
            
            '※処理モードが増えた場合はCase句を増やしてください
            '※処理モードが減った場合はCase句を減らしてください
            '※処理モードが１つでも、Select判定は残してください
        End Select
    End If
    If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
        'タブレットの場合
        'PCの場合
        Select Case apintDefault_ShoriMode
        Case P_CON_SHORI_MODE_KENSAKU
            '明細検索・表示画面の表示前処理を実行
            Call asCreateHtml_Kensaku_tablet()
            
            '※処理モードが増えた場合はCase句を増やしてください
            '※処理モードが減った場合はCase句を減らしてください
            '※処理モードが１つでも、Select判定は残してください
        End Select
    End If
    
End Sub


Sub asCreateJavascriptHtml_ByShoriMode()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_ByShoriMode()
'*  機能概要    : JavaScript定義処理の呼出
'*  引数        : 無し
'*  備考        : apintDefault_ShoriModeで判定すること
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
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
