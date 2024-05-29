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
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'*              : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198） by 村山
'************************************************************************

Sub asCreateHtml_Command()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Command()
'*  機能概要    : コマンド部のHTML作成処理
'*  引数        : 無し
'*  備考        : 必要があればaplngDefault_ShoriModeで判定すること
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'*              : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198） by 村山
'************************************************************************
%>
<div class="divImageBox divImageBox_ta">
    <%'【左側】%>
    <img class="img_left img_button CommandButton" name="imgCmdSearch" alt="検索実行" title="検索実行"
     src="<% cwStr(G_CON_IMG_CMD_SEARCHEXECUTE) %>">
    <img class="img_left img_button" id="imgBtnBaseSetting" name="imgCmdSetting" alt="基本設定" title="基本設定"
     src="<% cwStr(G_CON_IMG_CMD_CONF_BASE) %>">
    <%'【右側】%>
    <%
    Call csCommonCommandButtonBySpecificInfo(Trim(Request("hidStartMode")), apSpec)
    %>
    <form name="frmSeikyusho" action="../../tu/tur050/default.asp" method="POST" target="_self" onsubmit="return false">
        <img class="img_right img_button" id="imgSeikyusho" name="imgCmdSeikyusho" alt="請求書" title="請求書"
         src="<% cwStr(G_CON_IMG_CMD_SEIKYUSHO) %>">
	    <%'セッションチェック用hidden項目%>
	    <%Call csSessionCheck_hiddenHtml()%>
        <input type="hidden" name="hidMenuPhase" value="2" >
    </form>

    <form name="frmMeisaisho" action="../../tj_order/tjr080/default.asp" method="POST" target="_self" onsubmit="return false">
        <img class="img_right img_button" id="imgNohinMeisaisho" name="imgCmdNohinMeisaisho" alt="納品明細書" title="納品明細書"
         src="<% cwStr(G_CON_IMG_CMD_NOHIN_MEISAISHO) %>">
	    <%'セッションチェック用hidden項目%>
	    <%Call csSessionCheck_hiddenHtml()%>
    </form>

    <% If apblnExistJishaKanriCodeUseKbn Then %>
        <img class="img_right img_butto" id="imgCmdJishaKanriCodeDownload" alt="自社管理コードダウンロード" title="自社管理コードダウンロード"
            src="<% cwStr(G_CON_IMG_CMD_JISHA_KANRI_CODE_DOWNLOAD) %>">
        <img class="img_right img_butto" id="imgCmdJishaKanriCodeUpload" alt="自社管理コードアップロード" title="自社管理コードアップロード"
            src="<% cwStr(G_CON_IMG_CMD_JISHA_KANRI_CODE_UPLOAD) %>">
    <% End If %>

    <input type="hidden" id="hidJishaKanriRecordCount" value="<% = apintJishaKanriCodeRecordCount %>" />
    </form>
</div>
<%
End Sub

Sub asCreateHtml_Title()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Title()
'*  機能概要    : タイトル部のHTML作成処理
'*  引数        : 無し
'*  備考        : aplngDefault_ShoriModeで判定すること
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
Dim xblnButtonFlag   '検索条件表示切替ボタンの有無'
Dim xstrTableWidth   'タイトルの幅（検索領域+5pxくらい）
    xblnButtonFlag = False
    xstrTableWidth = "90%"
    Select Case aplngDefault_ShoriMode
    Case P_CON_SHORI_MODE_KENSAKU
        xblnButtonFlag = (aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL)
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
            <td>
                <div class="divTitleBox3"><% Call csWriteTitle3(apstrTitle, apstrSubTitle, agblnDebugMode) %></div>
            </td>
            <td align="right">
                <img src="<% cwStr(P_CON_IMG_BTN_CLOSE_SEARCH_LAYER) %>" id="imgBtnSearchLayer" name="imgBtnSearchLayer"
                 class="img_button img_right" alt="検索条件を閉じる" title="検索条件を閉じる">
            </td>
        </tr>
        </table>
        <% Else %>
        <div class="divTitleBox3"><% Call csWriteTitle3(apstrTitle, apstrSubTitle, agblnDebugMode) %></div>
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
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Select Case aplngDefault_ShoriMode
    Case P_CON_SHORI_MODE_KENSAKU
        apstrTitle = apSpec.strTitleBrowser '※ブラウザタイトルと別にする場合は直接記述 （例:"ぷろとたいぷ"）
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
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'*              : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198） by 村山
'************************************************************************
    '処理モードによって行う処理を制御
    Select Case aplngDefault_ShoriMode
    Case P_CON_SHORI_MODE_KENSAKU
        '明細検索・表示画面の表示前処理を実行
        Call asInitialize_Kensaku()
    Case P_CON_SHORI_MODE_CSV_DOWNLOAD
        Call asExecute_DownloadData()
        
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
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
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
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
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
