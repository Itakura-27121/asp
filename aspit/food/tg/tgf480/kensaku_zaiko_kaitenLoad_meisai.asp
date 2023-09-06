<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->          <% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"--> <% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql_shokuzai.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->   <% 'マルチデバイス対応 %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tgf480/const.asp"-->
<!--#INCLUDE FILE="../tgf480/default_dim.asp"-->
<!--#INCLUDE FILE="../tgf480/default_vbsfunction.asp"-->
<!--#INCLUDE FILE="../tgf480/default_vbs.asp"-->
<!--#INCLUDE FILE="../tgf480/kensaku_zaiko_kaiten_vbs.asp"-->
<!--#INCLUDE FILE="../tgf480/vbs_vbscript_zaikoshokai.asp"-->

<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_meisai.asp
'*  機能概要    : 「在庫回転期間」検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Call csCollectOperationLog("検索実行(在庫回転期間)")
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Response.End
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName                = apRequestDataMap.GetStr("strLogName")
    apintFcMode                 = apRequestDataMap.GetInt("intFcMode", 0)
    apstrSelKigyoName           = apRequestDataMap.GetStr("selKigyoName")
    aplngSelKigyoCd             = apRequestDataMap.GetLng("idKigyoSelector",0)
    apintKijunTenpo             = apRequestDataMap.GetInt("idTenpoSelector",0)
    apintKijunBumon             = apRequestDataMap.GetInt("idBumonSelector",0)
    apstrKijunTenpoName         = apRequestDataMap.GetStr("hidSelTenpoName")
    apstrKijunBumonName         = apRequestDataMap.GetStr("hidSelBumonName")
    apstrShokuzaiCodeFrom       = apRequestDataMap.GetStr("strShokuzaiCodeFrom")
    apstrShokuzaiCodeTo         = apRequestDataMap.GetStr("strShokuzaiCodeTo")
    apstrShokuzaiCode           = Replace(apRequestDataMap.GetStr("strShokuzaiCode"),vbLf,",")
    apintShokuzaiCodeMethod     = apRequestDataMap.GetInt("intShokuzaiCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
    apstrShokuzaiName           = apRequestDataMap.GetStr("strShokuzaiName")
    apdateKijun                 = apRequestDataMap.GetStr("hidKijunDate")
    apstrKijunGatsudoFirstDate  = apRequestDataMap.GetStr("hidKijunFrom")
    apintTargetDateKbn          = apRequestDataMap.GetInt("rdoDateMode", 1)
    apdateTargetDateFrom        = apRequestDataMap.GetStr("hidTargetDateFrom")
    apdateTargetDateTo          = apRequestDataMap.GetStr("hidTargetDateTo")
    apintExistsKijunDataFlg     = apRequestDataMap.GetInt("intExistsKijunDataFlg", 0)
    
    apstrSelShokuzaiBunrui      = apRequestDataMap.GetStrNullToDefault("idDaiChuBunruiSelector","0")
    apintDisplayCount           = apRequestDataMap.GetInt("intDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    apblnIsError                = apRequestDataMap.GetBool("blnIsError")
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    apstrExeKickDateTime        = apRequestDataMap.GetStr("strExeKickDateTime")
    apintCurrentPage            = apRequestDataMap.GetInt("intCurrentPage", 1)
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    apstrZaikoKanriKikanFrom    = apRequestDataMap.GetStr("hidZaikoKanriKikanFrom")
    apstrZaikoKanriKikanTo      = apRequestDataMap.GetStr("hidZaikoKanriKikanTo")
    apintHanseihinKbn           = apRequestDataMap.GetInt("rdoHanSeihinKubun", P_CON_HANSEIHIN_KBN_ALL)
    apstrShimeNengetsu          = apRequestDataMap.GetStr("hidZaikoShimeNengetsu")
    apstrTargetTenpoBumonList   = apRequestDataMap.GetStr("strTenpoBumonList")
    apintChkSaveTenpoBumon      = apRequestDataMap.GetInt("chkSaveKanrenTenpoBumon", 0)
    apintKeihiKamokuKbn         = apRequestDataMap.GetInt("hidKeihiKamokuKbn", 0)
    apintChkKetaFlg             = apRequestDataMap.GetInt("chkKetaFlg", 0)
    If apRequestDataMap.GetInt("hidSenniFlg", 0) = 1 Then
        apintKijunTenpo = apRequestDataMap.GetInt("hidKijunTenpo",0)
        apintKijunBumon = apRequestDataMap.GetInt("hidKijunBumon",0)
    End If
    apintShoriMode              = P_CON_SHORI_MODE_ZAIKOKAITEN
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    apstrShimeMatsubi           = FormatDateTime(DateAdd("m", 1, apstrShimeNengetsu) - 1)
    apstrShimeNextNengetsu      = Left(FormatDateTime(DateAdd("m", 1, apstrShimeNengetsu)),7)
    
    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    Call asMain_MeisaiSearch()
    
    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_MeisaiSearch()
    Else
        Response.Clear()
        Call asCreateHtml_MeisaiSearch_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************

    If apblnIsError Then
        'エラー動作の確認
        apintResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If
    
    If apstrSourceId = "" Then
        '--------------------------------------------------------
        ' G_在庫照会対象店舗部門Fに登録
        '--------------------------------------------------------
        If apintChkSaveTenpoBumon = 1 Then
            If Not afInsertWork_TargetTenpoBumon() Then
                Exit Sub
            End If
        End If
        '--------------------------------------------------------
        ' ワークテーブル内のデータ事前削除
        '--------------------------------------------------------
        If Not afDeleteWork_MeisaiSearch() Then
            Exit Sub
        End If
        
        '--------------------------------------------------------
        ' 検索結果を全てワークテーブルに登録
        '--------------------------------------------------------
        If Not afInsertWork_MeisaiSearch() Then
            Exit Sub
        End If

    End If
    

    '--------------------------------------------------------
    ' 表示対象データの店舗部門情報を取得
    '--------------------------------------------------------
    If Not afGetWorkTenpoBumonInfo() Then
        Exit Sub
    End If

    '--------------------------------------------------------
    ' 表示対象データを取得
    '--------------------------------------------------------
    If Not afGetWorkDataList() Then
        Exit Sub
    End If
    If apstrSourceId = "" And aplngDataCount = 0 Then
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
    End If
    
End Sub

Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
    Dim xMaxPage            '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xIdx
    Dim xTargetDate         '対象日付（表示用）

    Dim xCurrentShokuzaiCd
    Dim xTemp
    xTargetDate = afFormatShiteiKikan(apintTargetDateKbn, apdateTargetDateFrom, apdateTargetDateTo)
    
    ' 総ページ数
    xMaxPage = (aplngDataCount + apintDisplayCount - 1) \ apintDisplayCount
    xVisibleBtnPrev = "hidden"
    xVisibleBtnNext = "hidden"
    If apintCurrentPage > 1 Then
        xVisibleBtnPrev = "visible"
    End If
    If aplngRecordCnt > 0 And apintCurrentPage < xMaxPage Then
        xVisibleBtnNext = "visible"
    End If

Response.Clear()
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>

<div id="divPageButtons">

    <div class="divKensakuJyoken" style="margin:5px; width:700px;">
        <table>
        <colgroup>
            <col width="80px">
            <col width="*">
            <col width="150px">
            <col width="80px">
            <col width="*">
            <col width="150px">
        </colgroup>
        <tr>
            <td nowrap>基準店舗</td>
            <td nowrap>：</td>
            <td nowrap><% cwStr(apstrKijunTenpoName) %></td>
            <td nowrap>基準部門</td>
            <td nowrap>：</td>
            <td nowrap><% cwStr(apstrKijunBumonName) %></td>
        </tr>
        <tr>
            <td nowrap>基準日</td>
            <td nowrap>：</td>
            <td nowrap><% cwStr(Left(apdateKijun,4) & "年" & Mid(apdateKijun,6,2) & "月" & Right(apdateKijun,2) & "日(" & Left(WeekDayName(WeekDay(apdateKijun)),1) & ")") %></td>
            <% If apintFcMode = G_CON_FC_MODE_SEE Then %>
            <td nowrap>企業名(R)</td>
            <td nowrap>：</td>
            <td nowrap><% cwStr(apstrSelKigyoName) %></td>
            <% ElseIf apintFcMode = G_CON_FC_MODE_SER Then %>
            <td nowrap>企業名(E)</td>
            <td nowrap>：</td>
            <td nowrap><% cwStr(apstrSelKigyoName) %></td>
            <% End If %>
        </tr>
        <tr>
            <td nowrap>指定期間</td>
            <td nowrap>：</td>
            <td nowrap><% cwStr(xTargetDate) %></td>
        </tr>
        </table>
    </div>

    <table>
    <tr>
        <td nowrap width="45px">
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV2) %>" id="imgPagePrev2_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る" title="先頭ページに戻る"
             onclick="asReDisplay_MeisaiSearch_ZaikoKaiten(this);" />
        </td>
        <td nowrap width="45px">
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV) %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る" title="前ページに戻る"
             onclick="asReDisplay_MeisaiSearch_ZaikoKaiten(this);" />
        </td>
        <td nowrap width="200px" class="cell_center">
            <select id="intCurrentPage" class="selNum4" onchange="asReDisplay_MeisaiSearch_ZaikoKaiten(this);">
            <% If aplngResultCnt > 0 Then %>
            <%  For xIdx = 1 To xMaxPage %>
                <option value="<% cwStr(xIdx) %>" <% = cfCompareToSelected(xIdx, apintCurrentPage) %>><% cwStr(xIdx) %></option>
            <%  Next %>
            <% Else %>
                <option value="0" selected>0</option>
            <% End If %>
            </select>
            /<% cwStr(xMaxPage) %>ページ
            （<% cwStr(aplngDataCount) %>件）
        </td>
        <td nowrap width="45px">
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT) %>" id="imgPageNext_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む" title="次ページに進む"
             onclick="asReDisplay_MeisaiSearch_ZaikoKaiten(this);" />
        </td>
        <td nowrap width="45px">
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT2) %>" id="imgPageNext2_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む" title="最終ページに進む"
             onclick="asReDisplay_MeisaiSearch_ZaikoKaiten(this);" />
        </td>
        <td nowrap width="140px" class="cell_right" style="padding-right: 10px">
            表示件数
            <select id="intMeisaiDisplayCount" onchange="asReDisplay_MeisaiSearch_ZaikoKaiten(this);">
            <% For xIdx = 0 To UBound(aparrMaxCount) %>
                <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% = cfCompareToSelected(apintDisplayCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
            <% Next %>
            </select>
            件
        </td>
    </tr>
    </table>
</div>


<div style="overflow:hidden;width:98%;">

    <div id="divResult_Meisai" style="float:left;width:auto;">
        <table class="tbl_radius tbl_shadow tbl_border">
        <%
        Call asCreateHtml_MeisaiSearch_TableHeader_Kijun()
        If aplngResultCnt > 0 Then
            For xIdx = 0 To aplngRecordCnt - 1
                If xCurrentShokuzaiCd <> CStr(aparrResultTbl(0,xIdx)) Then
                    xCurrentShokuzaiCd = Cstr(aparrResultTbl(0,xIdx))
                    Call asCreateHtml_MeisaiSearch_TableField_Kijun(xIdx)
                End If
            Next
        End If
        %>
        </table>
    </div>

    <% If aplngTenpoBumonCnt - apintExistsKijunDataFlg  > 0 Then %>
    <div id="divResult_MeisaiSearch" style="overflow-x:scroll;width:*;">

        <table class="tbl_radius tbl_shadow tbl_border">
        <%
        Call asCreateHtml_MeisaiSearch_TableHeader()
        If aplngResultCnt > 0 Then
            For xIdx = 0 To aplngRecordCnt / aplngTenpoBumonCnt - 1
                Call asCreateHtml_MeisaiSearch_TableField(xIdx)
            Next
        End If
        %>
        </table>
    </div>
    <% End If %>

</div>

<div style="clear:both;">
</div>

<input type="hidden" id="hidMeisaiSearchResult"     value="0" />
<input type="hidden" id="strLogName" value="<% cwStr(apstrLogName) %>" />
<input type="hidden" id="intFcMode" value="<% cwStr(apintFcMode) %>" />
<input type="hidden" id="strWorkCreateDate"         value="<% CwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="lngRecordCnt"              value="<% CwStr(aplngRecordCnt) %>" />
<input type="hidden" id="lngResultCnt"              value="<% CwStr(aplngResultCnt) %>" />
<input type="hidden" id="hidCurrentPage"            value="<% CwStr(apintCurrentPage) %>" />
<input type="hidden" id="hidMaxPage"                value="<% CwStr(xMaxPage) %>" />
<input type="hidden" id="hidKigyoCd"                value="<% CwStr(aplngSelKigyoCd) %>" />
<input type="hidden" id="selKigyoName"              value="<% cwStr(apstrSelKigyoName) %>"/>
<input type="hidden" id="strKijunDate"              value="<% CwStr(apdateKijun) %>" />
<input type="hidden" id="intKijunTenpo"             value="<% CwStr(apintKijunTenpo) %>" />
<input type="hidden" id="intKijunBumon"             value="<% CwStr(apintKijunBumon) %>" />
<input type="hidden" id="strKijunTenpoName"         value="<% CwStr(apstrKijunTenpoName) %>" />
<input type="hidden" id="strKijunBumonName"         value="<% CwStr(apstrKijunBumonName) %>" />
<input type="hidden" id="strTargetTenpoBumonList"   value="<% CwStr(apstrTargetTenpoBumonList) %>" />
<input type="hidden" id="intTargetDateKbn"          value="<% CwStr(apintTargetDateKbn) %>" />
<input type="hidden" id="strTargetDateFrom"         value="<% CwStr(apdateTargetDateFrom) %>" />
<input type="hidden" id="strTargetDateTo"           value="<% CwStr(apdateTargetDateTo) %>" />
<input type="hidden" id="hidKijunFrom"              value="<% CwStr(apstrKijunGatsudoFirstDate) %>" />
<input type="hidden" id="intExistsKijunDataFlg"     value="<% CwStr(apintExistsKijunDataFlg) %>" />

<input type="hidden" id="strSourceId" />

<%
End Sub

Sub asCreateHtml_MeisaiSearch_TableHeader_Kijun()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
%>

<%If apintExistsKijunDataFlg = 1 Then%>

<colgroup>
    <col width="100px"><%'食材CD%>
    <col width="270px"><%'食材名称%>
    <col width="70px" ><%'単位%>
    <col width="50px" ><%'在庫数%>
    <col width="50px" ><%'在庫回転期間%>
</colgroup>
<tr>
    <td class="cell_header cell_center" style="height:66px;" rowspan="2" nowrap>食材コード</td>
    <td class="cell_header cell_center" style="height:66px;" rowspan="2" nowrap>食材名</td>
    <td class="cell_header cell_center" style="height:66px;" rowspan="2" nowrap>単位</td>
    <td class="cell_kijuntenpo_header cell_center" style="height:38px;" colspan="2" nowrap>
        基準店舗部門
    </td>
</tr>
<tr>
    <td class="cell_header cell_center" style="height:28px;"  nowrap>在庫数</td>
    <td class="cell_header cell_center" style="height:28px;"  nowrap>在庫回転期間</td>
</tr>

<%Else%>

<colgroup>
    <col width="100px"><%'食材CD%>
    <col width="270px"><%'食材名称%>
    <col width="70px" ><%'単位%>
</colgroup>
<tr>
    <td class="cell_header cell_center" style="height:66px;" nowrap>食材コード</td>
    <td class="cell_header cell_center" style="height:66px;" nowrap>食材名</td>
    <td class="cell_header cell_center" style="height:66px;" nowrap>単位</td>
</tr>

<%End If %>


<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
    Dim xIdx
    Dim xCnt
    Dim xBumonName
    If apintExistsKijunDataFlg = 1 Then
        xCnt = 1
    Else
        xCnt = 0
    End If

%>
<colgroup>

    <% For xIdx = xCnt To aplngTenpoBumonCnt - 1 %>   
    <col width="80px"><%'在庫数%>
    <col width="80px"><%'在庫回転期間%>
    <% Next %>   
</colgroup>
<tr>
    <%
    For xIdx = xCnt To aplngTenpoBumonCnt - 1
        xBumonName = ""
        If aparrTenpoBumonTbl(3, xIdx) <> "" Then
            xBumonName = "（" & aparrTenpoBumonTbl(3, xIdx) & "）"
        End If
    %>
    <td class="cell_kijuntenpo_header cell_center" style="height:38px;" colspan="2" nowrap>
        <%If apintExistsKijunDataFlg = 1 Then%>
        <span class="forLinkText" onclick="asShowFurikaeDenpyo('<%= aplngLogonKigyoCd%>','<%= aparrTenpoBumonTbl(0, 0)%>','<%= apintKijunBumon%>','<%= aparrTenpoBumonTbl(0, xIdx) %>','<%= aparrTenpoBumonTbl(1, xIdx) %>','<%= apdateKijun%>','<% = apstrShokuzaiCdList %>','<% = apstrShokuzaiNmList %>','<% = apstrShokuzaiTaniList %>','<% = apstrShokuzaiTankaList %>')">
            <% cwStr(aparrTenpoBumonTbl(2, xIdx)) %><br><% cwStr(xBumonName) %>
        </span>
        <%Else%>
        <% cwStr(aparrTenpoBumonTbl(2, xIdx)) %><br><% cwStr(xBumonName) %>
        <%End If%>
    </td>
    <% Next %>
</tr>

<tr>
    <% For xIdx = xCnt To aplngTenpoBumonCnt - 1 %>
    <td class="cell_header cell_center" style="height:28px;" nowrap>在庫数</td>
    <td class="cell_header cell_center" style="height:28px;" nowrap>在庫回転期間</td>
    <% Next %>     
</tr>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_TableField_Kijun(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
    Const IDX_SHOKUZAI_CODE         = 0 '食材CD
    Const IDX_SHOKUZAI_NAME         = 1 '食材名称
    Const IDX_TANNI                 = 2 '単位
    Const IDX_RIRON_ZAIKO_COUNT     = 3 '在庫数
    Const IDX_ZAIKO_KAITEN_KIKAN    = 4 '在庫回転期間
    Const IDX_TENPO_CODE            = 5 '店舗CD
    Const IDX_BUMON_CODE            = 6 '部門CD
    Dim xKubun
    Dim xIdx
%>
<tr>

    <td class="cell_field cell_left" nowrap>
        <% cwStr(aparrResultTbl(IDX_SHOKUZAI_CODE, vIdx)) %> 
        <input type="hidden" id="strShokuzaiCode_<% cwStr(vIdx) %>" value="<% cwStr(aparrResultTbl(IDX_SHOKUZAI_CODE, vIdx)) %>" />
    </td>
    <td class="cell_field cell_left" nowrap>
        <% cwStr(aparrResultTbl(IDX_SHOKUZAI_NAME, vIdx)) %> 
        <input type="hidden" id="strShokuzaiName_<% cwStr(vIdx) %>" style="width: 215px;" maxlength="30"
         value="<% cwStr(aparrResultTbl(IDX_SHOKUZAI_NAME, vIdx)) %>" />
    </td>
    <td class="cell_field cell_center" nowrap>
        <% cwStr(aparrResultTbl(IDX_TANNI, vIdx)) %>
    </td>
    <% If apintExistsKijunDataFlg = 1 Then %>
    <td class="cell_field cell_right" nowrap>
        <% If Not IsNull(aparrResultTbl(IDX_RIRON_ZAIKO_COUNT, vIdx)) Then %>
        <label >
            <span class="forLinkText" onclick="asMoveNyuShukko(<% cwStr(aparrResultTbl(IDX_TENPO_CODE, xIdx)) %>, <% cwStr(aparrResultTbl(IDX_BUMON_CODE, xIdx)) %>,'<%=aparrResultTbl(IDX_SHOKUZAI_CODE, vIdx)%>')">
                <% cwStr(FormatNumber(aparrResultTbl(IDX_RIRON_ZAIKO_COUNT, vIdx), cfIIf(apintChkKetaFlg = 1, 0, 3), -1, 0, -1)) %>
            </span>
        </label>
        <% End If %>
    </td>
    <td class="cell_field cell_right" nowrap>
        <% If aparrResultTbl(IDX_RIRON_ZAIKO_COUNT, vIdx) > "0" And CDbl(cfNullToZero(aparrResultTbl(IDX_ZAIKO_KAITEN_KIKAN, vIdx))) > 0 Then %>
        <label><% cwStr(FormatNumber(aparrResultTbl(IDX_ZAIKO_KAITEN_KIKAN, vIdx), 1, -1, 0, -1)) %></label>
        <label>　日　</label>
        <% End If %>
    </td>
    <input type="hidden" id="intTenpoCd_<% cwStr(vIdx) %>" value="<% cwStr(aparrResultTbl(IDX_TENPO_CODE, vIdx)) %>"/>
    <% End If %>
</tr>
<%
End Sub



Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
    Const IDX_SHOKUZAI_CODE         = 0 '食材CD
    Const IDX_SHOKUZAI_NAME         = 1 '食材名称
    Const IDX_TANNI                 = 2 '単位
    Const IDX_RIRON_ZAIKO_COUNT     = 3 '在庫数
    Const IDX_ZAIKO_KAITEN_KIKAN    = 4 '在庫回転期間
    Const IDX_TENPO_CODE            = 5 '店舗CD
    Const IDX_BUMON_CODE            = 6 '部門CD
    Dim xKubun
    Dim xIdx
    Dim xCnt
    If apintExistsKijunDataFlg = 1 Then
        xCnt = 1
    Else
        xCnt = 0
    End If
%>
<tr>
    <% 
    For xIdx = xCnt To aplngTenpoBumonCnt - 1 
    %>
    <td class="cell_field cell_right" nowrap>
        <% If Not IsNull(aparrResultTbl(3, xIdx + (aplngTenpoBumonCnt) * vIdx)) Then %>
        <label >
            <% If apblnIsTenpo = False Or apintLogonTenpoCd = CInt(aparrResultTbl(IDX_TENPO_CODE, xIdx)) Then %>
            <span class="forLinkText" onclick="asMoveNyuShukko(<% cwStr(aparrResultTbl(IDX_TENPO_CODE, xIdx)) %>, <% cwStr(aparrResultTbl(IDX_BUMON_CODE, xIdx)) %>, '<% cwStr(aparrResultTbl(IDX_SHOKUZAI_CODE, xIdx + (aplngTenpoBumonCnt) * vIdx)) %>')">
            <% Else %>
            <span>
            <% End If %>
                <% cwStr(FormatNumber(aparrResultTbl(3, xIdx + (aplngTenpoBumonCnt) * vIdx), cfIIf(apintChkKetaFlg = 1, 0, 3), -1, 0, -1)) %>
            </span>
        </label>
        <% End If %>
    </td>
    <td class="cell_field cell_right" nowrap>
        <% If aparrResultTbl(3, xIdx + (aplngTenpoBumonCnt) * vIdx) > "0" And CDbl(cfNullToZero(aparrResultTbl(4, xIdx + (aplngTenpoBumonCnt) * vIdx))) > 0 Then %>
        <label><% cwStr(FormatNumber(aparrResultTbl(4 , xIdx + (aplngTenpoBumonCnt) * vIdx), 1, -1, 0, -1)) %></label>
        <label>　日　</label>
        <% End If %>
        <input type="hidden" id="curPrototypeRate_<% cwStr(xIdx + (aplngTenpoBumonCnt) * vIdx) %>" class="txtNum8" maxlength="8"
         value="<% cwStr(aparrResultTbl(4 , xIdx + (aplngTenpoBumonCnt) * vIdx)) %>" />
    </td>
    <% Next %>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% Response.Write apintResultCode %>" />
<%  
End Sub
%>
