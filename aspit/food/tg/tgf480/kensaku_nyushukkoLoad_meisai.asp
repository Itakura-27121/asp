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
<!--#INCLUDE FILE="../tgf480/default_vbs.asp"-->
<!--#INCLUDE FILE="../tgf480/default_vbsfunction.asp"-->
<!--#INCLUDE FILE="../tgf480/kensaku_zaiko_kaiten_vbs.asp"-->
<!--#INCLUDE FILE="../tgf480/kensaku_nyushukko_vbs.asp"-->
<!--#INCLUDE FILE="../tgf480/vbs_vbscript_zaikoshokai.asp"-->


<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensaku_nyushukkoLoad_meisai.asp
'*  機能概要    : 「入出庫一覧」検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Call csCollectOperationLog("検索実行(入出庫一覧)")
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Response.End
    End If

    Dim apintShukeiFlg         '集計ﾌﾗｸﾞ
    Dim apintHyojijun
    Dim apintSortMode

    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName                = apRequestDataMap.GetStr("strLogName")
    apintFcMode                 = apRequestDataMap.GetInt("intFcMode", 0)
    apstrSelKigyoName           = apRequestDataMap.GetStr("selKigyoName")
    apintMeisaiGyoKbn           = apRequestDataMap.GetInt("intMeisaiGyoKbn", 1)
    apintMeisaiValueKbn         = apRequestDataMap.GetInt("intMeisaiValueKbn", 1) + apRequestDataMap.GetInt("chkKetaFlg", 0) 
    apstrShokuzaiCodeFrom       = apRequestDataMap.GetStr("strShokuzaiCodeFrom")
    apstrShokuzaiCodeTo         = apRequestDataMap.GetStr("strShokuzaiCodeTo")
    apstrShokuzaiCode           = apRequestDataMap.GetStr("strShokuzaiCode")
    apintShokuzaiCodeMethod     = apRequestDataMap.GetInt("intShokuzaiCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
    apstrShokuzaiName           = apRequestDataMap.GetStr("strShokuzaiName")
    apintKijunTenpo             = apRequestDataMap.GetInt("intKijunTenpo", 0)
    apintKijunBumon             = apRequestDataMap.GetInt("intKijunBumon", 0)
    apstrKijunTenpoName         = apRequestDataMap.GetStr("strKijunTenpoName")
    apstrKijunBumonName         = apRequestDataMap.GetStr("strKijunBumonName")
    apstrTargetTenpoBumonList   = apRequestDataMap.GetStr("strTargetTenpoBumonList")
    apintExistsKijunDataFlg     = apRequestDataMap.GetInt("intExistsKijunDataFlg", 0)
    apintPreTargetDateKbn       = apRequestDataMap.GetInt("rdoPreDateMode", 1)
    apintTargetDateKbn          = apRequestDataMap.GetInt("rdoDateMode", 1)
    apdateTargetDateFrom        = cfFormatDateYMD(apRequestDataMap.GetStr("hidTargetDateFrom"))
    apdateTargetDateTo          = cfFormatDateYMD(apRequestDataMap.GetStr("hidTargetDateTo"))

    apstrSelShokuzaiBunrui      = apRequestDataMap.GetStrNullToDefault("idDaiChuBunruiSelector","0")
    aplngSelKigyoCd             = apRequestDataMap.GetLng("idKigyoSelector", aplngLogonKigyoCd)
    apstrSelChiku               = apRequestDataMap.GetStrNullToDefault("idChikuSelector","0")
    apstrSelGyotai              = apRequestDataMap.GetStrNullToDefault("idGyotaiSelector","0")
    apstrSelTenpo               = apRequestDataMap.GetStrNullToDefault("idTenpoSelector", "0")
    apstrSelBumon               = apRequestDataMap.GetStrNullToDefault("idBumonSelector", "0")
    apintLossRateKbn            = apRequestDataMap.GetInt("selLossRateKbn",0)
    aplngLossRate               = apRequestDataMap.GetLng("lngLossRate",null)
    apintLossRateBorderKbn      = apRequestDataMap.GetInt("selLossRateBorderKbn",0)    
    apintLossKbn                = apRequestDataMap.GetInt("rdoLossKubun", 0)
    apintMinusLossRateFlg       = apRequestDataMap.GetInt("chkMinusLossRateFlg", 1)
    apintHanseihinKbn           = apRequestDataMap.GetInt("rdoHanSeihinKubun", P_CON_HANSEIHIN_KBN_ALL)
    apintDisplayCount           = apRequestDataMap.GetInt("intDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    apblnIsError                = apRequestDataMap.GetBool("blnIsError")
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    apstrExeKickDateTime        = apRequestDataMap.GetStr("strExeKickDateTime")
    apintCurrentPage            = apRequestDataMap.GetInt("intCurrentPage", 1)
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    apintShukeiFlg              = apRequestDataMap.GetInt("intShukeiFlg",1)
    apintHyojijun               = apRequestDataMap.GetInt("intHyojijun", 0)
    apintSortMode               = apRequestDataMap.GetInt("intSortMode", 0)    
    apstrKigyoShokuzaiCd        = apRequestDataMap.GetStr("strKigyoShokuzaiCd")
    apintTenpoCd                = apRequestDataMap.GetInt("intTenpoCd", 0)
    apintBumonCd                = apRequestDataMap.GetInt("intBumonCd", 0)
    apstrShimeNengetsu          = apRequestDataMap.GetStr("hidZaikoShimeNengetsu")
    apintSenniFlg               = apRequestDataMap.GetInt("intSenniFlg", 0)
    apstrKitenDay               = apRequestDataMap.GetStr("idSelect_Common_KitenDay")
    apintPreShoriMode           = apRequestDataMap.GetInt("intPreShoriMode", 0)
    If apintPreShoriMode = P_CON_SHORI_MODE_ZAIKOKAITEN Then
        apstrDateFromGatsudoFirstDate = cfFormatDateYMD(apRequestDataMap.GetStr("hidKijunFrom"))
        apdateKijun                   = cfFormatDateYMD(apRequestDataMap.GetStr("hidKijunDate"))
    End If
    apintBackFlg                = apRequestDataMap.GetInt("intBackFlg", 0)
    apintPreCurrentPage         = apRequestDataMap.GetInt("intPreCurrentPage", 1)
    apintPrePreCurrentPage      = apRequestDataMap.GetInt("intPrePreCurrentPage", 1)
    apintPreBackFlg             = apRequestDataMap.GetInt("intPreBackFlg", 0)
    apintShoriMode              = P_CON_SHORI_MODE_NYUSHUKKO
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

        If apstrKigyoShokuzaiCd = "" And apintTenpoCd = 0 Then    
            '--------------------------------------------------------
            ' ワーク件数から集計データかどうかを判断
            '--------------------------------------------------------
            If apintMeisaiGyoKbn = P_CON_KBN_MEISAI_GYO_SHOKUZAI Then
                If apintTenpoBumonCnt = 1 Then
                    apintShukeiFlg = 0
                Else
                    apintShukeiFlg = 1
                End If
            Else
                If apintShokuzaiCnt = 1 Then
                    apintShukeiFlg = 0
                Else
                    apintShukeiFlg = 1
                End If
            End If
        End If

    End If
    
    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If apintMeisaiGyoKbn = P_CON_KBN_MEISAI_GYO_SHOKUZAI Then
        '対象店舗情報取得処理
        If Not afGetWorkData_TenpoInfo() Then
            Exit Sub
        End If
    End If
    If apintMeisaiGyoKbn = P_CON_KBN_MEISAI_GYO_TENPOBUMON Or apintPreBackFlg = 1 Then
        '対象食材情報取得処理
        If Not afGetWorkData_ShokuzaiInfo() Then
            Exit Sub
        End If
    End If
    '明細データ取得処理
    If Not afGetWorkDataList() Then
        Exit Sub
    End If
    If apstrSourceId = "" And aplngDataCount = 0 Then
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
    End If
    
End Sub


Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
    Dim xlngRecordFrom              '検索行番号開始
    Dim xResultCnt
    Dim xTempTbl()
    Dim xSql
    Dim xParameterList
    Dim xIdx
    Dim xPageHoukou
    Dim xResultCode
    afGetWorkDataList = False

    Set xParameterList = New ParameterList
    
    'SQL文(表示用リスト取得)
    xSql = afGetSqlNyuShukko(apintMeisaiGyoKbn, apintMeisaiValueKbn, apintShukeiFlg, cfIIf(apintTenpoCd=0,"",apintTenpoCd), cfIIf(apintTenpoCd=0,"",apintBumonCd), cfIIf(apintBackFlg = 0,"",apstrKigyoShokuzaiCd), apintHyojijun, apintSortMode, 1, Session.SessionId, apstrWorkCreateDate, cfGetServerName(), xParameterList)
    xlngRecordFrom = apintDisplayCount * (apintCurrentPage - 2)
    xPageHoukou = 1

    xResultCode = cfSelectPageData_CPT(xSql, xParameterList, xPageHoukou, apintDisplayCount, xlngRecordFrom, aplngDataCount, aparrRecordTbl, "afGetWorkDataList(kensaku_nyushukkoLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case BUTTON_NONE, BUTTON_BACK, BUTTON_BOTH, BUTTON_NEXT
        aplngRecordCnt = aplngDataCount - apintDisplayCount * (apintCurrentPage - 1)
        If apintDisplayCount < aplngRecordCnt Then
            aplngRecordCnt = apintDisplayCount
        End If
    Case SQL_DATA_NONE
        Erase aparrRecordTbl
    Case SQL_DATA_DEL
    Case Else
        'SQL_NG
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetWorkDataList = True
    
End Function


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する（集計あり）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
    Dim xMaxPage            '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xIdx
    Dim xTargetDate         '対象日付（表示用）

    Dim xTargetDateKbn
    If apintPreShoriMode = P_CON_SHORI_MODE_ZAIKOKAITEN Then
        apintTargetDateKbn = P_CON_KIKAN_RANGE
        apdateTargetDateFrom = apstrDateFromGatsudoFirstDate
        apdateTargetDateTo   = apdateKijun

    End If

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
    
    <table>
    <tr>
        <td>
            <div class="divKensakuJyoken" style="margin : 5px;">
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
                    <td nowrap>指定期間</td>
                    <td nowrap>：</td>
                    <td nowrap><% cwStr(xTargetDate) %></td>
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
                <% If apintMeisaiGyoKbn = P_CON_KBN_MEISAI_GYO_SHOKUZAI Then %>
                <tr>
                    <td nowrap>対象店舗（部門）</td>
                    <td nowrap>：</td>
                    <% If apintShukeiFlg = 1 Then %>
                    <td nowrap><% cwStr(apstrTargetTenpoName & "（" & apstrTargetBumonName & "）他" & apintTargetTenpoCnt - 1  & "店舗部門") %></td>
                    <% Else %>
                    <td nowrap><% cwStr(apstrTargetTenpoName & "（" & apstrTargetBumonName & "）") %></td>
                    <% End If %>
                </tr>
                <% Else %>
                <tr>
                    <td nowrap>対象食材</td>
                    <td nowrap>：</td>
                    <% If apintShukeiFlg = 1 Then %>
                    <td nowrap><% cwStr(apstrTargetShokuzaiCd & "　" & apstrTargetShokuzaiName & "他" & apintTargetShokuzaiCnt - 1  & "食材") %></td>
                    <% Else %>
                    <td nowrap><% cwStr(apstrTargetShokuzaiCd & "　" & apstrTargetShokuzaiName) %></td>
                    <% End If %>
                </tr>
                <% End If %>
                <tr>
                    <td nowrap>明細行区分</td>
                    <td nowrap>：</td>
                    <td nowrap>
                        <% If apintShukeiFlg = 1 Or apintBackFlg = 0 Then %>
                        <select id="selMeisaiGyoKbn">
                            <option value="<% cwStr(P_CON_KBN_MEISAI_GYO_SHOKUZAI) %>" <% =cfCompareToSelected(P_CON_KBN_MEISAI_GYO_SHOKUZAI,apintMeisaiGyoKbn)%>>食材明細</option>
                            <option value="<% cwStr(P_CON_KBN_MEISAI_GYO_TENPOBUMON) %>" <% =cfCompareToSelected(P_CON_KBN_MEISAI_GYO_TENPOBUMON,apintMeisaiGyoKbn)%>>店舗部門明細</option>
                        </select>
                        <% Else %>
                            <% If apintMeisaiGyoKbn = P_CON_KBN_MEISAI_GYO_SHOKUZAI Then %>
                            食材明細
                            <% Else %>
                            店舗部門明細
                            <% End If %>
                        <input type="hidden" id="selMeisaiGyoKbn" value="<% = apintMeisaiGyoKbn %>"/>
                        <% End If %>
                    </td>
                    <td nowrap>明細値区分</td>
                    <td nowrap>：</td>
                    <td nowrap>
                        <select id="selMeisaiValueKbn">
                            <option value="<% cwStr(P_CON_KBN_MEISAI_VALUE_MONEY) %>" <% =cfCompareToSelected(P_CON_KBN_MEISAI_VALUE_MONEY,apintMeisaiValueKbn)%>>金額</option>
                            <option value="<% cwStr(P_CON_KBN_MEISAI_VALUE_MONEY_ROUND) %>" <% =cfCompareToSelected(P_CON_KBN_MEISAI_VALUE_MONEY_ROUND,apintMeisaiValueKbn)%>>金額の千円以下を四捨五入</option>
                            <option value="<% cwStr(P_CON_KBN_MEISAI_VALUE_AMOUNT) %>" <% =cfCompareToSelected(P_CON_KBN_MEISAI_VALUE_AMOUNT,apintMeisaiValueKbn)%>>数量</option>
                            <option value="<% cwStr(P_CON_KBN_MEISAI_VALUE_AMOUNT_ROUND) %>" <% =cfCompareToSelected(P_CON_KBN_MEISAI_VALUE_AMOUNT_ROUND,apintMeisaiValueKbn)%>>数量の小数点以下を四捨五入</option>
                        </select>
                    </td>
                </tr>
                </table>
            </div>
        </td>
        <td nowrap>
            <div style="margin-top:50px;">
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_REDISPLAY) %>" id="imgBtnReDisplay" onclick="asReDisplay_MeisaiSearch_Nyushukko(this);" class="img_button" alt="再表示" title="再表示"/>
            </div>
        </td>
    </tr>
    </table>
    
    <% If apintMeisaiGyoKbn = P_CON_KBN_MEISAI_GYO_SHOKUZAI Or  apintMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY Or apintMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY_ROUND Or apintShukeiFlg = 0 Then%>
    <img src="<% cwStr(G_CON_IMG_BTN_ALLDATA_PDF) %>" id="imgBtnAllDataPdf" class="img_button"  alt="全データ出力" title="全データ出力"
             onclick="asAllDataPreview_Nyushukko()" />
    <% End If %>
    
    <table>
    <tr>
        <td nowrap width="45px">
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV2) %>" id="imgPagePrev2_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る" title="先頭ページに戻る"
             onclick="asReDisplay_MeisaiSearch_Nyushukko(this);" />
        </td>
        <td nowrap width="45px">
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV) %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る" title="前ページに戻る"
             onclick="asReDisplay_MeisaiSearch_Nyushukko(this);" />
        </td>
        <td nowrap width="200px" class="cell_center">
            <select id="intCurrentPage" class="selNum4" onchange="asReDisplay_MeisaiSearch_Nyushukko(this);">
            <% If aplngRecordCnt > 0 Then %>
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
             onclick="asReDisplay_MeisaiSearch_Nyushukko(this);" />
        </td>
        <td nowrap width="45px">
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT2) %>" id="imgPageNext2_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む" title="最終ページに進む"
             onclick="asReDisplay_MeisaiSearch_Nyushukko(this);" />
        </td>
        <td nowrap width="140px" class="cell_right" style="padding-right: 10px">
            表示件数
            <select id="intMeisaiDisplayCount" onchange="asReDisplay_MeisaiSearch_Nyushukko(this);">
            <% For xIdx = 0 To UBound(aparrMaxCount) %>
                <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% = cfCompareToSelected(apintDisplayCount, aparrMaxCount(xIdx)) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
            <% Next %>
            </select>
            件
        </td>
        <td nowrap width="180px" class="cell_right">
            <% If apintMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY_ROUND Then%>
            単位：千円
            <% End If %>
        </td>
    </tr>
    </table>
    
</div>

<div id="divResult_MeisaiSearch">
    <table class="tbl_radius tbl_shadow tbl_border">
    <%
    Call asCreateHtml_MeisaiSearch_TableHeader()
    If aplngRecordCnt > 0 Then
        For xIdx = 0 To aplngRecordCnt - 1
            Call asCreateHtml_MeisaiSearch_TableField(xIdx)
        Next
    End If
    Call asCreateHtml_HiddenData()
    %>
    </table>
</div>

<input type="hidden" id="hidMaxPage"            value="<% CwStr(xMaxPage) %>" />

<%

 
End Sub

Sub asCreateHtml_HiddenData()
'************************************************************************
'*  関数名      : Sub asCreateHtml_HiddenData()
'*  機能概要    : HIDDEN値を生成する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
    Dim xTenpoCd
    Dim xBumonCd
    Dim xShokuzaiCd
    If apintMeisaiGyoKbn = P_CON_KBN_MEISAI_GYO_SHOKUZAI Then
        xShokuzaiCd = apstrKigyoShokuzaiCd
        xTenpoCd = apstrTargetTenpoCD
        xBumonCd = apstrTargetBumonCD
    Else
        xShokuzaiCd = apstrTargetShokuzaiCd
        xTenpoCd = apintTenpoCd
        xBumonCd = apintBumonCd
    End If
%>

<input type="hidden" id="hidMeisaiSearchResult" value="0" />
<input type="hidden" id="strLogName" value="<% cwStr(apstrLogName) %>" />
<input type="hidden" id="intFcMode" value="<% cwStr(apintFcMode) %>" />
<input type="hidden" id="strWorkCreateDate"     value="<% CwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="lngRecordCnt"          value="<% CwStr(aplngRecordCnt) %>" />
<input type="hidden" id="hidCurrentPage"        value="<% CwStr(apintCurrentPage) %>" />
<input type="hidden" id="intDisplayCount" name="intDisplayCount" value="<% CwStr(apintDisplayCount) %>"/>
<input type="hidden" id="hidKigyoCd" name="hidKigyoCd" value="<% cwStr(aplngSelKigyoCd) %>"/>
<input type="hidden" id="selKigyoName" name="selKigyoName" value="<% cwStr(apstrSelKigyoName) %>"/>
<input type="hidden" id="intMeisaiGyoKbn" name="intMeisaiGyoKbn" value="<% cwStr(apintMeisaiGyoKbn) %>"/>
<input type="hidden" id="intMeisaiValueKbn" name="intMeisaiValueKbn" value="<% cwStr(apintMeisaiValueKbn) %>"/>
<input type="hidden" id="strShokuzaiCodeFrom" name="strShokuzaiCodeFrom" value="<% cwStr(apstrShokuzaiCodeFrom) %>"/>
<input type="hidden" id="strShokuzaiCodeTo" name="strShokuzaiCodeTo" value="<% cwStr(apstrShokuzaiCodeTo) %>"/>
<input type="hidden" id="strShokuzaiCode" name="strShokuzaiCode" value="<% cwStr(apstrShokuzaiCode) %>"/>
<input type="hidden" id="intShokuzaiCodeShiteiMethod" name="intShokuzaiCodeShiteiMethod" value="<% cwStr(apintShokuzaiCodeMethod) %>"/>
<input type="hidden" id="strShokuzaiName" name="strShokuzaiName" value="<% cwStr(apstrShokuzaiName) %>"/>
<input type="hidden" id="intLossRateKbn" name="intLossRateKbn" value="<% cwStr(apintLossRateKbn) %>"/>
<input type="hidden" id="lngLossRate" name="lngLossRate" value="<% cwStr(aplngLossRate) %>"/>
<input type="hidden" id="intLossRateBorderKbn" name="intLossRateBorderKbn" value="<% cwStr(apintLossRateBorderKbn) %>"/>
<input type="hidden" id="intLossKubun" name="intLossKubun" value="<% cwStr(apintLossKbn) %>"/>
<input type="hidden" id="intMinusLossRateFlg" name="intMinusLossRateFlg" value="<% cwStr(apintMinusLossRateFlg) %>"/>
<input type="hidden" id="intHanseihinKbn" name="intHanseihinKbn" value="<% cwStr(apintHanseihinKbn) %>"/>
<input type="hidden" id="intHyojijun" name="intHyojijun" value="<% cwStr(apintHyojijun) %>" />
<input type="hidden" id="intSortMode" name="intSortMode" value="<% cwStr(apintSortMode) %>" />
<input type="hidden" id="intShukeiFlg" name="intShukeiFlg" value="<% CwStr(apintShukeiFlg) %>"/>
<input type="hidden" id="intShoriMode" name="intShoriMode" value="<% CwStr(apintShoriMode) %>"/>
<input type="hidden" id="intPreShoriMode" name="intPreShoriMode" value="<% CwStr(apintPreShoriMode) %>"/>
<input type="hidden" id="intPreCurrentPage" name="intPreCurrentPage" value="<% CwStr(apintPreCurrentPage) %>"/>
<input type="hidden" id="intPrePreCurrentPage" name="intPrePreCurrentPage" value="<% CwStr(apintPrePreCurrentPage) %>"/>
<input type="hidden" id="intBackFlg" name="intBackFlg" value="<% CwStr(apintBackFlg) %>"/>
<input type="hidden" id="intPreBackFlg" name="intPreBackFlg" value="<% CwStr(apintPreBackFlg) %>"/>
<input type="hidden" id="intTenpoCd" name="intTenpoCd" value="<%  CwStr(xTenpoCd) %>"/>
<input type="hidden" id="intBumonCd" name="intBumonCd" value="<%  CwStr(xBumonCd) %>"/>
<input type="hidden" id="strKigyoShokuzaiCd"  name="strKigyoShokuzaiCd" value="<%  CwStr(xShokuzaiCd) %>"/>
<input type="hidden" id="strKijunFrom"              value="<%  CwStr(apstrDateFromGatsudoFirstDate) %>" />
<input type="hidden" id="strKijunDate"              value="<%  CwStr(apdateKijun) %>" />
<input type="hidden" id="intKijunTenpo"             value="<%  CwStr(apintKijunTenpo) %>" />
<input type="hidden" id="intKijunBumon"             value="<%  CwStr(apintKijunBumon) %>" />
<input type="hidden" id="strKijunTenpoName"         value="<%  CwStr(apstrKijunTenpoName) %>" />
<input type="hidden" id="strKijunBumonName"         value="<%  CwStr(apstrKijunBumonName) %>" />
<input type="hidden" id="intExistsKijunDataFlg"     value="<%  CwStr(apintExistsKijunDataFlg) %>" />
<input type="hidden" id="strTargetTenpoBumonList"   value="<%  CwStr(apstrTargetTenpoBumonList) %>" />
<input type="hidden" id="intPreTargetDateKbn"       value="<%  CwStr(apintPreTargetDateKbn) %>" />
<input type="hidden" id="intTargetDateKbn"          value="<%  CwStr(apintTargetDateKbn) %>" />
<input type="hidden" id="strTargetDateFrom"         value="<%  CwStr(apdateTargetDateFrom) %>" />
<input type="hidden" id="strTargetDateTo"           value="<%  CwStr(apdateTargetDateTo) %>" />
<input type="hidden" id="hidZaikoShimeNengetsu"     value="<% cwStr(apstrShimeNengetsu) %>" />
<input type="hidden" id="strSelShokuzaiBunrui"      value="<% cwStr(apstrSelShokuzaiBunrui) %>" />
<input type="hidden" id="strSourceId" />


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
%>
<colgroup>
    <% If apintMeisaiGyoKbn = P_CON_KBN_MEISAI_GYO_SHOKUZAI Then %>
    <col width="70px"><%'食材CD%>
    <col width="220px"><%'食材名称%>
    <% Else %>
    <col width="70px"><%'店舗CD%>
    <col width="220px"><%'店舗名称%>
    <col width="70px"><%'部門CD%>
    <col width="220px"><%'部門名称%>
    <% End If %>
    <% If apintMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY Or apintMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY_ROUND Then %>
        <% If apintShukeiFlg = 0 Then %>
        <col width="70px"><%'評価単価%>
        <% End If %>
    <% End If %>
    <% If (apintMeisaiGyoKbn = P_CON_KBN_MEISAI_GYO_SHOKUZAI Or apintShukeiFlg = 0) And (apintMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_AMOUNT Or apintMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_AMOUNT_ROUND) Then %>
       <col width="70px"><%'単位%>
    <% End If %>

    <col width="100px"><%'指定期間前理論在庫数%>
    <col width="60px"> <%'入庫数・仕入 %>
    <col width="60px"> <%'入庫数・振替 %>
    <col width="60px"> <%'入庫数・生産 %>
    <col width="60px"> <%'出庫数・仕入 %>
    <col width="60px"> <%'出庫数・売上 %> 
    <col width="60px"> <%'出庫数・生産 %> 
    <col width="60px"> <%'出庫数・廃棄 %> 
    <col width="60px"> <%'出庫数・棚卸 %>
    <col width="60px"> <%'棚卸数%>
    <col width="100px"> <%'期間終了時理論在庫数 %>
    <col width="50px"> <%'回転数 %>
    
    
</colgroup>
<tr>

    <% If apintMeisaiGyoKbn = P_CON_KBN_MEISAI_GYO_SHOKUZAI Then %>
    <td class="cell_header cell_center" rowspan="2" nowrap>食材コード</td>
    <td class="cell_header cell_center" rowspan="2" nowrap>食材名</td>
    <% Else %>
    <td class="cell_header cell_center" rowspan="2" nowrap>店舗コード</td>
    <td class="cell_header cell_center" rowspan="2" nowrap>店舗名</td>
    <td class="cell_header cell_center" rowspan="2" nowrap>部門コード</td>
    <td class="cell_header cell_center" rowspan="2" nowrap>部門名</td>

    <% End If %>
    <% If apintMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY Or apintMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY_ROUND Then %>
        <% If apintShukeiFlg = 0 Then %>
        <td class="cell_header cell_center" rowspan="2" nowrap>評価単価</td>
        <% End If %>
    <% End If %>
    <% If (apintMeisaiGyoKbn = P_CON_KBN_MEISAI_GYO_SHOKUZAI Or apintShukeiFlg = 0) And (apintMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_AMOUNT Or apintMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_AMOUNT_ROUND) Then %>
    <td class="cell_header cell_center" rowspan="2" nowrap>単位</td>
    <% End If %>
    <% If apintMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY Or apintMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY_ROUND Then %>
    <td class="cell_header cell_center" rowspan="2" nowrap>指定期間前<br/>理論在庫金額</td>
    <td class="cell_nyuko_header cell_center" colspan="3" nowrap>入庫金額</td>
    <td class="cell_shukko_header cell_center" colspan="5" nowrap>出庫金額</td>
    <td class="cell_header cell_center" rowspan="2" nowrap>棚卸金額</td>
    <td class="cell_header cell_center" rowspan="2" nowrap>期間終了時<br/>理論在庫金額</td>
    <% Else %>    
    <td class="cell_header cell_center" rowspan="2" nowrap>指定期間前<br/>理論在庫数</td>
    <td class="cell_nyuko_header cell_center" colspan="3" nowrap>入庫数</td>
    <td class="cell_shukko_header cell_center" colspan="5" nowrap>出庫数</td>
    <td class="cell_header cell_center" rowspan="2" nowrap>棚卸数</td>
    <td class="cell_header cell_center" rowspan="2" nowrap>期間終了時<br/>理論在庫数</td>
    <% End If %>
    <td class="cell_header cell_center" rowspan="2" nowrap>回転数</td>

</tr>
<tr>
    <%'入庫数 %>
    <td class="cell_nyuko_subheader cell_center"  nowrap>仕入</td>
    <td class="cell_nyuko_subheader cell_center"  nowrap>振替</td>
    <td class="cell_nyuko_subheader cell_center"  nowrap>生産</td>
    <%'出庫数 %>
    <td class="cell_shukko_subheader cell_center"  nowrap>振替</td>
    <td class="cell_shukko_subheader cell_center"  nowrap>売上</td>
    <td class="cell_shukko_subheader cell_center"  nowrap>生産</td>
    <td class="cell_shukko_subheader cell_center"  nowrap>廃棄</td>
    <td class="cell_shukko_subheader cell_center"  nowrap>棚卸</td>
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
    Const IDX_CODE               = 0
    Const IDX_NAME               = 1
    Const IDX_BUMON_CODE         = 2
    Const IDX_BUMON_NAME         = 3
    Const IDX_TANNI              = 4
    Const IDX_TANKA              = 5
    Const IDX_RIRON_ZAIKO_BEFORE = 6
    Const IDX_SHIRE_NYUKO        = 7
    Const IDX_FURIKAE_NYUKO      = 8
    Const IDX_SEISAN_NYUKO       = 9
    Const IDX_FURIKAE_SHUKKO     = 10
    Const IDX_URIAGE_SHUKKO      = 11
    Const IDX_SEISAN_SHUKKO      = 12
    Const IDX_HAIKI_SHUKKO       = 13
    Const IDX_TANAOROSHI_SHUKKO  = 14
    Const IDX_TANAOROSHI_SUM     = 15
    Const IDX_RIRON_ZAIKO_AFTER  = 16
    Const IDX_KAITEN_COUNT       = 17
    Dim xDateFrom
    Dim xDateTo
    
    If apintPreShoriMode = P_CON_SHORI_MODE_ZAIKOKAITEN Then
        xDateFrom = apstrDateFromGatsudoFirstDate
        xDateTo = apdateKijun
    Else
        xDateFrom = apdateTargetDateFrom
        xDateTo = apdateTargetDateTo
    End If
    
    Dim xTenpoCd
    Dim xBumonCd
    Dim xShokuzaiCd
    If apintMeisaiGyoKbn = P_CON_KBN_MEISAI_GYO_SHOKUZAI Then
        xShokuzaiCd = aparrRecordTbl(IDX_CODE, vIdx)
        xTenpoCd = apstrTargetTenpoCD
        xBumonCd = apstrTargetBumonCD
    Else
        xShokuzaiCd = apstrTargetShokuzaiCd
        xTenpoCd = aparrRecordTbl(IDX_CODE, vIdx)
        xBumonCd = cfIIf(aparrRecordTbl(IDX_BUMON_CODE,vIdx) = "0","-1",aparrRecordTbl(IDX_BUMON_CODE,vIdx))
    End If
    Dim xKubun
    Dim xKetaNum
    Dim xScaleNum
    If apintMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY_ROUND Then
        xKetaNum = 1000
    Else
        xKetaNum = 1
    End If
    If apintMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_AMOUNT Then
        xScaleNum = 3
    Else
        xScaleNum = 0
    End If
    
'   xKubun = aparrRecordTbl(IDX_PROTOTYPE_KUBUN, vIdx)
%>
<tr>

    <% If apintMeisaiGyoKbn = P_CON_KBN_MEISAI_GYO_SHOKUZAI Then %>
    <td class="cell_field cell_left" nowrap>
        <span class="forLinkText" onclick="asMoveMeisai('<% cwStr(vIdx) %>')">
            <% cwStr(aparrRecordTbl(IDX_CODE, vIdx)) %>
        </span>    
        <input type="hidden" id="strShokuzaiCode_<% cwStr(vIdx) %>" value="<% cwStr(aparrRecordTbl(IDX_CODE, vIdx)) %>" />
    </td>
    <td class="cell_field cell_left" nowrap>
        <span class="forLinkText" onclick="asMoveMeisai('<% cwStr(vIdx) %>')">
            <% cwStr(aparrRecordTbl(IDX_NAME, vIdx)) %>
        </span>     
        <input type="hidden" id="strShokuzaiName_<% cwStr(vIdx) %>" style="width: 215px;" maxlength="30"
         value="<% cwStr(aparrRecordTbl(IDX_NAME, vIdx)) %>" />
    </td>

    <% Else %>
    <td class="cell_field cell_right" nowrap>
        <% If 0 < vIdx  Then %>
            <% If CStr(aparrRecordTbl(IDX_CODE,vIdx-1)) <> CStr(aparrRecordTbl(IDX_CODE,vIdx)) Then %>
            <% cwStr(aparrRecordTbl(IDX_CODE,vIdx)) %>
            <% End If %>
        <% Else %>
        <% cwStr(aparrRecordTbl(IDX_CODE,vIdx)) %>
        <% End If %>
        <input type="hidden" id="intTenpoCode_<% cwStr(vIdx) %>" value="<% cwStr(aparrRecordTbl(IDX_CODE,vIdx)) %>" />
    </td>
    <td class="cell_field cell_left" nowrap>
        <% If 0 < vIdx  Then %>
            <% If CStr(aparrRecordTbl(IDX_NAME,vIdx-1)) <> CStr(aparrRecordTbl(IDX_NAME,vIdx)) Then %>
            <% cwStr(aparrRecordTbl(IDX_NAME,vIdx)) %>
            <% End If %>
        <% Else %>
        <% cwStr(aparrRecordTbl(IDX_NAME,vIdx)) %>
        <% End If %>
    </td>
    <td class="cell_field cell_right" nowrap>
        <span class="forLinkText" onclick="asMoveMeisai('<% cwStr(vIdx) %>')">
            <% cwStr(aparrRecordTbl(IDX_BUMON_CODE,vIdx)) %>
            <input type="hidden" id="intBumonCode_<% cwStr(vIdx) %>" value="<% cwStr(aparrRecordTbl(IDX_BUMON_CODE,vIdx)) %>" />
        </span>
    </td>
    <td class="cell_field cell_left" nowrap>
        <span class="forLinkText" onclick="asMoveMeisai('<% cwStr(vIdx) %>')">
            <% cwStr(aparrRecordTbl(IDX_BUMON_NAME,vIdx)) %>
        </span>
    </td>    
    <% End If %>
    <% If apintMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY Or apintMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY_ROUND Then %>
        <% If apintShukeiFlg = 0 Then %>
        <td class="cell_field cell_right" nowrap>
            <% cwStr(FormatNumber(CDbl(aparrRecordTbl(IDX_TANKA,vIdx)), 2, -1, 0, -1)) %>
        </td>
        <% End If %>
    <% End If %>
    <% If (apintMeisaiGyoKbn = P_CON_KBN_MEISAI_GYO_SHOKUZAI Or apintShukeiFlg = 0) And (apintMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_AMOUNT Or apintMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_AMOUNT_ROUND) Then %>
    <td class="cell_field cell_center" nowrap>
        <% cwStr(aparrRecordTbl(IDX_TANNI, vIdx)) %>
    </td>
    <% End If %>
    <td class="cell_field cell_right" nowrap>
        <label >
            <% cwStr(FormatNumber(CDbl(aparrRecordTbl(IDX_RIRON_ZAIKO_BEFORE,vIdx)) / xKetaNum, xScaleNum, -1, 0, -1)) %>
        </label>
    </td>      
    <td class="cell_field cell_right" nowrap>
        <label >
            <% cwStr(FormatNumber(CDbl(aparrRecordTbl(IDX_SHIRE_NYUKO,vIdx)) / xKetaNum, xScaleNum, -1, 0, -1)) %>
        </label>
    </td>  
    <% If apintShukeiFlg = 1 Or apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then %>    
    <td class="cell_field cell_right" nowrap>
        <label >
            <% cwStr(FormatNumber(CDbl(aparrRecordTbl(IDX_FURIKAE_NYUKO,vIdx)) / xKetaNum, xScaleNum, -1, 0, -1)) %>
        </label>
    </td>      
    <td class="cell_field cell_right" nowrap>
        <label >
            <% If IsNull(aparrRecordTbl(IDX_SEISAN_NYUKO,vIdx)) Then %>
            <% Else %>
                <% cwStr(FormatNumber(CDbl(aparrRecordTbl(IDX_SEISAN_NYUKO,vIdx)) / xKetaNum, xScaleNum, -1, 0, -1)) %>
            <% End If %>
        </label>
    </td>  
    <td class="cell_field cell_right" nowrap>
        <label >
            <% cwStr(FormatNumber(CDbl(aparrRecordTbl(IDX_FURIKAE_SHUKKO,vIdx)) / xKetaNum, xScaleNum, -1, 0, -1)) %>
        </label>
    </td>      
    <td class="cell_field cell_right" nowrap>
        <label >
            <% cwStr(FormatNumber(CDbl(aparrRecordTbl(IDX_URIAGE_SHUKKO,vIdx)) / xKetaNum, xScaleNum, -1, 0, -1)) %>
        </label>
    </td>  
    <td class="cell_field cell_right" nowrap>
        <label >
            <% cwStr(FormatNumber(CDbl(aparrRecordTbl(IDX_SEISAN_SHUKKO,vIdx)) / xKetaNum, xScaleNum, -1, 0, -1)) %>
        </label>
    </td>      
    <td class="cell_field cell_right" nowrap>
        <label >
            <% cwStr(FormatNumber(CDbl(aparrRecordTbl(IDX_HAIKI_SHUKKO,vIdx)) / xKetaNum, xScaleNum, -1, 0, -1)) %>
        </label>
    </td>  
    <td class="cell_field cell_right" nowrap>
        <label >
            <% cwStr(FormatNumber(CDbl(aparrRecordTbl(IDX_TANAOROSHI_SHUKKO,vIdx)) / xKetaNum, xScaleNum, -1, 0, -1)) %>
        </label>
    </td>      

    <% Else %>
    <td class="cell_field cell_right" nowrap>
        <span class="forLinkText" id="linkFurikae" onclick="asShowMeisai_FurikaeDenpyo('<%=1%>','<%=xDateFrom%>','<%=xDateTo%>','<%= xShokuzaiCd%>','','<%=xTenpoCd %>','','<%=xBumonCd %>')">
            <% cwStr(FormatNumber(CDbl(aparrRecordTbl(IDX_FURIKAE_NYUKO,vIdx)) / xKetaNum, xScaleNum, -1, 0, -1)) %>
        </span>
    </td>
    <td class="cell_field cell_right" nowrap>
        <span class="forLinkText" onclick="asShowMeisai_HanseihinSeisan('<%=4%>','<%= xDateTo%>','<% =xTenpoCd%>','<%= xBumonCd%>','<% =xShokuzaiCd%>')">
            <% If IsNull(aparrRecordTbl(IDX_SEISAN_NYUKO,vIdx)) Then %>
            <% Else %>
            <% cwStr(FormatNumber(CDbl(aparrRecordTbl(IDX_SEISAN_NYUKO,vIdx)) / xKetaNum, xScaleNum, -1, 0, -1)) %>
            <% End If %>
        </span>
    </td>
    <td class="cell_field cell_right" nowrap>
        <span class="forLinkText" onclick="asShowMeisai_FurikaeDenpyo('<%=1%>','<%=xDateFrom%>','<%=xDateTo%>','<%= xShokuzaiCd%>','<%=xTenpoCd %>','','<%=xBumonCd %>','')">
            <% cwStr(FormatNumber(CDbl(aparrRecordTbl(IDX_FURIKAE_SHUKKO,vIdx)) / xKetaNum, xScaleNum, -1, 0, -1)) %>
        </span>
    </td>
    <td class="cell_field cell_right" nowrap>
        <label >
            <% cwStr(FormatNumber(CDbl(aparrRecordTbl(IDX_URIAGE_SHUKKO,vIdx)) / xKetaNum, xScaleNum, -1, 0, -1)) %>
        </label>
    </td>    
    <td class="cell_field cell_right" nowrap>
        <% cwStr(FormatNumber(CDbl(aparrRecordTbl(IDX_SEISAN_SHUKKO,vIdx)) / xKetaNum, xScaleNum, -1, 0, -1)) %>
    </td>
    <td class="cell_field cell_right" nowrap>
        <span class="forLinkText" onclick="asShowMeisai_HaikiIchiran('<%= xDateFrom%>','<%= xDateTo%>','<% =xTenpoCd%>','<%= xBumonCd%>','<% =xShokuzaiCd%>')">
            <label>
                <% cwStr(FormatNumber(CDbl(aparrRecordTbl(IDX_HAIKI_SHUKKO,vIdx)) / xKetaNum, xScaleNum, -1, 0, -1)) %>
            </label>
        </span>
    </td>
    <td class="cell_field cell_right" nowrap>
        <label >
            <% cwStr(FormatNumber(CDbl(aparrRecordTbl(IDX_TANAOROSHI_SHUKKO,vIdx)) / xKetaNum, xScaleNum, -1, 0, -1)) %>
        </label>
    </td>    

    <% End If %>
    <td class="cell_field cell_right" nowrap>
        <label >
            <% If apintShukeiFlg = 1 Or apintFcMode = G_CON_FC_MODE_SER Then %>    
                <% If IsNull(aparrRecordTbl(IDX_TANAOROSHI_SUM,vIdx)) Then %>
                <% Else %>
                    <% cwStr(FormatNumber(CDbl(aparrRecordTbl(IDX_TANAOROSHI_SUM,vIdx)) / xKetaNum, xScaleNum, -1, 0, -1)) %>
                <% End If %>
            <% Else %>
                <% If apstrShimeMatsubi < apdateTargetDateTo Then %>
                <span class="forLinkText" onclick="asShowMeisai_TanaoroshiNyuryoku('<%=xDateTo%>','<%=aplngSelKigyoCd%>','<%=aparrRecordTbl(19,vIdx)%>','<%=xBumonCd%>','<%=xShokuzaiCd%>','<%=1%>')">
                    <% If IsNull(aparrRecordTbl(IDX_TANAOROSHI_SUM,vIdx)) Then %>
                        未入力
                    <% Else %>
                        <% cwStr(FormatNumber(CDbl(aparrRecordTbl(IDX_TANAOROSHI_SUM,vIdx)) / xKetaNum, xScaleNum, -1, 0, -1)) %>
                    <% End If %>
                </span>
                <% Else%>
                    <% If IsNull(aparrRecordTbl(IDX_TANAOROSHI_SUM,vIdx)) Then %>
                    <% Else %>
                        <% cwStr(FormatNumber(CDbl(aparrRecordTbl(IDX_TANAOROSHI_SUM,vIdx)) / xKetaNum, xScaleNum, -1, 0, -1)) %>
                    <% End If %>
                <% End If %>
            <% End If %> 
        </label>
    </td>
    <td class="cell_field cell_right" nowrap>
        <label >
            <% cwStr(FormatNumber(CDbl(aparrRecordTbl(IDX_RIRON_ZAIKO_AFTER,vIdx)) / xKetaNum, xScaleNum, -1, 0, -1)) %>
        </label>
    </td>
    <td class="cell_field cell_right" nowrap>
        <label >
            <% If Not IsNull(aparrRecordTbl(IDX_KAITEN_COUNT,vIdx)) Then %>
            <% cwStr(FormatNumber(aparrRecordTbl(IDX_KAITEN_COUNT,vIdx), 1, -1, 0, -1)) %>
            <% End If %>
        </label>
    </td>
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
<input type="hidden" id="hidMeisaiSearchResult" value="<% = apintResultCode %>" />

<%  
Call asCreateHtml_HiddenData()

End Sub
%>
