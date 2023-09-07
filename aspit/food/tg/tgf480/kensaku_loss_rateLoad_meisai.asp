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
<!--#INCLUDE FILE="../tgf480/kensaku_loss_rate_vbs.asp"-->
<!--#INCLUDE FILE="../tgf480/vbs_vbscript_zaikoshokai.asp"-->

<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensaku_loss_rateLoad_meisai.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 16.12.26 ロス率マイナス表示対応 by 鈴木
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Call csCollectOperationLog("検索実行(ロス率)")
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Response.End
    End If
    
    '検索画面での指定条件
    Dim apintShukeiFlg          '集計ﾌﾗｸﾞ
    Dim apintHyojijun           '表示順 
    Dim apintSortMode           'ソート順 昇順or降順
    Dim apintPreMeisaiGyoKbn    '前画面明細行区分
    Dim apintPreMeisaiValueKbn  '前画面明細値区分
    Dim apintPreHyojijun        '前画面表示順 
    Dim apintPreSortMode        '前画面ソート順 昇順or降順

    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName                = apRequestDataMap.GetStr("strLogName")
    apintFcMode                 = apRequestDataMap.GetInt("intFcMode", 0)
    apstrSelKigyoName           = apRequestDataMap.GetStr("selKigyoName")
    apintMeisaiGyoKbn           = apRequestDataMap.GetInt("intMeisaiGyoKbn", P_CON_KBN_MEISAI_GYO_TENPOBUMON)
    apintMeisaiValueKbn         = apRequestDataMap.GetInt("intMeisaiValueKbn", 1) + apRequestDataMap.GetInt("chkKetaFlg", 0)
    apstrShokuzaiCodeFrom       = apRequestDataMap.GetStr("strShokuzaiCodeFrom")
    apstrShokuzaiCodeTo         = apRequestDataMap.GetStr("strShokuzaiCodeTo")
    apstrShokuzaiCode           = apRequestDataMap.GetStr("strShokuzaiCode")
    apintShokuzaiCodeMethod     = apRequestDataMap.GetInt("intShokuzaiCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
    apstrShokuzaiName           = apRequestDataMap.GetStr("strShokuzaiName")
    apintTargetDateKbn          = apRequestDataMap.GetInt("rdoDateMode", 1)
    apdateTargetDateFrom        = cfFormatDateYMD(apRequestDataMap.GetStr("hidTargetDateFrom"))
    apdateTargetDateTo          = cfFormatDateYMD(apRequestDataMap.GetStr("hidTargetDateTo"))
    
    apstrSelShokuzaiBunrui      = apRequestDataMap.GetStrNullToDefault("idDaiChuBunruiSelector","0")
    aplngSelKigyoCd             = apRequestDataMap.GetLng("idKigyoSelector", aplngLogonKigyoCd)
    apstrSelChiku               = apRequestDataMap.GetStrNullToDefault("idChikuSelector","0")
    apstrSelGyotai              = apRequestDataMap.GetStrNullToDefault("idGyotaiSelector","0")
    apstrSelTenpo               = apRequestDataMap.GetStrNullToDefault("idTenpoSelector", "0")
    apstrSelBumon               = apRequestDataMap.GetStrNullToDefault("idBumonSelector", "0")
    apintLossKbn                = apRequestDataMap.GetInt("rdoLossKubun", 0)
    apintHanseihinKbn           = apRequestDataMap.GetInt("rdoHanSeihinKubun", P_CON_HANSEIHIN_KBN_ALL)
    apintDisplayCount           = apRequestDataMap.GetInt("intDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    apblnIsError                = apRequestDataMap.GetBool("blnIsError")
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    apstrExeKickDateTime        = apRequestDataMap.GetStr("strExeKickDateTime")
    apintCurrentPage            = apRequestDataMap.GetInt("intCurrentPage", 1)
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    apintBackFlg                = apRequestDataMap.GetInt("intBackFlg", 0)
    apintShukeiFlg              = apRequestDataMap.GetInt("intShukeiFlg", 0)
    apintHyojijun               = apRequestDataMap.GetInt("intHyojijun", 0)
    apintSortMode               = apRequestDataMap.GetInt("intSortMode", 0)
    apstrKigyoShokuzaiCd        = apRequestDataMap.GetStr("strKigyoShokuzaiCd")
    apintTenpoCd                = apRequestDataMap.GetInt("intTenpoCd", 0)
    apintBumonCd                = apRequestDataMap.GetInt("intBumonCd", 0)
    apstrShimeNengetsu          = apRequestDataMap.GetStr("hidZaikoShimeNengetsu")
    If apintShukeiFlg = 1 Then
        apintPreMeisaiGyoKbn = apintMeisaiGyoKbn
        apintPreMeisaiValueKbn = apintMeisaiValueKbn
        apintPreHyojijun = apintHyojijun
        apintPreSortMode = apintSortMode
    Else
        apintPreMeisaiGyoKbn = apRequestDataMap.GetInt("intPreMeisaiGyoKbn", P_CON_KBN_MEISAI_GYO_TENPOBUMON)
        apintPreMeisaiValueKbn = apRequestDataMap.GetInt("intPreMeisaiValueKbn", 1)
        apintPreHyojijun = apRequestDataMap.GetInt("intPreHyojijun", 1)
        apintPreSortMode = apRequestDataMap.GetInt("intPreSortMode", 1)
    End If
    apintPreCurrentPage         = apRequestDataMap.GetInt("intPreCurrentPage", 1)
    apintPrePreCurrentPage      = apRequestDataMap.GetInt("intPrePreCurrentPage", 1)
    apintPreBackFlg             = apRequestDataMap.GetInt("intPreBackFlg", 0)
    apintLossRateKbn            = apRequestDataMap.GetInt("selLossRateKbn",0)
    If apstrSourceId = "" Or apintPreBackFlg = 0 Or apintBackFlg = 0 Then
        aplngLossRate           = apRequestDataMap.GetLng("lngLossRate",null)
    Else
        aplngLossRate           = null
    End If
    apintLossRateBorderKbn      = apRequestDataMap.GetInt("selLossRateBorderKbn",0)
    apintMinusLossRateFlg       = apRequestDataMap.GetInt("chkMinusLossRateFlg", 1)
    apstrKitenDay               = apRequestDataMap.GetStr("idSelect_Common_KitenDay")
    apintShoriMode              = P_CON_SHORI_MODE_LOSSRATE
    apintResultCode             = G_CON_RESULT_CODE_SUCCESSFUL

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
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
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
    Select Case apintMeisaiGyoKbn
    Case P_CON_KBN_MEISAI_GYO_SHOKUZAI
        '対象店舗情報取得処理
        If Not afGetWorkData_TenpoInfo() Then
            Exit Sub
        End If
    Case P_CON_KBN_MEISAI_GYO_TENPOBUMON
        '対象食材情報取得処理
        If Not afGetWorkData_ShokuzaiInfo() Then
            Exit Sub
        End If
    End Select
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
'*  関数名      : Function afGetWorkDataList_Shokuzai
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
    xSql = afGetSqlLossRate(apintMeisaiGyoKbn, apintMeisaiValueKbn, apintShukeiFlg, cfIIf(apintTenpoCd=0,"",apintTenpoCd), cfIIf(apintTenpoCd=0,"",apintBumonCd), apstrKigyoShokuzaiCd, apintHyojijun, apintSortMode, 1, Session.SessionID, apstrWorkCreateDate, cfGetServerName(), xParameterList) 

    xlngRecordFrom = apintDisplayCount * (apintCurrentPage - 2)
    xPageHoukou = 1

    xResultCode = cfSelectPageData_CPT(xSql, xParameterList, xPageHoukou, apintDisplayCount, xlngRecordFrom, aplngDataCount, aparrRecordTbl, "afGetWorkDataList(kensaku_loss_rateLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case BUTTON_NONE, BUTTON_BACK, BUTTON_BOTH, BUTTON_NEXT
        aplngRecordCnt = aplngDataCount - apintDisplayCount * (apintCurrentPage - 1)
        If apintDisplayCount < aplngRecordCnt Then
            aplngRecordCnt = apintDisplayCount
        End If
    Case SQL_DATA_NONE
        Erase aparrRecordTbl
    Case SQL_DATA_DEL
        apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Set xParameterList = Nothing
        Exit Function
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
                    <% If apintShukeiFlg = 1 Then %>
                    <select id="selMeisaiGyoKbn" onchange="asChangeMeisaiGyoKbn_Search()">
                        <option value="1" <% =cfCompareToSelected(1,apintMeisaiGyoKbn)%>>食材明細</option>
                        <option value="2" <% =cfCompareToSelected(2,apintMeisaiGyoKbn)%>>店舗部門明細</option>
                    </select>
                    <% Else %>
                        <% If apintMeisaiGyoKbn = P_CON_KBN_MEISAI_GYO_SHOKUZAI Then %>
                        食材明細
                        <% Else %>
                        店舗部門明細
                        <% End If %>
                    <input type="hidden" id="selMeisaiGyoKbn" value="<% cwStr(apintMeisaiGyoKbn) %>"/>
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
                <tr>
                    <td nowrap>表示順</td>
                    <td nowrap>：</td>
                    <td nowrap>
                        <select id="selHyojijun_Search">
                            <option value="0" <% =cfCompareToSelected(0,apintHyojijun)%>><% CwStr(cfIIf(apintMeisaiGyoKbn = P_CON_KBN_MEISAI_GYO_SHOKUZAI,"食材コード", "店舗コード"))%></option>
                            <option value="1" <% =cfCompareToSelected(1,apintHyojijun)%>>ロス金額（数）</option>
                            <option value="2" <% =cfCompareToSelected(2,apintHyojijun)%>>ロス率</option>
                            <option value="3" <% =cfCompareToSelected(3,apintHyojijun)%>>出庫金額（数）</option>
                            <option value="4" <% =cfCompareToSelected(4,apintHyojijun)%>>廃棄出庫金額（数）</option>
                            <option value="5" <% =cfCompareToSelected(5,apintHyojijun)%>>棚卸金額（数）</option>
                        </select>
                        <select id ="selSortMode_Search">
                            <option value="0" <% =cfCompareToSelected(0,apintSortMode)%>>昇順</option>
                            <option value="1" <% =cfCompareToSelected(1,apintSortMode)%>>降順</option>
                        </select>
                    </td>
                </tr>
                </table>
            </div>
        </td>
        <td nowrap>
            <div style="margin-top:50px;">
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_REDISPLAY) %>" id="imgBtnReDisplay" onclick="asReDisplay_MeisaiSearch_LossRate(this);" class="img_button" alt="再表示" title="再表示"/>
            </div>
        </td>
    </tr>
    </table>
    
    <% If apintMeisaiGyoKbn = P_CON_KBN_MEISAI_GYO_SHOKUZAI Or  apintMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY Or apintMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY_ROUND Or apintShukeiFlg = 0 Then%>
    <img src="<% cwStr(G_CON_IMG_BTN_ALLDATA_PDF) %>" id="imgBtnAllDataPdf" class="img_button"  alt="全データ出力" title="全データ出力"
     onclick="asAllDataPreview_LossRate()" />
    <%End If%>
    
    <table>
    <tr>
        <td nowrap width="45px">
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV2) %>" id="imgPagePrev2_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る" title="先頭ページに戻る"
             onclick="asReDisplay_MeisaiSearch_LossRate(this);" />
        </td>
        <td nowrap width="45px">
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV) %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る" title="前ページに戻る"
             onclick="asReDisplay_MeisaiSearch_LossRate(this);" />
        </td>
        <td nowrap width="200px" class="cell_center">
            <select id="intCurrentPage" class="selNum4" onchange="asReDisplay_MeisaiSearch_LossRate(this);">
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
             onclick="asReDisplay_MeisaiSearch_LossRate(this);" />
        </td>
        <td nowrap width="45px">
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT2) %>" id="imgPageNext2_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む" title="最終ページに進む"
             onclick="asReDisplay_MeisaiSearch_LossRate(this);" />
        </td>
        <td nowrap width="140px" class="cell_right" style="padding-right: 10px">
            表示件数
            <select id="intMeisaiDisplayCount" onchange="asReDisplay_MeisaiSearch_LossRate(this);">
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
    %>
    </table>
</div>

<input type="hidden" id="hidMeisaiSearchResult" value="0" />
<input type="hidden" id="strLogName" value="<% cwStr(apstrLogName) %>" />
<input type="hidden" id="intFcMode" value="<% cwStr(apintFcMode) %>" />
<input type="hidden" id="strWorkCreateDate"     value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="lngRecordCnt"          value="<% cwStr(aplngRecordCnt) %>" />
<input type="hidden" id="hidCurrentPage"        value="<% cwStr(apintCurrentPage) %>" />
<input type="hidden" id="intDisplayCount"        value="<% cwStr(apintDisplayCount) %>" />
<input type="hidden" id="hidMaxPage"            value="<% cwStr(xMaxPage) %>" />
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
<input type="hidden" id="lngLossRate" name="lngLossRate" value="<% cwStr(apRequestDataMap.GetLng("lngLossRate",null)) %>"/>
<input type="hidden" id="intLossRateBorderKbn" name="intLossRateBorderKbn" value="<% cwStr(apintLossRateBorderKbn) %>"/>
<input type="hidden" id="intLossKubun" name="intLossKubun" value="<% cwStr(apintLossKbn) %>"/>
<input type="hidden" id="intMinusLossRateFlg" name="intMinusLossRateFlg" value="<% cwStr(apintMinusLossRateFlg) %>"/>
<input type="hidden" id="intHanseihinKbn" name="intHanseihinKbn" value="<% cwStr(apintHanseihinKbn) %>"/>
<input type="hidden" id="intHyojijun" name="intHyojijun" value="<% cwStr(apintHyojijun) %>" />
<input type="hidden" id="intSortMode" name="intSortMode" value="<% cwStr(apintSortMode) %>" />
<input type="hidden" id="intShoriMode" name="intShoriMode" value="<% cwStr(apintShoriMode) %>"/>
<input type="hidden" id="intPreMeisaiGyoKbn" name="intPreMeisaiGyoKbn" value="<% cwStr(apintPreMeisaiGyoKbn) %>"/>
<input type="hidden" id="intPreMeisaiValueKbn" name="intPreMeisaiValueKbn" value="<% cwStr(apintPreMeisaiValueKbn) %>"/>
<input type="hidden" id="intPreHyojijun" name="intPreHyojijun" value="<% cwStr(apintPreHyojijun) %>" />
<input type="hidden" id="intPreSortMode" name="intPreSortMode" value="<% cwStr(apintPreSortMode) %>" />
<input type="hidden" id="intPreCurrentPage" name="intPreCurrentPage" value="<% cwStr(apintPreCurrentPage) %>" />
<input type="hidden" id="intPrePreCurrentPage" name="intPrePreCurrentPage" value="<% cwStr(apintPrePreCurrentPage) %>" />
<input type="hidden" id="intPreBackFlg" name="intPreBackFlg" value="<% CwStr(apintPreBackFlg) %>"/>
<input type="hidden" id="intBackFlg" name="intBackFlg" value="<% CwStr(apintBackFlg) %>"/>
<input type="hidden" id="intShukeiFlg" name="intShukeiFlg" value="<% cwStr(apintShukeiFlg) %>"/>
<input type="hidden" id="intTenpoCd" name="intTenpoCd" value="<%  CwStr(apstrTargetTenpoCD) %>"/>
<input type="hidden" id="intBumonCd" name="intBumonCd" value="<%  CwStr(apstrTargetBumonCD) %>"/>
<input type="hidden" id="strKigyoShokuzaiCd" name="strKigyoShokuzaiCd" value="<%  CwStr(apstrTargetShokuzaiCd) %>"/>
<input type="hidden" id="strSourceId" />
<input type="hidden" id="intTargetDateKbn" value="<% cwStr(apintTargetDateKbn) %>"/>
<input type="hidden" id="strTargetDateFrom" value="<% cwStr(apdateTargetDateFrom) %>"/>
<input type="hidden" id="strTargetDateTo" value="<% cwStr(apdateTargetDateTo) %>"/>
<input type="hidden" id="hidZaikoShimeNengetsu" value="<% cwStr(apstrShimeNengetsu) %>" />   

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
    <col width="70px"><%'食材CD/店舗CD%>
    <col width="220px"><%'食材名称/店舗名称%>
    <% If apintMeisaiGyoKbn = P_CON_KBN_MEISAI_GYO_SHOKUZAI Then %>
    <col width="100px"><%'ロス管理区分%>
    <% Else %>
    <col width="80px"><%'部門コード%>
    <col width="100px"><%'部門名%>
    <% End If %>
    <% If apintMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY Or apintMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY_ROUND Then %>
        <% If apintShukeiFlg = 0 Then %>
        <col width="70px"><%'評価単価%>
        <% End If %>
    <% End If %>
    <% If (apintMeisaiGyoKbn = P_CON_KBN_MEISAI_GYO_SHOKUZAI Or apintShukeiFlg = 0) And (apintMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_AMOUNT Or apintMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_AMOUNT_ROUND) Then %>
    <col width="70px"><%'単位%>
    <% End If %>
    <col width="100px"><%'売上%>
    <col width="100px"><%'生産%>
    <col width="100px"><%'廃棄%>
    <col width="100px"><%'棚卸%>
    <col width="100px"><%'出庫金額計%>
    <col width="100px"><%'ロス金額%>
    <col width="*"><%'ロス率%>
</colgroup>
<tr>

    <% If apintMeisaiGyoKbn = P_CON_KBN_MEISAI_GYO_SHOKUZAI Then %>
    <td class="cell_header cell_center" rowspan="2" nowrap>食材コード</td>
    <td class="cell_header cell_center" rowspan="2" nowrap>食材名</td>
    <td class="cell_header cell_center" rowspan="2" nowrap>ロス管理区分</td>
    <% Else %>
    <td class="cell_header cell_center" rowspan="2" nowrap>店舗コード</td>
    <td class="cell_header cell_center" rowspan="2" nowrap>店舗</td>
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
    <td class="cell_header cell_center" colspan="4" nowrap>出庫金額</td>
    <td class="cell_header cell_center" rowspan="2" nowrap>出庫金額計</td>
    <td class="cell_header cell_center" rowspan="2" nowrap>ロス金額</td>
    <% Else %>
    <td class="cell_header cell_center" colspan="4" nowrap>出庫数</td>
    <td class="cell_header cell_center" rowspan="2" nowrap>出庫数計</td>
    <td class="cell_header cell_center" rowspan="2" nowrap>ロス数</td>
    <% End If %>
    <td class="cell_header cell_center" rowspan="2" nowrap>ロス率</td>


</tr>
<tr>
    <td class="cell_header cell_center"  nowrap>売上</td>
    <td class="cell_header cell_center"  nowrap>生産</td>
    <td class="cell_header cell_center"  nowrap>廃棄</td>
    <td class="cell_header cell_center"  nowrap>棚卸</td>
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
    Const IDX_CODE              = 0 '食材CD
    Const IDX_NAME              = 1 '食材名称
    Const IDX_BUMON_CODE        = 2 '部門CD
    Const IDX_BUMON_NAME        = 3 '部門名称
    Const IDX_TANKA             = 4 '単価
    Const IDX_KBN_LOSS_KANRI    = 5 'ロス管理対象区分
    Const IDX_URIAGE_SHUKKO     = 6 '売上出庫計
    Const IDX_SEISAN_SHUKKO     = 7 '生産出庫計
    Const IDX_HAIKI_SHUKKO      = 8 '廃棄出庫計
    Const IDX_TANAOROSHI_SHUKKO = 9 '棚卸出庫計
    Const IDX_SUM_SHUKKO        = 10 '出庫計
    Const IDX_SUM_LOSS          = 11 'ロス計
    Const IDX_RATE_LOSS         = 12 'ロス率
    
    
    Dim xKubun
'   xKubun = aparrRecordTbl(IDX_PROTOTYPE_KUBUN, vIdx)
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
%>
<tr>


    <% If apintMeisaiGyoKbn = P_CON_KBN_MEISAI_GYO_SHOKUZAI Then %>
    <td class="cell_field cell_left" nowrap>
        <span class="forLinkText"  onclick="asMoveMeisai_LossRate('<% cwStr(vIdx) %>')">
            <% cwStr(aparrRecordTbl(IDX_CODE, vIdx)) %>
        </span>    
        <input type="hidden" id="strShokuzaiCode_<% cwStr(vIdx) %>" value="<% cwStr(aparrRecordTbl(IDX_CODE, vIdx)) %>" />
    </td>
    <td class="cell_field cell_left" nowrap>
        <span class="forLinkText" onclick="asMoveMeisai_LossRate('<% cwStr(vIdx) %>')">
            <% cwStr(aparrRecordTbl(IDX_NAME, vIdx)) %>
        </span>     
        <input type="hidden" id="strShokuzaiName_<% cwStr(vIdx) %>" style="width: 215px;" maxlength="30"
         value="<% cwStr(aparrRecordTbl(IDX_NAME, vIdx)) %>" />
    </td>
    <td class="cell_field cell_center" nowrap>
        <% Select Case CInt(aparrRecordTbl(IDX_KBN_LOSS_KANRI, vIdx)) %>
        <% Case P_CON_KBN_LOSS_KANRI_HAIKI_TANAOROSHI %>
           棚卸・廃棄
        <% Case P_CON_KBN_LOSS_KANRI_HAIKI %>
           廃棄のみ
        <% End Select%>
        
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
        <span class="forLinkText" onclick="asMoveMeisai_LossRate('<% cwStr(vIdx) %>')">
            <% cwStr(aparrRecordTbl(IDX_BUMON_CODE,vIdx)) %>
            <input type="hidden" id="intBumonCode_<% cwStr(vIdx) %>" value="<% cwStr(aparrRecordTbl(IDX_BUMON_CODE,vIdx)) %>" />
        </span>
    </td>
    <td class="cell_field cell_left" nowrap>
        <span class="forLinkText" onclick="asMoveMeisai_LossRate('<% cwStr(vIdx) %>')">
            <% cwStr(aparrRecordTbl(IDX_BUMON_NAME,vIdx)) %>
        </span>
    </td>    
    <% End If %>
    <% If apintMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY Or apintMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY_ROUND Then %>
        <% If apintShukeiFlg = 0 Then %>
        <td class="cell_field cell_right" nowrap>
            <% cwStr(FormatNumber(aparrRecordTbl(IDX_TANKA,vIdx), 2, -1, 0, -1)) %>
        </td>
        <% End If %>
    <% End If %>
    <% If (apintMeisaiGyoKbn = P_CON_KBN_MEISAI_GYO_SHOKUZAI Or apintShukeiFlg = 0) And (apintMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_AMOUNT Or apintMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_AMOUNT_ROUND) Then %>
    <td class="cell_field cell_center" nowrap>
        <% cwStr(aparrRecordTbl(IDX_TANKA, vIdx)) %>
    </td>
    <% End If %>
    <td class="cell_field cell_right" nowrap>
        <label >
            <% cwStr(FormatNumber(CDbl(aparrRecordTbl(IDX_URIAGE_SHUKKO, vIdx)) / xKetaNum, xScaleNum, -1, 0, -1)) %>
        </label>
    </td>
    <td class="cell_field cell_right" nowrap>
        <label >
            <% If Not IsNull(aparrRecordTbl(IDX_SEISAN_SHUKKO,vIdx)) Then %>
            <% cwStr(FormatNumber(CDbl(aparrRecordTbl(IDX_SEISAN_SHUKKO, vIdx)) / xKetaNum, xScaleNum, -1, 0, -1)) %>
            <% End If %>
        </label>
    </td>
    <td class="cell_field cell_right" nowrap>
        <label >
            <% cwStr(FormatNumber(CDbl(aparrRecordTbl(IDX_HAIKI_SHUKKO, vIdx)) / xKetaNum, xScaleNum, -1, 0, -1)) %>
        </label>
    </td>
    <td class="cell_field cell_right" nowrap>
        <label >
            <% cwStr(FormatNumber(CDbl(aparrRecordTbl(IDX_TANAOROSHI_SHUKKO, vIdx)) / xKetaNum, xScaleNum, -1, 0, -1)) %>
        </label>
    </td>
    <td class="cell_field cell_right" nowrap>
        <label >
            <% cwStr(FormatNumber(CDbl(aparrRecordTbl(IDX_SUM_SHUKKO, vIdx)) / xKetaNum, xScaleNum, -1, 0, -1)) %>
        </label>
    </td>
    <td class="cell_field cell_right" nowrap>
        <label >
            <% cwStr(FormatNumber(CDbl(aparrRecordTbl(IDX_SUM_LOSS, vIdx)) / xKetaNum, xScaleNum, -1, 0, -1)) %>
        </label>
    </td>
    <td class="cell_field cell_right" nowrap>
        <label >
            <% If Not IsNull(aparrRecordTbl(IDX_RATE_LOSS,vIdx)) Then %>
            <% cwStr(FormatNumber(aparrRecordTbl(IDX_RATE_LOSS, vIdx), 1, -1, 0, -1)) %>
            ％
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
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(apintResultCode) %>" />
<%  
End Sub
%>
