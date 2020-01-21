<!-- meisai_ajax_serch_html.asp -->

<%
Response.Charset = "Shift_JIS"

Sub asCreateHtml_Meisai_Search()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search()
'*  機能概要    :
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.9.11  新規作成 by 原田
'*              : Rev 14.8.25  店舗別食材取扱終了設定の追加 by 吉村
'************************************************************************

    '検索条件部
    Call asCreateHtml_Meisai_Search_Jyoken()
    
    %>
<div id="idDisplayMeisaiDiv">
    <%
    '明細表示部
    Call asCreateHtml_Meisai_Search_Main()
    %>
</div>
<%
End Sub
%>

<%
Sub asCreateHtml_Meisai_Search_Jyoken()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search_Jyoken()
'*  機能概要    : 検索条件表示部
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.9.11  新規作成 by 原田
'************************************************************************
    Dim xDate
    
    If agstrLastUpdateDate <> "0/00/00 00:00:00" Then
        xDate = Year(agstrLastUpdateDate) & "年" & Month(agstrLastUpdateDate) & "月" & Day(agstrLastUpdateDate) & "日 (" & WeekDayName(Weekday(agstrLastUpdateDate), True) & ")"
    Else xDate = "指定無し"
    End If
    
%>
<div id="idDisplayJyokenDiv" class="divKensakuFrame" style="width:800px;">
    <table style="width:100%;">
    <colgroup>
        <col width="13%" />
        <col width="3%" />
        <col width="25%" />
        <col width="8%" />
        <col width="3%" />
        <col width="25%" />
    </colgroup>
    <% If apstrComType <> CON_TENPO THEN %>
    <tr>
        <td class="cell_left">発注分類設定単位</td>
        <td class="cell_center">：</td>
        <td class="cell_left"><%= cfIIf(agintUnit = 1, "業態", "店舗") %></td>
        <td class="cell_left"><%= cfIIf(apstrComType = CON_SIIRE, "企業名", "") %></td>
        <td class="cell_center"><%= cfIIf(apstrComType = CON_SIIRE, "：", "") %></td>
        <td class="cell_left"><%= cfIIf(apstrComType = CON_SIIRE, agstrKigyoNm, "") %></td>
    </tr>
    <% End If %>
    <tr>
        <td class="cell_left"><%= cfIIf(agintUnit = 1, "業態名", "店舗名") %></td>
        <td class="cell_center">：</td>
        <td class="cell_left"><%= cfIIf(agintUnit = 1, agstrGyotaiNm, agstrTenpoNm) %></td>
        <td class="cell_left">発注分類</td>
        <td class="cell_center">：</td>
        <td class="cell_left"><%= cfIIf(agintUnit = 1, agstrHacchuGyotaiNm, agstrHacchuTenpoNm) %></td>
    </tr>
    <tr>
        <!-- 大分類名 -->
        <td class="cell_left">大分類名</td>
        <td class="cell_center">：</td>
        <% If agDaibunruiArr(0) = 0 Then %>
            <td class="cell_left">選択無し</td>
        <% Else %>
            <td class="cell_left"><%= agstrDaiBunruiNm%><%If Ubound(agDaibunruiArr) <> 0 Then%>&nbsp 他<%= Ubound(agDaibunruiArr) %>項目<%End If%></td>
        <% End If %>
        
        <!-- 中分類名 -->
        <td class="cell_left">中分類名</td>
        <td class="cell_center">：</td>
        <% If agChubunruiArr(0) = 0 Then %>
            <td class="cell_left">選択無し</td>
        <% Else %>
            <td class="cell_left"><%= agstrChuBunruiNm%><%If Ubound(agChubunruiArr) <> 0 Then%>&nbsp 他<%= Ubound(agChubunruiArr) %>項目<%End If%></td>
        <% End If %>
    </tr>
    <tr>
        <!-- 仕入先名 -->
        <td class="cell_left">最終更新日</td>
        <td class="cell_center">：</td>
        <td class="cell_left"><%= xDate %></td>
        
        <!-- 仕入先ﾛｸﾞｲﾝ時 -->
        <% If apstrComType = CON_SIIRE Then %>
            <td class="cell_left"></td>
            <td class="cell_center"></td>
            <td class="cell_left"></td>
        <!-- 仕入先以外 -->
        <% Else %>
            <td class="cell_left">仕入先名</td>
            <td class="cell_center">：</td>
            <% If agShiiresakiArr(0) = 0 Then %>
                <td class="cell_left">選択無し</td>
            <% Else %>
                <td class="cell_left"><%= agstrShiiresakiNm%><%If Ubound(agShiiresakiArr) <> 0 Then%>&nbsp 他<%= Ubound(agShiiresakiArr) %>仕入先<%End If%></td>
            <% End If%>
        <% End If %>
    </tr>
    <tr>
        <td class="cell_left">取扱食材</td>
        <td class="cell_center">：</td>
        <td class="cell_left"><%= agintFoodNm %></td>
        <td class="cell_left">登録状況</td>
        <td class="cell_center">：</td>
        <td class="cell_left"><%= agintStatusNm %></td>
    </tr>
    </table>
</div>
<%
End Sub
%>

<%
Sub asCreateHtml_Meisai_Search_Main()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search_Header()
'*  機能概要    : 明細ヘッダ部
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.9.11  新規作成 by 原田
'*              : Rev 14.7.11  優先順位非活性時背景色を灰色に変更 by 福岡
'*              : Rev 14.10.2  表示順に「優先順位」を追加 by 森川
'*              : Rev 16.11.24 No.16_062 オーダーブックマスタ画面での店舗別取扱終了食材の確認 by 力久
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'************************************************************************
    Dim xPage               '現在ページ
    Dim xPageMax            '総ページ数
    Dim xstrSelectKey       '対象行のキー項目(カンマ区切り)
    Dim xblnNextBtn         '次ページボタン制御用
    Dim xblnBackBtn         '前ページボタン制御用
    Dim xSentakuChecked     '選択のチェック選択用
    Dim xColor              '色設定の選択用
    Dim xCsvFood            '食材CD(コンマ区切りのデータ)
    Dim xColorCd            'カラーコード
    Dim xYuusen             '優先順位
    Dim xKassei             '活性非活性 制御用
    Dim xYuusenDis          '優先順位制御
    Dim xYuusenBgColor      '優先順位背景色設定
    Dim xCheckDisa          '選択活性・非活性
    xCheckDisa = ""
    Dim xBgColor
    Dim xClass
    Dim xGrayFlg
    Dim xToday
    Dim xdateEndDate_Hacchu_Edit
    Dim xstrSelected
    Dim xIdx
    
    Dim aparrDisplayCount(6)    '-- 表示件数セレクト
    aparrDisplayCount(0) = 5
    aparrDisplayCount(1) = 10
    aparrDisplayCount(2) = 15
    aparrDisplayCount(3) = 20
    aparrDisplayCount(4) = 25
    aparrDisplayCount(5) = 50
    aparrDisplayCount(6) = 100


    ' 現在ページ
    xPage = apstrRcdNumber/agListMax + 1
    
    ' 総ページ数
    xPageMax = (apRecdCount + agListMax - 1) \ agListMax
    
    'ページ判定処理
    Select Case apintResult
    case BUTTON_NONE
    '初回検索時,残りデータ無しの処理
        xblnNextBtn="display:none;"
        xblnBackBtn="display:none;"
    Case BUTTON_BACK
    '最後のページのときの処理
        xblnNextBtn="display:none;"
        xblnBackBtn=""
    Case BUTTON_BOTH
    '途中のページのときの処理
        xblnNextBtn=""
        xblnBackBtn=""
    Case BUTTON_NEXT
    '最初のページのときの処理
        xblnNextBtn=""
        xblnBackBtn="display:none;"
    End Select
    
    If apRecdCount = 0 Then
        '表示対象データ無し時
        xblnNextBtn="display:none;"
        xblnBackBtn="display:none;"
    End If
    
    xToday = cfFormatDateYMD(Now)
%>

<div id="divPatternPageButtons" style="margin-top:5px">
    <table style="width:880px;">
    <colgroup>
        <col width="90">    <!--全選択-->
        <col width="90">    <!--全選択解除-->
        <col width="50">    <!--最初へ-->
        <col width="50">    <!--前へ-->
        <col width="auto">  <!--ページセレクト-->
        <col width="50">    <!--次へ-->
        <col width="50">    <!--最後へ-->
        <col width="auto">  <!--件数セレクト-->
        <col width="90">    <!--選択分/未選択分-->
        <col width="90">    <!--全項目表示-->
    </colgroup>
    <tr>
        <td>
            <img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL %>" name="imgAllCheck" alt="全選択" class="img_button"></td>
        <td>
            <img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" name="imgNoAllCheck" alt="全選択解除" class="img_button"></td>
        <td>
            <img src="<%= G_CON_IMG_BTN_PAGE_PREV2 %>" class="img_button" name="imgFirstPage" alt="先頭ページに戻る" style="<%= xblnBackBtn%>"></td>
        <td>
            <img src="<%= G_CON_IMG_BTN_PAGE_PREV %>" class="img_button" name="imgPrevPage" alt="前ページに戻る" style="<%= xblnBackBtn%>"></td>
        <td class="cell_center">
            <select id="selPage" name="selPage"  onchange="asMeisaiSearch('3','<%=P_CON_WK_UPDATE%>',$('#hidSentaku_Flg').val(),(this.value)*$('#selKensu').val(),'2','0')">
<%
                For xIdx = 1 To xPageMax
                    xstrSelected = ""
                    If xIdx = CLng(xPage) Then
                        xstrSelected = "selected"
                    End If
%>
                    <option value="<%= xIdx %>" <%=xstrSelected%>><%= xIdx %></option>
<%
                Next
%>
            </select> / <%=xPageMax%>ページ&nbsp（<%=apRecdCount%>件）</td>
        <td>
            <img src="<%= G_CON_IMG_BTN_PAGE_NEXT %>" class="img_button" name="imgNextPage" alt="次ページに進む" style="<%=xblnNextBtn%>"></td>
        <td>
            <img src="<%= G_CON_IMG_BTN_PAGE_NEXT2 %>" class="img_button" name="imgLastPage" alt="最終ページに進む" style="<%=xblnNextBtn%>"></td>
        <td class="cell_center">
            <select id="selKensu" name="selHyojiKensu"  onchange="asMeisaiSearch('0', '<%=P_CON_WK_UPDATE%>', $('#hidSentaku_Flg').val(),'','2','0');">
<%
                For xIdx = 0 To Ubound(aparrDisplayCount)
                    xstrSelected = ""
                    If CInt(agListMax) = CInt(aparrDisplayCount(xIdx)) Then
                        xstrSelected = "selected"
                    End If
%>
                    <option value="<%=aparrDisplayCount(xIdx)%>" <%=xstrSelected%>><%=aparrDisplayCount(xIdx)%></option>
<%
                Next
%>
            </select>&nbsp;件表示</td>
            
        <td id="idCheakSelect">
            <img src="<%= P_CON_IMG_SELECT_PART %>"  class="img_button" name="imgCheakSelect" alt="選択分">
        </td>
        <td id="idNoCheakSelect" style="display:none">
            <img src="<%= P_CON_IMG_NO_SELECT_PART %>"  class="img_button" name="imgNoCheakSelect" alt="未選択分">
        </td>
        <td>
            <img src="<%= P_CON_IMG_ALL_PART %>" class="img_button" name="imgAllSelect" alt="全件">
        </td>
    </tr>
</table>
</div>
<% If apstrComType = CON_SIIRE And agintUnit = P_CON_UNIT_TENPO Then %>
<div id="divMeisaiDate" class="clearfix">
    <table id="tableMeisaiDate" class="tbl_radius tbl_shadow tbl_border right" style="width: 240px;">
    <tr>
        <td class="common_search_cell_header cell_center" nowrap>
            <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'EndDate_Setting_Meisai')">
                店舗別取扱終了日設定用
            </span>
        </td>
    </tr>
    <tr>
        <td class="cell_field left">
            <select id="dateMeisaiDate_Y" aspitdate="true">
                <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(xToday), NULL) %>
            </select>年
            <select id="dateMeisaiDate_M" aspitdate="true">
                <% Call csMakeNumberList(1, 12, 2, cfMonth(xToday), NULL) %>
            </select>月
            <select id="dateMeisaiDate_D" aspitdate="true">
                <% Call csMakeNumberList(1, 31, 2, cfDay(xToday), NULL) %>
            </select>日
            <span id="dateMeisaiDate_W">　</span>
            <img name="imgMeisaiDate_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
        </td>
    </tr>
    </table>
</div>
<% End If %>

<div id="idDisplayMeisai" style="margin-top:5px">
    <table id="tableDisplayMeisai" class="tbl_radius tbl_shadow tbl_border" style="width:auto">
        <!-- ヘッダ部 -->
        <tr>
            <td class="common_search_cell_header cell_center" nowrap>大分類名</td>
            <td class="common_search_cell_header cell_center" nowrap>中分類名</td>
            <td class="common_search_cell_header cell_center" nowrap>食材コード</td>
            <td class="common_search_cell_header cell_center" nowrap>食材名</td>
            <td class="common_search_cell_header cell_center" nowrap>規格</td>
            <td class="common_search_cell_header cell_center" nowrap>選択</td>
            <td class="common_search_cell_header cell_center" nowrap>優先順位</td>
            <td class="common_search_cell_header cell_center" nowrap>仕入先名</td>
            <td class="common_search_cell_header cell_center" nowrap>色設定</td>
            <% If apstrComType = CON_SIIRE Then %>
            <td class="common_search_cell_header cell_center" nowrap>承認</td>
            <% End If %>
            <% If apstrComType = CON_SIIRE Or (apstrComType = CON_HONBU And agintUnit = P_CON_UNIT_GYOTAI) Then %>
            <td class="common_search_cell_header cell_center" nowrap>
                <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'EndDate_Hacchu_Shiiresaki_Orderbook')">
                    店舗別取扱終了日
                </span>
            </td>
            <% End If %>
        </tr>
        
        <!-- データ部 -->
        <%
    If apRecdCount <> 0 Then
        '活性非活性
        xKassei = cfIIf((apstrComType = CON_TENPO AND apintOB <> "0") OR (apstrComType = CON_SIIRE AND ( apintOB <> "0" AND apintOB <> "1")), "disabled", "")
        For xIdx = 0 To ubound(apResultTbl,2)
            xCheckDisa = ""
            xYuusenDis = ""
            '選択
            If apResultTbl(P_CON_COL_SELECTION,xIdx) = "0" Then
                xSentakuChecked = ""
                xYuusen         = ""
            Else
                xSentakuChecked = " checked "
                xYuusen         = cfIIf(apResultTbl(P_CON_COL_PRIORITY,xIdx) = "9999", "", apResultTbl(P_CON_COL_PRIORITY,xIdx))
            End If
            
            '優先順位活性非活性
            xYuusenDis = cfIIf(apintYuusen = 1, "", "disabled")
            
            '■オーダブック制御
            If (apstrComType = CON_TENPO AND apintOB = "1")  Then
                'ログインユーザが「店舗」でオーダーブック制御区分が1(1:削除のみ可)の場合
                xYuusenDis = "disabled"
                If xSentakuChecked = "" Then
                    xCheckDisa = "disabled"
                End If
            ElseIf (apstrComType = CON_TENPO AND not apintOB = "0" AND Not apintOB = "1")  Then
                'ログインユーザが「店舗」でオーダーブック制御区分が0,1以外(全て不可)の場合
                xCheckDisa = "disabled"
                xYuusenDis = "disabled"
            ElseIf (apstrComType = CON_SIIRE AND apintOB = "1" AND xSentakuChecked = " checked ") Then
                'ログインユーザが「仕入先」でオーダーブック制御区分が1(1:追加のみ可)の場合
                xCheckDisa = "disabled"
            ElseIf (apstrComType = CON_SIIRE AND not apintOB = "0" AND not apintOB = "1") Then
                'ログインユーザが「仕入先」でオーダーブック制御区分が0,1以外(全て不可)の場合
                xCheckDisa = "disabled"
                xYuusenDis = "disabled"
            Else
                xCheckDisa = ""
            End If
            If xYuusenDis = "" Then
                xYuusenBgColor = ""
            Else
                xYuusenBgColor = "background:silver;"
            End If
            '取扱終了日が過ぎている場合は背景色をグレーにする
            If apResultTbl(P_CON_COL_USE_ENDDAY,xIdx) < LEFT(agstrSysDate,10) Then
                xBgColor = "style='background-color:DarkGray; border:1px black solid; border-color:lightgray; padding: 5px'"
                xClass   = ""
                xGrayFlg = 1
            Else
                xBgColor = ""
                xClass   = "cell_field"
                xGrayFlg = 0
            End If
            xdateEndDate_Hacchu_Edit = ""
            If apstrComType = CON_SIIRE And agintUnit = P_CON_UNIT_TENPO Then
                xdateEndDate_Hacchu_Edit = afFormat_Date(apResultTbl(P_CON_COL_TENPO_ENDDAY, xIdx))
            End If
        %>
        <tr>
            <!--大分類名称-->
            <td class="<%=xClass%>" align="left" <%=xBgColor%> nowrap>
                <%= apResultTbl(P_CON_COL_DAIBUNRUI_NM,xIdx) %>
                <input type="hidden" id="hidMeisaiMain_Code_<% = xIdx %>" value="<% = apResultTbl(P_CON_COL_CODE, xIdx) %>" />
            </td>
            <!--中分類名称-->
            <td class="<%=xClass%>" align="left" <%=xBgColor%> nowrap>
                <%= apResultTbl(P_CON_COL_CHUBUNRUI_NM,xIdx) %>
            </td>
            <!--食材コード-->
            <td class="<%=xClass%>" align="left" <%=xBgColor%> nowrap>
                <%= apResultTbl(P_CON_COL_FOOD_CD,xIdx) %>
                <input type="hidden" id="hidMeisaiMain_ShokuzaiCd_<% = xIdx %>" value="<% = apResultTbl(P_CON_COL_FOOD_CD, xIdx) %>" />
            </td>
            <!--食材名称-->
            <td id="idBackColor_<%= xIdx %>" align="left"
            <%  If apResultTbl(P_CON_COL_COLOR_CD,xIdx) = "0" Then %>
             class="<%=xClass%>" <%=xBgColor%>
            <%  Else %>
             style="background-color:<%= apResultTbl(P_CON_COL_COLOR_CD, xIdx) %>; border:1px black solid; border-color:lightgray; padding: 5px"
            <%  End If %>
             nowrap>
                <% If apResultTbl(P_CON_COL_USE_ENDDAY,xIdx) <> "9999/99/99" Then %>
                <%= "[終売日：" & RIGHT(apResultTbl(P_CON_COL_USE_ENDDAY,xIdx),5) & "] " %>
                <% End If %>
                <%= apResultTbl(P_CON_COL_FOOD_NM,xIdx) %>
            </td>
            <!--規格-->
            <td class="<%=xClass%>" align="center" <%=xBgColor%> nowrap>
                <%= apResultTbl(P_CON_COL_STANDARD,xIdx) %> 
            </td>
            <!--選択-->
            <td class="<%=xClass%>" align="center" <%=xBgColor%> nowrap>
                <input type="checkbox" name="chkSelection" id="chkSelection_<%= xIdx %>" value="1" <%= xSentakuChecked %> <%= xCheckDisa %>> 
            </td>
            <!--優先順位-->
            <td class="<%=xClass%>" align="center" <%=xBgColor%> nowrap>
                <input type="text" id="txtPriority_<%= xIdx %>" value="<%= xYuusen %>"
                 style="HEIGHT: 20px; WIDTH: 73px; ime-mode: disabled; text-align:right;<%=xYuusenBgColor%>" maxlength="4" <%= xYuusenDis %>>
            </td>
            <!--仕入先名称-->
            <td class="<%=xClass%>" align="left" <%=xBgColor%> nowrap>
                <%= apResultTbl(P_CON_COL_SHIIRESAKI_NM,xIdx) %>
            </td>
            <!--色設定-->
            <td class="<%=xClass%>" align="center" <%=xBgColor%> nowrap>
                <% If xKassei = "" Then %>
                <img src="<%= P_CON_IMG_COLOR_SETUP %>" name="btnColor" id="idColor_<%= xIdx %>" style="cursor: pointer;" onclick="afShowColorLayer(<%= xIdx %>);">
                <% Else %>
                <img src="<%= P_CON_IMG_COLOR_SETUP_DIS %>" name="btnColor" id="idColor_<%= xIdx %>" style="cursor: pointer;" onclick="afShowColorLayer(<%= xIdx %>);">
                <% End If %>
            </td>
            <% If apstrComType = CON_SIIRE Then %>
            <!--承認-->
            <td class="<%=xClass%>" align="center" <%=xBgColor%> nowrap>
                <% IF CINT(apResultTbl(P_CON_COL_SHOUNIN,xIdx)) = 0 Then %>
                未承認
                <% End If %>
            </td>
            <!--店舗別取扱終了日-->
            <td class="<%=xClass%>" align="center" <%=xBgColor%> nowrap>
                <table style="width:100%">
                <tr>
                    <td class="cell_left" style="width:65px" nowrap>
                        <% Select Case agintUnit %>
                        <% Case P_CON_UNIT_GYOTAI %>
                        <img src="<% = G_CON_IMG_BTN_SEPARATE_SETTING %>" id="imgSettingEndDate_Hacchu_Open_<% = xIdx %>" name="imgSettingEndDate_Hacchu_Open"
                         class="img_button" alt="個別設定" title="個別設定" onclick="asShowLayerEndDate(this, <% = xIdx %>);"
                         />
                        <% Case P_CON_UNIT_TENPO %>
                        <img src="<% = G_CON_IMG_BTN_SUB_SETTING %>" id="imgSettingEndDate_Hacchu_Set_<% = xIdx %>" name="imgSettingEndDate_Hacchu_Set"
                         class="img_button" alt="設定" title="設定"
                         onclick="asSetEndDate(this, <% = xIdx %>);" style="display:<% = cfIIf(xdateEndDate_Hacchu_Edit = "", "inline", "none") %>"
                         />
                        <img src="<% = G_CON_IMG_BTN_CLEAR_MEDIUM %>" id="imgSettingEndDate_Hacchu_Clear_<% = xIdx %>" name="imgSettingEndDate_Hacchu_Clear"
                         class="img_button" alt="クリア" title="クリア"
                         onclick="asClearEndDate(this, <% = xIdx %>);" style="display:<% = cfIIf(xdateEndDate_Hacchu_Edit = "", "none", "inline") %>"
                         />
                        <% End Select %>
                    </td>
                    <td class="cell_center" nowrap>
                        <% Select Case agintUnit %>
                        <% Case P_CON_UNIT_GYOTAI %>
                        <span id="lblEndDate_Hacchu_<% = xIdx %>"><% = apResultTbl(P_CON_COL_TENPO_ENDDAY, xIdx) %></span>
                        <% Case P_CON_UNIT_TENPO %>
                        <span id="lblEndDate_Hacchu_<% = xIdx %>"><% = xdateEndDate_Hacchu_Edit %></span>
                        <% End Select %>
                    </td>
                </tr>
                </table>
            </td>
            <% End If %>            
            <% If apstrComType = CON_HONBU And agintUnit = P_CON_UNIT_GYOTAI Then %>
            <!--店舗別取扱終了日-->
                <td class="<%=xClass%>" align="center" <%=xBgColor%> nowrap>
                    <table style="width:100%">
                    <tr>
                        <td class="cell_left" nowrap>
                            <% If CLng(apResultTbl(P_CON_COL_TENPO_ENDDAY_COUNT, xIdx)) <> 0 Then %>
                            <div  style="float:left;">
                            <img src="<%cwStr(G_CON_IMG_BTN_CONFIRM_SEPARATE_SETTING) %>" id="imgConfirmSettingEndDate_Hacchu_Open_<%cwStr(xIdx) %>" name="imgConfirmSettingEndDate_Hacchu_Open"
                             class="img_button" alt="個別設定確認" title="個別設定確認" onclick="asShowLayerEndDate(this, <%cwStr(xIdx) %>);"
                             /></div>
                            <div  style="float:right;padding-top:6px;">
                            　<%cwStr(CLng(apResultTbl(P_CON_COL_TENPO_ENDDAY_COUNT, xIdx))) %>店舗設定有
                            </div>
                            <% End If %>
                        </td>
                    </tr>
                    </table>
                </td>
            <% End If %>

            <%'画面表示の確認データ%>
            <input type="hidden" id="hidDispPriority_<%= xIdx %>" value="<%= xYuusen %>">
            <input type="hidden" id="hidDispSelection_<%= xIdx %>" value="<%= apResultTbl(P_CON_COL_SELECTION, xIdx) %>">
            <input type="hidden" id="hidDispColor_<%= xIdx %>" value="<%= apResultTbl(P_CON_COL_COLOR, xIdx) %>">
            <input type="hidden" id="hidColor_<%= xIdx %>" value="<%= apResultTbl(P_CON_COL_COLOR, xIdx) %>">
            <% If apstrComType = CON_SIIRE Then %>
            <input type="hidden" id="hidDispEndDate_<%= xIdx %>" value="<%= xdateEndDate_Hacchu_Edit %>">
            <input type="hidden" id="hidEndDate_<%= xIdx %>" value="<%= xdateEndDate_Hacchu_Edit %>">
            <% End If %>
            <input type="hidden" id="hidGrayFlg_<%= xIdx %>" value="<%= xGrayFlg %>">
        </tr>
        <%
            If xIdx > 0 Then
                xCsvFood  = xCsvFood & ","
            End If
            xCsvFood  = xCsvFood  & apResultTbl(P_CON_COL_FOOD_CD, xIdx)
        Next
    End If
    %>
    </table>
    <input type="hidden"  name="hidRcdNumber"   value="<%= apstrRcdNumber%>">                      <!--検索開始位置-->
    <input type="hidden"  name="hidHyojiKensu"  value="<%= agListMax%>">                           <!--表示件数-->
    <input type="hidden"  name="hidMaxpage"     value="<%= xPageMax%>">                            <!--総ページ数-->
    <input type="hidden"  name="hidRcdCnt"      value="<%= apRecdCount%>">                         <!--総レコード数-->
    <input type="hidden"  id="hidPageIndex"     value="<%= xPage%>">                               <!--現ページ-->
    <input type="hidden" id="hidChangeKubun">                                                      <!--選択・優先順位に変更のある箇所-->
    <input type="hidden" id="hidCsvFoodCode" value="<%=xCsvFood %>">                               <!--ワーク登録用の食材CD-->
    <input type="hidden" id="hidChkSelection">                                                     <!--ワーク展開時の選択-->
    <input type="hidden" id="hidTxtPriority">                                                      <!--ワーク展開時の優先順位-->
    <input type="hidden" id="hidIntColor">                                                         <!--ワーク展開時の表示色-->
    <input type="hidden" id="hidEndDate">                                                          <!--ワーク展開時の店舗別取扱終了日-->
    <input type="hidden" id="hidTime" value="<%= agstrSysDate %>">                                 <!--ワーク登録用の作成日時-->
    <input type="hidden"  id="hidChangeEvent" value=0 />                                           <!--onchangeイベント無効化-->
    <input type="hidden" id="hidOrder" value="<%=agintOrder %>">                                   <!--検索時に指定した表示順-->
    <input type="hidden" id="hidOrder_Priority" value="<%=cfIIf(agblnOrder_Priority,1,0) %>">      <!--優先順位順に表示するか-->
    <input type="hidden" id="hidStatus" value="<%=agintStatus %>">                                 <!--検索時に指定した登録状況-->
    <input type="hidden" id="hidUnit" value="<%cwStr(agintUnit) %>">                               <!--検索時に指定した設定単位-->
    <input type="hidden" id="hidintGyotai" value="<%cwStr(agintGyoutaiTenpoCd) %>">                <!--検索時に指定した業態CD-->
    <input type="hidden" id="hidstrGyotaiNm" value="<%cwStr(agstrGyotaiNm) %>">                    <!--検索時に指定した業態名称-->
    <input type="hidden" id="hidintTenpo" value="<%cwStr(agstrGyoutaiTenpoIndex) %>">              <!--検索時に指定した店舗CD-->
    <input type="hidden" id="hidstrTenpoNm" value="<%cwStr(agstrTenpoNm) %>">                      <!--検索時に指定した店舗名称-->
    <input type="hidden" id="hidintHacchuGyotai" value="<%cwStr(agintHacchuGyotaiCd) %>">          <!--検索時に指定した発注業態CD-->
    <input type="hidden" id="hidstrHacchuGyotaiNm" value="<%cwStr(agstrHacchuGyotaiNm) %>">        <!--検索時に指定した発注業態名称-->
    <input type="hidden" id="hidintHacchuTenpo" value="<%cwStr(agintHacchuTenpoCd) %>">            <!--検索時に指定した発注店舗CD-->
    <input type="hidden" id="hidstrHacchuTenpoNm" value="<%cwStr(agstrHacchuTenpoNm) %>">          <!--検索時に指定した発注店舗名称-->
    <input type="hidden" id="hidKigyo" value="<%cwStr(aglngKigyoCd) %>">                           <!--検索時に指定した企業CD-->
    <input type="hidden" id="hidKigyoNm" value="<%cwStr(agstrKigyoNm) %>">                         <!--検索時に指定した企業名称-->
</div>
<!--表示順-->

<div style="margin-top:8px; margin-left:10px; width:1160px;" align="left">
<% If agintOrder = P_CON_ORDER_CD Then %>（表示順：<%=cfIIf(agblnOrder_Priority,"優先順位,","") %>大分類コード,中分類コード,食材コード）
<% Else %>（表示順：<%=cfIIf(agblnOrder_Priority,"優先順位,","") %>食材カナ名称）
<% End If %>
</div>

<%
End Sub


Function afFormat_Date(ByVal vValue)
'************************************************************************
'*  関数名      : Function afFormat_Date()
'*  機能概要    : 日付をフォーマットして返却する
'*  引数        : ByVal vValue
'*  戻り値      : フォーマット済み日付
'*  備考        : 
'*  更新履歴    : Rev 14.8.25  店舗別食材取扱終了設定の追加 by 吉村
'************************************************************************
	If vValue = "0000/00/00" Or vValue = "9999/99/99" Then
		afFormat_Date = ""
	Else
		afFormat_Date = cfHtmlEncode(vValue)
	End If
End Function
%>
