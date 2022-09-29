<%@ Language=VBScript %>
<% Option Explicit %>
<!-- shiwakeConfig_loadConfig.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->	
<!--#INCLUDE FILE="../tsf230/common_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : shiwakeConfig_loadConfig.asp
'*  機能概要    : 売上・小口現金仕訳設定 設定一覧レイヤ
'*  備考        :
'*  更新履歴    : Rev 22.9.22  V2A9-359 仕訳データダウンロード機能の追加（s-1157） by 吉村
'************************************************************************
'TODO: 後で考える
    
    '--------------------------------------------------
    ' HTML作成
    '--------------------------------------------------
    Call asCreateHtml()

Sub asCreateHtml()
'************************************************************************
'*  関数名      : Function asCreateHtml()
'*  機能概要    : HTMLを作成する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 22.9.22  V2A9-359 仕訳データダウンロード機能の追加（s-1157） by 吉村
'************************************************************************
Dim xIdx
    'HTML作成
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<div class="common_search_div_title">
    <div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
    <div style="float: left;">売上・小口現金仕訳設定（設定一覧）</div>
    <img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="PopupCloser img_right img_button" onclick="cfClosePopupAtLevel(1);" />
    <div style="clear:both;"></div>
</div>
<div id="divShiwakeConfig_ConfigTargetContainer">
    <table id="tblShiwakeConfig_ConfigTarget" class="tbl_shadow tbl_border">
    <tr>
        <td class="cell_header cell_left" colspan="3">企業基本設定</td>
    </tr>
    <tr>
        <td class="cell_header cell_left">売上データの出力</td>
        <td class="cell_field cell_left">
            <label for="rdoOutputType_<% cwStr(P_CON_OUTPUT_TYPE_MULTI) %>">
                <input type="radio" name="rdoOutputType" id="rdoOutputType_<% cwStr(P_CON_OUTPUT_TYPE_MULTI) %>"
                 value="<% cwStr(P_CON_OUTPUT_TYPE_MULTI) %>" />複合仕訳
            </label>
            <label for="rdoOutputType_<% cwStr(P_CON_OUTPUT_TYPE_SINGLE) %>">
                <input type="radio" name="rdoOutputType" id="rdoOutputType_<% cwStr(P_CON_OUTPUT_TYPE_SINGLE) %>"
                 value="<% cwStr(P_CON_OUTPUT_TYPE_SINGLE) %>" />単一仕訳
            </label>
        </td>
        <td class="cell_field cell_left">
            諸口コード
            <input type="text" id="txtShokuchiCode" maxlength="4" value="9999" disabled />
        </td>
    </tr>
    </table>
    <img src="<% = G_CON_IMG_CMD_COPY %>" alt="複写登録" class="img_left img_button" onclick="onClickShiwakeConfig_Copy();" />
</div>

<div id="divShiwakeConfig_ConfigCheckAllButton">
    <img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL %>" alt="全選択" class="img_button" onclick="onClickShiwakeConfig_CheckAll(true);" />
    <img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" alt="全選択解除" class="img_button" onclick="onClickShiwakeConfig_CheckAll(false);" />
</div>
<div id="divShiwakeConfig_ConfigMeisaiContainer">
    <table id="tblShiwakeConfig_ConfigMeisai" class="tbl_shadow tbl_border">
    <thead>
        <tr>
            <td class="cell_header cell_center">明細区分</td>
            <td class="cell_header cell_center" colspan="2">設定項目</td>
            <td class="cell_header cell_center" colspan="2">借方科目</td>
            <td class="cell_header cell_center">借方補助科目</td>
            <td class="cell_header cell_center">借方補助科目<br>自由入力</td>
            <td class="cell_header cell_center">部門</td>
            <td class="cell_header cell_center" colspan="2">課区</td>
            <td class="cell_header cell_center" colspan="2">税区分</td>
            <td class="cell_header cell_center" colspan="2">貸方科目</td>
            <td class="cell_header cell_center">貸方補助科目</td>
            <td class="cell_header cell_center">貸方補助科目<br>自由入力</td>
            <td class="cell_header cell_center">部門</td>
            <td class="cell_header cell_center" colspan="2">課区</td>
            <td class="cell_header cell_center">税区分</td>
            <td class="cell_header cell_center">削除</td>
        </tr>
    </thead>
    <tbody>
        <% For xIdx = 1 To 5 %>
        <tr>
            <td class="cell_field cell_left">
                <%
                Select Case xIdx
                Case 1
                    Response.Write "現金"
                Case 2
                    Response.Write "クレジット"
                Case 3
                    Response.Write "金券(支払明細)"
                Case 4
                    Response.Write "小口現金科目"
                Case 5
                    Response.Write "現金過不足"
                End Select
                %>
            </td>
            <td class="cell_field cell_right">
                <%
                Select Case xIdx
                Case 1
                    Response.Write "1"
                Case 2
                    Response.Write "2"
                Case 3
                    Response.Write "1"
                Case 4
                    Response.Write "2001"
                Case 5
                    Response.Write "3001"
                End Select
                %>
            </td>
            <td class="cell_field cell_left">
                <span class="forLinkText" onclick="asLoadConfigLayer(1)">
                <%
                Select Case xIdx
                Case 1
                    Response.Write "名称1現金"
                Case 2
                    Response.Write "名称2クレジット"
                Case 3
                    Response.Write "金券"
                Case 4
                    Response.Write "消耗品費"
                Case 5
                    Response.Write "現金過不足"
                End Select
                %>
                </span>
            </td>
            <td class="cell_field cell_right">
                <%
                Select Case xIdx
                Case 1
                    Response.Write "1311"
                Case 2
                    Response.Write "1551"
                Case 3
                    Response.Write "1551"
                Case 4
                    Response.Write "2001"
                Case 5
                    Response.Write "1311"
                End Select
                %>
            </td>
            <td class="cell_field cell_left">
                <%
                Select Case xIdx
                Case 1
                    Response.Write "現金"
                Case 2
                    Response.Write "売掛金"
                Case 3
                    Response.Write "売掛金"
                Case 4
                    Response.Write "消耗品費"
                Case 5
                    Response.Write "現金"
                End Select
                %>
            </td>
            <td class="cell_field cell_left">
                <%
                Select Case xIdx
                Case 1
                    Response.Write "店舗名称"
                Case 2
                    Response.Write "店舗名称＋自由入力"
                Case 3
                    Response.Write "店舗名称＋自由入力"
                Case 4
                    Response.Write "自由入力"
                Case 5
                    Response.Write "空"
                End Select
                %>
            </td>
            <td class="cell_field cell_left">
                <%
                Select Case xIdx
                Case 1
                    Response.Write ""
                Case 2
                    Response.Write "クレジット"
                Case 3
                    Response.Write "500円引き"
                Case 4
                    Response.Write "○○商店"
                Case 5
                    Response.Write ""
                End Select
                %>
            </td>
            <td class="cell_field cell_left">
                <%
                Select Case xIdx
                Case 1
                    Response.Write "空"
                Case 2
                    Response.Write "店舗名称"
                Case 3
                    Response.Write "店舗名称"
                Case 4
                    Response.Write "店舗名称"
                Case 5
                    Response.Write "店舗名称"
                End Select
                %>
            </td>
            <td class="cell_field cell_right">
            </td>
            <td class="cell_field cell_left">
            </td>
            <td class="cell_field cell_right">
            </td>
            <td class="cell_field cell_left">
            </td>
            <td class="cell_field cell_right">
                <%
                Select Case xIdx
                Case 1
                    Response.Write "11"
                Case 2
                    Response.Write "11"
                Case 3
                    Response.Write "11"
                Case 4
                    Response.Write "1311"
                Case 5
                    Response.Write "3001"
                End Select
                %>
            </td>
            <td class="cell_field cell_left">
                <%
                Select Case xIdx
                Case 1
                    Response.Write "売上高"
                Case 2
                    Response.Write "売上高"
                Case 3
                    Response.Write "売上高"
                Case 4
                    Response.Write "現金"
                Case 5
                    Response.Write "現金過不足"
                End Select
                %>
            </td>
            <td class="cell_field cell_left">
                <%
                Select Case xIdx
                Case 1
                    Response.Write "空"
                Case 2
                    Response.Write "自由入力"
                Case 3
                    Response.Write "自由入力"
                Case 4
                    Response.Write "空"
                Case 5
                    Response.Write "空"
                End Select
                %>
            </td>
            <td class="cell_field cell_left">
                <%
                Select Case xIdx
                Case 1
                    Response.Write ""
                Case 2
                    Response.Write "デジタル信用"
                Case 3
                    Response.Write "デジタル信用"
                Case 4
                    Response.Write ""
                Case 5
                    Response.Write ""
                End Select
                %>
            </td>
            <td class="cell_field cell_left">
                <%
                Select Case xIdx
                Case 1
                    Response.Write "空"
                Case 2
                    Response.Write "店舗名称"
                Case 3
                    Response.Write "店舗名称"
                Case 4
                    Response.Write "店舗名称"
                Case 5
                    Response.Write "店舗名称"
                End Select
                %>
            </td>
            <td class="cell_field cell_right">
                <%
                Select Case xIdx
                Case 1
                    Response.Write ""
                Case 2
                    Response.Write ""
                Case 3
                    Response.Write ""
                Case 4
                    Response.Write "31"
                Case 5
                    Response.Write ""
                End Select
                %>
            </td>
            <td class="cell_field cell_left">
                <%
                Select Case xIdx
                Case 1
                    Response.Write ""
                Case 2
                    Response.Write ""
                Case 3
                    Response.Write ""
                Case 4
                    Response.Write "仕入対課税売上"
                Case 5
                    Response.Write ""
                End Select
                %>
            </td>
            <td class="cell_field cell_left">
                <%
                Select Case xIdx
                Case 1
                    Response.Write ""
                Case 2
                    Response.Write ""
                Case 3
                    Response.Write ""
                Case 4
                    Response.Write "課税10%"
                Case 5
                    Response.Write ""
                End Select
                %>
            </td>
            <td class="cell_field cell_center">
                <input type="checkbox" class="deleteFlag">
            </td>
        </tr>
        <% Next %>
    </tbody>
    </table>
</div>
<div id="divShiwakeConfig_ConfigAddRowButton">
    <img src="<% = G_CON_IMG_BTN_SUB_ADD_ROW %>" alt="行追加" class="img_button" onclick="asLoadConfigLayer(0);" />
</div>
<div id="divShiwakeConfig_ConfigDeleteButton">
    <img src="<% = G_CON_IMG_BTN_SUB_DELETE %>" alt="削除" class="img_button" onclick="onClickShiwakeConfig_Delete();" />
</div>
<%
End Sub
%>
