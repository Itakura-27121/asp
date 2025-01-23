<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'*              : Rev 22.11.24 No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 松尾
'*              : Rev 23.5.23  V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 白水
'************************************************************************
%>

<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message
%>


<%
'--------------------------------------------------
' 一覧表示部
'--------------------------------------------------
%>
<form id="frmList" name="frmList">
<div id="divList" style="height:auto">
<%
Call asCreateHtml_List()
%>
</div>
</form>


<%
'--------------------------------------------------
' 項目編集部
'--------------------------------------------------
%>
<div id="divMeisai" class="nodisp" style="height:auto">
<%
Call asCreateHtml_Meisai()
%>

</div>
<%'出力形式用'%>
<select id="lngOutputFormat_EnableDateTimeFormat" class="nodisp">
    <option value="<% cwStr(P_CON_OUTPUT_FORMAT_YYYYMMDD_HHMM) %>" selected>yyyy/mm/dd hh:nn</option>
    <option value="<% cwStr(P_CON_OUTPUT_FORMAT_NENGAPPI_HHMM) %>">yyyy年mm月dd日 hh:nn</option>
    <option value="<% cwStr(P_CON_OUTPUT_FORMAT_YYYYMMDD) %>">yyyy/mm/dd</option>
    <option value="<% cwStr(P_CON_OUTPUT_FORMAT_NENGAPPI) %>">yyyy年mm月dd日</option>
</select>
<select id="lngOutputFormat_EnableDateFormat" class="nodisp">
    <option value="<% cwStr(P_CON_OUTPUT_FORMAT_YYYYMMDD) %>" selected>yyyy/mm/dd</option>
    <option value="<% cwStr(P_CON_OUTPUT_FORMAT_NENGAPPI) %>">yyyy年mm月dd日</option>
</select>
<%'表示内容リストの情報'%>
<div id="jsonContentsList" class="nodisp">
<%
    Call asCreateHtml_ContentsListJson()
%>
</div>

<%'画面遷移用フォーム%>
<form name="frmGotoTCF080" action="../../../food/tc/tcf080/default.asp" method="POST" target="_self" onsubmit="return false">
    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
</form>

<%
'--------------------------------------------------
' 調理工程表項目詳細レイヤ
'--------------------------------------------------
Call asCreateHtml_ItemDetailLayer()

End Sub


Sub asCreateHtml_List()
'************************************************************************
'*  関数名      : Sub asCreateHtml_List()
'*  機能概要    : 一覧表示部のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'*              : Rev 22.1.7   No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
    Const IDX_LAYOUT_CODE   = 0 'レイアウトCD
    Const IDX_LAYOUT_NAME   = 1 'レイアウト名称
    Const IDX_USE_COUNT     = 2 '利用件数
    Const IDX_BASE_LAYOUT   = 3 '標準レイアウト
    Dim xShowGroupRow
    Dim xEditable
    Dim xDeletable
    Dim xMessage
    Dim xIdx
    xMessage = ""
    If aplngLayoutCode > 0 Then
        Select Case aplngResultCode
        Case G_CON_RESULT_CODE_SUCCESSFUL
            xMessage = "レイアウト「" & apstrLayoutName & "」の" & MSG_INF002
        Case G_CON_RESULT_CODE_UPDATED_OTHER
            xMessage = "レイアウト「" & apstrLayoutName & "」は他のユーザによって削除済みです。"
        Case P_CON_RESULT_CODE_LAYOUT_USED
            xMessage = "レイアウト「" & apstrLayoutName & "」は使用中のため削除できません。"
        End Select
    End If
%>
    <div style="margin: 0px 0px 5px 0px; border: 2px solid orangered; width: 350px; padding: 5px; color: black; font-size:12pt;">
        <span style="font-weight:bold;">新規レイアウト作成方法</span><br>
        <span>各レイアウトの「複写」ボタンから作成できます</span>
    </div>
    <table class="tbl_radius tbl_shadow tbl_border">
    <tr>
        <td class="cell_header cell_center" width="550px">
            レイアウト名
        </td>
        <td class="cell_header cell_center" width="190px">
            操作
        </td>
        <td class="cell_header cell_center" width="60px">
            利用件数
        </td>
    </tr>
    <%
    For xIdx = 0 To apLayoutListDBResult.RecordCnt - 1
        xShowGroupRow = False
        xEditable  = (apLayoutListDBResult.RecordTbl(IDX_BASE_LAYOUT, xIdx) = 0)
        xDeletable = (xEditable And apLayoutListDBResult.RecordTbl(IDX_USE_COUNT, xIdx) = 0)
        If apLayoutListDBResult.RecordTbl(IDX_BASE_LAYOUT, xIdx) = 1 Then
            If xIdx = 0 Then
                xShowGroupRow = True
            Else
                If apLayoutListDBResult.RecordTbl(IDX_BASE_LAYOUT, xIdx - 1) = 0 Then
                    xShowGroupRow = True
                End If
            End If
        End If
    %>
    <% If xShowGroupRow Then %>
    <tr>
        <td class="cell_header cell_base_layout" colspan="3">
            <div class="divCellBlockButton" onclick="$('.group_0').toggle();">
                <img src="<% = G_CON_IMG_ICON_TREE_CLOSE %>" class="img_tree_icon group_0 img_button img_nodisp"
                 /><img src="<% = G_CON_IMG_ICON_TREE_OPEN %>" class="img_tree_icon group_0 img_button" />
                <span style="vertical-align: middle;">基本レイアウト</span>
            </div>
        </td>
    </tr>
    <% End If %>
    <tr id="idList_<% cwStr(xIdx) %>" class="<% cwStr(cfIIf(apLayoutListDBResult.RecordTbl(IDX_BASE_LAYOUT, xIdx) = 1,"group_0","")) %>">
        <td class="cell_field">
            <input type="hidden" class="layoutCode" value="<% cwStr(apLayoutListDBResult.RecordTbl(IDX_LAYOUT_CODE, xIdx)) %>" aspitignore="true" />
            <input type="hidden" id="strLayoutName_<% cwStr(apLayoutListDBResult.RecordTbl(IDX_LAYOUT_CODE, xIdx)) %>" value="<% cwStr(apLayoutListDBResult.RecordTbl(IDX_LAYOUT_NAME, xIdx)) %>" aspitignore="true" />
            <div style="display: flex; justify-content: space-between;">
                <div id="strLayoutName_<% cwStr(xIdx) %>" style="width: 342px; margin: 4px 0px;"><% cwStr(apLayoutListDBResult.RecordTbl(IDX_LAYOUT_NAME, xIdx)) %></div>
                <div style="width: 195px;">
                    <img id="btnSampleHonbu_<% cwStr(xIdx) %>" data-idx="<% cwStr(xIdx) %>" name="btnSampleHonbu" src="<% cwStr(G_CON_IMG_BTN_PREVIEW_SAMPLE_HONBU) %>" class="btnSample img_button"
                     alt="サンプル(本部用)" title="サンプル(本部用)" />
                    <img id="btnSampleTenpo_<% cwStr(xIdx) %>" data-idx="<% cwStr(xIdx) %>" name="btnSampleTenpo" src="<% cwStr(G_CON_IMG_BTN_PREVIEW_SAMPLE_TENPO) %>" class="btnSample img_button"
                     alt="サンプル(店舗用)" title="サンプル(店舗用)" />
                </div>
            </div>
        </td>
        <td class="cell_field">
            <img id="btnEdit_<% cwStr(xIdx) %>" data-idx="<% cwStr(xIdx) %>" name="btnEdit" src="<% cwStr(G_CON_IMG_BTN_SUB_EDIT) %>" class="btnEdit img_button <% cwStr(cfIIf(xEditable, "", "img_hidden")) %>"
             alt="編集" title="編集" />
            <img id="btnCopy_<% cwStr(xIdx) %>" data-idx="<% cwStr(xIdx) %>" name="btnCopy" src="<% cwStr(G_CON_IMG_BTN_SUB_COPY) %>" class="btnCopy img_button"
             alt="複写" title="複写" />
            <img id="btnDelete_<% cwStr(xIdx) %>" data-idx="<% cwStr(xIdx) %>" name="btnDelete" src="<% cwStr(G_CON_IMG_BTN_SUB_DELETE2) %>" class="btnDelete img_button <% cwStr(cfIIf(xDeletable, "", "img_hidden")) %>"
             alt="削除" title="削除" />
        </td>
        <td class="cell_field cell_center">
            <span id="strLayoutName_<% cwStr(xIdx) %>"><% cwStr(apLayoutListDBResult.RecordTbl(IDX_USE_COUNT, xIdx)) %></span>
        </td>
    </tr>
    <% Next %>
    </table>
    <input type="hidden" id="hidListResultCode" value="<% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>" />
    <input type="hidden" id="hidResultMessage" value="<% cwStr(xMessage) %>" />
    <div style="margin: 5px 0px">
        ※レイアウトを使用しているメニューがある場合、レイアウトの削除はできません
    </div>
<%
End Sub


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 項目編集部のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
    <div class="clearfix">
        <div class="left">
            <%'開閉ボタン'%>
            <img src="<% cwStr(G_CON_IMG_BTN_TOGGLE_BASE_LAYOUT_CLOSE) %>" id="imgBtnToggleBaseLayout" name="imgBtnToggleBaseLayout"
             class="img_button" alt="標準レイアウトを閉じる" title="標準レイアウトを閉じる">
        </div>
        <div class="left" style="padding: 5px 15px">
            <%'レイアウト名'%>
            <table class="tbl_radius tbl_shadow tbl_border">
            <tr>
                <td class="cell_header">
                    レイアウト名
                </td>
                <td class="cell_field" style="width: 400px;">
                    <input type="text" id="strLayoutName" class="txt_100per" maxlength="60" value="" />
                </td>
            </tr>
            </table>
        </div>
    </div>
    <%'標準レイアウト１'%>
    <div id="divMeisai_Layout1" class="nodisp clearfix" style="width:1830px;">
        <div class="left">
            <%
            '標準レイアウト部'
            Call asCreateHtml_BaseLayout1()
            %>
        </div>
        <div class="left">
            <form id="frmBaseLayout1" name="frmBaseLayout1">
            <%
            '項目一覧'
            Call asCreateHtml_ColumnList(1, apColumnInfo1List)
            %>
            </form>
        </div>
    </div>
    <%'標準レイアウト２'%>
    <div id="divMeisai_Layout2" class="nodisp clearfix" style="width:1830px;">
        <div class="left">
            <%
            '標準レイアウト部'
            Call asCreateHtml_BaseLayout2()
            %>
        </div>
        <div class="left">
            <form id="frmBaseLayout2" name="frmBaseLayout2">
            <%
            '項目一覧'
            Call asCreateHtml_ColumnList(2, apColumnInfo2List)
            %>
            </form>
        </div>
    </div>
<%
End Sub



Sub asCreateHtml_BaseLayout1()
'************************************************************************
'*  関数名      : Sub asCreateHtml_BaseLayout1()
'*  機能概要    : ASPIT標準レイアウト１のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'*              : Rev 25.1.22  V2A9-1156 食の安心情報サービス機能拡張の件（s-1371） by 吉村
'************************************************************************
%>
<div id="divBaseLayout1" class="divKensakuFrame" style="height:auto; width:650px">
    <table style="margin-bottom: 5px;">
    <tr>
        <td style="width:220px;height:25px;text-align:center;vertical-align:middle;color:white;background-color:red;font-size:11pt;">
            複写元：ASPIT標準レイアウト１
        </td>
        <td style="width:20px;"></td>
        <td style="width:120px;font-size:11pt;text-align:center;vertical-align:middle;" class="LayoutLink">
            1.帳票タイトル
            <input type="hidden" class="columnId" value="R00_00" />
        </td>
        <td style="width:220px;"></td>
        <td style="width:30px;" class="LayoutLink">
            2
            <input type="hidden" class="columnId" value="R00_01" />
        </td>
    </tr>
    </table>
    <table class="tblBaseLayout">
    <tr>
        <td>
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="width: 15mm">
            3
            <input type="hidden" class="columnId" value="R01_01" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="width: 15mm">
            4
            <input type="hidden" class="columnId" value="R01_02" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="width: 15mm">
            5
            <input type="hidden" class="columnId" value="R01_03" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="width: 15mm">
            6
            <input type="hidden" class="columnId" value="R01_04" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="width: 15mm">
            7
            <input type="hidden" class="columnId" value="R01_05" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="width: 50mm">
            8
            <input type="hidden" class="columnId" value="R01_06" />
        </td>
    </tr>
    <tr>
        <td>
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1" style="height: 8mm">
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1" style="height: 8mm">
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1" style="height: 8mm">
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1" style="height: 8mm">
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1" style="height: 8mm">
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1" style="height: 8mm">
        </td>
    </tr>
    </table>
    <table class="tblBaseLayout">
    <tr>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="width: 70mm">
            9
            <input type="hidden" class="columnId" value="R02_01" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="width: 17mm">
            10
            <input type="hidden" class="columnId" value="R02_02" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1" style="width: 30mm">
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="width: 20mm">
            11
            <input type="hidden" class="columnId" value="R02_03" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1">
        </td>
    </tr>
    <tr>
        <td class="borderN1 borderE1 borderS0 borderW1" rowspan="4">
            写真
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink">
            12
            <input type="hidden" class="columnId" value="R02_04" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1">
            &nbsp;
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink">
            13
            <input type="hidden" class="columnId" value="R02_05" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1">
            &nbsp;
        </td>
    </tr>
    <tr>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink">
            14
            <input type="hidden" class="columnId" value="R02_06" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1">
            &nbsp;
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink">
            15
            <input type="hidden" class="columnId" value="R02_07" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1">
            &nbsp;
        </td>
    </tr>
    <tr>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="height:8mm">
            16
            <input type="hidden" class="columnId" value="R02_08" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1" colspan="3">
            &nbsp;
        </td>
    </tr>
    <tr>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="height:17mm">
            17
            <input type="hidden" class="columnId" value="R02_09" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1" colspan="3">
            &nbsp;
        </td>
    </tr>
    </table>
    <table class="tblBaseLayout">
    <tr>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="width: 29mm">
            18
            <input type="hidden" class="columnId" value="R03_01" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1" style="width: 29mm">
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="width: 26mm">
            19
            <input type="hidden" class="columnId" value="R03_02" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1" style="width: 29mm">
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="width: 26mm">
            20
            <input type="hidden" class="columnId" value="R03_03" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1">
        </td>
    </tr>
    <tr>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink">
            21
            <input type="hidden" class="columnId" value="R04_01" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1">
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink">
            22
            <input type="hidden" class="columnId" value="R04_02" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1">
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink">
            23
            <input type="hidden" class="columnId" value="R04_03" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1">
        </td>
    </tr>
    </table>
    <table class="tblBaseLayout">
    <tr>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" colspan="10">
            24
            <input type="hidden" class="columnId" value="R05_00" />
        </td>
    </tr>
    <tr>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink">
            25
            <input type="hidden" class="columnId" value="R06_02" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="width: 15mm">
            26
            <input type="hidden" class="columnId" value="R06_04" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="width: 8mm">
            27
            <input type="hidden" class="columnId" value="R06_05" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="width: 15mm">
            28
            <input type="hidden" class="columnId" value="R06_06" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="width: 15mm;">
            29
            <input type="hidden" class="columnId" value="R06_07" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head">
            25
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head" style="width: 15mm">
            26
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head" style="width: 8mm">
            27
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head" style="width: 15mm">
            28
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head" style="width: 15mm;">
            29
        </td>
    </tr>
    <tr>
        <td class="borderN1 borderE1 borderS0 borderW1"><div style="height:3mm"></div></td>
        <td class="borderN1 borderE1 borderS0 borderW1"><div style="height:3mm"></div></td>
        <td class="borderN1 borderE1 borderS0 borderW1"><div style="height:3mm"></div></td>
        <td class="borderN1 borderE1 borderS0 borderW1"><div style="height:3mm"></div></td>
        <td class="borderN1 borderE1 borderS0 borderW1"><div style="height:3mm"></div></td>
        <td class="borderN1 borderE1 borderS0 borderW1"><div style="height:3mm"></div></td>
        <td class="borderN1 borderE1 borderS0 borderW1"><div style="height:3mm"></div></td>
        <td class="borderN1 borderE1 borderS0 borderW1"><div style="height:3mm"></div></td>
        <td class="borderN1 borderE1 borderS0 borderW1"><div style="height:3mm"></div></td>
        <td class="borderN1 borderE1 borderS0 borderW1"><div style="height:3mm"></div></td>
    </tr>
    </table>
    <table class="tblBaseLayout">
    <tr>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" colspan="2">
            30
            <input type="hidden" class="columnId" value="R07_00" />
        </td>
    </tr>
    <tr>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="width: 30mm; height: 10mm;">
            31
            <input type="hidden" class="columnId" value="R08_01" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1">
            &nbsp;
        </td>
    </tr>
    </table>
    <table class="tblBaseLayout">
    <tr>
        <td class="borderN1 borderE1 borderS0 borderW1 LayoutLink" style="width: 45mm; height: 30mm;">
            32
            <input type="hidden" class="columnId" value="R09_01" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 LayoutLink">
            33
            <input type="hidden" class="columnId" value="R09_02" />
        </td>
    </tr>
    </table>
    <table class="tblBaseLayout">
    <tr>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="width: 24mm; height: 9mm;">
            34
            <input type="hidden" class="columnId" value="R10_01" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1">
            &nbsp;
        </td>
    </tr>
    </table>
    <table class="tblBaseLayout" style="border-bottom: 1px solid black">
    <tr>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="width: 24mm;" rowspan="8">
            35
            <input type="hidden" class="columnId" value="R11_A00" />
        </td>
        <td class="borderN1 borderE1dot borderS1dot borderW1 td_allergen" style="width: 11mm;">
            えび
        </td>
        <td class="borderN1 borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            かに
        </td>
        <td class="borderN1 borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            くるみ
        </td>
        <td class="borderN1 borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            小麦
        </td>
        <td class="borderN1 borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            そば
        </td>
        <td class="borderN1 borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            卵
        </td>
        <td class="borderN1 borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            乳
        </td>
        <td class="borderN1 borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            落花生
        </td>
        <td class="borderN1 borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            ｱｰﾓﾝﾄﾞ
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink">
            36
            <input type="hidden" class="columnId" value="R11_N00" />
        </td>
    </tr>
    <tr>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            &nbsp;
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            &nbsp;
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            &nbsp;
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1" rowspan="5">
            <table class="tblNutrition" style="width: 100%;">
            <tr>
                <td>熱量</td>
                <td>999</td>
                <td>kcal</td>
            </tr>
            <tr>
                <td>たんぱく質</td>
                <td>999.0</td>
                <td>g</td>
            </tr>
            <tr>
                <td>脂質</td>
                <td>999.0</td>
                <td>g</td>
            </tr>
            <tr>
                <td>炭水化物</td>
                <td>999.0</td>
                <td>g</td>
            </tr>
            <tr>
                <td>ﾅﾄﾘｳﾑ</td>
                <td>999</td>
                <td>mg</td>
            </tr>
            </table>
        </td>
    </tr>
    <tr>
        <td class="borderN1dot borderE1dot borderS1dot borderW1 td_allergen" style="width: 11mm;">
            あわび
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            いか
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            いくら
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            オレンジ
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            ｶｼｭｰﾅｯﾂ
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            ｷｳｲﾌﾙｰﾂ
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            牛肉
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            ごま
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            さけ
        </td>
    </tr>
    <tr>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            &nbsp;
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            &nbsp;
        </td>
    </tr>
    <tr>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            さば
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            大豆
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            鶏肉
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            バナナ
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            豚肉
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm; font-size: 8px !important;">
            ﾏｶﾀﾞﾐｱﾅｯﾂ
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            もも
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            やまいも
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            りんご
        </td>
    </tr>
    <tr>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            &nbsp;
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
        </td>
    </tr>
    <tr>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            ゼラチン
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            魚介類
        </td>
        <td class="borderN1dot borderE0 borderS0 borderW0 td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE0 borderS0 borderW0 td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE0 borderS0 borderW0 td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE0 borderS0 borderW0 td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE0 borderS0 borderW0 td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE0 borderS0 borderW0 td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE0 borderS0 borderW0 td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1" rowspan="2" style="text-align: center;font-size: 2.5mm;">
            ( 食塩相当量 999.0 g )
        </td>
    </tr>
    <tr>
        <td class="borderN1dot borderE1dot borderS1 borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE1dot borderS1 borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN0 borderE0 borderS1 borderW0 td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN0 borderE0 borderS1 borderW0 td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN0 borderE0 borderS1 borderW0 td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN0 borderE0 borderS1 borderW0 td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN0 borderE0 borderS1 borderW0 td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN0 borderE0 borderS1 borderW0 td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN0 borderE0 borderS1 borderW0 td_allergen" style="width: 11mm;">
        </td>
    </tr>
    </table>
</div>
<%
End Sub



Sub asCreateHtml_BaseLayout2()
'************************************************************************
'*  関数名      : Sub asCreateHtml_BaseLayout2()
'*  機能概要    : ASPIT標準レイアウト２のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'*              : Rev 25.1.22  V2A9-1156 食の安心情報サービス機能拡張の件（s-1371） by 吉村
'************************************************************************
%>
<div id="divBaseLayout2" class="divKensakuFrame" style="height:auto; width:650px">
    <table style="margin-bottom: 5px;">
    <tr>
        <td style="width:220px;height:25px;text-align:center;vertical-align:middle;color:white;background-color:red;font-size:11pt;">
            複写元：ASPIT標準レイアウト２
        </td>
        <td style="width:20px;"></td>
        <td style="width:120px;font-size:11pt;text-align:center;vertical-align:middle;" class="LayoutLink">
            1.帳票タイトル
            <input type="hidden" class="columnId" value="R00_00" />
        </td>
        <td style="width:220px;"></td>
        <td style="width:30px;" class="LayoutLink">
            2
            <input type="hidden" class="columnId" value="R00_01" />
        </td>
    </tr>
    </table>
    <table class="tblBaseLayout">
    <tr>
        <td>
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="width: 15mm">
            3
            <input type="hidden" class="columnId" value="R01_01" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="width: 15mm">
            4
            <input type="hidden" class="columnId" value="R01_02" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="width: 15mm">
            5
            <input type="hidden" class="columnId" value="R01_03" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="width: 15mm">
            6
            <input type="hidden" class="columnId" value="R01_04" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="width: 15mm">
            7
            <input type="hidden" class="columnId" value="R01_05" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="width: 50mm">
            8
            <input type="hidden" class="columnId" value="R01_06" />
        </td>
    </tr>
    <tr>
        <td>
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1" style="height: 8mm">
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1" style="height: 8mm">
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1" style="height: 8mm">
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1" style="height: 8mm">
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1" style="height: 8mm">
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1" style="height: 8mm">
        </td>
    </tr>
    </table>
    <table class="tblBaseLayout">
    <tr>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="width: 70mm">
            9
            <input type="hidden" class="columnId" value="R02_01" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="width: 17mm">
            10
            <input type="hidden" class="columnId" value="R02_02" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1" style="width: 30mm">
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="width: 20mm">
            11
            <input type="hidden" class="columnId" value="R02_03" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1">
        </td>
    </tr>
    <tr>
        <td class="borderN1 borderE1 borderS0 borderW1" rowspan="4">
            写真
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink">
            12
            <input type="hidden" class="columnId" value="R02_04" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1">
            &nbsp;
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink">
            13
            <input type="hidden" class="columnId" value="R02_05" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1">
            &nbsp;
        </td>
    </tr>
    <tr>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink">
            14
            <input type="hidden" class="columnId" value="R02_06" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1">
            &nbsp;
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink">
            15
            <input type="hidden" class="columnId" value="R02_07" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1">
            &nbsp;
        </td>
    </tr>
    <tr>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="height:8mm">
            16
            <input type="hidden" class="columnId" value="R02_08" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1" colspan="3">
            &nbsp;
        </td>
    </tr>
    <tr>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="height:17mm">
            17
            <input type="hidden" class="columnId" value="R02_09" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1" colspan="3">
            &nbsp;
        </td>
    </tr>
    </table>
    <table class="tblBaseLayout">
    <tr>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="width: 29mm">
            18
            <input type="hidden" class="columnId" value="R03_01" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1" style="width: 29mm">
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="width: 26mm">
            19
            <input type="hidden" class="columnId" value="R03_02" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1" style="width: 29mm">
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="width: 26mm">
            20
            <input type="hidden" class="columnId" value="R03_03" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1">
        </td>
    </tr>
    <tr>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink">
            21
            <input type="hidden" class="columnId" value="R04_01" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1">
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink">
            22
            <input type="hidden" class="columnId" value="R04_02" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1">
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink">
            23
            <input type="hidden" class="columnId" value="R04_03" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1">
        </td>
    </tr>
    </table>
    <table class="tblBaseLayout">
    <tr>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" colspan="10">
            24
            <input type="hidden" class="columnId" value="R05_00" />
        </td>
    </tr>
    <tr>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="width: 15mm">
            25
            <input type="hidden" class="columnId" value="R06_01" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="width: 15mm">
            26
            <input type="hidden" class="columnId" value="R06_02" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="width: 15mm">
            27
            <input type="hidden" class="columnId" value="R06_03" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="width: 15mm">
            28
            <input type="hidden" class="columnId" value="R06_04" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="width: 8mm">
            29
            <input type="hidden" class="columnId" value="R06_05" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="width: 15mm">
            30
            <input type="hidden" class="columnId" value="R06_06" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="width: 15mm;">
            31
            <input type="hidden" class="columnId" value="R06_07" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="width: 15mm;">
            32
            <input type="hidden" class="columnId" value="R06_08" />
        </td>
    </tr>
    <tr>
        <td class="borderN1 borderE1 borderS0 borderW1"><div style="height:3mm"></div></td>
        <td class="borderN1 borderE1 borderS0 borderW1"><div style="height:3mm"></div></td>
        <td class="borderN1 borderE1 borderS0 borderW1"><div style="height:3mm"></div></td>
        <td class="borderN1 borderE1 borderS0 borderW1"><div style="height:3mm"></div></td>
        <td class="borderN1 borderE1 borderS0 borderW1"><div style="height:3mm"></div></td>
        <td class="borderN1 borderE1 borderS0 borderW1"><div style="height:3mm"></div></td>
        <td class="borderN1 borderE1 borderS0 borderW1"><div style="height:3mm"></div></td>
        <td class="borderN1 borderE1 borderS0 borderW1"><div style="height:3mm"></div></td>
    </tr>
    </table>
    <table class="tblBaseLayout">
    <tr>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="width: 24mm; height: 9mm;">
            33
            <input type="hidden" class="columnId" value="R10_01" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1">
            &nbsp;
        </td>
    </tr>
    </table>
    <table class="tblBaseLayout">
    <tr>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="width: 24mm;" rowspan="8">
            34
            <input type="hidden" class="columnId" value="R11_A00" />
        </td>
        <td class="borderN1 borderE1dot borderS1dot borderW1 td_allergen" style="width: 11mm;">
            えび
        </td>
        <td class="borderN1 borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            かに
        </td>
        <td class="borderN1 borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            くるみ
        </td>
        <td class="borderN1 borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            小麦
        </td>
        <td class="borderN1 borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            そば
        </td>
        <td class="borderN1 borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            卵
        </td>
        <td class="borderN1 borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            乳
        </td>
        <td class="borderN1 borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            落花生
        </td>
        <td class="borderN1 borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            ｱｰﾓﾝﾄﾞ
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink">
            35
            <input type="hidden" class="columnId" value="R11_N00" />
        </td>
    </tr>
    <tr>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            &nbsp;
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            &nbsp;
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            &nbsp;
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1" rowspan="5">
            <table class="tblNutrition" style="width: 100%;">
            <tr>
                <td>熱量</td>
                <td>999</td>
                <td>kcal</td>
            </tr>
            <tr>
                <td>たんぱく質</td>
                <td>999.0</td>
                <td>g</td>
            </tr>
            <tr>
                <td>脂質</td>
                <td>999.0</td>
                <td>g</td>
            </tr>
            <tr>
                <td>炭水化物</td>
                <td>999.0</td>
                <td>g</td>
            </tr>
            <tr>
                <td>ﾅﾄﾘｳﾑ</td>
                <td>999</td>
                <td>mg</td>
            </tr>
            </table>
        </td>
    </tr>
    <tr>
        <td class="borderN1dot borderE1dot borderS1dot borderW1 td_allergen" style="width: 11mm;">
            あわび
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            いか
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            いくら
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            オレンジ
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            ｶｼｭｰﾅｯﾂ
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            ｷｳｲﾌﾙｰﾂ
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            牛肉
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            ごま
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            さけ
        </td>
    </tr>
    <tr>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            &nbsp;
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            &nbsp;
        </td>
    </tr>
    <tr>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            さば
       </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            大豆
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            鶏肉
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            バナナ
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            豚肉
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm; font-size: 8px !important;">
            ﾏｶﾀﾞﾐｱﾅｯﾂ
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            もも
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            やまいも
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            りんご
        </td>
    </tr>
    <tr>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            &nbsp;
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
        </td>
    </tr>
    <tr>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            ゼラチン
        </td>
        <td class="borderN1dot borderE1dot borderS1dot borderW1dot td_allergen" style="width: 11mm;">
            魚介類
        </td>
        <td class="borderN1dot borderE0 borderS0 borderW0 td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE0 borderS0 borderW0 td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE0 borderS0 borderW0 td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE0 borderS0 borderW0 td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE0 borderS0 borderW0 td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE0 borderS0 borderW0 td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE0 borderS0 borderW0 td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1" rowspan="2" style="text-align: center;font-size: 2.5mm;">
            ( 食塩相当量 999.0 g )
        </td>
    </tr>
    <tr>
        <td class="borderN1dot borderE1dot borderS0 borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN1dot borderE1dot borderS0 borderW1dot td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN0 borderE0 borderS0 borderW0 td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN0 borderE0 borderS0 borderW0 td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN0 borderE0 borderS0 borderW0 td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN0 borderE0 borderS0 borderW0 td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN0 borderE0 borderS0 borderW0 td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN0 borderE0 borderS0 borderW0 td_allergen" style="width: 11mm;">
        </td>
        <td class="borderN0 borderE0 borderS0 borderW0 td_allergen" style="width: 11mm;">
        </td>
    </tr>
    </table>
    <table class="tblBaseLayout">
    <tr>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" colspan="2">
            36
            <input type="hidden" class="columnId" value="R07_00" />
        </td>
    </tr>
    <tr>
        <td class="borderN1 borderE1 borderS0 borderW1 Head LayoutLink" style="width: 30mm; height: 10mm;">
            37
            <input type="hidden" class="columnId" value="R08_01" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1">
            &nbsp;
        </td>
    </tr>
    </table>
    <table class="tblBaseLayout" style="border-bottom: 1px solid black">
    <tr>
        <td class="borderN1 borderE1 borderS0 borderW1 LayoutLink" style="width: 45mm; height: 30mm;">
            38
            <input type="hidden" class="columnId" value="R09_01" />
        </td>
        <td class="borderN1 borderE1 borderS0 borderW1 LayoutLink">
            39
            <input type="hidden" class="columnId" value="R09_02" />
        </td>
    </tr>
    </table>
</div>
<%
End Sub



Sub asCreateHtml_ColumnList(ByVal vBaseLayoutType, ByVal vColumnInfoList)
'************************************************************************
'*  関数名      : Sub asCreateHtml_ColumnList()
'*  機能概要    : 項目一覧のHTMLを出力する
'*  引数        : ByVal vBaseLayoutType : 1:標準レイアウト１、2:標準レイアウト２
'*              : ByVal vColumnInfoList : 項目情報オブジェクトのリスト
'*  備考        : 
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'*              : Rev 22.1.7   No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
    Dim xLayoutColumnId
    Dim xColumnIdx
    Dim xContentsIdx
%>
<table class="tbl_radius tbl_shadow tbl_border" style="width:1150px; margin:10px 0px 0px 5px;">
<tr>
    <td class="cell_header cell_center" style="width:42px">
        項目No
    </td>
    <td class="cell_header cell_center" style="width:27px">
        表示
    </td>
    <td class="cell_header cell_center" style="width:130px">
        帳票項目名
    </td>
    <td class="cell_header cell_center">
        表示内容
    </td>
    <td class="cell_header cell_center" style="width:130px">
        表示位置
    </td>
    <td class="cell_header cell_center" style="width:148px">
        小数点以下端数処理
    </td>
    <td class="cell_header cell_center" style="width:157px">
        出力形式
    </td>
    <td class="cell_header cell_center" style="width:82px">
        店舗への表示
    </td>
    <td class="cell_header cell_center" style="width:94px">
        未入力時の表示
    </td>
</tr>
<% For xColumnIdx = 0 To UBound(vColumnInfoList) %>
<tr>
    <% xLayoutColumnId = vBaseLayoutType & "_" & vColumnInfoList(xColumnIdx).ColumnId %>
    <td class="cell_field cell_center">
        <% cwStr(vColumnInfoList(xColumnIdx).ColNumber) %>
        <input type="hidden" id="lngColNumber_<% cwStr(xLayoutColumnId) %>" class="lngColNumber" value="<% cwStr(vColumnInfoList(xColumnIdx).ColNumber) %>">
    </td>
    <td class="cell_field cell_center">
        <input type="checkbox" value="1" id="lngDisplayFlag_<% cwStr(xLayoutColumnId) %>" class="lngDisplayFlag"
         <% Response.Write cfIIf(vColumnInfoList(xColumnIdx).DisplayFlag, " checked", "") %>
         <% Response.Write cfIIf(vColumnInfoList(xColumnIdx).DisabledDisplayFlag, " disabled", "") %>
         />
    </td>
    <td class="cell_field">
        <% If vColumnInfoList(xColumnIdx).EnableColumnLabel Then %>
        <input type="text" id="strColumnLabel_<% cwStr(xLayoutColumnId) %>" class="strColumnLabel txt_100per" maxlength="<% cwStr(vColumnInfoList(xColumnIdx).ByteCountColumnLabel) %>"
         value="<% cwStr(vColumnInfoList(xColumnIdx).ColumnLabel) %>"
         <% Response.Write cfIIf(vColumnInfoList(xColumnIdx).RequireColumnLabel, " required", "") %>
         />
        <% Else %>
        <input type="hidden" id="strColumnLabel_<% cwStr(xLayoutColumnId) %>" value="">
        <% End If %>
    </td>
    <td class="cell_field">
        <% If vColumnInfoList(xColumnIdx).UBoundContentsInfoList > 0 Then %>
        <select id="strContentsType_<% cwStr(xLayoutColumnId) %>" class="strContentsType sel_100per">
            <% For xContentsIdx = 0 To vColumnInfoList(xColumnIdx).UBoundContentsInfoList %>
            <option value="<% cwStr(vColumnInfoList(xColumnIdx).ContentsInfoList(xContentsIdx).ContentsId) %>"><% cwStr(vColumnInfoList(xColumnIdx).ContentsInfoList(xContentsIdx).ContentsName) %></option>
            <% Next %>
        </select>
        <% Else %>
        <input type="hidden" id="strContentsType_<% cwStr(xLayoutColumnId) %>" class="strContentsType" value="<% cwStr(vColumnInfoList(xColumnIdx).ContentsInfoList(0).ContentsId) %>" />
        <span id="lblContentsType_<% cwStr(xLayoutColumnId) %>"><% cwStr(vColumnInfoList(xColumnIdx).ContentsInfoList(0).ContentsName) %></span>
        <% End If %>
    </td>
    <td class="cell_field">
        <% If vColumnInfoList(xColumnIdx).EnablePosition Then %>
        <div id="divPosition_<% cwStr(xLayoutColumnId) %>">
        <label for="lngPosition_<% cwStr(xLayoutColumnId) %>_<% cwStr(P_CON_POSITION_LEFT) %>">
            <input type="radio" name="lngPosition_<% cwStr(xLayoutColumnId) %>" id="lngPosition_<% cwStr(xLayoutColumnId) %>_<% cwStr(P_CON_POSITION_LEFT) %>"
             class="lngPosition" value="<% cwStr(P_CON_POSITION_LEFT) %>"
             />左
        </label>
        <label for="lngPosition_<% cwStr(xLayoutColumnId) %>_<% cwStr(P_CON_POSITION_CENTER) %>">
            <input type="radio" name="lngPosition_<% cwStr(xLayoutColumnId) %>" id="lngPosition_<% cwStr(xLayoutColumnId) %>_<% cwStr(P_CON_POSITION_CENTER) %>"
             class="lngPosition" value="<% cwStr(P_CON_POSITION_CENTER) %>"
             />中央
        </label>
        <label for="lngPosition_<% cwStr(xLayoutColumnId) %>_<% cwStr(P_CON_POSITION_RIGHT) %>">
            <input type="radio" name="lngPosition_<% cwStr(xLayoutColumnId) %>" id="lngPosition_<% cwStr(xLayoutColumnId) %>_<% cwStr(P_CON_POSITION_RIGHT) %>"
             class="lngPosition" value="<% cwStr(P_CON_POSITION_RIGHT) %>"
             />右
        </label>
        </div>
        <% Else %>
        <input type="hidden" id="lngPosition_<% cwStr(xLayoutColumnId) %>" value="<% cwStr(P_CON_POSITION_FIXED) %>">
        <% End If %>
    </td>
    <td class="cell_field">
        <% If vColumnInfoList(xColumnIdx).EnableRounding Then %>
        <div id="divRounding_<% cwStr(xLayoutColumnId) %>" class="nodisp">
        <select id="lngRoundingDigit_<% cwStr(xLayoutColumnId) %>" class="lngRoundingDigit">
            <option value="<% cwStr(P_CON_ROUNDING_DIGIT_0) %>">第一位</option>
            <option value="<% cwStr(P_CON_ROUNDING_DIGIT_1) %>">第二位</option>
            <option value="<% cwStr(P_CON_ROUNDING_DIGIT_2) %>">第三位</option>
            <option value="<% cwStr(P_CON_ROUNDING_DIGIT_3) %>">第四位</option>
        </select>
        <select id="lngRoundingMethod_<% cwStr(xLayoutColumnId) %>" class="lngRoundingMethod">
            <option value="<% cwStr(G_CON_HASU_SHORI_METHOD_CEILING) %>">切上げ</option>
            <option value="<% cwStr(G_CON_HASU_SHORI_METHOD_ROUND) %>">四捨五入</option>
            <option value="<% cwStr(G_CON_HASU_SHORI_METHOD_FLOOR) %>">切捨て</option>
        </select>
        </div>
        <% Else %>
        <input type="hidden" id="lngRoundingDigit_<% cwStr(xLayoutColumnId) %>" value="<% cwStr(P_CON_ROUNDING_DIGIT_0) %>">
        <input type="hidden" id="lngRoundingMethod_<% cwStr(xLayoutColumnId) %>" value="<% cwStr(G_CON_HASU_SHORI_METHOD_NONE) %>">
        <% End If %>
    </td>
    <td class="cell_field">
        <% If vColumnInfoList(xColumnIdx).EnableDateTimeFormat Or vColumnInfoList(xColumnIdx).EnableDateFormat Then %>
        <div id="divOutputFormat_<% cwStr(xLayoutColumnId) %>" class="nodisp">
        <select id="lngOutputFormat_<% cwStr(xLayoutColumnId) %>" class="lngOutputFormat sel_100per">
        </select>
        </div>
        <% Else %>
        <input type="hidden" id="lngOutputFormat_<% cwStr(xLayoutColumnId) %>" value="0">
        <% End If %>
    </td>
    <td class="cell_field">
        <% If vColumnInfoList(xColumnIdx).EnableHideToTenpo Then %>
        <div id="divHideFromTenpo_<% cwStr(xLayoutColumnId) %>">
        <label for="lngHideFromTenpo_<% cwStr(xLayoutColumnId) %>">
            <input type="checkbox" id="lngHideFromTenpo_<% cwStr(xLayoutColumnId) %>" class="lngHideFromTenpo" value="1"
             />表示しない
        </label>
        </div>
        <% Else %>
        <input type="hidden" id="lngHideFromTenpo_<% cwStr(xLayoutColumnId) %>" value="0">
        <% End If %>
    </td>
    <td class="cell_field">
        <% If vColumnInfoList(xColumnIdx).EnableHideByNoData Then %>
        <div id="divHideIfNoInput_<% cwStr(xLayoutColumnId) %>">
        <label for="lngHideIfNoInput_<% cwStr(xLayoutColumnId) %>">
            <input type="checkbox" id="lngHideIfNoInput_<% cwStr(xLayoutColumnId) %>" class="lngHideIfNoInput" value="1"
             />表示しない
        </label>
        </div>
        <% Else %>
        <input type="hidden" id="lngHideIfNoInput_<% cwStr(xLayoutColumnId) %>" value="0">
        <% End If %>
    </td>
</tr>
<% Next %>
</table>
<%
End Sub



Sub asCreateHtml_ContentsListJson()
'************************************************************************
'*  関数名      : Sub asCreateHtml_ContentsListJson()
'*  機能概要    : 表示内容オブジェクトのリストのJsonを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xColumnIdx
    Dim xLayoutColumnId
    Dim xContentsIdx
    Dim xTmpStr
    Response.Write "{" & vbCrLf
    For xColumnIdx = 0 To UBound(apColumnInfo1List)
        xTmpStr = ""
        If xColumnIdx > 0 Then
            xTmpStr = xTmpStr & ","
        End If
        xLayoutColumnId = "1_" & apColumnInfo1List(xColumnIdx).ColumnId
        xTmpStr = xTmpStr & """" & xLayoutColumnId & """ : {"
        Response.Write xTmpStr & vbCrLf
        
        For xContentsIdx = 0 To apColumnInfo1List(xColumnIdx).UBoundContentsInfoList
            xTmpStr = ""
            If xContentsIdx > 0 Then
                xTmpStr = xTmpStr & ","
            End If
            xTmpStr = xTmpStr & """" & apColumnInfo1List(xColumnIdx).ContentsInfoList(xContentsIdx).ContentsId & """ : "
            xTmpStr = xTmpStr & "{""contentsName"" : """ & apColumnInfo1List(xColumnIdx).ContentsInfoList(xContentsIdx).ContentsName & """"
            xTmpStr = xTmpStr & ",""defaultColumnLabel"" : """ & apColumnInfo1List(xColumnIdx).ContentsInfoList(xContentsIdx).DefaultColumnLabel & """"
            xTmpStr = xTmpStr & ",""formatType"" : " & apColumnInfo1List(xColumnIdx).ContentsInfoList(xContentsIdx).FormatType
            xTmpStr = xTmpStr & ",""defaultPosition"" : """ & apColumnInfo1List(xColumnIdx).ContentsInfoList(xContentsIdx).DefaultPosition & """"
            xTmpStr = xTmpStr & "}"
            Response.Write xTmpStr & vbCrLf
        Next
        Response.Write "}" & vbCrLf
    Next
    For xColumnIdx = 0 To UBound(apColumnInfo2List)
        xTmpStr = ","
        xLayoutColumnId = "2_" & apColumnInfo2List(xColumnIdx).ColumnId
        xTmpStr = xTmpStr & """" & xLayoutColumnId & """ : {"
        Response.Write xTmpStr & vbCrLf
        
        For xContentsIdx = 0 To apColumnInfo2List(xColumnIdx).UBoundContentsInfoList
            xTmpStr = ""
            If xContentsIdx > 0 Then
                xTmpStr = xTmpStr & ","
            End If
            xTmpStr = xTmpStr & """" & apColumnInfo2List(xColumnIdx).ContentsInfoList(xContentsIdx).ContentsId & """ : "
            xTmpStr = xTmpStr & "{""contentsName"" : """ & apColumnInfo2List(xColumnIdx).ContentsInfoList(xContentsIdx).ContentsName & """"
            xTmpStr = xTmpStr & ",""defaultColumnLabel"" : """ & apColumnInfo2List(xColumnIdx).ContentsInfoList(xContentsIdx).DefaultColumnLabel & """"
            xTmpStr = xTmpStr & ",""formatType"" : " & apColumnInfo2List(xColumnIdx).ContentsInfoList(xContentsIdx).FormatType
            xTmpStr = xTmpStr & ",""defaultPosition"" : """ & apColumnInfo2List(xColumnIdx).ContentsInfoList(xContentsIdx).DefaultPosition & """"
            xTmpStr = xTmpStr & "}"
            Response.Write xTmpStr & vbCrLf
        Next
        Response.Write "}" & vbCrLf
    Next
    Response.Write "}"
End Sub



Sub asCreateHtml_ItemDetailLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_ItemDetailLayer()
'*  機能概要    : 調理工程表項目詳細レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
<div id="divItemDetailLayer" class="PopupWrapper">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
    <div class="divTitleBox1 divTitleBox1_ta">
        <div class="divTitleBox2 divTitleBox2_ta">
            <div class="divTitleBox3">項目詳細レイヤ</div>
        </div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divItemDetailMain" style="margin-top: 10px;">
        <table width="100%" class="tbl_radius tbl_shadow tbl_border">
        <tr>
            <td class="cell_header" width="120px">
                項目No
            </td>
            <td class="cell_field" nowrap>
                <span id="lngColNumber_Layer">1</span>
            </td>
        </tr>
        <tr>
            <td class="cell_header" width="120px">
                表示
            </td>
            <td class="cell_field" nowrap>
                <input type="checkbox" id="lngDisplayFlag_Layer" class="lngDisplayFlag" value="1" checked />
            </td>
        </tr>
        <tr>
            <td class="cell_header" width="120px">
                帳票項目名
            </td>
            <td class="cell_field" nowrap>
                <input type="text" id="strColumnLabel_Layer" class="strColumnLabel txt_100per" maxlength="30"
                 value="" />
            </td>
        </tr>
        <tr>
            <td class="cell_header" width="120px">
                表示内容
            </td>
            <td class="cell_field" nowrap>
                <select id="strContentsType_Layer" class="sel_100per nodisp">
                </select>
                <span id="lblContentsType_Layer" class="nodisp"></span>
            </td>
        </tr>
        <tr>
            <td class="cell_header" width="120px">
                表示位置
            </td>
            <td class="cell_field" nowrap>
                <div id="divPosition_Layer">
                <label for="lngPosition_Layer_<% cwStr(P_CON_POSITION_LEFT) %>">
                    <input type="radio" name="lngPosition_Layer" id="lngPosition_Layer_<% cwStr(P_CON_POSITION_LEFT) %>"
                     class="lngPosition" value="<% cwStr(P_CON_POSITION_LEFT) %>"
                     checked
                     />左
                </label>
                <label for="lngPosition_Layer_<% cwStr(P_CON_POSITION_CENTER) %>">
                    <input type="radio" name="lngPosition_Layer" id="lngPosition_Layer_<% cwStr(P_CON_POSITION_CENTER) %>"
                     class="lngPosition" value="<% cwStr(P_CON_POSITION_CENTER) %>"
                     />中央
                </label>
                <label for="lngPosition_Layer_<% cwStr(P_CON_POSITION_RIGHT) %>">
                    <input type="radio" name="lngPosition_Layer" id="lngPosition_Layer_<% cwStr(P_CON_POSITION_RIGHT) %>"
                     class="lngPosition" value="<% cwStr(P_CON_POSITION_RIGHT) %>"
                     />右
                </label>
                </div>
            </td>
        </tr>
        <tr>
            <td class="cell_header" width="120px">
                小数点以下端数処理
            </td>
            <td class="cell_field" nowrap>
                <div id="divRounding_Layer" class="nodisp">
                <select id="lngRoundingDigit_Layer" class="lngRoundingDigit">
                    <option value="<% cwStr(P_CON_ROUNDING_DIGIT_0) %>">第一位</option>
                    <option value="<% cwStr(P_CON_ROUNDING_DIGIT_1) %>">第二位</option>
                    <option value="<% cwStr(P_CON_ROUNDING_DIGIT_2) %>">第三位</option>
                    <option value="<% cwStr(P_CON_ROUNDING_DIGIT_3) %>">第四位</option>
                </select>
                <select id="lngRoundingMethod_Layer" class="lngRoundingMethod">
                    <option value="<% cwStr(G_CON_HASU_SHORI_METHOD_CEILING) %>">切上げ</option>
                    <option value="<% cwStr(G_CON_HASU_SHORI_METHOD_ROUND) %>">四捨五入</option>
                    <option value="<% cwStr(G_CON_HASU_SHORI_METHOD_FLOOR) %>">切捨て</option>
                </select>
                </div>
            </td>
        </tr>
        <tr>
            <td class="cell_header" width="120px">
                出力形式
            </td>
            <td class="cell_field" nowrap>
                <div id="divOutputFormat_Layer" class="nodisp">
                <select id="lngOutputFormat_Layer" class="sel_100per">
                </select>
                </div>
            </td>
        </tr>
        <tr>
            <td class="cell_header" width="120px">
                店舗への表示
            </td>
            <td class="cell_field" nowrap>
                <div id="divHideFromTenpo_Layer" class="nodisp">
                <label for="lngHideFromTenpo_Layer">
                    <input type="checkbox" id="lngHideFromTenpo_Layer" value="1"
                     />表示しない
                </label>
                </div>
            </td>
        </tr>
        <tr>
            <td class="cell_header" width="120px">
                未入力時の表示
            </td>
            <td class="cell_field" nowrap>
                <div id="divHideIfNoInput_Layer" class="nodisp">
                <label for="lngHideIfNoInput_Layer">
                    <input type="checkbox" id="lngHideIfNoInput_Layer" value="1"
                     />表示しない
                </label>
                </div>
            </td>
        </tr>
        </table>
    </div>
    <img src="<% cwStr(G_CON_IMG_BTN_REFLECT_TO_LIST) %>" alt="反映" title="反映" class="img_button img_right"
     id="imgReflect_Layer" name="imgReflect_Layer" style="margin-top: 20px;">
</div>

<%
End Sub
%>
