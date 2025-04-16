<!-- makeKouteihyo_html.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'*              : Rev 24.8.9   V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'************************************************************************
    Dim xIdx
    Dim xlngShokuzaiTabWidth

    If apblnUseShokuzai Then
        '最新、公開中のデータ作成
        Call asCreateShokuzaiInformationLatest()
        xlngShokuzaiTabWidth = 0
        If (UBound(apRecipiTableInfoLatestList, 1) > 0) Then
            For xIdx = 0 To UBound(apRecipiTableInfoLatestList, 2)
                xlngShokuzaiTabWidth = xlngShokuzaiTabWidth + apRecipiTableInfoLatestList(0, xIdx).Width + 13
            Next
        End If
        Select Case aplngKoukaiStatus
            Case P_CON_KOUKAISTATUS_KOUKAI, P_CON_KOUKAISTATUS_KOUKAI_NOWEDIT
                Call asCreateShokuzaiInformationKoukai()
                Call asSetStatus_ShokuzaiKoukai(apRecipiTableInfoKoukaiList, apRecipiTableInfoLatestList)
                Call asSetStatus_ShokuzaiLatest(apRecipiTableInfoLatestList, apRecipiTableInfoKoukaiList)
                If (UBound(apRecipiTableInfoKoukaiList, 1) > 0) Then
                    For xIdx = 0 To UBound(apRecipiTableInfoKoukaiList, 2)
                        xlngShokuzaiTabWidth = xlngShokuzaiTabWidth + apRecipiTableInfoKoukaiList(0, xIdx).Width + 13
                    Next
                End If
        End Select
    End If

'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message

Dim xstrTabNameMenu
If aplngBaseMenuKubun = P_CON_MENU_KUBUN_HANSEIHIN Then
    xstrTabNameMenu = "半製品食材情報"
Else
    xstrTabNameMenu = "メニュー情報"
End If

'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<div id="divMeisai" style="height:auto;">
    <form id="frmMain" name="frmMain">
        <div class="div_TabTitle" id="divTab">
            <table class="tbl_radius tbl_shadow tbl_tabTitle"  id="id_tabTitle">
                <tr>
                    <% If apblnUseMenu Then %>
                    <td class="cell_header cell_center cell_tabTitle cell_tabTitleSelected" id="tab_Menu">
                       <label><% cwStr(xstrTabNameMenu) %></label> 
                    </td>
                    <% End If %>
                    <% If apblnUseShokuzai Then %>
                    <td class="cell_field cell_center cell_tabTitle cell_tabTitleUnSelected" id="tab_Shokuzai">
                       <label>使用食材情報</label> 
                    </td>
                    <% End If %>
                    <% If apblnUseKoutei Then %>
                    <td class="cell_field cell_center cell_tabTitle cell_tabTitleUnSelected" id="tab_Koutei">
                       <label>調理工程情報</label> 
                    </td>
                    <% End If %>
                    <% If apblnUseAllergen Or apblnUseCallory Then %>
                    <td class="cell_field cell_center cell_tabTitle cell_tabTitleUnSelected" id="tab_Allergen">
                       <label>アレルゲン情報</label> 
                    </td>
                    <% End If %>
                </tr>
            </table>
            <div class="tabUnderLine">&nbsp;</div>
        </div>
        <br />

        <%'セッションチェック用hidden項目%>
        <%Call csSessionCheck_hiddenHtml()%>
        <%'共通セレクトボックス・レイヤー用hidden項目 %>
        <input type="hidden" id="idSelect_Common_Mode"              value="<% cwStr(aplngFcMode) %>" />
        <input type="hidden" id="idSelect_Common_LogonKigyoCd"      value="<% cwStr(aplngLogonKigyoCd) %>" />
        <input type="hidden" id="idSelect_Common_LogonUserId"       value="<% cwStr(apstrLogonUserId) %>" />
        <input type="hidden" id="idSelect_Common_TenpoKubun"        value="<% cwStr(aplngTenpoKbn) %>" />
        <input type="hidden" id="idSelect_Common_KitenDay"          value="<% cwStr(apstrKitenDay) %>" />
        <input type="hidden" id="idSelect_Common_FormId"            aspitignore="true" value="frmKensaku" />
        <input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" aspitignore="true" value="afAjaxWaitShow" />
        <input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" aspitignore="true" value="afAjaxWaitHide" />
        <input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   aspitignore="true" value="afAjaxSearch_EscapeSJIS" />
        
        <%' hidden値' %>
        <input type="hidden" id="kouteihyoid"   value="<% cwStr(apstrBaseKouteihyoId) %>" />
        <input type="hidden" id="layoutcode"    value="<% cwStr(aplngBaseLayoutCode) %>" />
        <input type="hidden" id="copykouteihyoid" value="<% cwStr(apstrCopyKouteihyoId) %>" />
        <input type="hidden" id="kigyocode"     value="<% cwStr(aplngBaseKigyoCode) %>" />
        <input type="hidden" id="gyotaicode"    value="<% cwStr(aplngBaseGyotaiCode) %>" />
        <input type="hidden" id="gyotainame"    value="<% cwStr(apDicInitialValuesMenu.Item("業態名称")) %>" />
        <input type="hidden" id="tenpocode"     value="<% cwStr(aplngBaseTenpoCode) %>" />
        <input type="hidden" id="tenponame"     value="<% cwStr(apDicInitialValuesMenu.Item("店舗名称")) %>" />
        <input type="hidden" id="menukubun"     value="<% cwStr(aplngBaseMenuKubun) %>" />
        <input type="hidden" id="menucode"      value="<% cwStr(apstrBaseMenuCode) %>" />
        <input type="hidden" id="newoldkubun"   value="<% cwStr(aplngBaseNewOldKubun) %>" />
        <input type="hidden" id="recipekubun"   value="<% cwStr(aplngBaseRecipeKubun) %>" />
        <input type="hidden" id="submenukubun"  value="<% cwStr(aplngBaseSubMenuCode) %>" />
        <input type="hidden" id="basekouteikubun" value="<% cwStr(aplngBaseKouteiKubun) %>" />
        <input type="hidden" id="operationstartdatetime"  value="<% cwStr(apstrOperationStartDatetime) %>" />
        <input type="hidden" id="masteramount"  value="<% cwStr(apcurMasterAmount) %>" />
        <input type="hidden" id="createamount"  value="<% cwStr(Trim(CStr(apDicInitialValues.Item("R02_02c_0")))) %>" />
        <input type="hidden" id="createstatus"  value="<% cwStr(aplngCreateStatus) %>" />
        <input type="hidden" id="zeihyojiKubun"  value="<% cwStr(aplngBaseZeihyojiKubun) %>" />
    </form>

    <form id="frmMenu" name="frmMenu">
        <div class="div_TabContents" id="div_Menu">
            <div class="div_TabCommon" id="div_TabCommonMenu">
                <%  '共通部作成
                    Call asCreateHtmlTabCommon(P_CON_TAB_NUMBER_MENU)
                %>
            </div>
            <div class="div_TabUnique div_TabUniqueWidth" id="div_TabUniqueMenu">
                <%  '固有部作成
                    Call asCreateHtmlTabMenu()
                %>
            </div>
        </div>
    </form>
    <form id="frmShokuzai" name="frmShokuzai">
        <% If apblnUseShokuzai Then %>
        <div class="div_TabContents" id="div_Shokuzai" style="display:none;">
            <div class="div_TabCommon" id="div_TabCommonShokuzai">
                <%  '共通部作成
                    Call asCreateHtmlTabCommon(P_CON_TAB_NUMBER_SHOKUZAI)
                %>
            </div>
            <div class="div_TabUniqueShokuzai" id="div_TabUniqueShokuzai" >
                <%  '固有部作成
                    Call asCreateHtmlTabShokuzai(xlngShokuzaiTabWidth)
                %>
            </div>
        </div>
        <% End If %>
    </form>
    <form id="frmKoutei" name="frmKoutei">
        <% If apblnUseKoutei Then %>
        <div class="div_TabContents" id="div_Koutei" style="display:none;">
            <div class="div_TabCommon" id="div_TabCommonKoutei">
                <%  '共通部作成
                    Call asCreateHtmlTabCommon(P_CON_TAB_NUMBER_KOUTEI)
                %>
            </div>
            <div class="div_TabUnique div_TabUniqueWidth" id="div_TabUniqueKoutei">
                <%  '固有部作成
                    Call asCreateHtmlTabKoutei()
                %>
            </div>
        </div>
        <% End If %>
    </form>
    <form id="frmAllergen" name="frmAllergen">
        <% If apblnUseAllergen Or apblnUseCallory Then %>
        <div class="div_TabContents" id="div_Allergen" style="display:none;">
            <div class="div_TabCommon" id="div_TabCommonAllergen">
                <%  '共通部作成
                    Call asCreateHtmlTabCommon(P_CON_TAB_NUMBER_ALLERGEN)
                %>
            </div>
            <div class="div_TabUnique div_TabUniqueWidth" id="div_TabUniqueAllergen">
                <%  '固有部作成
                    Call asCreateHtmlTabAllergen()
                %>
            </div>
        </div>
        <% End If %>
    </form>


</div>


<%
'--------------------------------------------------
' 画像表示レイヤ
'--------------------------------------------------
%>
<div id="divPreviewImageLayer" class="PopupWrapper">
    <img src="" alt="" title="" class="img_button PopupCloser" id="imgPreview">
</div>

<%
'--------------------------------------------------
' 作成作業再開用FORM
'--------------------------------------------------
%>
<form name="frmRestartTCF090" action="./default.asp" target="_self" method="post">
    <input type="hidden" name="kouteihyoid" />
    <input type="hidden" name="layoutcode" />
    <input type="hidden" name="kigyocode" />
    <input type="hidden" name="gyotaicode" />
    <input type="hidden" name="tenpocode" />
    <input type="hidden" name="menukubun" />
    <input type="hidden" name="menucode" />
    <input type="hidden" name="newoldkubun" />
    <input type="hidden" name="recipekubun" />
    <input type="hidden" name="submenukubun" />
    <input type="hidden" name="zeihyojiKubun" />
    <%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
</form>
<%
'--------------------------------------------------
' 非公開店舗選択（公開設定画面へ遷移）用FORM
'--------------------------------------------------
Call asCreateHtml_GoToKoukaiSettei()

'--------------------------------------------------
' 画像ポップアップ表示用FORM
'--------------------------------------------------
Call csCreateHtml_FormShowImage("frmShowImage", agstrLogName)

End Sub

Sub asCreateHtml_GoToKoukaiSettei()
'************************************************************************
'*  関数名      : Sub asCreateHtml_GoToKoukaiSettei()
'*  機能概要    : 公開設定画面（TCF110）遷移用のFORM
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
%>
<form name="frmGotoTCF110" action="./../tcf110/default.asp" target="_self" method="post">
    <input type="hidden" name="kouteihyoid" />
    <input type="hidden" name="lngChouriKouteiKubun" />
    <input type="hidden" name="gyotaicode" />
    <input type="hidden" name="gyotainame" />
    <input type="hidden" name="newoldkubun" />
    <input type="hidden" name="menucode" />
    <%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
</form>

<%
End Sub


Sub asCreateHtmlTabCommon(ByVal vlngMyTabNumber)
'************************************************************************
'*  関数名      : asCreateHtmlTabCommon
'*  機能概要    : タブ内共通部の作成
'*  引数        : ByVal vlngMyTabNumber   : タブ番号（1～4）
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xstrIdResetButton
    xstrIdResetButton = "imgReset_" + CStr(vlngMyTabNumber)
    Dim xstrMenuCd
    Dim xstrMenuName

    If aplngBaseKouteiKubun = P_CON_KOUTEI_KUBUN_HANSEIHIN Then
        xstrMenuCd   = "食材ｺｰﾄﾞ"
        xstrMenuName = "食材名称"
    Else
        xstrMenuCd   = "ﾒﾆｭｰｺｰﾄﾞ"
        xstrMenuName = "ﾒﾆｭｰ名称"
    End If
    %>
    <table class="tbl_radius tbl_shadow tbl_border left">
        <tr>
            <td class="cell_header cell_center" style="width:50px">
                新区分
            </td>
            <td class="cell_header cell_center" style="width:80px">
                開始日
            </td>
    <% 
    If aplngBaseKouteiKubun = P_CON_KOUTEI_KUBUN_HANSEIHIN Then
        '半製品の場合は店舗、業態情報は表示しない
    Else 
        If aplngBaseTenpoCode <> 0 Then 
    %>
            <td class="cell_header cell_center" style="width:80px">
                店舗ｺｰﾄﾞ
            </td>
            <td class="cell_header cell_center" style="width:150px">
                店舗名称
            </td>
        <% 
        Else 
        %>
            <td class="cell_header cell_center" style="width:80px">
                業態ｺｰﾄﾞ
            </td>
            <td class="cell_header cell_center" style="width:150px">
                業態名称
            </td>
        <% 
        End If
    End If 
    %>
            <td class="cell_header cell_center" style="width:100px">
                <% cwStr(xstrMenuCd) %>
            </td>
            <td class="cell_header cell_center" style="width:150px">
                <% cwStr(xstrMenuName) %>
            </td>
    <% If aplngBaseKouteiKubun = P_CON_KOUTEI_KUBUN_HANSEIHIN Then %>
            <td class="cell_header cell_center" style="width:80px">
                在庫単位
            </td>
    <% End If %>
    <% If vlngMyTabNumber = P_CON_TAB_NUMBER_SHOKUZAI Then %>
            <td class="cell_header cell_center" style="width:50px">
                原価
            </td>
    <% End If %>
        </tr>
        <tr>
            <td class="cell_field cell_center">
                <% '新区分
                    Select Case CLng(apDicInitialValuesMenu.Item("新旧区分"))
                        Case P_CON_NEWOLD_KUBUN_COMMON
                            '出力なし
                        Case P_CON_NEWOLD_KUBUN_OLD
                            cwStr("旧")
                        Case P_CON_NEWOLD_KUBUN_NEW
                            cwStr("新")
                    End Select
                %>
            </td>
            <td class="cell_field cell_center">
                <% '開始日
                    Select Case apDicInitialValuesMenu.Item("開始日")
                        Case "", "0000/00/00", "9999/99/99"
                            '出力なし
                        Case Else
                            '上記以外の場合、そのまま出力
                            cwStr(apDicInitialValuesMenu.Item("開始日"))
                    End Select
                %>
            </td>
    <% 
    If aplngBaseKouteiKubun <> P_CON_KOUTEI_KUBUN_HANSEIHIN Then
        '半製品の場合は店舗、業態情報は表示しない
        If aplngBaseTenpoCode <> 0 Then 
    %>
            <td class="cell_field cell_center">
                <% '店舗ｺｰﾄﾞ
                    cwStr(apDicInitialValuesMenu.Item("店舗CD"))
                %>
            </td>
            <td class="cell_field cell_left">
                <% '店舗名称
                    cwStr(apDicInitialValuesMenu.Item("店舗名称"))
                %>
            </td>
        <% 
        Else 
        %>
            <td class="cell_field cell_center">
                <% '業態ｺｰﾄﾞ
                    cwStr(apDicInitialValuesMenu.Item("業態CD"))
                %>
            </td>
            <td class="cell_field cell_left">
                <% '業態名称
                    cwStr(apDicInitialValuesMenu.Item("業態名称"))
                %>
            </td>
        <% 
        End If
    End If 
    %>
            <td class="cell_field cell_center">
                <% 'ﾒﾆｭｰｺｰﾄﾞ
                    cwStr(apDicInitialValuesMenu.Item("メニューCD"))
                %>
            </td>
            <td class="cell_field cell_left">
                <% 'ﾒﾆｭｰ名称
                    cwStr(apDicInitialValuesMenu.Item("メニュー名称"))
                %>
            </td>
    <% If aplngBaseKouteiKubun = P_CON_KOUTEI_KUBUN_HANSEIHIN Then %>
            <td class="cell_field cell_center">
                <% '単位名称（在庫単位）
                    cwStr(apDicInitialValuesMenu.Item("単位名称"))
                %>
            </td>
    <% End If %>
    <% If vlngMyTabNumber = P_CON_TAB_NUMBER_SHOKUZAI Then %>
            <td class="cell_field cell_center">
                <span id="id_header_genka">
                <% '原価
                    cwStr(afFormatNumberComma(CStr(apDicInitialValuesMenu.Item("原価")), 0, 3))
                %>
                </span>
            </td>
    <% End If %>
        </tr>
    </table>
    <% 
    If vlngMyTabNumber <> P_CON_TAB_NUMBER_SHOKUZAI Then 
    %>
    <div class="div_ResetButton">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_RESET) %>" id="<% cwStr(xstrIdResetButton) %>" name="imgReset" class="img_button right" style="margin-top: 10px;vertical-align:bottom;" alt="入力リセット" title="入力リセット" />
    </div>
    <div class="clearfix"></div>
    <% 
    End If

End Sub


Sub asCreateHtmlTabMenu()
'************************************************************************
'*  関数名      : asCreateHtmlTabMenu
'*  機能概要    : メニュータブ固有部の作成
'*  引数        : 
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xlngColspan

    Select Case aplngKoukaiStatus
        Case P_CON_KOUKAISTATUS_KOUKAI, P_CON_KOUKAISTATUS_KOUKAI_NOWEDIT
            xlngColspan = 2
        Case Else
            xlngColspan = 1
    End Select
%>
    <% 'HTML作成 %>
    <table class="tbl_radius tbl_shadow tbl_border"  style="table-layout:fixed">
        <% 'ヘッダ %>
        <tr>
            <td class="cell_header cell_center cell_WidthMenuLabel">
                帳票項目名
            </td>
            <td class="cell_header cell_center cell_WidthMenuValue" colspan="<% cwStr(xlngColspan) %>">
                表示内容
            </td>
            <td class="cell_header cell_center cell_WidthMenuNote">
                入力時注意事項
            </td>
        </tr>

        <% 'データ 
            Call asCreateHtmlTabMenuDetail()
        %>

    </table>

<%
End Sub


Sub asCreateHtmlTabMenuDetail()
'************************************************************************
'*  関数名      : asCreateHtmlTabMenu
'*  機能概要    : メニュータブ固有部の行作成
'*  引数        : 
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Const X_CON_CHOHYO_KOUMOKU_00 = "R00"
    Const X_CON_CHOHYO_KOUMOKU_01 = "R01"
    Const X_CON_CHOHYO_KOUMOKU_02 = "R02"
    Const X_CON_CHOHYO_KOUMOKU_03 = "R03"
    Const X_CON_CHOHYO_KOUMOKU_04 = "R04"
    Dim xIdx

    'メニュータブ（R01～R04）の出力（除外の表示内容IDも考慮）
    If apDBResult_LayoutDetailJoin.RecordCnt > 0 Then
        For xIdx = 0 To apDBResult_LayoutDetailJoin.RecordCnt - 1
            If CLng(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_NAY_KUBUN, xIdx)) = P_CON_HYOJINAIYO_KUBUN_LABEL Then
                'ラベルのみの項目は表示自体しない
            ElseIf apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_HYOJI_NAIYOID, xIdx) = "R00_010" Then
                '区分値以外で除外対象の表示内容ID
                'R00_010：出力日時
            Else
                'ラベルのみでない場合は、帳票項目IDにあわせて「表示するタブ」を選ぶ
                Select Case Mid(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_CHOHYO_KOUMOKUID, xIdx), 1, 3)
                    Case X_CON_CHOHYO_KOUMOKU_00, X_CON_CHOHYO_KOUMOKU_01, X_CON_CHOHYO_KOUMOKU_02, X_CON_CHOHYO_KOUMOKU_03, X_CON_CHOHYO_KOUMOKU_04
                        Call asCreateHtmlTabMenuOneLine(xIdx)
                End Select
        
            End If
        Next
    End If
End Sub


Sub asCreateHtmlTabMenuOneLine(ByVal vIdx)
'************************************************************************
'*  関数名      : asCreateHtmlTabMenuOneLine
'*  機能概要    : メニュータブの表１行生成
'*  引数        : vIdx    ：表示対象帳票項目のIdx値
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xlngColspan
    Dim xstrImageValue
    Dim xblnImageLoad
    Dim xstrLatestValue
    Dim xstrKoukaiValue
    Dim xstrAddClass
    Dim xstrId
    Dim xstrWidthClass

    'colspan設定
    'DB参照（メニュー）で、公開中のデータ有りの場合に「1」（左右表示）
    xstrAddClass = ""
    Select Case aplngKoukaiStatus
        Case P_CON_KOUKAISTATUS_KOUKAI, P_CON_KOUKAISTATUS_KOUKAI_NOWEDIT
            xstrLatestValue = CStr(afGetInitialValueMain(vIdx))
            xstrKoukaiValue = CStr(afGetInitialValueMain_Koukai(vIdx))
            If CLng(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_NAY_KUBUN, vIdx)) = P_CON_HYOJINAIYO_KUBUN_DB_MENU Then
                xlngColspan = 1
                xstrWidthClass = " cell_WidthMenuValue_Half "
                '彩色
                If (xstrLatestValue <> xstrKoukaiValue) Then
                    '最新と公開とで差異がある場合のクラス設定
                    xstrAddClass = " cell_isDifferent "
                End If
            Else
                xlngColspan = 2
                xstrWidthClass = " cell_WidthMenuValue "
            End If
        Case Else
            xlngColspan = 1
            xstrWidthClass = " cell_WidthMenuValue "
    End Select

    %>
    <tr>
        <% '項目名td %>
        <td class="cell_header cell_left cell_WidthMenuLabel">
            <%
                cwStr(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_CHOHYO_KOUMOKUNAME, vIdx))
            %>
        </td>
        <% '内容td %>
        <td class="cell_field cell_left <% cwStr(xstrAddClass) %> <% cwStr(xstrWidthClass) %>" colspan="<% cwStr(xlngColspan) %>">
            <%  '区分により出力分岐
                Select Case CLng(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_NAY_KUBUN, vIdx))
                    Case P_CON_HYOJINAIYO_KUBUN_FULL_PITCH, P_CON_HYOJINAIYO_KUBUN_HALF_PITCH, P_CON_HYOJINAIYO_KUBUN_NUMBER
                        If CLng(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_CHO_NUMBEROF_ROW, vIdx)) = 1 Then
                            'TEXTBOX
                            Call asCreateHtmlTextBox(vIdx)
                        Else
                            'TEXTAREA
                            Call asCreateHtmlTextArea(vIdx)
                        End If

                    Case P_CON_HYOJINAIYO_KUBUN_IMAGE
                        'IMAGE(R02_010のみ前提)
                        xstrImageValue = afGetInitialValueMain(vIdx)
                        If xstrImageValue = "" Then
                            xblnImageLoad  = false
                        Else 
                            xblnImageLoad  = True
                        End If
                        Call csCreateUploaderHtml("id_R02_010_0", True, True, P_CON_DROPAREA_SIZE_MENU_WIDTH, P_CON_DROPAREA_SIZE_MENU_HEIGHT)
                        Call asCreateImageButtons("id_R02_010_0", xblnImageLoad)
                        Call asCreateUploaderHiddenValues("id_R02_010_0", xstrImageValue)
                        Call asCreateHtmlHiddenValues("id_R02_010_0", _
                                      apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_CHO_NUMBEROF_COLUMUN_BYTE, vIdx), _
                                      apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_CHO_NUMBEROF_ROW, vIdx), _
                                      apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_NAY_KUBUN, vIdx))

                    Case P_CON_HYOJINAIYO_KUBUN_SPECIAL
                        Select Case  CStr(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_HYOJI_NAIYOID, vIdx))
                            Case "R02_02c"
                                '半製品時の倍率特殊設定
                                Call asCreateHtmlBairitsuSpecial(vIdx)
                            Case Else
                                '無し
                                'MEMO：16_059の初回開発時点で他のパターン無し。特殊設定で他パターンがあれば表示内容ID単位でここに追加していくこと。
                        End Select
                    Case P_CON_HYOJINAIYO_KUBUN_SYSTEM
                        'システム設定値
                        Call asCreateHtmlSystemValue(vIdx)

                    Case P_CON_HYOJINAIYO_KUBUN_DB_MENU
                        'DB設定値
                        Call asCreateHtmlDBValue(vIdx)
                    Case P_CON_HYOJINAIYO_KUBUN_DB_RECIPE
                        'DB設定値
                        Call asCreateHtmlDBValue(vIdx)
                    Case Else
                        '区分該当ナシは出力なし
                End Select
            %>
        </td>
        <%
        '公開中有りの場合の公開情報表示エリア
        xstrId = afNamingByIndex(vIdx, 0)
        Select Case aplngKoukaiStatus
            Case P_CON_KOUKAISTATUS_KOUKAI, P_CON_KOUKAISTATUS_KOUKAI_NOWEDIT
                If CLng(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_NAY_KUBUN, vIdx)) = P_CON_HYOJINAIYO_KUBUN_DB_MENU Then
        %>
        <td class="cell_field cell_left cell_deleted" colspan="1">
            <span id="<% cwStr(xstrId) %>_SPAN_KOUKAI"><% cwStr(afGetInitialValueMain_Koukai(vIdx)) %></span>
        </td>
        <%
                End If
        End Select
         %>
        <% '説明td %>
        <td class="cell_field cell_left cell_WidthMenuNote">
            <label>
            <%
                cwStr(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_NAY_HINTS, vIdx))
            %>
            </label>
        </td>
    </tr>
<%
End Sub


Sub asCreateHtmlTextBox(ByVal vIdx)
'************************************************************************
'*  関数名      : asCreateHtmlTextBox
'*  機能概要    : テキストボックス生成
'*  引数        : vIdx    ：表示対象帳票項目のIdx値
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xlngKubun
    Dim xlngLength
    Dim xstrId
    Dim xstrClass
    Dim xstrMaxLength
    Dim xstrValue

    '区分と列バイト数をとっておく
    xlngKubun  = CLng(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_NAY_KUBUN, vIdx))
    xlngLength = CLng(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_CHO_NUMBEROF_COLUMUN_BYTE, vIdx))

    'ID
    xstrId = afNamingByIndex(vIdx, 0)
    
    'class
    xstrClass = ""
    Select Case xlngKubun
        Case P_CON_HYOJINAIYO_KUBUN_FULL_PITCH
                xstrClass = xstrClass & "txt_100per txt_left "
        Case P_CON_HYOJINAIYO_KUBUN_HALF_PITCH
                xstrClass = xstrClass & "txtAlphabet txt_left "
        Case P_CON_HYOJINAIYO_KUBUN_NUMBER
            If 1 <= xlngLength And xlngLength <= 13  Then
                xstrClass = xstrClass & "txtNum" & CStr(xlngLength) & " "
            Else
                xstrClass = xstrClass & "txt_100per "
            End If
            xstrClass = xstrClass & "txt_right "
        Case P_CON_HYOJINAIYO_KUBUN_SPECIAL
            Select Case  apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_HYOJI_NAIYOID, vIdx) 
                Case "R02_02c"
                    '半製品時の倍率特殊設定
                    'この特殊項目はDB上の長さは「20」となっているが、実際入力としての「20」は大きすぎるため、10文字で制限をかける
                    xlngLength = 10
                    xstrClass = xstrClass & "txtNum" & CStr(xlngLength) & " "
                    xstrClass = xstrClass & "txt_right "
                Case Else
                    '無し
                    'MEMO：16_059の初回開発時点で他のパターン無し。特殊設定で他パターンがあれば表示内容ID単位でここに追加していくこと。
            End Select

    End Select

    'maxlength
    xstrMaxLength = ""
    Select Case xlngKubun 
        Case P_CON_HYOJINAIYO_KUBUN_HALF_PITCH, P_CON_HYOJINAIYO_KUBUN_NUMBER, P_CON_HYOJINAIYO_KUBUN_SPECIAL
            xstrMaxLength = CStr(xlngLength)
        Case P_CON_HYOJINAIYO_KUBUN_FULL_PITCH
            xstrMaxLength = CStr(xlngLength)
    End Select

    'value（初期値）
    xstrValue = afGetInitialValueMain(vIdx)


    '出力
    %>
    <input type="text" id="<% cwStr(xstrId) %>" name="name_inputitem_textbox" class="<% cwStr(xstrClass) %>" maxlength="<% cwStr(xstrMaxLength) %>" value="<% cwStr(xstrValue) %>" onblur="afValidateInput_OnBlurTextbox()"/>
    <br />
    <span id="<% cwStr(xstrId) %>_ErrMsg" class="validateMessage"></span>
    <%
    'Hidden領域の作成
    Call asCreateHtmlHiddenValues(xstrId, _
                                  apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_CHO_NUMBEROF_COLUMUN_BYTE, vIdx), _
                                  apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_CHO_NUMBEROF_ROW, vIdx), _
                                  apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_NAY_KUBUN, vIdx))

End Sub


Sub asCreateHtmlTextArea(ByVal vIdx)
'************************************************************************
'*  関数名      : asCreateHtmlTextArea
'*  機能概要    : テキストエリア生成
'*  引数        : vIdx    ：表示対象帳票項目のIdx値
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xstrId
    Dim xstrClass
    Dim xstrValue
    Dim xstrCols
    Dim xstrRows
    Dim xlngWidth

    'ID
    xstrId = afNamingByIndex(vIdx, 0)

    'class
    xstrClass = "textarea_margin"

    'Cols、高さ
    xstrCols = apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_CHO_NUMBEROF_COLUMUN_BYTE, vIdx)
    xstrRows = apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_CHO_NUMBEROF_ROW, vIdx)
    '幅（Width）
    xlngWidth = afGetTextareaWidth(CLng(xstrCols))

    'value（初期値）
    xstrValue = afGetInitialValueMain(vIdx)

    '出力
    %>
    <textarea id="<% cwStr(xstrId) %>" name="name_inputitem_textarea" class="<% cwStr(xstrClass) %>" style="width:<% cwStr(xlngWidth) %>px" rows="<% cwStr(xstrRows) %>" onblur="afValidateInput_OnBlurTextarea()"><% cwStr(xstrValue) %></textarea>
    <br />
    <span id="<% cwStr(xstrId) %>_ErrMsg" class="validateMessage"></span>
    <%
    'Hidden領域の作成
    Call asCreateHtmlHiddenValues(xstrId, _
                            apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_CHO_NUMBEROF_COLUMUN_BYTE, vIdx), _
                            apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_CHO_NUMBEROF_ROW, vIdx), _
                            apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_NAY_KUBUN, vIdx))

End Sub


Sub asCreateHtmlBairitsuSpecial(ByVal vIdx) 
'************************************************************************
'*  関数名      : asCreateHtmlBairitsuSpecial
'*  機能概要    : 特殊エリアの場合のHTML作成
'*  引数        : vIdx    ：表示対象帳票項目のIdx値
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xstrId
    Dim xstrClass
    Dim xstrValue
    Dim xstrCols
    Dim xstrRows

    If aplngBaseMenuKubun = P_CON_MENU_KUBUN_MENU Then
        xstrId = afNamingByIndex(vIdx, 0)
        '通常メニューの場合、ラベル「1個」
        %>
        <label>1個</label>
        <input type="hidden" value="1" id="<% cwStr(xstrId) %>" />
        <%
        Call asCreateHtmlHiddenValues(xstrId, _
                                      apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_CHO_NUMBEROF_COLUMUN_BYTE, vIdx), _
                                      apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_CHO_NUMBEROF_ROW, vIdx), _
                                      apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_NAY_KUBUN, vIdx))
    Else
        '半製品の場合、テキストボックス
        Call asCreateHtmlTextBox(vIdx)
    End If

End Sub


Sub asCreateHtmlSystemValue(ByVal vIdx)
'************************************************************************
'*  関数名      : asCreateHtmlSystemValue
'*  機能概要    : システム設定値のHTML作成
'*  引数        : vIdx    ：表示対象帳票項目のIdx値
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xstrValue
    Dim xstrId
    xstrValue = afGetInitialValueMain(vIdx)
    xstrId    = afNamingByIndex(vIdx, 0)

    %>
    <input type="hidden" id="<% cwStr(xstrId) %>" value="<% cwStr(xstrValue) %>" />
    <% cwStr(xstrValue) %>
    <%
End Sub


Sub asCreateHtmlDBValue(ByVal vIdx)
'************************************************************************
'*  関数名      : asCreateHtmlDBValue
'*  機能概要    : DB値のHTML作成
'*  引数        : vIdx    ：表示対象帳票項目のIdx値
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xstrValue
    Dim xstrId
    xstrValue = afGetInitialValueMain(vIdx)
    xstrId    = afNamingByIndex(vIdx, 0)


    %>
    <input type="hidden" id="<% cwStr(xstrId) %>" value="<% cwStr(xstrValue) %>" />
    <span id="<% cwStr(xstrId) %>_SPAN"><% cwStr(xstrValue) %></span>
<%
End Sub


Sub asCreateShokuzaiInformationLatest()
'************************************************************************
'*  関数名      : asCreateShokuzaiInformationLatest
'*  機能概要    : 食材の「マスタ最新情報」表示用データ作成
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xIdx
    Dim xIdxRow
    Dim xIdxCol
    Dim xstrNaiyoId
    Dim xlngColCount
    Dim xlngRowCount
    Dim xblnShokuzaiCodeDisp

    Dim xstrKey
    Dim xstrEdabanNow
    Dim xstrEdabanPre

    Const X_CON_RECIPE_PREFIX = "R06"

    xlngColCount = 0
    xlngRowCount = 0
    xblnShokuzaiCodeDisp = False

    If UBound(apDicInitialValuesRecipe) < 0 Then
        Redim apRecipiTableInfoLatestList(0, 0)

        Exit Sub
    End If
    'レイアウトから「R06_」のものを探し、「列数」を数える
    For xIdx = 0 To apDBResult_LayoutDetailJoin.RecordCnt - 1
        xstrNaiyoId = apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_HYOJI_NAIYOID, xIdx)
        If Mid(xstrNaiyoId, 1, 3) = X_CON_RECIPE_PREFIX Then
            xlngColCount = xlngColCount + 1
        End If
        If xstrNaiyoId = "R06_010" Then
            '食材CDが帳票表示対象にある場合、設定
            xblnShokuzaiCodeDisp = True
        End If
    Next 
    If Not xblnShokuzaiCodeDisp Then
        xlngColCount = xlngColCount + 1
    End If

    'apDicInitialValuesRecipe（レシピViewの検索結果）から行数を求める
    xlngRowCount = UBound(apDicInitialValuesRecipe) + 1

    Redim apRecipiTableInfoLatestList(xlngRowCount, xlngColCount - 1)

    'ヘッダ設定
    xIdxCol = 0
    If Not xblnShokuzaiCodeDisp Then
        Set apRecipiTableInfoLatestList(0, xIdxCol) = New RecipeTableInfo
        'R06_010（企業食材CD）の表示がない場合、固定設定
        apRecipiTableInfoLatestList(0, xIdxCol).HyojiNaiyoId    = "R06_010"
        apRecipiTableInfoLatestList(0, xIdxCol).ChohyoKoumokuId = "R06_01"
        apRecipiTableInfoLatestList(0, xIdxCol).Kubun           = 0
        apRecipiTableInfoLatestList(0, xIdxCol).FormatType      = 0
        apRecipiTableInfoLatestList(0, xIdxCol).HasuKubun       = G_CON_HASU_SHORI_METHOD_NONE '端数処理なし
        apRecipiTableInfoLatestList(0, xIdxCol).HasuKeta        = 0
        apRecipiTableInfoLatestList(0, xIdxCol).Value           = "食材CD"
        apRecipiTableInfoLatestList(0, xIdxCol).Source          = "企業食材CD"  '[企業食材CD]でないとDB上も都合が悪い項目なので固定値とする
        apRecipiTableInfoLatestList(0, xIdxCol).Width           = afSetColumunWidth(apRecipiTableInfoLatestList(0, xIdxCol).HyojiNaiyoId)
        apRecipiTableInfoLatestList(0, xIdxCol).Position        = "cell_center"
        apRecipiTableInfoLatestList(0, xIdxCol).Status          = 0
        xIdxCol = xIdxCol + 1
    End If

    xIdx = 0
    For xIdxCol = xIdxCol To UBound(apRecipiTableInfoLatestList, 2)
        Set apRecipiTableInfoLatestList(0, xIdxCol) = New RecipeTableInfo
        For xIdx = xIdx To apDBResult_LayoutDetailJoin.RecordCnt - 1
            xstrNaiyoId = apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_HYOJI_NAIYOID, xIdx)
            If Mid(xstrNaiyoId, 1, 3) = X_CON_RECIPE_PREFIX Then
                apRecipiTableInfoLatestList(0, xIdxCol).HyojiNaiyoId    = apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_HYOJI_NAIYOID, xIdx)
                apRecipiTableInfoLatestList(0, xIdxCol).ChohyoKoumokuId = apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_CHOHYO_KOUMOKUID, xIdx)
                apRecipiTableInfoLatestList(0, xIdxCol).Kubun           = CLng(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_NAY_KUBUN, xIdx))
                apRecipiTableInfoLatestList(0, xIdxCol).FormatType      = CLng(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_NAY_FORMAT_TYPE, xIdx))
                apRecipiTableInfoLatestList(0, xIdxCol).HasuKubun       = CLng(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_HASU_KUBUN, xIdx))
                apRecipiTableInfoLatestList(0, xIdxCol).HasuKeta        = CLng(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_HASU_KETA, xIdx))
                apRecipiTableInfoLatestList(0, xIdxCol).Value           = apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_NAY_DEFAULT_NAME, xIdx)
                apRecipiTableInfoLatestList(0, xIdxCol).Source          = apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_NAY_INPUT_SOURCE, xIdx)
                apRecipiTableInfoLatestList(0, xIdxCol).Width           = afSetColumunWidth(apRecipiTableInfoLatestList(0, xIdxCol).HyojiNaiyoId)
                apRecipiTableInfoLatestList(0, xIdxCol).Position        = "cell_center"
                apRecipiTableInfoLatestList(0, xIdxCol).Status          = 0
                xIdx = xIdx + 1
                '１セル分設定したら、一旦レイアウト側のループは抜ける
                Exit For
            End If
        Next 
    Next

    'データ設定
    For xIdxRow = 1 To UBound(apRecipiTableInfoLatestList, 1)
        For xIdxCol = 0 To UBound(apRecipiTableInfoLatestList, 2)
            Set apRecipiTableInfoLatestList(xIdxRow, xIdxCol) = New RecipeTableInfo
            apRecipiTableInfoLatestList(xIdxRow, xIdxCol).HyojiNaiyoId    = apRecipiTableInfoLatestList(0, xIdxCol).HyojiNaiyoId
            apRecipiTableInfoLatestList(xIdxRow, xIdxCol).ChohyoKoumokuId = apRecipiTableInfoLatestList(0, xIdxCol).ChohyoKoumokuId
            apRecipiTableInfoLatestList(xIdxRow, xIdxCol).Kubun           = apRecipiTableInfoLatestList(0, xIdxCol).Kubun
            apRecipiTableInfoLatestList(xIdxRow, xIdxCol).FormatType      = apRecipiTableInfoLatestList(0, xIdxCol).FormatType
            apRecipiTableInfoLatestList(xIdxRow, xIdxCol).HasuKubun       = apRecipiTableInfoLatestList(0, xIdxCol).HasuKubun
            apRecipiTableInfoLatestList(xIdxRow, xIdxCol).HasuKeta        = apRecipiTableInfoLatestList(0, xIdxCol).HasuKeta
            '半製品の場合で、かつR06_040とR06_062は端数計算をJS側で行うため、ここでは処理不要
            If aplngBaseMenuKubun = P_CON_MENU_KUBUN_HANSEIHIN And _
               (apRecipiTableInfoLatestList(xIdxRow, xIdxCol).HyojiNaiyoId = "R06_040" Or _
                apRecipiTableInfoLatestList(xIdxRow, xIdxCol).HyojiNaiyoId = "R06_062") Then
                apRecipiTableInfoLatestList(xIdxRow, xIdxCol).Value   = apDicInitialValuesRecipe(xIdxRow - 1).Item(apRecipiTableInfoLatestList(0, xIdxCol).Source)
            Else
                apRecipiTableInfoLatestList(xIdxRow, xIdxCol).Value   = afCalculateHasu(apDicInitialValuesRecipe(xIdxRow - 1).Item(apRecipiTableInfoLatestList(0, xIdxCol).Source), apRecipiTableInfoLatestList(xIdxRow, xIdxCol).HasuKubun, apRecipiTableInfoLatestList(xIdxRow, xIdxCol).HasuKeta)
            End If
            apRecipiTableInfoLatestList(xIdxRow, xIdxCol).Value           = afFormatNumberComma(apRecipiTableInfoLatestList(xIdxRow, xIdxCol).Value, apRecipiTableInfoLatestList(xIdxRow, xIdxCol).Kubun, apRecipiTableInfoLatestList(xIdxRow, xIdxCol).FormatType)
            apRecipiTableInfoLatestList(xIdxRow, xIdxCol).Source          = apRecipiTableInfoLatestList(0, xIdxCol).Source
            apRecipiTableInfoLatestList(xIdxRow, xIdxCol).Width           = ""  'ヘッダで設定するので要らない
            apRecipiTableInfoLatestList(xIdxRow, xIdxCol).Position        = afSetColumunPosition(apRecipiTableInfoLatestList(xIdxRow, xIdxCol).HyojiNaiyoId)
            apRecipiTableInfoLatestList(xIdxRow, xIdxCol).Status          = 0
        Next
    Next


End Sub

Sub asCreateShokuzaiInformationKoukai()
'************************************************************************
'*  関数名      : asCreateShokuzaiInformationKoukai
'*  機能概要    : 食材の「公開中情報」表示用データ作成
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xIdx
    Dim xIdxRow
    Dim xIdxCol
    Dim xstrNaiyoId
    Dim xlngColCount
    Dim xlngRowCount
    Dim xblnShokuzaiCodeDisp

    Dim xstrKey
    Dim xstrEdabanNow
    Dim xstrEdabanPre

    Const X_CON_RECIPE_PREFIX = "R06"

    xlngColCount = 0
    xlngRowCount = 0
    xblnShokuzaiCodeDisp = False

    If apstrBaseKouteihyoId = "0" Then
        Exit Sub
    End if

    'レイアウトから「R06_」のものを探し、「列数」を数える
    For xIdx = 0 To apDBResult_LayoutDetailJoin.RecordCnt - 1
        xstrNaiyoId = apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_HYOJI_NAIYOID, xIdx)
        If Mid(xstrNaiyoId, 1, 3) = X_CON_RECIPE_PREFIX Then
            xlngColCount = xlngColCount + 1
        End If
        If xstrNaiyoId = "R06_010" Then
            '食材CDが帳票表示対象にある場合、設定
            xblnShokuzaiCodeDisp = True
        End If
    Next 
    If Not xblnShokuzaiCodeDisp Then
        xlngColCount = xlngColCount + 1
    End If

    '実データの「枝番」数を数えて、「行数」を求める
    xstrEdabanNow = "0"
    xstrEdabanPre = "0"
    'R06_??の中で一番大きな枝番を探す
    For Each xstrKey In apDicLatestKoukaiValues
        If Mid(xstrKey, 1, 3) = X_CON_RECIPE_PREFIX Then
            xstrEdabanNow = Mid(xstrKey, InstrRev(xstrKey, "_") + 1)
            If xstrEdabanNow > xstrEdabanPre Then
                xlngRowCount = CLng(xstrEdabanNow)
            End If
            xstrEdabanPre = xstrEdabanNow
        End If
    Next

    'テーブルサイズ決定
    Redim apRecipiTableInfoKoukaiList(xlngRowCount, xlngColCount - 1)

    'ヘッダ設定
    xIdxCol = 0
    If Not xblnShokuzaiCodeDisp Then
        Set apRecipiTableInfoKoukaiList(0, xIdxCol) = New RecipeTableInfo
        'R06_010（企業食材CD）の表示がない場合、固定設定
        apRecipiTableInfoKoukaiList(0, xIdxCol).HyojiNaiyoId    = "R06_010"
        apRecipiTableInfoKoukaiList(0, xIdxCol).ChohyoKoumokuId = ""
        apRecipiTableInfoKoukaiList(0, xIdxCol).Kubun           = 0
        apRecipiTableInfoKoukaiList(0, xIdxCol).FormatType      = 0
        apRecipiTableInfoKoukaiList(0, xIdxCol).HasuKubun       = G_CON_HASU_SHORI_METHOD_NONE '端数処理なし
        apRecipiTableInfoKoukaiList(0, xIdxCol).HasuKeta        = 0
        apRecipiTableInfoKoukaiList(0, xIdxCol).Value           = "食材CD"
        apRecipiTableInfoKoukaiList(0, xIdxCol).Width           = afSetColumunWidth(apRecipiTableInfoKoukaiList(0, xIdxCol).HyojiNaiyoId)
        apRecipiTableInfoKoukaiList(0, xIdxCol).Position        = "cell_center"
        apRecipiTableInfoKoukaiList(0, xIdxCol).Status          = 0
        xIdxCol = xIdxCol + 1
    End If

    xIdx = 0
    For xIdxCol = xIdxCol To UBound(apRecipiTableInfoKoukaiList, 2)
        Set apRecipiTableInfoKoukaiList(0, xIdxCol) = New RecipeTableInfo
        For xIdx = xIdx To apDBResult_LayoutDetailJoin.RecordCnt - 1
            xstrNaiyoId = apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_HYOJI_NAIYOID, xIdx)
            If Mid(xstrNaiyoId, 1, 3) = X_CON_RECIPE_PREFIX Then
                apRecipiTableInfoKoukaiList(0, xIdxCol).HyojiNaiyoId    = apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_HYOJI_NAIYOID, xIdx)
                apRecipiTableInfoKoukaiList(0, xIdxCol).ChohyoKoumokuId = apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_CHOHYO_KOUMOKUID, xIdx)
                apRecipiTableInfoKoukaiList(0, xIdxCol).Kubun           = CLng(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_NAY_KUBUN, xIdx))
                apRecipiTableInfoKoukaiList(0, xIdxCol).FormatType      = CLng(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_NAY_FORMAT_TYPE, xIdx))
                apRecipiTableInfoKoukaiList(0, xIdxCol).HasuKubun       = CLng(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_HASU_KUBUN, xIdx))
                apRecipiTableInfoKoukaiList(0, xIdxCol).HasuKeta        = CLng(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_HASU_KETA, xIdx))
                apRecipiTableInfoKoukaiList(0, xIdxCol).Value           = apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_NAY_DEFAULT_NAME, xIdx)
                apRecipiTableInfoKoukaiList(0, xIdxCol).Width           = afSetColumunWidth(apRecipiTableInfoKoukaiList(0, xIdxCol).HyojiNaiyoId)
                apRecipiTableInfoKoukaiList(0, xIdxCol).Position        = "cell_center"
                apRecipiTableInfoKoukaiList(0, xIdxCol).Status          = 0
                xIdx = xIdx + 1
                '１セル分設定したら、一旦レイアウト側のループは抜ける
                Exit For
            End If
        Next 
    Next

    'データ設定
    For xIdxRow = 1 To UBound(apRecipiTableInfoKoukaiList, 1)
        For xIdxCol = 0 To UBound(apRecipiTableInfoKoukaiList, 2)
            Set apRecipiTableInfoKoukaiList(xIdxRow, xIdxCol) = New RecipeTableInfo
            apRecipiTableInfoKoukaiList(xIdxRow, xIdxCol).HyojiNaiyoId    = apRecipiTableInfoKoukaiList(0, xIdxCol).HyojiNaiyoId
            apRecipiTableInfoKoukaiList(xIdxRow, xIdxCol).ChohyoKoumokuId = apRecipiTableInfoKoukaiList(0, xIdxCol).ChohyoKoumokuId
            apRecipiTableInfoKoukaiList(xIdxRow, xIdxCol).Kubun           = apRecipiTableInfoKoukaiList(0, xIdxCol).Kubun
            apRecipiTableInfoKoukaiList(xIdxRow, xIdxCol).FormatType      = apRecipiTableInfoKoukaiList(0, xIdxCol).FormatType
            apRecipiTableInfoKoukaiList(xIdxRow, xIdxCol).HasuKubun       = apRecipiTableInfoKoukaiList(0, xIdxCol).HasuKubun
            apRecipiTableInfoKoukaiList(xIdxRow, xIdxCol).HasuKeta        = apRecipiTableInfoKoukaiList(0, xIdxCol).HasuKeta
            apRecipiTableInfoKoukaiList(xIdxRow, xIdxCol).Value           = afCalculateHasu(apDicLatestKoukaiValues.Item(apRecipiTableInfoKoukaiList(xIdxRow, xIdxCol).HyojiNaiyoId & "_" & CStr(xIdxRow)), apRecipiTableInfoKoukaiList(xIdxRow, xIdxCol).HasuKubun, apRecipiTableInfoKoukaiList(xIdxRow, xIdxCol).HasuKeta)
            apRecipiTableInfoKoukaiList(xIdxRow, xIdxCol).Value           = afFormatNumberComma(apRecipiTableInfoKoukaiList(xIdxRow, xIdxCol).Value, apRecipiTableInfoKoukaiList(xIdxRow, xIdxCol).Kubun, apRecipiTableInfoKoukaiList(xIdxRow, xIdxCol).FormatType)
            apRecipiTableInfoKoukaiList(xIdxRow, xIdxCol).Width           = ""  'ヘッダで設定するので要らない
            apRecipiTableInfoKoukaiList(xIdxRow, xIdxCol).Position        = afSetColumunPosition(apRecipiTableInfoKoukaiList(xIdxRow, xIdxCol).HyojiNaiyoId)
            apRecipiTableInfoKoukaiList(xIdxRow, xIdxCol).Status          = 0
        Next
    Next

End Sub


Sub asSetStatus_ShokuzaiLatest(ByRef robjTarget, ByRef robjComparision)
'************************************************************************
'*  関数名      : asSetStatus_ShokuzaiLatest
'*  機能概要    : マスタ最新の食材のステータス（0：一致、1：変更あり）の設定
'*  引数        : robjTarget：（IN/OUT） ：ステータス設定対象のクラス
'*                robjComparision：（IN）：比較対象のクラス（クラスのため参照渡し）
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xIdxTarget
    Dim xIdxComparision
    Dim xIdxCol
    Dim xIdxColStartPosition


    For xIdxTarget = 1 To UBound(robjTarget, 1) 
        xIdxColStartPosition = 0
        For xIdxCol = 0 To UBound(robjTarget, 2) 
            '「変更あり」で初期化
            robjTarget(xIdxTarget, xIdxCol).Status = 1
        Next
        For xIdxComparision = 1 To UBound(robjComparision, 1)
            '同一データ有無確認
            If CStr(robjTarget(xIdxTarget, 0).Value) <> "" Then
                If CStr(robjComparision(xIdxComparision, 0).Value) = CStr(robjTarget(xIdxTarget, 0).Value) Then
                    robjTarget(xIdxTarget, 0).Status = 0
                    xIdxColStartPosition = 1
                End If
            ElseIf CStr(robjTarget(xIdxTarget, 1).Value) <> "" Then
                If CStr(robjComparision(xIdxComparision, 1).Value) = CStr(robjTarget(xIdxTarget, 1).Value) Then
                    robjTarget(xIdxTarget, 0).Status = 0
                    robjTarget(xIdxTarget, 1).Status = 0
                    xIdxColStartPosition = 2
                End If
            End If

            If xIdxColStartPosition <> 0 Then
                '一致した行があれば、その他の項目も調べて変更有無を確認（一致した行がなければ、比較の必要なし（当該行はすべて変更とみなす））
                For xIdxCol = xIdxColStartPosition To UBound(robjTarget, 2) 
                    If CStr(robjComparision(xIdxComparision, xIdxCol).Value) = CStr(robjTarget(xIdxTarget, xIdxCol).Value) Then
                        robjTarget(xIdxTarget, xIdxCol).Status = 0
                    Else
                        robjTarget(xIdxTarget, xIdxCol).Status = 1
                    End If
                Next
                '比較したら、その行は終わりなので、比較対象のループを抜ける
                Exit For
            End If
        Next 
    Next
End Sub

Sub asSetStatus_ShokuzaiKoukai(ByRef robjTarget, ByRef robjComparision)
'************************************************************************
'*  関数名      : asSetStatus_ShokuzaiKoukai
'*  機能概要    : 公開中の食材のステータス（0：一致、2：削除）の設定
'*  引数        : robjTarget：（IN/OUT） ：ステータス設定対象のクラス
'*                robjComparision：（IN）：比較対象のクラス（クラスのため参照渡し）
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xIdxTarget
    Dim xIdxComparision
    Dim xIdxCol
    Dim xIdxColStartPosition

    Dim xblnMatchRow

    For xIdxTarget = 1 To UBound(robjTarget, 1) 
        xblnMatchRow = False
        For xIdxCol = 0 To UBound(robjTarget, 2) 
            '一旦すべて「削除（一致なし）」で初期化
            robjTarget(xIdxTarget, xIdxCol).Status = 2
        Next

        For xIdxComparision = 1 To UBound(robjComparision, 1)
            '同一データ有無確認
            If CStr(robjTarget(xIdxTarget, 0).Value) <> "" Then
                '食材CDの一致を確認
                If CStr(robjComparision(xIdxComparision, 0).Value) = CStr(robjTarget(xIdxTarget, 0).Value) Then
                    xblnMatchRow = True
                End If
            ElseIf CStr(robjTarget(xIdxTarget, 1).Value) <> "" Then
                '食材名称の一致を確認
                If CStr(robjComparision(xIdxComparision, 1).Value) = CStr(robjTarget(xIdxTarget, 1).Value) Then
                    xblnMatchRow = True
                End If
            End If
        
            If xblnMatchRow Then
                '一致ありの場合、１行設定
                For xIdxCol = 0 To UBound(robjTarget, 2) 
                    robjTarget(xIdxTarget, xIdxCol).Status = 0
                Next
                '設定したら、その行は終わりなので、比較対象のループを抜ける
                Exit For
            End If
        Next 
    Next
End Sub



Sub asCreateHtmlTabShokuzai(ByVal vlngShokuzaiTabWidth)
'************************************************************************
'*  関数名      : asCreateHtmlTabShokuzai
'*  機能概要    : 食材タブ内HTMLの作成
'*  引数        : vlngShokuzaiTabWidth：最新、公開の両テーブルを考慮した横幅
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'*              : Rev 24.8.9   V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'************************************************************************
    Dim xIdxRow
    Dim xIdxCol
    Dim xstrAddClass
    Dim xstrIdName
    Dim xIdx
    Dim xstrNaiyoId

%>
    <% 'HTML作成 %>
    <div id="divShokuzaiContents" style="width:<% cwStr(vlngShokuzaiTabWidth) %>px">
        <% 'レシピ区分の仮保持（再表示時に使用） %>
        <input type="hidden" id="recipekubun_shokuzaitab" value="<% cwStr(aplngBaseRecipeKubun) %>" />
        <% 'レシピ登録量の仮保持（再表示時に使用） %>
        <input type="hidden" id="masteramount_shokuzaitab" value="<% cwStr(apcurMasterAmount) %>" />
        <% '原価項目の仮保持（再表示時に使用） %>
        <input type="hidden" id="genka_shokuzaitab" value="<% cwStr(afFormatNumberComma(CStr(apDicInitialValuesMenu.Item("原価")), 0, 3)) %>" />
        <%
        For xIdx = 0 To apDBResult_LayoutDetailJoin.RecordCnt - 1
            xstrNaiyoId = CStr(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_HYOJI_NAIYOID, xIdx))
            Select Case xstrNaiyoId
                Case "R03_018"
                    %>
                    <input type="hidden" id="R03_018_0_shokuzaitab" value="<% cwStr(afGetInitialValueMain(xIdx)) %>" />
                    <%
                Case "R03_019"
                    %>
                    <input type="hidden" id="R03_019_0_shokuzaitab" value="<% cwStr(afGetInitialValueMain(xIdx)) %>" />
                    <%
            End Select
        Next
        %>
    <div id="divShokuzaiLatest" class="left">
        <div style="margin: 1px 0px 3px;">
            最新のレシピ情報を表示しています。<br>
            レシピマスタの更新が必要な場合は「レシピマスタ画面へ」を押して更新を行ってください。<br>
            <% If aplngBaseZeihyojiKubun = G_CON_TAX_HYOJI_KUBUN_INCLUDE Then %>
                単価・原価は税込で表示されています。
            <% Else %>
                単価・原価は税抜で表示されています。
            <% End If %>
        </div>
        <% '最新データ %>
        <div class="div_PreShokuzaiTable">
            <img src="<% cwStr(G_CON_IMG_BTN_GOTO_RECIPE_MASTER) %>" name="imgRecipeMaster" class="img_button" alt="レシピマスタ表示" title="レシピマスタ表示" />
        </div>
        <table class="tbl_radius tbl_shadow tbl_border">
            <% 'ヘッダ %>
            <tr>
                <%
                If UBound(apDicInitialValuesRecipe) >= 0 Then
                    For xIdxCol = 0 to UBound(apRecipiTableInfoLatestList, 2)
                    %>
                    <td class="cell_header cell_center" style="width:<% cwStr(apRecipiTableInfoLatestList(0, xIdxCol).Width) %>px">
                        <% cwStr(apRecipiTableInfoLatestList(0, xIdxCol).Value) %>
                    </td>
                    <%
                    Next
                End If
                %>
            </tr>

            <% 
            'データ（最新）
            If UBound(apDicInitialValuesRecipe) >= 0 Then
                For xIdxRow = 1 to UBound(apRecipiTableInfoLatestList, 1) 
                    %>
                    <tr>
                    <%
                    For xIdxCol = 0 To UBound(apRecipiTableInfoLatestList, 2)
                        xstrAddClass = ""
                        Select Case apRecipiTableInfoLatestList(xIdxRow, xIdxCol).Status
                            Case 0  '一致
                                xstrAddClass = ""
                            Case 1  '変更あり
                                xstrAddClass = " cell_isDifferent "
                            Case 2  '削除
                                xstrAddClass = " cell_isDifferent "
                        End Select
                        xstrIdName = afNamingByNaiyoId(apRecipiTableInfoLatestList(xIdxRow, xIdxCol).HyojiNaiyoId, xIdxRow)
                        '各td内にもWidth（ヘッダのみ所持）を設定し、word-wrapが効くようにする
                        %>
                        <td class="cell_field <% cwStr(apRecipiTableInfoLatestList(xIdxRow, xIdxCol).Position) %> <% cwStr(xstrAddClass) %> " id="td_<% cwStr(xstrIdName) %>" style="word-wrap:break-word;width:<% cwStr(apRecipiTableInfoLatestList(0, xIdxCol).Width) %>px">
                            <span id="<% cwStr(xstrIdName) %>_DISPLAY"><% cwStr(apRecipiTableInfoLatestList(xIdxRow, xIdxCol).Value) %></span>
                            <input type="hidden" id="<% cwStr(xstrIdName) %>" value="<% cwStr(apRecipiTableInfoLatestList(xIdxRow, xIdxCol).Value) %>" />
                            <input type="hidden" id="<% cwStr(xstrIdName) %>_MASTER" value="<% cwStr(apRecipiTableInfoLatestList(xIdxRow, xIdxCol).Value) %>" />
                            <input type="hidden" id="<% cwStr(xstrIdName) %>_CHOHYO" value="<% cwStr(apRecipiTableInfoLatestList(xIdxRow, xIdxCol).ChohyoKoumokuId) %>" />
                            <input type="hidden" id="<% cwStr(xstrIdName) %>_KUBUN" value="<% cwStr(apRecipiTableInfoLatestList(xIdxRow, xIdxCol).Kubun) %>" />
                            <input type="hidden" id="<% cwStr(xstrIdName) %>_FORMATTYPE" value="<% cwStr(apRecipiTableInfoLatestList(xIdxRow, xIdxCol).FormatType) %>" />
                            <input type="hidden" id="<% cwStr(xstrIdName) %>_HASUKUBUN" value="<% cwStr(apRecipiTableInfoLatestList(xIdxRow, xIdxCol).HasuKubun) %>" />
                            <input type="hidden" id="<% cwStr(xstrIdName) %>_HASUKETA" value="<% cwStr(apRecipiTableInfoLatestList(xIdxRow, xIdxCol).HasuKeta) %>" />
                        </td>
                        <% 
                    Next
                    %>
                    </tr>
                    <%
                Next
            End If
            %>
        </table>
        <input type="hidden" id="hid_R06_EdabanMax" value="<% cwStr(xIdxRow - 1) %>" />
    </div>
    <%
    If apstrBaseKouteihyoId <> "0" And _
       (aplngKoukaiStatus = P_CON_KOUKAISTATUS_KOUKAI OR aplngKoukaiStatus = P_CON_KOUKAISTATUS_KOUKAI_NOWEDIT) Then
        If UBound(apRecipiTableInfoKoukaiList, 1) >= 1 Then
            Select Case CLng(apDBResult_Standard_ChouriKouteihyo.RecordTbl(P_CON_IDX_STD_KOUTEI_HEADER_KOUKAI_STATUS, 0))
                Case P_CON_KOUKAISTATUS_KOUKAI, P_CON_KOUKAISTATUS_KOUKAI_NOWEDIT
                    '公開中の場合のみ、以下実施
        %>
                    <div id="divShokuzaiKoukai" class="right">
                        <% '公開中データ %>
                        <div class="div_PreShokuzaiTable" style="position:relative">
                            <div style="position:absolute;top:10px;bottom:10px;margin:auto">
                                <label id="labelKoukaichu" style="font-weight:bold;">≪現在公開されている調理工程表の使用食材情報情報≫</label>
                            </div>
                        </div>
                        <table class="tbl_radius tbl_shadow tbl_border">
                            <% 'ヘッダ %>
                            <tr>
                                <%
                                If apDBResult_History_ChouriKouteihyoDetail.RecordCnt <> 0 Then
                                    For xIdxCol = 0 to UBound(apRecipiTableInfoKoukaiList, 2)
                                    %>
                                    <td class="cell_header cell_header_koukai cell_center" style="width:<% cwStr(apRecipiTableInfoKoukaiList(0, xIdxCol).Width) %>px">
                                        <% cwStr(apRecipiTableInfoKoukaiList(0, xIdxCol).Value) %>
                                    </td>
                                    <%
                                    Next
                                End If
                                %>
                            </tr>

                        <% 'データ（公開済み）
                            If apDBResult_History_ChouriKouteihyoDetail.RecordCnt <> 0 Then

                                For xIdxRow = 1 to UBound(apRecipiTableInfoKoukaiList, 1) 
                                    %>
                                    <tr>
                                    <%
                                    For xIdxCol = 0 To UBound(apRecipiTableInfoKoukaiList, 2)
                                        xstrAddClass = ""
                                        Select Case apRecipiTableInfoKoukaiList(xIdxRow, xIdxCol).Status
                                            Case 0  '一致
                                                xstrAddClass = ""
                                            Case 1  '変更あり
                                                xstrAddClass = " cell_deleted "
                                            Case 2  '削除
                                                xstrAddClass = " cell_deleted "
                                        End Select
                                        xstrIdName = afNamingByNaiyoId(apRecipiTableInfoKoukaiList(xIdxRow, xIdxCol).HyojiNaiyoId, xIdxRow)
                                        '各td内にもWidth（ヘッダのみ所持）を設定し、word-wrapが効くようにする
                                        %>
                                        <td class="cell_field <% cwStr(apRecipiTableInfoKoukaiList(xIdxRow, xIdxCol).Position) %> <% cwStr(xstrAddClass) %> " id="td_koukai_<% cwStr(xstrIdName) %>" style="word-wrap:break-word;width:<% cwStr(apRecipiTableInfoKoukaiList(0, xIdxCol).Width) %>px">
                                            <% cwStr(apRecipiTableInfoKoukaiList(xIdxRow, xIdxCol).Value) %>
                                            <input type="hidden" id="koukai_<% cwStr(xstrIdName) %>" value="<% cwStr(apRecipiTableInfoKoukaiList(xIdxRow, xIdxCol).Value) %>" />
                                        </td>
                                        <% 
                                    Next
                                    %>
                                    </tr>
                                    <%
                                Next
                            End If
                            %>
                        </table>
                        <input type="hidden" id="hid_koukai_R06_EdabanMax" value="<% cwStr(xIdxRow - 1) %>" />
                    </div>
                    <%
            End Select
        End If
    End If
    '回り込みの終了
    %>
    <div class="clearfix"></div>
    </div>
    <%
End Sub


Function afSetColumunWidth(ByVal vstrHyojiNaiyoId)
'************************************************************************
'*  関数名      : afSetColumunWidth
'*  機能概要    : ヘッダに指定するセルサイズ（ピクセル）の設定
'*  引数        : vstrHyojiNaiyoId：表示内容ID
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xstrWidth
    xstrWidth = "100"
    
    Select Case vstrHyojiNaiyoId
        Case "R06_050"
            xstrWidth = "50"
        Case "R06_010", "R06_040", "R06_061", "R06_062", "R06_071", "R06_072", "R06_081", "R06_082"
            xstrWidth = "100"
        Case "R06_083"
            xstrWidth = "200"
        Case "R06_020", "R06_030"
            xstrWidth = "300"
    End Select
    afSetColumunWidth = xstrWidth

End Function

Function afSetColumunPosition(ByVal vstrHyojiNaiyoId)
'************************************************************************
'*  関数名      : afSetColumunPosition
'*  機能概要    : 各レコードのセル内文字表示位置の設定
'*  引数        : vstrHyojiNaiyoId：表示内容ID
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xstrPosition 
    xstrPosition = "cell_center"
    Select Case vstrHyojiNaiyoId
        Case "R06_010", "R06_020", "R06_030", "R06_083"
            xstrPosition = "cell_left"
        Case "R06_040", "R06_061", "R06_062", "R06_071", "R06_072"
            xstrPosition = "cell_right"
    End Select
    afSetColumunPosition = xstrPosition

End Function


Sub asCreateHtmlTabKoutei()
'************************************************************************
'*  関数名      : asCreateHtmlTabKoutei
'*  機能概要    : 調理工程タブ内HTMLの作成
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xblnUseKoumokuR0901
    Dim xblnUseKoumokuR0902
    xblnUseKoumokuR0901 = afCheckChyohyoKoumokuExists("R09_01")
    xblnUseKoumokuR0902 = afCheckChyohyoKoumokuExists("R09_02")
%>
    <% 'HTML作成 %>
    <div id="divKouteiChuiBikou">
        <% 'データ（注意事項、備考）
            Call asCreateHtmlTabKouteiDetail_ChuiBikou()
        %>
    </div>
    <div id="div_KouteiStep" style="margin-top:10px">
        <% 'データ（調理工程１～）
            Call asCreateHtmlTabKouteiDetail_KouteiStep()
        %>
    </div>
    <p></p>
    <% 
    '工程追加ボタン
    If xblnUseKoumokuR0901 Or xblnUseKoumokuR0902 Then 
    %>
    <img src="<% cwStr(G_CON_IMG_BTN_ADD_KOUTEI) %>" name="imgAddKoutei" class="img_button" alt="工程追加" title="工程追加" />
    <% 
    End If 
    %>
<%
End Sub

Sub asCreateHtmlTabKouteiDetail_ChuiBikou()
'************************************************************************
'*  関数名      : asCreateHtmlTabKouteiDetail_ChuiBikou
'*  機能概要    : 調理工程情報の、注意点、備考
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************

    Const X_CON_CHUI_PREFIX = "R08"
    Const X_CON_BIKOU_PREFIX = "R10"
    Dim xIdx
    Dim xblnOutputChuiBikou
    Dim xstrKey

    Dim xDicTitle
    Dim xDicHints
    Dim xDicRows
    Dim xDicBytes
    Dim xDicKubun
    Dim xDicPreId
    Dim xDicNaiyoId

    Dim xstrCols
    Dim xstrRows
    Dim xlngWidth

    Dim xstrId 
    Dim xstrValue

    Dim xblnUseKoumokuR0801
    Dim xblnUseKoumokuR1001

    xblnUseKoumokuR0801 = afCheckChyohyoKoumokuExists("R08_01")
    xblnUseKoumokuR1001 = afCheckChyohyoKoumokuExists("R10_01")

    'Dictionaryオブジェクト作成
    Set xDicTitle = CreateObject("Scripting.Dictionary")
    Set xDicHints = CreateObject("Scripting.Dictionary")
    Set xDicRows  = CreateObject("Scripting.Dictionary")
    Set xDicBytes = CreateObject("Scripting.Dictionary")
    Set xDicKubun = CreateObject("Scripting.Dictionary")
    Set xDicPreId = CreateObject("Scripting.Dictionary")
    Set xDicNaiyoId = CreateObject("Scripting.Dictionary")
    
    '出力データ有無確認
    xblnOutputChuiBikou = False
    For xIdx = 0 To apDBResult_LayoutDetailJoin.RecordCnt - 1
        If Mid(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_HYOJI_NAIYOID, xIdx), 1, 3) = X_CON_CHUI_PREFIX Or _
           Mid(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_HYOJI_NAIYOID, xIdx), 1, 3) = X_CON_BIKOU_PREFIX Then
            xblnOutputChuiBikou = True
            xstrKey = apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_HYOJI_NAIYOID, xIdx) & "_0"
            xDicTitle.add xstrKey, apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_CHOHYO_KOUMOKUNAME, xIdx)
            xDicHints.add xstrKey, apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_NAY_HINTS, xIdx)
            xDicRows.add  xstrKey, apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_CHO_NUMBEROF_ROW, xIdx)
            xDicBytes.add xstrKey, apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_CHO_NUMBEROF_COLUMUN_BYTE, xIdx)
            xDicKubun.add xstrKey, apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_NAY_KUBUN, xIdx)
            xDicPreId.add xstrKey, apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_HYOJI_NAIYOID, xIdx)
            xDicNaiyoId.Add xstrKey, apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_HYOJI_NAIYOID, xIdx) 
        End If
    Next 

    If xblnOutputChuiBikou Then
    %>
        <% '注意、備考の描画 %>
        <table class="tbl_radius tbl_shadow tbl_border">
            <% 'ヘッダ %>
            <tr>
                <td class="cell_header cell_center cell_WidthKouteiLabel">
                    帳票項目名
                </td>
                <td class="cell_header cell_center cell_widthKouteiValue">
                    表示内容
                </td>
                <td class="cell_header cell_center cell_WidthKouteiNote">
                    入力時注意事項
                </td>
            </tr>
            <%
            For Each xstrKey In xDicTitle 
                'Cols、高さ
                xstrCols = xDicBytes.Item(xstrKey)
                xstrRows = xDicRows.Item(xstrKey)
                '幅（Width）
                xlngWidth = afGetTextareaWidth(CLng(xstrCols))

                xstrId = afNamingByNaiyoId(xDicNaiyoId.Item(xstrKey), 0)
                If apDicInitialValues.Exists(xstrKey) Then
                    xstrValue = apDicInitialValues.Item(xstrKey)
                Else
                    xstrValue = ""
                End If
                %>
                <tr>
                    <td class="cell_header cell_center cell_WidthKouteiLabel">
                        <% cwStr(xDicTitle.Item(xstrKey)) %>
                    </td>
                    <td class="cell_field cell_left cell_widthKouteiValue">
                        <textarea id="<% cwStr(xstrId) %>" name="name_inputitem_textarea" style="width:<% cwStr(xlngWidth) %>px" rows="<% cwStr(xstrRows) %>" class="textarea_margin" onblur="afValidateInput_OnBlurTextarea()"><% cwStr(xstrValue) %></textarea>
                        <br />
                        <span id="<% cwStr(xstrId) %>_ErrMsg" class="validateMessage"></span>
                        <%
                        Call asCreateHtmlHiddenValues(xstrId, _
                                                      xstrCols, _
                                                      xstrRows, _
                                                      xDicKubun.Item(xstrKey))
                        %>
                    </td>
                    <td class="cell_field cell_left cell_WidthKouteiNote">
                        <% cwStr(xDicHints.Item(xstrKey)) %>
                    </td>
                </tr>
                <%
            Next
            %>
        </table>
    <%
    End If
End Sub

Sub asCreateHtmlTabKouteiDetail_KouteiStep()
'************************************************************************
'*  関数名      : asCreateHtmlTabKouteiDetail_KouteiStep
'*  機能概要    : 調理工程情報の、調理工程順
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Const X_CON_KOUTEI_PREFIX = "R09"
    Const X_CON_KOUTEI_IMAGE  = "R09_010"
    Const X_CON_KOUTEI_KOUTEI = "R09_020"
    Const X_CON_KOUTEI_TEXT   = "R09_TXT"
    Const X_CON_KOUTEI_HIDDEN = "R09_HID"
    Dim xIdx
    Dim xlngEdabanCount
    Dim xblnOutputKoutei
    Dim xstrKey
    Dim xstrKeyInitValue
    Dim xlngLoopMax

    Dim xDicHints
    Dim xDicRows
    Dim xDicBytes
    Dim xDicKubun
    Dim xDicEdaban

    Dim xstrCols
    Dim xstrRows
    Dim xlngWidth

    Dim xstrIdImage
    Dim xstrIdKoutei
    Dim xstrIdTextbox
    Dim xstrIdHidden
    Dim xstrKouteiValue
    Dim xstrImageValue
    Dim xblnImageLoad

    '各項目の使用有無判断は個別に持つ
    Dim xblnUseKoumokuR0901
    Dim xblnUseKoumokuR0902

    xblnUseKoumokuR0901 = afCheckChyohyoKoumokuExists("R09_01")
    xblnUseKoumokuR0902 = afCheckChyohyoKoumokuExists("R09_02")

    'Dictionaryオブジェクト作成
    Set xDicHints = CreateObject("Scripting.Dictionary")
    Set xDicRows  = CreateObject("Scripting.Dictionary")
    Set xDicBytes = CreateObject("Scripting.Dictionary")
    Set xDicKubun = CreateObject("Scripting.Dictionary")
    '出力データ有無確認
    xblnOutputKoutei = False
    For xIdx = 0 To apDBResult_LayoutDetailJoin.RecordCnt - 1
        If Mid(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_HYOJI_NAIYOID, xIdx), 1, 3) = X_CON_KOUTEI_PREFIX Then
            xblnOutputKoutei = True
            xstrKey = apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_HYOJI_NAIYOID, xIdx)
            xDicHints.add xstrKey, apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_NAY_HINTS, xIdx)
            xDicRows.add  xstrKey, apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_CHO_NUMBEROF_ROW, xIdx)
            xDicBytes.add xstrKey, apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_CHO_NUMBEROF_COLUMUN_BYTE, xIdx)
            xDicKubun.add xstrKey, apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_NAY_KUBUN, xIdx)
        End If
    Next 

    'Cols、高さ
    xstrCols = xDicBytes.Item(X_CON_KOUTEI_KOUTEI)
    xstrRows = xDicRows.Item(X_CON_KOUTEI_KOUTEI)
    '幅（Width）
    xlngWidth = afGetTextareaWidth(CLng(xstrCols))

    '初期値の枝番取得
    Set xDicEdaban = CreateObject("Scripting.Dictionary")
    xlngLoopMax = 0
    For each xstrKeyInitValue in apDicInitialValues.Keys
        If Mid(xstrKeyInitValue, 1, 7) = X_CON_KOUTEI_KOUTEI Then
            'キーがR09_020だった場合、その枝番部分を取得
            xDicEdaban.Add xlngLoopMax, Mid(xstrKeyInitValue, InstrRev(xstrKeyInitValue, "_") + 1)
            xlngLoopMax = xlngLoopMax + 1
        End If
    Next

    '１つもなかった場合は、初期値として1件設定
    If xlngLoopMax = 0 Then
        xlngLoopMax = 1
        xDicEdaban.Add 0, 1
    End If

    '描画
    %>
    <input type="hidden" id="hid_id_R09_01_USE" value="<% cwStr(xblnUseKoumokuR0901) %>" />
    <input type="hidden" id="hid_id_R09_02_USE" value="<% cwStr(xblnUseKoumokuR0902) %>" />

    <table class="tbl_radius tbl_shadow tbl_border">
        <tbody id="tbody_KouteiOneStepEntity">
    <%
    For xIdx = 0 to xlngLoopMax - 1
        xstrIdTextbox = afNamingByNaiyoId(X_CON_KOUTEI_TEXT, xIdx)
        xstrIdHidden  = afNamingByNaiyoId(X_CON_KOUTEI_HIDDEN, xIdx)
        xstrIdImage   = afNamingByNaiyoId(X_CON_KOUTEI_IMAGE, xIdx)
        xstrIdKoutei  = afNamingByNaiyoId(X_CON_KOUTEI_KOUTEI, xIdx)

        If apDicInitialValues.Exists(X_CON_KOUTEI_KOUTEI & "_" & xDicEdaban.Item(xIdx)) Then
            xstrKouteiValue = apDicInitialValues.Item(X_CON_KOUTEI_KOUTEI & "_" & xDicEdaban.Item(xIdx))
        Else
            xstrKouteiValue = ""
        End If
        If apDicInitialValues.Exists(X_CON_KOUTEI_IMAGE & "_" & xDicEdaban.Item(xIdx)) Then
            xstrImageValue = apDicInitialValues.Item(X_CON_KOUTEI_IMAGE & "_" & xDicEdaban.Item(xIdx))
        Else
            xstrImageValue = ""
        End If
        If xstrImageValue = "" Then
            xblnImageLoad = false
        Else
            xblnImageLoad = true 
        End If
        %>
        <% If xblnUseKoumokuR0901 Or xblnUseKoumokuR0902 Then %>
        <tr>
            <td class="cell_header cell_center " colspan="2">
                <div class="left">
                    <label >調理工程順</label>
                    <input type="text" class="txtNum4" value="<% cwStr(xDicEdaban.Item(xIdx)) %>" id="<% cwStr(xstrIdTextbox) %>" name="<% cwStr(X_CON_KOUTEI_TEXT) %>" maxlength="4"/>
                    <input type="hidden" value="false" id="<% cwStr(xstrIdHidden) %>" />
                </div>
                <div class="right">
                    <img src="<% cwStr(G_CON_IMG_BTN_DELETE_KOUTEI) %>" name="imgDelKoutei" id="imgDelKoutei_<% cwStr(xIdx) %>" class="img_button" alt="工程削除" title="工程削除" />
                </div>
            </td>
            <td class="cell_header cell_center cell_WidthKouteiNote">
                入力時注意事項
            </td>
        </tr>
        <% End If %>
        <% If xblnUseKoumokuR0901 Then %>
        <tr>
            <td class="cell_header cell_center cell_WidthKouteiLabel">
                <span id="span_TitleImage_<% cwStr(xIdx) %>">写真<% cwStr(xIdx + 1) %></span>
            </td>
            <td class="cell_field cell_left cell_widthKouteiValue">
                <div id="imgUploaderArea_<% cwStr(xIdx) %>">
                <%
                Call csCreateUploaderHtml(xstrIdImage, True, True, P_CON_DROPAREA_SIZE_KOUTEI_WIDTH, P_CON_DROPAREA_SIZE_KOUTEI_HEIGHT)
                %>
                </div>
                <%
                Call asCreateImageButtons(xstrIdImage, xblnImageLoad)
                Call asCreateUploaderHiddenValues(xstrIdImage, xstrImageValue)
                Call asCreateHtmlHiddenValues(xstrIdImage, _
                                                xstrCols, _
                                                xstrRows, _
                                                xDicKubun.Item(X_CON_KOUTEI_IMAGE))
                %>
            </td>
            <td class="cell_field cell_left cell_WidthKouteiNote" >
                <% cwStr(xDicHints.Item(X_CON_KOUTEI_IMAGE)) %>
            </td>
        </tr>
        <% End If %>
        <% If xblnUseKoumokuR0902 Then %>
        <tr>
            <td class="cell_header cell_center cell_WidthKouteiLabel">
                <span id="span_TitleKoutei_<% cwStr(xIdx) %>">工程<% cwStr(xIdx + 1) %></span>
            </td>
            <td class="cell_field cell_left cell_widthKouteiValue">
                <textarea id="<% cwStr(xstrIdKoutei) %>" name="name_inputitem_textarea" style="width:<% cwStr(xlngWidth) %>px" rows="<% cwStr(xstrRows) %>" class="textarea_margin" onblur="afValidateInput_OnBlurTextarea()"><% cwStr(xstrKouteiValue) %></textarea>
                <br />
                <span id="<% cwStr(xstrIdKoutei) %>_ErrMsg" class="validateMessage"></span>
                <%
                Call asCreateHtmlHiddenValues(xstrIdKoutei, _
                                                xDicBytes.Item(X_CON_KOUTEI_KOUTEI), _
                                                xDicRows.Item(X_CON_KOUTEI_KOUTEI), _
                                                xDicKubun.Item(X_CON_KOUTEI_KOUTEI))
                %>
                    
            </td>
            <td class="cell_field cell_left cell_WidthKouteiNote">
                <% cwStr(xDicHints.Item(X_CON_KOUTEI_KOUTEI)) %>
            </td>
        </tr>
        <% End If
    Next
    %>
        </tbody>
    </table>
    <p />
    <%
    '描画数の保持
    'MEMO:hidKouteiCountは総数、hidKouteiIndexは付番する連番を保持
    '     hidKouteiCountはjs側での増減に付随して増減するが
    '     hidKouteiIndexはjs側で「削除」しても減らさない（連番重複の回避）
    '     また、hidKouteiCountInitialは初期表示の数から動かさない（リセット時に使用する値）
    %>
    <input type="hidden" id="hidKouteiCount" value="<% cwStr(xIdx) %>" />
    <input type="hidden" id="hidKouteiCountInitial" value="<% cwStr(xIdx) %>" />
    <input type="hidden" id="hidKouteiIndex" value="<% cwStr(xIdx) %>" />
    <input type="hidden" id="hidImageLoadIndex" value="0" />
    <%
    '調理工程追加用のベーステーブル作成
    'MEMO：枝番で使えるのは4桁なので、仮置きで5桁を指定しておき、CLONE時に文字置き換えを行う
    xstrIdTextbox = afNamingByNaiyoId(X_CON_KOUTEI_TEXT, 99999)
    xstrIdHidden  = afNamingByNaiyoId(X_CON_KOUTEI_HIDDEN, 99999)
    xstrIdImage   = afNamingByNaiyoId(X_CON_KOUTEI_IMAGE, 99999)
    xstrIdKoutei  = afNamingByNaiyoId(X_CON_KOUTEI_KOUTEI, 99999)
    %>
    <table class="nodisp">
        <tbody id="tbody_KouteiOneStepBase">
        <% If xblnUseKoumokuR0901 Or xblnUseKoumokuR0902 Then %>
        <tr>
            <td class="cell_header cell_center" colspan="2">
                <div class="left">
                    <label >調理工程順</label>
                    <input type="text" class="txtNum4 <% cwStr(xstrIdTextbox) %>" maxlength="4" value="" name="<% cwStr(X_CON_KOUTEI_TEXT) %>" id="id_textbox_base"/>
                    <input type="hidden" class="<% cwStr(xstrIdHidden) %>" value="false"/>
                </div>
                <div class="right">
                    <img src="<% cwStr(G_CON_IMG_BTN_DELETE_KOUTEI) %>" name="imgDelKoutei" class="img_button imgDelKoutei" alt="工程削除" title="工程削除" />
                </div>
            </td>
            <td class="cell_header cell_center cell_WidthKouteiNote">
                入力時注意事項
            </td>
        </tr>
        <% End If %>
        <% If xblnUseKoumokuR0901 Then %>
        <tr>
            <td class="cell_header cell_center cell_WidthKouteiLabel">
                <span class="span_TitleImage_<% cwStr(xIdx) %>">写真</span>
            </td>
            <td class="cell_field cell_left cell_widthKouteiValue">
                <div class="imgUploaderArea">
                <%
                'MEMO:csCreateUploaderHtmlはjsから再Callするため、ここでは定義しない
                %>
                </div>
                <%
                Call asCreateImageButtons(xstrIdImage, False)
                Call asCreateUploaderHiddenValues(xstrIdImage, "")
                Call asCreateHtmlHiddenValues(xstrIdImage, _
                                              xDicBytes.Item(X_CON_KOUTEI_IMAGE), _
                                              xDicRows.Item(X_CON_KOUTEI_IMAGE), _
                                              xDicKubun.Item(X_CON_KOUTEI_IMAGE))
                %>
            </td>
            <td class="cell_field cell_left cell_WidthKouteiNote">
                <% cwStr(xDicHints.Item(X_CON_KOUTEI_IMAGE)) %>
            </td>
        </tr>
        <% End If %>
        <% If xblnUseKoumokuR0902 Then %>
        <tr>
            <td class="cell_header cell_center cell_WidthKouteiLabel">
                <span class="span_TitleKoutei_<% cwStr(xIdx) %>">工程</span>
            </td>
            <td class="cell_field cell_left cell_widthKouteiValue">
                <textarea cols="<% cwStr(xDicBytes.Item(X_CON_KOUTEI_KOUTEI)) %>" style="width:<% cwStr(xlngWidth) %>px" rows="<% cwStr(xDicRows.Item(X_CON_KOUTEI_KOUTEI)) %>" class="textarea_margin <% cwStr(xstrIdKoutei) %>" name="name_inputitem_textarea" onblur="afValidateInput_OnBlurTextarea()" id="id_textarea_base"></textarea>
                <br />
                <span class="<% cwStr(xstrIdKoutei) %>_ErrMsg validateMessage" id=""></span>

                <%
                Call asCreateHtmlHiddenValues(xstrIdKoutei, _
                                                xDicBytes.Item(X_CON_KOUTEI_KOUTEI), _
                                                xDicRows.Item(X_CON_KOUTEI_KOUTEI), _
                                                xDicKubun.Item(X_CON_KOUTEI_KOUTEI))
                %>
            </td>
            <td class="cell_field cell_left cell_WidthKouteiNote">
                <% cwStr(xDicHints.Item(X_CON_KOUTEI_KOUTEI)) %>
            </td>
        </tr>
        <% End If %>
        </tbody>
    </table>
    <%

End Sub

Sub asCreateHtmlTabAllergen()
'************************************************************************
'*  関数名      : asCreateHtmlTabAllergen
'*  機能概要    : アレルゲンタブ内HTMLの作成
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Const X_CON_CHOHYO_ALLERGEN = "R11_A00"
    Const X_CON_CHOHYO_CALORY   = "R11_N00"

    Dim xIdx

    Dim xstrAllergenNaiyoId
    Dim xstrCaloryNaiyoId

    Dim xstrKey
    Dim xlngLoopMax

    xstrAllergenNaiyoId = ""
    xstrCaloryNaiyoId   = ""
    '出力データ有無確認
    For xIdx = 0 To apDBResult_LayoutDetailJoin.RecordCnt - 1
        If apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_CHOHYO_KOUMOKUID, xIdx) = X_CON_CHOHYO_ALLERGEN Then
            'アレルゲン表示
            If apblnUseAllergen Then
                xstrAllergenNaiyoId = apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_HYOJI_NAIYOID, xIdx)
                Call asCreateHtmlAllergenTable(xstrAllergenNaiyoId) 
            End If
        End If
        If apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_CHOHYO_KOUMOKUID, xIdx) = X_CON_CHOHYO_CALORY Then
            'カロリー表示
            If apblnUseCallory Then
                xstrCaloryNaiyoId = apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_HYOJI_NAIYOID, xIdx)
                Call asCreateHtmlCaloryTable(xstrCaloryNaiyoId)
            End If
        End If
    Next 


End Sub

Sub asCreateHtmlAllergenTable(ByVal vstrNaiyoId)
'************************************************************************
'*  関数名      : asCreateHtmlAllergenTable
'*  機能概要    : アレルゲンのテーブル作成
'*  引数        : vstrNaiyoId: 表示内容ID
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'*              : Rev 19.1.25 No.18_058 食の安心の改善要件(s-902) ｱﾚﾙｹﾞﾝ情報に[*:後日登録]追加 by 酒匂
'*              : Rev 23.4.11  V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 白水
'*              : Rev 25.1.22  V2A9-1156 食の安心情報サービス機能拡張の件（s-1371） by 吉村
'************************************************************************

    Const X_CON_IDX_ALLERGEN_CHOHYO_KOUMOKUID      = 0
    Const X_CON_IDX_ALLERGEN_NUMBEROF_COLUMUN_BYTE = 1
    Const X_CON_IDX_ALLERGEN_NUMBEROF_ROW          = 2

    Dim xstrTableWidth
    Dim xIdx
    Dim xDisplayOrderIdx  '表示項目順用
    Dim xlngLoopMax
    Dim xstrId
    Dim xstrRadioValue
    Dim xstrRadioKey
    Dim xstrFDBAllergenValue
    Dim xstrFDBAllergenDisp
    Dim xstrAllergenTitle
    Dim xAllergenReportId
    Dim xIsNoDisp
    
    If vstrNaiyoId = P_CON_NAIYO_ALLERGEN_REQUIRED Then
        xlngLoopMax = P_CON_ALLERGEN_REQUIRED_COUNT '食物アレルギー義務表示対象品目（特定原材料）
    Else
        xlngLoopMax = P_CON_ALLERGEN_COUNT_MAX
    End If

    'タイトル取得
    xstrAllergenTitle = "アレルゲン"
    For xIdx = 0 To apDBResult_LayoutDetailJoin.RecordCnt - 1
        If Mid(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_HYOJI_NAIYOID, xIdx), 1, 5) = "R11_A" Then
            xstrAllergenTitle = apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_CHOHYO_KOUMOKUNAME, xIdx)
        End If
    Next

    'FDB使用有無による違い
    If apblnUseFDB Then
        xstrTableWidth = "600px"
    Else
        xstrTableWidth = "450px"
    End If
    %>
    <table class="tbl_radius tbl_shadow tbl_border left" style="width:<% cwStr(xstrTableWidth) %>">
        <tr>
            <td class="cell_header cell_center " style="width:300px" colspan="2">
                <% cwStr(xstrAllergenTitle) %>
                <input type="hidden" id="id_AllergenType" value="<% cwStr(vstrNaiyoId) %>" />
                <input type="hidden" id="id_AllergenCount" value="<% cwStr(xlngLoopMax) %>" />
                
            </td>
            <% If apblnUseFDB Then %>
            <td class="cell_header cell_center " style="width:150px">
                食の安心情報設定内容
            </td>
            <% End If %>
        </tr>
        <% For xIdx = 1 to xlngLoopMax
            'ループは「1」から

            '[MNT_調理工程表_帳票項目ID_アレルゲン項目].[表示順]から、[MNT_調理工程表_帳票項目ID].[帳票項目ID]順に変換
            xDisplayOrderIdx = aparrDisplayOrder(xIdx)
            '[MNT_調理工程表_帳票項目ID].[帳票項目ID]
            xAllergenReportId = "R11_A" & right("0" & CStr(xDisplayOrderIdx), 2)

            '画面用のname/id向け文字列（例："id_R11_A002_1"）
            xstrId = afNamingByNaiyoId(vstrNaiyoId, xDisplayOrderIdx)

            'FDB値の取得
            If apblnUseFDB Then
                xstrRadioValue = apDicInitialValuesFDBAllergen.Item(aparrAllergenName(xDisplayOrderIdx))
            Else
                xstrRadioValue = "0"
            End If

            'Valueは内容IDが特殊なので独自に取る
            xstrRadioKey = xAllergenReportId & "_0"
            If apDicInitialValues.Exists(xstrRadioKey) Then
                xstrRadioValue = apDicInitialValues.Item(xstrRadioKey)
            End If

            'R11_A23(まつたけ)の場合非表示
            If xAllergenReportId = "R11_A23" Then
                xIsNoDisp = True
            Else
                xIsNoDisp = False
            End If

        %>
            <tr <%= cfIIf(xIsNoDisp, "style='display:none'", "") %>>
                <td class="cell_header cell_center " style="width:120px">
                    <span id="<% cwStr(xstrId) %>_SPAN"><% cwStr(aparrAllergenName(xDisplayOrderIdx)) %></span>
                </td>
                <td class="cell_field cell_center" >
                    <% If xIsNoDisp Then %>
                    <input type="hidden" name="<% cwStr(xstrId) %>" id="<% cwStr(xstrId) %>" value="<% cwStr(xstrRadioValue) %>" />
                    <% Else %>
                    <input type="radio" name="<% cwStr(xstrId) %>" id="<% cwStr(xstrId) %>_0" value="0" <% cwStr(cfCompareToChecked(xstrRadioValue, "0")) %>/><label for="<% cwStr(xstrId) %>_0">未入力</label>
                    <input type="radio" name="<% cwStr(xstrId) %>" id="<% cwStr(xstrId) %>_1" value="1" <% cwStr(cfCompareToChecked(xstrRadioValue, "1")) %>/><label for="<% cwStr(xstrId) %>_1">含む</label>
                    <input type="radio" name="<% cwStr(xstrId) %>" id="<% cwStr(xstrId) %>_2" value="2" <% cwStr(cfCompareToChecked(xstrRadioValue, "2")) %>/><label for="<% cwStr(xstrId) %>_2">含まない</label>
                    <% '魚介類の場合は「後日登録」不要 %>
                    <%  If aparrAllergenName(xDisplayOrderIdx) <> "魚介類" Then %>
                    <input type="radio" name="<% cwStr(xstrId) %>" id="<% cwStr(xstrId) %>_*" value="*" <% cwStr(cfCompareToChecked(xstrRadioValue, "*")) %>/><label for="<% cwStr(xstrId) %>_*">後日登録</label>
                    <%  End If %>
                    <% End If %>
                    <%
                    Call asCreateHtmlHiddenValues(xstrId, _
                            apDBResult_ChohyoKoumokuAllergen.RecordTbl(X_CON_IDX_ALLERGEN_NUMBEROF_COLUMUN_BYTE, xDisplayOrderIdx - 1), _
                            apDBResult_ChohyoKoumokuAllergen.RecordTbl(X_CON_IDX_ALLERGEN_NUMBEROF_ROW, xDisplayOrderIdx - 1), _
                            99)
                     %>
                </td>
                <% If apblnUseFDB Then %>
                <td class="cell_field cell_center ">
                    <% 
                    xstrFDBAllergenValue = apDicInitialValuesFDBAllergen.Item(aparrAllergenName(xDisplayOrderIdx))
                    xstrFDBAllergenDisp = ""
                    Select Case xstrFDBAllergenValue
                        Case "0" '未入力
                            xstrFDBAllergenDisp = "未入力"
                        Case "1" '含む
                            xstrFDBAllergenDisp = "含む"
                        Case "2" '含まない
                            xstrFDBAllergenDisp = "含まない"
                        Case "*" '含まない
                            xstrFDBAllergenDisp = "後日登録"
                    End Select
                    %>
                    <span id="<% cwStr(xstrId) %>_FDB_SPAN"><% cwStr(xstrFDBAllergenDisp) %></span>
                    <input type="hidden" id="<% cwStr(xstrId) %>_FDB" value="<% cwStr(xstrFDBAllergenValue) %>" />
                </td>
                <% End If %>
            </tr>
        <% Next %>
    </table>
    <%
    If apblnUseFDB Then
        %>
        <div class="right" style="margin-right:0px">
            <img src="<% cwStr(G_CON_IMG_BTN_IKKATSUHANEI_SAFETYFOOD) %>" name="imgFeedbackSafety" id="imgFeedbackSafety" class="img_button" alt="食の安心情報の一括反映" title="食の安心情報の一括反映" />
        </div>
        <%
    End If
    %>
    <div class="clearfix"></div>

    <%
End Sub

Sub asCreateHtmlCaloryTable(ByVal vstrNaiyoId)
'************************************************************************
'*  関数名      : asCreateHtmlCaloryTable
'*  機能概要    : カロリーのテーブル作成
'*  引数        : vstrNaiyoId: 表示内容ID
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'*              : Rev 19.8.6  No.19_020 調理工程表の栄養成分値表示不具合の対応 by tamura
'*              : Rev 23.4.11  V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 白水
'************************************************************************

    Const X_CON_IDX_CALORY_CHOHYO_KOUMOKUID      = 0
    Const X_CON_IDX_CALORY_NUMBEROF_COLUMUN_BYTE = 1
    Const X_CON_IDX_CALORY_NUMBEROF_ROW          = 2

    Dim xIdx
    Dim xlngRow
    Dim xlngCol
    Dim xstrKey
    Dim xstrId
    Dim xstrTextValue
    Dim xstrTextKey
    Dim xcurFDBCaloryValue
    Dim xstrFDBCaloryDisp
    Dim xstrTitle

    ReDim xarrCaloryTitle(P_CON_CALORY_COUNT_MAX)
    ReDim xarrCaloryTani(P_CON_CALORY_COUNT_MAX)
    ReDim xarrFDBCaloryTani(P_CON_CALORY_COUNT_MAX)

    xarrCaloryTitle(1) = "熱量"
    xarrCaloryTitle(2) = "たんぱく質"
    xarrCaloryTitle(3) = "脂質"
    xarrCaloryTitle(4) = "炭水化物"
    xarrCaloryTitle(5) = "ナトリウム"
    xarrCaloryTitle(6) = "（食塩相当量"

    xarrCaloryTani(1) = "kcal"
    xarrCaloryTani(2) = "g"
    xarrCaloryTani(3) = "g"
    xarrCaloryTani(4) = "g"
    xarrCaloryTani(5) = "mg"
    xarrCaloryTani(6) = "g）"

    xarrFDBCaloryTani(1) = " kcal"
    xarrFDBCaloryTani(2) = " g"
    xarrFDBCaloryTani(3) = " g"
    xarrFDBCaloryTani(4) = " g"
    xarrFDBCaloryTani(5) = " mg"
    xarrFDBCaloryTani(6) = " g"

    xstrTitle = "栄養成分表示(商品1個あたり)"
    For xIdx = 0 To apDBResult_LayoutDetailJoin.RecordCnt - 1
        If Mid(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_HYOJI_NAIYOID, xIdx), 1, 5) = "R11_N" Then
            xstrTitle = apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_CHOHYO_KOUMOKUNAME, xIdx)
        End If
    Next
    %>
    <table class="tbl_radius tbl_shadow tbl_border left" style="margin-top:10px">
        <tr>
            <td class="cell_header cell_center " style="width:270px" colspan="2">
                <% cwStr(xstrTitle) %>
                <input type="hidden" id="id_CalloryType" value="<% cwStr(vstrNaiyoId) %>" />
                <input type="hidden" id="id_CalloryCount" value="<% cwStr(P_CON_CALORY_COUNT_MAX) %>" />
           </td>
            <% If apblnUseFDB Then %>
            <td class="cell_header cell_center " style="width:150px">
                食の安心情報設定内容
            </td>
            <% End If %>
        </tr>
        <% 
        For xIdx = 1 To P_CON_CALORY_COUNT_MAX
            xstrId = afNamingByNaiyoId(vstrNaiyoId, xIdx)
            'R11_NXXXの入力チェックはすべて「整数４、小数２」桁で行うため、サイズは小数点合わせて7桁
            xlngCol = 7
            xlngRow = apDBResult_ChohyoKoumokuCalory.RecordTbl(X_CON_IDX_CALORY_NUMBEROF_ROW, xIdx - 1)

            'FDB値の取得
            If apblnUseFDB Then
                xcurFDBCaloryValue = apDicInitialValuesFDBAllergen.Item(aparrNutritionName(xIdx))
                If CStr(xcurFDBCaloryValue) = "-1" Then
                    xstrTextValue = ""
                Else
                    xstrTextValue = CStr(cfCalculateHasuByDigit(xcurFDBCaloryValue, 2, G_CON_HASU_SHORI_METHOD_ROUND))
                End If
            Else
                xstrTextValue = ""
            End If

            'Valueは内容IDが特殊なので独自に取る
            xstrTextKey = "R11_N" & right("0" & CStr(xIdx), 2) & "_0"
            If apDicInitialValues.Exists(xstrTextKey) Then
                xstrTextValue = apDicInitialValues.Item(xstrTextKey)
            End If
            %>
            <tr>
                <td class="cell_header cell_center " style="width:120px">
                    <% cwStr(xarrCaloryTitle(xIdx)) %>
                    <input type="hidden" id="<% cwStr(xstrId) %>_HIDDEN" value="<% cwStr(aparrNutritionName(xIdx)) %>" />
                </td>
                <td class="cell_field cell_left">
                    <input type="text" maxlength="<% cwStr(xlngCol) %>" class="txtNum<% cwStr(xlngCol) %>" id="<% cwStr(xstrId) %>" name="name_inputitem_textbox" value="<% cwStr(xstrTextValue) %>" onblur="afValidateInput_OnBlurTextbox()"/>
                    <% cwStr(xarrCaloryTani(xIdx)) %>
                    <br />
                    <span id="<% cwStr(xstrId) %>_ErrMsg" class="validateMessage"></span>
                    <%
                    Call asCreateHtmlHiddenValues(xstrId, xlngCol, xlngRow, P_CON_HYOJINAIYO_KUBUN_NUMBER)
                    %>
                </td>
                <% If apblnUseFDB Then %>
                <td class="cell_field cell_center">
                    <%
                    xcurFDBCaloryValue = CCur(apDicInitialValuesFDBAllergen.Item(aparrNutritionName(xIdx)))
                    If CStr(xcurFDBCaloryValue) = "-1" Then
                        xstrFDBCaloryDisp = "未入力あり"
                    Else
                        xcurFDBCaloryValue = cfCalculateHasuByDigit(xcurFDBCaloryValue, 2, G_CON_HASU_SHORI_METHOD_ROUND)
                        xstrFDBCaloryDisp = CStr(xcurFDBCaloryValue) + xarrFDBCaloryTani(xIdx)
                    End If
                    %>
                    <span id="<% cwStr(xstrId) %>_FDB_SPAN"><% cwStr(xstrFDBCaloryDisp) %></span>
                    <input type="hidden" id="<% cwStr(xstrId) %>_FDB" value="<% cwStr(xcurFDBCaloryValue) %>" />
                    <input type="hidden" id="<% cwStr(xstrId) %>_FDB_MASTER" value="<% cwStr(xcurFDBCaloryValue) %>" />
                </td>
                <% End If %>
            </tr>
            <% 
        Next 
        %>
    </table>
    <%
    If apblnUseFDB And (Not apblnUseAllergen) Then
    %>
        <div class="right" style="margin-right:180px;margin-top:10px">
            <img src="<% cwStr(G_CON_IMG_BTN_IKKATSUHANEI_SAFETYFOOD) %>" name="imgFeedbackSafety" id="imgFeedbackSafety" class="img_button" alt="食の安心情報の一括反映" title="食の安心情報の一括反映" />
        </div>
        <div class="clearfix"></div>
    <%
    End If

End Sub


Sub asCreateHtmlHiddenValues(ByVal vstrIdPrefix, ByVal vstrCols, ByVal vstrRows, ByVal vstrKubun)
'************************************************************************
'*  関数名      : asCreateHtmlHiddenValues
'*  機能概要    : 入力チェック用のhidden値作成
'*  引数        : vstrIdPrefix    ：IDのPrefix
'*                vstrCols        ：列バイト数
'*                vstrRows        ：行数
'*                vstrKubun       ：区分
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************

    %>
    <input type="hidden" id="<% cwStr(vstrIdPrefix) %>_Cols" value="<% cwStr(vstrCols) %>" />
    <input type="hidden" id="<% cwStr(vstrIdPrefix) %>_Rows" value="<% cwStr(vstrRows) %>" />
    <input type="hidden" id="<% cwStr(vstrIdPrefix) %>_Kubun" value="<% cwStr(vstrKubun) %>" />
    <%
    
End Sub


Sub asCreateImageButtons(ByVal vstrIdPrefix, ByVal vblnDisplay)
'************************************************************************
'*  関数名      : asCreateImageButtons
'*  機能概要    : 画像アップローダー付随のボタン部分HTML作成
'*  引数        : vstrIdPrefix：IDのPrefix
'*              : vblnDisplay ：表示の場合True、非表示の場合False
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xstrClassNoDisp
    If vblnDisplay Then
        xstrClassNoDisp = ""
    Else
        xstrClassNoDisp = "nodisp"
    End If
    %>
    <div id="<% cwStr(vstrIdPrefix) %>_divButtons" class="<% cwStr(xstrClassNoDisp) %>">
        <img src="<% cwStr(G_CON_IMG_BTN_CHECK_IMAGE) %>" name="imgShowUploadImage" id="<% cwStr(vstrIdPrefix) %>_ShowUploadImage" class="img_button" alt="画像確認" title="画像確認" />
        <img src="<% cwStr(G_CON_IMG_BTN_DELETE_IMAGE) %>" name="imgDeleteUploadImage" id="<% cwStr(vstrIdPrefix) %>_DeleteUploadImage" class="img_button" alt="画像削除" title="画像削除" />
    </div>
    <%

End Sub


Sub asCreateUploaderHiddenValues(ByVal vstrIdPrefix, ByVal vstrFileId)
'************************************************************************
'*  関数名      : asCreateUploaderHiddenValues
'*  機能概要    : 画像アップローダー用のhidden値作成
'*  引数        : vstrIdPrefix    ：画像アップローダーのPrefix
'*                vstrFileId      ：ファイルID内容
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xstrReferUrl

    xstrReferUrl = ""

    %>
    <input type="hidden" id="<% cwStr(vstrIdPrefix) %>_WorkFolderName" value="" />
    <input type="hidden" id="<% cwStr(vstrIdPrefix) %>_WorkFileName" value="" />
    <input type="hidden" id="<% cwStr(vstrIdPrefix) %>_FileId" value="<% cwStr(vstrFileId) %>" />
    <input type="hidden" id="<% cwStr(vstrIdPrefix) %>_FileIdInit" value="<% cwStr(vstrFileId) %>" />
    <%
End Sub


Function afGetInitialValueMain_Koukai(ByVal vIdx)
'************************************************************************
'*  関数名      : afGetInitialValueMain_Koukai
'*  機能概要    : 初期値（公開中情報）の取得
'*  引数        : vIdx    ：表示対象帳票項目のIdx値
'*  戻り値      : 初期値設定項目（文字列）
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xstrReturnValue

    '取得元は「apDicLatestKoukaiValues」
    xstrReturnValue = apDicLatestKoukaiValues.Item(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_HYOJI_NAIYOID, vIdx) & "_0") 

    '日付フォーマット処理
    xstrReturnValue = afFormatDatetime(xstrReturnValue, CLng(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_OUTPUT_FORMAT, vIdx)))

    '端数処理
    xstrReturnValue = afCalculateHasu(xstrReturnValue, CLng(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_HASU_KUBUN, vIdx)), CLng(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_HASU_KETA, vIdx)))

    'カンマ編集処理
    xstrReturnValue = afFormatNumberComma(xstrReturnValue, CLng(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_NAY_KUBUN, vIdx)), CLng(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_NAY_FORMAT_TYPE, vIdx)))

    afGetInitialValueMain_Koukai = xstrReturnValue
End Function

Function afGetInitialValueMain(ByVal vIdx)
'************************************************************************
'*  関数名      : afGetInitialValueMain
'*  機能概要    : 初期値の取得
'*  引数        : vIdx    ：表示対象帳票項目のIdx値
'*  戻り値      : 初期値設定項目（文字列）
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xstrReturnValue
    xstrReturnValue = ""

    Select Case CLng(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_NAY_KUBUN, vIdx))
        Case P_CON_HYOJINAIYO_KUBUN_FULL_PITCH, P_CON_HYOJINAIYO_KUBUN_HALF_PITCH, P_CON_HYOJINAIYO_KUBUN_NUMBER
            '調理工程表からロード
            xstrReturnValue = afGetInitialValueByKouteihyo(vIdx)
        Case P_CON_HYOJINAIYO_KUBUN_IMAGE
            '調理工程表からロード
            xstrReturnValue = afGetInitialValueByKouteihyo(vIdx)
        Case P_CON_HYOJINAIYO_KUBUN_SPECIAL
            Select Case  apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_HYOJI_NAIYOID, vIdx) 
                Case "R02_02c"
                    '半製品時の倍率特殊設定
                    xstrReturnValue = afGetValue_R0202c()
                Case Else
                    '無し
                    'MEMO：16_059の初回開発時点で他のパターン無し。特殊設定で他パターンがあれば表示内容ID単位でここに追加していくこと。
            End Select
            
        Case P_CON_HYOJINAIYO_KUBUN_SYSTEM
            '表示内容IDにより出力内容が異なる
            xstrReturnValue = afGetInitialValueBySystem(vIdx)
        Case P_CON_HYOJINAIYO_KUBUN_DB_MENU
            '取得したDB値に紐づくマスタ値を探す処理が必要（表示内容IDとDB検索結果の紐付ディクショナリーが必要）
            xstrReturnValue = apDicInitialValuesMenu.Item(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_NAY_INPUT_SOURCE, vIdx))
        Case P_CON_HYOJINAIYO_KUBUN_DB_RECIPE
            '取得したDB値に紐づくマスタ値を探す処理が必要（表示内容IDとDB検索結果の紐付ディクショナリーが必要）
            xstrReturnValue = apDicInitialValuesRecipe.Item(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_NAY_INPUT_SOURCE, vIdx))

    End Select

    '日付フォーマット処理
    xstrReturnValue = afFormatDatetime(xstrReturnValue, CLng(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_OUTPUT_FORMAT, vIdx)))

    '端数処理
    xstrReturnValue = afCalculateHasu(xstrReturnValue, CLng(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_HASU_KUBUN, vIdx)), CLng(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_HASU_KETA, vIdx)))

    'カンマ編集処理
    xstrReturnValue = afFormatNumberComma(xstrReturnValue, CLng(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_NAY_KUBUN, vIdx)), CLng(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_NAY_FORMAT_TYPE, vIdx)))

    afGetInitialValueMain = xstrReturnValue
End Function
     
Function afGetInitialValueByKouteihyo(ByVal vIdx)
'************************************************************************
'*  関数名      : afGetInitialValueByKouteihyo
'*  機能概要    : 工程表の初期値ディクショナリーから内容IDを元に初期値ロード
'*  引数        : vIdx    ：表示対象帳票項目のIdx値
'*  戻り値      : 初期値設定項目（文字列）
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    afGetInitialValueByKouteihyo = ""
    Dim xstrKey
    xstrKey = apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_HYOJI_NAIYOID, vIdx) & "_0"

    If apDicInitialValues.Exists(xstrKey) Then
        afGetInitialValueByKouteihyo = apDicInitialValues.Item(xstrKey)
    End If
    
End Function

Function afGetInitialValueBySystem(ByVal vIdx)
'************************************************************************
'*  関数名      : afGetInitialValueBySystem
'*  機能概要    : システム値（区分＝6）の場合の初期値
'*  引数        : vIdx    ：表示対象帳票項目のIdx値
'*  戻り値      : 初期値設定項目（文字列）
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Const X_CON_SOURCE_SYSTEM_DATETIME     = "システム日時"
    Const X_CON_SOURCE_KOTEIHYOCREATE_DATE = "調理工程表.作成日時"
    Const X_CON_SOURCE_KOTEIHYOKOUKAI_DATE = "調理工程表.公開日時"       '公開日時も作っておく
    Const X_CON_SOURCE_KOTEIHYOUPDATE_DATE = "調理工程表.更新日付"

    Dim xstrSource
    Dim xstrReturn

    xstrSource = apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_NAY_INPUT_SOURCE, vIdx)
    xstrReturn = ""

    '2017/2/8時点、対象項目は３種類（システム日時、作成日時、更新日付）に加え、想定で公開日時も作成
    Select Case xstrSource
        Case  X_CON_SOURCE_SYSTEM_DATETIME
            '現時刻
            xstrReturn = CStr(Now())
        Case  X_CON_SOURCE_KOTEIHYOCREATE_DATE, X_CON_SOURCE_KOTEIHYOKOUKAI_DATE, X_CON_SOURCE_KOTEIHYOUPDATE_DATE

            If apstrCopyKouteihyoId <> "0" Then
                '複写の場合、取得無し
            ElseIf apstrBaseKouteihyoId = "0" And apstrCopyKouteihyoId = "0" Then
                '工程表ID無しは取得無し
            Else
                Select Case xstrSource
                    Case X_CON_SOURCE_KOTEIHYOCREATE_DATE
                        'C_調理工程表.作成日時
                        xstrReturn = apDBResult_Standard_ChouriKouteihyo.RecordTbl(P_CON_IDX_STD_KOUTEI_HEADER_CREATE_DATETIME, 0)
                    Case  X_CON_SOURCE_KOTEIHYOKOUKAI_DATE
                        'C_調理工程表.公開日時
                        xstrReturn = apDBResult_Standard_ChouriKouteihyo.RecordTbl(P_CON_IDX_STD_KOUTEI_HEADER_KOUKAI_DATETIME, 0)
                    Case  X_CON_SOURCE_KOTEIHYOUPDATE_DATE
                        'C_調理工程表.更新日付
                        xstrReturn = apDBResult_Standard_ChouriKouteihyo.RecordTbl(P_CON_IDX_STD_KOUTEI_HEADER_UPDATE_DATETIME, 0)
                End Select
            End If
        Case Else
            xstrReturn = ""

    End Select
    afGetInitialValueBySystem = xstrReturn
End Function


Function afGetValue_R0202c()
'************************************************************************
'*  関数名      : afGetValue_R0202c
'*  機能概要    : R02_02cの場合の特殊処理
'*  引数        : vlngColBytes：対象項目の列バイト数
'*  戻り値      : Width値（pix）
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xstrReturnValue

    '初期化（半製品でない場合はこの「1」をそのまま返す
    xstrReturnValue = 1

    If aplngBaseMenuKubun = P_CON_MENU_KUBUN_HANSEIHIN Then
        If apDicInitialValues.Exists("R02_02c_0") Then
            'DBに項目有りの場合、その値を取得
            xstrReturnValue = Trim(CStr(apDicInitialValues.Item("R02_02c_0")))
            If xstrReturnValue = "" Then
                '項目有っても中身が空の場合は、マスタから取得（マスタNOTFOUND時は「1」が設定されている）
                xstrReturnValue = CStr(apcurMasterAmount)
            End If
        End If
    End If

    afGetValue_R0202c = xstrReturnValue
End Function


Function afGetTextareaWidth(ByVal vlngColBytes)
'************************************************************************
'*  関数名      : afGetTextareaWidth
'*  機能概要    : textareaのWidth取得
'*  引数        : vlngColBytes：対象項目の列バイト数
'*  戻り値      : Width値（pix）
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xlngCalcResult

    'MEMO：16_059時点の定義（全角25文字、全角39文字、全角43文字）に合わせて式設定
    '      文字数パターン追加により調整が必要な場合は、各文字数に合わせての設定も考慮すること
    xlngCalcResult = Round(vlngColBytes * 6.75) + 20

    afGetTextareaWidth = xlngCalcResult 

End Function

%>
