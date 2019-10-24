<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_special/hacchu_bunrui_gyotai_tmfk20_shiiresaki/HacchuBunruiGyotai_tmfk20_Select.asp"-->
<%
'************************************************************************
'*  モジュール名    : HacchuBunruiGyotai_tmfk20_Search_ajax.asp
'*  機能概要        : 業態発注分類検索レイヤーの検索処理を行う
'*  備考            : 
'*  更新履歴        : Rev 16.2.4  新規作成 by 八太
'************************************************************************
    '■変数宣言
    '・引継パラメータ
	Dim xstrSelectId			    'セレクトボックスのID
	Dim xintMstReferType		    'マスタ参照区分（0:M_企業選択を参照、1:M_企業仕入先を参照、2:M_仕入先営業所設定）
	Dim xblnFlagMaintenanceOnly	    'メンテナンス企業限定フラグ
	Dim xlngLogonShiiresakiCd	    'ログオン仕入先CD
	Dim xintLogonEigyoshoCd		    'ログオン営業所CD
	Dim xintTenpoKubun			    '表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
	Dim xstrKitenDay			    '基点日
	Dim xlngSelKigyoCd		    	'選択企業CD(選択無し時0)
	Dim xstrSelGyotai		    	'選択業態CD(選択無し時0)
	Dim xintFlgNoSelect		    	'選択無し表示フラグ(0:表示しない 1:表示する 2:連動の親(企業)が選択無しの場合選択無しのみ))
	Dim xintNoSelectLabelType   	'選択なし項目のラベル区分(現在、0:"選択無し"固定)
	Dim xintFlgHacchuBunrui		    '発注分類必須フラグ(0:なし 1:発注分類必須)
	Dim xintValueType			    '値の持ち方（100:業態CD、101:企業CD8桁+業態CD4桁、その他:エラー）
	Dim xblnDebugMode			    'デバッグモードフラグ

    Dim xintDispMaxCnt      '1ページ最大表示件数
    Dim xstrCodeFrom        '検索条件 - 業態発注分類CD From
    Dim xstrCodeTo          '検索条件 - 業態発注分類CD To
    Dim xstrName            '検索条件 - 業態発注分類名称
    Dim xintPageHoukou      '初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)
    Dim xlngRcdNumber       '検索開始レコード位置
    Dim xblnMultipleFlg     'マルチ選択フラグ
    Dim xstrSelectedVal     '選択店舗の表示順番号
    Dim xstrSecond          '二番目のレイヤの場合"Second"

    '・その他
    Dim objBASP
    Dim xDataListCnt
    Dim xDataListTbl()
    Dim xResult
    Dim xSql
    Dim xParameterList
    
    Call asMain()
    
Sub asMain()
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfSessionCheck_t_Select_Param()) Then
        Call csOutputLogTxt(err.number, "cfSessionCheck_t_Select_Param(HacchuBunruiGyotai_tmfk20_Search_ajax.asp):" & err.Description, "Error", "selectbox_special")
        Response.End()
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' 引継値取得
    '--------------------------------------------------------
    Set objBASP = Server.CreateObject("BASP21")
	xstrSelectId				= cfRequestToCStr("strSelectId")
	xintMstReferType			= cfRequestToCInt("intMstReferType", 0)
	xblnFlagMaintenanceOnly		= (cfRequestToCInt("intFlagMaintenanceOnly", 0) = 1)
	xlngLogonShiiresakiCd		= cfRequestToCLng("lngLogonShiiresakiCd", 0)
	xintLogonEigyoshoCd			= cfRequestToCLng("intLogonEigyoshoCd", 0)
	xintTenpoKubun				= cfRequestToCInt("intTenpoKubun", 9)
	xstrKitenDay				= cfRequestToCStr("strKitenDay")
	xlngSelKigyoCd				= cfRequestToCLng("lngSelKigyoCd", 0)
	xstrSelGyotai				= cStr(cfRequestToCLng("strSelGyotai", 0))
	xintFlgNoSelect				= cfRequestToCInt("intFlgNoSelect", 0)
	xintNoSelectLabelType		= cfRequestToCInt("intNoSelectLabelType", G_CON_NOSELECT_LABEL_TYPE_DEFAULT)
	xintFlgHacchuBunrui			= cfRequestToCInt("intFlgHacchuBunrui", 0)
	xintValueType				= cfRequestToCInt("intValueType", G_CON_S_GYOTAI_SELECT_VALUE_TYPE_CODE)
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
    
    xintDispMaxCnt              = cfRequestToCInt("intDispMaxCnt", 10)
    xstrCodeFrom                = cfRequestToCStr("strCodeFrom")
    xstrCodeTo                  = cfRequestToCStr("strCodeTo")
    xstrName                    = cfRequestToCStrWithBASP("strName", objBASP)
    xintPageHoukou              = cfRequestToCInt("intPageHoukou", 0)
    xlngRcdNumber               = cfRequestToCLng("lngRcdNumber", 0)
    xblnMultipleFlg             = (cfRequestToCStr("blnMultipleFlg") = "true")
    xstrSelectedVal             = "," & cfRequestToCStrWithBASP("strSelectedVal", objBASP) & ","
    xstrSecond                  = cfRequestToCStr("strSecond")

    If xstrCodeFrom = "" Then
        xstrCodeFrom = "0"
    End If
    If xstrCodeTo = "" Then
        xstrCodeTo = "9999"
    End If
    Set objBASP = Nothing
    
    '--------------------------------------------------------
    ' 表示業態発注分類リスト取得
    '--------------------------------------------------------
    If xintFlgNoSelect = 2 And xstrSelGyotai = "0" Then
        '選択無しのみ
        xResult = SQL_DATA_NONE
        xlngRcdNumber = 0
        xDataListCnt = 0
        Erase xDataListTbl
    Else
        'DB接続
        If Not(cfConnectDatabase) Then
            Call csOutputLogTxt(err.number, "cfConnectDatabase(HacchuBunruiGyotai_tmfk20_Search_ajax.asp):" & err.Description, "Error", "selectbox_special")
            Response.End()
        End If
        
        Set xParameterList = New ParameterList
        xSql = cfGetHacchuBunruiGyotai_tmfk20_ListQuery_Shiiresaki(xintMstReferType, xblnFlagMaintenanceOnly, xlngLogonShiiresakiCd, xintLogonEigyoshoCd, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, xstrSelGyotai, _
                                                                   xintValueType, xstrCodeFrom, xstrCodeTo, xstrName, xParameterList)        
        
        'SQL実行
        xResult = cfMkSearchTbl_Param(xSql, xParameterList, xintPageHoukou, xintDispMaxCnt, xlngRcdNumber, xDataListCnt, xDataListTbl,  "(HacchuBunruiGyotai_tmfk20_Search_ajax.asp)", "selectbox_special", xblnDebugMode)
        Set xParameterList = Nothing
        'DB接続解除
        Call cfCloseDatabase
    End If
    
    '--------------------------------------------------------
    ' HTML作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    Select Case xResult
    Case SQL_DATA_NONE
        '検索データはありませんでした。
        Call csHacchuBunruiGyotai_tmfk20_Search_CreateMessageHtml(MSG_INF007)
    Case SQL_DATA_DEL
        'ユーザによりデータが削除されています。<br>検索をやり直してください。
        Call csHacchuBunruiGyotai_tmfk20_Search_CreateMessageHtml(MSG_ERR002)
    Case SQL_NG
        '処理がタイムアウトになりました。<br>時間をおいて再度実行してください。
        Call csHacchuBunruiGyotai_tmfk20_Search_CreateMessageHtml(MSG_ERR001)
    Case Else
        '明細HTMLを出力
        Call csHacchuBunruiGyotai_tmfk20_Search_CreateMeisaiHtml(xResult, xblnMultipleFlg, xintDispMaxCnt, xlngRcdNumber, xDataListCnt, xDataListTbl, xstrSelectId, xstrSecond)
    End Select
    
End Sub

Sub csHacchuBunruiGyotai_tmfk20_Search_CreateMessageHtml(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub csHacchuBunruiGyotai_tmfk20_Search_CreateMessageHtml
'*  機能概要    : メッセージ表示HTMLを出力
'*  引数        : ByVal vMessage : メッセージ(IN)
'*  備考        : 
'*  更新履歴    : Rev 16.2.4  新規作成 by 八太
'************************************************************************
%>
<table align="center" width="100%">
<tr>
    <td class="forMessage" align="center"><%= vMessage %></td>
</tr>
</table>
<%
End Sub

Sub csHacchuBunruiGyotai_tmfk20_Search_CreateMeisaiHtml(ByVal vResult, ByVal vblnMultipleFlg, ByVal vintDispMaxCnt, ByVal vlngRcdNumber, ByVal vDataListCnt, ByVal vDataListTbl(), ByVal vSelectId, ByVal vSecond)
'************************************************************************
'*  関数名      : Sub csHacchuBunruiGyotai_tmfk20_Search_CreateMeisaiHtml
'*  機能概要    : 明細HTMLを出力
'*  引数        : ByVal vResult         : 検索結果(IN)
'*              : ByVal vblnMultipleFlg : マルチ選択フラグ(IN)
'*              : ByVal vintDispMaxCnt  : 1ページ最大表示件数(IN)
'*              : ByVal vlngRcdNumber   : 検索開始レコード位置(IN)
'*              : ByVal vDataListCnt    : データ件数(IN)
'*              : ByVal vDataListTbl    : データリスト(IN)
'*  備考        : 
'*  更新履歴    : Rev 16.2.4  新規作成 by 八太
'************************************************************************
    Dim xCurrentPage    '現在ページ
    Dim xMaxPage        '総ページ数
    Dim xCode           'コード
    Dim xName           '名称
    Dim xValue          '値
    Dim xIdx
    xCurrentPage = CLng(vlngRcdNumber)/CLng(vintDispMaxCnt) + 1
    xMaxPage = (CLng(vDataListCnt) + CLng(vintDispMaxCnt) - 1) \ CLng(vintDispMaxCnt)
%>

<%'次へ、前へボタン%>
<table align="center" width="100%">
<tr>
    <td align="center" width="50%">
        <% If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_BACK) Then %>
        <img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" onclick="cfExecuteHacchuBunruiGyotai_tmfk20_Search<% = vSecond %>_Shiiresaki(2, <% = vlngRcdNumber %>);">
        <% End If%>
    </td>
    <td align="center" width="50%">
        <% If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_NEXT) Then %>
        <img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" onclick="cfExecuteHacchuBunruiGyotai_tmfk20_Search<% = vSecond %>_Shiiresaki(1, <% = vlngRcdNumber %>);">
        <% End If %>
    </td>
</tr>
</table>

<% If vblnMultipleFlg Then %>
<%'全選択、選択解除ボタン%>
<table width="100%" style="margin-top:10px;">
<tr>
    <td align="left">
        <img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL        %>" class="img_button" onclick="cfChangeAllCheckbox_HacchuBunruiGyotai_tmfk20_SearchMultiSelect<% = vSecond %>_Shiiresaki('<% = vSelectId %>', true);">
        <img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" class="img_button" onclick="cfChangeAllCheckbox_HacchuBunruiGyotai_tmfk20_SearchMultiSelect<% = vSecond %>_Shiiresaki('<% = vSelectId %>', false);">
    </td>
</tr>
</table>
<% End If %>

<%'明細部%>
<table id="idHacchuBunruiGyotai_tmfk20_SearchArea<% = vSecond %>_Shiiresaki_MeisaiTable" style="width:100%; margin-bottom:10px;">
<tr>
    <td class="common_search_cell_header" style="text-align:center;" colspan="<% = cfIIf(vblnMultipleFlg, 3, 2) %>">
        件数：<strong><% = vDataListCnt %></strong>件（
        <select onchange="cfExecuteHacchuBunruiGyotai_tmfk20_Search<% = vSecond %>_Shiiresaki(1, (<% = vintDispMaxCnt %> * (this.value - 2)));">
            <% For xIdx = 1 To xMaxPage %>
            <option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xCurrentPage) %>><% = xIdx %></option>
            <% Next %>
        </select>
         / <% = xMaxPage %>ページ）
    </td>
</tr>
<tr>
    <% If vblnMultipleFlg Then %>
    <td class="common_search_cell_header" width="5%"></td>
    <td class="common_search_cell_header" width="15%">コード</td>
    <td class="common_search_cell_header" width="*">名称</td>
    <% Else %>
    <td class="common_search_cell_header" width="20%">コード</td>
    <td class="common_search_cell_header" width="*">名称</td>
    <% End If %>
</tr>
<%
For xIdx = 0 To UBound(vDataListTbl, 2)
    xCode = vDataListTbl(0, xIdx)
    xName = vDataListTbl(1, xIdx)
    xValue = vDataListTbl(2, xIdx)
%>
<tr>
    <% If vblnMultipleFlg Then %>
    <td class="common_search_cell_field">
        <input type="checkbox" id="idCheck_<% = vSelectId & "_" & xCode %>" class="chk_<% = vSelectId %>" value="<% cwStr(xValue) %>"
         onclick="cfOnChangeCheckBox_HacchuBunruiGyotai_tmfk20_SearchMultiSelect<% = vSecond %>_Shiiresaki('<% = vSelectId %>', this.checked, this.value);"
         <% = cfCompareToChecked(InStr(xstrSelectedVal, "," & xValue & ",") <> 0, True) %> />
    </td>
    <td class="common_search_cell_field cell_right">
        <% cwStr(xCode) %>
    </td>
    <td class="common_search_cell_field cell_left">
        <% cwStr(xName) %>
    </td>
    <% Else %>
    <td class="common_search_cell_field cell_right">
        <span class="forLinkText" onclick="cfOnClickLink_HacchuBunruiGyotai_tmfk20_Search<% = vSecond %>_Shiiresaki('<% = vSelectId %>', '<% cwStr(xValue) %>');">
            <% cwStr(xCode) %>
        </span>
    </td>
    <td class="common_search_cell_field cell_left">
        <span class="forLinkText" onclick="cfOnClickLink_HacchuBunruiGyotai_tmfk20_Search<% = vSecond %>_Shiiresaki('<% = vSelectId %>', '<% cwStr(xValue) %>');">
            <% cwStr(xName) %>
        </span>
    </td>
    <% End If %>
</tr>
<% Next %>
<%
End Sub
%>
