<!-- kensakuLoad_meisai_html_smartp.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensakuLoad_meisai_html_smartp.asp
'*  機能概要    : 検索明細部のHTML出力処理(スマートフォン版)
'*  備考        : kensakuLoad_meisai.aspから呼ばれる
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 取扱終了分表示対応 by 吉村
'*              : Rev 16.3.28  大分類、中分類ヘッダ表示対応 by 末永
'*              : Rev 18.11.14 No.18_006 同一食材の棚卸入力同時更新(s-784) by 石川
'*              : Rev 19.11.19 No.19_035  ios12,android9対応(s-978) by 川浪
'*              : Rev 23.2.8   V2A9-398 棚卸関連機能の改修（先行着手分) by 村山
'************************************************************************


Sub asCreateHtml_MeisaiSearch_smartp()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_smartp()
'*  機能概要    : 検索処理結果HTMLを出力する(スマートフォン版)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 取扱終了分表示対応 by 吉村
'************************************************************************
    If apstrSourceId = "" Then
        '検索ボタン押下時
%>
<div class="clearfix">
    <table width="100%">
    <tr>
        <td>
            棚卸日：<% cwStr(cfFormatDateNengappi(apdateTanaoroshiDate) & "(" & WeekDayName(Weekday(apdateTanaoroshiDate), True) & ")") %>
        </td>
        <% If Not(apblnIsReadOnly) And (apobjZaikoCtl.blnUseValidateWarning Or apobjZaikoCtl.blnUseValidateError Or apblnExistsDiscontinued) Then %>
        <td>
            <img src="<% cwStr(G_CON_IMG_BTN_DESCRIPTION) %>" class="img_button img_right" alt="ボタン説明" title="ボタン説明"
             onclick="cfShowDescription(this, 'TGF200_FilterButton')" />
        </td>
        <% End If %>
    </tr>
    </table>
</div>
<%
    If Not(apblnIsReadOnly) And (apobjZaikoCtl.blnUseValidateWarning Or apobjZaikoCtl.blnUseValidateError Or apblnExistsDiscontinued) Then
        If (apobjZaikoCtl.blnUseValidateWarning Or apobjZaikoCtl.blnUseValidateError) And apblnExistsDiscontinued Then
%>
<table id="tblControlButtons" style="height: 42px; margin: 1px;">
<tr>
    <% If apobjZaikoCtl.blnUseValidateWarning Then %>
    <td>
        <img src="<% cwStr(G_CON_IMG_BTN_FILTER_BY_WARNING) %>" id="imgFilterByWarning_MeisaiSearch" class="img_button" alt="警告" title="警告"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td>：</td>
    <td width="60px">
        <span class="forMessage" id="idWarningCount"><% cwStr(apstrWarningCount) %></span>件
    </td>
    <% End If %>
    <% If apobjZaikoCtl.blnUseValidateError Then %>
    <td>
        <img src="<% cwStr(G_CON_IMG_BTN_FILTER_BY_ERROR) %>" id="imgFilterByError_MeisaiSearch" class="img_button" alt="エラー" title="エラー"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td>：</td>
    <td width="60px">
        <span class="forMessage" id="idErrorCount"><% cwStr(apstrErrorCount) %></span>件
    </td>
    <% End If %>
    <% If Not apobjZaikoCtl.blnUseValidateError Or Not apobjZaikoCtl.blnUseValidateError Then %>
    <td></td>
    <td></td>
    <% End If %>
</tr>
<tr>
    <td colspan="4">
        <img src="<% cwStr(G_CON_IMG_BTN_FILTER_BY_DISCON) %>" id="imgFilterByDiscon_MeisaiSearch" class="img_button left" alt="取扱終了分のみ表示" title="取扱終了分のみ表示"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td colspan="2">
        <img src="<% cwStr(G_CON_IMG_BTN_FILTER_BY_ALL) %>" id="imgFilterByAll_MeisaiSearch" class="img_button left" alt="全て" title="全て"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
</tr>
</table>
<%
        ElseIf (apobjZaikoCtl.blnUseValidateWarning Or apobjZaikoCtl.blnUseValidateError) And apblnExistsDiscontinued Then
%>
<table id="tblControlButtons" style="height: 42px; margin: 1px;">
<tr>
    <% If apobjZaikoCtl.blnUseValidateWarning Then %>
    <td>
        <img src="<% cwStr(G_CON_IMG_BTN_FILTER_BY_WARNING) %>" id="imgFilterByWarning_MeisaiSearch" class="img_button" alt="警告" title="警告"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td>：</td>
    <td width="60px">
        <span class="forMessage" id="idWarningCount"><% cwStr(apstrWarningCount) %></span>件
    </td>
    <% End If %>
    <% If apobjZaikoCtl.blnUseValidateError Then %>
    <td>
        <img src="<% cwStr(G_CON_IMG_BTN_FILTER_BY_ERROR) %>" id="imgFilterByError_MeisaiSearch" class="img_button" alt="エラー" title="エラー"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td>：</td>
    <td width="60px">
        <span class="forMessage" id="idErrorCount"><% cwStr(apstrErrorCount) %></span>件
    </td>
    <% End If %>
    <td rowspan="2">
        <img src="<% cwStr(G_CON_IMG_BTN_FILTER_BY_ALL) %>" id="imgFilterByAll_MeisaiSearch" class="img_button left" alt="全て" title="全て"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
</tr>
<tr>
    <td colspan="3">
        <img src="<% cwStr(G_CON_IMG_BTN_FILTER_BY_DISCON) %>" id="imgFilterByDiscon_MeisaiSearch" class="img_button left" alt="取扱終了分のみ表示" title="取扱終了分のみ表示"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
</tr>
</table>
<%
        Else
%>
<table id="tblControlButtons" style="height: 42px; margin: 1px;">
<tr>
    <% If apobjZaikoCtl.blnUseValidateWarning Then %>
    <td>
        <img src="<% cwStr(G_CON_IMG_BTN_FILTER_BY_WARNING) %>" id="imgFilterByWarning_MeisaiSearch" class="img_button" alt="警告" title="警告"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td>：</td>
    <td width="60px">
        <span class="forMessage" id="idWarningCount"><% cwStr(apstrWarningCount) %></span>件
    </td>
    <% End If %>
    <% If apobjZaikoCtl.blnUseValidateError Then %>
    <td>
        <img src="<% cwStr(G_CON_IMG_BTN_FILTER_BY_ERROR) %>" id="imgFilterByError_MeisaiSearch" class="img_button" alt="エラー" title="エラー"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td>：</td>
    <td width="60px">
        <span class="forMessage" id="idErrorCount"><% cwStr(apstrErrorCount) %></span>件
    </td>
    <% End If %>
    <% If apblnExistsDiscontinued Then %>
    <td>
        <img src="<% cwStr(G_CON_IMG_BTN_FILTER_BY_DISCON) %>" id="imgFilterByDiscon_MeisaiSearch" class="img_button" alt="取扱終了分のみ表示" title="取扱終了分のみ表示"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <% End If %>
    <td>
        <img src="<% cwStr(G_CON_IMG_BTN_FILTER_BY_ALL) %>" id="imgFilterByAll_MeisaiSearch" class="img_button" alt="全て" title="全て"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
</tr>
</table>
<%
        End If
    End If
%>
<div id="divResult_MeisaiSearch">
<% Call asCreateHtml_MeisaiSearch_Result_smartp() %>
</div>
<input type="hidden" id="hidKigyo"              value="<% cwStr(aplngKigyo) %>" />
<input type="hidden" id="hidTenpoCd"            value="<% cwStr(apintTenpoCd) %>" />
<input type="hidden" id="hidSortOrder"          value="<% cwStr(apintSortOrder) %>" />
<input type="hidden" id="hidHacchuBunrui"       value="<% cwStr(aplngHacchuBunrui) %>" />
<input type="hidden" id="strTanaoroshiGatsudo"  value="<% cwStr(apstrTanaoroshiGatsudo) %>" />
<input type="hidden" id="hidShowOnlyZaikoPositive"  value="<% cwStr(cfIIf(apblnShowOnlyZaikoPositive, 1, 0)) %>" />
<input type="hidden" id="hidShowTanaSummaryInfo"    value="<% cwStr(cfIIf(apblnShowTanaSummaryInfo, 1, 0)) %>" />
<input type="hidden" id="hidShowSupportButton"      value="<% cwStr(cfIIf(apblnShowSupportButton, 1, 0)) %>" />
<%
    Else
        'ページ遷移時
        Call asCreateHtml_MeisaiSearch_Result_smartp()
    End If
End Sub

Sub asCreateHtml_MeisaiSearch_Result_smartp()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Result_smartp()
'*  機能概要    : 検索処理結果HTMLを出力する(検索条件部以外)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 18.11.14 No.18_006 同一食材の棚卸入力同時更新(s-784) by 石川
'*              : Rev 19.11.19 No.19_035  ios12,android9対応(s-978) by 川浪
'*              : Rev 23.2.8   V2A9-398 棚卸関連機能の改修（先行着手分) by 村山
'************************************************************************
    Dim xMaxPage            '総ページ数
    Dim xstrZenTanaoroshiDateText
    Dim xMinRowNumber
    Dim xMaxRowNumber
    Dim xIdx
    
    ' 総ページ数
    xMaxPage = (aplngDataCount + apintDisplayCount - 1) \ apintDisplayCount

    If apblnShowTanaSummaryInfo Then
        If IsDate(apdateZenTanaoroshiDate) Then
            xstrZenTanaoroshiDateText = cfFormatDateNengappi(apdateZenTanaoroshiDate) & "(" & WeekDayName(Weekday(apdateZenTanaoroshiDate), True) & ")"
        Else
            xstrZenTanaoroshiDateText = ""
        End If
%>
<div style="color: blue; margin: 5px 0px; width: 100%; font-size: 10pt">
    <div class="clearfix">
        <span class="right forLinkText" onclick="asShowDescription(this, 'TGF200_TanaKingakuTotal_smartphone')">
            <% cwStr(cfIIf(apblnIsEndDate, "前月末棚卸日", "前回棚卸日")) %>：<span id="idTextZenTanaDate_YMDW"><% cwStr(xstrZenTanaoroshiDateText) %></span>
        </span>
    </div>
    <div class="clearfix">
        <span class="right forLinkText" onclick="asShowDescription(this, 'TGF200_TanaKingakuTotal_smartphone')">
            <% cwStr(cfIIf(apblnIsEndDate, "前月末棚卸金額", "前回棚卸金額")) %>：<span id="idTextZenTanaKingaku"><% awFormatKingaku(apcurOutputZenTanaKingakuText) %></span>円
        </span>
    </div>
    <div class="clearfix">
        <span class="right forLinkText" onclick="asShowDescription(this, 'TGF200_TanaKingakuTotal_smartphone')">
            今回棚卸金額：<span id="idTextKonTanaKingaku"><% awFormatKingaku(apcurOutputKonTanaKingakuText) %></span>円
        </span>
    </div>
</div>
<%  End If %>
<div style="color: red; margin: 5px 0px; width: 100%; font-size: 10pt">
    <span class="right" style="margin-left: 50px;" >
        <b><% cwStr(apstrEditCautioin) %></b>
    </span>
</div>

<%
If aplngRecordCnt > 0 Then
    xMinRowNumber = aparrRecordTbl(0, 0)
    xMaxRowNumber = aparrRecordTbl(0, UBound(aparrRecordTbl, 2))
    For xIdx = 0 To UBound(aparrRecordTbl, 2)
        If apintSortOrder = P_CON_SORT_ORDER_DAI_CHU_BUNRUI Then
            Call asCreateHtml_MeisaiSearch_TableField_DaiChuBunruiHeader_smartp(xIdx)
        End If
        Call asCreateHtml_MeisaiSearch_TableField_smartp(xIdx)
    Next
Else
    xMinRowNumber = 0
    xMaxRowNumber = -1
End If
%>
<div style="width: 100%">
    <div style="margin: 5px; font-size: 10pt;"><span style="color:red;">*</span> ： 発注分類未設定の食材です。</div>
</div>
<input type="hidden" id="hidMeisaiSearchResult" value="0" />
<input type="hidden" id="strWorkCreateDate"     value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="lngRecordCnt"          value="<% cwStr(aplngRecordCnt) %>" />
<input type="hidden" id="hidCurrentPage"        value="<% cwStr(apintCurrentPage) %>" />
<input type="hidden" id="hidMaxPage"            value="<% cwStr(xMaxPage) %>" />
<input type="hidden" id="intMeisaiDisplayCount" value="<% cwStr(apintDisplayCount) %>" />
<input type="hidden" id="dateZenTanaoroshiDate" value="<% cwStr(apdateZenTanaoroshiDate) %>" />
<input type="hidden" id="curKonTanaKingakuExceptCurrent" value="<% cwStr(apcurKonTanaKingakuExceptCurrent) %>" />
<input type="hidden" id="hidMinRowNumber"       value="<% cwStr(xMinRowNumber) %>" />
<input type="hidden" id="hidMaxRowNumber"       value="<% cwStr(xMaxRowNumber) %>" />
<input type="hidden" id="blnExistsDiscontinued" value="<% cwStr(cfIIf(apblnExistsDiscontinued, 1, 0)) %>" />
<input type="hidden" id="strSourceId" />
<input type="hidden" id="strEditCautioin"     value="<% cwStr(apstrEditCautioin) %>" />
<%
End Sub

Sub asCreateHtml_MeisaiSearch_TableField_DaiChuBunruiHeader_smartp(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField_DaiChuBunruiHeader_smartp()
'*  機能概要    : 検索処理結果のテーブル明細HTML(大分類/中分類のﾍｯﾀﾞ部分)を出力する
'*  引数        : ByVal rIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.3.28  大分類、中分類ヘッダ表示対応 by 末永
'************************************************************************

    Const IDX_DAIBUNRUI_CODE        = 26
    Const IDX_DAIBUNRUI_NAME        = 27
    Const IDX_CHUBUNRUI_CODE        = 28
    Const IDX_CHUBUNRUI_NAME        = 29
    	

    If( vIdx = 0 )Then
    	'先頭行であれば、大分類・中分類のﾍｯﾀﾞを表示
        Call asCreateHtml_MeisaiSearch_TableField_DaiBunruiHeader_smartp(vIdx)
        Call asCreateHtml_MeisaiSearch_TableField_ChuBunruiHeader_smartp(vIdx)
	ElseIf( CStr(aparrRecordTbl(IDX_DAIBUNRUI_CODE,vIdx-1)) <> CStr(aparrRecordTbl(IDX_DAIBUNRUI_CODE,vIdx)) )Then
        Call asCreateHtml_MeisaiSearch_TableField_DaiBunruiHeader_smartp(vIdx)
        Call asCreateHtml_MeisaiSearch_TableField_ChuBunruiHeader_smartp(vIdx)
	ElseIf( CStr(aparrRecordTbl(IDX_CHUBUNRUI_CODE,vIdx-1)) <> CStr(aparrRecordTbl(IDX_CHUBUNRUI_CODE,vIdx)) )Then
		'前のレコードの中分類CD <> 現在のレコードの中分類CD → 中分類ﾍｯﾀﾞを表示
        Call asCreateHtml_MeisaiSearch_TableField_ChuBunruiHeader_smartp(vIdx)
	End If


End Sub

Sub asCreateHtml_MeisaiSearch_TableField_DaiBunruiHeader_smartp(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField_DaiBunruiHeader_smartp()
'*  機能概要    : 検索処理結果のテーブル明細HTML(大分類/中分類のﾍｯﾀﾞ部分)を出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.3.28  大分類、中分類ヘッダ表示対応 by 末永
'************************************************************************
    Const IDX_DAIBUNRUI_CODE        = 26
    Const IDX_DAIBUNRUI_NAME        = 27
    Dim xDaiBunruiCode
	xDaiBunruiCode = CStr(aparrRecordTbl(IDX_DAIBUNRUI_CODE,vIdx))
	If( xDaiBunruiCode = "0" )Then
		xDaiBunruiCode = ""
	End If
%>
	<table align="center" class="tbl_radius tbl_shadow tbl_border" width="100%">
        <tr>
	        <td class="cell_field cell_field_sum1 cell_left" style="padding-left:10px;height:26px;" nowrap >
	        大分類：<% cwStr(xDaiBunruiCode) %>　<% cwStr(cfNullToDefault(aparrRecordTbl(IDX_DAIBUNRUI_NAME,vIdx),"未設定")) %>
	        </td>
        <tr>
	</table>

<%

End Sub

Sub asCreateHtml_MeisaiSearch_TableField_ChuBunruiHeader_smartp(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField_ChuBunruiHeader_smartp()
'*  機能概要    : 検索処理結果のテーブル明細HTML(大分類/中分類のﾍｯﾀﾞ部分)を出力する
'*  引数        : ByVal rIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.3.28  大分類、中分類ヘッダ表示対応 by 末永
'************************************************************************
    Const IDX_CHUBUNRUI_CODE        = 28
    Const IDX_CHUBUNRUI_NAME        = 29
    Dim xChuBunruiCode
	xChuBunruiCode = CStr(aparrRecordTbl(IDX_CHUBUNRUI_CODE,vIdx))
	If( xChuBunruiCode = "0" )Then
		xChuBunruiCode = ""
	End If
%>
	<table align="center" class="tbl_radius tbl_shadow tbl_border" width="100%">
        <tr>
	        <td class="cell_field cell_field_sum1 cell_left" style="padding-left:10px;height:26px;" nowrap >
	        中分類：<% cwStr(xChuBunruiCode) %>　<% cwStr(cfNullToDefault(aparrRecordTbl(IDX_CHUBUNRUI_NAME,vIdx),"未設定")) %>
	        </td>
        <tr>
	</table>

<%

End Sub

Sub asCreateHtml_MeisaiSearch_TableField_smartp(ByRef rIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField_smartp()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByRef rIdx : インデックス(IN/OUT)
'*  備考        : 
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 取扱終了分表示対応 by 吉村
'*              : Rev 23.2.8   V2A9-398 棚卸関連機能の改修（先行着手分) by 村山
'************************************************************************
    Const IDX_ROW_NUMBER            = 0
    Const IDX_HACCHU_BUNRUI         = 2
    Const IDX_SHOKUZAI_CODE         = 3
    Const IDX_SHOKUZAI_NAME         = 4
    Const IDX_SHOKUZAI_KIKAKU       = 5
    Const IDX_ZEN_TANA_AMOUNT       = 6
    Const IDX_NYUKO_AMOUNT          = 7
    Const IDX_SHUKKO_AMOUNT         = 8
    Const IDX_RIRON_ZAIKO_AMOUNT    = 9
    Const IDX_TANI_NAME             = 10
    Const IDX_IS_WARNING            = 11
    Const IDX_IS_ERROR              = 12
    Const IDX_SHOKUZAI_KINGAKU      = 13
    Const IDX_ROW_NUMBER_2          = 14
    Const IDX_TANA_TANKA            = 15
    Const IDX_TANA_AMOUNT           = 16
    Const IDX_TANA_AMOUNT_OLD       = 17
    Const IDX_TANA_KINGAKU          = 18
    Const IDX_CONVERT_RATE          = 19
    Const IDX_TANA_TANI_NAME        = 20
    Const IDX_TANAOROSHI_DATE       = 21
    Const IDX_DISCONTINUED_DATE     = 22
    Const IDX_T_ZEN_TANA_AMOUNT     = 23
    Const IDX_T_NYUKO_AMOUNT        = 24
    Const IDX_T_SHUKKO_AMOUNT       = 25
    Const IDX_OUTPUT_TANA_TANKA     = 32
    Const IDX_OUTPUT_TANA_KINGAKU   = 33
    Dim xRowNumber
    Dim xRowNumber2
    Dim xRowSpan
    Dim xRow
    xRowNumber = CLng(aparrRecordTbl(IDX_ROW_NUMBER, rIdx))
    xRowSpan = 1
    Do While (rIdx + xRowSpan) <= UBound(aparrRecordTbl, 2)
        If CLng(aparrRecordTbl(IDX_ROW_NUMBER, rIdx + xRowSpan)) = xRowNumber Then
            xRowSpan = xRowSpan + 1
        Else
            Exit Do
        End If
    Loop
    xRowNumber2 = aparrRecordTbl(IDX_ROW_NUMBER_2, rIdx)
%>
<table class="tbl_radius tbl_shadow <% cwStr(cfIIf(CStr(aparrRecordTbl(IDX_DISCONTINUED_DATE, rIdx)) < CStr(aparrRecordTbl(IDX_TANAOROSHI_DATE, rIdx)), "tbl_discon", "tbl_meisai")) %>">
<tr>
    <td>
        <% If IsNull(aparrRecordTbl(IDX_HACCHU_BUNRUI, rIdx)) Then %>
        <span style="color:red">*</span>
        <% End If %>
        <button class="disabledSwitchBtn">
            <span class="clsTriangle">▼</span>
        </button>
        <% cwStr(aparrRecordTbl(IDX_SHOKUZAI_NAME, rIdx)) %>
        <% If aparrRecordTbl(IDX_SHOKUZAI_KIKAKU, rIdx) <> "" Then %>
        【<% cwStr(aparrRecordTbl(IDX_SHOKUZAI_KIKAKU, rIdx)) %>】
        <% End If %>
        　
        <%
        If Not(apblnIsReadOnly) And (apobjZaikoCtl.blnUseValidateWarning Or apobjZaikoCtl.blnUseValidateError) Then
            If apobjZaikoCtl.blnUseValidateWarning Then
        %>
        <span id="idIsWarning_<% cwStr(xRowNumber) %>" class="isWarning <% cwStr(cfIIf(CLng(aparrRecordTbl(IDX_IS_WARNING, rIdx)) = 1, "", "nodisp")) %>">Ｗ</span>
        <%
            End If
            If apobjZaikoCtl.blnUseValidateError Then
        %>
            <span id="idIsError_<% cwStr(xRowNumber) %>" class="isError <% cwStr(cfIIf(CLng(aparrRecordTbl(IDX_IS_ERROR, rIdx)) = 1, "", "nodisp")) %>">Ｅ</span>
        <%
            End If
        End If
        %>
        <table class="tblDetailInfo">
        <tr>
            <td>食材コード</td>
            <td>：</td>
            <td><% cwStr(aparrRecordTbl(IDX_SHOKUZAI_CODE, rIdx)) %></td>
        </tr>
        <%  If CStr(aparrRecordTbl(IDX_DISCONTINUED_DATE, rIdx)) < CStr(aparrRecordTbl(IDX_TANAOROSHI_DATE, rIdx)) Then %>
        <tr>
            <td>取扱終了日</td>
            <td>：</td>
            <td><% cwStr(aparrRecordTbl(IDX_DISCONTINUED_DATE, rIdx)) %></td>
        </tr>
        <%  End If %>
        <%  If apobjZaikoCtl.blnShowZenTanaAmount Then %>
        <tr>
            <td><% cwStr(cfIIf(apblnIsEndDate, "前月末棚卸数", "前回棚卸数")) %></td>
            <td>：</td>
            <td>
                <% If aparrRecordTbl(IDX_ZEN_TANA_AMOUNT, rIdx) <> "" Then %>
                <% awFormatAmount(aparrRecordTbl(IDX_ZEN_TANA_AMOUNT, rIdx)) %>
                <% cwStr(aparrRecordTbl(IDX_TANI_NAME, rIdx)) %>
                <% End If %>
            </td>
        </tr>
        <%  End If %>
        <%  If apobjZaikoCtl.blnShowNyukoAmount Then %>
        <tr>
            <td>入庫数</td>
            <td>：</td>
            <td>
                <% awFormatAmount(aparrRecordTbl(IDX_NYUKO_AMOUNT, rIdx)) %>
                <% cwStr(aparrRecordTbl(IDX_TANI_NAME, rIdx)) %>
            </td>
        </tr>
        <%  End If %>
        <%  If apobjZaikoCtl.blnShowShukkoAmount Then %>
        <tr>
            <td>出庫数</td>
            <td>：</td>
            <td>
                <% awFormatAmount(aparrRecordTbl(IDX_SHUKKO_AMOUNT, rIdx)) %>
                <% cwStr(aparrRecordTbl(IDX_TANI_NAME, rIdx)) %>
            </td>
        </tr>
        <%  End If %>
        <%  If apobjZaikoCtl.blnShowRironZaiko Then %>
        <tr>
            <td>理論在庫数</td>
            <td>：</td>
            <td>
                <% awFormatAmount(aparrRecordTbl(IDX_RIRON_ZAIKO_AMOUNT, rIdx)) %>
                <% cwStr(aparrRecordTbl(IDX_TANI_NAME, rIdx)) %>
            </td>
        </tr>
        <%  End If %>
        <tr>
            <td>金額</td>
            <td>：</td>
            <td>
                <span id="idTanaKingaku_<% cwStr(xRowNumber) %>"><% awFormatKingaku(aparrRecordTbl(IDX_SHOKUZAI_KINGAKU, rIdx)) %></span>
                <input type="hidden" id="curZenTanaAmount_<% cwStr(xRowNumber) %>" value="<% cwStr(aparrRecordTbl(IDX_T_ZEN_TANA_AMOUNT, rIdx)) %>" />
                <input type="hidden" id="curNyukoAmount_<% cwStr(xRowNumber) %>" value="<% cwStr(aparrRecordTbl(IDX_T_NYUKO_AMOUNT, rIdx)) %>" />
                <input type="hidden" id="curShukkoAmount_<% cwStr(xRowNumber) %>" value="<% cwStr(aparrRecordTbl(IDX_T_SHUKKO_AMOUNT, rIdx)) %>" />
                <input type="hidden" id="hidMaxRowNumber2_<% cwStr(xRowNumber) %>" value="<% cwStr(xRowSpan) %>" />
            </td>
        </tr>
        </table>
    </td>
</tr>
</table>
<div class="clearfix">
    <table class="right">
<%
    For xRow = 1 To xRowSpan
        xRowNumber2 = aparrRecordTbl(IDX_ROW_NUMBER_2, rIdx + xRow - 1)
%>
    <tr>
        <td>
            <% If apblnIsReadOnly Then %>
            <% awFormatAmount(aparrRecordTbl(IDX_TANA_AMOUNT, rIdx + xRow - 1)) %>
            <% Else %>
            <div class="clearfix">
                <div id="lblTanaAmount_<% cwStr(xRowNumber) %>_<% cwStr(xRowNumber2) %>" class="numberArea" style="float:left; width:98px"><% cwStr(aparrRecordTbl(IDX_TANA_AMOUNT, rIdx + xRow - 1)) %></div>
            </div>
            <% End If %>
            <input type="hidden" id="txtTanaAmount_<% cwStr(xRowNumber) %>_<% cwStr(xRowNumber2) %>" value="<% cwStr(aparrRecordTbl(IDX_TANA_AMOUNT, rIdx + xRow - 1)) %>" />
            <input type="hidden" id="hidTanaAmount_<% cwStr(xRowNumber) %>_<% cwStr(xRowNumber2) %>" value="<% cwStr(aparrRecordTbl(IDX_TANA_AMOUNT, rIdx + xRow - 1)) %>" />
            <input type="hidden" id="hidTanaAmountOld_<% cwStr(xRowNumber) %>_<% cwStr(xRowNumber2) %>" value="<% cwStr(aparrRecordTbl(IDX_TANA_AMOUNT_OLD, rIdx + xRow - 1)) %>" />
        </td>
        <td>
            <% cwStr(aparrRecordTbl(IDX_TANA_TANI_NAME, rIdx + xRow - 1)) %>
        </td>
        <td>
            ［評価単価］<% awFormatTanka(aparrRecordTbl(IDX_OUTPUT_TANA_TANKA, rIdx + xRow - 1)) %>
            <input type="hidden" id="curConvertRate_<% cwStr(xRowNumber) %>_<% cwStr(xRowNumber2) %>" value="<% cwStr(aparrRecordTbl(IDX_CONVERT_RATE, rIdx + xRow - 1)) %>" />
            <input type="hidden" id="curTanaTanka_<% cwStr(xRowNumber) %>_<% cwStr(xRowNumber2) %>" value="<% cwStr(aparrRecordTbl(IDX_OUTPUT_TANA_TANKA, rIdx + xRow - 1)) %>" />
            <input type="hidden" id="curTanaKingaku_<% cwStr(xRowNumber) %>_<% cwStr(xRowNumber2) %>" value="<% cwStr(aparrRecordTbl(IDX_OUTPUT_TANA_KINGAKU, rIdx + xRow - 1)) %>" />
        </td>
    </tr>
    <% If apblnShowSupportButton Then %>
    <tr>
        <td colspan="3">
            <input type="button" id="btnPlusAmount_<% cwStr(xRowNumber) %>_<% cwStr(xRowNumber2) %>" class="btnPlus" value="＋" />
            <input type="button" id="btnMinusAmount_<% cwStr(xRowNumber) %>_<% cwStr(xRowNumber2) %>" class="btnMinus" value="－" />
        </td>
    </tr>
    <% End If %>
<%
    Next
%>
    </table>
</div>
<%
    rIdx = rIdx + xRowSpan - 1
End Sub
%>
