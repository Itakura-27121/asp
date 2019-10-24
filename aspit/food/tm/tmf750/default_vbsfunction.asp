<!-- default_vbsfunction.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_vbsfunction.asp
'*  機能概要    : プログラム固有の画面共通関数VBScript
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************

Function afGetMessage(ByVal vErrorCode)
'************************************************************************
'*  関数名      : Function afGetMessage
'*  機能概要    : エラーメッセージを取得
'*  引数        : ByVal vErrorCode : エラーコード(IN)
'*  戻り値      : エラーメッセージ
'*  備考        :
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************
    Dim xMessage
    
    Select Case vErrorCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        xMessage = ""
    Case 101
        xMessage = Replace(MSG_INF005, "{0}", "企業")
    Case 102
        xMessage = Replace(MSG_INF005, "{0}", "店舗")
    Case Else
        xMessage = MSG_ERR001
    End Select
    
    afGetMessage = xMessage
    
End Function

Sub asCreateHtml_Common_Message()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Common_Message() 
'*  機能概要    : メッセージ表示用のHTMLを生成する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************
%>
<div id="idCommonMessageBlock" class="nodisp messageBlock" style="margin-top:20px; margin-bottom:20px;">
    <div class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center;"></div>
</div>
<%
End Sub

Function afGetHaikiRiyuuMaster()
'************************************************************************
'*  関数名      : Function afGetHaikiRiyuuMaster
'*  機能概要    : M_廃棄理由を取得する
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afGetHaikiRiyuuMaster = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [M_廃棄理由].[廃棄区分]"
    xSql = xSql & ",[M_廃棄理由].[廃棄理由CD]"
    xSql = xSql & ",[M_廃棄理由].[廃棄理由名称]"
    xSql = xSql & ",[M_廃棄理由].[初期表示ﾌﾗｸﾞ]"
    xSql = xSql & " FROM [M_廃棄理由] WITH(NOLOCK)"
    xSql = xSql & " WHERE [M_廃棄理由].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                  '企業CD, numeric(8, 0)
    If aplngHaikiKubun <> P_CON_HAIKIKUBUN_ALL Then
        xSql = xSql & " AND [廃棄区分] = ?"
        Call xParameterList.AddNumeric(aplngHaikiKubun, 1, 0)                '廃棄区分, numeric(1, 0)
    End If 
    Select Case aplngHaikiRiyuuCodeMethod
    Case G_CON_SHITEI_METHOD_VALUE
        If apstrHaikiRiyuuCodeFrom <> "" Then
            xSql = xSql & " AND [廃棄理由CD] = ?"
            Call xParameterList.AddNumeric(apstrHaikiRiyuuCodeFrom, 2, 0)    '廃棄理由CD, numeric(2, 0)
        End If
    Case G_CON_SHITEI_METHOD_RANGE
        If apstrHaikiRiyuuCodeFrom <> "" Then
            xSql = xSql & " AND [廃棄理由CD] >= ?"
            Call xParameterList.AddNumeric(apstrHaikiRiyuuCodeFrom, 2, 0)    '廃棄理由CD, numeric(2, 0)
        End If
        If apstrHaikiRiyuuCodeTo <> "" Then
            xSql = xSql & " AND [廃棄理由CD] <= ?"
            Call xParameterList.AddNumeric(apstrHaikiRiyuuCodeTo, 2, 0)      '廃棄理由CD, numeric(2, 0)
        End If
    End Select
    If apstrHaikiRiyuuName <> "" Then
        xSql = xSql & " AND [廃棄理由名称] LIKE ?"
        Call xParameterList.AddVarchar("%" & apstrHaikiRiyuuName & "%", 32)  '廃棄理由名称, varchar(30)
    End If
    xSql = xSql & " ORDER BY [廃棄区分],[廃棄理由CD]"

    Set apMeisaiDBResult = cfSelectPageData(xSql, xParameterList, "afGetHaikiRiyuuMaster(default_vbsfunction.asp)", aplngPageHoukou, aplngDisplayCount, aplngRcdNumber)    
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
        apblnMasterExistFlag = True
    Case SQL_DATA_NONE
        apblnMasterExistFlag = False
    Case Else
        'SQL_NG
        If apMeisaiDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

    afGetHaikiRiyuuMaster = true
    
End Function

Function afGetSyokiHyojiHaikiRiyuuMaster()
'************************************************************************
'*  関数名      : Function afGetSyokiHyojiHaikiRiyuuMaster
'*  機能概要    : 廃棄理由区分ごとの初期表示データを取得
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    Const COL_HAIKIKUBUN = 0
    Const COL_HAIKIRIYUUNAME = 1
    
    afGetSyokiHyojiHaikiRiyuuMaster = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [M_廃棄理由].[廃棄区分]"
    xSql = xSql & ",[M_廃棄理由].[廃棄理由名称]"
    xSql = xSql & " FROM [M_廃棄理由] WITH(NOLOCK)"
    xSql = xSql & " WHERE [M_廃棄理由].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                  '企業CD, numeric(8, 0)
    xSql = xSql & "   AND [M_廃棄理由].[初期表示フラグ] = 1 "

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetSyokiHyojiHaikiRiyuuMaster(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        apstrSyokiHyojiMasterName(P_CON_HAIKIKUBUN_MENU)     = "（設定なし）"
        apstrSyokiHyojiMasterName(P_CON_HAIKIKUBUN_SYOKUZAI) = "（設定なし）"
        For xIdx = 0 To Ubound(xDBResult.RecordTbl, 2)
            If CLng(xDBResult.RecordTbl(COL_HAIKIKUBUN, xIdx)) = P_CON_HAIKIKUBUN_MENU Then
                apstrSyokiHyojiMasterName(P_CON_HAIKIKUBUN_MENU) = xDBResult.RecordTbl(COL_HAIKIRIYUUNAME, xIdx)
            End If
            If CLng(xDBResult.RecordTbl(COL_HAIKIKUBUN, xIdx)) = P_CON_HAIKIKUBUN_SYOKUZAI Then
                apstrSyokiHyojiMasterName(P_CON_HAIKIKUBUN_SYOKUZAI) = xDBResult.RecordTbl(COL_HAIKIRIYUUNAME, xIdx)
            End If
        Next
    Case SQL_DATA_NONE
        apstrSyokiHyojiMasterName(P_CON_HAIKIKUBUN_MENU)     = "（設定なし）"
        apstrSyokiHyojiMasterName(P_CON_HAIKIKUBUN_SYOKUZAI) = "（設定なし）"
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

    afGetSyokiHyojiHaikiRiyuuMaster = true
    
End Function

Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************

    Dim xMaxPage            '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xIdx
    
    ' 総ページ数
	xMaxPage = (CLng(apMeisaiDBResult.RecordCnt) + CLng(aplngDisplayCount) - 1) \ CLng(aplngDisplayCount)
    xVisibleBtnPrev = "hidden"
    xVisibleBtnNext = "hidden"
    If aplngCurrentPage > 1 Then
        xVisibleBtnPrev = "visible"
    End If
    If apMeisaiDBResult.RecordCnt > 0 And aplngCurrentPage < xMaxPage Then
        xVisibleBtnNext = "visible"
    End If
%>
<form id="frmMeisai" name="frmMeisai">
<table id="tblPageButtons">
<tr>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV2) %>" id="imgPagePrev2_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="先頭ページに戻る" title="先頭ページに戻る"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV) %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="前ページに戻る" title="前ページに戻る"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="140px" class="cell_right">
        <select id="lngCurrentPage" class="selNum4" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this);">
        <% If apMeisaiDBResult.RecordCnt > 0 Then %>
        <%  For xIdx = 1 To xMaxPage %>
            <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(xIdx, aplngCurrentPage)) %>><% cwStr(xIdx) %></option>
        <%  Next %>
        <% Else %>
            <option value="0" selected>0</option>
        <% End If %>
        </select>
        /<% cwStr(xMaxPage) %>ページ
    </td>
    <td width="60px" class="cell_left">
        （<% cwStr(apMeisaiDBResult.RecordCnt) %>件）
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT) %>" id="imgPageNext_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="次ページに進む" title="次ページに進む"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT2) %>" id="imgPageNext2_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="最終ページに進む" title="最終ページに進む"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="140px" class="cell_right" style="padding-right: 10px">
        表示件数
        <select id="lngMeisaiDisplayCount" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this);">
        <% For xIdx = 0 To UBound(aparrMaxCount) %>
            <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
        <% Next %>
        </select>
        件
    </td>
</tr>
</table>
<table class="tbl_radius tbl_shadow tbl_border">
<%
Call asCreateHtml_MeisaiSearch_TableHeader()

For xIdx = 0 To UBound(apMeisaiDBResult.RecordTbl, 2)
    Call asCreateHtml_MeisaiSearch_TableField(xIdx)
Next
%>
</table>
<input type="hidden" id="hidMeisaiSearchResult" value="0" />
<input type="hidden" id="hidCurrentPage"        value="<% cwStr(aplngCurrentPage) %>" />
<input type="hidden" id="hidMaxPage"            value="<% cwStr(xMaxPage) %>" />
<input type="hidden" id="lngRecordCnt"          value="<% cwStr(apMeisaiDBResult.RecordCnt) %>" />
<input type="hidden" id="lngPageHoukou"         value="<% cwStr(aplngPageHoukou) %>" />
<input type="hidden" id="lngRcdNumber"          value="<% cwStr(apMeisaiDBResult.RecordNumber) %>" />

<input type="hidden" id="hidlngHaikiKubun"            value="<% cwStr(aplngHaikiKubun) %>" />
<input type="hidden" id="hidstrHaikiRiyuuCodeFrom"    value="<% cwStr(apstrHaikiRiyuuCodeFrom) %>" />
<input type="hidden" id="hidstrHaikiRiyuuCodeTo"      value="<% cwStr(apstrHaikiRiyuuCodeTo) %>" />
<input type="hidden" id="hidlngHaikiRiyuuCodeMethod"  value="<% cwStr(aplngHaikiRiyuuCodeMethod) %>" />
<input type="hidden" id="hidstrHaikiRiyuuName"        value="<% cwStr(apstrHaikiRiyuuName) %>" />

<input type="hidden" id="strSourceId" />
</form>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************
%>
<tr>
    <td class="cell_header cell_center" width="100px" nowrap>廃棄理由コード</td>
    <td class="cell_header cell_center" width="300px" nowrap>廃棄理由名称</td>
    <td class="cell_header cell_center" width="100px" nowrap>
        <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TMF750_SyokiHyojiSettei')">
        初期表示設定
        </span>
    </td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************
    Const IDX_HAIKIRIYUU_KUBUN = 0
    Const IDX_HAIKIRIYUU_CODE  = 1
    Const IDX_HAIKIRIYUU_NAME  = 2
    Const IDX_SYOKIHYOJI_FLAG  = 3

    Dim xstrSyokiHyoji_Name
    Dim xBlnTitle
    Dim xTitleName

    If CLng(apMeisaiDBResult.RecordTbl(IDX_SYOKIHYOJI_FLAG, vIdx)) = 0 Then
        xstrSyokiHyoji_Name = ""
    Else
        xstrSyokiHyoji_Name = "初期表示"
    End If

    xBlnTitle = false
    If vIdx = 0 Then
        xBlnTitle = True
    Else
        If CLng(apMeisaiDBResult.RecordTbl(IDX_HAIKIRIYUU_KUBUN, vIdx)) <> CLng(apMeisaiDBResult.RecordTbl(IDX_HAIKIRIYUU_KUBUN, vIdx-1)) Then
            xBlnTitle = True
        End If
    End If 

    '見出し出力
    If xBlnTitle = True Then
        If CLng(apMeisaiDBResult.RecordTbl(IDX_HAIKIRIYUU_KUBUN, vIdx)) = 0 Then
            xTitleName = "メニュー"
        Else
            xTitleName = "食材"
        End If
%>
        <tr>
            <td class="cell_field cell_left sub_cell_header3" nowrap colspan="3">
                <% cwStr(xTitleName) %>
            </td>
        </tr>
<%
    End If
%>
<tr>
    <td class="cell_field cell_right" nowrap>
        <span class="forLinkText" onclick="asOpenPopupUpdateLayer('<% cwStr(apMeisaiDBResult.RecordTbl(IDX_HAIKIRIYUU_KUBUN, vIdx)) %>','<% cwStr(apMeisaiDBResult.RecordTbl(IDX_HAIKIRIYUU_CODE, vIdx)) %>','<% cwStr(apMeisaiDBResult.RecordTbl(IDX_SYOKIHYOJI_FLAG, vIdx)) %>');">
            <% cwStr(apMeisaiDBResult.RecordTbl(IDX_HAIKIRIYUU_CODE, vIdx)) %>
        </span>
    </td>

    <td class="cell_field cell_left" nowrap>
        <span class="forLinkText" onclick="asOpenPopupUpdateLayer('<% cwStr(apMeisaiDBResult.RecordTbl(IDX_HAIKIRIYUU_KUBUN, vIdx)) %>','<% cwStr(apMeisaiDBResult.RecordTbl(IDX_HAIKIRIYUU_CODE, vIdx)) %>','<% cwStr(apMeisaiDBResult.RecordTbl(IDX_SYOKIHYOJI_FLAG, vIdx)) %>');">
            <% cwStr(apMeisaiDBResult.RecordTbl(IDX_HAIKIRIYUU_NAME, vIdx)) %>
        </span>
    </td>
    <td class="cell_field cell_center" nowrap>
        <% cwStr(xstrSyokiHyoji_Name) %>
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
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<form id="frmMeisai" name="frmMeisai">
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<input type="hidden" id="hidlngHaikiKubun"            value="<% cwStr(aplngHaikiKubun) %>" />
<input type="hidden" id="hidstrHaikiRiyuuCodeFrom"    value="<% cwStr(apstrHaikiRiyuuCodeFrom) %>" />
<input type="hidden" id="hidstrHaikiRiyuuCodeTo"      value="<% cwStr(apstrHaikiRiyuuCodeTo) %>" />
<input type="hidden" id="hidlngHaikiRiyuuCodeMethod"  value="<% cwStr(aplngHaikiRiyuuCodeMethod) %>" />
<input type="hidden" id="hidstrHaikiRiyuuName"        value="<% cwStr(apstrHaikiRiyuuName) %>" />
</form>
<%  
End Sub

Sub asCreateHtml_KensakuRegistLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_KensakuRegistLayer()
'*  機能概要    : 廃棄理由設定レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************

If aplngRegistMode = P_CON_REGIST_MODE_INIT Then
%>
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
    <div class="divTitleBox1 divTitleBox1_ta cell_left">
        <div class="divTitleBox2 divTitleBox2_ta cell_left">
            <div class="divTitleBox3">廃棄理由設定</div>
        </div>
    </div>
<%
End If

Dim xHaikiRiyuuKubunName

    If aplngHaikiKubun_Regist = P_CON_HAIKIKUBUN_MENU Then
        xHaikiRiyuuKubunName = "メニュー"
    Else
        xHaikiRiyuuKubunName = "食材"
    End If
%>
    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_Regist" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 20px 20px;">
        <div id="spanMessage_Regist" class="forMessage" style="width:100%;text-align:center;"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divMain_Regist" style="margin-top: 10px;">
    <form id="frmRegist" name="frmRegist">
        <div style="width: 100%">
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_RESET) %>" name="imgReset_Regist" class="img_button right" style="margin: 10px 0px 10px 10px;"
             alt="入力リセット" title="入力リセット" />
        </div>
        <table width="100%" class="tbl_radius tbl_shadow tbl_border">
        <tr>
            <td class="cell_header cell_left" width="140px">
                廃棄区分
            </td>
            <td class="cell_field cell_left" nowrap>
                <span id="lngHaikiKubun_Regist">
                <label for="lngHaikiKubun_Regist_<% cwStr(P_CON_HAIKIKUBUN_MENU) %>">
                    <input type="radio" name="lngHaikiKubun_Regist" id="lngHaikiKubun_Regist_<% cwStr(P_CON_HAIKIKUBUN_MENU) %>" value="<% cwStr(P_CON_HAIKIKUBUN_MENU) %>"
                     onchange="asChangeHaikiRiyuuKubun()"
                    <% cwStr(cfCompareToChecked(aplngHaikiKubun_Regist, P_CON_HAIKIKUBUN_MENU)) %>
                     />メニュー
                </label>
                <label for="lngHaikiKubun_Regist_<% cwStr(P_CON_HAIKIKUBUN_SYOKUZAI) %>">
                    <input type="radio" name="lngHaikiKubun_Regist" id="lngHaikiKubun_Regist_<% cwStr(P_CON_HAIKIKUBUN_SYOKUZAI) %>" value="<% cwStr(P_CON_HAIKIKUBUN_SYOKUZAI) %>"
                     onchange="asChangeHaikiRiyuuKubun()"
                    <% cwStr(cfCompareToChecked(aplngHaikiKubun_Regist, P_CON_HAIKIKUBUN_SYOKUZAI)) %>
                     />食材
                </label>
                </span>
                <Div id="lblHaikiKubun_Regist">
                    <% cwStr(xHaikiRiyuuKubunName) %>
                </Div>
            </td>
        </tr>
        <tr>
            <td class="cell_header cell_left">
                廃棄理由コード
            </td>
            <td class="cell_field cell_left" nowrap>
                <input type="text" id="strHaikiRiyuuCode_Regist" class="txtAlphabet txtNum8" maxlength="2"
                 value="<% cwStr(apstrHaikiRiyuuCode_Regist) %>" />
                <img src="<% cwStr(G_CON_IMG_ICON_REQUIRED) %>" id="imgRequired_HaikiRiyuuCode_Regist" name="imgRequired_HaikiRiyuuCode_Regist" class="img_button" style="margin-left:5px;vertical-align:middle;" />
                <Div id="lblHaikiRiyuuCode_Regist">
                    <% cwStr(apstrHaikiRiyuuCode_Regist) %>
                </Div>
            </td>
        </tr>
        <tr>
            <td class="cell_header cell_left">
                廃棄理由名称
            </td>
            <td class="cell_field cell_left" nowrap>
                <input type="text" id="strHaikiRiyuuName_Regist" class="txtName" maxlength="30"
                 value="<% cwStr(apstrHaikiRiyuuName_Regist) %>" />
                <img src="<% cwStr(G_CON_IMG_ICON_REQUIRED) %>" class="img_button " style="margin-left:5px;vertical-align:middle;"/>
            </td>
        </tr>
        <tr>
            <td class="cell_header cell_left">
                初期表示設定
            </td>
            <td class="cell_field cell_left" nowrap>
                <label for="lngSyokihyojiFlag_Regist">
                    <input type="checkbox" id="lngSyokihyojiFlag_Regist" name="lngSyokihyojiFlag_Regist" 
                    <% cwStr(cfIIf(aplngSyokiHyojiFlag_Regist = 1, "checked", "")) %>
                     value="1" />
                    廃棄入力時、初期表示する
                </label>
            </td>
        </tr>
        <tr>
            <td class="cell_header cell_left">
                現在の初期表示設定
            </td>
            <td class="cell_field cell_left" nowrap>
                <div id="idSyokiHyojiSettei_<% cwStr(P_CON_HAIKIKUBUN_MENU) %>">
                    <% cwStr(apstrSyokiHyojiMasterName(P_CON_HAIKIKUBUN_MENU)) %>
                </div>
                <div id="idSyokiHyojiSettei_<% cwStr(P_CON_HAIKIKUBUN_SYOKUZAI) %>">
                    <% cwStr(apstrSyokiHyojiMasterName(P_CON_HAIKIKUBUN_SYOKUZAI)) %>
                </div>
            </td>
        </tr>
        </table>
        <div style="width: 100%">
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_COPYINSERT) %>" name="imgCopy_Regist" class="img_button left" style="margin: 10px 10px 0px 0px;"
             alt="複写" title="複写" />
        </div>
        <div class="forMessage left" style="margin: 20px 10px 10px 20px;">
            （注意）<br>
            現在の初期表示設定がある場合に初期表示の設定を<br>
            登録すると、初期表示設定が上書かれます。
        </div>
        <div style="width: 100%">
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_UPDATE) %>" name="imgUpdate_Regist" class="img_button right" style="margin: 10px 10px 0px 0px;"
             alt="更新" title="更新" />
        </div>
        <div style="width: 100%">
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_DELETE) %>" name="imgDelete_Regist" class="img_button right" style="margin: 10px 10px 0px 0px;"
             alt="削除" title="削除" />
        </div>
        <div style="width: 100%">
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_INSERT) %>" name="imgInsert_Regist" class="img_button right" style="margin: 10px 10px 0px 0px;"
             alt="登録" title="登録" />
        </div>
        <input type="hidden" id="hidRegistLayerResult" value="0" />
        <input type="hidden" id="lngDisplayCount_RegistLayer"          value="<% cwStr(aplngDisplayCount) %>" />
        <input type="hidden" id="lngCurrentPage_RegistLayer"           value="<% cwStr(aplngCurrentPage) %>" />
        <input type="hidden" id="lngHaikiKubun_RegistLayer"            value="<% cwStr(aplngHaikiKubun) %>" />
        <input type="hidden" id="strHaikiRiyuuCodeFrom_RegistLayer"    value="<% cwStr(apstrHaikiRiyuuCodeFrom) %>" />
        <input type="hidden" id="strHaikiRiyuuCodeTo_RegistLayer"      value="<% cwStr(apstrHaikiRiyuuCodeTo) %>" />
        <input type="hidden" id="lngHaikiRiyuuCodeMethod_RegistLayer"  value="<% cwStr(aplngHaikiRiyuuCodeMethod) %>" />
        <input type="hidden" id="strHaikiRiyuuName_RegistLayer"        value="<% cwStr(apstrHaikiRiyuuName) %>" />
        <input type="hidden" id="lngRegistMode"                        value="<% cwStr(aplngRegistMode) %>" />
        <input type="hidden" id="strSourceId_RegistLayer" />
    </form>
    </div>
    <div id="divMeisai_Regist" >
    </div>

<%
End Sub

Sub asCreateHtml_KensakuRegistLayer_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_KensakuRegistLayer_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidRegistLayerResult" value="<% cwStr(aplngResultCode) %>" />
<input type="hidden" id="hidRegistLayerResultMessage" value="<% cwStr(aplngResultMessage) %>" />
<%  
End Sub

Function afExistsHaikiRiyuuMaster()
'************************************************************************
'*  関数名      : Function afExistsHaikiRiyuuMaster
'*  機能概要    : M_廃棄理由存在チェック
'*  引数        : 無し
'*  戻り値      : DBResultオブジェクト
'*  備考        :
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [M_廃棄理由].[廃棄理由名称]"
    xSql = xSql & ",[M_廃棄理由].[初期表示ﾌﾗｸﾞ]"
    xSql = xSql & " FROM [M_廃棄理由] WITH(NOLOCK)"
    xSql = xSql & " WHERE [M_廃棄理由].[企業CD]     = ?"
    xSql = xSql & "   AND [M_廃棄理由].[廃棄区分]   = ?"
    xSql = xSql & "   AND [M_廃棄理由].[廃棄理由CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                  '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngHaikiKubun_Regist, 1, 0)             '廃棄区分, numeric(1, 0)
    Call xParameterList.AddNumeric(apstrHaikiRiyuuCode_Regist, 2, 0)         '廃棄理由CD, numeric(2, 0)
    
    Set afExistsHaikiRiyuuMaster = cfIsExistData(xSql, xParameterList, "afExistsHaikiRiyuuMaster(default_vbsfunction.asp)")
    Set xParameterList = Nothing
    
End Function
%>
