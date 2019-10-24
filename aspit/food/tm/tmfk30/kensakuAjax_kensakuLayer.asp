<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfk30/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_kensakuLayer.asp
'*  機能概要    : 検索レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    agstrLogName                = apRequestDataMap.GetStr("strLogName")
    apintDisplayCount           = apRequestDataMap.GetLng("intDisplayCount_kensaku", 10)
    aplngCurrentPage            = apRequestDataMap.GetLng("hidCurrentPage_kensaku", 1)
    aplngOrderBy                = apRequestDataMap.GetLng("lngOrderBy", P_CON_ORDERBY_GYOTAICODE)
    apstrTenpoCodeFrom          = apRequestDataMap.GetStr("strTenpoCodeFrom")
    apstrTenpoCodeTo            = apRequestDataMap.GetStr("strTenpoCodeTo")
    aplngTenpoCodeMethod        = apRequestDataMap.GetLng("lngTenpoCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
    apstrTenpoName              = apRequestDataMap.GetStr("strTenpoName")
    aplngTenpoNameMethod        = apRequestDataMap.GetLng("lngTenpoNameShiteiMethod", G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH)
    aplngSetteiUmu              = apRequestDataMap.GetLng("lngSetteiUmu", P_CON_SETTEI_ALL)
    apstrKitenDay               = apRequestDataMap.GetStr("hidKitenDay")
    aplngRcdNumber              = apRequestDataMap.GetLng("lngRcdNumber_kensaku", 0)
    apintPageHoukou             = apRequestDataMap.GetLng("intPageHoukou_kensaku", 0)

    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        'メイン処理呼び出し
        Call asAjaxMain()
        
        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_kensaku()
    Else
        Call asCreateHtml_kensaku_Error()
    End If
    Set apRequestDataMap = Nothing
    
Function asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    
    Dim xSql
    Dim xParameterList
       
    asAjaxMain = False   

    Set xParameterList = New ParameterList    

    'SQL文(件数取得)
    xSql = ""
    '企業基本設定
    If aplngSetteiUmu <> P_CON_SETTEI_MISETTEI Then
        xSql = xSql & " SELECT 0 AS 業態CD"
        xSql = xSql & " ,0 AS 店舗CD"
        xSql = xSql & " ,'企業基本設定' AS 名称"
        xSql = xSql & " ,1 AS 設定フラグ"
        xSql = xSql & " ,0 AS 業態CD_表示順用"
    End If
    '業態設定
    If aplngOrderBy = P_CON_ORDERBY_GYOTAICODE Then
        If xSql <> "" Then
            xSql = xSql & " UNION ALL"
        End If
        xSql = xSql & " SELECT distinct M_店舗.業態CD"
        xSql = xSql & " ,0 AS 店舗CD"
        xSql = xSql & " ,業態名称 AS 名称"
        xSql = xSql & " ,CASE WHEN M_生産時間帯.企業CD IS NULL THEN 0 ELSE 1 END AS 設定フラグ"
        xSql = xSql & " ,M_店舗.業態CD AS 業態CD_表示順用"
        xSql = xSql & " FROM M_業態"
        xSql = xSql & " INNER JOIN M_店舗"
        xSql = xSql & "   ON  M_業態.企業CD=M_店舗.企業CD"
        xSql = xSql & "   AND M_業態.業態CD=M_店舗.業態CD"
        xSql = xSql & " LEFT JOIN [M_店舗詳細]"
        xSql = xSql & "   ON  [M_店舗].[企業CD] = [M_店舗詳細].[企業CD]"
        xSql = xSql & "   AND [M_店舗].[店舗CD] = [M_店舗詳細].[店舗CD] "
        xSql = xSql & " LEFT JOIN [M_企業修正]"
        xSql = xSql & "   ON  [M_店舗].[企業CD] = [M_企業修正].[企業CD]"
        xSql = xSql & " LEFT JOIN M_生産時間帯"
        xSql = xSql & "   ON  M_業態.企業CD=M_生産時間帯.企業CD"
        xSql = xSql & "   AND M_業態.業態CD=M_生産時間帯.業態CD"
        xSql = xSql & "   AND M_生産時間帯.店舗CD=0"
        xSql = xSql & " WHERE M_業態.企業CD=?"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                          '企業CD, numeric(8, 0)
        xSql = xSql & " AND CASE"
        xSql = xSql & " 	WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99'" 
        xSql = xSql & " 	THEN CONVERT(VARCHAR,DATEADD(MONTH, M_企業修正.終了店舗表示期間, M_店舗詳細.aspitデータ終了日付),111) "
        xSql = xSql & " 	ELSE '9999/99/99' "
        xSql = xSql & " 	END > ?"
        Call xParameterList.AddVarchar(apstrKitenDay, 10)                                '基点日, varchar(10)"
        '店舗コード指定時
        Select Case aplngTenpoCodeMethod
        Case G_CON_SHITEI_METHOD_VALUE
            If apstrTenpoCodeFrom <> "" Then
                xSql = xSql & " AND M_店舗.店舗CD = ?"
                Call xParameterList.AddNumeric(apstrTenpoCodeFrom, 8, 0)                 '店舗CD, varchar(13)
            End If
        Case G_CON_SHITEI_METHOD_RANGE
            If apstrTenpoCodeFrom <> "" Then
                xSql = xSql & " AND M_店舗.店舗CD >= ?"
                Call xParameterList.AddNumeric(apstrTenpoCodeFrom, 8, 0)                 '店舗CD, varchar(13)
            End If
            If apstrTenpoCodeTo <> "" Then
                xSql = xSql & " AND M_店舗.店舗CD <= ?"
                Call xParameterList.AddNumeric(apstrTenpoCodeTo, 8, 0)                   '店舗CD, varchar(13)
            End If
        End Select
        '店舗名指定時
        If apstrTenpoName <> "" Then
            Select Case aplngTenpoNameMethod
            Case G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH
                xSql = xSql & " AND M_店舗.店舗名称 LIKE ?"
                Call xParameterList.AddVarchar("%" & apstrTenpoName & "%", 52)           '店舗名称, varchar(50)
            Case G_CON_NAME_SHITEI_METHOD_EXACT_MATCH
                xSql = xSql & " AND M_店舗.店舗名称 = ?"
                Call xParameterList.AddVarchar(apstrTenpoName, 50)                       '店舗名称, varchar(50)
            Case G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH
                xSql = xSql & " AND M_店舗.店舗名称 LIKE ?"
                Call xParameterList.AddVarchar("" & apstrTenpoName & "%", 51)            '店舗名称, varchar(50)
            Case G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH
                xSql = xSql & " AND M_店舗.店舗名称 LIKE ?"
                Call xParameterList.AddVarchar("%" & apstrTenpoName & "", 51)            '店舗名称, varchar(50)
            End Select
        End If
        SELECT CASE aplngSetteiUmu
        Case P_CON_SETTEI_ZUMI
            xSql = xSql & "  AND M_生産時間帯.企業CD IS NOT NULL"
        Case P_CON_SETTEI_MISETTEI
            xSql = xSql & "  AND M_生産時間帯.企業CD IS NULL"
        End Select
    End If

    '店舗設定
    If xSql <> "" Then
        xSql = xSql & " UNION ALL"
    End If
    xSql = xSql & " SELECT distinct 0 AS 業態CD"
    xSql = xSql & " ,M_店舗.店舗CD AS 店舗CD"
    xSql = xSql & " ,店舗名称 AS 名称"
    xSql = xSql & " ,CASE WHEN M_生産時間帯.企業CD IS NULL THEN 0 ELSE 1 END AS 設定フラグ"
    If aplngOrderBy = P_CON_ORDERBY_GYOTAICODE Then
        xSql = xSql & " ,M_店舗.業態CD AS 業態CD_表示順用"
    Else
        xSql = xSql & " ,0 AS 業態CD_表示順用"
    End If
    xSql = xSql & " FROM M_店舗"
    xSql = xSql & " LEFT JOIN [M_店舗詳細]"
    xSql = xSql & " ON  [M_店舗].[企業CD] = [M_店舗詳細].[企業CD]"
    xSql = xSql & " AND [M_店舗].[店舗CD] = [M_店舗詳細].[店舗CD] "
    xSql = xSql & " LEFT JOIN [M_企業修正]"
    xSql = xSql & " ON  [M_店舗].[企業CD] = [M_企業修正].[企業CD]"
    xSql = xSql & " LEFT JOIN M_生産時間帯"
    xSql = xSql & " ON  M_店舗.企業CD=M_生産時間帯.企業CD"
    xSql = xSql & " AND M_生産時間帯.業態CD=0"
    xSql = xSql & " AND M_店舗.店舗CD=M_生産時間帯.店舗CD"
    xSql = xSql & " WHERE M_店舗.企業CD=?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                          '企業CD, numeric(8, 0)
    xSql = xSql & " AND CASE"
    xSql = xSql & " 	WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99'" 
    xSql = xSql & " 	THEN CONVERT(VARCHAR,DATEADD(MONTH, M_企業修正.終了店舗表示期間, M_店舗詳細.aspitデータ終了日付),111) "
    xSql = xSql & " 	ELSE '9999/99/99' "
    xSql = xSql & " 	END > ?"
    Call xParameterList.AddVarchar(apstrKitenDay, 10)                                '基点日, varchar(10)"
    '店舗コード指定時
    Select Case aplngTenpoCodeMethod
    Case G_CON_SHITEI_METHOD_VALUE
        If apstrTenpoCodeFrom <> "" Then
            xSql = xSql & " AND M_店舗.店舗CD = ?"
            Call xParameterList.AddNumeric(apstrTenpoCodeFrom, 8, 0)                 '店舗CD, numeric(8, 0)
        End If
    Case G_CON_SHITEI_METHOD_RANGE
        If apstrTenpoCodeFrom <> "" Then
            xSql = xSql & " AND M_店舗.店舗CD >= ?"
            Call xParameterList.AddNumeric(apstrTenpoCodeFrom, 9, 0)                 '店舗CD, numeric(8, 0)
        End If
        If apstrTenpoCodeTo <> "" Then
            xSql = xSql & " AND M_店舗.店舗CD <= ?"
            Call xParameterList.AddNumeric(apstrTenpoCodeTo, 8, 0)                   '店舗CD, numeric(8, 0)
        End If
    End Select
    '店舗名指定時
    If apstrTenpoName <> "" Then
        Select Case aplngTenpoNameMethod
        Case G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH
            xSql = xSql & " AND M_店舗.店舗名称 LIKE ?"
            Call xParameterList.AddVarchar("%" & apstrTenpoName & "%", 52)           '店舗名称, varchar(50)
        Case G_CON_NAME_SHITEI_METHOD_EXACT_MATCH
            xSql = xSql & " AND M_店舗.店舗名称 = ?"
            Call xParameterList.AddVarchar(apstrTenpoName, 50)                       '店舗名称, varchar(50)
        Case G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH
            xSql = xSql & " AND M_店舗.店舗名称 LIKE ?"
            Call xParameterList.AddVarchar("" & apstrTenpoName & "%", 51)            '店舗名称, varchar(50)
        Case G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH
            xSql = xSql & " AND M_店舗.店舗名称 LIKE ?"
            Call xParameterList.AddVarchar("%" & apstrTenpoName & "", 51)            '店舗名称, varchar(50)
        End Select
    End If
    SELECT CASE aplngSetteiUmu
    Case P_CON_SETTEI_ZUMI
        xSql = xSql & "  AND M_生産時間帯.企業CD IS NOT NULL"
    Case P_CON_SETTEI_MISETTEI
        xSql = xSql & "  AND M_生産時間帯.企業CD IS NULL"
    End Select
    xSql = xSql & " ORDER BY 業態CD_表示順用,店舗CD"

    Set apMeisaiDBResult = cfSelectPageData(xSql, xParameterList, "asAjaxMain(kensakuAjax_kensakuLayer.asp)", apintPageHoukou, apintDisplayCount, aplngRcdNumber)
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        Set xParameterList = Nothing
        Exit Function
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
    
    asAjaxMain = True
    
End Function



Sub asCreateHtml_kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_kensaku()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    Dim xIdx
%>
<table class="tbl_radius tbl_shadow common_search_tbl_margin" width="800px">
<%
Call asCreateHtml_kensaku_TableHeader()

For xIdx = 0 To UBound(apMeisaiDBResult.RecordTbl, 2)
    Call asCreateHtml_kensaku_TableField(xIdx)
Next
%>
</table>

<input type="hidden" id="hidMeisaiSearchResult_Kensaku" value="0" />
<input type="hidden" id="lngRecordCnt_kensaku"          value="<% cwStr(apMeisaiDBResult.RecordCnt) %>" />
<input type="hidden" id="intMeisaiDisplayCount_kensaku" value="<% cwStr(apintDisplayCount) %>" />
<input type="hidden" id="hidCurrentPage_kensaku"        value="<% cwStr(aplngCurrentPage) %>" />
<input type="hidden" id="lngRcdNumber_kensaku"          value="<% cwStr(apMeisaiDBResult.RecordNumber) %>" />
<input type="hidden" id="intPageHoukou_kensaku"         value="<% cwStr(apintPageHoukou) %>" />
<input type="hidden" id="hidKitenDay"                   value="<% cwStr(apstrKitenDay) %>" />
<input type="hidden" id="hidlngOrderBy"                 value="<% cwStr(aplngOrderBy) %>" />
<input type="hidden" id="hidstrTenpoCodeFrom"           value="<% cwStr(apstrTenpoCodeFrom) %>" />
<input type="hidden" id="hidstrTenpoCodeTo"             value="<% cwStr(apstrTenpoCodeTo) %>" />
<input type="hidden" id="hidlngTenpoCodeShiteiMethod"   value="<% cwStr(aplngTenpoCodeMethod) %>" />
<input type="hidden" id="hidstrTenpoName"               value="<% cwStr(apstrTenpoName) %>" />
<input type="hidden" id="hidlngTenpoNameShiteiMethod"   value="<% cwStr(aplngTenpoNameMethod) %>" />
<input type="hidden" id="hidlngSetteiUmu"               value="<% cwStr(aplngSetteiUmu) %>" />
<input type="hidden" id="strSourceId_kensaku" />
<%
End Sub


Sub asCreateHtml_kensaku_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_kensaku_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    Dim xMaxPage            '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xIdx

    ' 総ページ数
	xMaxPage = (CLng(apMeisaiDBResult.RecordCnt) + CLng(apintDisplayCount) - 1) \ CLng(apintDisplayCount)
    xVisibleBtnPrev = "hidden"
    xVisibleBtnNext = "hidden"
    If aplngCurrentPage > 1 Then
        xVisibleBtnPrev = "visible"
    End If
    If apMeisaiDBResult.RecordCnt > 0 And aplngCurrentPage < xMaxPage Then
        xVisibleBtnNext = "visible"
    End If
%>
<tr>
    <td class="cell_header" colspan="3" nowrap >
        <table width="100%" style="color:white">
            <tr class="">
                <td class ="common_search_cell_title" width="*">検 索 結 果</td>
                <td width="45px">
                    <img src="<% cwStr(G_CON_IMG_BTN_SUB_PREV_DATA) %>" id="imgPagePrev_kensaku" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="前ページに戻る" title="前ページに戻る"
                     onclick="asReDisplay_kensaku(this);" />
                </td>
                <td width="200px" class="common_search_cell_title cell_center">
                    件数：<strong><% cwStr(apMeisaiDBResult.RecordCnt) %></strong>件 （
                    <select id="intCurrentPage_kensaku" class="selNum3" onfocus="this.prevValue=this.value;" onchange="asReDisplay_kensaku(this);">
                    <% If apMeisaiDBResult.RecordCnt > 0 Then %>
                    <%  For xIdx = 1 To xMaxPage %>
                        <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(xIdx, aplngCurrentPage)) %>><% cwStr(xIdx) %></option>
                    <%  Next %>
                    <% Else %>
                        <option value="0" selected>0</option>
                    <% End If %>
                    </select>
                    /<% cwStr(xMaxPage) %>
                    ）
                </td>
                <td width="45px">
                    <img src="<% cwStr(G_CON_IMG_BTN_SUB_NEXT_DATA) %>" id="imgPageNext_kensaku" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="次ページに進む" title="次ページに進む"
                     onclick="asReDisplay_kensaku(this);" />
                </td>
                <td width="85px"></td>
            </tr>
        </table>
        <input type="hidden" id="hidMaxPage_kensaku"            value="<% cwStr(xMaxPage) %>" />
    </td>
</tr>
<tr>
    <td class="" colspan="3" nowrap height="10px">
    </td>
</tr>
<tr>
    <td class="cell_header cell_center" width="100px" nowrap>設定</td>
    <td class="cell_header cell_center" width="100px" nowrap>店舗コード</td>
    <td class="cell_header cell_center" width="*" nowrap>店　舗　名</td>
</tr>
<%
End Sub


Sub asCreateHtml_kensaku_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_kensaku_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    Const IDX_GYOTAI_CODE             = 0
    Const IDX_TENPO_CODE              = 1
    Const IDX_NAME                    = 2   
    Const IDX_SETTEI_FLAG             = 3

    Dim xColor
    Dim xFlagName
    xColor =""
    If Clng(apMeisaiDBResult.RecordTbl(IDX_TENPO_CODE, vIdx)) = 0 Then
        If Clng(apMeisaiDBResult.RecordTbl(IDX_GYOTAI_CODE, vIdx) ) = 0 Then
            xColor = "sub_cell_header3"
        Else
            xColor = "cell_field_orange"
        End If
    End If
    If Clng(apMeisaiDBResult.RecordTbl(IDX_SETTEI_FLAG, vIdx)) = 0 Then
        xFlagName = ""
    Else
        xFlagName = "有"
    End If
%>
    
<tr>
    <td class="cell_field cell_center <% cwStr(xColor) %>" nowrap>
		<% cwStr(xFlagName) %>
    </td>
  <% If Clng(apMeisaiDBResult.RecordTbl(IDX_TENPO_CODE, vIdx)) <> 0 Then%>
    <td class="cell_field cell_right <% cwStr(xColor) %>" nowrap>
        <span class="forLinkText" onclick="afOnClickLink_kensaku('<% cwStr(apMeisaiDBResult.RecordTbl(IDX_GYOTAI_CODE, vIdx)) %>','<% cwStr(apMeisaiDBResult.RecordTbl(IDX_TENPO_CODE, vIdx)) %>','<% cwStr(apMeisaiDBResult.RecordTbl(IDX_NAME, vIdx)) %>');">
			<% cwStr(apMeisaiDBResult.RecordTbl(IDX_TENPO_CODE, vIdx)) %>
		</span>
        <input type="hidden" id="lngSyokuzaiCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_GYOTAI_CODE, vIdx)) %>" />
    </td>
    <td class="cell_field cell_left <% cwStr(xColor) %>" nowrap>
  <% Else %>
    <td class="cell_field cell_left <% cwStr(xColor) %>" nowrap colspan="2">
  <% End If%>
        <span class="forLinkText" onclick="afOnClickLink_kensaku('<% cwStr(apMeisaiDBResult.RecordTbl(IDX_GYOTAI_CODE, vIdx)) %>','<% cwStr(apMeisaiDBResult.RecordTbl(IDX_TENPO_CODE, vIdx)) %>','<% cwStr(apMeisaiDBResult.RecordTbl(IDX_NAME, vIdx)) %>');">
			<% cwStr(apMeisaiDBResult.RecordTbl(IDX_NAME, vIdx)) %>
		</span>
    </td>
</tr>
<%
End Sub


Sub asCreateHtml_kensaku_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_kensaku_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult_Kensaku" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>

