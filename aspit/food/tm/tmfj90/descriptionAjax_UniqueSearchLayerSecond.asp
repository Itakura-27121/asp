<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfj90/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : descriptionAjax_update.asp
'*  機能概要    : 明細更新処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************

    Call csOutputLogDebug("MAIN(descriptionAjax_UniqueSearchLayerSecond.asp)", "【開始！！】" , apblnConst_DebugMode)

    Const IDX_INITIAL_DATAKUBUN   = 0
    Const IDX_INITIAL_KIGYO_CD    = 1
    Const IDX_INITIAL_GYOTAI_CD   = 2
    Const IDX_INITIAL_GYOTAI_NAME = 3
    Const IDX_INITIAL_TENPO_CD    = 4
    Const IDX_INITIAL_TENPO_NAME  = 5


    'Ajax内変数定義
    Dim apstrMenuSearch_targetDayYMD
    Dim apintMenuSearch_SelDisplayCount
    
    Dim apSearchMode
    
    Dim apSearchConditionCodeFrom
    Dim apSearchConditionCodeTo
    Dim apSearchConditionName
    
    Dim apTblResult()
    Dim apCntResult
    
    Dim aplngRecordFrom
    Dim aplngRecordTo
    
    Dim apintMode            'モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
    'Dim aplngLogonKigyoCd    'ログオン企業CD
    'Dim apstrLogonUserId     'ログオンユーザID
    Dim apintTenpoKubun      '表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
    'Dim apstrKitenDay        '基点日
    Dim aplngSelKigyoCd      '選択企業CD

    Call csOutputLogDebug("MAIN(descriptionAjax_UniqueSearchLayerSecond.asp)", "【開始！！】" , apblnConst_DebugMode)
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName                = apRequestDataMap.GetStr("strLogName")
    apstrWorkCreateDate         = apRequestDataMap.GetStr("strWorkCreateDate")
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If

    '--------------------------------------------------
    ' POST情報取得
    '--------------------------------------------------
    If afGet_PostInformation() Then

    End If
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    objConn.BeginTrans
    If afMain_Search() Then
        objConn.RollbackTrans
    Else
        objConn.RollbackTrans
    End If
    
    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    If (apCntResult = 0) Then
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
    Else
        Call asCreateHtml_UniqueSearchSecond_Result()
    End If

    Call asCreateHtml_DescriptionMenuSearch_Hidden()
    
    Set apRequestDataMap = Nothing

    Call csOutputLogDebug("MAIN(descriptionAjax_UniqueSearchLayerSecond.asp)", "【メニュー検索表示Ajax終了】" , apblnConst_DebugMode)
    
    
Function afGet_PostInformation()
'************************************************************************
'*  関数名      : Function afGet_PostInformation()
'*  機能概要    : POST情報取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************

    afGet_PostInformation = false
    
    apSearchMode = apRequestDataMap.GetInt("hidUniqueSerchTypeGyotaiTenpo", P_CON_SEARCH_MODE_TENPO)
    
    apSearchConditionCodeFrom = apRequestDataMap.GetInt("hidUniqueSerchCodeFrom", 0)
    apSearchConditionCodeTo   = apRequestDataMap.GetInt("hidUniqueSerchCodeTo", 9999)
    apSearchConditionName     = apRequestDataMap.GetStrNullToDefault("hidUniqueSerchName", "")
    
    apintDisplayCount           = apRequestDataMap.GetInt("hidUniqueSerchMaxCount", P_CON_MAX_COUNT_DEFAULT)
    apintCurrentPage            = apRequestDataMap.GetInt("idUniqueSearchSecond_CurrentPage", 1)
    aplngRecordFrom = apintDisplayCount * (apintCurrentPage - 1) + 1
    aplngRecordTo   = apintDisplayCount * apintCurrentPage
    aplngSelKigyoCd              = apRequestDataMap.GetLng("idSelect_Common_LogonKigyoCode", 0)

    apintMode                    = apRequestDataMap.GetInt("idSelect_Common_Mode", 0)
    aplngLogonKigyoCd            = apRequestDataMap.GetLng("idSelect_Common_LogonKigyoCd", 0)
    apstrLogonUserId             = apRequestDataMap.GetStr("idSelect_Common_LogonUserId")
    apintTenpoKubun              = apRequestDataMap.GetInt("idSelect_Common_TenpoKubun", 9)
    apstrKitenDay                = apRequestDataMap.GetStr("idSelect_Common_KitenDay")

    Call csOutputLogDebug("afGet_PostInformation(descriptionAjax_UniqueSearchLayerSecond.asp)", "【apSearchMode】" & apSearchMode  , apblnConst_DebugMode)
    
    afGet_PostInformation = true
End Function
    
Function afMain_Search()
'************************************************************************
'*  関数名      : Function afMain_Search()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    
    afMain_Search = False
    
    '--------------------------------------------------------
    ' 実テーブルの更新・削除
    '--------------------------------------------------------
    Select Case apSearchMode
    Case P_CON_SEARCH_MODE_GYOTAI :
        If Not afSearchTableGyotai() Then
            Exit Function
        End If
    Case P_CON_SEARCH_MODE_TENPO :
        If Not afSearchTableTenpo() Then
            Exit Function
        End If
    End Select
    
    afMain_Search = True
    
End Function


Function afSearchTableGyotai()
'************************************************************************
'*  関数名      : Function afSearchTableGyotai
'*  機能概要    : 業態の取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************

    Dim xSql
    Dim xSqlCount
    Dim xParameterList
    Dim xOrderby
    Dim xTemp
    
    afSearchTableGyotai = false

    Set xParameterList = New ParameterList
    
    xOrderby = " ORDER BY 企業CD ASC, 業態CD ASC, 店舗CD ASC "

    'SQL文
    xSql = xSql & " SELECT "
    xSql = xSql & "     2 AS ﾃﾞｰﾀ区分 "
    xSql = xSql & "   , 企業CD "
    xSql = xSql & "   , 業態CD "
    xSql = xSql & "   , M_業態.業態名称 "
    xSql = xSql & "   , 0 AS 店舗CD "
    xSql = xSql & "   , '' AS 店舗名称  "
    xSql = xSql & " FROM M_業態 WITH(NOLOCK) "
    xSql = xSql & " WHERE "
    xSql = xSql & "   企業CD = ?  "
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)               '企業コード, numeric(8, 0)
    xSql = xSql & "   AND NOT EXISTS (  "
    xSql = xSql & "     SELECT "
    xSql = xSql & "       *  "
    xSql = xSql & "     FROM M_営業日報_明細設定 WITH(NOLOCK) "
    xSql = xSql & "     WHERE "
    xSql = xSql & "       [M_営業日報_明細設定].[企業CD] = [M_業態].[企業CD]  "
    xSql = xSql & "       AND [M_営業日報_明細設定].[業態CD] = [M_業態].[業態CD]  "
    xSql = xSql & "       AND 店舗CD = 0 "
    xSql = xSql & "   )  "
    xSql = xSql & "   AND EXISTS (  "
    xSql = xSql & "     SELECT "
    xSql = xSql & "       *  "
    xSql = xSql & "     FROM [M_店舗]  WITH(NOLOCK) "
    xSql = xSql & "     WHERE "
    xSql = xSql & "       [M_店舗].[企業CD] = [M_業態].[企業CD]  "
    xSql = xSql & "       AND [M_店舗].[業態CD] = [M_業態].[業態CD]  "
    xSql = xSql & "       AND EXISTS ( "
    xSql = xSql & "         SELECT * FROM(  "
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKubun, apstrKitenDay, aplngSelKigyoCd, "0", xParameterList)
    xSql = xSql & "         ) AS WK_店舗  "
    xSql = xSql & "       WHERE  WK_店舗.企業CD = [M_店舗].[企業CD]  "
    xSql = xSql & "         AND WK_店舗.店舗CD = [M_店舗].[店舗CD] "
    xSql = xSql & "     ) "
    xSql = xSql & "   ) "
    
    xSql = xSql & "   AND 業態CD BETWEEN ? AND ? "
    xSql = xSql & "   AND 業態名称 LIKE ? "
    Call xParameterList.AddNumeric(apSearchConditionCodeFrom, 4, 0)              '業態コードFROM, numeric(4, 0)
    Call xParameterList.AddNumeric(apSearchConditionCodeTo, 4, 0)                '業態コードTO  , numeric(4, 0)
    Call xParameterList.AddVarchar("%" & apSearchConditionName & "%" , 20)       '業態名称      , varchar(20)
    
    xSqlCount = "SELECT COUNT(*) FROM (" & xSql & ") TBL2 "
    Select Case cfGetSearchData_Param(xSqlCount, xParameterList, xTemp, "afGetWorkDataList(descriptionLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG, SQL_DATA_NONE
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_SUCCESS
        aplngDataCount = CLng(xTemp)
    End Select

    xSql = "SELECT * FROM ( SELECT * , ROW_NUMBER() OVER(" & xOrderby & ") AS 行番号 FROM ( " & xSql & ") TBL1 ) TBL2 WHERE 行番号 BETWEEN ? AND ? " & xOrderby
    Call xParameterList.AddNumeric(aplngRecordFrom, 4, 0)    '行番号, numeric(4, 0)
    Call xParameterList.AddNumeric(aplngRecordTo, 4, 0)      '行番号, numeric(4, 0)

    

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apCntResult, apTblResult, "afSearchTableGyotai(descriptionAjax_UniqueSearchLayerSecond.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        Erase apTblResult
        apCntResult = 0
    Case Else
        'SQL_SUCCESS
    End Select
    
    Set xParameterList = Nothing
    
    afSearchTableGyotai = true

    
End Function


Function afSearchTableTenpo()
'************************************************************************
'*  関数名      : Function afSearchTableTenpo
'*  機能概要    : 店舗の取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************

    Dim xSql
    Dim xSqlCount
    Dim xParameterList
    Dim xOrderby
    Dim xTemp
    
    afSearchTableTenpo = false

    Set xParameterList = New ParameterList
    
    xOrderby = " ORDER BY 表示順 ASC, 企業CD ASC, 業態CD ASC, 店舗CD ASC "

    'SQL文
    xSql = xSql & " SELECT "
    xSql = xSql & "     3 AS ﾃﾞｰﾀ区分 "
    xSql = xSql & "   , M_店舗.企業CD "
    xSql = xSql & "   , M_店舗.業態CD "
    xSql = xSql & "   , '' AS 業態名称 "
    xSql = xSql & "   , M_店舗.店舗CD "
    xSql = xSql & "   , M_店舗.店舗名称  "
    xSql = xSql & "   , WK_店舗.表示順  "
    xSql = xSql & " FROM ("
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKubun, apstrKitenDay, aplngSelKigyoCd, "0", xParameterList)
    xSql = xSql & " ) WK_店舗 "
    xSql = xSql & " LEFT JOIN M_店舗 WITH(NOLOCK) " 
    xSql = xSql & "   ON  WK_店舗.企業CD = M_店舗.企業CD "
    xSql = xSql & "   AND WK_店舗.店舗CD = M_店舗.店舗CD "
    xSql = xSql & " WHERE "
    xSql = xSql & "   WK_店舗.企業CD = ?  "
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)               '企業コード, numeric(8, 0)
    xSql = xSql & "   AND NOT EXISTS (  "
    xSql = xSql & "     SELECT "
    xSql = xSql & "       *  "
    xSql = xSql & "     FROM M_営業日報_明細設定 WITH(NOLOCK) "
    xSql = xSql & "     WHERE "
    xSql = xSql & "       [M_営業日報_明細設定].[企業CD] = [M_店舗].[企業CD]  "
    xSql = xSql & "       AND M_営業日報_明細設定.店舗CD = M_店舗.店舗CD "
    xSql = xSql & "   )  "

    xSql = xSql & "   AND M_店舗.店舗CD BETWEEN ? AND ? "
    xSql = xSql & "   AND M_店舗.店舗名称 LIKE ? "
    Call xParameterList.AddNumeric(apSearchConditionCodeFrom, 4, 0)              '店舗コードFROM, numeric(4, 0)
    Call xParameterList.AddNumeric(apSearchConditionCodeTo, 4, 0)                '店舗コードTO  , numeric(4, 0)
    Call xParameterList.AddVarchar("%" & apSearchConditionName & "%" , 50)       '店舗名称      , varchar(50)
        
    xSqlCount = "SELECT COUNT(*) FROM (" & xSql & ") TBL2 "
    Select Case cfGetSearchData_Param(xSqlCount, xParameterList, xTemp, "afGetWorkDataList(descriptionLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG, SQL_DATA_NONE
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_SUCCESS
        aplngDataCount = CLng(xTemp)
    End Select

    xSql = "SELECT * FROM ( SELECT * , ROW_NUMBER() OVER(" & xOrderby & ") AS 行番号 FROM ( " & xSql & ") TBL1 ) TBL2 WHERE 行番号 BETWEEN ? AND ? " & xOrderby
    Call xParameterList.AddNumeric(aplngRecordFrom, 4, 0)    '行番号, numeric(4, 0)
    Call xParameterList.AddNumeric(aplngRecordTo, 4, 0)      '行番号, numeric(4, 0)

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apCntResult, apTblResult, "afSearchTableTenpo(descriptionAjax_UniqueSearchLayerSecond.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        Erase apTblResult
        apCntResult = 0
    Case Else
        'SQL_SUCCESS
    End Select
    
    Set xParameterList = Nothing
    
    afSearchTableTenpo = true

    
End Function

Sub asCreateHtml_UniqueSearchSecond_Result()
'************************************************************************
'*  関数名      : Sub asCreateHtml_UniqueSearchSecond_Result()
'*  機能概要    : 返却結果HTML出力（親）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************

    Dim xIdx
    Dim xPositionCD
    Dim xPositionName

    If apSearchMode = P_CON_SEARCH_MODE_GYOTAI Then
        xPositionCD   = IDX_INITIAL_GYOTAI_CD
        xPositionName = IDX_INITIAL_GYOTAI_NAME
    Else
        xPositionCD   = IDX_INITIAL_TENPO_CD
        xPositionName = IDX_INITIAL_TENPO_NAME
    End If
    
    Call asCreateHtml_UniqueSearch_Sub(apCntResult, xPositionCD, xPositionName)

End Sub
%>

<%
Sub asCreateHtml_UniqueSearch_Sub(ByVal vIdx, ByVal vPositionCd, ByVal vPositionName)
'************************************************************************
'*  関数名      : Sub asCreateHtml_UniqueSearch_Sub
'*  機能概要    : 明細HTMLを出力
'*  引数        : ByVal vResult         : 検索結果(IN)
'*              : ByVal vblnMultipleFlg : マルチ選択フラグ(IN)
'*              : ByVal apintDispMaxCnt  : 1ページ最大表示件数(IN)
'*              : ByVal vlngRcdNumber   : 検索開始レコード位置(IN)
'*              : ByVal apCntResult    : データ件数(IN)
'*              : ByVal apTblResult    : データリスト(IN)
'*  備考        : 
'*  更新履歴    : Rev 14.12.8   新規作成 by 末永
'************************************************************************
    Dim xCurrentPage    '現在ページ
    Dim xMaxPage        '総ページ数
    Dim xIdx
    Dim xResult
    'xCurrentPage = CLng(aplngRecordFrom)/CLng(apintDisplayCount) + 1
    xCurrentPage = apintCurrentPage
    'xMaxPage = (CLng(apCntResult) + CLng(apintDisplayCount) - 1) \ CLng(apintDisplayCount)
    xMaxPage = CLng(aplngDataCount) \ CLng(apintDisplayCount) + 1
    
    Call csOutputLogDebug("afGet_PostInformation(descriptionAjax_UniqueSearchLayerSecond.asp)", "【aplngDataCount】" & aplngDataCount  , apblnConst_DebugMode)
    Call csOutputLogDebug("afGet_PostInformation(descriptionAjax_UniqueSearchLayerSecond.asp)", "【aplngRecordFrom】" & aplngRecordFrom  , apblnConst_DebugMode)
    Call csOutputLogDebug("afGet_PostInformation(descriptionAjax_UniqueSearchLayerSecond.asp)", "【apintDisplayCount】" & apintDisplayCount  , apblnConst_DebugMode)
    Call csOutputLogDebug("afGet_PostInformation(descriptionAjax_UniqueSearchLayerSecond.asp)", "【apCntResult】" & apCntResult  , apblnConst_DebugMode)
    xResult = 0
%>

<%'次へ、前へボタン%>
<table align="center" width="100%">
<tr>
    <td align="center" width="50%">
        <% If (xCurrentPage > 1) Then %>
        <img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" onclick="asReSearch_UniqueSearchLayerSecond(-1);">
        <% End If%>
    </td>
    <td align="center" width="50%">
        <% If (xCurrentPage < xMaxPage) Then %>
        <img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" onclick="asReSearch_UniqueSearchLayerSecond(1);">
        <% End If %>
    </td>
</tr>
</table>

<%'明細部%>
<table id="idUniqueSearchAreaSecond_MeisaiTable" style="width:100%; margin-bottom:10px;">
<tr>
    <td class="common_search_cell_header" style="text-align:center;" colspan="2">
        件数：<strong><% = aplngDataCount %></strong>件（
        <select onchange="asReSearch_UniqueSearchLayerSecond(0);" id="idUniqueSearchSecond_CurrentPage">
            <% For xIdx = 1 To xMaxPage %>
            <option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xCurrentPage) %>><% = xIdx %></option>
            <% Next %>
        </select>
         / <% = xMaxPage %>ページ）
    </td>
</tr>
<tr>
    <td class="common_search_cell_header" width="20%">コード</td>
    <td class="common_search_cell_header" width="*">名称</td>
</tr>
<%
    If apCntResult > 0 Then
        For xIdx = 0 To UBound(apTblResult, 2) 
%>
            <tr>
                <td class="common_search_cell_field cell_right">
                    <span class="forLinkText" onclick="cfOnClickLink_UniqueSearchSecond('<%= apTblResult(vPositionCd, xIdx)%>');">
                        <%= apTblResult(vPositionCd, xIdx)%>
                    </span>
                </td>
                <td class="common_search_cell_field cell_left">
                    <span class="forLinkText" onclick="cfOnClickLink_UniqueSearchSecond('<%= apTblResult(vPositionCd, xIdx)%>');">
                        <%= apTblResult(vPositionName, xIdx)%>
                    </span>
                </td>
            </tr>
<% 
        Next 
    End If
%>
</table>
<%
End Sub
%>

<%
Sub asCreateHtml_DescriptionMenuSearch_Hidden()
'************************************************************************
'*  関数名      : Sub asCreateHtml_DescriptionMenuSearch_Hidden()
'*  機能概要    : HTML作成（HIDDEN）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>

<input type="hidden" id="hidPopupUniqueSearchSecondResult"      value="<% = apintResultCode%>" />
<input type="hidden" id="hidUniqueSearchSecondLineCount"   value="10" />

<%' 検索条件保持用のhidden %>
<input type="hidden" id="hidMenuSearchCondition_CodeFrom"     value="" />
<input type="hidden" id="hidMenuSearchCondition_CodeTo"       value="" />
<input type="hidden" id="hidMenuSearchCondition_CodeMulti"    value="" />
<input type="hidden" id="hidMenuSearchCondition_SearchMode_0" value="" />
<input type="hidden" id="hidMenuSearchCondition_SearchMode_1" value="" />
<input type="hidden" id="hidMenuSearchCondition_SearchMode_2" value="" />
<input type="hidden" id="hidMenuSearchCondition_SearchMode_3" value="" />
<input type="hidden" id="hidMenuSearchCondition_Name"         value="" />

<%
End Sub
%>
