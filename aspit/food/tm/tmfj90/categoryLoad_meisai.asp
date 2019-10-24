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
'*  ファイル名  : categoryLoad_meisai.asp
'*  機能概要    : 見出し検索（カテゴリ検索）処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************

    Const IDX_KIGYO_CODE               = 0
    Const IDX_CATEGORY_KUBUN           = 1
    Const IDX_CATEGORY_NAME            = 2
    Const IDX_DISPLAY_ORDER            = 3
    Const IDX_DISPLAY_FLG              = 4
    Const IDX_UPDATE_KIGYO_CODE        = 5
    Const IDX_USER_ID                  = 6
    Const IDX_UPDATE_DATE              = 7
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfSessionCheck_t) Then
        Response.End
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName                = apRequestDataMap.GetStr("strLogName")
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    
    apblnIsError                = false
    apintCurrentPage            = 0
    apstrSourceId               = ""
    
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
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
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_MeisaiSearch()
    Else
        Call asCreateHtml_MeisaiSearch_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    
    If apblnIsError Then
        'エラー動作の確認
        apintResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If
    
    
    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetWorkDataList() Then
        Exit Sub
    End If
    If apstrSourceId = "" And aplngDataCount = 0 Then
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
    End If
    
End Sub






Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTemp
    Dim xTempCnt
    Dim xTempTbl()
    Dim xIdx
    
    afGetWorkDataList = False
    
    Set xParameterList = New ParameterList
    aplngDataCount = CInt(P_CON_CATEGORY_MEISAI_LINECOUNT)  '４行固定
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [企業CD]"            '0
    xSql = xSql & ",[ｶﾃｺﾞﾘ区分]"         '1
    xSql = xSql & ",[ｶﾃｺﾞﾘ名称]"         '2
    xSql = xSql & ",[表示順]"            '3
    xSql = xSql & ",[表示制御ﾌﾗｸﾞ]"      '4
    xSql = xSql & ",[更新ﾕｰｻﾞ企業CD]"    '5
    xSql = xSql & ",[ﾕｰｻﾞID]"            '6
    xSql = xSql & ",[更新日付]"          '7
    xSql = xSql & " FROM [M_営業日報_ｶﾃｺﾞﾘ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " ORDER BY [ｶﾃｺﾞﾘ区分]"
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)    '企業コード, numeric(8, 0)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWorkDataList(categoryLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
        'Erase aparrRecordTbl
    Case Else
        'SQL_SUCCESS
        apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    End Select
    
    if apintResultCode = G_CON_RESULT_CODE_NO_DATA then
        'NOTFOUNDの場合、企業コード＝０のものをとってくる
        xParameterList.Clear()
        Call xParameterList.AddNumeric(0, 8, 0)    '企業コード=0, numeric(8, 0)
        Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWorkDataList(categoryLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
        Case SQL_NG, SQL_DATA_NONE
            apintResultCode = G_CON_RESULT_CODE_NG
            Set xParameterList = Nothing
            Exit Function
        Case Else
            'SQL_SUCCESS
            apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
        End Select
    End if

    Set xParameterList = Nothing
    
    afGetWorkDataList = True
    
End Function


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    If apstrSourceId = "" Then
        '検索ボタン押下時
%>
<div class="clearfix">
    <div class="divCategoryJyoken left" style="margin : 5px;">
        <table>
        <colgroup>
            <col width="80px">
            <col width="*">
            <col width="150px">
            <col width="80px">
            <col width="*">
            <col width="150px">
        </colgroup>
        </table>
    </div>
</div>
<div id="divResult_CategoryMeisaiSearch">
<% Call asCreateHtml_MeisaiSearch_Result() %>
</div>
<%
    Else
        'ページ遷移時
        Call asCreateHtml_MeisaiSearch_Result()
    End If
End Sub

Sub asCreateHtml_MeisaiSearch_Result()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Result()
'*  機能概要    : 検索処理結果HTMLを出力する(検索条件部以外)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    Dim xMaxPage            '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xIdxDisplay         '画面に表示するテーブルのレコード数
    Dim xIdxSelect          'SQLでとってきたレコード数
    Dim xWriteLine          '１レコード書き出したか
    
%>
<table class="tbl_radius tbl_shadow tbl_border">
<%
Call asCreateHtml_MeisaiSearch_TableHeader()
If aplngRecordCnt > 0 Then
    For xIdxDisplay = 0 To aplngDataCount - 1
        xWriteLine = 0
        For xIdxSelect = 0 To aplngRecordCnt - 1
            If xIdxDisplay = CInt(aparrRecordTbl(IDX_CATEGORY_KUBUN, xIdxSelect)) Then
                Call asCreateHtml_MeisaiSearch_Field(xIdxSelect, 0)
                xWriteLine = 1
                Exit For
            End If
        Next
        if xWriteLine = 0 Then
            'DBの値を書き出していなかったら、空白行を出力
            Call asCreateHtml_MeisaiSearch_Field(xIdxSelect, 1)
        End If
    Next
End If
%>
</table>
<input type="hidden" id="hidMeisaiSearchResult" value="0" />
<input type="hidden" id="strWorkCreateDate"     value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="lngRecordCnt"          value="<% cwStr(aplngRecordCnt) %>" />
<input type="hidden" id="hidCurrentPage"        value="<% cwStr(apintCurrentPage) %>" />
<input type="hidden" id="hidMaxPage"            value="<% cwStr(xMaxPage) %>" />
<input type="hidden" id="strSourceId" />
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
<colgroup>
    <col width="100px"><%'見出し%>
    <col width="400px"><%'見出し名称%>
    <col width="70px"><%'表示順%>
    <col width="70px"><%'表示制御%>
</colgroup>
<tr>
    <td class="cell_header cell_center" nowrap><% cwStr(P_CON_CATEGORY_TITLE_MIDASHI) %></td>
    <td class="cell_header cell_center" nowrap><% cwStr(P_CON_CATEGORY_TITLE_MIDASHINAME) %></td>
    <td class="cell_header cell_center" nowrap><% cwStr(P_CON_CATEGORY_TITLE_HYOJI) %></td>
    <td class="cell_header cell_center" nowrap><% cwStr(P_CON_CATEGORY_TITLE_HYOJICONTROL) %></td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_Field(ByVal vIdx, ByVal vBlank)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Field()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    
    Dim xstrCategory
    Dim xstrCategoryName
    Dim xstrOrder
    Dim xstrDisplayFlg
    Dim xstrCategoryKubun
    
    '空白か否かで、設定内容変更
    If vBlank = 0 Then
        xstrCategory      = afGetMidashiGroupName(aparrRecordTbl(IDX_CATEGORY_KUBUN, vIdx))
        xstrCategoryName  = aparrRecordTbl(IDX_CATEGORY_NAME, vIdx)
        xstrOrder = aparrRecordTbl(IDX_DISPLAY_ORDER, vIdx)
        If xstrOrder = "99" then
            '「99」の場合は空白設定のため、取得値の判定
            xstrOrder = ""
        else
            xstrOrder = CInt(aparrRecordTbl(IDX_DISPLAY_ORDER, vIdx))
        End If
        xstrDisplayFlg    = cfCompareToChecked(CInt(aparrRecordTbl(IDX_DISPLAY_FLG, vIdx)), -1)
        xstrCategoryKubun = aparrRecordTbl(IDX_CATEGORY_KUBUN, vIdx)
    
    Else
        xstrCategory      = afGetMidashiGroupName(vIdx - 1)
        xstrCategoryName  = ""
        xstrOrder         = ""
        xstrDisplayFlg    = ""
        xstrCategoryKubun = vIdx
    
    End If
%>
<tr>
    <td class="cell_header cell_center" nowrap>
        <% cwStr(xstrCategory) %>
    </td>
    <td class="cell_field cell_center" nowrap>
        <input type="text" id="strCategoryName_<% cwStr(vIdx) %>" style="width: 395px;" maxlength="50"
         value="<% cwStr(xstrCategoryName) %>" />
    </td>
    <td class="cell_field cell_center" nowrap>
        <input type="text" class="txtNum4" id="strDisplayOrder_<% cwStr(vIdx) %>" maxlength="1"
         value="<% cwStr(xstrOrder) %>" />
    </td>
    <td class="cell_field cell_center" nowrap>
        <input type="checkbox" id="blnDisplayFlg_<% cwStr(vIdx) %>"  class="blnDeleteFlg"
         value=1 <%cwStr(xstrDisplayFlg) %> />
    </td>
    <input type="hidden" id="strCategoryKubun_<% cwStr(vIdx) %>" value="<% cwStr(xstrCategoryKubun) %>" />
</tr>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(apintResultCode) %>" />
<%  
End Sub
%>


<%
Function afGetMidashiGroupName(ByVal vCategoryKubun)
'************************************************************************
'*  関数名      : Function afGetMidashiGroupName
'*  機能概要    : 明細表示時見出し明細のグループ名取得
'*  引数        : 無し
'*  戻り値      : 見出し名
'*  備考        :
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    Dim xstrGroupName  '取得する見出し名
    
    xstrGroupName = ""
    afGetMidashiGroupName = ""
    
    If vCategoryKubun = "0" Then
      xstrGroupName = P_CON_CATEGORY_MIDASHI_GROUP0
    ElseIf vCategoryKubun = "1" Then
      xstrGroupName = P_CON_CATEGORY_MIDASHI_GROUP1
    ElseIf vCategoryKubun = "2" Then
      xstrGroupName = P_CON_CATEGORY_MIDASHI_GROUP2
    ElseIf vCategoryKubun = "3" Then
      xstrGroupName = P_CON_CATEGORY_MIDASHI_GROUP3
    End If
    
    afGetMidashiGroupName = xstrGroupName
    
End Function
%>