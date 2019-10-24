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
'*  ファイル名  : commentLoad_meisai.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************

    'SQL結果の順番をCONST値に設定
    Const IDX_KIGYO_CODE               = 0
    Const IDX_COMMENT_COL_KUBUN        = 1
    Const IDX_COMMENT_ROW_KUBUN        = 2
    Const IDX_COMMENT_NAME             = 3
    Const IDX_DISPLAY_ORDER            = 4
    Const IDX_DISPLAY_FLG              = 5
    Const IDX_UPDATE_KIGYO_CODE        = 6
    Const IDX_USER_ID                  = 7
    Const IDX_UPDATE_DATE              = 8
    
    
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
    Dim xlngRecordFrom              '検索行番号開始
    Dim xlngRecordTo                '検索行番号開始
    Dim xSql
    Dim xParameterList
    Dim xTemp
    Dim xTempCnt
    Dim xTempTbl()
    Dim xIdx
    
    afGetWorkDataList = False
    
    xlngRecordFrom = apintDisplayCount * (apintCurrentPage - 1) + 1
    xlngRecordTo   = apintDisplayCount * apintCurrentPage
    
    Set xParameterList = New ParameterList
    'SQL文(件数取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " COUNT(*) AS 件数"
    xSql = xSql & " FROM [M_営業日報_ｺﾒﾝﾄ設定] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)             '企業コード, numeric(8, 0)
    
    Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afGetWorkDataList(commentLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        'Exit Function
    Case Else
        'SQL_SUCCESS
        aplngDataCount = CLng(xTemp)
    End Select
    aplngDataCount = CInt(P_CON_COMMENT_COL_MEISAI_LINECOUNT) + Cint(P_CON_COMMENT_ROW_MEISAI_LINECOUNT)
    xParameterList.Clear()
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [企業CD]"            '0
    xSql = xSql & ",[列区分]"            '1
    xSql = xSql & ",[行区分]"            '2
    xSql = xSql & ",[ｺﾒﾝﾄﾀｲﾄﾙ]"          '3
    xSql = xSql & ",[表示順]"            '4
    xSql = xSql & ",[表示制御ﾌﾗｸﾞ]"      '5
    xSql = xSql & ",[更新ﾕｰｻﾞ企業CD]"    '6
    xSql = xSql & ",[ﾕｰｻﾞID]"            '7
    xSql = xSql & ",[更新日付]"          '8
    xSql = xSql & " FROM [M_営業日報_ｺﾒﾝﾄ設定] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " ORDER BY [列区分], [行区分]"
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)            '企業コード, numeric(8, 0)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWorkDataList(commentLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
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
        Call xParameterList.AddNumeric(P_CON_PUBLIC_COMPANY_CODE, 8, 0)    '企業コード=0, numeric(8, 0)
        Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWorkDataList(commentLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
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
    <div class="divCommentJyoken left" style="margin : 5px;">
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
<div id="divResult_CommentMeisaiSearch">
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

    <%'列設定明細の表示 %>
    <table class="tbl_radius tbl_shadow tbl_border">
<%
    Call asCreateHtml_ColMeisaiSearch_TableHeader()
    If aplngRecordCnt > 0 Then
        For xIdxDisplay = 1 To P_CON_COMMENT_COL_MEISAI_LINECOUNT
            xWriteLine = 0
            For xIdxSelect = 0 To aplngRecordCnt - 1
                If (xIdxDisplay = CInt(aparrRecordTbl(IDX_COMMENT_COL_KUBUN, xIdxSelect)) And CInt(aparrRecordTbl(IDX_COMMENT_ROW_KUBUN, xIdxSelect)) = CInt(P_CON_COMMENT_COL_KUBUN_0)) Then
                    Call asCreateHtml_ColMeisaiSearch_Field(xIdxSelect, xIdxDisplay - 1, 0)
                    xWriteLine = 1
                    Exit For
                End If
            Next
            if xWriteLine = 0 Then
                'DBの値を書き出していなかったら、空白行を出力
                Call asCreateHtml_ColMeisaiSearch_Field(xIdxSelect, xIdxDisplay - 1, 1)
            End If
        Next
    End If
%>
    </table>
    </br>
    </br>
    <%'行設定明細の表示 %>
    <table class="tbl_radius tbl_shadow tbl_border">
<%
    Call asCreateHtml_RowMeisaiSearch_TableHeader()
    If aplngRecordCnt > 0 Then
        For xIdxDisplay = 1 To P_CON_COMMENT_ROW_MEISAI_LINECOUNT
            xWriteLine = 0
            For xIdxSelect = 0 To aplngRecordCnt - 1
                If (xIdxDisplay = CInt(aparrRecordTbl(IDX_COMMENT_ROW_KUBUN, xIdxSelect)) And CInt(aparrRecordTbl(IDX_COMMENT_ROW_KUBUN, xIdxSelect)) <> CInt(P_CON_COMMENT_COL_KUBUN_0)) Then
                    Call asCreateHtml_RowMeisaiSearch_Field(xIdxSelect, xIdxDisplay - 1, 0)
                    xWriteLine = 1
                    Exit For
                End If
            Next
            if xWriteLine = 0 Then
                'DBの値を書き出していなかったら、空白行を出力
                Call asCreateHtml_RowMeisaiSearch_Field(xIdxSelect, xIdxDisplay - 1, 1)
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


Sub asCreateHtml_ColMeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_ColMeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
<colgroup>
    <col width="80px"><%'カテゴリ%>
    <col width="300px"><%'カテゴリ名称%>
    <col width="70px"><%'表示順%>
    <col width="70px"><%'表示制御%>
</colgroup>
<tr>
    <td class="cell_header cell_center" nowrap><% cwStr(P_CON_COMMENT_COL_TITLE_MIDASHI) %></td>
    <td class="cell_header cell_center" nowrap><% cwStr(P_CON_COMMENT_COL_TITLE_MIDASHINAME) %></td>
    <td class="cell_header cell_center" nowrap><% cwStr(P_CON_COMMENT_COL_TITLE_HYOJI) %></td>
    <td class="cell_header cell_center" nowrap><% cwStr(P_CON_COMMENT_COL_TITLE_HYOJICONTROL) %></td>
</tr>
<%
End Sub


Sub asCreateHtml_ColMeisaiSearch_Field(ByVal vIdx, ByVal vIdxDisplay, ByVal vBlank)
'************************************************************************
'*  関数名      : Sub asCreateHtml_ColMeisaiSearch_Field()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    
    Dim xstrMidashi
    Dim xstrMidashiName
    Dim xstrOrder
    Dim xstrDisplayFlg
    Dim xstrColKubun_atCol
    Dim xstrRowKubun_atCol

    '空白か否かで、設定内容変更
    If vBlank = 0 Then
        xstrMidashi        = afGetMidashiGroupName(aparrRecordTbl(IDX_COMMENT_COL_KUBUN, vIdx))
        xstrMidashiName    = aparrRecordTbl(IDX_COMMENT_NAME, vIdx)
        xStrOrder          = aparrRecordTbl(IDX_DISPLAY_ORDER, vIdx)
        If xStrOrder = "99" then
            xStrOrder = ""
        else
            xStrOrder = CInt(aparrRecordTbl(IDX_DISPLAY_ORDER, vIdx))
        End If
        xstrDisplayFlg     = cfCompareToChecked(CInt(aparrRecordTbl(IDX_DISPLAY_FLG, vIdx)), -1)
        xstrColKubun_atCol = cInt(aparrRecordTbl(IDX_COMMENT_COL_KUBUN, vIdx))
        xstrRowKubun_atCol = P_CON_COMMENT_ROW_KUBUN_0

    Else
        xstrMidashi        = afGetMidashiGroupName(vIdxDisplay + 1)
        xstrMidashiName    = ""
        xStrOrder          = ""
        xstrDisplayFlg     = ""
        xstrColKubun_atCol = vIdxDisplay + 1
        xstrRowKubun_atCol = P_CON_COMMENT_ROW_KUBUN_0

    End If
%>
<tr>
    <td class="cell_header cell_center" nowrap>
        <span class="forLinkText spanDescriptionLink" onclick="cfShowDescription(this, 'EigyoNippoCommentMidashi')">
            <% cwStr(xstrMidashi) %>
        </span>
    </td>
    <td class="cell_field cell_center" nowrap>
        <input type="text" id="strCommentNameCol_<% cwStr(vIdxDisplay) %>" style="width: 295px;" maxlength="30"
         value="<% cwStr(xstrMidashiName) %>" />
    </td>
    <td class="cell_field cell_center" nowrap>
        <input type="text" class="txtNum4" id="strDisplayOrderCol_<% cwStr(vIdxDisplay) %>"  maxlength="1"
         value="<% cwStr(xStrOrder) %>" />
    </td>
    <td class="cell_field cell_center" nowrap>
        <input type="checkbox" id="blnDisplayFlgCol_<% cwStr(vIdxDisplay) %>"  class="blnDeleteFlg"
         value=1 <%cwStr(xstrDisplayFlg) %> />
    </td>
    <input type="hidden" id="strColKubun_atCol_<% cwStr(vIdxDisplay) %>" value="<% cwStr(xstrColKubun_atCol) %>" />
    <input type="hidden" id="strRowKubun_atCol_<% cwStr(vIdxDisplay) %>" value="<% cwStr(xstrRowKubun_atCol) %>" />
</tr>
<%
End Sub

Sub asCreateHtml_RowMeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_RowMeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
<colgroup>
    <col width="80px"><%'見出し%>
    <col width="300px"><%'見出し名称%>
    <col width="70px"><%'表示順%>
    <col width="70px"><%'表示制御%>
</colgroup>
<tr>
    <td class="cell_header cell_center" nowrap><% cwStr(P_CON_COMMENT_ROW_TITLE_MIDASHI) %></td>
    <td class="cell_header cell_center" nowrap><% cwStr(P_CON_COMMENT_ROW_TITLE_MIDASHINAME) %></td>
    <td class="cell_header cell_center" nowrap><% cwStr(P_CON_COMMENT_ROW_TITLE_HYOJI) %></td>
    <td class="cell_header cell_center" nowrap><% cwStr(P_CON_COMMENT_ROW_TITLE_HYOJICONTROL) %></td>
</tr>
<%
End Sub

Sub asCreateHtml_RowMeisaiSearch_Field(ByVal vIdx, ByVal vIdxDisplay, ByVal vBlank)
'************************************************************************
'*  関数名      : Sub asCreateHtml_RowMeisaiSearch_Field()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx        : インデックス（SQL結果の行数）
'*              : ByVal vIdxDisplay : インデックス（画面に渡す要素番号）
'*              : ByVal vBlank      : 空白設定か否か（空白なら1、空白じゃないなら0）
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************

    Dim xstrMidashi
    Dim xstrMidashiName
    Dim xstrOrder
    Dim xstrDisplayFlg
    Dim xstrColKubun_atRow
    Dim xstrRowKubun_atRow

    '空白か否かで、設定内容変更
    If vBlank = 0 Then
        xstrMidashi        = aparrRecordTbl(IDX_COMMENT_ROW_KUBUN, vIdx)
        xstrMidashiName    = aparrRecordTbl(IDX_COMMENT_NAME, vIdx)
        xStrOrder          = aparrRecordTbl(IDX_DISPLAY_ORDER, vIdx)
        If xStrOrder = "99" then
            xStrOrder = ""
        else
            xStrOrder = CInt(aparrRecordTbl(IDX_DISPLAY_ORDER, vIdx))
        End If
        xstrDisplayFlg     = cfCompareToChecked(CInt(aparrRecordTbl(IDX_DISPLAY_FLG, vIdx)), -1)
        xstrColKubun_atRow = P_CON_COMMENT_COL_KUBUN_0
        xstrRowKubun_atRow = aparrRecordTbl(IDX_COMMENT_ROW_KUBUN, vIdx) 

    Else
        xstrMidashi        = vIdxDisplay + 1
        xstrMidashiName    = ""
        xStrOrder          = ""
        xstrDisplayFlg     = ""
        xstrColKubun_atRow = P_CON_COMMENT_COL_KUBUN_0
        xstrRowKubun_atRow = vIdxDisplay + 1

    End If
%>
<tr>
    <td class="cell_header cell_center" nowrap>
        <% cwStr(xstrMidashi) %>
    </td>
    <td class="cell_field cell_center" nowrap>
        <input type="text" id="strCommentNameRow_<% cwStr(vIdxDisplay) %>" style="width: 295px;" maxlength="30"
         value="<% cwStr(xstrMidashiName) %>" />
    </td>
    <td class="cell_field cell_center" nowrap>
        <input type="text" class="txtNum4" id="strDisplayOrderRow_<% cwStr(vIdxDisplay) %>"  maxlength="1"
         value="<% cwStr(xStrOrder) %>" />
    </td>
    <td class="cell_field cell_center" nowrap>
        <input type="checkbox" id="blnDisplayFlgRow_<% cwStr(vIdxDisplay) %>"  class="blnDeleteFlg"
         value=1 <%cwStr(xstrDisplayFlg) %> />
    </td>
    <input type="hidden" id="strColKubun_atRow_<% cwStr(vIdxDisplay) %>" value="<% cwStr(xstrColKubun_atRow) %>" />
    <input type="hidden" id="strRowKubun_atRow_<% cwStr(vIdxDisplay) %>" value="<% cwStr(xstrRowKubun_atRow) %>" />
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
Function afGetMidashiGroupName(ByVal vMidashiKubun)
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
    
    If vMidashiKubun = "1" Then
      xstrGroupName = P_CON_COMMENT_COL_MIDASHI_1
    ElseIf vMidashiKubun = "2" Then
      xstrGroupName = P_CON_COMMENT_COL_MIDASHI_2
    ElseIf vMidashiKubun = "3" Then
      xstrGroupName = P_CON_COMMENT_COL_MIDASHI_3
    End If
    
    afGetMidashiGroupName = xstrGroupName
    
End Function
%>
