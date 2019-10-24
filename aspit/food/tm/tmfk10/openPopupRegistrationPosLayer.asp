<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfk10/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : openPopupRegistrationPosLayer.asp
'*  機能概要    : POS端末登録レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 18.7.6 No.18_031 CXD値引連携、No.18_034 売上データDL②対応 by 八太
'************************************************************************
    
    Dim aplngUpdateMode
    Dim aplngUpdateResult
    Dim aplngRowCount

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
    agstrLogName                = apRequestDataMap.GetStr("strLogName")
    aplngMakerCd                = apRequestDataMap.GetLng("idMakerCd", 0)
    aplngUpdateMode             = apRequestDataMap.GetLng("idUpdateMode", 0)
    aplngRowCount               = apRequestDataMap.GetLng("idRowCountPosList", 0)

    Call csCollectOperationLog("POS端末登録レイヤ処理【モード（0：検索、1：登録）…" & aplngUpdateMode & "】")

    Call csOutputLogDebug("MAIN(openPopupRegistrationPosLayer.asp)", "agstrLogName    =" & agstrLogName, agblnDebugMode)
    Call csOutputLogDebug("MAIN(openPopupRegistrationPosLayer.asp)", "aplngMakerCd    =" & aplngMakerCd, agblnDebugMode)
    Call csOutputLogDebug("MAIN(openPopupRegistrationPosLayer.asp)", "aplngUpdateMode =" & aplngUpdateMode, agblnDebugMode)

    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    apstrWorkCreateDate         = cfSetDatetime()
    aplngResultCode             = G_CON_RESULT_CODE_SUCCESSFUL
    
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
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_MeisaiSearch()
    Else
        Call asCreateHtml_MeisaiSearch_Error()
    End If
    Set apRequestDataMap = Nothing
    
    Call csOutputLogDebug("MAIN(openPopupRegistrationPosLayer.asp)", "POS端末登録レイヤAjax処理終了", agblnDebugMode)

Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    
    If apblnIsError Then
        'エラー動作の確認
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If
    

    '--------------------------------------------------------
    ' 削除－登録（トランザクションあり）
    '--------------------------------------------------------
    aplngUpdateResult = 0
    If cLng(aplngUpdateMode) = 1 Then
        objConn.BeginTrans
        If Not afDeletePosByMaker() Then
            objConn.RollbackTrans
            Exit Sub
        End If
        If Not afInsertPosByMaker() Then
            objConn.RollbackTrans
            Exit Sub
        End If
        objConn.CommitTrans
        '更新済みON
        aplngUpdateResult = 1
    End If


    '--------------------------------------------------------
    ' 現時点の登録情報取得
    '--------------------------------------------------------
    If Not afGetUsablePosNameByMaker() Then
        Exit Sub
    End If

    '--------------------------------------------------------
    ' メーカーの一覧取得
    '--------------------------------------------------------
    If Not afGetUsableMaker() Then
        Exit Sub
    End If
    
End Sub


Function afDeletePosByMaker()
'************************************************************************
'*  関数名      : afDeletePosByMaker
'*  機能概要    : POS機種テーブルをﾒｰｶｰ単位で削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeletePosByMaker = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [M_売上ﾃﾞｰﾀ取込機種] "
    xSql = xSql & " WHERE "
    xSql = xSql & "       [ﾒｰｶｰCD] = ? "

    Call xParameterList.AddNumeric(aplngMakerCd, 2, 0)      'ﾒｰｶｰCD, numeric(2, 0)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeletePosByMaker(openPopupRegistrationPosLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeletePosByMaker = True
    Case Else
        'SQL_NG
        afDeletePosByMaker = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afInsertPosByMaker()
'************************************************************************
'*  関数名      : afInsertPosByMaker
'*  機能概要    : POS機種テーブルをメーカー単位で登録（親処理）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    afInsertPosByMaker = false
    Dim xIdx
    For xIdx = 0 To aplngRowCount - 1
        '値取得
        Dim xstrPosName
        Dim xlngOrder
        Dim xchkDelete
        xstrPosName = Trim(cStr(apRequestDataMap.GetStrNullToDefault("idPosName_" & xIdx, "")))
        xlngOrder   = apRequestDataMap.GetLng("idPosOrder_" & xIdx, 99)
        xchkDelete  = apRequestDataMap.GetLng("idPosDelete_" & xIdx, 0)
        
        Call csOutputLogDebug("afInsertPosByMaker(openPopupRegistrationPosLayer.asp)", "xstrPosName  =" & xstrPosName , agblnDebugMode)
        Call csOutputLogDebug("afInsertPosByMaker(openPopupRegistrationPosLayer.asp)", "xlngOrder    =" & xlngOrder   , agblnDebugMode)
        Call csOutputLogDebug("afInsertPosByMaker(openPopupRegistrationPosLayer.asp)", "xchkDelete   =" & xchkDelete  , agblnDebugMode)

        If xstrPosName = "" Or xchkDelete <> 0 Then
            '名称が空、または削除対象の場合は登録しない
        Else
            If Not afInsertPosByMakerOneLine(xstrPosName, xlngOrder) Then
                Exit Function
            End If
        End If

    Next 
    afInsertPosByMaker = true
End Function
     
Function afInsertPosByMakerOneLine(byVal vstrPosName, byVal vlngOrder)
'************************************************************************
'*  関数名      : afInsertPosByMakerOneLine
'*  機能概要    : POS機種テーブルをﾒｰｶｰ単位でINSERT（実処理）
'*  引数        : byval：vstrPosName:POS名称
'*              : byval：vlngOrder  :表示順
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    afInsertPosByMakerOneLine = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO M_売上ﾃﾞｰﾀ取込機種( "
    xSql = xSql & "  ﾒｰｶｰCD "
    xSql = xSql & "  , POS機種名 "
    xSql = xSql & "  , 表示順 "
    xSql = xSql & "  , ﾕｰｻﾞID "
    xSql = xSql & "  , 更新日付 "
    xSql = xSql & ") "
    xSql = xSql & "VALUES ( "
    xSql = xSql & "   ? " 'ﾒｰｶｰCD
    xSql = xSql & " , ? " 'POS機種名
    xSql = xSql & " , ? " '表示順
    xSql = xSql & " , ? " 'ﾕｰｻﾞID
    xSql = xSql & " , ? " '更新日付
    xSql = xSql & " ) "

    Call xParameterList.AddNumeric(aplngMakerCd, 2, 0)      'ﾒｰｶｰCD, numeric(2, 0)
    Call xParameterList.AddVarchar(vstrPosName, 50)         'POS名,  varchar(20)
    Call xParameterList.AddNumeric(vlngOrder, 2, 0)         '表示順, numeric(2, 0)
    Call xParameterList.AddVarchar(Session("LogonID"), 8)   'ﾕｰｻﾞID
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)     '更新日付

    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertPosByMakerOneLine(openPopupRegistrationPosLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertPosByMakerOneLine = True
    Case Else
        'SQL_NG
        afInsertPosByMakerOneLine = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する（親処理）
'*  引数        : 無し
'*  備考            : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************

    Call asCreateHtml_Header()

    Call asCreateHtml_List()

End Sub

Sub asCreateHtml_Header()
'************************************************************************
'*  関数名      : asCreateHtml_MeisaiSearch_Header()
'*  機能概要    : 検索処理結果HTMLを出力する（ヘッダ部分、日付指定部分まで含む）
'*  引数        : 無し
'*  備考            : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    
%>
<div class="clearfix">
    <div class="left" style="margin : 5px;">
        <table>
        <tr>
            <td class="cell_header" style="width:100px">ＰＯＳメーカー</td>
            <td class="cell_field" style="width:250px">
                <% 'メーカーSELECTBOX作成共通化（登録と同じ）
                Call asCreateHtml_UsableMaker("idUsableMakerPos") 
                %>
            </td>
            <td class="cell_center" style="width:200px">
                <img src="<% cwStr(G_CON_IMG_BTN_SUB_SEARCH) %>" id="imgBtnPosSearch_Redo" name="imgBtnPosSearch_Redo" class="img_button" >
            </td>
        </tr>
        </table>
    </div>
</div>

<%
End Sub


Sub asCreateHtml_List()
'************************************************************************
'*  関数名      : asCreateHtml_List()
'*  機能概要    : 検索処理結果HTMLを出力する（リスト（テーブル）部分）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 18.7.6 No.18_031 CXD値引連携、No.18_034 売上データDL②対応 by 八太
'************************************************************************

    Dim xMaxPage            '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xIdx
    Call csOutputLogDebug("asCreateHtml_List(openPopupRegistrationPosLayer.asp)", "asCreateHtml_List START", agblnDebugMode)

    
%>
<div class="divTextLeft">
    ※機種名は全角25文字まで入力可能です。
    <br />
    ※全角半角違いの同一機種名の登録はできません。
</div>
<table class="tbl_radius tbl_shadow tbl_border">
<tbody id="tbodyMeisai_PosList">
<%
Call asCreateHtml_MeisaiSearch_TableHeader()
If apUsablePosName.RecordCnt > 0 Then
    For xIdx = 0 To apUsablePosName.RecordCnt - 1
        Call asCreateHtml_MeisaiSearch_TableField(xIdx)
    Next
End If
%>
</tbody>
</table>

<br />

<div style="width:100%;text-align:right;" id="divRegistPosFooter">
<table style="width:100%">
    <tr>
        <td class="cell_center cell_upper">
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_ADD_ROW) %>" id="imgBtnAddLinePos" name="imgBtnAddLinePos" class="img_button" onclick="">
        </td>
        <td class="cell_right">
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_INSERT) %>" id="imgBtnCommitPos" name="imgBtnCommitPos" class="img_button" onclick="">
        </td>
    </tr>

</table>
</div>

<table class="nodisp">
<tbody id="tbodyBase_PosList">
    <tr>
        <td class="cell_field cell_center" nowrap>
            <input type="text" class="idPosName txt_100per" maxlength="50" value="" />
        </td>
        <td class="cell_field cell_center" nowrap>
            <input type="text" class="idPosOrder txtNum4" maxlength="2" value="" />
        </td>
        <td class="cell_field cell_center" nowrap>
        </td>
    </tr>
</tbody>
</table>


<input type="hidden" id="idRowCountPosList" value="<% cwStr(apUsablePosName.RecordCnt) %>" />
<input type="hidden" id="idUpdateMode"      value="0" />
<input type="hidden" id="idUpdateResult"    value="<% cwStr(aplngUpdateResult) %>" />
<input type="hidden" id="idDisplayMakerCd"  value="<% cwStr(aplngMakerCd) %>" />

<input type="hidden" id="hidOpenPopupResultPos"    value="0" />
<input type="hidden" id="strSourceId" />

<input type="hidden" id="idKigyoCd"  value="<% cwStr(aplngKigyoCd) %>" />
<input type="hidden" id="idTenpoCd"  value="<% cwStr(aplngTenpoCd) %>" />
<input type="hidden" id="idPosType"  value="<% cwStr(aplngPosType) %>" />
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Call csOutputLogDebug("asCreateHtml_MeisaiSearch_TableHeader(openPopupRegistrationPosLayer.asp)", "asCreateHtml_MeisaiSearch_TableHeader START", agblnDebugMode)
%>

<tr>
    <td class="cell_header cell_center" width="440px" nowrap>機種名</td>
    <td class="cell_header cell_center" width="50px" nowrap>表示順</td>
    <td class="cell_header cell_center" width="50px" nowrap>削除</td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx            : インデックス
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 18.7.6 No.18_031 CXD値引連携、No.18_034 売上データDL②対応 by 八太
'************************************************************************
%>
<tr>
    <td class="cell_field cell_center" nowrap>
        <input type="text" id="idPosName_<% cwStr(vIdx) %>" class="txt_100per" maxlength="50" value="<% cwStr(apUsablePosName.RecordTbl(P_CON_IDX_POSNAME_NAME, vIdx)) %>" />
    </td>
    <td class="cell_field cell_center" nowrap>
        <input type="text" id="idPosOrder_<% cwStr(vIdx) %>" class="txtNum4" maxlength="2" value="<% cwStr(apUsablePosName.RecordTbl(P_CON_IDX_POSNAME_HYOJIJYUN, vIdx)) %>" />
    </td>
    <td class="cell_field cell_center" nowrap>
        <input type="checkbox" id="idPosDelete_<% cwStr(vIdx) %>" value="<% cwStr(vIdx) %>"  />
        <input type="hidden" id="idPosUsedCount_<% cwStr(vIdx) %>" value="<% cwStr(apUsablePosName.RecordTbl(P_CON_IDX_POSNAME_USED_COUNT, vIdx)) %>">
        <input type="hidden" id="idPosNameOriginal_<% cwStr(vIdx) %>" value="<% cwStr(apUsablePosName.RecordTbl(P_CON_IDX_POSNAME_NAME, vIdx)) %>">
    </td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidOpenPopupResultPos" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
