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
'*  ファイル名  : openPopupDownloadDocumentsLayer.asp
'*  機能概要    : 資料ダウンロードレイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    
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

    Call csCollectOperationLog("資料ダウンロードレイヤ表示処理開始")
    Call csOutputLogDebug("MAIN(openPopupDownloadDocumentsLayer.asp)", "資料ダウンロードレイヤAjax処理開始", agblnDebugMode)

    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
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
    
    Call csOutputLogDebug("MAIN(openPopupDownloadDocumentsLayer.asp)", "資料ダウンロードレイヤAjax処理終了", agblnDebugMode)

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
    ' フォーマット（POS種別）情報取得
    '--------------------------------------------------------
    If Not afGetMakerAndFormat() Then
        Exit Sub
    End If

End Sub


Function afGetMakerAndFormat()
'************************************************************************
'*  関数名      : afGetMakerAndFormat()
'*  機能概要    : メーカーとフォーマットの情報をまとめて取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    afGetMakerAndFormat = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "    TBL_相関.ﾒｰｶｰCD "
    xSql = xSql & "  , TBL_相関.POS種別 "
    xSql = xSql & "  , TBL_ﾒｰｶｰ.ﾒｰｶｰ名称 "
    xSql = xSql & "  , TBL_ﾌｫｰﾏｯﾄ.ﾌｫｰﾏｯﾄ名称 "
    xSql = xSql & "  , TBL_ﾌｫｰﾏｯﾄ.ﾏｯﾋﾟﾝｸﾞ資料保存ﾊﾟｽ "
    xSql = xSql & "FROM MNT_売上ﾃﾞｰﾀ取込ﾒｰｶｰﾌｫｰﾏｯﾄ相関 TBL_相関 WITH(NOLOCK) "
    xSql = xSql & "  INNER JOIN MNT_売上ﾃﾞｰﾀ取込POSﾒｰｶｰ TBL_ﾒｰｶｰ WITH(NOLOCK) "
    xSql = xSql & "  ON   TBL_相関.ﾒｰｶｰCD = TBL_ﾒｰｶｰ.ﾒｰｶｰCD "
    xSql = xSql & "  INNER JOIN MNT_売上ﾃﾞｰﾀ取込ﾌｫｰﾏｯﾄ TBL_ﾌｫｰﾏｯﾄ WITH(NOLOCK) "
    xSql = xSql & "  ON   TBL_相関.POS種別 = TBL_ﾌｫｰﾏｯﾄ.POS種別 "
    xSql = xSql & "WHERE "
    xSql = xSql & "  TBL_ﾌｫｰﾏｯﾄ.ﾏｯﾋﾟﾝｸﾞ資料保存ﾊﾟｽ <> '' "
    xSql = xSql & "  AND TBL_ﾌｫｰﾏｯﾄ.POS種別 NOT IN (?, ?) "
    xSql = xSql & "ORDER BY "
    xSql = xSql & "  TBL_相関.ﾒｰｶｰCD ASC "
    xSql = xSql & "  , TBL_相関.POS種別 ASC "
    Call xParameterList.AddNumeric(P_CON_POSTYPE_MANUAL,  2, 0)   'POS種別（手動連携）, numeric(2, 0)
    Call xParameterList.AddNumeric(P_CON_POSTYPE_NOTLINK, 2, 0)   'POS種別（連携なし）, numeric(2, 0)
    
    Set apMakerAndFormat = cfSelectArrayData(xSql, xParameterList, "afGetMakerAndFormat(default_vbsfunction.asp)")

    Select Case apMakerAndFormat.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apMakerAndFormat.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetMakerAndFormat = True

End Function

Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する（親処理）
'*  引数        : 無し
'*  備考            : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    %>
    <%
    Call asCreateHtml_List()

End Sub


Sub asCreateHtml_List()
'************************************************************************
'*  関数名      : asCreateHtml_List()
'*  機能概要    : 検索処理結果HTMLを出力する（リスト（テーブル）部分）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************

    Dim xMaxPage            '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xIdx
    Call csOutputLogDebug("asCreateHtml_List(openPopupRegistrationPosLayer.asp)", "asCreateHtml_List START", agblnDebugMode)

    
%>
<div class="clearfix divKensakuJyoken">
<table class="tbl_radius tbl_shadow " style="width:500px">

<%
If apMakerAndFormat.RecordCnt > 0 Then
    For xIdx = 0 To apMakerAndFormat.RecordCnt - 1
        Call asCreateHtml_MeisaiSearch_TableField(xIdx)
    Next
Else
    %>
    <tr class="cell_center">
        <td>
            資料が登録されていません
        </td>
    </tr>
    <%
End If
%>

</table>
</div>

<br />

<input type="hidden" id="hidOpenPopupResultDownload"    value="0" />
<input type="hidden" id="strSourceId" />

<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx            : インデックス
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xstrName
    xstrName = apMakerAndFormat.RecordTbl(P_CON_IDX_MAKERFORMAT_MAKERNAME, vIdx) & "／" & apMakerAndFormat.RecordTbl(P_CON_IDX_MAKERFORMAT_FORMATNAME, vIdx)
%>
<tr>
    <td class="cell_left" nowrap>
        <a href='<% cwStr(apMakerAndFormat.RecordTbl(P_CON_IDX_MAKERFORMAT_PATH, vIdx)) %>' target="_self"><% cwStr(xstrName) %></a>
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
<input type="hidden" id="hidOpenPopupResultDownload" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
