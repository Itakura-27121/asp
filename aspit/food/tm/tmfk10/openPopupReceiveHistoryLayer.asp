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
'*  ファイル名  : openPopupReceiveHistoryLayer.asp
'*  機能概要    : 検索履歴表示レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 16.12.19 取込結果レイヤ－で取込無しの表示に対応 by 鈴木
'************************************************************************
    
    Dim apstrDateFrom
    Dim apstrDateTo

    Dim apSelectResult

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
    aplngKigyoCd                = apRequestDataMap.GetLng("idKigyoCd", 0)
    aplngTenpoCd                = apRequestDataMap.GetLng("idTenpoCd", 0)
    aplngPosType                = apRequestDataMap.GetLng("idPosType", 0)
    apstrDateFrom               = apRequestDataMap.GetStrNullToDefault("idWorkDateFrom", "")
    apstrDateTo                 = apRequestDataMap.GetStrNullToDefault("idWorkDateTo", "")

    Call csOutputLogDebug("MAIN(openPopupReceiveHistoryLayer.asp)", "aplngKigyoCd  =" & aplngKigyoCd, agblnDebugMode)
    Call csOutputLogDebug("MAIN(openPopupReceiveHistoryLayer.asp)", "aplngTenpoCd  =" & aplngTenpoCd, agblnDebugMode)
    Call csOutputLogDebug("MAIN(openPopupReceiveHistoryLayer.asp)", "aplngPosType  =" & aplngPosType, agblnDebugMode)
    Call csOutputLogDebug("MAIN(openPopupReceiveHistoryLayer.asp)", "apstrDateFrom =" & apstrDateFrom, agblnDebugMode)
    Call csOutputLogDebug("MAIN(openPopupReceiveHistoryLayer.asp)", "apstrDateTo   =" & apstrDateTo, agblnDebugMode)

    If apstrDateFrom = "" Then
        '指定がなければデフォルトで１０日前
        apstrDateFrom = Left(cStr(DateAdd("d", -10, cDate(cfSetDateTime()))), 10)
    End If
    If apstrDateTo = "" Then
        '指定がなければデフォルトで当日
        apstrDateTo = Left(cfSetDateTime(), 10)
    End If

    'スペースと時間付加
    apstrDateFrom = Left(apstrDateFrom, 10) & " 00:00:00"
    apstrDateTo = Left(apstrDateTo, 10) & " 23:59:59"

    Call csOutputLogDebug("MAIN(openPopupReceiveHistoryLayer.asp)", "apstrDateFrom（読み替え後） =" & apstrDateFrom, agblnDebugMode)
    Call csOutputLogDebug("MAIN(openPopupReceiveHistoryLayer.asp)", "apstrDateTo（読み替え後）   =" & apstrDateTo, agblnDebugMode)

    '日時設定
    apdateSearchDateFrom = cDate(apstrDateFrom)
    apdateSearchDateTo   = cDate(apstrDateTo)

    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    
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
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Or aplngResultCode = G_CON_RESULT_CODE_NO_DATA Then
        Call asCreateHtml_MeisaiSearch()
    Else
        Call asCreateHtml_MeisaiSearch_Error()
    End If
    Set apRequestDataMap = Nothing
    
    Call csOutputLogDebug("MAIN(openPopupReceiveHistoryLayer.asp)", "集信履歴レイヤAjax処理終了", agblnDebugMode)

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
    ' 対象履歴データの取得
    '--------------------------------------------------------
    If Not afGet_ReceiveHistory() Then
        Exit Sub
    End If

    '--------------------------------------------------------
    ' 検索対象情報の取得
    '--------------------------------------------------------
    If Not afGet_TargetInformation() Then
        Exit Sub
    End If
    
End Sub

Function afGet_ReceiveHistory()
'************************************************************************
'*  関数名      : afGet_ReceiveHistory
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xTemp
    Dim xTempCnt
    Dim xTempTbl()
    Dim xIdx
    
    afGet_ReceiveHistory = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "    TBL_MAIN.[企業CD] "                                  ' 0：企業CD
    xSql = xSql & "  , TBL_MAIN.[店舗CD] "                                  ' 1：店舗CD
    xSql = xSql & "  , TBL_MAIN.[売上日] "                                  ' 2：売上日
    xSql = xSql & "  , TBL_MAIN.[取込日時] "                                ' 3：取込日時
    xSql = xSql & "  , TBL_MAIN.[取込結果] "                                ' 4：取込結果
    xSql = xSql & "  , TBL_MAIN.[備考] "                                    ' 5：備考
    xSql = xSql & "  , TBL_MAIN.[POS種別] "                                 ' 6：POS種別
    xSql = xSql & "  , TBL_MAIN.[ﾌﾟﾛｸﾞﾗﾑID] "                               ' 7：ﾌﾟﾛｸﾞﾗﾑID
    xSql = xSql & "  , TBL_MAIN.[結果送信ﾒｰﾙｱﾄﾞﾚｽ] "                        ' 8：結果送信ﾒｰﾙｱﾄﾞﾚｽ
    xSql = xSql & "  , TBL_MAIN.[送信済ﾌﾗｸﾞ] "                              ' 9：送信済みﾌﾗｸﾞ
    xSql = xSql & "  , ISNULL(TBL_ﾌｫｰﾏｯﾄ.[ﾌｫｰﾏｯﾄ名称],'') AS ﾌｫｰﾏｯﾄ名称 "   '10：ﾌｫｰﾏｯﾄ名称
    xSql = xSql & "FROM [L_POS取込結果F] TBL_MAIN "
    xSql = xSql & "LEFT JOIN [MNT_売上ﾃﾞｰﾀ取込ﾌｫｰﾏｯﾄ] TBL_ﾌｫｰﾏｯﾄ WITH(NOLOCK) "
    xSql = xSql & "  ON   TBL_MAIN.POS種別 = TBL_ﾌｫｰﾏｯﾄ.POS種別 "
    xSql = xSql & "WHERE "
    xSql = xSql & "       [企業CD]   = ? "
    xSql = xSql & "  AND  [店舗CD]   = ? "
    xSql = xSql & "  AND  [取込日時] >= ?  "
    xSql = xSql & "  AND  [取込日時] <= ?  "
    xSql = xSql & "ORDER BY "
    xSql = xSql & "  TBL_MAIN.取込日時 DESC "
    xSql = xSql & "  , TBL_MAIN.売上日 DESC "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    Call xParameterList.AddVarchar(apstrDateFrom, 19)       '取込日時（FROM）, varchar(19)
    Call xParameterList.AddVarchar(apstrDateTo, 19)         '取込日時（TO）, varchar(19)
    
    Set apSelectResult = cfSelectArrayData(xSql, xParameterList, "afGet_ReceiveHistory(openPopupReceiveHistoryLayer.asp)")

    Select Case apSelectResult.Code
    Case SQL_SUCCESS
        aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
    Case Else
        'SQL_NG
        If apSelectResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGet_ReceiveHistory = True
    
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
'*  関数名      : asCreateHtml_Header()
'*  機能概要    : 検索処理結果HTMLを出力する（ヘッダ部分、日付指定部分まで含む）
'*  引数        : 無し
'*  備考            : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************


    
    Dim xKigyoName   
    Dim xTenpoName   
    Dim xMakerName   
    Dim xFormatName  
    Dim xKeiroName   
    Dim xPosName

    xKigyoName   = ""
    xTenpoName   = ""
    xMakerName   = ""
    xFormatName  = ""
    xKeiroName   = ""
    xPosName     = ""
    
    If apTargetInformation.RecordCnt > 0 Then
        '対象データが取れた場合のみ、名称セット
        xKigyoName  = apTargetInformation.RecordTbl(P_CON_TARGET_IDX_KIGYONAME, 0)
        xTenpoName  = apTargetInformation.RecordTbl(P_CON_TARGET_IDX_TENPONAME, 0)
        xMakerName  = apTargetInformation.RecordTbl(P_CON_TARGET_IDX_MAKERNAME, 0)
        xFormatName = apTargetInformation.RecordTbl(P_CON_TARGET_IDX_FORMATNAME, 0)
        xKeiroName  = apTargetInformation.RecordTbl(P_CON_TARGET_IDX_KEIRONAME, 0)
        xPosName    = apTargetInformation.RecordTbl(P_CON_TARGET_IDX_POSNAME, 0)
    End If
%>
<div class="clearfix">
    <div class="divKensakuJyoken left" style="margin : 5px;">
        <table>
        <tr>
            <td width="110px">企業名</td>
            <td>：</td>
            <td width="240px"><% cwStr(xKigyoName) %></td>
            <td width="110px">店舗名</td>
            <td>：</td>
            <td width="240px"><% cwStr(xTenpoName) %></td>
        </tr>
        <tr>
            <td width="110px">売上連携メーカー</td>
            <td>：</td>
            <td width="240px"><% cwStr(xMakerName) %></td>
            <td width="110px">フォーマット</td>
            <td>：</td>
            <td width="240px"><% cwStr(xFormatName) %></td>
        </tr>
        <tr>
            <td width="110px">集信経路</td>
            <td>：</td>
            <td width="240px"><% cwStr(xKeiroName) %></td>
            <td width="110px">機種名</td>
            <td>：</td>
            <td width="240px"><% cwStr(xPosName) %></td>
        </tr>
        </table>
    </div>
</div>
<div>
    <table>
    <tr>
        <td width="300px" style="text-align:center">
            <input type="text" class="txtNum4" id="dateSearchDateFrom_Y" value="<% cwStr(cfYear(apdateSearchDateFrom)) %>" />年
            <select id="dateSearchDateFrom_M" aspitdate="true"  >
                <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateSearchDateFrom), "") %>
            </select>月
            <select id="dateSearchDateFrom_D" aspitdate="true"  >
                <% Call csMakeNumberList(1, 31, 2, cfDay(apdateSearchDateFrom), "") %>
            </select>日
            <span id="dateSearchDateFrom_W"><% cwStr("(" & WeekdayName(Weekday(apdateSearchDateFrom), True) & ")") %></span>
            <img name="imgSearchDateFrom_Calender" id="dateSearchDateFrom_Cal" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します"  />
            <input type="hidden" id="idSearchDateFrom" value="<% cwStr(apdateSearchDateFrom) %>" />

        </td>
        <td>
            ～
        </td>
        <td width="300px" style="text-align:center">
            <input type="text" class="txtNum4" id="dateSearchDateTo_Y" value="<% cwStr(cfYear(apdateSearchDateTo)) %>" />年
            <select id="dateSearchDateTo_M" aspitdate="true"  >
                <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateSearchDateTo), "") %>
            </select>月
            <select id="dateSearchDateTo_D" aspitdate="true"  >
                <% Call csMakeNumberList(1, 31, 2, cfDay(apdateSearchDateTo), "") %>
            </select>日
            <span id="dateSearchDateTo_W"><% cwStr("(" & WeekdayName(Weekday(apdateSearchDateTo), True) & ")") %></span>
            <img name="imgSearchDateTo_Calender" id="dateSearchDateTo_Cal" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します"  />
            <input type="hidden" id="idSearchDateTo" value="<% cwStr(apdateSearchDateTo) %>" />
        </td>
        <td width="200px">
            <img src="<% cwStr(G_CON_IMG_BTN_REDISPLAY) %>" name="imgSearchRedo" id="idSearchRedo" class="img_button" onclick="">
        </td>
    </tr>
    </table>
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
'************************************************************************

    Dim xMaxPage            '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xIdx
    Call csOutputLogDebug("asCreateHtml_List(openPopupReceiveHistoryLayer.asp)", "asCreateHtml_List START", agblnDebugMode)

    
%>
<table class="tbl_radius tbl_shadow tbl_border">
<%
Call asCreateHtml_MeisaiSearch_TableHeader()
If apSelectResult.RecordCnt > 0 Then
    Dim xstrPreKigyoName
    xstrPreKigyoName = ""
    For xIdx = 0 To apSelectResult.RecordCnt - 1
        Call asCreateHtml_MeisaiSearch_TableField(xIdx)
    Next
End If
%>
</table>
<input type="hidden" id="hidOpenPopupResult"    value="<% cwStr(aplngResultCode) %>" />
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
    Call csOutputLogDebug("asCreateHtml_MeisaiSearch_TableHeader(openPopupReceiveHistoryLayer.asp)", "asCreateHtml_MeisaiSearch_TableHeader START", agblnDebugMode)
%>

<tr>
    <td class="cell_header cell_center" width="150px" nowrap>集信日時</td>
    <td class="cell_header cell_center" width="150px" nowrap>売上日</td>
    <td class="cell_header cell_center" width="120px" nowrap>集信結果</td>
    <td class="cell_header cell_center" width="120px" nowrap>日別売上取込結果</td>
    <td class="cell_header cell_center" width="150px" nowrap>集信時フォーマット</td>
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
'************************************************************************

    Const IDX_KIGYOCD     = 0   ' 0：企業CD
    Const IDX_TENPOCD     = 1   ' 1：店舗CD
    Const IDX_URIAGEDAY   = 2   ' 2：売上日
    Const IDX_RECEIVEDAY  = 3   ' 3：取込日時
    Const IDX_RESULT      = 4   ' 4：取込結果
    Const IDX_MEMO        = 5   ' 5：備考
    Const IDX_POSTYPE     = 6   ' 6：POS種別
    Const IDX_PROGRAMID   = 7   ' 7：ﾌﾟﾛｸﾞﾗﾑID
    Const IDX_MAILADDRESS = 8   ' 8：結果送信ﾒｰﾙｱﾄﾞﾚｽ
    Const IDX_SENDFLAG    = 9   ' 9：送信済みﾌﾗｸﾞ
    Const IDX_FORMATNAME  = 10  '10：ﾌｫｰﾏｯﾄ名称

    Dim xReceiveStatus
    Dim xUriageTorikomiStatus
    Dim xStyleColor

    '色は何もなければ黒
    xStyleColor = ""

    '集信結果
    If isnull(apSelectResult.RecordTbl(IDX_RESULT, vIdx)) Then
        'NULLの場合は固定でエラー
        xReceiveStatus = "エラー"
        xUriageTorikomiStatus = "エラー"
    Else 
        Select Case cLng(apSelectResult.RecordTbl(IDX_RESULT, vIdx))
            Case 1, 2, 8   '1:正常、2：保留あつかい、8：取込無し
                xReceiveStatus = "正常終了"
            Case Else
                xReceiveStatus = "エラー"
        End Select
        '売上取込結果
        Select Case cLng(apSelectResult.RecordTbl(IDX_RESULT, vIdx))
            Case 0  '0：－
                xUriageTorikomiStatus = "－"
            Case 1  '1:正常
                xUriageTorikomiStatus = "通常"
            Case 2  '2：保留あつかい
                xUriageTorikomiStatus = "保留"
                '保留時、色指定「赤」
                xStyleColor = "color:red"
            Case 8  '8：取込無し
                xUriageTorikomiStatus = "取込無し"
                xStyleColor = "color:red"
            Case 9
                xUriageTorikomiStatus = "エラー"
            Case Else
                xUriageTorikomiStatus = ""
        End Select

    End If

%>
<tr>
    <% '取込日時（集信日時）' %>
    <td class="cell_field cell_center">
        <label><% cwStr(apSelectResult.RecordTbl(IDX_RECEIVEDAY, vIdx)) %></label>
    </td>
    <% '売上日' %>
    <td class="cell_field cell_center">
        <label><% cwStr(apSelectResult.RecordTbl(IDX_URIAGEDAY, vIdx)) %></label>
    </td>
    <% '集信結果' %>
    <td class="cell_field cell_center">
        <label><% cwStr(xReceiveStatus) %></label>
    </td>
    <% '売上取込結果' %>
    <td class="cell_field cell_center">
        <label style="<% cwStr(xStyleColor) %>"><% cwStr(xUriageTorikomiStatus) %></label>
    </td>
    <% 'ﾌｫｰﾏｯﾄ名称' %>
    <td class="cell_field cell_center">
        <label><% cwStr(apSelectResult.RecordTbl(IDX_FORMATNAME, vIdx)) %></label>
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
<input type="hidden" id="hidOpenPopupResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
