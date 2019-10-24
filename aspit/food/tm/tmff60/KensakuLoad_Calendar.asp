<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmff60/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : KensakuLoad_Calendar.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
'************************************************************************

    Dim apSelectNengetsu    '選択年月
    Dim apTenkyubiCount     '店休日設定日数
    Dim apMinNengetsu       '最小年月
    Dim apMaxNengetsu       '最大年月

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
    apSelectNengetsu            = apRequestDataMap.GetStr("strSelectNengetsu")
    apblnIsError                = apRequestDataMap.GetBool("blnIsError")
    aplngCurrentPage            = apRequestDataMap.GetLng("lngCurrentPage", 1)
    apSelectTenpoCode           = apRequestDataMap.GetLng("hidTenpoCode", 0)
    apSelectTenpoName           = apRequestDataMap.GetStr("hidTenpoName")
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    If apstrSourceId = "" Then
        Call csCollectOperationLog("検索実行")
    End If
    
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
        Call asCreateHtml_MeisaiSearch()
    Else
        Call asCreateHtml_MeisaiSearch_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
'************************************************************************
    
    If apblnIsError Then
        'エラー動作の確認
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If
    
        
    apSelectTenpoName = afSelectTenpoShortName(aplngLogonKigyoCd, apSelectTenpoCode)

    apTenkyubiCount = afGetTenkyubiCount()
    
    '--------------------------------------------------------
    ' 最大、最小年月を取得
    '--------------------------------------------------------
    If Not afGetMaxMinNengetsu() Then
        Exit Sub
    End If

    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetDataList() Then
        Exit Sub
    End If
    
End Sub

Function afGetMaxMinNengetsu()
'************************************************************************
'*  関数名      : Function afGetMaxMinNengetsu
'*  機能概要    : 最大、最小年月を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    Const X_CON_COL_MIN_NENGETSU = 0
    Const X_CON_COL_MAX_NENGETSU = 1
    
    afGetMaxMinNengetsu = False
    
    Set xParameterList = New ParameterList
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  Z_年月日_最小年月.最小年月 "
    xSql = xSql & "  , Z_年月日_最大年月.最大年月 "
    xSql = xSql & "FROM (SELECT MIN(LEFT (年月日, 7)) AS 最小年月 "
    xSql = xSql & "     FROM Z_年月日 WITH(NOLOCK)) AS Z_年月日_最小年月 "

    xSql = xSql & "  , (SELECT MAX(LEFT (年月日, 7)) AS 最大年月 "
    xSql = xSql & "     FROM Z_年月日 WITH(NOLOCK)) AS Z_年月日_最大年月 "

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetMaxMinNengetsu(KensakuLoad_Calendar.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        apMinNengetsu = xDBResult.RecordTbl(X_CON_COL_MIN_NENGETSU, 0)
        apMaxNengetsu = xDBResult.RecordTbl(X_CON_COL_MAX_NENGETSU, 0)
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
    
    afGetMaxMinNengetsu = True
    
End Function

Function afGetDataList()
'************************************************************************
'*  関数名      : Function afGetDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetDataList = False
    
    Set xParameterList = New ParameterList    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " Z_年月日.年月日"                                                                   '0
    xSql = xSql & " , CASE WHEN 休日名称 IS NULL THEN '平日' ELSE 休日名称 END AS 休日名称 "           '1
    xSql = xSql & " , CASE WHEN 店休日ﾌﾗｸﾞ IS NULL THEN 0 ELSE 店休日ﾌﾗｸﾞ END AS 店休日ﾌﾗｸﾞ "          '2
    xSql = xSql & " , CASE WHEN 祝祭日ﾌﾗｸﾞ IS NULL THEN 0 ELSE 祝祭日ﾌﾗｸﾞ END AS 祝祭日ﾌﾗｸﾞ "          '3
    xSql = xSql & " FROM Z_年月日 WITH(NOLOCK)"

    '******************************************
    '               店休日取得
    '******************************************

    xSql = xSql & "  LEFT JOIN "
    xSql = xSql & "  (SELECT "
    xSql = xSql & "    M_店休日.年月日 "
    xSql = xSql & "    , 1 AS 店休日ﾌﾗｸﾞ "
    xSql = xSql & "  FROM M_店休日 WITH(NOLOCK) "
    xSql = xSql & "  WHERE "
    xSql = xSql & "    M_店休日.企業CD = ? "
    xSql = xSql & "    AND M_店休日.店舗CD = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)             '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(apSelectTenpoCode, 4, 0)             '店舗CD, numeric(4, 0)
    xSql = xSql & "   ) AS 店休日 "
    xSql = xSql & "  ON Z_年月日.年月日 = 店休日.年月日 "

    '******************************************
    '               祝祭日取得
    '******************************************
    
    xSql = xSql & "  LEFT JOIN "
    xSql = xSql & "  (SELECT "
    xSql = xSql & "    M_祝祭日.年月日 "
    xSql = xSql & "    , M_祝祭日.名称  AS 休日名称 "
    xSql = xSql & "    , 1 AS 祝祭日ﾌﾗｸﾞ "
    xSql = xSql & "  FROM M_祝祭日 WITH(NOLOCK) "
    xSql = xSql & "   ) AS 祝祭日 "
    xSql = xSql & "  ON Z_年月日.年月日 = 祝祭日.年月日 "

    '******************************************
    '                 条件式
    '******************************************

    xSql = xSql & " WHERE Z_年月日.年月日 LIKE ? "
    xSql = xSql & " ORDER BY Z_年月日.年月日 "
    Call xParameterList.AddVarchar(apSelectNengetsu & "%", 8)   '選択年月, varchar(8)
    
    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetDataList(KensakuLoad_Calendar.asp)")
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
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
    
    afGetDataList = True
    
End Function

Function afGetTenkyubiCount()
'************************************************************************
'*  関数名      : Function afGetTenkyubiCount
'*  機能概要    : 店休日の設定日数得処理
'*  引数        : なし
'*  戻り値      : 店休日設定日数
'*  備考        :
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
'************************************************************************
Dim xSql
Dim xParameterList
Dim xDBResult
	
    Set xParameterList = New ParameterList
	'SQL文
    xSql = xSql & "SELECT "
    xSql = xSql & "  COUNT(LEFT (M_店休日.年月日, 7)) "
    xSql = xSql & "FROM M_店休日 WITH(NOLOCK) "
    xSql = xSql & "WHERE M_店休日.年月日 LIKE ? "
    xSql = xSql & "  AND M_店休日.企業CD = ? "
    xSql = xSql & "  AND M_店休日.店舗CD = ? "
    xSql = xSql & "GROUP BY LEFT (M_店休日.年月日, 7) "
    Call xParameterList.AddVarchar(apSelectNengetsu & "%", 8)           '選択年月, varchar(8)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)             '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(apSelectTenpoCode, 4, 0)             '店舗CD, numeric(4, 0)
	
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetTenkyubiCount(KensakuLoad_Calendar.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afGetTenkyubiCount = CLng(xDBResult.FirstData)
    Case SQL_DATA_NONE
        afGetTenkyubiCount = 0
    Case Else
        'SQL_NG & SQL_DATA_NONE
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    Set xParameterList = Nothing
	
End Function

Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
'************************************************************************
    If apstrSourceId = "" Then
        '検索ボタン押下時
    If Not apblnIsTenpo Then
%>
<div class="clearfix">
    <div class="divKensakuJyoken left" style="margin : 7px;">
        <table>
        <tr>
            <td width="100px">
                <span>店舗名</span>
            </td>
            <td>：</td>
            <td width="212px">
                <span><%cwStr(apSelectTenpoName) %></span>
            </td>
        </tr>
        </table>
    </div>
</div>
<%
    End If
%>
<div id="divResult_MeisaiSearch" style="padding-left:7px;">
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
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
'************************************************************************
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xPrevNengetsu       '前年月
    Dim xNextNengetsu       '翌年月
    Dim xIdx

    '前月、翌月計算
    xPrevNengetsu = Left(DateAdd("m", -1, apSelectNengetsu), 7)
    xNextNengetsu = Left(DateAdd("m", 1, apSelectNengetsu), 7)

    '前月、翌月ボタン表示
    If apMinNengetsu = apSelectNengetsu Then
        xVisibleBtnPrev = "hidden"
    Else
        xVisibleBtnPrev = "visible"
    End If
    If apMaxNengetsu = apSelectNengetsu Then
        xVisibleBtnNext = "hidden"
    Else
        xVisibleBtnNext = "visible"
    End If

%>

<div style="width:350px;text-align:center;">
    <img src="<% cwStr(G_CON_IMG_BTN_MOVE_PREV_MONTH) %>" name="imgMovePrevMonth" id="imgMovePrevMonth" class="img_button" style="margin-top: 10px;visibility:<% cwStr(xVisibleBtnPrev) %>;"
         alt="前月" title="前月" onclick="asReDisplayCalendar('<%cwStr(xPrevNengetsu)%>', '', <%cwStr(P_CON_CALENDAR_DISPLAY_MODE_MOVE)%>)" />
    
<span><%cwStr(Left(cfFormatDateNengappi(apSelectNengetsu), 8)) %></span>
    
    <img src="<% cwStr(G_CON_IMG_BTN_MOVE_NEXT_MONTH) %>" name="imgMoveNextMonth" id="imgMoveNextMonth" class="img_button" style="margin-top: 10px;visibility:<% cwStr(xVisibleBtnNext) %>;"
         alt="翌月" title="翌月" onclick="asReDisplayCalendar('<%cwStr(xNextNengetsu)%>', '', <%cwStr(P_CON_CALENDAR_DISPLAY_MODE_MOVE)%>)" />
</div>


<div style="width:345px;text-align:center;">
    <div style="text-align:right;"><span>設定日数 ： <%cwStr(apTenkyubiCount) %></span></div>
</div>
<table class="tbl_radius tbl_shadow tbl_border">
<%
Call asCreateHtml_MeisaiSearch_TableHeader()
If apMeisaiDBResult.RecordCnt > 0 Then
        Call asCreateHtml_MeisaiSearch_TableField()
End If
%>
</table>

<br />

<table><tr><td class="Tenkyubi_Example"><span>休</span></td><td><span>： 店休日</span></td></tr></table>

<input type="hidden" id="hidMeisaiSearchResult" value="0" />
<input type="hidden" id="hidTenpoCode_Second" value="<%cwStr(apSelectTenpoCode) %>" />
<input type="hidden" id="strSourceId" />
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
'************************************************************************
%>
<tr>
    <td class="cell_header_calendar_sunday cell_center" nowrap><span style="color:white">日</span></td>
    <td class="cell_header_calendar cell_center" nowrap><span>月</span></td>
    <td class="cell_header_calendar cell_center" nowrap><span>火</span></td>
    <td class="cell_header_calendar cell_center" nowrap><span>水</span></td>
    <td class="cell_header_calendar cell_center" nowrap><span>木</span></td>
    <td class="cell_header_calendar cell_center" nowrap><span>金</span></td>
    <td class="cell_header_calendar_saturday cell_center" nowrap><span style="color:white">土</span></td>
</tr>
<%

End Sub

Sub asCreateHtml_MeisaiSearch_TableField()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
'************************************************************************
    Const X_CON_COL_NORMAL_DATE         = 0 '年月日
    Const X_CON_COL_HOLIDAY_NAME        = 1 '休日名称
    Const X_CON_COL_DATE_TENKYUBI_FLAG  = 2 '店休日ﾌﾗｸﾞ 0:店休日でない 1:店休日
    Const X_CON_COL_DATE_HOLIDAY_FLAG   = 3 '祝祭日ﾌﾗｸﾞ 0:祝祭日でない 1:祝祭日

    Const X_SUNDAY_CLASS = "Sunday_Color"               '日曜日クラス
    Const X_SATURDAY_CLASS = "Saturday_Color"           '土曜日クラス
    Const X_HOLIDAY_CLASS = "Holiday_Color"             '祝祭日クラス
    Const X_OTHERDAY_CLASS = "Otherday_Color"           '土日祝祭日以外クラス
    Const X_TENKYUBI_CLASS = "Tenkyubi_Color"           '店休日クラス

    Const X_CON_MESSAGE_TENKYUBI_INSERT = "を店休日に設定しますが、よろしいですか？"
    Const X_CON_MESSAGE_TENKYUBI_DELETE = "の店休日を解除しますが、よろしいですか？"

    Dim xIdx_row            'テーブルの行index
    Dim xIdx_column         'テーブルの列index
    Dim xIdx_date           'テーブルの日付index
    Dim xStartMonthFlg      '月を1日目から描画開始するフラグ
    Dim xEndMonthFlg        '月を月末まで描画終了したフラグ
    Dim xYoubiValue         '日付の曜日を示す値 1～7 : 日曜～土曜
    Dim xDateFontClass      '文字クラス
    Dim xDateBackgroundClass'背景クラス
    Dim xTenkyubiFlg        '店休日フラグ
    Dim xHolidayName        '祝祭日名称
    Dim xMessageDate        'メッセージ用日付
    Dim xSelectDate         '押下日付

    xStartMonthFlg = False
    xEndMonthFlg = False
    xIdx_date = 0

    For xIdx_row = 0 To 5   '週毎ループ
%>
<tr>
<%      For xIdx_column = 0 To 6 '日毎ループ

            '一日目月開始チェック
            If Not xStartMonthFlg Then
                If Weekday(apMeisaiDBResult.RecordTbl(X_CON_COL_NORMAL_DATE, 0)) = xIdx_column + 1 Then
                    xStartMonthFlg = True
                End If
            End If

            If Not (xStartMonthFlg XOr xEndMonthFlg) Then   '一日目まで、または月末から最後までの空行チェック
                %><td class="cell_field_calendar" nowrap></td><%
            Else
    
                '曜日取得
                xYoubiValue = Weekday(apMeisaiDBResult.RecordTbl(X_CON_COL_NORMAL_DATE, xIdx_date))
                
                '日付のフォントカラー選択
                xDateFontClass = ""
                xHolidayName = ""
                Select Case xYoubiValue
                    Case 1
                        xDateFontClass = X_SUNDAY_CLASS
                    Case 7
                        xDateFontClass = X_SATURDAY_CLASS
                    Case Else
                        If CLng(apMeisaiDBResult.RecordTbl(X_CON_COL_DATE_HOLIDAY_FLAG, xIdx_date)) = 1 Then
                            xDateFontClass = X_HOLIDAY_CLASS
                            xHolidayName = "(" & CStr(apMeisaiDBResult.RecordTbl(X_CON_COL_HOLIDAY_NAME, xIdx_date)) & ")"
                        Else
                            xDateFontClass = X_OTHERDAY_CLASS
                        End If
                End Select

                'カラムの背景色選択
                xDateBackgroundClass = ""
                xTenkyubiFlg = False
                If CLng(apMeisaiDBResult.RecordTbl(X_CON_COL_DATE_TENKYUBI_FLAG, xIdx_date)) = 1 Then   '店休日チェック
                    xDateBackgroundClass = X_TENKYUBI_CLASS
                    xTenkyubiFlg = True
                End If

                'メッセージ用の日付作成
                xSelectDate = apSelectNengetsu & "/" & Right("00" & CStr(xIdx_date + 1), 2)
                xMessageDate = Right(cfFormatDateNengappi(xSelectDate), 6) & afGetYoubi(xSelectDate) & xHolidayName

                If xTenkyubiFlg Then '店休日
                    xMessageDate = xMessageDate & X_CON_MESSAGE_TENKYUBI_DELETE
                    %>
                    <td class="cell_field_calendar <%cwStr(xDateBackgroundClass) %>" onclick="asReDisplayCalendar('<%cwStr(xSelectDate)%>', '<%cwStr(xMessageDate)%>', <%cwStr(P_CON_CALENDAR_DISPLAY_MODE_DELETE)%>)" nowrap>
                        <span class="<%cwStr(xDateFontClass)%>"><%cwStr(CLng(Right(apMeisaiDBResult.RecordTbl(X_CON_COL_NORMAL_DATE, xIdx_date), 2))) %></span>
                        <%If xTenkyubiFlg Then %><br /><span>休</span><% End If %>
                    </td>
                    <%
                Else '店休日以外
                    xMessageDate = xMessageDate & X_CON_MESSAGE_TENKYUBI_INSERT
                    %>
                    <td class="cell_field_calendar <%cwStr(xDateBackgroundClass) %>" onclick="asReDisplayCalendar('<%cwStr(xSelectDate)%>', '<%cwStr(xMessageDate)%>', <%cwStr(P_CON_CALENDAR_DISPLAY_MODE_INSERT)%>)" nowrap>
                        <span class="<%cwStr(xDateFontClass)%>"><%cwStr(CLng(Right(apMeisaiDBResult.RecordTbl(X_CON_COL_NORMAL_DATE, xIdx_date), 2))) %></span>
                    </td>
                    <%
                End If 

                xIdx_date = xIdx_date + 1
        
                '月終了チェック
                If Not xEndMonthFlg Then
                    If apMeisaiDBResult.RecordCnt < xIdx_date + 1 Then
                        xEndMonthFlg = True
                    End If
                End If

            End If

        Next %>
</tr>
<%
    Next 

End Sub


Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
