<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfk00/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : openPopupConfirmLayer_ajax.asp
'*  機能概要    : 業態店舗使用終了日設定確認レイヤの表示
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by 八太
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
	apstrWorkCreateDate			= apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
	apstrSourceId				= apRequestDataMap.GetStr("strSourceId")
	apstrServerName             = cfGetServerName()
    apblnEnabledZaiko			= apRequestDataMap.GetBool("blnEnabledZaiko")

    aplngKigyoCd                = apRequestDataMap.GetLng("argKigyoCd", 0)
    aplngGyotaiCd               = apRequestDataMap.GetLng("argGyotaiCd", 0)
    apstrKigyoShokuzaiCd        = apRequestDataMap.GetStrNullToDefault("argKigyoShokuzaiCd", "")

    Call csOutputLogDebug("MAIN(openPopupConfirmLayer_ajax.asp)", "apstrKigyoShokuzaiCd=" & apstrKigyoShokuzaiCd, agblnDebugMode)

    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL

    '在庫の有無に伴う判定
    Call asSet_ZaikoUmuInformation()
    
    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase Then
        'メイン処理呼び出し
        Call asMain_MeisaiSearch()
        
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
    
    Call csOutputLogDebug("MAIN(openPopupConfirmLayer_ajax.asp)", "業態店舗使用終了日設定確認レイヤajax処理終了", agblnDebugMode)

Sub asSet_ZaikoUmuInformation()
'************************************************************************
'*  関数名      : asSet_ZaikoUmuInformation()
'*  機能概要    : 在庫の有無に伴う判定
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by 八太
'************************************************************************
    If apstrWkComType = CON_SIIRE Then
        '仕入先ログインの場合は在庫不使用確定
        apblnEnabledZaiko = False
    End If

    If apblnEnabledZaiko Then
        aplngConfirmColumunCount = 4
    Else
        aplngConfirmColumunCount = 3
    End If

End Sub

Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by 八太
'************************************************************************
    
    If apblnIsError Then
        'エラー動作の確認
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If
    
	'--------------------------------------------------------
	' 画面の内容をワークテーブルに反映
	'--------------------------------------------------------
	If Not afUpdateWork_Input() Then
		Exit Sub
	End If

    '--------------------------------------------------------
    ' 検索対象情報の取得
    '--------------------------------------------------------
    If Not afGet_BeforeAfterData() Then
        Exit Sub
    End If
    
End Sub

Function afGet_BeforeAfterData()
'************************************************************************
'*  関数名      : afGet_BeforeAfterData
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.6 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xTemp
    Dim xTempCnt
    Dim xTempTbl()
    Dim xIdx
    
    afGet_BeforeAfterData = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "    [企業CD] "
    xSql = xSql & "  , [店舗CD] "
    xSql = xSql & "  , [企業食材CD] "
    xSql = xSql & "  , [業者食材CD] "
    xSql = xSql & "  , [店舗名称] "
    xSql = xSql & "  , [食材名称] "
    xSql = xSql & "  , [食材ID] "
    xSql = xSql & "  , [取扱終了日_食材ﾏｽﾀ] "
    xSql = xSql & "  , [取扱終了日_店舗仕入先ﾏｽﾀ] "
    xSql = xSql & "  , [店舗取扱終了日_発注仕入] "
    xSql = xSql & "  , [店舗取扱終了日_発注仕入編集] "
    xSql = xSql & "  , [店舗取扱終了日_在庫] "
    xSql = xSql & "  , [店舗取扱終了日_在庫編集] "
    xSql = xSql & "  , [業態取扱終了日_発注仕入] "
    xSql = xSql & "  , [業態取扱終了日_発注仕入編集] "
    xSql = xSql & "  , [業態取扱終了日_在庫] "
    xSql = xSql & "  , [業態取扱終了日_在庫編集] "
    xSql = xSql & "  , [仕入先CD] "
    xSql = xSql & "  , [仕入先名称] "
    xSql = xSql & "  , [配送部門CD] "
    xSql = xSql & "  , [配送部門名称] "
    xSql = xSql & "  , [営業所CD] "
    xSql = xSql & "  , [営業所名称] "
    xSql = xSql & "  , [業態CD] "
    xSql = xSql & "  , [業態名称] "
    xSql = xSql & "  , [業態不使用ﾌﾗｸﾞ] "
    xSql = xSql & "  , [店舗不使用ﾌﾗｸﾞ] "
    xSql = xSql & "  , [業態不使用ﾌﾗｸﾞ_編集] "
    xSql = xSql & "  , [店舗不使用ﾌﾗｸﾞ_編集] "
    xSql = xSql & "  , [行番号] "
    xSql = xSql & "  , [発注分類_業店ﾌﾗｸﾞ] "
    xSql = xSql & "  , [発注分類CD] "
    xSql = xSql & "  , [発注分類名称] "
    xSql = xSql & "  , [優先順位] "
    xSql = xSql & "  , [地区CD] "
    xSql = xSql & "  , [大分類CD] "
    xSql = xSql & "  , [中分類CD] "
    xSql = xSql & "  , [更新日] "
    xSql = xSql & "  , [表示フラグ]  "
    xSql = xSql & "FROM WM_食材使用可否取扱終了設定 WITH (NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "  SESSIONID = ? "
    xSql = xSql & "  AND 作成日時 = ? "
    xSql = xSql & "  AND サーバー名 = ? "
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.業態CD = ? "
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.企業食材CD = ? "
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)				'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)             '業態CD, numeric(4, 0)
    Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)        '企業食材CD, varchar(13)
    xSql = xSql & "UNION ALL "
    xSql = xSql & "SELECT "
    xSql = xSql & "  WM_食材使用可否取扱終了設定.[企業CD] "
    xSql = xSql & "  , M_店舗.[店舗CD] "
    xSql = xSql & "  , WM_食材使用可否取扱終了設定.[企業食材CD] "
    xSql = xSql & "  , WM_食材使用可否取扱終了設定.[業者食材CD] "
    xSql = xSql & "  , M_店舗.[店舗名称] "
    xSql = xSql & "  , WM_食材使用可否取扱終了設定.[食材名称] "
    xSql = xSql & "  , WM_食材使用可否取扱終了設定.[食材ID] "
    xSql = xSql & "  , WM_食材使用可否取扱終了設定.[取扱終了日_食材ﾏｽﾀ] "
    xSql = xSql & "  , WM_食材使用可否取扱終了設定.[取扱終了日_店舗仕入先ﾏｽﾀ] "
    xSql = xSql & "  , ISNULL(M_店舗別食材終了日設定.[取扱終了日_発注仕入], '9999/99/99') AS 店舗取扱終了日_発注仕入 "
    xSql = xSql & "  , ISNULL(M_店舗別食材終了日設定.[取扱終了日_発注仕入], '9999/99/99') AS 店舗取扱終了日_発注仕入編集 "
    xSql = xSql & "  , ISNULL(M_店舗別食材終了日設定.[取扱終了日_在庫], '9999/99/99') AS 店舗取扱終了日_在庫 "
    xSql = xSql & "  , ISNULL(M_店舗別食材終了日設定.[取扱終了日_在庫], '9999/99/99') AS 店舗取扱終了日_在庫編集 "
    xSql = xSql & "  , WM_食材使用可否取扱終了設定.[業態取扱終了日_発注仕入] "
    xSql = xSql & "  , WM_食材使用可否取扱終了設定.[業態取扱終了日_発注仕入編集] "
    xSql = xSql & "  , WM_食材使用可否取扱終了設定.[業態取扱終了日_在庫] "
    xSql = xSql & "  , WM_食材使用可否取扱終了設定.[業態取扱終了日_在庫編集] "
    xSql = xSql & "  , WM_食材使用可否取扱終了設定.[仕入先CD] "
    xSql = xSql & "  , WM_食材使用可否取扱終了設定.[仕入先名称] "
    xSql = xSql & "  , WM_食材使用可否取扱終了設定.[配送部門CD] "
    xSql = xSql & "  , WM_食材使用可否取扱終了設定.[配送部門名称] "
    xSql = xSql & "  , WM_食材使用可否取扱終了設定.[営業所CD] "
    xSql = xSql & "  , WM_食材使用可否取扱終了設定.[営業所名称] "
    xSql = xSql & "  , WM_食材使用可否取扱終了設定.[業態CD] "
    xSql = xSql & "  , WM_食材使用可否取扱終了設定.[業態名称] "
    xSql = xSql & "  , WM_食材使用可否取扱終了設定.[業態不使用ﾌﾗｸﾞ] "
    xSql = xSql & "  , CASE WHEN WK_店舗不使用食材.企業CD IS NULL "
    xSql = xSql & "      THEN 0 "
    xSql = xSql & "      ELSE 1 "
    xSql = xSql & "    END AS 店舗不使用ﾌﾗｸﾞ "
    xSql = xSql & "  , WM_食材使用可否取扱終了設定.[業態不使用ﾌﾗｸﾞ_編集] "
    xSql = xSql & "  , CASE WHEN WK_店舗不使用食材.企業CD IS NULL "
    xSql = xSql & "      THEN 0 "
    xSql = xSql & "      ELSE 1 "
    xSql = xSql & "    END AS 店舗不使用ﾌﾗｸﾞ_編集 "
    xSql = xSql & "  , WM_食材使用可否取扱終了設定.[行番号] "
    xSql = xSql & "  , WM_食材使用可否取扱終了設定.[発注分類_業店ﾌﾗｸﾞ] "
    xSql = xSql & "  , WM_食材使用可否取扱終了設定.[発注分類CD] "
    xSql = xSql & "  , WM_食材使用可否取扱終了設定.[発注分類名称] "
    xSql = xSql & "  , WM_食材使用可否取扱終了設定.[優先順位] "
    xSql = xSql & "  , WM_食材使用可否取扱終了設定.[地区CD] "
    xSql = xSql & "  , WM_食材使用可否取扱終了設定.[大分類CD] "
    xSql = xSql & "  , WM_食材使用可否取扱終了設定.[中分類CD] "
    xSql = xSql & "  , WM_食材使用可否取扱終了設定.[更新日] "
    xSql = xSql & "  , WM_食材使用可否取扱終了設定.[表示フラグ]  "
    xSql = xSql & "FROM WM_食材使用可否取扱終了設定 WITH (NOLOCK)  "
    xSql = xSql & "  INNER JOIN M_店舗 WITH (NOLOCK) "
    xSql = xSql & "    ON WM_食材使用可否取扱終了設定.企業CD = M_店舗.企業CD  "
    xSql = xSql & "    AND WM_食材使用可否取扱終了設定.業態CD = M_店舗.業態CD  "
    xSql = xSql & "  INNER JOIN ( "
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(SYS_PORTAL_ID_LOGIN_KBN_NORMAL, aplngKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, "", 0, 0, xParameterList)
    xSql = xSql & "  ) AS WK_選択店舗 "
    xSql = xSql & "    ON M_店舗.企業CD = WK_選択店舗.企業CD  "
    xSql = xSql & "    AND M_店舗.店舗CD = WK_選択店舗.店舗CD  "
    xSql = xSql & "  LEFT JOIN M_店舗別食材終了日設定 WITH (NOLOCK)  "
    xSql = xSql & "    ON M_店舗別食材終了日設定.企業CD = M_店舗.企業CD  "
    xSql = xSql & "    AND M_店舗別食材終了日設定.店舗CD = M_店舗.店舗CD  "
    xSql = xSql & "    AND M_店舗別食材終了日設定.企業食材CD = WM_食材使用可否取扱終了設定.企業食材CD  "
    xSql = xSql & "  LEFT JOIN M_使用食材選択 AS WK_店舗不使用食材 WITH (NOLOCK) "
    xSql = xSql & "    ON WK_店舗不使用食材.企業CD = M_店舗.企業CD "
    xSql = xSql & "    AND WK_店舗不使用食材.KeyCD = M_店舗.店舗CD "
    xSql = xSql & "    AND WK_店舗不使用食材.企業食材CD = WM_食材使用可否取扱終了設定.企業食材CD "
    xSql = xSql & "    AND WK_店舗不使用食材.区分 = 1 "
    xSql = xSql & "WHERE "
    xSql = xSql & "  SESSIONID = ? "
    xSql = xSql & "  AND 作成日時 = ? "
    xSql = xSql & "  AND サーバー名 = ? "
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.業態CD = ? "
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.企業食材CD = ? "
    xSql = xSql & "ORDER BY "
    xSql = xSql & "  店舗CD "
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)				'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)             '業態CD, numeric(4, 0)
    Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)        '企業食材CD, varchar(13)
    
    Set apConfirmSearchResult = cfSelectArrayData(xSql, xParameterList, "afGet_BeforeAfterData(openPopupConfirmLayer_ajax.asp)")

    Select Case apConfirmSearchResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apConfirmSearchResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGet_BeforeAfterData = True
    
End Function


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する（親処理）
'*  引数        : 無し
'*  備考            : 
'*  更新履歴    : Rev 16.1.6 新規作成 by 八太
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
'*  更新履歴    : Rev 16.1.6 新規作成 by 八太
'************************************************************************

    Dim xstrKigyoShokuzaiCd
    Dim xstrKigyoShokuzaiName

    If apConfirmSearchResult.RecordCnt = 0 Then
        xstrKigyoShokuzaiCd   = ""
        xstrKigyoShokuzaiName = ""
    Else 
        xstrKigyoShokuzaiCd   = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_KIGYO_SHOKUZAI_CD, 0)
        xstrKigyoShokuzaiName = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_SYOKUZAI_NAME, 0)
    End If
%>
<div class="clearfix">
    <div id="divConfirmHeader" style="margin : 5px;">
        <table class="tbl_radius tbl_shadow tbl_border">
        <tr>
            <td class="cell_header2" style="width:100px">食材名</td>
            <td class="cell_filed" style="width:300px"><% cwStr("（" & xstrKigyoShokuzaiCd & "）" & xstrKigyoShokuzaiName) %></td>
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
'*  更新履歴    : Rev 16.1.6 新規作成 by 八太
'************************************************************************

    Dim xMaxPage            '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xIdx
    Call csOutputLogDebug("asCreateHtml_List(openPopupConfirmLayer_ajax.asp)", "asCreateHtml_List START", agblnDebugMode)

    
%>
<% '左右配置用のテーブル %>
<table style="width:auto">
    <tr>
        <td style="vertical-align:top">
            <% Call asCreateHtml_LeftTable() %>
        </td>
        <td style="vertical-align:central;text-align:center">
			<img src="<% cwStr(G_CON_IMG_ICON_ARROW_RIGHT_BIG) %>" name="imgArrowRightBig" />
        </td>
        <td style="vertical-align:top">
            <% Call asCreateHtml_RightTable() %>
        </td>
    </tr>
</table>
<input type="hidden" id="hidOpenPopupResult"    value="0" />
<input type="hidden" id="strSourceId" />

<%
End Sub


Sub asCreateHtml_LeftTable()
'************************************************************************
'*  関数名      : asCreateHtml_LeftTable()
'*  機能概要    : 左側（変更前）のテーブルを作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by 八太
'************************************************************************
    Dim xIdx
    Dim xblnGyotaiNoUse
    %>
    <table>
    <%
    Call asCreateHtml_MeisaiSearch_TableHeader(0)   '0:左（変更前）
    If apConfirmSearchResult.RecordCnt > 0 Then
        For xIdx = 0 To apConfirmSearchResult.RecordCnt - 1
            If cLng(apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_CD, xIdx)) = 0 Then
                '店舗CD=0なら「業態」なので業態編集
                xblnGyotaiNoUse = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_NO_USE_FLAG, xIdx)
                Call asCreateHtml_Left_MeisaiSearch_TableFieldGyotai(xIdx, xblnGyotaiNoUse)
            Else
                Call asCreateHtml_Left_MeisaiSearch_TableFieldTenpo(xIdx, xblnGyotaiNoUse)
            End If
        Next
    End If
    %>
    </table>
    <%
End Sub


Sub asCreateHtml_RightTable()
'************************************************************************
'*  関数名      : asCreateHtml_LeftTable()
'*  機能概要    : 右側（変更後）のテーブルを作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by 八太
'************************************************************************
    Dim xIdx
    Dim xblnGyotaiNoUse
    %>
    <table>
    <%
    Call asCreateHtml_MeisaiSearch_TableHeader(1)   '1:右（変更後）
    If apConfirmSearchResult.RecordCnt > 0 Then
        For xIdx = 0 To apConfirmSearchResult.RecordCnt - 1
            If cLng(apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_CD, xIdx)) = 0 Then
                '店舗CD=0なら「業態」なので業態編集
                xblnGyotaiNoUse = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_NO_USE_FLAG_EDIT, xIdx)
                Call asCreateHtml_Right_MeisaiSearch_TableFieldGyotai(xIdx, xblnGyotaiNoUse)
            Else
                Call asCreateHtml_Right_MeisaiSearch_TableFieldTenpo(xIdx, xblnGyotaiNoUse)
            End If
        Next
    End If
    %>
    </table>
    <%

End Sub

Sub asCreateHtml_MeisaiSearch_TableHeader(vlngLeftOrRight)
'************************************************************************
'*  関数名      : asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : byVal：vlngLeftOrRight（0：左側（変更前）テーブル、1：右側（変更後）テーブル）
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by 八太
'************************************************************************
    Dim xstrTitleName
    If vlngLeftOrRight = 0 Then
        xstrTitleName = "変更前"
    Else
        xstrTitleName = "変更後"
    End If
%>
<tr>
    <td class="cell_header2 cell_center" colspan="<% cwStr(aplngConfirmColumunCount) %>" nowrap><% cwStr(xstrTitleName) %></td>
</tr>
<tr>
    <td class="cell_header2 cell_center cell_header_color_child" width="50px" nowrap>コード</td>
    <td class="cell_header2 cell_center cell_header_color_child" width="150px" nowrap>名称</td>
    <td class="cell_header2 cell_center cell_header_color_child" width="150px" nowrap>発注・仕入</td>
    <% If apblnEnabledZaiko Then %>
        <td class="cell_header2 cell_center cell_header_color_child" width="150px" nowrap>在庫・棚卸</td>
    <% End If %>
</tr>
<%
End Sub

Sub asCreateHtml_Left_MeisaiSearch_TableFieldGyotai(ByVal vIdx, ByVal vblnGyotaiNoUse)
'************************************************************************
'*  関数名      : asCreateHtml_Left_MeisaiSearch_TableFieldGyotai()
'*  機能概要    : 検索処理結果の左側（変更前）テーブル明細部作成（業態）
'*  引数        : ByVal vIdx           ：Idx値
'*              : ByVal vblnGyotaiNoUse：業態の使用不可設定（0：使用可、1：使用不可）
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by 八太
'************************************************************************
    Dim xlngGyotaiCd
    Dim xstrGyotaiName
    Dim xstrHacchuShiire
    Dim xstrZaikoTanaoroshi
    
    Dim xstrHacchuShiire_DB
    Dim xstrZaikoTanaoroshi_DB      
    Dim xstrShokuzaiShuryo_DB
    Dim xstrShiireShuryo_DB

    xlngGyotaiCd   = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_CD, vIdx)
    xstrGyotaiName = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_NAME, vIdx)

    xstrHacchuShiire_DB    = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_END_DATE_HACCHU, vIdx)
    xstrZaikoTanaoroshi_DB = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_END_DATE_ZAIKO, vIdx)
    xstrShokuzaiShuryo_DB  = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_END_DATE_SHOKUZAI, vIdx)
    xstrShiireShuryo_DB    = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_END_DATE_SHIIRE, vIdx)

    '３つの日付から出力用日付＋文字列を求める
    xstrHacchuShiire    = afGetMinDate("9999/99/99", xstrHacchuShiire_DB   , xstrShokuzaiShuryo_DB, xstrShiireShuryo_DB)
    xstrZaikoTanaoroshi = afGetMinDate("9999/99/99", xstrZaikoTanaoroshi_DB, "9999/99/99"         , "9999/99/99"       )


    If vblnGyotaiNoUse Then
        '使用不可
        %>
        <tr>
            <td class="cell_field cell_field_gray cell_left" colspan="2" nowrap><% cwStr(xlngGyotaiCd & "：" & xstrGyotaiName) %></td>
            <td class="cell_field cell_field_gray cell_center" colspan="<% cwStr(aplngConfirmColumunCount - 2) %>" nowrap><% cwStr(P_CON_FIXSTR_NOUSE) %></td>
        </tr>
        <%

    Else
        '使用可
        %>
        <tr>
            <td class="cell_break_level1 cell_break_level1_height cell_left" colspan="2" nowrap><% cwStr(xlngGyotaiCd & "：" & xstrGyotaiName) %></td>
            <td class="cell_break_level1 cell_break_level1_height cell_center" nowrap><% cwStr(xstrHacchuShiire) %></td>
            <% If apblnEnabledZaiko Then %>
                <td class="cell_break_level1 cell_break_level1_height cell_center" nowrap><% cwStr(xstrZaikoTanaoroshi) %></td>
            <% End If %>
        </tr>
        <%
    End If

End Sub

Sub asCreateHtml_Left_MeisaiSearch_TableFieldTenpo(ByVal vIdx, byVal vblnGyotaiNoUse)
'************************************************************************
'*  関数名      : asCreateHtml_Left_MeisaiSearch_TableFieldTenpo()
'*  機能概要    : 検索処理結果の左側（変更前）テーブル明細部作成（店舗）
'*  引数        : ByVal vIdx           ：Idx値
'*              : ByVal vblnGyotaiNoUse：業態の使用不可設定（0：使用可、1：使用不可）
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by 八太
'************************************************************************

    Dim xlngTenpoCd
    Dim xstrTenpoName
    Dim xstrHacchuShiire
    Dim xstrZaikoTanaoroshi
    Dim xblnTenpoNoUse

    Dim xstrHacchuShiire_DB
    Dim xstrZaikoTanaoroshi_DB      
    Dim xstrHacchuShiire_DB_Gyotai
    Dim xstrZaikoTanaoroshi_DB_Gyotai
    Dim xstrShokuzaiShuryo_DB
    Dim xstrShiireShuryo_DB

    xlngTenpoCd            = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_CD, vIdx)
    xstrTenpoName          = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_NAME, vIdx)
    xblnTenpoNoUse         = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_NO_USE_FLAG, vIdx)

    xstrHacchuShiire_DB             = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_END_DATE_HACCHU, vIdx)
    xstrZaikoTanaoroshi_DB          = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_END_DATE_ZAIKO, vIdx)
    xstrHacchuShiire_DB_Gyotai      = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_END_DATE_HACCHU, vIdx)
    xstrZaikoTanaoroshi_DB_Gyotai   = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_END_DATE_ZAIKO, vIdx)
    xstrShokuzaiShuryo_DB           = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_END_DATE_SHOKUZAI, vIdx)
    xstrShiireShuryo_DB             = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_END_DATE_SHIIRE, vIdx)

    '３つの日付から出力用日付＋文字列を求める
    xstrHacchuShiire    = afGetMinDate(xstrHacchuShiire_DB   , xstrHacchuShiire_DB_Gyotai,    xstrShokuzaiShuryo_DB, xstrShiireShuryo_DB)
    xstrZaikoTanaoroshi = afGetMinDate(xstrZaikoTanaoroshi_DB, xstrZaikoTanaoroshi_DB_Gyotai, "9999/99/99"         , "9999/99/99"       )


    If vblnGyotaiNoUse Or xblnTenpoNoUse Then
        '業態が使用不可の場合の店舗出力　または　業態使用可、店舗使用不可の場合の店舗出力
        %>
        <tr>
            <td class="cell_field cell_field_gray cell_right"  nowrap><% cwStr(xlngTenpoCd) %></td>
            <td class="cell_field cell_field_gray cell_left"   nowrap><% cwStr(xstrTenpoName) %></td>
            <td class="cell_field cell_field_gray cell_center" colspan="<% cwStr(aplngConfirmColumunCount - 2) %>" nowrap><% cwStr(P_CON_FIXSTR_NOUSE) %></td>
        </tr>
        <%
    Else
        '業態、店舗とも使用可の場合の店舗出力
        %>
        <tr>
            <td class="cell_field cell_right"  nowrap><% cwStr(xlngTenpoCd) %></td>
            <td class="cell_field cell_left"   nowrap><% cwStr(xstrTenpoName) %></td>
            <td class="cell_field cell_center" nowrap><% cwStr(xstrHacchuShiire) %></td>
            <% If apblnEnabledZaiko Then %>
                <td class="cell_field cell_center" nowrap><% cwStr(xstrZaikoTanaoroshi) %></td>
            <% End If %>
        </tr>
        <%
    End If
End Sub


Sub asCreateHtml_Right_MeisaiSearch_TableFieldGyotai(ByVal vIdx, ByVal vblnGyotaiNoUse_Edit)
'************************************************************************
'*  関数名      : asCreateHtml_Right_MeisaiSearch_TableFieldGyotai()
'*  機能概要    : 検索処理結果の右側（変更後）テーブル明細部作成（業態）
'*  引数        : ByVal vIdx                ：Idx値
'*              : ByVal vblnGyotaiNoUse_Edit：変更後の業態の使用不可設定（0：使用可、1：使用不可）
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by 八太
'************************************************************************
    Dim xlngGyotaiCd
    Dim xstrGyotaiName
    Dim xstrHacchuShiire
    Dim xstrZaikoTanaoroshi
    Dim xstrHacchuShiire_Before
    Dim xstrZaikoTanaoroshi_Before
    Dim xblnGyotaiNoUse
    Dim xstrHacchuShiire_DB
    Dim xstrZaikoTanaoroshi_DB      
    Dim xstrShokuzaiShuryo_DB
    Dim xstrShiireShuryo_DB

    Dim xstrHacchuShiire_Edit_DB
    Dim xstrZaikoTanaoroshi_Edit_DB      
    Dim xstrShokuzaiShuryo_Edit_DB
    Dim xstrShiireShuryo_Edit_DB

    Dim xstrCellFieldColor

    xlngGyotaiCd    = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_CD, vIdx)
    xstrGyotaiName  = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_NAME, vIdx)
    xblnGyotaiNoUse = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_NO_USE_FLAG, vIdx)

    xstrHacchuShiire_DB    = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_END_DATE_HACCHU, vIdx)
    xstrZaikoTanaoroshi_DB = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_END_DATE_ZAIKO, vIdx)
    xstrShokuzaiShuryo_DB  = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_END_DATE_SHOKUZAI, vIdx)
    xstrShiireShuryo_DB    = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_END_DATE_SHIIRE, vIdx)

    xstrHacchuShiire_Edit_DB    = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_END_DATE_HACCHU_EDIT, vIdx)
    xstrZaikoTanaoroshi_Edit_DB = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_END_DATE_ZAIKO_EDIT, vIdx)

    '３つの日付から出力用日付＋文字列を求める
    xstrHacchuShiire    = afGetMinDate("9999/99/99", xstrHacchuShiire_Edit_DB   , xstrShokuzaiShuryo_DB, xstrShiireShuryo_DB)
    xstrZaikoTanaoroshi = afGetMinDate("9999/99/99", xstrZaikoTanaoroshi_Edit_DB, "9999/99/99"         , "9999/99/99"       )

    xstrHacchuShiire_Before    = afGetMinDate("9999/99/99", xstrHacchuShiire_DB   , xstrShokuzaiShuryo_DB, xstrShiireShuryo_DB)
    xstrZaikoTanaoroshi_Before = afGetMinDate("9999/99/99", xstrZaikoTanaoroshi_DB, "9999/99/99"         , "9999/99/99"       )

    If vblnGyotaiNoUse_Edit Then
        '使用不可
        '業態名部分は「使用不可」のため「グレー」固定、日付部分は「変更があればオレンジ、変更なしならグレー」
        xstrCellFieldColor = ""
        If vblnGyotaiNoUse_Edit <> xblnGyotaiNoUse Then
            xstrCellFieldColor = "cell_field_orange"
        Else
            xstrCellFieldColor = "cell_field_gray"
        End If
        %>
        <tr>
            <td class="cell_header cell_field_gray cell_left" colspan="2" nowrap><% cwStr(xlngGyotaiCd & "：" & xstrGyotaiName) %></td>
            <td class="cell_header <% cwStr(xstrCellFieldColor) %> cell_center" colspan="<% cwStr(aplngConfirmColumunCount - 2) %>" nowrap><% cwStr(P_CON_FIXSTR_NOUSE) %></td>
        </tr>
        <%

    Else
        '使用可
        '業態名部分は使用可のためヘッダ固定、日付部分は「変更があればオレンジ、なければグレー」
        %>
        <tr>
            <td class="cell_break_level1 cell_break_level1_height cell_left" colspan="2" nowrap><% cwStr(xlngGyotaiCd & "：" & xstrGyotaiName) %></td>
            <% 
            xstrCellFieldColor = ""
            If xstrHacchuShiire <> xstrHacchuShiire_Before Then
                xstrCellFieldColor = "cell_field_orange"
            End If
            %>
            <td class="cell_break_level1 cell_break_level1_height <% cwStr(xstrCellFieldColor) %> cell_center" nowrap><% cwStr(xstrHacchuShiire) %></td>
            <% 
            xstrCellFieldColor = ""
            If xstrZaikoTanaoroshi <> xstrZaikoTanaoroshi_Before Then
                xstrCellFieldColor = "cell_field_orange"
            End If
            %>
            <% If apblnEnabledZaiko Then %>
                <td class="cell_break_level1 cell_break_level1_height <% cwStr(xstrCellFieldColor) %> cell_center" nowrap><% cwStr(xstrZaikoTanaoroshi) %></td>
            <% End If %>
        </tr>
        <%
    End If

End Sub


Sub asCreateHtml_Right_MeisaiSearch_TableFieldTenpo(ByVal vIdx, byVal vblnGyotaiNoUse_Edit)
'************************************************************************
'*  関数名      : asCreateHtml_Right_MeisaiSearch_TableFieldTenpo()
'*  機能概要    : 検索処理結果の右側（変更後）テーブル明細部作成（店舗）
'*  引数        : ByVal vIdx                ：Idx値
'*              : ByVal vblnGyotaiNoUse_Edit：変更後の業態の使用不可設定（0：使用可、1：使用不可）
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by 八太
'************************************************************************

    Dim xlngTenpoCd
    Dim xstrTenpoName
    Dim xstrHacchuShiire
    Dim xstrZaikoTanaoroshi
    Dim xstrHacchuShiire_Before
    Dim xstrZaikoTanaoroshi_Before
    Dim xblnTenpoNoUse
    Dim xblnGyotaiNoUse
    Dim xstrHacchuShiire_DB
    Dim xstrZaikoTanaoroshi_DB      
    Dim xstrHacchuShiire_DB_Gyotai
    Dim xstrZaikoTanaoroshi_DB_Gyotai
    Dim xstrShokuzaiShuryo_DB
    Dim xstrShiireShuryo_DB

    Dim xblnTenpoNoUse_Edit
    Dim xblnGyotaiNoUse_Edit
    Dim xstrHacchuShiire_Edit_DB
    Dim xstrZaikoTanaoroshi_Edit_DB      
    Dim xstrHacchuShiire_Edit_DB_Gyotai
    Dim xstrZaikoTanaoroshi_Edit_DB_Gyotai
    Dim xstrShokuzaiShuryo_Edit_DB
    Dim xstrShiireShuryo_Edit_DB

    Dim xstrCellFieldColor

    xlngTenpoCd    = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_CD, vIdx)
    xstrTenpoName  = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_NAME, vIdx)
    xblnTenpoNoUse = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_NO_USE_FLAG, vIdx)
    xblnGyotaiNoUse = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_NO_USE_FLAG, vIdx)

    xstrHacchuShiire_DB             = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_END_DATE_HACCHU, vIdx)
    xstrZaikoTanaoroshi_DB          = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_END_DATE_ZAIKO, vIdx)
    xstrHacchuShiire_DB_Gyotai      = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_END_DATE_HACCHU, vIdx)
    xstrZaikoTanaoroshi_DB_Gyotai   = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_END_DATE_ZAIKO, vIdx)
    xstrShokuzaiShuryo_DB           = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_END_DATE_SHOKUZAI, vIdx)
    xstrShiireShuryo_DB             = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_END_DATE_SHIIRE, vIdx)

    xblnTenpoNoUse_Edit                 = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_NO_USE_FLAG_EDIT, vIdx)
    xblnGyotaiNoUse_Edit                = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_NO_USE_FLAG_EDIT, vIdx)
    xstrHacchuShiire_Edit_DB            = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_END_DATE_HACCHU_EDIT, vIdx)
    xstrZaikoTanaoroshi_Edit_DB         = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_END_DATE_ZAIKO_EDIT, vIdx)
    xstrHacchuShiire_Edit_DB_Gyotai     = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_END_DATE_HACCHU_EDIT, vIdx)
    xstrZaikoTanaoroshi_Edit_DB_Gyotai  = apConfirmSearchResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_END_DATE_ZAIKO_EDIT, vIdx)

    '業態が「使用不可（true）」の場合は、配下の店舗も「使用不可」
    If xblnGyotaiNoUse_Edit Then
        xblnTenpoNoUse_Edit = xblnGyotaiNoUse_Edit
    End If

    '３つの日付から出力用日付＋文字列を求める
    xstrHacchuShiire    = afGetMinDate(xstrHacchuShiire_Edit_DB   , xstrHacchuShiire_Edit_DB_Gyotai   , xstrShokuzaiShuryo_DB, xstrShiireShuryo_DB)
    xstrZaikoTanaoroshi = afGetMinDate(xstrZaikoTanaoroshi_Edit_DB, xstrZaikoTanaoroshi_Edit_DB_Gyotai, "9999/99/99"         , "9999/99/99"       )

    xstrHacchuShiire_Before    = afGetMinDate(xstrHacchuShiire_DB   , xstrHacchuShiire_DB_Gyotai,    xstrShokuzaiShuryo_DB, xstrShiireShuryo_DB)
    xstrZaikoTanaoroshi_Before = afGetMinDate(xstrZaikoTanaoroshi_DB, xstrZaikoTanaoroshi_DB_Gyotai, "9999/99/99"         , "9999/99/99"       )

    xstrCellFieldColor = ""
    If vblnGyotaiNoUse_Edit Or xblnTenpoNoUse_Edit Then
        '使用不可
        If xblnGyotaiNoUse = false And xblnTenpoNoUse = false Then
            '元々「使用可」の場合
            %>
            <tr>
                <td class="cell_field cell_right"  nowrap><% cwStr(xlngTenpoCd) %></td>
                <td class="cell_field cell_left"   nowrap><% cwStr(xstrTenpoName) %></td>
                <td class="cell_field cell_field_orange cell_center" colspan="<% cwStr(aplngConfirmColumunCount - 2) %>" nowrap><% cwStr(P_CON_FIXSTR_NOUSE) %></td>
            </tr>
            <%
        Else
            '元々「使用不可」の場合
            %>
            <tr>
                <td class="cell_field cell_field_gray cell_right"  nowrap><% cwStr(xlngTenpoCd) %></td>
                <td class="cell_field cell_field_gray cell_left"   nowrap><% cwStr(xstrTenpoName) %></td>
                <td class="cell_field cell_field_gray cell_center" colspan="<% cwStr(aplngConfirmColumunCount - 2) %>" nowrap><% cwStr(P_CON_FIXSTR_NOUSE) %></td>
            </tr>
            <%
        End If
    Else
        '業態、店舗とも使用可の場合の店舗出力
        %>
        <tr>
            <td class="cell_field cell_right"  nowrap><% cwStr(xlngTenpoCd) %></td>
            <td class="cell_field cell_left"   nowrap><% cwStr(xstrTenpoName) %></td>
            <% 
            xstrCellFieldColor = ""
            If xstrHacchuShiire <> xstrHacchuShiire_Before Then
                xstrCellFieldColor = "cell_field_orange"
            End If
            %>
            <td class="cell_field <% cwStr(xstrCellFieldColor) %> cell_center" nowrap><% cwStr(xstrHacchuShiire) %></td>
            <% 
            xstrCellFieldColor = ""
            If xstrZaikoTanaoroshi <> xstrZaikoTanaoroshi_Before Then
                xstrCellFieldColor = "cell_field_orange"
            End If
            %>
            <% If apblnEnabledZaiko Then %>
                <td class="cell_field <% cwStr(xstrCellFieldColor) %> cell_center" nowrap><% cwStr(xstrZaikoTanaoroshi) %></td>
            <% End If %>
        </tr>
        <%
    End If
End Sub


Function afGetMinDate(byVal vstrMainDateTenpo, byVal vstrMainDateGyotai, byVal vstrShokuzaiEndDate, byVal vstrShiireEndDate)
'************************************************************************
'*  関数名      : afGetMinDate()
'*  機能概要    : ３つの日付から最小日付を求めて画面表示用の文字列を返す
'*  引数        : vstrMainDateTenpo  ：メインの日付店舗（発注仕入または在庫棚卸）
'*              : vstrMainDateGyotai ：メインの日付業態（発注仕入または在庫棚卸）
'*              : vstrShokuzaiEndDate：食材の終了日
'*              : vstrShiireEndDate  ：仕入先の取引終了日
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by 八太
'************************************************************************

    afGetMinDate = ""
    '店舗、業態のうち小さいほうを特定（付加文字無しのうち小さい日付を先に選定）
    Dim xstrMainDate
    If vstrMainDateTenpo <= vstrMainDateGyotai Then
        xstrMainDate = vstrMainDateTenpo
    Else
        xstrMainDate = vstrMainDateGyotai
    End If
    '全て「9999/99/99」なら戻り値は「""」
    If xstrMainDate = "9999/99/99" And vstrShokuzaiEndDate = "9999/99/99" And vstrShiireEndDate = "9999/99/99" Then
        Exit Function
    End If
    
    If xstrMainDate <= vstrShokuzaiEndDate And xstrMainDate <= vstrShiireEndDate Then
        afGetMinDate = xstrMainDate
    ElseIf vstrShokuzaiEndDate < xstrMainDate And vstrShokuzaiEndDate <= vstrShiireEndDate   Then
        afGetMinDate = vstrShokuzaiEndDate & P_CON_FIXSTR_SHOKUZAI_END
    ElseIf vstrShiireEndDate   < xstrMainDate And vstrShiireEndDate   <= vstrShokuzaiEndDate Then
        afGetMinDate = vstrShiireEndDate & P_CON_FIXSTR_SHIIRESAKI_END
    End If 

End Function

Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by 八太
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidOpenPopupResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
