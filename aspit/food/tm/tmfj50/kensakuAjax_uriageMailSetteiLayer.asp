<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfj50/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_uriageMailSetteiLayer.asp
'*  機能概要    : 売上報告メール送信設定レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'*              : Rev 17.4.17  掲示板メール修正対応 by 力久
'*              : Rev 18.10.18 文言の改善・売上ポータルから利用できるよう修正等 by 末永
'************************************************************************
Dim aplngUriageSetteiCnt     'M_売上報告ﾒｰﾙ設定の件数

Dim aplngTenpoKubun     '店舗区分
Dim aplngSortKubun      '並び順
Dim aplngShokeiFlg      '小計出力
Dim aplngSogokeiFlg     '総合計出力
Dim aplngOutputKubun    '出力方法
Dim apstrKijunTime      '基準時刻

Dim apstrUriageSetteiTenpoCD    '設定済み店舗CD
Dim apstrUriageSetteiTenpoNm    '設定済み店舗名
Dim aplngUriageSetteiTenpoCnt   '設定済み店舗数

Dim aplngUriageSetteiItemId     '設定済み出力項目ID
Dim apstrUriageSetteiItemNm     '設定済み出力項目名
Dim aplngUriageSetteiItemCnt    '出力項目件数

Dim apDBResult_SousinTime
Dim apDBResult_TenpoData


       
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
    agstrLogName         = apRequestDataMap.GetStr("strLogName")

    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    If apstrSourceId = "" Then
        Call csCollectOperationLog("売上報告メール送信設定")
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
        apintResultCode = G_CON_RESULT_CODE_NG
    End If
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_Layer()
    Else
        Call asCreateHtml_Error()
    End If

    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
    
    '--------------------------------------------------
    ' MNT_環境設定_出力可能項目の存在チェック
    '--------------------------------------------------
    If Not afIsExistKankyoData() Then
        Exit Sub
    End If

    '--------------------------------------------------
    ' 売上報告メール設定情報の取得
    '--------------------------------------------------
    If Not afGetUriageMailSettei() Then
        Exit Sub
    End If

    '--------------------------------------------------
    ' 対象店舗情報の取得
    '--------------------------------------------------
    If Not afGetTenpoData() Then
        Exit Sub
    End If


    '--------------------------------------------------
    ' 設定対象店舗情報の取得
    '--------------------------------------------------
    If Not afGetTenpoData_SetteiTenpo() Then
        Exit Sub
    End If

    '--------------------------------------------------
    ' 送信時刻情報の取得
    '--------------------------------------------------
    If Not afGetSoushinTime() Then
        Exit Sub
    End If

    '--------------------------------------------------
    ' 出力項目情報の取得
    '--------------------------------------------------
    If Not afGetOutputItem() Then
        Exit Sub
    End If
    
End Sub

Function afIsExistKankyoData()
'************************************************************************
'*  関数名      : Function afIsExistKankyoData
'*  機能概要    : MNT_環境設定_出力可能項目の存在チェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult


    afIsExistKankyoData = False
    
    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
    xSql = xSql & "SELECT [MNT_環境設定_出力可能項目].* "

    xSql = xSql & " FROM [MNT_環境設定_出力可能項目] WITH(NOLOCK) "

    xSql = xSql & " INNER JOIN [M_環境設定_売上_日報設定] "
    xSql = xSql & " ON  [MNT_環境設定_出力可能項目].[項目ID] = [M_環境設定_売上_日報設定].[項目ID]"
    xSql = xSql & " AND [M_環境設定_売上_日報設定].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)    '企業CD:Numeric(8, 0)

    xSql = xSql & " WHERE [MNT_環境設定_出力可能項目].[ｼｽﾃﾑID] = " & SYS_PORTAL_ID_URIAGE

    Set xDBResult = cfIsExistData(xSql, xParameterList, "afIsExistKankyoData(kensakuAjax_uriageMailSetteiLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        'OK

    Case SQL_DATA_NONE
        apintResultCode = P_CON_RESULT_CODE_KANKYO_MASTER_NONE
        Set xParameterList = Nothing
        Exit Function

    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    
    afIsExistKankyoData = True
    
End Function

Function afGetUriageMailSettei()
'************************************************************************
'*  関数名      : Function afGetUriageMailSettei
'*  機能概要    : 売上報告ﾒｰﾙ設定情報の取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
Dim xSql
Dim xParameterList
Dim xDBResult

Const X_IDX_TENPO_KUBUN	= 0		'店舗選択区分
Const X_IDX_SORT_KUBUN	= 1		'明細順区分
Const X_IDX_SHOKEI_FLG	= 2		'小計出力ﾌﾗｸﾞ
Const X_IDX_SOGOKEI_FLG	= 3		'総合計出力ﾌﾗｸﾞ
Const X_IDX_OUTPUT_KUBUN= 4		'出力方法区分
Const X_IDX_KIJUN_TIME	= 5		'基準時刻

   
    afGetUriageMailSettei = False
    
    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [店舗選択区分] "
    xSql = xSql & ",[明細順区分] "
    xSql = xSql & ",[小計出力ﾌﾗｸﾞ] "
    xSql = xSql & ",[総合計出力ﾌﾗｸﾞ] "
    xSql = xSql & ",[出力方法区分] "
    xSql = xSql & ",[基準時刻] "
    xSql = xSql & " FROM [M_売上報告ﾒｰﾙ設定] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0) '企業CD:Numeric(8, 0)
   
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetUriageMailSettei(kensakuAjax_uriageMailSetteiLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        'OK
        aplngTenpoKubun = Clng(xDBResult.RecordTbl(X_IDX_TENPO_KUBUN,0))
        aplngSortKubun = Clng(xDBResult.RecordTbl(X_IDX_SORT_KUBUN,0))
        aplngShokeiFlg = Clng(xDBResult.RecordTbl(X_IDX_SHOKEI_FLG,0))
        aplngSogokeiFlg = Clng(xDBResult.RecordTbl(X_IDX_SOGOKEI_FLG,0))
        aplngOutputKubun = Clng(xDBResult.RecordTbl(X_IDX_OUTPUT_KUBUN,0))
        apstrKijunTime = xDBResult.RecordTbl(X_IDX_KIJUN_TIME,0)
        aplngUriageSetteiCnt = xDBResult.RecordCnt

    Case SQL_DATA_NONE

        aplngTenpoKubun = P_CON_KBN_TENPO_ALL
        aplngSortKubun = P_CON_KBN_SORT_TENPO
        aplngShokeiFlg = P_CON_KBN_SHOKEI_OFF
        aplngSogokeiFlg = P_CON_KBN_SOGOKEI_OFF
        aplngOutputKubun = P_CON_KBN_OUTPUT_MAIL
        apstrKijunTime = "00:30"
        aplngUriageSetteiCnt = 0 

    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    
    afGetUriageMailSettei = True
    
End Function

Function afGetTenpoData()
'************************************************************************
'*  関数名      : Function afGetTenpoData
'*  機能概要    : 対象店舗情報の取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    Const X_IDX_TENPO_CD	= 0	'店舗CD
    Const X_IDX_TENPO_NAME	= 1	'店舗名称

    afGetTenpoData = False
    
    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & "  [M_売上報告ﾒｰﾙ設定_対象店舗].[店舗CD]"
    xSql = xSql & " ,[M_店舗].[店舗名称]"
    xSql = xSql & " FROM [M_売上報告ﾒｰﾙ設定_対象店舗] WITH(NOLOCK) "
    xSql = xSql & " INNER JOIN [M_店舗] WITH(NOLOCK) "
    xSql = xSql & " ON [M_売上報告ﾒｰﾙ設定_対象店舗].[企業CD]=[M_店舗].[企業CD] "
    xSql = xSql & " AND [M_売上報告ﾒｰﾙ設定_対象店舗].[店舗CD]=[M_店舗].[店舗CD] "

    xSql = xSql & " WHERE [M_売上報告ﾒｰﾙ設定_対象店舗].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)    '企業CD:Numeric(8, 0)
    xSql = xSql & " ORDER BY [M_売上報告ﾒｰﾙ設定_対象店舗].[店舗CD]"
   
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetTenpoData(kensakuAjax_uriageMailSetteiLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        'OK
        aplngUriageSetteiTenpoCnt = xDBResult.RecordCnt -1

        For xIdx = 0 To xDBResult.RecordCnt -1
            If (xIdx = 0) Then
                apstrUriageSetteiTenpoCD = xDBResult.RecordTbl(X_IDX_TENPO_CD,xIdx)

                If (xDBResult.RecordCnt = 1) Then
                    apstrUriageSetteiTenpoNm = "（" & xDBResult.RecordTbl(X_IDX_TENPO_NAME,0) & "）"
                Else
                    apstrUriageSetteiTenpoNm = "（" & xDBResult.RecordTbl(X_IDX_TENPO_NAME,0) & "、他" & aplngUriageSetteiTenpoCnt & "店舗）"
                End If
            Else
                apstrUriageSetteiTenpoCD = apstrUriageSetteiTenpoCD & "," & xDBResult.RecordTbl(X_IDX_TENPO_CD,xIdx)
            End If
        Next

    Case SQL_DATA_NONE
        aplngUriageSetteiTenpoCnt = 0
        apstrUriageSetteiTenpoNm = "（設定無し）"

    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    
    afGetTenpoData = True
    
End Function

Function afGetTenpoData_SetteiTenpo()
'************************************************************************
'*  関数名      : Function afGetTenpoData_SetteiTenpo
'*  機能概要    : 対象店舗情報の取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList


    afGetTenpoData_SetteiTenpo = False
    
    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & "  [M_店舗].[店舗CD]"
    xSql = xSql & " ,[M_店舗].[店舗名称]"
    xSql = xSql & " ,CASE WHEN [M_売上報告ﾒｰﾙ設定_対象店舗].[店舗CD] IS NULL THEN 0 ELSE 1 END "

    xSql = xSql & " FROM [M_店舗] WITH(NOLOCK) "

    xSql = xSql & " INNER JOIN "
    xSql = xSql & "("
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonShiiresakiCd, apstrLogonUserId, G_CON_TENPO_KBN_TENPO, Left(cfSetDatetime(),10), 0, "0", xParameterList)
    xSql = xSql & ") AS WK_店舗"
    xSql = xSql & " ON [WK_店舗].[企業CD] = [M_店舗].[企業CD]"
    xSql = xSql & " AND [WK_店舗].[店舗CD] = [M_店舗].[店舗CD]"

    xSql = xSql & " LEFT JOIN [M_売上報告ﾒｰﾙ設定_対象店舗] WITH(NOLOCK) "
    xSql = xSql & " ON [M_店舗].[企業CD]=[M_売上報告ﾒｰﾙ設定_対象店舗].[企業CD] "
    xSql = xSql & " AND [M_店舗].[店舗CD]=[M_売上報告ﾒｰﾙ設定_対象店舗].[店舗CD] "

    xSql = xSql & " ORDER BY WK_店舗.表示順"


    Set apDBResult_TenpoData = cfSelectArrayData(xSql, xParameterList, "afGetTenpoData_SetteiTenpo(kensakuAjax_uriageMailSetteiLayer_searchTenpo.asp)")
    Select Case apDBResult_TenpoData.Code
    Case SQL_SUCCESS
        'OK

    Case SQL_DATA_NONE
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If apDBResult_TenpoData.IsSystemRetryPossible() Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    
    afGetTenpoData_SetteiTenpo = True
    
End Function

Function afGetSoushinTime()
'************************************************************************
'*  関数名      : Function afGetSoushinTime
'*  機能概要    : 送信時刻情報の取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList

    afGetSoushinTime = False
    
    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [送信時刻]"
    xSql = xSql & " FROM [M_売上報告ﾒｰﾙ設定_送信時刻] WITH(NOLOCK) "
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)    '企業CD:Numeric(8, 0)
    Set apDBResult_SousinTime = cfSelectArrayData(xSql, xParameterList, "afGetSoushinTime(kensakuAjax_uriageMailSetteiLayer.asp)")
    Select Case apDBResult_SousinTime.Code
    Case SQL_SUCCESS
        'OK

    Case SQL_DATA_NONE


    Case Else
        'SQL_NG
        If apDBResult_SousinTime.IsSystemRetryPossible() Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    afGetSoushinTime = True
    
End Function

Function afGetOutputItem()
'************************************************************************
'*  関数名      : Function afGetOutputItem
'*  機能概要    : 対象店舗情報の取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    Const X_IDX_ITEM_ID	    = 0		'項目ID
    Const X_IDX_ITEM_NAME	= 1		'表示項目名


    afGetOutputItem = False
    
    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & "  [MNT_環境設定_出力可能項目].[項目ID]"
    xSql = xSql & " ,[MNT_環境設定_出力可能項目].[表示項目名]"

    xSql = xSql & " FROM [MNT_環境設定_出力可能項目] WITH(NOLOCK) "

    xSql = xSql & " INNER JOIN [M_環境設定_売上_日報設定] "
    xSql = xSql & " ON  [MNT_環境設定_出力可能項目].[項目ID] = [M_環境設定_売上_日報設定].[項目ID]"
    xSql = xSql & " AND [M_環境設定_売上_日報設定].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)    '企業CD:Numeric(8, 0)

    xSql = xSql & " LEFT JOIN [M_売上報告ﾒｰﾙ設定_出力項目] "
    xSql = xSql & " ON  [MNT_環境設定_出力可能項目].[項目ID] = [M_売上報告ﾒｰﾙ設定_出力項目].[項目ID]"

    xSql = xSql & " WHERE [MNT_環境設定_出力可能項目].[ｼｽﾃﾑID] = " & SYS_PORTAL_ID_URIAGE
    xSql = xSql & " AND [M_売上報告ﾒｰﾙ設定_出力項目].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)    '企業CD:Numeric(8, 0)

    xSql = xSql & " ORDER BY [M_環境設定_売上_日報設定].[表示順]"

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetOutputItem(kensakuAjax_uriageMailSetteiLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        'OK
        For xIdx = 0 To xDBResult.RecordCnt -1
            If (xIdx = 0) Then
                aplngUriageSetteiItemId = xDBResult.RecordTbl(X_IDX_ITEM_ID,xIdx)
                apstrUriageSetteiItemNm = xDBResult.RecordTbl(X_IDX_ITEM_NAME,xIdx)
            Else
                aplngUriageSetteiItemId = aplngUriageSetteiItemId & "," & xDBResult.RecordTbl(X_IDX_ITEM_ID,xIdx)
                apstrUriageSetteiItemNm = apstrUriageSetteiItemNm & "、" & xDBResult.RecordTbl(X_IDX_ITEM_NAME,xIdx)
            End If
        Next

    Case SQL_DATA_NONE

        apstrUriageSetteiItemNm = "設定無し"

    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    
    afGetOutputItem = True
    
End Function

Sub asCreateHtml_Layer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Layer()
'*  機能概要    : レイヤHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'*              : Rev 17.4.17  掲示板メール修正対応 by 力久
'*              : Rev 18.10.18 文言の改善・売上ポータルから利用できるよう修正等 by 末永
'************************************************************************
Dim xTimeTbl(23,1)
Dim xIdx

Dim xIdx_time

    For xIdx = 0 To 23
    	xTimeTbl(xIdx,0) = Right("00" & xIdx,2) & ":30"
    	xTimeTbl(xIdx,1) = False

        For xIdx_time = 0 To apDBResult_SousinTime.RecordCnt -1
            If (xTimeTbl(xIdx,0) = apDBResult_SousinTime.RecordTbl(0,xIdx_time)) Then
                xTimeTbl(xIdx,1) = True
                Exit For
            End If
        Next
	Next
%>

<div id="divMain_UriageMailSetteiLayer" style="margin-top: 10px;width:700px;">
<form id="frmUriageMailSettei" name="frmUriageMailSettei">

    <table style="padding: 0px;width:700px;">
        <% '''TODO ここから削除 %>
    <tr>
        <td class="cell_header" width="200px">
             対象店舗
			<img src="<% cwStr(G_CON_IMG_ICON_REQUIRED) %>" style="vertical-align: middle;">
			<img src="<% cwStr(G_CON_IMG_ICON_TMF_SETTING) %>" name="imgUriageMailSetteiLayer_Setting_Tenpo"  id="imgUriageMailSetteiLayer_Setting_Tenpo" 
                style="vertical-align: middle;height:20px;" float="right" class="img_button">
			<img src="<% cwStr(G_CON_IMG_ICON_TMF_SETTING_GRAY) %>" name="imgUriageMailSetteiLayer_Setting_Tenpo_Gray"  id="imgUriageMailSetteiLayer_Setting_Tenpo_Gray" 
                style="vertical-align: middle;height:20px;" float="right" class="img_button">
        </td>
        <td class="cell_field"  colspan="3" width="480px">
            <div id="idUriageMail_TenpoKubun">
                <label for="lngUriageMail_TenpoKubun<% cwStr(P_CON_KBN_TENPO_ALL) %>">
                    <input type="radio" name="lngUriageMail_TenpoKubun" id="lngUriageMail_TenpoKubun<% cwStr(P_CON_KBN_TENPO_ALL) %>" 
                        value="<% cwStr(P_CON_KBN_TENPO_ALL) %>" 
                        <% cwStr(cfCompareToChecked(aplngTenpoKubun, P_CON_KBN_TENPO_ALL)) %>
                        />全ての店舗
                </label>
                <label for="lngUriageMail_TenpoKubun<% cwStr(P_CON_KBN_TENPO_SELECT) %>"> 
                    <input type="radio" name="lngUriageMail_TenpoKubun" id="lngUriageMail_TenpoKubun<% cwStr(P_CON_KBN_TENPO_SELECT) %>" 
                        value="<% cwStr(P_CON_KBN_TENPO_SELECT) %>" 
                        <% cwStr(cfCompareToChecked(aplngTenpoKubun, P_CON_KBN_TENPO_SELECT)) %>
                        />店舗指定
                </label>
                <label id="idSetteiTenpo" style="margin-left: 10px;">
                    <% cwStr(apstrUriageSetteiTenpoNm) %>
                </label>
            </div>
        </td>
    </tr>
        <% '''TODO ここまで削除 %>
    <tr>
        <td class="cell_header">
            送信時刻
			<img src="<% cwStr(G_CON_IMG_ICON_REQUIRED) %>" style="vertical-align: middle;">
        </td>
        <td class="cell_field"  colspan="3" style="padding-top: 10px;padding-bottom:10px;">

			<% For xIdx = 0 To 23 %>
				<%'メンテ時間は非表示 %>
				<% If xTimeTbl(xIdx,0) = "05:30" Or xTimeTbl(xIdx,0) = "06:30" Then%>
				<label style="visibility:hidden;float:left;width:60px;">
                    <input type="checkbox" id="chkUriageMail_TimeList_<% cwStr(xIdx)%>" name="chkUriageMail_TimeList_<% cwStr(xIdx)%>" value="0" /><% cwStr(xTimeTbl(xIdx,0))%>
				</label>
                <% Else %>
				<label style="display:block;float:left;width:60px;">
                    <input type="checkbox" id="chkUriageMail_TimeList_<% cwStr(xIdx)%>" name="chkUriageMail_TimeList_<% cwStr(xIdx)%>"
                        value="1" <% cwStr(cfIIf(xTimeTbl(xIdx,1), "checked", "")) %> /><% cwStr(xTimeTbl(xIdx,0))%>
				</label>
				<% End If %>
				<% If xTimeTbl(xIdx,0) = "05:30" Or xTimeTbl(xIdx,0) = "11:30" Or xTimeTbl(xIdx,0) = "17:30" Then %>
					<br /><br />
				<% End If %>
                <input type="hidden" id="strUriageMail_TimeList_<% cwStr(xIdx)%>" value="<% cwStr(xTimeTbl(xIdx,0)) %>" />

			<% Next %>

        </td>
    </tr>
    <tr>
        <td class="cell_header">
            基準時刻
        </td>
        <td class="cell_field"  colspan="3" style="padding-top: 10px;padding-bottom:5px;">
			<select id="selUriageMail_SendingTime" name="selUriageMail_SendingTime">

                <% For xIdx = 0 To UBound(xTimeTbl) %>
                    <% If (xTimeTbl(xIdx,0) <> "05:30" AND xTimeTbl(xIdx,0) <> "06:30") Then %>
                    <option value="<% cwStr(xTimeTbl(xIdx,0)) %>" <% cwStr(cfCompareToSelected(apstrKijunTime, xTimeTbl(xIdx,0))) %>><% cwStr(xTimeTbl(xIdx,0)) %></option>
                    <% End If %>
                <% Next %>

			</select> より前の送信時刻は前日分が送信対象
            <br />
			<div style="color:red;padding-top: 5px;">
                ※売上報告メール送信対象売上日を処理実施日の前日分と当日分の<br />&nbsp;&nbsp;&nbsp;どちらにするかを判定する時刻を設定します。<br />
                &nbsp;&nbsp;&nbsp;基準時刻より前の送信時刻は前日分、以降の送信時刻は当日分とします。<br />
                &nbsp;&nbsp;&nbsp;ただし、基準時刻に[00:30]を指定した時は、全ての送信時刻は前日分になります。
			</div>
        </td>
    </tr>
        <% '''TODO ここから削除 %>
    <tr>
        <td class="cell_header cell_center" colspan="4">
            出力設定
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            並び順
        </td>
        <td class="cell_field"  colspan="3">
            <div id="idUriageMail_SortKubun">
                <label for="lngUriageMail_SortKubun<% cwStr(P_CON_KBN_SORT_TENPO) %>">
                    <input type="radio" name="lngUriageMail_SortKubun" id="lngUriageMail_SortKubun<% cwStr(P_CON_KBN_SORT_TENPO) %>" 
                        value="<% cwStr(P_CON_KBN_SORT_TENPO) %>" 
                        <% cwStr(cfCompareToChecked(aplngSortKubun, P_CON_KBN_SORT_TENPO)) %>
                        />店舗CD順
                </label>
                <label for="lngUriageMail_SortKubun<% cwStr(P_CON_KBN_SORT_GYOTAI_TENPO) %>"> 
                    <input type="radio" name="lngUriageMail_SortKubun" id="lngUriageMail_SortKubun<% cwStr(P_CON_KBN_SORT_GYOTAI_TENPO) %>" 
                        value="<% cwStr(P_CON_KBN_SORT_GYOTAI_TENPO) %>" 
                        <% cwStr(cfCompareToChecked(aplngSortKubun, P_CON_KBN_SORT_GYOTAI_TENPO)) %>
                        />業態CD、店舗CD順
                </label>
                <label for="lngUriageMail_SortKubun<% cwStr(P_CON_KBN_SORT_CHIKU_TENPO) %>"> 
                    <input type="radio" name="lngUriageMail_SortKubun" id="lngUriageMail_SortKubun<% cwStr(P_CON_KBN_SORT_CHIKU_TENPO) %>" 
                        value="<% cwStr(P_CON_KBN_SORT_CHIKU_TENPO) %>" 
                        <% cwStr(cfCompareToChecked(aplngSortKubun, P_CON_KBN_SORT_CHIKU_TENPO)) %>
                        />地区CD、店舗CD順
                </label>
            </div>
        </td>
    </tr>
    <tr id="trUriageMail_Sort_Tenpo">
        <td class="cell_header" style="width:200px">
            総合計出力
        </td>
        <td class="cell_field"  colspan="3">
            <div id="idUriageMail_SogokeiKubun">
                <label for="lngUriageMail_SogokeiKubun<% cwStr(P_CON_KBN_SOGOKEI_OFF) %>">
                    <input type="radio" name="lngUriageMail_SogokeiKubun" id="lngUriageMail_SogokeiKubun<% cwStr(P_CON_KBN_SOGOKEI_OFF) %>" 
                        value="<% cwStr(P_CON_KBN_SOGOKEI_OFF) %>" 
                        <% cwStr(cfCompareToChecked(aplngSogokeiFlg, P_CON_KBN_SOGOKEI_OFF)) %>
                        />しない
                </label>
                <label for="lngUriageMail_SogokeiKubun<% cwStr(P_CON_KBN_SOGOKEI_ON) %>"> 
                    <input type="radio" name="lngUriageMail_SogokeiKubun" id="lngUriageMail_SogokeiKubun<% cwStr(P_CON_KBN_SOGOKEI_ON) %>" 
                        value="<% cwStr(P_CON_KBN_SOGOKEI_ON) %>" 
                        <% cwStr(cfCompareToChecked(aplngSogokeiFlg, P_CON_KBN_SOGOKEI_ON)) %>
                        />する
                </label>
                <input type="hidden" id="lngUriageMail_ShokeiKubun" value="0" />
            </div>
        </td>
    </tr>
    <tr id="trUriageMail_Sort_GyotaiChiku" style="display:none;">
        <td class="cell_header" style="width:200px">
            <label id="lblUriageMail_Sort_GyotaiChiku">業態小計出力</label>
        </td>
        <td class="cell_field"  style="width:150px">
            <div id="idUriageMail_ShokeiKubun">
                <label for="lngUriageMail_ShokeiKubun_GC<% cwStr(P_CON_KBN_SHOKEI_OFF) %>">
                    <input type="radio" name="lngUriageMail_ShokeiKubun" id="lngUriageMail_ShokeiKubun<% cwStr(P_CON_KBN_SHOKEI_OFF) %>" 
                        value="<% cwStr(P_CON_KBN_SHOKEI_OFF) %>" 
                        <% cwStr(cfCompareToChecked(aplngShokeiFlg, P_CON_KBN_SHOKEI_OFF)) %>
                        />しない
                </label>
                <label for="lngUriageMail_ShokeiKubun_GC<% cwStr(P_CON_KBN_SHOKEI_ON) %>"> 
                    <input type="radio" name="lngUriageMail_ShokeiKubun" id="lngUriageMail_ShokeiKubun<% cwStr(P_CON_KBN_SHOKEI_ON) %>" 
                        value="<% cwStr(P_CON_KBN_SHOKEI_ON) %>" 
                        <% cwStr(cfCompareToChecked(aplngShokeiFlg, P_CON_KBN_SHOKEI_ON)) %>
                        />する
                </label>
            </div>
        </td>
        <td class="cell_header" style="width:150px">
            総合計出力
        </td>
        <td class="cell_field"  style="width:150px">
            <div id="idUriageMail_SogokeiKubun_GC">
                <label for="lngUriageMail_SogokeiKubun_GC<% cwStr(P_CON_KBN_SOGOKEI_OFF) %>">
                    <input type="radio" name="lngUriageMail_SogokeiKubun_GC" id="lngUriageMail_SogokeiKubun_GC<% cwStr(P_CON_KBN_SOGOKEI_OFF) %>" 
                        value="<% cwStr(P_CON_KBN_SOGOKEI_OFF) %>" 
                        <% cwStr(cfCompareToChecked(aplngSogokeiFlg, P_CON_KBN_SOGOKEI_OFF)) %>
                        />しない
                </label>
                <label for="lngUriageMail_SogokeiKubun<% cwStr(P_CON_KBN_SOGOKEI_ON) %>"> 
                    <input type="radio" name="lngUriageMail_SogokeiKubun_GC" id="lngUriageMail_SogokeiKubun_GC<% cwStr(P_CON_KBN_SOGOKEI_ON) %>" 
                        value="<% cwStr(P_CON_KBN_SOGOKEI_ON) %>" 
                        <% cwStr(cfCompareToChecked(aplngSogokeiFlg, P_CON_KBN_SOGOKEI_ON)) %>
                        />する
                </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="200px">
            出力項目
			<img src="<% cwStr(G_CON_IMG_ICON_REQUIRED) %>" style="vertical-align: middle;">
			<img src="<% cwStr(G_CON_IMG_ICON_TMF_SETTING) %>" name="imgUriageMailSetteiLayer_Setting_Item" 
                style="vertical-align: middle;height:20px;" float="right" class="img_button">
        </td>
        <td class="cell_field"  colspan="3">
            <div id="idUriageMail_OutputItemName">
                <% cwStr(apstrUriageSetteiItemNm) %>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header" style="width:100px">
            出力方法
        </td>
        <td class="cell_field"  colspan="3">
            <div id="idUriageMail_OutputKubun">
                <label for="lngUriageMail_OutputKubun<% cwStr(P_CON_KBN_OUTPUT_MAIL) %>">
                    <input type="radio" name="lngUriageMail_OutputKubun" id="lngUriageMail_OutputKubun<% cwStr(P_CON_KBN_OUTPUT_MAIL) %>" 
                        value="<% cwStr(P_CON_KBN_OUTPUT_MAIL) %>" 
                        <% cwStr(cfCompareToChecked(aplngOutputKubun, P_CON_KBN_OUTPUT_MAIL)) %>
                        />メール本文
                </label>
                <label for="lngUriageMail_OutputKubun<% cwStr(P_CON_KBN_OUTPUT_PDF) %>"> 
                    <input type="radio" name="lngUriageMail_OutputKubun" id="lngUriageMail_OutputKubun<% cwStr(P_CON_KBN_OUTPUT_PDF) %>" 
                        value="<% cwStr(P_CON_KBN_OUTPUT_PDF) %>" 
                        <% cwStr(cfCompareToChecked(aplngOutputKubun, P_CON_KBN_OUTPUT_PDF)) %>
                        />PDF添付
                </label>
            </div>
        </td>
    </tr>
        <% '''TODO ここまで削除 %>
        <% '''TODO ここから追加 id、name、ボタン押下時の処理やセレクトの中身はまだ%>
    <tr>
        <td class="cell_header" width="200px">
            出力パターン
         	<img src="<% cwStr(G_CON_IMG_ICON_REQUIRED) %>" style="vertical-align: middle;">
	    	<img src="<% cwStr(G_CON_IMG_ICON_TMF_SETTING) %>" name="imgUriageMailSetteiLayer_Setting_Item" 
                 style="vertical-align: middle;height:20px;" float="right" class="img_button">
        </td>
        <td class="cell_field"  colspan="3">
            <div id="Div1">
                <select id="Select1" name="selUriageMail_SendingTime">

                <% For xIdx = 0 To UBound(xTimeTbl) %>
                    <option value="<% cwStr(xTimeTbl(xIdx,0)) %>" <% cwStr(cfCompareToSelected(apstrKijunTime, xTimeTbl(xIdx,0))) %>><% cwStr(xTimeTbl(xIdx,1)) %></option>
                <% Next %>

			</select>
            </div>
        </td>
    </tr>
        <% '''TODO ここまで追加 %>
    </table>
	<div style="color:red;padding-top: 5px;">
        ※送信時点で送信対象となる売上情報が1件もない場合、メールは送信されません。
	</div>

    <div style="width: 100%">
    <% If (aplngUriageSetteiCnt = 0) Then%>
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_INSERT) %>" name="imgUriageMailSetteiLayer_Insert" id="imgUriageMailSetteiLayer_Insert" class="img_button right" style="margin: 0px 0px 0px 0px;"
            alt="登録" title="登録" />
    <% Else %>
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_UPDATE) %>" name="imgUriageMailSetteiLayer_Update" id="imgUriageMailSetteiLayer_Update" class="img_button right" style="margin: 0px 0px 0px 0px;"
            alt="更新" title="更新" />
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_DELETE) %>" name="imgUriageMailSetteiLayer_Delete" id="imgUriageMailSetteiLayer_Delete" class="img_button right" style="margin: 0px 0px 0px 0px;"
            alt="削除" title="削除" />
   <% End If %>
    </div>

	<select id="hidlngUriageMail_SetteiTenpo" name="hidlngUriageMail_SetteiTenpo" size="10" multiple style="display:none;">
    <% For xIdx = 0 To UBound(apDBResult_TenpoData.RecordTbl, 2) %>
        <option id="hidlngUriageMail_SetteiTenpo_<% cwStr(apDBResult_TenpoData.RecordTbl(0, xIdx)) %>" value="<% cwStr(apDBResult_TenpoData.RecordTbl(0, xIdx)) %>" <% cwStr(cfCompareToSelected(apDBResult_TenpoData.RecordTbl(2, xIdx), 1)) %>><% cwStr(apDBResult_TenpoData.RecordTbl(1, xIdx)) %></option>
    <% Next %>
	</select>

    <input type="hidden" id="strUriageSetteiItemId" value="<% cwStr(aplngUriageSetteiItemId) %>" />
    <input type="hidden" id="strUriageSetteiTenpoCd" value="<% cwStr(apstrUriageSetteiTenpoCD) %>" />

    </form>
</div>
<input type="hidden" id="hidUriageMailSetteiLayer_Result" value="<% cwStr(apintResultCode) %>" />

<%
End Sub

Sub asCreateHtml_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidUriageMailSetteiLayer_Result" value="<% cwStr(apintResultCode) %>" />
<%  
End Sub
%>
