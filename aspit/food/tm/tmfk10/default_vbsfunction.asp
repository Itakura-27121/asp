<!-- default_vbsfunction.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_vbsfunction.asp
'*  機能概要    : プログラム固有の画面共通関数VBScript
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.1.26  売上速報取込対応 by 鈴木
'*              : Rev 17.3.15  16_083 TECPOS客層別売上集信対応 by 八太
'*              : Rev 17.5.11  No.16_099 売上速報対応（ASPIT標準）(s-597)
'*              :              No.16_080 売上取込エラー改善（ﾌｰﾄﾞｱﾄﾞﾚｽ）(s-557) by 吉村み
'*              : Rev 17.6.26  No.16_077 売上取込エラー改善（POSCUBE) by 吉村み
'*              : Rev 17.11.21 No.17_067 TEC_POS サーバ優先時の仕様変更(s-721) by 吉村み
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'*              : Rev 20.10.13 No.182 POSCUBE日報とASPIT日報の差異解消の改修（s-1077） by 松尾
'*              : Rev 21.11.2  No.215 スマレジとの売上連携対応（s-1091） by 西野
'*              : Rev 25.9.17 V2A9-1221 Airレジデータ（Airレジフォーマット対応）連携の件（s-1412） by 堺
'*              : Rev 25.11.6  V2A9-1245 総売上金額算出方法の仕様改修について（s-1421） by 森口
'************************************************************************

Function afGetMessage(ByVal vErrorCode)
'************************************************************************
'*  関数名      : afGetMessage
'*  機能概要    : エラーメッセージを取得
'*  引数        : ByVal vErrorCode : エラーコード(IN)
'*  戻り値      : エラーメッセージ
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xMessage
    
    Select Case vErrorCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        xMessage = ""
    Case 101
        xMessage = Replace(MSG_INF005, "{0}", "企業")
    Case 102
        xMessage = Replace(MSG_INF005, "{0}", "店舗")
    Case Else
        xMessage = MSG_ERR001
    End Select
    
    afGetMessage = xMessage
    
End Function

Sub asCreateHtml_Common_Message()
'************************************************************************
'*  関数名      : asCreateHtml_Common_Message() 
'*  機能概要    : メッセージ表示用のHTMLを生成する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
<div id="idCommonMessageBlock" class="nodisp messageBlock" style="margin-top:20px; margin-bottom:20px;">
    <div class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center;"></div>
</div>
<%
End Sub

Function afReplaceString(byval vstrSourceString, byval vstrTargetString, byval vstrReplaceString, byval vlngChangeModeFlag, byval vlngZeroPaddingLength)
'************************************************************************
'*  関数名      : afReplaceString()
'*  機能概要    : 文字列置換
'*  引数        : vstrSourceString     :元文字列
'*                vstrTargetString     :置換対象の文字列
'*                vstrReplaceString    :置換後の文字列（パディングなし）
'*                vlngChangemodeFlag   :変換モード（0：なにもしない、1：ゼロ埋めなし、2：ゼロ埋めあり）
'*                vlngZeroPaddingLength:ゼロ埋め有り時の桁数
'*  戻り値      : 作成結果文字列
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xstrCreateString 
    Dim xstrZeroString
    Dim xIdx
    xstrCreateString = vstrSourceString
    xstrZeroString = ""

    If  vlngChangeModeFlag = 0 Then
        '置換無し（処理なし）
        
    Else
        '置換あり
        If vlngChangeModeFlag = 1 Then
            'ゼロ埋め無しの場合、パディング文字は「""」
            xstrCreateString = Replace(xstrCreateString, vstrTargetString, vstrReplaceString)
        
        ElseIf vlngChangeModeFlag = 2 Then
            'ゼロ埋めありの場合、パディング文字は「"0"」を桁数分
            xstrCreateString = Replace(xstrCreateString, vstrTargetString, cfZeroFill(vstrReplaceString, vlngZeroPaddingLength))

        End If
    End If
    Call csOutputLogDebug("afReplaceString(default_vbsfunction.asp)", "xstrCreateString = " & xstrCreateString, agblnDebugMode)

    afReplaceString = xstrCreateString

End Function


Function afGetUsableKigyo()
'************************************************************************
'*  関数名      : afGetUsableKigyo()
'*  機能概要    : 選択可能な企業の一覧を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    afGetUsableKigyo = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT [企業CD] "
    xSql = xSql & "      ,[企業名称] "
    xSql = xSql & "      ,[企業略称] "
    xSql = xSql & "      ,[企業ｶﾅ名称] "
    xSql = xSql & "  FROM [M_企業]  WITH(NOLOCK) "
    xSql = xSql & "  WHERE "
    xSql = xSql & "  EXISTS ( "
    xSql = xSql & "  SELECT * FROM [M_売上基本] WITH(NOLOCK) "
    xSql = xSql & "  WHERE [M_企業].企業CD = [M_売上基本].企業CD "
    xSql = xSql & "  ) "
    xSql = xSql & "  ORDER BY "
    xSql = xSql & "    企業CD ASC "
    
    Set apUsableKigyo = cfSelectArrayData(xSql, xParameterList, "afGetUsableKigyo(default_vbsfunction.asp)")

    Select Case apUsableKigyo.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apUsableKigyo.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    
    afGetUsableKigyo = True

End Function


Function afGetUsableTenpo()
'************************************************************************
'*  関数名      : afGetUsableTenpo()
'*  機能概要    : 選択可能な店舗の一覧を取得
'*  引数        : 無し
'*  戻り値      : 正常：TRUE／エラー：FALSE
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    afGetUsableTenpo = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT M_店舗.[企業CD] "
    xSql = xSql & "      ,M_店舗.[店舗CD] "
    xSql = xSql & "      ,M_店舗.[店舗名称] "
    xSql = xSql & "      ,M_店舗.[店舗ｶﾅ名称] "
    xSql = xSql & "  FROM [M_店舗] WITH(NOLOCK) "
    xSql = xSql & "  INNER JOIN [M_店舗詳細] WITH(NOLOCK) "
    xSql = xSql & "  ON  M_店舗.企業CD = M_店舗詳細.企業CD "
    xSql = xSql & "  AND M_店舗.店舗CD = M_店舗詳細.店舗CD "
    xSql = xSql & "  WHERE M_店舗.企業CD = ?"
    xSql = xSql & "  AND  (M_店舗詳細.ASPITﾃﾞｰﾀ開始日付 = '' OR M_店舗詳細.ASPITﾃﾞｰﾀ開始日付 <= ?) "
    xSql = xSql & "  AND  (M_店舗詳細.ASPITﾃﾞｰﾀ終了日付 > ?) "
    xSql = xSql & "  AND NOT EXISTS (  "
    xSql = xSql & "    SELECT  * "
    xSql = xSql & "    FROM " & afGetSqlKanriByPosType("TBL_WORK") & " TBL_管理 "
    xSql = xSql & "    WHERE TBL_管理.企業CD = M_店舗.企業CD "
    xSql = xSql & "      AND TBL_管理.店舗CD = M_店舗.店舗CD "
    xSql = xSql & "  ) "
    xSql = xSql & "  AND NOT EXISTS (  "
    xSql = xSql & "    SELECT  * "
    xSql = xSql & "    FROM M_売上ﾃﾞｰﾀ取込管理_付加情報 TBL_付加 WITH(NOLOCK) "
    xSql = xSql & "    WHERE TBL_付加.企業CD = M_店舗.企業CD "
    xSql = xSql & "      AND TBL_付加.店舗CD = M_店舗.店舗CD "
    xSql = xSql & "  ) "

    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)                      '企業CD, numeric(8, 0)
    Call xParameterList.AddVarchar(Left(apstrWorkCreateDate, 10), 10)       '当日, varchar(10, 0)
    Call xParameterList.AddVarchar(Left(apstrWorkCreateDate, 10), 10)       '当日, varchar(10, 0)
    
    Set apUsableTenpo = cfSelectArrayData(xSql, xParameterList, "afGetUsableTenpo(default_vbsfunction.asp)")
    apUsableTenpoCount = apUsableTenpo.RecordCnt
    Select Case apUsableTenpo.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apUsableTenpo.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetUsableTenpo = True
End Function


Function afGetSearchTenpo()
'************************************************************************
'*  関数名      : afGetSearchTenpo()
'*  機能概要    : 選択可能な店舗の一覧を取得
'*  引数        : 無し
'*  戻り値      : 正常：TRUE／エラー：FALSE
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    afGetSearchTenpo = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT M_店舗.[企業CD] "
    xSql = xSql & "      ,M_店舗.[店舗CD] "
    xSql = xSql & "      ,M_店舗.[店舗名称] "
    xSql = xSql & "      ,M_店舗.[店舗ｶﾅ名称] "
    xSql = xSql & "  FROM [M_店舗] WITH(NOLOCK) "
    xSql = xSql & "  INNER JOIN [M_店舗詳細] WITH(NOLOCK) "
    xSql = xSql & "  ON  M_店舗.企業CD = M_店舗詳細.企業CD "
    xSql = xSql & "  AND M_店舗.店舗CD = M_店舗詳細.店舗CD "
    xSql = xSql & "  WHERE M_店舗.企業CD = ?"
    xSql = xSql & "  AND  (M_店舗詳細.ASPITﾃﾞｰﾀ開始日付 = '' OR M_店舗詳細.ASPITﾃﾞｰﾀ開始日付 <= ?) "
    xSql = xSql & "  AND  (M_店舗詳細.ASPITﾃﾞｰﾀ終了日付 > ?) "

    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)                      '企業CD, numeric(8, 0)
    Call xParameterList.AddVarchar(Left(apstrWorkCreateDate, 10), 10)       '当日, varchar(10, 0)
    Call xParameterList.AddVarchar(Left(apstrWorkCreateDate, 10), 10)       '当日, varchar(10, 0)
    
    Set apUsableTenpo = cfSelectArrayData(xSql, xParameterList, "afGetSearchTenpo(default_vbsfunction.asp)")
    apUsableTenpoCount = apUsableTenpo.RecordCnt
    Select Case apUsableTenpo.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apUsableTenpo.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetSearchTenpo = True
End Function

Sub asCreateHtml_UsableTenpo(vstrDisabled)
'************************************************************************
'*  関数名      : asCreateHtml_UsableTenpo()
'*  機能概要    : 店舗SELECT描画
'*  引数        : vstrDisabled：selectboxの使用可不可（disabledの文字）
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xIdx
    Call csOutputLogDebug("asCreateHtml_UsableTenpo(default_vbsfunction.asp)", "店舗セレクトＢＯＸ描画", agblnDebugMode)
%>
        <select id="idUsableTenpo" class="sel_100per" <% cwStr(vstrDisabled) %> >
            <option value="-1"></option>
            <option value="0"><% cwStr(P_CON_ZENTEN_NAME) %></option>
        <%
        Call csOutputLogDebug("asCreateHtml_New(default_vbsfunction.asp)", "ループ開始", agblnDebugMode)
        For xIdx = 0 To apUsableTenpoCount - 1
            Call csOutputLogDebug("asCreateHtml_New(default_vbsfunction.asp)", "idx" & xIdx, agblnDebugMode)
        %>
            <option value="<% cwStr(apUsableTenpo.RecordTbl(P_CON_IDX_TENPO_TENPOCD, xIdx)) %>" <% cwStr(cfCompareToSelected(aplngTenpoCd, apUsableTenpo.RecordTbl(P_CON_IDX_TENPO_TENPOCD, xIdx))) %>>
                （<% cwStr(apUsableTenpo.RecordTbl(P_CON_IDX_TENPO_TENPOCD, xIdx)) %>）<% cwStr(apUsableTenpo.RecordTbl(P_CON_IDX_TENPO_TENPONAME, xIdx)) %>
            </option>
        <%
        Next
        %>
        </select>
<%
End Sub

Function afGetUsableTenpo_CopyWith()
'************************************************************************
'*  関数名      : afGetUsableTenpo_CopyWith()
'*  機能概要    : 選択可能な店舗の一覧を取得（コピー元選択の場合）
'*  引数        : 無し
'*  戻り値      : 正常：TRUE／エラー：FALSE
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    afGetUsableTenpo_CopyWith = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT M_店舗.[企業CD] "
    xSql = xSql & "      ,M_店舗.[店舗CD] "
    xSql = xSql & "      ,M_店舗.[店舗名称] "
    xSql = xSql & "      ,M_店舗.[店舗ｶﾅ名称] "
    xSql = xSql & "  FROM [M_店舗] WITH(NOLOCK) "
    xSql = xSql & "  INNER JOIN [M_店舗詳細] WITH(NOLOCK) "
    xSql = xSql & "  ON  M_店舗.企業CD = M_店舗詳細.企業CD "
    xSql = xSql & "  AND M_店舗.店舗CD = M_店舗詳細.店舗CD "
    xSql = xSql & "  INNER JOIN M_企業修正 WITH(NOLOCK) "
    xSql = xSql & "  ON  M_店舗.企業CD = M_企業修正.企業CD "
    xSql = xSql & "  WHERE M_店舗.企業CD = ?"
	xSql = xSql & "  AND (CASE WHEN M_店舗詳細.ASPITﾃﾞｰﾀ終了日付 <> '9999/99/99' "
	xSql = xSql & "           THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.ASPITﾃﾞｰﾀ終了日付),111) "
	xSql = xSql & "           ELSE '9999/99/99' "
	xSql = xSql & "       END) > ? "
    xSql = xSql & "  AND EXISTS (  "
    xSql = xSql & "    SELECT  * "
    xSql = xSql & "    FROM M_売上ﾃﾞｰﾀ取込管理_付加情報 TBL_付加 WITH(NOLOCK) "
    xSql = xSql & "    WHERE TBL_付加.企業CD = M_店舗.企業CD "
    xSql = xSql & "      AND TBL_付加.店舗CD = M_店舗.店舗CD "
    xSql = xSql & "      AND TBL_付加.POS種別 = ? "
    xSql = xSql & "  ) "

    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)                      '企業CD, numeric(8, 0)
    Call xParameterList.AddVarchar(Left(apstrWorkCreateDate, 10), 10)       '当日, varchar(10, 0)
    Call xParameterList.AddNumeric(aplngPosType, 2, 0)                      'POS種別, numeric(2, 0)
    
    Set apUsableTenpo = cfSelectArrayData(xSql, xParameterList, "afGetUsableTenpo_CopyWith(default_vbsfunction.asp)")
    apUsableTenpoCount = apUsableTenpo.RecordCnt
    Select Case apUsableTenpo.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apUsableTenpo.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetUsableTenpo_CopyWith = True

End Function

Sub asCreateHtml_UsableTenpo_CopyWith(vstrDisabled)
'************************************************************************
'*  関数名      : asCreateHtml_UsableTenpo()
'*  機能概要    : コピー元店舗SELECT描画
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xIdx
    Call csOutputLogDebug("asCreateHtml_UsableTenpo_CopyWith(default_vbsfunction.asp)", "コピー元店舗セレクトＢＯＸ描画", agblnDebugMode)
%>
        <select id="idUsableTenpoCopyWith" class="sel_100per" <% cwStr(vstrDisabled) %> >
        <%
        For xIdx = 0 To apUsableTenpoCount - 1
        %>
            <option value="<% cwStr(apUsableTenpo.RecordTbl(P_CON_IDX_TENPO_TENPOCD, xIdx)) %>" <% cwStr(cfCompareToSelected(aplngTenpoCd, apUsableTenpo.RecordTbl(P_CON_IDX_TENPO_TENPOCD, xIdx))) %>>
                （<% cwStr(apUsableTenpo.RecordTbl(P_CON_IDX_TENPO_TENPOCD, xIdx)) %>）<% cwStr(apUsableTenpo.RecordTbl(P_CON_IDX_TENPO_TENPONAME, xIdx)) %>
            </option>
        <%
        Next
        %>
        </select>
<%
End Sub


Function afGetUsableMaker()
'************************************************************************
'*  関数名      : afGetUsableMaker()
'*  機能概要    : 選択可能なPOSﾒｰｶｰの一覧を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    afGetUsableMaker = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT [ﾒｰｶｰCD] "
    xSql = xSql & "      ,[ﾒｰｶｰ名称] "
    xSql = xSql & "  FROM [MNT_売上ﾃﾞｰﾀ取込POSﾒｰｶｰ] WITH(NOLOCK) "
    xSql = xSql & "  ORDER BY "
    xSql = xSql & "    ﾒｰｶｰCD ASC "
    
    Set apUsableMaker = cfSelectArrayData(xSql, xParameterList, "afGetUsableMaker(default_vbsfunction.asp)")

    Select Case apUsableMaker.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apUsableMaker.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetUsableMaker = True

End Function

Sub asCreateHtml_UsableMaker(byVal vstrSelectBoxId)
'************************************************************************
'*  関数名      : asCreateHtml_UsableMaker()
'*  機能概要    : 使用可能メーカーSELECTBOX作成
'*  引数        : byVal vstrSelectBoxId：作成するセレクトボックスのID（未指定""なら「idUsableMaker」）
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xIdx
    Dim xstrSelectBoxId

    If vstrSelectBoxId = "" Then
        xstrSelectBoxId = "idUsableMaker"
    Else 
        xstrSelectBoxId = vstrSelectBoxId
    End If
    Call csOutputLogDebug("asCreateHtml_UsableMaker(default_vbsfunction.asp)", "使用可能メーカーSELECTBOX作成", agblnDebugMode)
%>
        <select id="<% cwStr(xstrSelectBoxId) %>" class="sel_100per">
            <option value="0"></option>
        <%
        For xIdx = 0 To apUsableMaker.RecordCnt - 1
            Call csOutputLogDebug("asCreateHtml_New(default_vbsfunction.asp)", "xIdx = " & xIdx, agblnDebugMode)
        %>
            <option value="<% cwStr(apUsableMaker.RecordTbl(P_CON_IDX_MAKER_MAKERCD, xIdx)) %>" <% cwStr(cfCompareToSelected(aplngMakerCd, apUsableMaker.RecordTbl(P_CON_IDX_MAKER_MAKERCD, xIdx))) %>>
                （<% cwStr(apUsableMaker.RecordTbl(P_CON_IDX_MAKER_MAKERCD, xIdx)) %>）<% cwStr(apUsableMaker.RecordTbl(P_CON_IDX_MAKER_MAKERNAME, xIdx)) %>
            </option>
        <%
        Next
        %>
        </select>
<%
End Sub

Function afGetUsableFormat()
'************************************************************************
'*  関数名      : afGetUsableFormat()
'*  機能概要    : 選択可能なフォーマット（POS種別）の一覧を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    afGetUsableFormat = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT [POS種別] "
    xSql = xSql & "      ,[ﾌｫｰﾏｯﾄ名称] "
    xSql = xSql & "      ,[ﾏｯﾋﾟﾝｸﾞ資料保存ﾊﾟｽ] "
    xSql = xSql & "  FROM [MNT_売上ﾃﾞｰﾀ取込ﾌｫｰﾏｯﾄ] WITH(NOLOCK) "
    xSql = xSql & "  ORDER BY "
    xSql = xSql & "    POS種別 ASC "
    
    Set apUsableFormat = cfSelectArrayData(xSql, xParameterList, "afGetUsableFormat(default_vbsfunction.asp)")

    Select Case apUsableFormat.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apUsableFormat.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetUsableFormat = True

End Function

Function afGetUsableFormatWithMaker(byVal vstrMakerMulti)
'************************************************************************
'*  関数名      : afGetUsableFormatWithMaker()
'*  機能概要    : 選択可能なフォーマット（POS種別）の一覧を取得（メーカー複数指定）
'*  引数        : byVal vstrMakerMulti:メーカーの配列（文字列）
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xSqlAdd
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    afGetUsableFormatWithMaker = False
    Call csOutputLogDebug("asCreateHtml_UsableMaker(default_vbsfunction.asp)", "フォーマット再作成：指定ﾒｰｶｰCD：" & vstrMakerMulti, agblnDebugMode)
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT TBL_ﾌｫｰﾏｯﾄ.[POS種別] "
    xSql = xSql & "      ,TBL_ﾌｫｰﾏｯﾄ.[ﾌｫｰﾏｯﾄ名称] "
    xSql = xSql & "      ,TBL_ﾌｫｰﾏｯﾄ.[ﾏｯﾋﾟﾝｸﾞ資料保存ﾊﾟｽ] "
    xSql = xSql & "  FROM [MNT_売上ﾃﾞｰﾀ取込ﾌｫｰﾏｯﾄ] TBL_ﾌｫｰﾏｯﾄ WITH(NOLOCK) "
    xSql = xSql & "  INNER JOIN [MNT_売上ﾃﾞｰﾀ取込ﾒｰｶｰﾌｫｰﾏｯﾄ相関] TBL_相関 WITH(NOLOCK) "
    xSql = xSql & "    ON  TBL_ﾌｫｰﾏｯﾄ.POS種別 = TBL_相関.POS種別 "

    If vstrMakerMulti <> "" Then
        Dim xlngMakerCdSolo
        Dim xArray
        xArray = Split(vstrMakerMulti, ",")
        xSqlAdd = xSqlAdd & " WHERE TBL_相関.ﾒｰｶｰCD IN ("
        For xIdx = 0 To UBound(xArray)
            xlngMakerCdSolo = cLng(Trim(xArray(xIdx)))
            If xlngMakerCdSolo = 0 Then
                '「0（指定なし）」がある場合は全検索
                xSqlAdd = ""
                Exit For
            End If
            If xIdx > 0 Then
                xSqlAdd = xSqlAdd & ", ?"
            Else
                xSqlAdd = xSqlAdd & "?"
            End If
            Call xParameterList.AddNumeric(xlngMakerCdSolo, 2, 0)           'ﾒｰｶｰCD, numeric(2, 0)
        Next
        If xSqlAdd <> "" Then
            xSqlAdd = xSqlAdd & ")"
        End If
    End If
    xSql = xSql & xSqlAdd

    xSql = xSql & "  GROUP BY "
    xSql = xSql & "      TBL_ﾌｫｰﾏｯﾄ.POS種別 "
    xSql = xSql & "    , TBL_ﾌｫｰﾏｯﾄ.ﾌｫｰﾏｯﾄ名称 "
    xSql = xSql & "    , TBL_ﾌｫｰﾏｯﾄ.ﾏｯﾋﾟﾝｸﾞ資料保存ﾊﾟｽ "
    xSql = xSql & "  ORDER BY "
    xSql = xSql & "    TBL_ﾌｫｰﾏｯﾄ.POS種別 ASC "
    
    Set apUsableFormat = cfSelectArrayData(xSql, xParameterList, "afGetUsableFormatWithMaker(default_vbsfunction.asp)")

    Select Case apUsableFormat.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apUsableFormat.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetUsableFormatWithMaker = True

End Function

Sub asCreateHtml_UsableFormat(byVal vlngFormatMulti, byVal vlngNoSelectNameOnOff, byVal vstrSelectBoxID)
'************************************************************************
'*  関数名      : asCreateHtml_UsableFormat()
'*  機能概要    : 選択可能な経路を取得
'*  引数        : ByVal vlngFormatMulti（0:シングル、1：マルチ）
'*              : ByVal vlngNoSelectNameOnOff（0:空白、1：選択無し）
'*              : ByVal vstrSelectBoxID（作成するSELECTBOXのID指定）
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xIdx

    If vstrSelectBoxID = "" Then
        vstrSelectBoxID = "idselFormat"
    End If
    Call csOutputLogDebug("asCreateHtml_UsableFormat(default_vbsfunction.asp)", "使用可能フォーマットSELECTBOX作成", agblnDebugMode)
%>
        <select id="<% cwStr(vstrSelectBoxID) %>" class="sel_100per" <% cwStr(cfIIf(vlngFormatMulti = 1, "multiple", "")) %>>
            <option value="-1" selected><% cwStr(cfIIf(vlngNoSelectNameOnOff = 1, "選択無し", "")) %></option>
            <% For xIdx = 0 To apUsableFormat.RecordCnt - 1 %>
                <option value="<% cwStr(apUsableFormat.RecordTbl(P_CON_IDX_FORMAT_POSTYPE, xIdx)) %>"><% cwStr(apUsableFormat.RecordTbl(P_CON_IDX_FORMAT_FORMATNAME, xIdx)) %></option>
            <% Next %>
        </select>
<%
End Sub
%>

<%
Function afGetUsableKeiro()
'************************************************************************
'*  関数名      : afGetUsableKeiro()
'*  機能概要    : 選択可能な経路を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    afGetUsableKeiro = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT TBL_経路.[経路CD] "
    xSql = xSql & "      ,TBL_経路.[経路名称] "
    xSql = xSql & "      ,TBL_経路.[PUTGET種類] "
    xSql = xSql & "      ,TBL_経路.[通信種類] "
    xSql = xSql & "      ,TBL_経路.[設定単位] "
    xSql = xSql & "      ,TBL_経路.[接続先IPｱﾄﾞﾚｽ] "
    xSql = xSql & "      ,TBL_経路.[接続IDﾊﾟｽ変更可ﾌﾗｸﾞ] "
    xSql = xSql & "      ,TBL_経路.[接続ﾕｰｻﾞID] "
    xSql = xSql & "      ,TBL_経路.[接続ﾊﾟｽﾜｰﾄﾞ] "
    xSql = xSql & "      ,TBL_経路.[対象ｻｰﾊﾞﾌｫﾙﾀﾞ変更可ﾌﾗｸﾞ] "
    xSql = xSql & "      ,TBL_経路.[対象ｻｰﾊﾞﾌｫﾙﾀﾞ] "
    xSql = xSql & "      ,TBL_経路.[ﾌｫﾙﾀﾞ企業CD置換] "
    xSql = xSql & "      ,TBL_経路.[ﾌｫﾙﾀﾞ店舗CD置換] "
    xSql = xSql & "      ,TBL_経路.[転送ﾓｰﾄﾞ] "
    xSql = xSql & "      ,TBL_経路.[対象ﾌｧｲﾙ名] "
    xSql = xSql & "      ,TBL_経路.[保存ﾌｧｲﾙ名] "
    xSql = xSql & "      ,TBL_経路.[起動区分] "
    xSql = xSql & "      ,TBL_経路.[方向] "
    xSql = xSql & "      ,TBL_経路.[ﾊﾞｯｸｱｯﾌﾟ処理区分] "
    xSql = xSql & "      ,TBL_経路.[ﾁｪｯｸﾌｧｲﾙ拡張子] "
    xSql = xSql & "      ,TBL_経路.[取得ﾌｧｲﾙ拡張子] "
    xSql = xSql & "      ,TBL_経路.[備考] "
    xSql = xSql & "  FROM [MNT_売上ﾃﾞｰﾀ取込集信経路] TBL_経路 WITH(NOLOCK) "
    xSql = xSql & "    INNER JOIN ( " & afGetSqlKeiroSoukanWithKigyo(xParameterList)
    xSql = xSql & "    ) TBL_相関  "
    xSql = xSql & "    ON TBL_経路.経路CD = TBL_相関.経路CD "
    xSql = xSql & "  WHERE "
    xSql = xSql & "    TBL_相関.POS種別 = ? "
    Call xParameterList.AddNumeric(aplngPosType, 2, 0)      'POS種別, numeric(2, 0)
    
    Set apUsableKeiro = cfSelectArrayData(xSql, xParameterList, "afGetUsableKeiro(default_vbsfunction.asp)")

    Select Case apUsableKeiro.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apUsableKeiro.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetUsableKeiro = True


End Function

Function afGetSqlKeiroSoukanWithKigyo(byRef rParameterList)
'************************************************************************
'*  関数名      : afGetSqlKeiroSoukanWithKigyo()
'*  機能概要    : 企業CDを考慮した、使用可能経路相関のSQL
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    xSql = ""

    xSql = xSql & "SELECT "
    xSql = xSql & "  *  "
    xSql = xSql & "FROM "
    xSql = xSql & "  MNT_売上ﾃﾞｰﾀ取込POS種別経路相関 WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "  POS種別 = ? "
    Call rParameterList.AddNumeric(aplngPosType, 2, 0)      'POS種別, numeric(2, 0)
    xSql = xSql & "  AND 企業CD IN (  "
    xSql = xSql & "    SELECT "
    xSql = xSql & "      TOP 1 企業CD  "
    xSql = xSql & "    FROM "
    xSql = xSql & "      MNT_売上ﾃﾞｰﾀ取込POS種別経路相関 TBL_MYKIGYO WITH(NOLOCK) "
    xSql = xSql & "    WHERE "
    xSql = xSql & "      TBL_MYKIGYO.POS種別 = ? "
    Call rParameterList.AddNumeric(aplngPosType, 2, 0)      'POS種別, numeric(2, 0)
    xSql = xSql & "      AND TBL_MYKIGYO.企業CD IN (0, ?) "
    Call rParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD , numeric(8, 0)
    xSql = xSql & "    ORDER BY "
    xSql = xSql & "      企業CD DESC "
    xSql = xSql & "  )  "

    afGetSqlKeiroSoukanWithKigyo = xSql

End Function

Function afGetUsableKeiro_PosTypeFree()
'************************************************************************
'*  関数名      : afGetUsableKeiro_PosTypeFree()
'*  機能概要    : 選択可能な経路を取得（POS種別絞込みなし版：検索用）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    afGetUsableKeiro_PosTypeFree = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT TBL_経路.[経路CD] "
    xSql = xSql & "      ,TBL_経路.[経路名称] "
    xSql = xSql & "      ,TBL_経路.[PUTGET種類] "
    xSql = xSql & "      ,TBL_経路.[通信種類] "
    xSql = xSql & "      ,TBL_経路.[設定単位] "
    xSql = xSql & "      ,TBL_経路.[接続先IPｱﾄﾞﾚｽ] "
    xSql = xSql & "      ,TBL_経路.[接続IDﾊﾟｽ変更可ﾌﾗｸﾞ] "
    xSql = xSql & "      ,TBL_経路.[接続ﾕｰｻﾞID] "
    xSql = xSql & "      ,TBL_経路.[接続ﾊﾟｽﾜｰﾄﾞ] "
    xSql = xSql & "      ,TBL_経路.[対象ｻｰﾊﾞﾌｫﾙﾀﾞ変更可ﾌﾗｸﾞ] "
    xSql = xSql & "      ,TBL_経路.[対象ｻｰﾊﾞﾌｫﾙﾀﾞ] "
    xSql = xSql & "      ,TBL_経路.[ﾌｫﾙﾀﾞ企業CD置換] "
    xSql = xSql & "      ,TBL_経路.[ﾌｫﾙﾀﾞ店舗CD置換] "
    xSql = xSql & "      ,TBL_経路.[転送ﾓｰﾄﾞ] "
    xSql = xSql & "      ,TBL_経路.[対象ﾌｧｲﾙ名] "
    xSql = xSql & "      ,TBL_経路.[保存ﾌｧｲﾙ名] "
    xSql = xSql & "      ,TBL_経路.[起動区分] "
    xSql = xSql & "      ,TBL_経路.[方向] "
    xSql = xSql & "      ,TBL_経路.[ﾊﾞｯｸｱｯﾌﾟ処理区分] "
    xSql = xSql & "      ,TBL_経路.[ﾁｪｯｸﾌｧｲﾙ拡張子] "
    xSql = xSql & "      ,TBL_経路.[取得ﾌｧｲﾙ拡張子] "
    xSql = xSql & "      ,TBL_経路.[備考] "
    xSql = xSql & "  FROM [MNT_売上ﾃﾞｰﾀ取込集信経路] TBL_経路 WITH(NOLOCK) "
    
    Set apUsableKeiro = cfSelectArrayData(xSql, xParameterList, "afGetUsableKeiro_PosTypeFree(default_vbsfunction.asp)")

    Select Case apUsableKeiro.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apUsableKeiro.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetUsableKeiro_PosTypeFree = True

End Function

Function afGetUsablePosName()
'************************************************************************
'*  関数名      : afGetUsablePosName()
'*  機能概要    : 選択可能な機種名の一覧を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    afGetUsablePosName = False
    
    Set xParameterList = New ParameterList
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT [ﾒｰｶｰCD] "
    xSql = xSql & "      ,[POS機種名] "
    xSql = xSql & "      ,[表示順] "
    xSql = xSql & "  FROM [M_売上ﾃﾞｰﾀ取込機種] WITH(NOLOCK)  "
    xSql = xSql & "  ORDER BY "
    xSql = xSql & "    ﾒｰｶｰCD ASC, 表示順 ASC, POS機種名 ASC "
    
    Set apUsablePosName = cfSelectArrayData(xSql, xParameterList, "afGetUsablePosName(default_vbsfunction.asp)")
    Select Case apUsablePosName.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apUsablePosName.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetUsablePosName = True

End Function

Function afGetUsablePosName_WithMaker(ByVal vMakerCd)
'************************************************************************
'*  関数名      : afGetUsablePosName_Maker()
'*  機能概要    : 選択可能な機種名の一覧を取得（メーカー指定）
'*  引数        : byVal vMakerCd メーカーCD
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    afGetUsablePosName_WithMaker = False
    
    Set xParameterList = New ParameterList
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT [ﾒｰｶｰCD] "
    xSql = xSql & "      ,[POS機種名] "
    xSql = xSql & "      ,[表示順] "
    xSql = xSql & "  FROM [M_売上ﾃﾞｰﾀ取込機種] WITH(NOLOCK)  "
    xSql = xSql & "  WHERE [ﾒｰｶｰCD] = ? "
    Call xParameterList.AddNumeric(vMakerCd, 2, 0)      'メーカーCD, numeric(2, 0)
    xSql = xSql & "  ORDER BY "
    xSql = xSql & "    ﾒｰｶｰCD ASC, 表示順 ASC, POS機種名 ASC "
    
    Set apUsablePosName = cfSelectArrayData(xSql, xParameterList, "afGetUsablePosName_WithMaker(default_vbsfunction.asp)")
    Select Case apUsablePosName.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apUsablePosName.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetUsablePosName_WithMaker = True

End Function

Sub asCreateHtml_UsablePosName(byVal vstrDisabled, byVal vstrPosName)
'************************************************************************
'*  関数名      : asCreateHtml_UsablePosName()
'*  機能概要    : 選択可能なPOS種別を取得
'*  引数        : vstrDisabled：非活性文字列（disabledか""）
'*              : vstrPosName ：選択済みPOSの名前
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xIdx
%>
        <select id="idUsablePosName" class="sel_100per" <% cwStr(vstrDisabled) %>>
            <option value=""></option>
            <%
            If aplngTenpoCd <> 0 Then
                For xIdx = 0 To apUsablePosName.RecordCnt - 1
            %>
                <option value="<% cwStr(apUsablePosName.RecordTbl(P_CON_IDX_POSNAME_NAME, xIdx)) %>" <% cwStr(cfCompareToSelected(vstrPosName, apUsablePosName.RecordTbl(P_CON_IDX_POSNAME_NAME, xIdx))) %>>
                    <% cwStr(apUsablePosName.RecordTbl(P_CON_IDX_POSNAME_NAME, xIdx)) %>
                </option>
            <%
                Next
            End If
            %>
        </select>

<%
End Sub

Function afGetUsablePosNameByMaker()
'************************************************************************
'*  関数名      : afGetUsablePosNameByMaker()
'*  機能概要    : メーカー単位で機種名の一覧を取得（使用数も取得）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    afGetUsablePosNameByMaker = False
    
    Set xParameterList = New ParameterList
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  TBL_機種.[ﾒｰｶｰCD] "
    xSql = xSql & "  , TBL_機種.[POS機種名] "
    xSql = xSql & "  , TBL_機種.[表示順]  "
    xSql = xSql & "  , ISNULL(TBL_カウント.機種使用数, 0) AS 機種使用数 "
    xSql = xSql & "FROM [M_売上ﾃﾞｰﾀ取込機種] TBL_機種 WITH (NOLOCK)  "
    xSql = xSql & "  LEFT JOIN (  "
    xSql = xSql & "    SELECT "
    xSql = xSql & "      ﾒｰｶｰCD "
    xSql = xSql & "      , POS機種名 "
    xSql = xSql & "      , COUNT(*) AS 機種使用数  "
    xSql = xSql & "    FROM M_売上ﾃﾞｰﾀ取込管理_付加情報 WITH(NOLOCK) "
    xSql = xSql & "    WHERE "
    xSql = xSql & "      POS機種名 <> ''  "
    xSql = xSql & "      AND (集信終了日 = '' OR 集信終了日 < ?)  "
    xSql = xSql & "    GROUP BY "
    xSql = xSql & "      ﾒｰｶｰCD "
    xSql = xSql & "      , POS機種名 "
    xSql = xSql & "  ) TBL_カウント  "
    xSql = xSql & "    ON TBL_カウント.ﾒｰｶｰCD = TBL_機種.ﾒｰｶｰCD  "
    xSql = xSql & "    AND TBL_カウント.POS機種名 = TBL_機種.POS機種名  "
    xSql = xSql & " WHERE TBL_機種.[ﾒｰｶｰCD] = ? "
    xSql = xSql & "ORDER BY "
    xSql = xSql & "  TBL_機種.ﾒｰｶｰCD ASC "
    xSql = xSql & "  , TBL_機種.表示順 ASC "
    xSql = xSql & "  , TBL_機種.POS機種名 ASC "

    Call xParameterList.AddVarchar(Left(apstrWorkCreateDate, 10), 10)       '当日, varchar(10, 0)
    Call xParameterList.AddNumeric(aplngMakerCd, 2, 0)                      'ﾒｰｶｰCD,  numeric(2, 0)
    
    Set apUsablePosName = cfSelectArrayData(xSql, xParameterList, "afGetUsablePosNameByMaker(default_vbsfunction.asp)")
    Select Case apUsablePosName.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apUsablePosName.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetUsablePosNameByMaker = True

End Function

Function afGetSelectedKigyo()
'************************************************************************
'*  関数名      : afGetSelectedKigyo()
'*  機能概要    : 選択した企業の情報を取得
'*  引数        : 無し
'*  戻り値      : 正常：TRUE／エラー：FALSE
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    afGetSelectedKigyo = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT [企業CD] "
    xSql = xSql & "      ,[企業名称] "
    xSql = xSql & "      ,[企業略称] "
    xSql = xSql & "      ,[企業ｶﾅ名称] "
    xSql = xSql & "FROM   [M_企業] WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "       [企業CD] = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)                      '企業CD,  numeric(8, 0)

    Set apSelectedKigyo = cfSelectArrayData(xSql, xParameterList, "afGetSelectedKigyo(default_vbsfunction.asp)")

    Select Case apSelectedKigyo.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apSelectedKigyo.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetSelectedKigyo = True

End Function

Function afGetSelectedTenpo()
'************************************************************************
'*  関数名      : afGetSelectedTenpo()
'*  機能概要    : 選択した店舗の情報を取得
'*  引数        : 無し
'*  戻り値      : 正常：TRUE／エラー：FALSE
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    afGetSelectedTenpo = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT [企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[店舗名称] "
    xSql = xSql & "      ,[店舗ｶﾅ名称] "
    xSql = xSql & "  FROM [M_店舗] WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "      [企業CD] = ? "
    xSql = xSql & "  AND [店舗CD] = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)                      '企業CD,  numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)                      '店舗CD,  numeric(4, 0)

    Set apSelectedTenpo = cfSelectArrayData(xSql, xParameterList, "afGetSelectedTenpo(default_vbsfunction.asp)")

    Select Case apSelectedTenpo.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apSelectedTenpo.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetSelectedTenpo = True

End Function


Function afGetSelectedMaker()
'************************************************************************
'*  関数名      : afGetSelectedMaker()
'*  機能概要    : 選択したメーカーの情報を取得
'*  引数        : 無し
'*  戻り値      : 正常：TRUE／エラー：FALSE
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    afGetSelectedMaker = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT [ﾒｰｶｰCD] "
    xSql = xSql & "      ,[ﾒｰｶｰ名称] "
    xSql = xSql & "  FROM [MNT_売上ﾃﾞｰﾀ取込POSﾒｰｶｰ] WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "      [ﾒｰｶｰCD] = ? "
    Call xParameterList.AddNumeric(aplngMakerCd, 2, 0)                      'ﾒｰｶｰCD,  numeric(2, 0)

    Set apSelectedMaker = cfSelectArrayData(xSql, xParameterList, "afGetSelectedMaker(default_vbsfunction.asp)")

    Select Case apSelectedMaker.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apSelectedMaker.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetSelectedMaker = True

End Function


Function afGetSelectedFormat()
'************************************************************************
'*  関数名      : afGetSelectedFormat()
'*  機能概要    : 選択したフォーマット（POS種別）の情報を取得
'*  引数        : 無し
'*  戻り値      : 正常：TRUE／エラー：FALSE
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    afGetSelectedFormat = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT [POS種別] "
    xSql = xSql & "      ,[ﾌｫｰﾏｯﾄ名称] "
    xSql = xSql & "  FROM [MNT_売上ﾃﾞｰﾀ取込ﾌｫｰﾏｯﾄ] WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "      [POS種別] = ? "
    Call xParameterList.AddNumeric(aplngPosType, 2, 0)                      'POS種別,  numeric(2, 0)

    Set apSelectedFormat = cfSelectArrayData(xSql, xParameterList, "afGetSelectedFormat(default_vbsfunction.asp)")

    Select Case apSelectedFormat.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apSelectedFormat.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetSelectedFormat = True

End Function

Function afGetSelectedKeiro_KeiroOnly()
'************************************************************************
'*  関数名      : afGetSelectedKeiro_KeiroOnly()
'*  機能概要    : 選択した経路の情報を取得（相関との連結なし、名称の取得）
'*  引数        : 無し
'*  戻り値      : 正常：TRUE／エラー：FALSE
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    afGetSelectedKeiro_KeiroOnly = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT TBL_経路.[経路CD] "
    xSql = xSql & "      ,TBL_経路.[経路名称] "
    xSql = xSql & "  FROM [MNT_売上ﾃﾞｰﾀ取込集信経路] TBL_経路 WITH(NOLOCK) "
    xSql = xSql & "  WHERE "
    xSql = xSql & "    TBL_経路.経路CD = ? "
    Call xParameterList.AddNumeric(aplngKeiroCd, 3, 0)      '経路CD, numeric(3, 0)

    Set apSelectedKeiro = cfSelectArrayData(xSql, xParameterList, "afGetSelectedKeiro_KeiroOnly(default_vbsfunction.asp)")

    Select Case apSelectedKeiro.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apSelectedKeiro.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetSelectedKeiro_KeiroOnly = True

End Function


Function afGetSelectedKeiro()
'************************************************************************
'*  関数名      : afGetSelectedKeiro()
'*  機能概要    : 選択した経路の情報を取得
'*  引数        : 無し
'*  戻り値      : 正常：TRUE／エラー：FALSE
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.5.11  No.16_099 売上速報対応（ASPIT標準）(s-597) by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    afGetSelectedKeiro = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT TOP 1 TBL_経路.[経路CD] "
    xSql = xSql & "      ,TBL_経路.[経路名称] "
    xSql = xSql & "      ,TBL_経路.[PUTGET種類] "
    xSql = xSql & "      ,TBL_経路.[通信種類] "
    xSql = xSql & "      ,TBL_経路.[設定単位] "
    xSql = xSql & "      ,TBL_経路.[接続先IPｱﾄﾞﾚｽ] "
    xSql = xSql & "      ,TBL_経路.[接続IDﾊﾟｽ変更可ﾌﾗｸﾞ] "
    xSql = xSql & "      ,CASE WHEN TBL_経路.PUTGET種類 = " & P_CON_PUTGETTYPE_GET & " AND "
    xSql = xSql & "                 TBL_経路.通信種類   = " & P_CON_TSUSHIN_FTP & " AND "
    xSql = xSql & "                 TBL_経路.設定単位   = " & P_CON_CONFIG_BY_KIGYO
    xSql = xSql & "                 THEN ISNULL(TBL_FTP企業.FTP_ﾕｰｻﾞID, ISNULL(TBL_FTP企業保留.FTP_ﾕｰｻﾞID, TBL_経路.接続ﾕｰｻﾞID)) "
    xSql = xSql & "            ELSE TBL_経路.[接続ﾕｰｻﾞID] END AS [接続ﾕｰｻﾞID] "
    xSql = xSql & "      ,CASE WHEN TBL_経路.PUTGET種類 = " & P_CON_PUTGETTYPE_GET & " AND "
    xSql = xSql & "                 TBL_経路.通信種類   = " & P_CON_TSUSHIN_FTP & " AND "
    xSql = xSql & "                 TBL_経路.設定単位   = " & P_CON_CONFIG_BY_KIGYO
    xSql = xSql & "                 THEN ISNULL(TBL_FTP企業.FTP_ﾊﾟｽﾜｰﾄﾞ, ISNULL(TBL_FTP企業保留.FTP_ﾊﾟｽﾜｰﾄﾞ, TBL_経路.接続ﾊﾟｽﾜｰﾄﾞ)) "
    xSql = xSql & "            ELSE TBL_経路.[接続ﾊﾟｽﾜｰﾄﾞ] END AS [接続ﾊﾟｽﾜｰﾄﾞ] "
    xSql = xSql & "      ,TBL_経路.[対象ｻｰﾊﾞﾌｫﾙﾀﾞ変更可ﾌﾗｸﾞ] "
    xSql = xSql & "      ,CASE WHEN TBL_経路.PUTGET種類 = " & P_CON_PUTGETTYPE_GET & " AND "
    xSql = xSql & "                 TBL_経路.通信種類   = " & P_CON_TSUSHIN_FTP & " AND "
    xSql = xSql & "                 TBL_経路.設定単位   = " & P_CON_CONFIG_BY_KIGYO
    xSql = xSql & "                 THEN ISNULL(TBL_FTP企業.FTP_ﾌｫﾙﾀﾞﾊﾟｽ, ISNULL(TBL_FTP企業保留.FTP_ﾌｫﾙﾀﾞﾊﾟｽ, TBL_経路.対象ｻｰﾊﾞﾌｫﾙﾀﾞ)) "
    xSql = xSql & "            ELSE TBL_経路.[対象ｻｰﾊﾞﾌｫﾙﾀﾞ] END AS [対象ｻｰﾊﾞﾌｫﾙﾀﾞ] "
    xSql = xSql & "      ,TBL_経路.[ﾌｫﾙﾀﾞ企業CD置換] "
    xSql = xSql & "      ,TBL_経路.[ﾌｫﾙﾀﾞ店舗CD置換] "
    xSql = xSql & "      ,TBL_経路.[ﾛｰｶﾙﾌｫﾙﾀﾞ] "
    xSql = xSql & "      ,TBL_経路.[ﾛｰｶﾙﾌｫﾙﾀﾞ企業CD置換] "
    xSql = xSql & "      ,TBL_経路.[ﾛｰｶﾙﾌｫﾙﾀﾞ店舗CD置換] "
    xSql = xSql & "      ,TBL_経路.[転送ﾓｰﾄﾞ] "
    xSql = xSql & "      ,TBL_経路.[対象ﾌｧｲﾙ名] "
    xSql = xSql & "      ,TBL_経路.[保存ﾌｧｲﾙ名] "
    xSql = xSql & "      ,TBL_経路.[起動区分] "
    xSql = xSql & "      ,TBL_経路.[方向] "
    xSql = xSql & "      ,TBL_経路.[ﾊﾞｯｸｱｯﾌﾟ処理区分] "
    xSql = xSql & "      ,TBL_経路.[ﾁｪｯｸﾌｧｲﾙ拡張子] "
    xSql = xSql & "      ,TBL_経路.[取得ﾌｧｲﾙ拡張子] "
    xSql = xSql & "      ,TBL_経路.[備考] "
    xSql = xSql & "      ,TBL_相関.[POS種別] "
    xSql = xSql & "      ,ISNULL(TBL_相関.[経路CD], 0) AS 相関_経路CD "
    xSql = xSql & "      ,ISNULL(TBL_相関.[基本ﾌｫﾙﾀﾞﾊﾟｽ], '') AS 相関_基本ﾌｫﾙﾀﾞﾊﾟｽ"
    xSql = xSql & "      ,ISNULL(TBL_相関.[基本ﾌｫﾙﾀﾞ作成企業CD置換], 0) AS 相関_基本ﾌｫﾙﾀﾞ作成企業CD置換 "
    xSql = xSql & "      ,ISNULL(TBL_相関.[基本ﾌｫﾙﾀﾞ作成店舗CD置換], 0) AS 相関_基本ﾌｫﾙﾀﾞ作成店舗CD置換 "
    xSql = xSql & "      ,ISNULL(TBL_相関.[基本ﾌｫﾙﾀﾞ権限設定], 0) AS 相関_基本ﾌｫﾙﾀﾞ権限設定 "
    xSql = xSql & "      ,ISNULL(TBL_相関.[個別ﾌｫﾙﾀﾞﾊﾟｽ], '') AS 相関_個別ﾌｫﾙﾀﾞﾊﾟｽ "
    xSql = xSql & "      ,ISNULL(TBL_相関.[個別ﾌｫﾙﾀﾞ作成企業CD置換], 0) AS 相関_個別ﾌｫﾙﾀﾞ作成企業CD置換 "
    xSql = xSql & "      ,ISNULL(TBL_相関.[個別ﾌｫﾙﾀﾞ作成店舗CD置換], 0) AS 相関_個別ﾌｫﾙﾀﾞ作成企業CD置換 "
    xSql = xSql & "      ,ISNULL(TBL_相関.[個別ﾌｫﾙﾀﾞ権限設定], 0) AS 相関_個別ﾌｫﾙﾀﾞ権限設定 "
    xSql = xSql & "      ,ISNULL(TBL_相関.[速報ﾌｫﾙﾀﾞﾊﾟｽ], '') AS 相関_速報ﾌｫﾙﾀﾞﾊﾟｽ "
    xSql = xSql & "      ,ISNULL(TBL_相関.[速報ﾌｫﾙﾀﾞ作成企業CD置換], 0) AS 相関_速報ﾌｫﾙﾀﾞ作成企業CD置換 "
    xSql = xSql & "      ,ISNULL(TBL_相関.[速報ﾌｫﾙﾀﾞ作成店舗CD置換], 0) AS 相関_速報ﾌｫﾙﾀﾞ作成企業CD置換 "
    xSql = xSql & "      ,ISNULL(TBL_相関.[速報ﾌｫﾙﾀﾞ権限設定], 0) AS 相関_速報ﾌｫﾙﾀﾞ権限設定 "
    xSql = xSql & "  FROM [MNT_売上ﾃﾞｰﾀ取込集信経路] TBL_経路 WITH(NOLOCK) "
    xSql = xSql & "  LEFT JOIN [MNT_売上ﾃﾞｰﾀ取込POS種別経路相関] TBL_相関 WITH(NOLOCK) "
    xSql = xSql & "    ON  TBL_経路.経路CD  = TBL_相関.経路CD "
    xSql = xSql & "    AND TBL_相関.POS種別 = ? "
    Call xParameterList.AddNumeric(aplngPosType, 2, 0)      'POS種別, numeric(2, 0)
    xSql = xSql & "    AND TBL_相関.企業CD IN (0, ?) "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)

    xSql = xSql & "LEFT JOIN (" & afGetSql_SettingKeiroFTP_ByKigyo(xParameterList, 0) & ") TBL_FTP企業 "
    xSql = xSql & "  ON TBL_FTP企業.企業CD = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    xSql = xSql & " AND TBL_FTP企業.経路CD = TBL_経路.経路CD "
    xSql = xSql & "LEFT JOIN (" & afGetSql_SettingKeiroFTP_ByKigyo(xParameterList, 1) & ") TBL_FTP企業保留 "
    xSql = xSql & "  ON TBL_FTP企業保留.企業CD = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    xSql = xSql & " AND TBL_FTP企業保留.経路CD = TBL_経路.経路CD "

    xSql = xSql & "  WHERE "
    xSql = xSql & "    TBL_経路.経路CD = ? "
    Call xParameterList.AddNumeric(aplngKeiroCd, 3, 0)      '経路CD, numeric(3, 0)
    xSql = xSql & "  ORDER BY "
    xSql = xSql & "    TBL_相関.企業CD DESC "

    Set apSelectedKeiro = cfSelectArrayData(xSql, xParameterList, "afGetSelectedKeiro(default_vbsfunction.asp)")

    Select Case apSelectedKeiro.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apSelectedKeiro.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetSelectedKeiro = True

End Function


Function afGetSql_SettingKeiroFTP_ByKigyo(ByRef vParameterList, ByVal vlngReserveFlag)
'************************************************************************
'*  関数名      : afGetSql_SettingKeiroFTP_ByKigyo
'*  機能概要    : 企業単位のFTP情報取得のSQL
'*  引数        : vParameterList : パラメタリスト
'*  引数        : vlngReserveFlag: 保留フラグ（0：通常、1：保留）
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetSql_SettingKeiroFTP_ByKigyo = ""

    xSql = ""

    xSql = xSql & "SELECT "
    xSql = xSql & "       [起動区分] "
    xSql = xSql & "      ,[方向] "
    xSql = xSql & "      ,[企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[通番] "
    xSql = xSql & "      ,[FTP_IPｱﾄﾞﾚｽ] "
    xSql = xSql & "      ,[FTP_ﾕｰｻﾞID] "
    xSql = xSql & "      ,[FTP_ﾊﾟｽﾜｰﾄﾞ] "
    xSql = xSql & "      ,[FTP_ﾌｫﾙﾀﾞﾊﾟｽ] "
    xSql = xSql & "      ,[ﾛｰｶﾙﾌｫﾙﾀﾞﾊﾟｽ] "
    xSql = xSql & "      ,[対象ﾌｧｲﾙ名] "
    xSql = xSql & "      ,[保存ﾌｧｲﾙ名] "
    xSql = xSql & "      ,[ﾊﾞｯｸｱｯﾌﾟ処理区分] "
    xSql = xSql & "      ,[ﾁｪｯｸﾌｧｲﾙ拡張子] "
    xSql = xSql & "      ,[取得ﾌｧｲﾙ拡張子] "
    xSql = xSql & "      ,[処理可能時間開始時刻] "
    xSql = xSql & "      ,[転送モード] "
    xSql = xSql & "      ,[経路CD] "
    xSql = xSql & "      ,[ﾕｰｻﾞID] "
    xSql = xSql & "      ,[更新日付] "
    If vlngReserveFlag = 0 Then
        xSql = xSql & "FROM MNT_FTP接続管理 WITH(NOLOCK) "
    Else
        xSql = xSql & "FROM M_売上ﾃﾞｰﾀ取込_FTP保留 WITH(NOLOCK) "
    End If
    xSql = xSql & "WHERE "
    xSql = xSql & "  企業CD = ? "
    xSql = xSql & "  AND 店舗CD = 0 "     '企業単位なので店舗CDは０固定
    xSql = xSql & "  AND 経路CD = ? "
    Call vParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call vParameterList.AddNumeric(aplngKeiroCd, 3, 0)      '経路CD, numeric(3, 0)
        
    afGetSql_SettingKeiroFTP_ByKigyo = xSql
    
End Function




Function afGetPosTypeInformation()
'************************************************************************
'*  関数名      : afGetPosTypeInformation()
'*  機能概要    : 選択した「POS種別」に対する基本情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    
    afGetPosTypeInformation = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT [POS種別]"
    xSql = xSql & "      ,[ﾌｫｰﾏｯﾄ名称]"
    xSql = xSql & "      ,[設定画面使用可ﾌﾗｸﾞ1]"
    xSql = xSql & "      ,[設定画面使用可ﾌﾗｸﾞ2]"
    xSql = xSql & "      ,[設定画面使用可ﾌﾗｸﾞ3]"
    xSql = xSql & "      ,[設定画面使用可ﾌﾗｸﾞ4]"
    xSql = xSql & "      ,[設定画面使用可ﾌﾗｸﾞ5]"
    xSql = xSql & "      ,[設定画面使用可ﾌﾗｸﾞ6]"
    xSql = xSql & "      ,[設定画面使用可ﾌﾗｸﾞ7]"
    xSql = xSql & "      ,[設定画面使用可ﾌﾗｸﾞ8]"
    xSql = xSql & "      ,[設定画面使用可ﾌﾗｸﾞ9]"
    xSql = xSql & "      ,[売上区分連携ﾌﾗｸﾞ]"
    xSql = xSql & "      ,[売上ﾁｹｯﾄ使用ﾌﾗｸﾞ]"
    xSql = xSql & "      ,[売上区分使用下限]"
    xSql = xSql & "      ,[売上区分使用上限]"
    xSql = xSql & "      ,[値引区分連携ﾌﾗｸﾞ]"
    xSql = xSql & "      ,[値引ﾁｹｯﾄ使用ﾌﾗｸﾞ]"
    xSql = xSql & "      ,[値引区分使用下限]"
    xSql = xSql & "      ,[値引区分使用上限]"
    xSql = xSql & "      ,[集信履歴対応ﾌﾗｸﾞ]"
    xSql = xSql & "      ,[全店設定使用可ﾌﾗｸﾞ]"
    xSql = xSql & "      ,[POS企業CD使用ﾌﾗｸﾞ]"
    xSql = xSql & "      ,[POS店舗CD端末番号使用ﾌﾗｸﾞ]"
    xSql = xSql & "      ,  [設定画面使用可ﾌﾗｸﾞ1]"
    xSql = xSql & "       + [設定画面使用可ﾌﾗｸﾞ2]"
    xSql = xSql & "       + [設定画面使用可ﾌﾗｸﾞ3]"
    xSql = xSql & "       + [設定画面使用可ﾌﾗｸﾞ4]"
    xSql = xSql & "       + [設定画面使用可ﾌﾗｸﾞ5]"
    xSql = xSql & "       + [設定画面使用可ﾌﾗｸﾞ6]"
    xSql = xSql & "       + [設定画面使用可ﾌﾗｸﾞ7]"
    xSql = xSql & "       + [設定画面使用可ﾌﾗｸﾞ8]"
    xSql = xSql & "       + [設定画面使用可ﾌﾗｸﾞ9] AS 画面使用総数"
    xSql = xSql & "  FROM [MNT_売上ﾃﾞｰﾀ取込ﾌｫｰﾏｯﾄ] WITH(NOLOCK) "
    xSql = xSql & "  WHERE POS種別 = ?"
    Call xParameterList.AddNumeric(aplngPosType, 2, 0)      'POS種別, numeric(2, 0)
    
    Set apPosTypeInformation = cfSelectArrayData(xSql, xParameterList, "afGetPosTypeInformation(default_vbsfunction.asp)")

    Select Case apPosTypeInformation.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apPosTypeInformation.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetPosTypeInformation = True

End Function

Function afGetZentenInformation()
'************************************************************************
'*  関数名      : afGetZentenInformation()
'*  機能概要    : 対象POS種別に対する「全店設定」の情報を取得
'*  引数        : vPosType：POS種別
'*  戻り値      : 正常：TRUE／エラー：FALSE
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    afGetZentenInformation = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "    TBL_付加.企業CD "
    xSql = xSql & "  , TBL_付加.店舗CD "
    xSql = xSql & "  , TBL_付加.POS種別 "
    xSql = xSql & "  , TBL_FMT.全店設定使用可ﾌﾗｸﾞ "
    xSql = xSql & "FROM M_売上ﾃﾞｰﾀ取込管理_付加情報 TBL_付加 WITH(NOLOCK) "
    xSql = xSql & "  INNER JOIN MNT_売上ﾃﾞｰﾀ取込ﾌｫｰﾏｯﾄ TBL_FMT WITH(NOLOCK) "
    xSql = xSql & "  ON  TBL_付加.POS種別 = TBL_FMT.POS種別 "
    xSql = xSql & "  AND TBL_FMT.全店設定使用可ﾌﾗｸﾞ = 1 "
    xSql = xSql & "WHERE "
    xSql = xSql & "  TBL_付加.企業CD = ? "
    xSql = xSql & "  AND TBL_付加.店舗CD = 0 " '店舗CDは「0」固定
    xSql = xSql & "  AND TBL_付加.POS種別 = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)                      '企業CD,  numeric(8, 0)
    Call xParameterList.AddNumeric(aplngPosType, 2, 0)                      'POS種別, numeric(2, 0)

    Set apZentenInformation = cfSelectArrayData(xSql, xParameterList, "afGetZentenInformation(default_vbsfunction.asp)")

    Select Case apZentenInformation.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apZentenInformation.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetZentenInformation = True

End Function

Function afGetSqlKanriByPosType(byval vPosType)
'************************************************************************
'*  関数名      : afGetSqlKanriByPosType()
'*  機能概要    : POS種別ごとの「M_売上ﾃﾞｰﾀ取込管理」に相当するSQL部分を取得
'*  引数        : vPosType：POS種別
'*  戻り値      : SQL文
'*  備考        : 戻り値は「カッコつきのSELECT文」の形式で返すため、
'*                SELECTのFROM句で使うとき等、別名を定義して使うこと。
'*                【修正POINT：実績項目追加】
'*                【修正POINT：詳細項目追加】
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.3.15  16_083 TECPOS客層別売上集信対応 by 八太
'*              : Rev 17.5.11  No.16_080 売上取込エラー改善（ﾌｰﾄﾞｱﾄﾞﾚｽ）(s-557) by 吉村み
'*              : Rev 17.6.26  No.16_077 売上取込エラー改善（POSCUBE) by 吉村み
'*              : Rev 18.7.6   No.18_031 CXD値引連携、No.18_034 売上データDL②対応 by 八太
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'*              : Rev 20.10.13 No.182 POSCUBE日報とASPIT日報の差異解消の改修（s-1077） by 松尾
'*              : Rev 25.11.6  V2A9-1245 総売上金額算出方法の仕様改修について（s-1421） by 森口
'************************************************************************
    Dim xSql
    xSql = ""
    afGetSqlKanriByPosType = ""
    xSql = xSql & "("
    Select Case vPosType
        'M_ｼｽﾃﾑ連携企業変換
        Case P_CON_POSTYPE_CXD
            xSql = xSql & " SELECT "
            xSql = xSql & "  ASPIT企業CD AS 企業CD "
            xSql = xSql & "  , ASPIT店舗CD AS 店舗CD "
            xSql = xSql & "  , POS区分 AS POS種別 "
            xSql = xSql & "  , CONVERT(VARCHAR, 店舗CD) AS 端末番号 "
            xSql = xSql & "  , CONVERT(VARCHAR, 企業CD) AS POS企業CD " 
            xSql = xSql & "  , 0 AS 値引区分ﾏｽﾀ取込ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 売上区分ﾏｽﾀ取込ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS ﾒﾆｭｰﾏｽﾀ取込ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS ﾒﾆｭｰ部門ﾏｽﾀ取込ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 客層ﾏｽﾀ取込ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS ｸﾚｼﾞｯﾄ会社ﾏｽﾀ取込ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS ﾒﾆｭｰ別税ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS ﾒﾆｭｰ別単品値引ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 時間別税抜ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 時間別単品値引ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 時間別席料ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 時間別ｻｰﾋﾞｽ料ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 時間別値引ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 客層別税ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 客層別単品値引ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 客層別席料ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 客層別ｻｰﾋﾞｽ料ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 客層別値引ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS ﾁｹｯﾄ税抜ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 個別取込ﾌﾗｸﾞ "
            xSql = xSql & "  , '' AS 個別企業受信ﾊﾟｽ "
            xSql = xSql & "  , 0 AS ﾃﾝﾎﾟｽﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS NECACT部門使用区分 "
            xSql = xSql & "  , 0 AS 時間別ﾒﾆｭｰ取込ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS INOUT取込ﾌﾗｸﾞ "
            xSql = xSql & "  , '' AS ﾃｲｸｱｳﾄ用ﾒﾆｭｰCD "
            xSql = xSql & "  , '' AS ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換CD "
            xSql = xSql & "  , '' AS ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換名称 "
            xSql = xSql & "  , 0 AS 営業日合算ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 店舗ﾒﾆｭｰ取込方法 "
            xSql = xSql & "  , '' AS 個別結果送信ﾒｰﾙｱﾄﾞﾚｽ "
            xSql = xSql & "  , 0 AS 上書ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS ﾒﾆｭｰﾏｽﾀ差分ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS NEC合計値引401取込ﾌﾗｸﾞ "
            xSql = xSql & "  , 時間別取込ﾌﾗｸﾞ "
            xSql = xSql & "  , ﾒﾆｭｰ別取込ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 客層別取込ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 券売機設置台数 "
            xSql = xSql & "  , '' AS 営業開始時刻 "
            xSql = xSql & "  , 0 AS 営業時刻区分 "
            xSql = xSql & "  , ﾒﾆｭｰCD取得元区分 "
            xSql = xSql & "  , ｻｰﾊﾞ優先ﾌﾗｸﾞ "
            xSql = xSql & "  , '' AS 項目説明 "
            xSql = xSql & "  , 0 AS 時間別客層取込ﾌﾗｸﾞ"
            xSql = xSql & "  , 支払明細取込ﾌﾗｸﾞ"
            xSql = xSql & "  , 0 AS 値引明細取込ﾌﾗｸﾞ"
            xSql = xSql & "  , 0 AS ﾁｹｯﾄ売上取込ﾌﾗｸﾞ"
            xSql = xSql & "  , 0 AS ｸﾚｼﾞｯﾄ売上取込ﾌﾗｸﾞ"
            xSql = xSql & "  , 取消明細取込ﾌﾗｸﾞ"
            xSql = xSql & "  , 0 AS 売上速報取込ﾌﾗｸﾞ"
            xSql = xSql & "  , 0 AS 消費税端数処理 "
            xSql = xSql & "  , 0 AS TECﾌﾘｰ1集計区分"
            xSql = xSql & "  , 0 AS TECﾌﾘｰ2集計区分"
            xSql = xSql & "  , 0 AS TECﾌﾘｰ3集計区分"
            xSql = xSql & "  , 0 AS TECﾒﾆｭｰ別ﾌﾘｰ集計区分"
            xSql = xSql & "  , 0 AS TEC売上税抜計算"
            xSql = xSql & "  , 1 AS TEC売上税抜計算端数処理区分"
            xSql = xSql & "  , 0 AS poscube軽減税率対応ﾌﾗｸﾞ"
            xSql = xSql & "  , 0 AS ﾏｽﾀﾃﾞｰﾀ連携済ﾌﾗｸﾞ"
            xSql = xSql & "  , '' AS ﾕｰｻﾞID "
            xSql = xSql & "  , '' AS 更新日付  "
            xSql = xSql & "  , 0 AS 売上日判断基準日時 "
            xSql = xSql & "  , 0 AS 売上ﾁｹｯﾄﾏｽﾀ取込ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS ﾒﾆｭｰｸﾞﾙｰﾌﾟﾏｽﾀ取込ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 日報単品値割引ﾌﾗｸﾞ "
            xSql = xSql & "FROM M_ｼｽﾃﾑ連携企業変換 WITH(NOLOCK) "

        'M_端末番号企業店舗変換
        Case P_CON_POSTYPE_SHARP, P_CON_POSTYPE_FOODADDRESS
            xSql = xSql & " SELECT "
            xSql = xSql & "  ASPIT企業CD AS 企業CD "
            xSql = xSql & "  , ASPIT店舗CD AS 店舗CD "
            xSql = xSql & "  , POS種別 "
            xSql = xSql & "  , 端末番号 "
            xSql = xSql & "  , '0' AS POS企業CD "
            xSql = xSql & "  , 0 AS 値引区分ﾏｽﾀ取込ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 売上区分ﾏｽﾀ取込ﾌﾗｸﾞ "
            xSql = xSql & "  , ﾒﾆｭｰﾏｽﾀ取込ﾌﾗｸﾞ "
            xSql = xSql & "  , ﾒﾆｭｰ部門ﾏｽﾀ取込ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 客層ﾏｽﾀ取込ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS ｸﾚｼﾞｯﾄ会社ﾏｽﾀ取込ﾌﾗｸﾞ "
            xSql = xSql & "  , ﾒﾆｭｰ税抜区分 AS ﾒﾆｭｰ別税ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS ﾒﾆｭｰ別単品値引ﾌﾗｸﾞ "
            xSql = xSql & "  , 時間別税抜区分 AS 時間別税抜ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 時間別単品値引ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 時間別席料ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 時間別ｻｰﾋﾞｽ料ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 時間別値引ﾌﾗｸﾞ "
            xSql = xSql & "  , 客層別税抜区分 AS 客層別税ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 客層別単品値引ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 客層別席料ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 客層別ｻｰﾋﾞｽ料ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 客層別値引ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS ﾁｹｯﾄ税抜ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 個別取込ﾌﾗｸﾞ "
            xSql = xSql & "  , '' AS 個別企業受信ﾊﾟｽ "
            xSql = xSql & "  , 0 AS ﾃﾝﾎﾟｽﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS NECACT部門使用区分 "
            xSql = xSql & "  , 時間別ﾒﾆｭｰ取込ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS INOUT取込ﾌﾗｸﾞ "
            xSql = xSql & "  , '' AS ﾃｲｸｱｳﾄ用ﾒﾆｭｰCD "
            xSql = xSql & "  , '' AS ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換CD "
            xSql = xSql & "  , '' AS ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換名称 "
            xSql = xSql & "  , 0 AS 営業日合算ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 店舗ﾒﾆｭｰ取込方法 "
            xSql = xSql & "  , '' AS 個別結果送信ﾒｰﾙｱﾄﾞﾚｽ "
            xSql = xSql & "  , 0 AS 上書ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS ﾒﾆｭｰﾏｽﾀ差分ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS NEC合計値引401取込ﾌﾗｸﾞ "
            xSql = xSql & "  , 時間別取込ﾌﾗｸﾞ "
            xSql = xSql & "  , ﾒﾆｭｰ別取込ﾌﾗｸﾞ "
            xSql = xSql & "  , 客層別取込ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 券売機設置台数 "
            xSql = xSql & "  , '' AS 営業開始時刻 "
            xSql = xSql & "  , 0 AS 営業時刻区分 "
            xSql = xSql & "  , 0 AS ﾒﾆｭｰCD取得元区分 "
            xSql = xSql & "  , 0 AS ｻｰﾊﾞ優先ﾌﾗｸﾞ "
            xSql = xSql & "  , '' AS 項目説明 "
            xSql = xSql & "  , 0 AS 時間別客層取込ﾌﾗｸﾞ"
            xSql = xSql & "  , 支払明細取込ﾌﾗｸﾞ"
            xSql = xSql & "  , 値引明細取込ﾌﾗｸﾞ"
            xSql = xSql & "  , 0 AS ﾁｹｯﾄ売上取込ﾌﾗｸﾞ"
            xSql = xSql & "  , 0 AS ｸﾚｼﾞｯﾄ売上取込ﾌﾗｸﾞ"
            xSql = xSql & "  , 0 AS 取消明細取込ﾌﾗｸﾞ"
            xSql = xSql & "  , 0 AS 売上速報取込ﾌﾗｸﾞ"
            xSql = xSql & "  , 消費税端数処理 "
            xSql = xSql & "  , 0 AS TECﾌﾘｰ1集計区分"
            xSql = xSql & "  , 0 AS TECﾌﾘｰ2集計区分"
            xSql = xSql & "  , 0 AS TECﾌﾘｰ3集計区分"
            xSql = xSql & "  , 0 AS TECﾒﾆｭｰ別ﾌﾘｰ集計区分"
            xSql = xSql & "  , 0 AS TEC売上税抜計算"
            xSql = xSql & "  , 1 AS TEC売上税抜計算端数処理区分"
            xSql = xSql & "  , 0 AS poscube軽減税率対応ﾌﾗｸﾞ"
            xSql = xSql & "  , 0 AS ﾏｽﾀﾃﾞｰﾀ連携済ﾌﾗｸﾞ"
            xSql = xSql & "  , ﾕｰｻﾞID "
            xSql = xSql & "  , 更新日付  "
            xSql = xSql & "  , 0 AS 売上日判断基準日時 "
            xSql = xSql & "  , 0 AS 売上ﾁｹｯﾄﾏｽﾀ取込ﾌﾗｸﾞ " 
            xSql = xSql & "  , 0 AS ﾒﾆｭｰｸﾞﾙｰﾌﾟﾏｽﾀ取込ﾌﾗｸﾞ " 
            xSql = xSql & "  , 0 AS 日報単品値割引ﾌﾗｸﾞ "
            xSql = xSql & "FROM M_端末番号企業店舗変換 WITH(NOLOCK) "

        'M_NECIﾃﾞｰﾀ取込管理
        Case P_CON_POSTYPE_NECF1OLD
            xSql = xSql & " SELECT"
            xSql = xSql & "   企業CD"
            xSql = xSql & "   , 店舗CD"
            xSql = xSql & "   , " & P_CON_POSTYPE_NECF1OLD & " AS POS種別"
            xSql = xSql & "   , '' AS 端末番号"
            xSql = xSql & "   , '0' AS POS企業CD"
            xSql = xSql & "   , 値引区分ﾏｽﾀ取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 売上区分ﾏｽﾀ取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS ﾒﾆｭｰﾏｽﾀ取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS ﾒﾆｭｰ部門ﾏｽﾀ取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS 客層ﾏｽﾀ取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS ｸﾚｼﾞｯﾄ会社ﾏｽﾀ取込ﾌﾗｸﾞ"
            xSql = xSql & "   , ﾒﾆｭｰ別税ﾌﾗｸﾞ"
            xSql = xSql & "   , ﾒﾆｭｰ別単品値引ﾌﾗｸﾞ"
            xSql = xSql & "   , 時間別税ﾌﾗｸﾞ AS 時間別税抜ﾌﾗｸﾞ"
            xSql = xSql & "   , 時間別単品値引ﾌﾗｸﾞ"
            xSql = xSql & "   , 時間別席料ﾌﾗｸﾞ"
            xSql = xSql & "   , 時間別ｻｰﾋﾞｽ料ﾌﾗｸﾞ"
            xSql = xSql & "   , 時間別値引ﾌﾗｸﾞ"
            xSql = xSql & "   , 客層別税ﾌﾗｸﾞ"
            xSql = xSql & "   , 客層別単品値引ﾌﾗｸﾞ"
            xSql = xSql & "   , 客層別席料ﾌﾗｸﾞ"
            xSql = xSql & "   , 客層別ｻｰﾋﾞｽ料ﾌﾗｸﾞ"
            xSql = xSql & "   , 客層別値引ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS ﾁｹｯﾄ税抜ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS 個別取込ﾌﾗｸﾞ"
            xSql = xSql & "   , '' AS 個別企業受信ﾊﾟｽ"
            xSql = xSql & "   , 0 AS ﾃﾝﾎﾟｽﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS NECACT部門使用区分"
            xSql = xSql & "   , 0 AS 時間別ﾒﾆｭｰ取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS INOUT取込ﾌﾗｸﾞ"
            xSql = xSql & "   , '' AS ﾃｲｸｱｳﾄ用ﾒﾆｭｰCD"
            xSql = xSql & "   , '' AS ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換CD"
            xSql = xSql & "   , '' AS ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換名称"
            xSql = xSql & "   , 0 AS 営業日合算ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS 店舗ﾒﾆｭｰ取込方法"
            xSql = xSql & "   , '' AS 個別結果送信ﾒｰﾙｱﾄﾞﾚｽ"
            xSql = xSql & "   , 0 AS 上書ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS ﾒﾆｭｰﾏｽﾀ差分ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS NEC合計値引401取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS 時間別取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS ﾒﾆｭｰ別取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS 客層別取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS 券売機設置台数"
            xSql = xSql & "   , '' AS 営業開始時刻"
            xSql = xSql & "   , 0 AS 営業時刻区分"
            xSql = xSql & "   , 0 AS ﾒﾆｭｰCD取得元区分 "
            xSql = xSql & "   , 0 AS ｻｰﾊﾞ優先ﾌﾗｸﾞ"
            xSql = xSql & "   , '' AS 項目説明"
            xSql = xSql & "   , 0 AS 時間別客層取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS 支払明細取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS 値引明細取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS ﾁｹｯﾄ売上取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS ｸﾚｼﾞｯﾄ売上取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS 取消明細取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS 売上速報取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS 消費税端数処理"
            xSql = xSql & "   , 0 AS TECﾌﾘｰ1集計区分"
            xSql = xSql & "   , 0 AS TECﾌﾘｰ2集計区分"
            xSql = xSql & "   , 0 AS TECﾌﾘｰ3集計区分"
            xSql = xSql & "   , 0 AS TECﾒﾆｭｰ別ﾌﾘｰ集計区分"
            xSql = xSql & "   , 0 AS TEC売上税抜計算"
            xSql = xSql & "   , 1 AS TEC売上税抜計算端数処理区分"
            xSql = xSql & "   , 0 AS poscube軽減税率対応ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS ﾏｽﾀﾃﾞｰﾀ連携済ﾌﾗｸﾞ"
            xSql = xSql & "   , ﾕｰｻﾞID"
            xSql = xSql & "   , 更新日付 "
            xSql = xSql & "   , 0 AS 売上日判断基準日時"
            xSql = xSql & "  , 0 AS 売上ﾁｹｯﾄﾏｽﾀ取込ﾌﾗｸﾞ " 
            xSql = xSql & "  , 0 AS ﾒﾆｭｰｸﾞﾙｰﾌﾟﾏｽﾀ取込ﾌﾗｸﾞ " 
            xSql = xSql & "  , 0 AS 日報単品値割引ﾌﾗｸﾞ "
            xSql = xSql & " FROM M_NECIﾃﾞｰﾀ取込管理 WITH(NOLOCK) "
        
        'M_売上ﾃﾞｰﾀ取込管理
        Case Else
            xSql = xSql & " SELECT"
            xSql = xSql & "   企業CD"
            xSql = xSql & "   , 店舗CD"
            xSql = xSql & "   , POS種別"
            xSql = xSql & "   , 端末番号"
            xSql = xSql & "   , POS企業CD"
            xSql = xSql & "   , 値引区分ﾏｽﾀ取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 売上区分ﾏｽﾀ取込ﾌﾗｸﾞ"
            xSql = xSql & "   , ﾒﾆｭｰﾏｽﾀ取込ﾌﾗｸﾞ"
            xSql = xSql & "   , ﾒﾆｭｰ部門ﾏｽﾀ取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 客層ﾏｽﾀ取込ﾌﾗｸﾞ"
            xSql = xSql & "   , ｸﾚｼﾞｯﾄ会社ﾏｽﾀ取込ﾌﾗｸﾞ"
            xSql = xSql & "   , ﾒﾆｭｰ別税ﾌﾗｸﾞ"
            xSql = xSql & "   , ﾒﾆｭｰ別単品値引ﾌﾗｸﾞ"
            xSql = xSql & "   , 時間別税抜ﾌﾗｸﾞ"
            xSql = xSql & "   , 時間別単品値引ﾌﾗｸﾞ"
            xSql = xSql & "   , 時間別席料ﾌﾗｸﾞ"
            xSql = xSql & "   , 時間別ｻｰﾋﾞｽ料ﾌﾗｸﾞ"
            xSql = xSql & "   , 時間別値引ﾌﾗｸﾞ"
            xSql = xSql & "   , 客層別税ﾌﾗｸﾞ"
            xSql = xSql & "   , 客層別単品値引ﾌﾗｸﾞ"
            xSql = xSql & "   , 客層別席料ﾌﾗｸﾞ"
            xSql = xSql & "   , 客層別ｻｰﾋﾞｽ料ﾌﾗｸﾞ"
            xSql = xSql & "   , 客層別値引ﾌﾗｸﾞ"
            xSql = xSql & "   , ﾁｹｯﾄ税抜ﾌﾗｸﾞ"
            xSql = xSql & "   , 個別取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 個別企業受信ﾊﾟｽ"
            xSql = xSql & "   , ﾃﾝﾎﾟｽﾌﾗｸﾞ"
            xSql = xSql & "   , NECACT部門使用区分"
            xSql = xSql & "   , 時間別ﾒﾆｭｰ取込ﾌﾗｸﾞ"
            xSql = xSql & "   , INOUT取込ﾌﾗｸﾞ"
            xSql = xSql & "   , ﾃｲｸｱｳﾄ用ﾒﾆｭｰCD"
            xSql = xSql & "   , ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換CD"
            xSql = xSql & "   , ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換名称"
            xSql = xSql & "   , 営業日合算ﾌﾗｸﾞ"
            xSql = xSql & "   , 店舗ﾒﾆｭｰ取込方法"
            xSql = xSql & "   , 個別結果送信ﾒｰﾙｱﾄﾞﾚｽ"
            xSql = xSql & "   , 上書ﾌﾗｸﾞ"
            xSql = xSql & "   , ﾒﾆｭｰﾏｽﾀ差分ﾌﾗｸﾞ"
            xSql = xSql & "   , NEC合計値引401取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 時間別取込ﾌﾗｸﾞ"
            xSql = xSql & "   , ﾒﾆｭｰ別取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 客層別取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 券売機設置台数"
            xSql = xSql & "   , 営業開始時刻"
            xSql = xSql & "   , 営業時刻区分"
            xSql = xSql & "   , 0 AS ﾒﾆｭｰCD取得元区分 "
            xSql = xSql & "   , ｻｰﾊﾞ優先ﾌﾗｸﾞ"
            xSql = xSql & "   , 項目説明"
            xSql = xSql & "   , 時間別客層取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 支払明細取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 値引明細取込ﾌﾗｸﾞ"
            xSql = xSql & "   , ﾁｹｯﾄ売上取込ﾌﾗｸﾞ"
            xSql = xSql & "   , ｸﾚｼﾞｯﾄ売上取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 取消明細取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 売上速報取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS 消費税端数処理"
            xSql = xSql & "   , TECﾌﾘｰ1集計区分"
            xSql = xSql & "   , TECﾌﾘｰ2集計区分"
            xSql = xSql & "   , TECﾌﾘｰ3集計区分"
            xSql = xSql & "   , TECﾒﾆｭｰ別ﾌﾘｰ集計区分"
            xSql = xSql & "   , TEC売上税抜計算"
            xSql = xSql & "   , TEC売上税抜計算端数処理区分"
            xSql = xSql & "   , poscube軽減税率対応ﾌﾗｸﾞ"
            xSql = xSql & "   , ﾏｽﾀﾃﾞｰﾀ連携済ﾌﾗｸﾞ"
            xSql = xSql & "   , ﾕｰｻﾞID"
            xSql = xSql & "   , 更新日付 "
            xSql = xSql & "   , 売上日判断基準日時"
            xSql = xSql & "   , 売上ﾁｹｯﾄﾏｽﾀ取込ﾌﾗｸﾞ" 
            xSql = xSql & "   , ﾒﾆｭｰｸﾞﾙｰﾌﾟﾏｽﾀ取込ﾌﾗｸﾞ" 
            xSql = xSql & "   , 日報単品値割引ﾌﾗｸﾞ "
            xSql = xSql & " FROM M_売上ﾃﾞｰﾀ取込管理 WITH(NOLOCK) "

    End Select
    xSql = xSql & ")"

    afGetSqlKanriByPosType = xSql

End Function

Function afCreateSql_FourTablesUnionAll(byVal vTblAlias)
'************************************************************************
'*  関数名      : afCreateSql_FourTablesUnionAll()
'*  機能概要    : M_ｼｽﾃﾑ連携企業変換、M_端末番号企業店舗変換、M_NECIﾃﾞｰﾀ取込管理、M_売上ﾃﾞｰﾀ取込管理のUNION
'*  引数        : vTblAlias：UNION後のテーブルの別名
'*  備考        : SELECT * FROM (・・・) vTblAlias の形で返す
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    afCreateSql_FourTablesUnionAll = ""

    Dim xSql
    Dim xSqlCXD
    Dim xSqlTanmatsu
    Dim xSqlNeci
    Dim xSqlUriage

    xSqlCXD      = afGetSqlKanriByPosType(P_CON_POSTYPE_CXD)
    xSqlTanmatsu = afGetSqlKanriByPosType(P_CON_POSTYPE_SHARP)
    xSqlNeci     = afGetSqlKanriByPosType(P_CON_POSTYPE_NECF1OLD)
    xSqlUriage   = afGetSqlKanriByPosType(0)

    xSql = ""
    xSql = xSql & " SELECT * FROM ("
    xSql = xSql & xSqlCXD
    xSql = xSql & " UNION ALL "
    xSql = xSql & xSqlTanmatsu
    xSql = xSql & " UNION ALL "
    xSql = xSql & xSqlNeci
    xSql = xSql & " UNION ALL "
    xSql = xSql & xSqlUriage
    xSql = xSql & " ) " & vTblAlias & " "

    afCreateSql_FourTablesUnionAll = xSql
End Function


Function afGet_TargetInformation()
'************************************************************************
'*  関数名      : afGet_TargetInformation
'*  機能概要    : 企業CD、店舗CD、POS種別に対する設定基本情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afGet_TargetInformation = False
    
    Set xParameterList = New ParameterList
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "    TBL_MAIN.企業CD "                                          ' 0：企業CD
    xSql = xSql & "  , TBL_MAIN.店舗CD "                                          ' 1：店舗CD
    xSql = xSql & "  , TBL_MAIN.ﾒｰｶｰCD "                                          ' 2：ﾒｰｶｰCD
    xSql = xSql & "  , TBL_MAIN.POS種別 "                                         ' 3：POS種別
    xSql = xSql & "  , TBL_MAIN.経路CD "                                          ' 4：経路CD
    xSql = xSql & "  , TBL_MAIN.POS機種名 "                                       ' 5：POS機種名
    xSql = xSql & "  , ISNULL(M_企業.企業名称, '') AS 企業名称 "                  ' 6：企業名称
    xSql = xSql & "  , ISNULL(M_店舗.店舗名称, '') AS 店舗名称 "                  ' 7：店舗名称
    xSql = xSql & "  , ISNULL(TBL_ﾒｰｶｰ.ﾒｰｶｰ名称, '') AS ﾒｰｶｰ名称 "                ' 8：ﾒｰｶｰ名称
    xSql = xSql & "  , ISNULL(TBL_ﾌｫｰﾏｯﾄ.ﾌｫｰﾏｯﾄ名称, '') AS ﾌｫｰﾏｯﾄ名称 "          ' 9：ﾌｫｰﾏｯﾄ名称
    xSql = xSql & "  , ISNULL(TBL_経路.経路名称, '') AS 経路名称 "                '10：経路名称
    xSql = xSql & "  , TBL_MAIN.ｽﾃｰﾀｽ "                                           '11：ステータス
    xSql = xSql & "  , ISNULL(TBL_MAIN.POS企業CD, 0) AS POS企業CD "               '12：POS企業CD
    xSql = xSql & "  , TBL_ﾌｫｰﾏｯﾄ.POS企業CD使用ﾌﾗｸﾞ "                             '13：POS企業CD使用ﾌﾗｸﾞ
    xSql = xSql & "  , TBL_ﾌｫｰﾏｯﾄ.POS店舗CD端末番号使用ﾌﾗｸﾞ "                     '14：POS店舗CD端末番号使用ﾌﾗｸﾞ
    xSql = xSql & "  , ISNULL(TBL_経路.PUTGET種類, 0) AS 経路PUTGET種類 "         '15：経路PUTGET種類
    xSql = xSql & "  , ISNULL(TBL_経路.通信種類, 0) AS 経路通信種類 "             '16：経路通信種類
    xSql = xSql & "  , ISNULL(TBL_経路.設定単位, 0) AS 経路設定単位 "             '17：経路設定単位
    xSql = xSql & "FROM M_店舗 WITH(NOLOCK)  "
    xSql = xSql & "LEFT JOIN M_企業 WITH(NOLOCK)  "
    xSql = xSql & "  ON  M_店舗.企業CD = M_企業.企業CD "

    xSql = xSql & "LEFT JOIN ( "
    'FROM句は「管理」だけのものと「付加」だけのものを考慮してUNIONで取得
    xSql = xSql & "  SELECT "
    xSql = xSql & "    WORK_付加.企業CD "
    xSql = xSql & "    , WORK_付加.店舗CD "
    xSql = xSql & "    , WORK_付加.ﾒｰｶｰCD "
    xSql = xSql & "    , WORK_付加.POS種別 "
    xSql = xSql & "    , WORK_付加.経路CD "
    xSql = xSql & "    , WORK_付加.POS機種名 "
    xSql = xSql & "    , CASE WHEN WORK_管理.企業CD IS NULL THEN " & P_CON_STATUS_FOLLOW_ZENTEN & " ELSE " & P_CON_STATUS_CONFIGURED & " END AS ｽﾃｰﾀｽ  "   '付加だけのものは「全店準拠」のデータ
    xSql = xSql & "    , POS企業CD  "
    xSql = xSql & "  FROM M_売上ﾃﾞｰﾀ取込管理_付加情報 WORK_付加 WITH(NOLOCK) "
    xSql = xSql & "  LEFT JOIN ( " 
    xSql = xSql & "    " & afCreateSql_FourTablesUnionAll("TBL_WORK") & " ) WORK_管理 "
    xSql = xSql & "       ON WORK_管理.企業CD = WORK_付加.企業CD "
    xSql = xSql & "      AND WORK_管理.店舗CD = WORK_付加.店舗CD "
    xSql = xSql & "      AND WORK_管理.POS種別 = WORK_付加.POS種別 "

    xSql = xSql & "  UNION ALL "
    xSql = xSql & "  SELECT "
    xSql = xSql & "    WORK_管理.企業CD "
    xSql = xSql & "    , WORK_管理.店舗CD "
    xSql = xSql & "    , 0 AS ﾒｰｶｰCD "
    xSql = xSql & "    , WORK_管理.POS種別 "
    xSql = xSql & "    , 0 AS 経路CD "
    xSql = xSql & "    , '' POS機種名  "
    xSql = xSql & "    , " & P_CON_STATUS_CONFIGURED & " AS ｽﾃｰﾀｽ  "        '管理だけは元からあるﾃﾞｰﾀ（全店準拠ではない）
    xSql = xSql & "    , POS企業CD  "
    xSql = xSql & "  FROM ( " & afCreateSql_FourTablesUnionAll("TBL_WORK") & " ) WORK_管理 "
    xSql = xSql & "  WHERE  "
    xSql = xSql & "    NOT EXISTS ( "
    xSql = xSql & "      SELECT * FROM M_売上ﾃﾞｰﾀ取込管理_付加情報 WORK_付加 WITH(NOLOCK) "
    xSql = xSql & "      WHERE "
    xSql = xSql & "            WORK_管理.企業CD  = WORK_付加.企業CD "
    xSql = xSql & "        AND WORK_管理.店舗CD  = WORK_付加.店舗CD "
    xSql = xSql & "        AND WORK_管理.POS種別 = WORK_付加.POS種別 "
    xSql = xSql & "    ) "
    
    xSql = xSql & ")TBL_MAIN "
    xSql = xSql & "  ON  TBL_MAIN.企業CD = M_店舗.企業CD "
    xSql = xSql & "  AND TBL_MAIN.店舗CD = M_店舗.店舗CD "
    xSql = xSql & "  AND TBL_MAIN.POS種別 = ? "
    Call xParameterList.AddNumeric(aplngPosType, 2, 0)      'POS種別, numeric(2, 0)

    xSql = xSql & "LEFT JOIN MNT_売上ﾃﾞｰﾀ取込POSﾒｰｶｰ TBL_ﾒｰｶｰ WITH(NOLOCK) "
    xSql = xSql & "  ON  TBL_MAIN.ﾒｰｶｰCD = TBL_ﾒｰｶｰ.ﾒｰｶｰCD "
    xSql = xSql & "LEFT JOIN MNT_売上ﾃﾞｰﾀ取込ﾌｫｰﾏｯﾄ TBL_ﾌｫｰﾏｯﾄ WITH(NOLOCK) "
    xSql = xSql & "  ON  TBL_MAIN.POS種別 = TBL_ﾌｫｰﾏｯﾄ.POS種別 "
    xSql = xSql & "LEFT JOIN MNT_売上ﾃﾞｰﾀ取込集信経路 TBL_経路 WITH(NOLOCK) "
    xSql = xSql & "  ON  TBL_MAIN.経路CD  = TBL_経路.経路CD "
    xSql = xSql & "WHERE "
    xSql = xSql & "  M_店舗.企業CD = ? "
    xSql = xSql & "  AND M_店舗.店舗CD = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    
    Set apTargetInformation = cfSelectArrayData(xSql, xParameterList, "afGet_TargetInformation(default_vbsfunction.asp)")

    Select Case apTargetInformation.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apTargetInformation.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGet_TargetInformation = True
    
End Function


Function afDeleteMasterJounalize(byVal vlngKeepAirTriq)
'************************************************************************
'*  関数名      : afDeleteMasterJounalize()
'*  機能概要    : マスタ確定振り分け処理（DELETE部分）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************

    afDeleteMasterJounalize = false 

    If aplngTenpoCd = 0 Then
        '全店設定は、POS種別に伴い必要分のみのマスタを削除する（設定済みのPOS種別で削除すること）
        Select Case aplngPosType_Old
            Case P_CON_POSTYPE_NECF1OLD
                If Not(afDeleteMasterNECI()) Then
                    Exit Function
                End If
            Case P_CON_POSTYPE_SHARP, P_CON_POSTYPE_FOODADDRESS
                If Not(afDeleteMasterTanmatsuHenkan()) Then
                    Exit Function
                End If
            Case Else
                If Not(afDeleteMasterKanri()) Then
                    Exit Function
                End If
        End Select
    Else
        '全店設定でない場合は、１店舗１つの設定しか持たないので、別のPOS種別分のマスタも削除する
        If Not(afDeleteMasterNECI()) Then
            Exit Function
        End If
        If aplngPosType_Old < 10 Then
            'CXDのテーブルはPOS区分（POS種別）が１桁項目なので、POS種別が2桁のものは削除自体不要
            If Not(afDeleteMasterCXDHenkan()) Then
                Exit Function
            End If
        End If
        If Not(afDeleteMasterTanmatsuHenkan()) Then
            Exit Function
        End If
        If Not(afDeleteMasterKanri()) Then
            Exit Function
        End If
    End If

    If Not(afDeleteMasterFuka()) Then
        Exit Function
    End If

    '売上区分、値引区分の削除条件
    '１．一括複写時　→無条件
    '２．削除時　　　→全店設定時で他に全店設定が無い／店舗設定時（全店設定は売上区分・値引区分が共通なため、１つのPOSで消してはいけない）
    '３．新規・更新時→売上区分、値引区分それぞれの画面表示後（画面表示しないとINSERT元がないため）
    If (aplngCommitMode = P_CON_COMMIT_MODE_COPY) Or _
       (aplngCommitMode = P_CON_COMMIT_MODE_DELETE And ((aplngTenpoCd = 0 And aplngConfigZentenElse = 0) Or aplngTenpoCd <> 0)) Or _
       (aplngCommitMode = P_CON_COMMIT_MODE_COMMIT And aplngUriageDispCount > 0) Then
        If Not(afDeleteMasterUriageKubun(1)) Then
            Exit Function
        End If
        If Not(afDeleteMasterUriageKubun(2)) Then
            Exit Function
        End If
        If Not(afDeleteMasterUriageRenkei()) Then
            Exit Function
        End If
    End If
    If (aplngCommitMode = P_CON_COMMIT_MODE_COPY) Or _
       (aplngCommitMode = P_CON_COMMIT_MODE_DELETE And ((aplngTenpoCd = 0 And aplngConfigZentenElse = 0) Or aplngTenpoCd <> 0)) Or _
       (aplngCommitMode = P_CON_COMMIT_MODE_COMMIT And aplngNebikiDispCount > 0) Then
        If Not(afDeleteMasterNebikiKubun(1)) Then
            Exit Function
        End If
        If Not(afDeleteMasterNebikiKubun(2)) Then
            Exit Function
        End If
        If Not(afDeleteMasterNebikiRenkei()) Then
            Exit Function
        End If
    End If

    '通信系について、同一データが登録済みの場合は削除不要
    Dim xstrUserID
    Dim xstrPassword
    Dim xstrServerPath

    If aplngCommitMode = P_CON_COMMIT_MODE_COPY Then
        If Not (afCheckExistConnectedData_WithCopy()) Then
            Exit Function
        End If
    Else
        If aplngKeiroCd = 0 Then
            '経路無し時は、接続済みかの確認は不要
        Else
            xstrUserID     = apWorkFuka.RecordTbl(P_CON_IDX_WORKFUKA_LOGINID, 0)
            xstrPassword   = apWorkFuka.RecordTbl(P_CON_IDX_WORKFUKA_PASSWORD, 0)
            xstrServerPath = apWorkFuka.RecordTbl(P_CON_IDX_WORKFUKA_FOLDERPATH, 0)
            If Not afCheckExistConnectedData(xstrUserID, xstrPassword, xstrServerPath) Then
                Exit Function
            End If
        End If
    End If

    '通信系（AirTriq）
    If (aplngRunSotsu = P_CON_SOTSU_CREATED And aplngCommitMode = P_CON_COMMIT_MODE_COMMIT) Then
        '更新ですでにある場合は削除しない
    ElseIf vlngKeepAirTriq = 1 Then
        '一括複写からAriTriq削除不可指定
    Else
        'Z_AirTriq管理対象
        If Not(afDeleteMasterAirTriq()) Then
            Exit Function
        End If    
        'M_売上ﾃﾞｰﾀ取込_AirTriq保留
        If Not(afDeleteMasterAirTriq_Reserve()) Then
            Exit Function
        End If
    End If

    '通信系（FTP）
    'FTPの情報は「変更前」の情報と「画面変更後」の情報で分けて削除をする
    '変更前→企業単位設定の削除は「他に使っている店舗がある場合」は消さない
    '変更後→企業単位の設定の削除は「更新の場合は、今から更新する対象」なので消す
    If (aplngCommitMode = P_CON_COMMIT_MODE_DELETE) Or (aplngCommitMode = P_CON_COMMIT_MODE_COMMIT And aplngKeiroCd <> aplngKeiroCd_Old) Or (aplngCommitMode = P_CON_COMMIT_MODE_COPY) Then
        '「削除」または「更新で新≠旧」で削除あり
        If aplngKeiroCd_Old <> 0 Then
            '旧経路が「ある」なら、削除あり
            If Not(afDeleteMasterFtpKanri_BeforeEditData()) Then
                Exit Function
            End If
        End If
    End If

    If (aplngCommitMode = P_CON_COMMIT_MODE_DELETE) Then
        '「削除」の場合、新経路に対する削除はしない
    ElseIf (aplngCommitMode = P_CON_COMMIT_MODE_COMMIT) Then
        '「更新」の場合
        If aplngKeiroCd <> 0 Then
            '経路が「ある」なら、削除あり
            If aplngRunSotsu <> P_CON_SOTSU_CREATED Then
                '画面変更後情報にたいして同一設定が無い場合は、削除あり
                If Not(afDeleteMasterFtpKanri_AfterEditData()) Then
                    Exit Function
                End If
            End If
        End If
    ElseIf (aplngCommitMode = P_CON_COMMIT_MODE_COPY) Then
        '「一括コピー」の場合、作成しないので消さない
    End If

    '税種類
    If Not afDeleteMasterTaxType() Then
        Exit Function
    End If

    afDeleteMasterJounalize = true

End Function


Function afCheckExistConnectedData(byVal vstrUserID, byVal vstrPassword, byVal vstrServerPath)
'************************************************************************
'*  関数名      : afCheckExistConnectedData
'*  機能概要    : 既に疎通済みか（FTP/AirTriqのデータが作成済みか）確認
'*  引数        : vstrUserID    ：ログインユーザーID
'*              : vstrPassword  ：パスワード
'*              : vstrServerPath：接続後ホームからのフォルダ相対パス
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    afCheckExistConnectedData = False
    If cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_TSUSHIN, 0)) = P_CON_TSUSHIN_FTP Then
        If cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_CONFIG, 0)) = P_CON_CONFIG_BY_TENPO Then
            If Not(afCheckExistConnectedData_FTP_ByTenpo(vstrUserID, vstrPassword, vstrServerPath)) Then
                Exit Function
            End If
        ElseIf cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_CONFIG, 0)) = P_CON_CONFIG_BY_KIGYO Then
            If Not(afCheckExistConnectedData_FTP_ByKigyo(vstrUserID, vstrPassword, vstrServerPath)) Then
                Exit Function
            End If
        End If
    ElseIf cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_TSUSHIN, 0)) = P_CON_TSUSHIN_AIRTRIQ Then
        If Not(afCheckExistConnectedData_AirTriq()) Then
            Exit Function
        End If
    End If
    afCheckExistConnectedData = True
End Function

Function afCheckExistConnectedData_FTP_ByTenpo(byVal vstrUserID, byVal vstrPassword, byVal vstrServerPath)
'************************************************************************
'*  関数名      : afCheckExistConnectedData_FTP_ByTenpo
'*  機能概要    : 既に疎通済みか（FTPデータが作成済みか）確認（店舗単位）
'*  引数        : vstrUserID    ：ログインユーザーID
'*              : vstrPassword  ：パスワード
'*              : vstrServerPath：接続後ホームからのフォルダ相対パス
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afCheckExistConnectedData_FTP_ByTenpo = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT TOP 1 * "
    xSql = xSql & "FROM MNT_FTP接続管理 WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "  [企業CD] = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    xSql = xSql & "  AND [店舗CD] = ? "
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    xSql = xSql & "  AND [経路CD] = ? "
    Call xParameterList.AddNumeric(aplngKeiroCd, 3, 0)      '経路CD, numeric(3, 0)
    xSql = xSql & "  AND [FTP_ﾕｰｻﾞID] = ? "
    Call xParameterList.AddVarchar(vstrUserID, 50)          'ユーザID, varchar(50)
    xSql = xSql & "  AND [FTP_ﾊﾟｽﾜｰﾄﾞ] = ? "
    Call xParameterList.AddVarchar(vstrPassword, 50)        'パスワード, varchar(50)
    xSql = xSql & "  AND [FTP_ﾌｫﾙﾀﾞﾊﾟｽ] = ? "
    Call xParameterList.AddVarchar(vstrServerPath, 100)     'フォルダ, varchar(100)

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afCheckExistConnectedData_FTP_ByTenpo(tourokuLoad_meisai.asp)")

    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '疎通情報セット「すでにあり」
        aplngRunSotsu = P_CON_SOTSU_CREATED
    Case SQL_DATA_NONE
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
    
    afCheckExistConnectedData_FTP_ByTenpo = True

End Function

Function afCheckExistConnectedData_FTP_ByKigyo(byVal vstrUserID, byVal vstrPassword, byVal vstrServerPath)
'************************************************************************
'*  関数名      : afCheckExistConnectedData_FTP_ByKigyo
'*  機能概要    : 既に疎通済みか（FTPデータが作成済みか）確認（企業単位単位）
'*  引数        : vstrUserID    ：ログインユーザーID
'*              : vstrPassword  ：パスワード
'*              : vstrServerPath：接続後ホームからのフォルダ相対パス
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afCheckExistConnectedData_FTP_ByKigyo = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT TOP 1 * "
    xSql = xSql & "FROM MNT_FTP接続管理 WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "  [企業CD] = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    xSql = xSql & "  AND [店舗CD] = 0 "
    xSql = xSql & "  AND [経路CD] = ? "
    Call xParameterList.AddNumeric(aplngKeiroCd, 3, 0)      '経路CD, numeric(3, 0)
    xSql = xSql & "  AND [FTP_ﾕｰｻﾞID] = ? "
    Call xParameterList.AddVarchar(vstrUserID, 50)          'ユーザID, varchar(50)
    xSql = xSql & "  AND [FTP_ﾊﾟｽﾜｰﾄﾞ] = ? "
    Call xParameterList.AddVarchar(vstrPassword, 50)        'パスワード, varchar(50)
    xSql = xSql & "  AND [FTP_ﾌｫﾙﾀﾞﾊﾟｽ] = ? "
    Call xParameterList.AddVarchar(vstrServerPath, 100)     'フォルダ, varchar(100)

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afCheckExistConnectedData_FTP_ByKigyo(tourokuLoad_meisai.asp)")

    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '疎通情報セット「すでにあり」
        aplngRunSotsu = P_CON_SOTSU_CREATED
    Case SQL_DATA_NONE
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
    
    afCheckExistConnectedData_FTP_ByKigyo = True

End Function

Function afCheckExistConnectedData_AirTriq()
'************************************************************************
'*  関数名      : afCheckExistConnectedData_AirTriq
'*  機能概要    : 既に疎通済みか（AirTriqデータが作成済みか）確認
'*  引数        : vstrUserID    ：ログインユーザーID
'*              : vstrPassword  ：パスワード
'*              : vstrServerPath：接続後ホームからのフォルダ相対パス
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afCheckExistConnectedData_AirTriq = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT TOP 1 * "
    xSql = xSql & "FROM Z_AirTriq管理対象 WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "  [企業CD] = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    xSql = xSql & "  AND [店舗CD] = ? "
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    xSql = xSql & "  AND [処理ｸﾞﾙｰﾌﾟ] IN (11, 12, 13) "

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afCheckExistConnectedData_AirTriq(tourokuLoad_meisai.asp)")

    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '疎通情報セット「すでにあり」
        aplngRunSotsu = P_CON_SOTSU_CREATED
    Case SQL_DATA_NONE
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
    
    afCheckExistConnectedData_AirTriq = True
End Function


Function afCheckExistConnectedData_WithCopy()
'************************************************************************
'*  関数名      : afCheckExistConnectedData_WithCopy
'*  機能概要    : 既に疎通済みか（FTP/AirTriqのデータが作成済みか）確認、一括複写用
'*  引数        : vstrUserID    ：ログインユーザーID
'*              : vstrPassword  ：パスワード
'*              : vstrServerPath：接続後ホームからのフォルダ相対パス
'*  戻り値      : True:正常時、False:異常時
'*  備考        : AirTriqは考慮外（一括複写ではAirTriqのデータは作り直さない）
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 20.10.13 No.182 POSCUBE日報とASPIT日報の差異解消の改修（s-1077） by 松尾
'************************************************************************

    afCheckExistConnectedData_WithCopy = False

    '一括複写ではコピー時に「経路」が一致していれば作り直さない
    '企業、店舗、経路単位で「すでにある設定内容」は優先する

    If aplngKeiroCd <> 0 Then
        If cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_TSUSHIN, 0)) = P_CON_TSUSHIN_FTP Then
            If cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_CONFIG, 0)) = P_CON_CONFIG_BY_TENPO Then
                If Not(afCheckExistConnectedData_FTP_ByTenpo_WithCopy()) Then
                    Exit Function
                End If
            ElseIf cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_CONFIG, 0)) = P_CON_CONFIG_BY_KIGYO Then
                If Not(afCheckExistConnectedData_FTP_ByKigyo_WithCopy()) Then
                    Exit Function
                End If
            End If
        End If
    End If
    afCheckExistConnectedData_WithCopy = True
End Function


Function afCheckExistConnectedData_FTP_ByTenpo_WithCopy()
'************************************************************************
'*  関数名      : afCheckExistConnectedData_FTP_ByTenpo_WithCopy
'*  機能概要    : 既に疎通済みか（FTPデータが作成済みか）確認（店舗単位）、一括複写分
'*  引数        : vstrUserID    ：ログインユーザーID
'*              : vstrPassword  ：パスワード
'*              : vstrServerPath：接続後ホームからのフォルダ相対パス
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afCheckExistConnectedData_FTP_ByTenpo_WithCopy = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT TOP 1 * "
    xSql = xSql & "FROM MNT_FTP接続管理 WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "  [企業CD] = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    xSql = xSql & "  AND [店舗CD] = ? "
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    xSql = xSql & "  AND [経路CD] = ? "
    Call xParameterList.AddNumeric(aplngKeiroCd, 3, 0)      '経路CD, numeric(3, 0)

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afCheckExistConnectedData_FTP_ByTenpo_WithCopy(tourokuLoad_meisai.asp)")

    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '疎通情報セット「すでにあり」
        aplngRunSotsu = P_CON_SOTSU_CREATED
    Case SQL_DATA_NONE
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
    
    afCheckExistConnectedData_FTP_ByTenpo_WithCopy = True

End Function

Function afCheckExistConnectedData_FTP_ByKigyo_WithCopy()
'************************************************************************
'*  関数名      : afCheckExistConnectedData_FTP_ByKigyo_WithCopy
'*  機能概要    : 既に疎通済みか（FTPデータが作成済みか）確認（企業単位単位）、一括複写用
'*  引数        : vstrUserID    ：ログインユーザーID
'*              : vstrPassword  ：パスワード
'*              : vstrServerPath：接続後ホームからのフォルダ相対パス
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afCheckExistConnectedData_FTP_ByKigyo_WithCopy = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT TOP 1 * "
    xSql = xSql & "FROM MNT_FTP接続管理 WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "  [企業CD] = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    xSql = xSql & "  AND [店舗CD] = 0 "
    xSql = xSql & "  AND [経路CD] = ? "
    Call xParameterList.AddNumeric(aplngKeiroCd, 3, 0)      '経路CD, numeric(3, 0)

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afCheckExistConnectedData_FTP_ByKigyo_WithCopy(tourokuLoad_meisai.asp)")

    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '疎通情報セット「すでにあり」
        aplngRunSotsu = P_CON_SOTSU_CREATED
    Case SQL_DATA_NONE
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
    
    afCheckExistConnectedData_FTP_ByKigyo_WithCopy = True

End Function


Function afDeleteMasterNECI()
'************************************************************************
'*  関数名      : afDeleteMasterNECI()
'*  機能概要    : M_NECIﾃﾞｰﾀ取込管理削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteMasterNECI = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [M_NECIﾃﾞｰﾀ取込管理] "
    xSql = xSql & " WHERE "
    xSql = xSql & "       [企業CD] = ? "
    xSql = xSql & "   AND [店舗CD] = ? "

    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteMasterNECI(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteMasterNECI = True
    Case Else
        'SQL_NG
        afDeleteMasterNECI = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
End Function


Function afDeleteMasterCXDHenkan()
'************************************************************************
'*  関数名      : afDeleteMasterCXDHenkan()
'*  機能概要    : M_ｼｽﾃﾑ連携企業変換の削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteMasterCXDHenkan = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [M_ｼｽﾃﾑ連携企業変換] "
    xSql = xSql & " WHERE "
    xSql = xSql & "       [ASPIT企業CD] = ? "
    xSql = xSql & "   AND [ASPIT店舗CD] = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    xSql = xSql & "   AND [POS区分] = ? "
    Call xParameterList.AddNumeric(aplngPosType_Old, 1, 0)  'POS区分, numeric(1, 0)

    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteMasterCXDHenkan(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteMasterCXDHenkan = True
    Case Else
        'SQL_NG
        afDeleteMasterCXDHenkan = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
End Function


Function afDeleteMasterTanmatsuHenkan()
'************************************************************************
'*  関数名      : afDeleteMasterTanmatsuHenkan()
'*  機能概要    : M_端末番号企業店舗変換の削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteMasterTanmatsuHenkan = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [M_端末番号企業店舗変換] "
    xSql = xSql & " WHERE "
    xSql = xSql & "       [ASPIT企業CD] = ? "
    xSql = xSql & "   AND [ASPIT店舗CD] = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)

    '１店舗１設定（全店設定以外）なので、POS種別を絞るのは店舗＝０のときのみ
    If aplngTenpoCd = 0 Then
        xSql = xSql & "   AND [POS種別] = ? "
        Call xParameterList.AddNumeric(aplngPosType_Old, 2, 0)      'POS種別, numeric(2, 0)
    End If 
       
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteMasterTanmatsuHenkan(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteMasterTanmatsuHenkan = True
    Case Else
        'SQL_NG
        afDeleteMasterTanmatsuHenkan = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
End Function

Function afDeleteMasterKanri()
'************************************************************************
'*  関数名      : afDeleteMasterKanri()
'*  機能概要    : M_売上ﾃﾞｰﾀ取込管理削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteMasterKanri = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [M_売上ﾃﾞｰﾀ取込管理] "
    xSql = xSql & " WHERE "
    xSql = xSql & "       [企業CD] = ? "
    xSql = xSql & "   AND [店舗CD] = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)

    '１店舗１設定（全店設定以外）なので、POS種別を絞るのは店舗＝０のときのみ
    If aplngTenpoCd = 0 Then
        xSql = xSql & "   AND [POS種別] = ? "
        Call xParameterList.AddNumeric(aplngPosType_Old, 2, 0)      'POS種別, numeric(2, 0)
    End If 
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteMasterKanri(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteMasterKanri = True
    Case Else
        'SQL_NG
        afDeleteMasterKanri = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
End Function


Function afDeleteMasterFuka()
'************************************************************************
'*  関数名      : afDeleteMasterFuka()
'*  機能概要    : M_売上ﾃﾞｰﾀ取込管理_付加情報削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteMasterFuka = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [M_売上ﾃﾞｰﾀ取込管理_付加情報] "
    xSql = xSql & " WHERE "
    xSql = xSql & "       [企業CD] = ? "
    xSql = xSql & "   AND [店舗CD] = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    
    '１店舗１設定（全店設定以外）なので、POS種別を絞るのは店舗＝０のときのみ
    If aplngTenpoCd = 0 Then
        xSql = xSql & "   AND [POS種別] = ? "
        Call xParameterList.AddNumeric(aplngPosType_Old, 2, 0)      'POS種別, numeric(2, 0)
    End If 

    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteMasterFuka(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteMasterFuka = True
    Case Else
        'SQL_NG
        afDeleteMasterFuka = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
End Function


Function afDeleteMasterUriageKubun(byval vTargetTable)
'************************************************************************
'*  関数名      : afDeleteMasterUriageKubun()
'*  機能概要    : M_売上区分（無印、2）削除
'*  引数        : vTargetTable：テーブル指定（1：無印、2：2）
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afDeleteMasterUriageKubun = False
    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
    If vTargetTable = 2 Then
        xSql = xSql & "DELETE FROM [M_売上区分2] "
    Else 
        xSql = xSql & "DELETE FROM [M_売上区分] "
    End If
    xSql = xSql & " WHERE "
    xSql = xSql & "       [企業CD] = ? "
    xSql = xSql & "   AND [店舗CD] = ? "

    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteMasterUriageKubun(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteMasterUriageKubun = True
    Case Else
        'SQL_NG
        afDeleteMasterUriageKubun = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
End Function


Function afDeleteMasterUriageRenkei()
'************************************************************************
'*  関数名      : afDeleteMasterUriageRenkei()
'*  機能概要    : M_売上区分連携削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteMasterUriageRenkei = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [M_売上区分連携] "
    xSql = xSql & " WHERE "
    xSql = xSql & "       [企業CD] = ? "
    xSql = xSql & "   AND [店舗CD] = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    
    '１店舗１設定（全店設定以外）なので、POS種別を絞るのは店舗＝０のときのみ
    If aplngTenpoCd = 0 Then
        xSql = xSql & "   AND [POS種別] = ? "
        Call xParameterList.AddNumeric(aplngPosType_Old, 2, 0)      'POS種別, numeric(2, 0)
    End If 

    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteMasterUriageRenkei(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteMasterUriageRenkei = True
    Case Else
        'SQL_NG
        afDeleteMasterUriageRenkei = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
End Function

Function afDeleteMasterNebikiKubun(byval vTargetTable)
'************************************************************************
'*  関数名      : afDeleteMasterNebikiKubun()
'*  機能概要    : M_値引区分（無印、2）削除
'*  引数        : vTargetTable：テーブル指定（1：無印、2：2）
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afDeleteMasterNebikiKubun = False
    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
    If vTargetTable = 2 Then
        xSql = xSql & "DELETE FROM [M_値引区分2] "
    Else 
        xSql = xSql & "DELETE FROM [M_値引区分] "
    End If
    xSql = xSql & " WHERE "
    xSql = xSql & "       [企業CD] = ? "
    xSql = xSql & "   AND [店舗CD] = ? "

    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteMasterNebikiKubun(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteMasterNebikiKubun = True
    Case Else
        'SQL_NG
        afDeleteMasterNebikiKubun = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
End Function


Function afDeleteMasterNebikiRenkei()
'************************************************************************
'*  関数名      : afDeleteMasterNebikiRenkei()
'*  機能概要    : M_値引区分連携削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteMasterNebikiRenkei = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [M_値引区分連携] "
    xSql = xSql & " WHERE "
    xSql = xSql & "       [企業CD] = ? "
    xSql = xSql & "   AND [店舗CD] = ? "

    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteMasterNebikiRenkei(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteMasterNebikiRenkei = True
    Case Else
        'SQL_NG
        afDeleteMasterNebikiRenkei = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
End Function

Function afDeleteMasterTaxType()
'************************************************************************
'*  関数名      : afDeleteMasterTaxType()
'*  機能概要    : M_売上ﾃﾞｰﾀ取込_税種類設定 削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteMasterTaxType = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [M_売上ﾃﾞｰﾀ取込_税種類設定] "
    xSql = xSql & " WHERE "
    xSql = xSql & "       [企業CD] = ? "
    xSql = xSql & "   AND [店舗CD] = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    
    '１店舗１設定（全店設定以外）なので、POS種別を絞るのは店舗＝０のときのみ
    If aplngTenpoCd = 0 Then
        xSql = xSql & "   AND [POS種別] = ? "
        Call xParameterList.AddNumeric(aplngPosType_Old, 2, 0)      'POS種別, numeric(2, 0)
    End If 

    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteMasterTaxType(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteMasterTaxType = True
    Case Else
        'SQL_NG
        afDeleteMasterTaxType = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
End Function

Function afDeleteMasterFtpKanri_BeforeEditData()
'************************************************************************
'*  関数名      : afDeleteMasterFtpKanri_BeforeEditData()
'*  機能概要    : FTP情報削除（画面変更前の情報削除分）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteMasterFtpKanri_BeforeEditData = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT [設定単位] "
    xSql = xSql & "FROM [MNT_売上ﾃﾞｰﾀ取込集信経路] "
    xSql = xSql & "WHERE "
    xSql = xSql & "       [経路CD] = ? "
    Call xParameterList.AddNumeric(aplngKeiroCd_Old, 3, 0)              '経路CD（旧）  , numeric(3, 0)
    
    'DELETE実行
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afDeleteMasterFtpKanri_BeforeEditData(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '処理続行
    Case Else
        'NOTFOUND、SQL_NG
        afDeleteMasterFtpKanri_BeforeEditData = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        '終了（経路が取れないのはエラー）
        Exit Function
    End Select
    Set xParameterList = Nothing

    '設定単位が取れたら、その値に合わせて処理実施
    Select Case cLng(xDBResult.RecordTbl(0, 0))
        Case P_CON_CONFIG_BY_TENPO
            '店舗単位削除
            If Not(afDeleteMasterFtpKanri_ByTenpo()) Then
                Exit Function
            End If
        Case P_CON_CONFIG_BY_KIGYO
            '企業単位削除
            If Not(afDeleteMasterFtpKanri_BeforeEdit_ByKigyo()) Then
                Exit Function
            End If
        Case P_CON_CONFIG_NOT_SET
            '削除対象なし（FTPを設定しない経路）
        Case Else
            'エラー
            Exit Function
    End Select

    afDeleteMasterFtpKanri_BeforeEditData = True

End Function


Function afDeleteMasterFtpKanri_ByTenpo()
'************************************************************************
'*  関数名      : afDeleteMasterFtpKanri_ByTenpo()
'*  機能概要    : MNT_FTP接続管理に対するDELETE（店舗単位、変更前後関係なく同一処理）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************

    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    
    afDeleteMasterFtpKanri_ByTenpo = False
    
    For xIdx = 0 To 1
        Set xParameterList = New ParameterList
        'SQL文
        xSql = ""
        If xIdx = 0 Then
            xSql = xSql & "DELETE FROM [MNT_FTP接続管理] "
        Else
            xSql = xSql & "DELETE FROM [M_売上ﾃﾞｰﾀ取込_FTP保留] "
        End If
        xSql = xSql & "WHERE "
        xSql = xSql & "       [企業CD] = ? "
        xSql = xSql & "   AND [店舗CD] = ? "
        xSql = xSql & "   AND [経路CD] = ? "

        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)              '企業CD  , numeric(8, 0)
        Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)              '店舗CD  , numeric(4, 0)
        Call xParameterList.AddNumeric(aplngKeiroCd, 3, 0)              '経路CD  , numeric(3, 0)
    
        'DELETE実行
        Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteMasterFtpKanri_ByTenpo(default_vbsfunction.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
            '処理続行
        Case Else
            'SQL_NG
            afDeleteMasterFtpKanri_ByTenpo = False
            If xDBResult.IsSystemRetryPossible() Then
                aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                aplngResultCode = G_CON_RESULT_CODE_NG
            End If
        End Select
        Set xParameterList = Nothing
    Next

    afDeleteMasterFtpKanri_ByTenpo = True

End Function


Function afDeleteMasterFtpKanri_BeforeEdit_ByKigyo()
'************************************************************************
'*  関数名      : afDeleteMasterFtpKanri_BeforeEdit_ByKigyo()
'*  機能概要    : MNT_FTP接続管理に対するDELETE（企業単位、変更前情報での削除）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************

    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    
    afDeleteMasterFtpKanri_BeforeEdit_ByKigyo = False
    
    For xIdx = 0 To 1
        Set xParameterList = New ParameterList
        'SQL文
        xSql = ""
        If xIdx = 0 Then
            xSql = xSql & "DELETE FROM [MNT_FTP接続管理] "
        Else
            xSql = xSql & "DELETE FROM [M_売上ﾃﾞｰﾀ取込_FTP保留] "
        End If
        xSql = xSql & "WHERE "
        xSql = xSql & "       [企業CD] = ? "
        xSql = xSql & "   AND [店舗CD] = 0 "
        xSql = xSql & "   AND [経路CD] = ? "
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)              '企業CD  , numeric(8, 0)
        Call xParameterList.AddNumeric(aplngKeiroCd_Old, 3, 0)          '経路CD  , numeric(3, 0)

        '変更前のデータの削除は、「他に使っている店舗があるか」のチェックが必要
        xSql = xSql & "   AND NOT EXISTS ( "
        xSql = xSql & "         SELECT * FROM M_売上ﾃﾞｰﾀ取込管理_付加情報 TBL_付加 WITH(NOLOCK) "
        xSql = xSql & "         WHERE TBL_付加.[企業CD]  = ? "
        xSql = xSql & "           AND TBL_付加.[経路CD]  = ? "
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)              '企業CD  , numeric(8, 0)
        Call xParameterList.AddNumeric(aplngKeiroCd_Old, 3, 0)          '経路CD  , numeric(3, 0)
        xSql = xSql & "       ) "
        
        'DELETE実行
        Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteMasterFtpKanri_BeforeEdit_ByKigyo(default_vbsfunction.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
            '処理続行
        Case Else
            'SQL_NG
            afDeleteMasterFtpKanri_BeforeEdit_ByKigyo = False
            If xDBResult.IsSystemRetryPossible() Then
                aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                aplngResultCode = G_CON_RESULT_CODE_NG
            End If
        End Select
        Set xParameterList = Nothing
    Next

    afDeleteMasterFtpKanri_BeforeEdit_ByKigyo = True

End Function


Function afDeleteMasterFtpKanri_AfterEditData()
'************************************************************************
'*  関数名      : afDeleteMasterFtpKanri_AfterEditData()
'*  機能概要    : FTP情報削除（画面変更後の情報削除分）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteMasterFtpKanri_AfterEditData = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT [設定単位] "
    xSql = xSql & "FROM [MNT_売上ﾃﾞｰﾀ取込集信経路] "
    xSql = xSql & "WHERE "
    xSql = xSql & "       [経路CD] = ? "
    Call xParameterList.AddNumeric(aplngKeiroCd, 3, 0)              '経路CD, numeric(3, 0)
    
    'DELETE実行
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afDeleteMasterFtpKanri_AfterEditData(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '処理続行
    Case Else
        'NOTFOUND、SQL_NG
        afDeleteMasterFtpKanri_AfterEditData = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        '終了（経路が取れないのはエラー）
        Exit Function
    End Select
    Set xParameterList = Nothing

    '設定単位が取れたら、その値に合わせて処理実施
    Select Case cLng(xDBResult.RecordTbl(0, 0))
        Case P_CON_CONFIG_BY_TENPO
            If Not(afDeleteMasterFtpKanri_ByTenpo()) Then
                Exit Function
            End If
        Case P_CON_CONFIG_BY_KIGYO
            '企業単位の削除
            If Not(afDeleteMasterFtpKanri_AfterEdit_ByKigyo()) Then
                Exit Function
            End If
        Case P_CON_CONFIG_NOT_SET
            '削除対象なし（FTPを設定しない経路）
        Case Else
            'エラー
            Exit Function
    End Select

    afDeleteMasterFtpKanri_AfterEditData = True

End Function
    

Function afDeleteMasterFtpKanri_AfterEdit_ByKigyo()
'************************************************************************
'*  関数名      : afDeleteMasterFtpKanri_AfterEdit_ByKigyo()
'*  機能概要    : MNT_FTP接続管理に対するDELETE（店舗単位、変更前情報での削除）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 「削除」時は使用不可
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************

    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    
    afDeleteMasterFtpKanri_AfterEdit_ByKigyo = False

    For xIdx = 0 To 1
        Set xParameterList = New ParameterList
        'SQL文
        xSql = ""
        If xIdx = 0 Then
            xSql = xSql & "DELETE FROM [MNT_FTP接続管理] "
        Else
            xSql = xSql & "DELETE FROM [M_売上ﾃﾞｰﾀ取込_FTP保留] "
        End If
        xSql = xSql & "WHERE "
        xSql = xSql & "       [企業CD] = ? "
        xSql = xSql & "   AND [店舗CD] = 0 "
        xSql = xSql & "   AND [経路CD] = ? "
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)              '企業CD  , numeric(8, 0)
        Call xParameterList.AddNumeric(aplngKeiroCd, 3, 0)              '経路CD  , numeric(3, 0)

        '変更後のデータの削除はそのまま削除実施（事前に「更新か否か」の判定は必要）
        
        'DELETE実行
        Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteMasterFtpKanri_AfterEdit_ByKigyo(default_vbsfunction.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
            '処理続行
        Case Else
            'SQL_NG
            afDeleteMasterFtpKanri_AfterEdit_ByKigyo = False
            If xDBResult.IsSystemRetryPossible() Then
                aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                aplngResultCode = G_CON_RESULT_CODE_NG
            End If
        End Select
        Set xParameterList = Nothing
    Next

    afDeleteMasterFtpKanri_AfterEdit_ByKigyo = True

End Function


     
Function afDeleteMasterAirTriq()
'************************************************************************
'*  関数名      : afDeleteMasterAirTriq()
'*  機能概要    : Z_AirTriq管理対象に対するDELETE
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteMasterAirTriq = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [Z_AirTriq管理対象] "
    xSql = xSql & "WHERE "
    xSql = xSql & "       [処理ｸﾞﾙｰﾌﾟ] IN (11, 12, 13, 21, 22, 23) "                            '売上で使うグループに限定
    xSql = xSql & "  AND  [企業CD] = ? "
    xSql = xSql & "  AND  [店舗CD] = ? "

    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)                                          '企業CD          , numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)                                          '店舗CD          , numeric(4, 0)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteMasterAirTriq(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteMasterAirTriq = True
    Case Else
        'SQL_NG
        afDeleteMasterAirTriq = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing

End Function


Function afDeleteMasterAirTriq_Reserve()
'************************************************************************
'*  関数名      : afDeleteMasterAirTriq_Reserve()
'*  機能概要    : M_売上ﾃﾞｰﾀ取込_AirTriq保留に対するDELETE
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteMasterAirTriq_Reserve = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [M_売上ﾃﾞｰﾀ取込_AirTriq保留] "
    xSql = xSql & "WHERE "
    xSql = xSql & "       [処理ｸﾞﾙｰﾌﾟ] IN (11, 12, 13, 21, 22, 23) "                            '売上で使うグループに限定
    xSql = xSql & "  AND  [企業CD] = ? "
    xSql = xSql & "  AND  [店舗CD] = ? "

    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)                                          '企業CD          , numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)                                          '店舗CD          , numeric(4, 0)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteMasterAirTriq(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteMasterAirTriq_Reserve = True
    Case Else
        'SQL_NG
        afDeleteMasterAirTriq_Reserve = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing

End Function


Function afGetMinimumCountGroup()
'************************************************************************
'*  関数名      : afGetMinimumCountGroup()
'*  機能概要    : 使用対象の処理グループ取得
'*  引数        : 無し
'*  戻り値      : 0：ERROR、1～：処理グループの下１ケタ
'*  備考        : 下１桁（1, 2, 3）それぞれのカウント総数うち、使用数最小のものを取得する
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xBuffer

    afGetMinimumCountGroup = 0
    
    Set xParameterList = New ParameterList
    'SQL文(表示用リスト取得)
    xSql = ""
        xSql = xSql & " SELECT TOP 1 "
        xSql = xSql & "   処理ｸﾞﾙｰﾌﾟ"
        xSql = xSql & " FROM ("
        xSql = xSql & " SELECT"
        xSql = xSql & "   1 AS 処理ｸﾞﾙｰﾌﾟ"
        xSql = xSql & "   , COUNT(処理ｸﾞﾙｰﾌﾟ) AS 件数"
        xSql = xSql & " FROM Z_AirTriq管理対象 WITH(NOLOCK) "
        xSql = xSql & " WHERE"
        xSql = xSql & "   処理ｸﾞﾙｰﾌﾟ IN (11,21)"
        xSql = xSql & " UNION ALL"
        xSql = xSql & " SELECT"
        xSql = xSql & "   2 AS 処理ｸﾞﾙｰﾌﾟ"
        xSql = xSql & "   , COUNT(処理ｸﾞﾙｰﾌﾟ) AS 件数"
        xSql = xSql & " FROM Z_AirTriq管理対象 WITH(NOLOCK) "
        xSql = xSql & " WHERE"
        xSql = xSql & "   処理ｸﾞﾙｰﾌﾟ IN (12,22)"
        xSql = xSql & " UNION ALL"
        xSql = xSql & " SELECT"
        xSql = xSql & "   3 AS 処理ｸﾞﾙｰﾌﾟ"
        xSql = xSql & "   , COUNT(処理ｸﾞﾙｰﾌﾟ) AS 件数"
        xSql = xSql & " FROM Z_AirTriq管理対象 WITH(NOLOCK) "
        xSql = xSql & " WHERE"
        xSql = xSql & "   処理ｸﾞﾙｰﾌﾟ IN (13,23)"
        xSql = xSql & " ) TBL_UNION"
        xSql = xSql & " ORDER BY"
        xSql = xSql & "   件数 ASC"
        xSql = xSql & "   , 処理ｸﾞﾙｰﾌﾟ ASC"
    
    Set xBuffer = cfSelectArrayData(xSql, xParameterList, "afGetMinimumCountGroup(default_vbsfunction.asp)")
    
    Select Case xBuffer.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If xBuffer.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetMinimumCountGroup = xBuffer.RecordTbl(0, 0)

End Function


Function afCreateSql_LatestShushinInfo()
'************************************************************************
'*  関数名      : afCreateSql_ShushinSubQuery()
'*  機能概要    : 集信履歴（L_POS取込結果F）から最新の集信日時を求めるサブクエリ
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    afCreateSql_LatestShushinInfo = ""

    Dim xSql

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "    TBL_SUB.企業CD "
    xSql = xSql & "  , TBL_SUB.店舗CD "
    xSql = xSql & "  , TBL_SUB.POS種別 "
    xSql = xSql & "  , TBL_SUB.ﾒｰｶｰCD "
    xSql = xSql & "  , TBL_SUB.取込日時 "
    xSql = xSql & "FROM L_POS取込結果F TBL_SUB WITH(NOLOCK) "
    xSql = xSql & "INNER JOIN ( "
    xSql = xSql & "   SELECT "
    xSql = xSql & "      企業CD "
    xSql = xSql & "      , 店舗CD "
    xSql = xSql & "      , MAX(取込日時) AS 取込日時  "
    xSql = xSql & "    FROM L_POS取込結果F WITH(NOLOCK) "
    xSql = xSql & "    GROUP BY "
    xSql = xSql & "      企業CD "
    xSql = xSql & "      , 店舗CD "
    xSql = xSql & ") TBL_MAX "
    xSql = xSql & "ON  TBL_SUB.企業CD = TBL_MAX.企業CD "
    xSql = xSql & "AND TBL_SUB.店舗CD = TBL_MAX.店舗CD "
    xSql = xSql & "AND TBL_SUB.取込日時 = TBL_MAX.取込日時 "
    xSql = xSql & "GROUP BY "
    xSql = xSql & "    TBL_SUB.企業CD "
    xSql = xSql & "  , TBL_SUB.店舗CD "
    xSql = xSql & "  , TBL_SUB.POS種別 "
    xSql = xSql & "  , TBL_SUB.ﾒｰｶｰCD "
    xSql = xSql & "  , TBL_SUB.取込日時 "

    afCreateSql_LatestShushinInfo = xSql
End Function


Function afValidateTanmatsuNoJounalize(byVal vlngPosKigyoCd, byVal vstrTanmatsuNo)
'************************************************************************
'*  関数名      : Sub afValidateTanmatsuNoJounalize()
'*  機能概要    : 端末番号のValidation（重複チェック）振分処理
'*  引数        : byVal vstrTanmatsuNo チェック対象端末番号
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    afValidateTanmatsuNoJounalize = 1
    Select Case aplngPosType
        Case P_CON_POSTYPE_CXD
            afValidateTanmatsuNoJounalize = afValidateTanmatsuNo_CXDHenkan(vlngPosKigyoCd, vstrTanmatsuNo)
        Case P_CON_POSTYPE_DEJIJAPAN, P_CON_POSTYPE_AIRREG
            afValidateTanmatsuNoJounalize = afValidateTanmatsuNo_DejiJapan(vstrTanmatsuNo)
        Case Else
            afValidateTanmatsuNoJounalize = afValidateTanmatsuNo_TanmatsuHenkan(vstrTanmatsuNo)
    End Select

End Function


Function afValidateTanmatsuNo_CXDHenkan(byVal vlngPosKigyoCd, byVal vstrTanmatsuNo)
'************************************************************************
'*  関数名      : Sub afValidateTanmatsuNo_CXDHenkan()
'*  機能概要    : 端末番号のValidation（重複チェック／CXD）
'*  引数        : byVal vstrTanmatsuNo チェック対象端末番号
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xBuffer

    afValidateTanmatsuNo_CXDHenkan = 1

    '端末番号指定なしは、DBとの合致はないため重複無しで終了
    If vstrTanmatsuNo = "" Then
        afValidateTanmatsuNo_CXDHenkan = 0
        Exit Function
    End If
    'POS企業CD、端末番号が文字列の場合も、重複無しで終了
    If Not (IsNumeric(vlngPosKigyoCd)) Then
        afValidateTanmatsuNo_CXDHenkan = 0
        Exit Function
    End If
    If Not (IsNumeric(vstrTanmatsuNo)) Then
        afValidateTanmatsuNo_CXDHenkan = 0
        Exit Function
    End If
    
    Set xParameterList = New ParameterList
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT TOP 1 "
    xSql = xSql & "   企業CD"
    xSql = xSql & "   , 店舗CD"
    xSql = xSql & "   , ASPIT企業CD"
    xSql = xSql & "   , ASPIT店舗CD"
    xSql = xSql & " FROM"
    xSql = xSql & "   M_ｼｽﾃﾑ連携企業変換"
    xSql = xSql & " WHERE"
    xSql = xSql & "       企業CD = ?"
    xSql = xSql & "   AND 店舗CD = ?"
    xSql = xSql & "   AND NOT(ASPIT企業CD = ? AND ASPIT店舗CD = ?)"
    Call xParameterList.AddNumeric(vlngPosKigyoCd, 8, 0)    'POS企業CD       , numeric(8, 0)
    Call xParameterList.AddNumeric(cLng(vstrTanmatsuNo), 4, 0) 'POS店舗CD    , numeric(4, 0)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD          , numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD          , numeric(4, 0)
    
    Set xBuffer = cfSelectArrayData(xSql, xParameterList, "afValidateTanmatsuNo_CXDHenkan(default_vbsfunction.asp)")
    
    Select Case xBuffer.Code
    Case SQL_SUCCESS
        'HIT0件で無い場合はエラー（重複データあり）
        afValidateTanmatsuNo_CXDHenkan = 1
    Case SQL_DATA_NONE
        'HIT0件で「重複なし」＝正常
        afValidateTanmatsuNo_CXDHenkan = 0
    Case Else
        'SQL_NG
        If xBuffer.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
End Function


Function afValidateTanmatsuNo_DejiJapan(byVal vstrTanmatsuNo)
'************************************************************************
'*  関数名      : Sub afValidateTanmatsuNo_CXDHenkan()
'*  機能概要    : 端末番号のValidation（重複チェック／CXD）
'*  引数        : byVal vstrTanmatsuNo チェック対象端末番号
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xBuffer

    afValidateTanmatsuNo_DejiJapan = 1

    '端末番号指定なし（NULL設定）は、重複を許容するため正常終了
    If vstrTanmatsuNo = "" Then
        afValidateTanmatsuNo_DejiJapan = 0
        Exit Function
    End If
    
    Set xParameterList = New ParameterList
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT TOP 1 "
    xSql = xSql & "   企業CD"
    xSql = xSql & "   , 店舗CD"
    xSql = xSql & "   , POS企業CD"
    xSql = xSql & "   , 端末番号"
    xSql = xSql & "   , POS種別"
    xSql = xSql & " FROM"
    xSql = xSql & "   M_売上ﾃﾞｰﾀ取込管理 WITH(NOLOCK) "
    xSql = xSql & " WHERE"
    xSql = xSql & "       企業CD   = ?"
    xSql = xSql & "   AND POS種別  = ?"
    xSql = xSql & "   AND 端末番号 = ?"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD       , numeric(8, 0)
    Call xParameterList.AddNumeric(aplngPosType, 2, 0)      'POS種別      , numeric(2, 0)
    Call xParameterList.AddVarchar(vstrTanmatsuNo, 32)      'POS店舗CD（端末番号）, varchar(13, 0)

    xSql = xSql & "   AND NOT( "
    xSql = xSql & "             企業CD  = ? "
    xSql = xSql & "         AND POS種別 = ? "
    xSql = xSql & "         AND 店舗CD  = ? "
    xSql = xSql & "   )"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD          , numeric(8, 0)
    Call xParameterList.AddNumeric(aplngPosType, 2, 0)      'POS種別         , numeric(2, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD          , numeric(4, 0)
    
    Set xBuffer = cfSelectArrayData(xSql, xParameterList, "afValidateTanmatsuNo_DejiJapan(default_vbsfunction.asp)")
    
    Select Case xBuffer.Code
    Case SQL_SUCCESS
        'HIT0件で無い場合はエラー（重複データあり）
        afValidateTanmatsuNo_DejiJapan = 1
    Case SQL_DATA_NONE
        'HIT0件で「重複なし」＝正常
        afValidateTanmatsuNo_DejiJapan = 0
    Case Else
        'SQL_NG
        If xBuffer.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
End Function


Function afValidateTanmatsuNo_TanmatsuHenkan(byVal vstrTanmatsuNo)
'************************************************************************
'*  関数名      : Sub afValidateTanmatsuNo_TanmatsuHenkan()
'*  機能概要    : 端末番号のValidation（重複チェック／シャープ、FA）
'*  引数        : byVal vstrTanmatsuNo チェック対象端末番号
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xBuffer

    afValidateTanmatsuNo_TanmatsuHenkan = 1
    
    Set xParameterList = New ParameterList
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT TOP 1 "
    xSql = xSql & "   端末番号"
    xSql = xSql & "   , ASPIT企業CD"
    xSql = xSql & "   , ASPIT店舗CD"
    xSql = xSql & " FROM"
    xSql = xSql & "   M_端末番号企業店舗変換"
    xSql = xSql & " WHERE"
    xSql = xSql & "   POS種別 = ?"
    xSql = xSql & "   AND 端末番号 = ?"
    xSql = xSql & "   AND NOT(ASPIT企業CD = ? AND ASPIT店舗CD = ?)"
    Call xParameterList.AddNumeric(aplngPosType, 2, 0)      'POS種別         , numeric(2, 0)
    Call xParameterList.AddVarchar(vstrTanmatsuNo, 13)      '端末番号        , varchar(13)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD          , numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD          , numeric(4, 0)
    
    Set xBuffer = cfSelectArrayData(xSql, xParameterList, "afValidateTanmatsuNo_TanmatsuHenkan(default_vbsfunction.asp)")
    
    Select Case xBuffer.Code
    Case SQL_SUCCESS
        'HIT0件で無い場合はエラー（重複データあり）
        afValidateTanmatsuNo_TanmatsuHenkan = 1
    Case SQL_DATA_NONE
        'HIT0件で「重複なし」＝正常
        afValidateTanmatsuNo_TanmatsuHenkan = 0
    Case Else
        'SQL_NG
        If xBuffer.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
End Function

Function afValidatePosKigyoCdTanmatsuNo(byVal vstrPosKigyoCd, byVal vstrTanmatsuNo)
'************************************************************************
'*  関数名      : Sub afValidatePosKigyoCdTanmatsuNo()
'*  機能概要    : POS企業CD、端末番号のValidation（重複チェック／Airレジ）
'*  引数        : byVal vstrPosKigyoCd チェック対象POS企業CD
'*  備考        : 
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xBuffer

    afValidatePosKigyoCdTanmatsuNo = 1
    
    Set xParameterList = New ParameterList
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT TOP 1 "
    xSql = xSql & "   企業CD"
    xSql = xSql & "   , 店舗CD"
    xSql = xSql & "   , POS種別"
    xSql = xSql & "   , 端末番号"
    xSql = xSql & "   , POS企業CD"
    xSql = xSql & " FROM"
    xSql = xSql & "   M_売上ﾃﾞｰﾀ取込管理 WITH(NOLOCK) "
    xSql = xSql & " WHERE"
    xSql = xSql & "       POS種別  = ?"
    xSql = xSql & "   AND 端末番号 = ?"
    xSql = xSql & "   AND POS企業CD = ?"
    Call xParameterList.AddNumeric(aplngPosType, 2, 0)      'POS種別      , numeric(2, 0)
    Call xParameterList.AddVarchar(vstrTanmatsuNo, 32)      '端末番号     , varchar(32, 0)
    Call xParameterList.AddVarchar(vstrPosKigyoCd, 13)      'POS企業CD    , varchar(13, 0)

    xSql = xSql & "   AND NOT( "
    xSql = xSql & "             企業CD  = ? "
    xSql = xSql & "         AND POS種別 = ? "
    xSql = xSql & "         AND 店舗CD  = ? "
    xSql = xSql & "   )"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD          , numeric(8, 0)
    Call xParameterList.AddNumeric(aplngPosType, 2, 0)      'POS種別         , numeric(2, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD          , numeric(4, 0)

    Set xBuffer = cfSelectArrayData(xSql, xParameterList, "afValidatePosKigyoCdTanmatsuNo(default_vbsfunction.asp)")
    
    Select Case xBuffer.Code
    Case SQL_SUCCESS
        'HIT0件で無い場合はエラー（重複データあり）
        afValidatePosKigyoCdTanmatsuNo = 1
    Case SQL_DATA_NONE
        'HIT0件で「重複なし」＝正常
        afValidatePosKigyoCdTanmatsuNo = 0
    Case Else
        'SQL_NG
        If xBuffer.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
End Function



Function afGetWorkKanri()
'************************************************************************
'*  関数名      : afGetWorkKanri
'*  機能概要    : マスタのデータ取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 【修正POINT：実績項目追加】
'*                【修正POINT：詳細項目追加】
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.3.15  16_083 TECPOS客層別売上集信対応 by 八太
'*              : Rev 17.6.26  No.16_077 売上取込エラー改善（POSCUBE) by 吉村み
'*              : Rev 18.7.6   No.18_031 CXD値引連携、No.18_034 売上データDL②対応 by 八太
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'*              : Rev 20.10.13 No.182 POSCUBE日報とASPIT日報の差異解消の改修（s-1077） by 松尾
'*              : Rev 25.11.6  V2A9-1245 総売上金額算出方法の仕様改修について（s-1421） by 森口
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    
    afGetWorkKanri = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT  "
    xSql = xSql & "       [SessionID] "
    xSql = xSql & "      ,[作成日時] "
    xSql = xSql & "      ,[サーバー名] "
    xSql = xSql & "      ,[企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[POS種別] "
    xSql = xSql & "      ,[端末番号] "
    xSql = xSql & "      ,[POS企業CD] "
    xSql = xSql & "      ,[値引区分ﾏｽﾀ取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[売上区分ﾏｽﾀ取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[ﾒﾆｭｰﾏｽﾀ取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[ﾒﾆｭｰ部門ﾏｽﾀ取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[客層ﾏｽﾀ取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[ｸﾚｼﾞｯﾄ会社ﾏｽﾀ取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[ﾒﾆｭｰ別税ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[ﾒﾆｭｰ別単品値引ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[時間別税抜ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[時間別単品値引ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[時間別席料ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[時間別ｻｰﾋﾞｽ料ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[時間別値引ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[客層別税ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[客層別単品値引ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[客層別席料ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[客層別ｻｰﾋﾞｽ料ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[客層別値引ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[ﾁｹｯﾄ税抜ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[個別取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[個別企業受信ﾊﾟｽ] "
    xSql = xSql & "      ,[ﾃﾝﾎﾟｽﾌﾗｸﾞ] "
    xSql = xSql & "      ,[NECACT部門使用区分] "
    xSql = xSql & "      ,[時間別ﾒﾆｭｰ取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[INOUT取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[ﾃｲｸｱｳﾄ用ﾒﾆｭｰCD] "
    xSql = xSql & "      ,[ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換CD] "
    xSql = xSql & "      ,[ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換名称] "
    xSql = xSql & "      ,[営業日合算ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[店舗ﾒﾆｭｰ取込方法] "
    xSql = xSql & "      ,[個別結果送信ﾒｰﾙｱﾄﾞﾚｽ] "
    xSql = xSql & "      ,[上書ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[ﾒﾆｭｰﾏｽﾀ差分ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[NEC合計値引401取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[時間別取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[ﾒﾆｭｰ別取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[客層別取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[券売機設置台数] "
    xSql = xSql & "      ,[営業開始時刻] "
    xSql = xSql & "      ,[営業時刻区分] "
    xSql = xSql & "      ,[ﾒﾆｭｰCD取得元区分] "
    xSql = xSql & "      ,[ｻｰﾊﾞ優先ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[時間別客層取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[支払明細取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[値引明細取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[ﾁｹｯﾄ売上取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[ｸﾚｼﾞｯﾄ売上取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[取消明細取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[売上速報取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[TECﾌﾘｰ1集計区分] "
    xSql = xSql & "      ,[TECﾌﾘｰ2集計区分] "
    xSql = xSql & "      ,[TECﾌﾘｰ3集計区分] "
    xSql = xSql & "      ,[TECﾒﾆｭｰ別ﾌﾘｰ集計区分] "
    xSql = xSql & "      ,[TEC売上税抜計算] "
    xSql = xSql & "      ,[TEC売上税抜計算端数処理区分] "
    xSql = xSql & "      ,[poscube軽減税率対応ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[項目説明] "
    xSql = xSql & "      ,[消費税端数処理] "
    xSql = xSql & "      ,[ﾏｽﾀﾃﾞｰﾀ連携済ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[売上日判断基準日時] "
    xSql = xSql & "      ,[売上ﾁｹｯﾄﾏｽﾀ取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[ﾒﾆｭｰｸﾞﾙｰﾌﾟﾏｽﾀ取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[日報単品値割引ﾌﾗｸﾞ] "
    xSql = xSql & "  FROM [WM_売上ﾃﾞｰﾀ取込管理] WITH(NOLOCK) "
    xSql = xSql & "  WHERE"
    xSql = xSql & "       [SessionID] = ? "
    xSql = xSql & "   AND [作成日時] = ? "
    xSql = xSql & "   AND [サーバー名] = ? "
    xSql = xSql & "   AND [企業CD] = ? "
    xSql = xSql & "   AND [店舗CD] = ? "
    xSql = xSql & "   AND [POS種別] = ? "

    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    Call xParameterList.AddNumeric(aplngPosType, 2, 0)      'POS種別, numeric(2, 0)
    
    Set apWorkKanri = cfSelectArrayData(xSql, xParameterList, "afGetWorkKanri(default_vbsfunction.asp)")

    Select Case apWorkKanri.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apWorkKanri.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetWorkKanri = True
    
End Function

Function afGetWorkFuka()
'************************************************************************
'*  関数名      : afGetWorkFuka
'*  機能概要    : マスタのデータ取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.5.11  No.16_099 売上速報対応（ASPIT標準）(s-597) by 吉村み
'*              : Rev 17.11.21 No.17_067 TEC_POS サーバ優先時の仕様変更(s-721) by 吉村み
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    
    afGetWorkFuka = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT  "
    xSql = xSql & "       [SessionID] "
    xSql = xSql & "      ,[作成日時] "
    xSql = xSql & "      ,[サーバー名] "
    xSql = xSql & "      ,[企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[POS種別] "
    xSql = xSql & "      ,[ﾒｰｶｰCD] "
    xSql = xSql & "      ,[POS機種名] "
    xSql = xSql & "      ,[経路CD] "
    xSql = xSql & "      ,[ﾛｸﾞｲﾝID] "
    xSql = xSql & "      ,[ﾊﾟｽﾜｰﾄﾞ] "
    xSql = xSql & "      ,[ﾌｫﾙﾀﾞﾊﾟｽ] "
    xSql = xSql & "      ,[店舗説明] "
    xSql = xSql & "      ,[集信終了日] "
    xSql = xSql & "      ,[速報ﾃﾞｰﾀ受信ﾊﾟｽ] "
    xSql = xSql & "      ,[ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ体系] "
    xSql = xSql & "      ,[ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ名称] "
    xSql = xSql & "      ,[ｻｰﾊﾞ優先ﾌﾗｸﾞ_原価] "
    xSql = xSql & "      ,[税種類設定ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[新税種類開始日] "
    xSql = xSql & "  FROM [WM_売上ﾃﾞｰﾀ取込管理_付加情報] WITH(NOLOCK) "
    xSql = xSql & "  WHERE"
    xSql = xSql & "       [SessionID] = ? "
    xSql = xSql & "   AND [作成日時] = ? "
    xSql = xSql & "   AND [サーバー名] = ? "
    xSql = xSql & "   AND [企業CD] = ? "
    xSql = xSql & "   AND [店舗CD] = ? "
    xSql = xSql & "   AND [POS種別] = ? "

    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    Call xParameterList.AddNumeric(aplngPosType, 2, 0)      'POS種別, numeric(2, 0)
    
    Set apWorkFuka = cfSelectArrayData(xSql, xParameterList, "afGetWorkFuka(default_vbsfunction.asp)")

    Select Case apWorkFuka.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apWorkFuka.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetWorkFuka = True
    
End Function


Sub asCreateHtml_SelectedTenpo()
'************************************************************************
'*  関数名      : asCreateHtml_SelectedTenpo()
'*  機能概要    : 経路画面の経路詳細情報表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    'ログインID、パスワード、サーバのフォルダを指定する個所を表示するか否かの設定
    Dim xstrHiddenLoginIDPass
    Dim xstrHiddenServerFolder

    Dim xstrLoginID
    Dim xstrPassword
    Dim xstrServerFolder
    Dim xlngFtpOrAirtriq

    xstrHiddenLoginIDPass      = "none;"
    xstrHiddenServerFolder     = "none;"

    xstrLoginID      = ""
    xstrPassword     = ""
    xstrServerFolder = ""
    xlngFtpOrAirtriq = -1

    If aplngKeiroCd <> 0 Then
        xlngFtpOrAirtriq = apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_TSUSHIN, 0)

        If apWorkFuka.RecordCnt <> 0 Then
            'レコード有り時しかRecordTblは見に行けないので、条件は２分割
            If cLng(apWorkFuka.RecordTbl(P_CON_IDX_WORKFUKA_KEIROCD, 0)) = cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_KEIROCD, 0)) Then
                xstrLoginID      = apWorkFuka.RecordTbl(P_CON_IDX_WORKFUKA_LOGINID, 0)
                xstrPassword     = apWorkFuka.RecordTbl(P_CON_IDX_WORKFUKA_PASSWORD, 0)
                xstrServerFolder = apWorkFuka.RecordTbl(P_CON_IDX_WORKFUKA_FOLDERPATH, 0)
            Else
                xstrLoginID      = apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_USERID, 0)
                xstrPassword     = apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_PASSWORD, 0)
                xstrServerFolder = apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_SERVERFOLDER, 0)
            End If
        Else
            xstrLoginID      = apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_USERID, 0)
            xstrPassword     = apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_PASSWORD, 0)
            xstrServerFolder = apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_SERVERFOLDER, 0)
        End If
        '置換（__KIGYOCD__）
        xstrServerFolder = afReplaceString(xstrServerFolder,      _     
                                            P_CON_FOLDER_KIGYOCD,  _
                                            cStr(aplngKigyoCd),    _
                                            cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_FOLDERCHANGEKIGYOCD, 0)), _
                                            8)
        '置換（__TENPOCD__）
        If aplngTenpoCd = 0 Then
            '全店設定の場合、「店舗０」のフォルダは不要
            xstrServerFolder = Replace(xstrServerFolder, P_CON_FOLDER_TENPOCD, "")
        Else
            xstrServerFolder = afReplaceString(xstrServerFolder,      _
                                                P_CON_FOLDER_TENPOCD,  _
                                                cStr(aplngTenpoCd),    _
                                                cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_FOLDERCHANGETENPOCD, 0)), _
                                                4)
        End If

        If cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_PUTGET, 0)) = 1 Then
            If cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_IDPASSCHANGEFLG, 0)) = 1 Then
                xstrHiddenLoginIDPass = "block;"
            End If
            If cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_SERVERFOLDERCHANGEFLG, 0)) = 1 Then
                xstrHiddenServerFolder = "block;"
            End If
        End If
    End If
    Call csOutputLogDebug("asCreateHtml_SelectedTenpo(default_vbsfunction.asp)", "aplngKeiroCd = " & aplngKeiroCd, agblnDebugMode)
    Call csOutputLogDebug("asCreateHtml_SelectedTenpo(default_vbsfunction.asp)", "xstrHiddenLoginIDPass = " & xstrHiddenLoginIDPass, agblnDebugMode)
    Call csOutputLogDebug("asCreateHtml_SelectedTenpo(default_vbsfunction.asp)", "xstrHiddenServerFolder = " & xstrHiddenServerFolder, agblnDebugMode)

        
    %>
            <table id="idtblLoginIdPass" class="tbl_radius tbl_border" style="width:75%; display:<% cwStr(xstrHiddenLoginIDPass) %>; "  >
                <%
            
                %>
                <tr>
                    <td class="cell_header" style="width:150px">ログインＩＤ</td>
                    <td class="cell_field">
                        <input type="text" maxlength="50" class="txtAlphabet" name="nameLoginID" id="idLoginID"  style="width:360px" value="<% cwStr(xstrLoginID) %>"/>
                    </td>
                </tr>
                <tr>
                    <td class="cell_header" style="width:150px">パスワード</td>
                    <td class="cell_field">
                        <input type="text" maxlength="50" class="txtAlphabet" name="namePassword" id="idPassword"  style="width:360px" value="<% cwStr(xstrPassword) %>"/>
                    </td>
                </tr>
            </table>
            <table id="idtblServerFolder" class="tbl_radius tbl_border" style="width:75%; display:<% cwStr(xstrHiddenServerFolder) %>;" >
                <tr>
                    <td class="cell_header" style="width:150px; height:50px">サーバフォルダパス<br />（相対パス）</td>
                    <td class="cell_field">
                        <input type="text" maxlength="100" class="txtAlphabet" name="nameServerFolder" id="idServerFolder"  style="width:95%" value="<% cwStr(xstrServerFolder) %>"/>
                    </td>
                </tr>
            </table>
            <input type="hidden" id="idKeiroFtpOrAirtriq" value="<% cwStr(xlngFtpOrAirtriq) %>" />

    <%
                            
End Sub

%>

<%
Sub asCreateHtml_RegistrationPos()
'************************************************************************
'*  関数名      : Sub asCreateHtml_ReceiveHistoryLayer()
'*  機能概要    : POS機種登録レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
<div id="divRegistrationPosLayer" class="PopupWrapper common_search_background PopupMargin">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
    <div class="divTitleBox1 divTitleBox1_ta">
        <div class="divTitleBox2 divTitleBox2_ta">
            <div class="divTitleBox3 divTextLeft">POS端末登録</div>
        </div>
    </div>
    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_RegistrationPos" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
        <div id="spanMessage_RegistrationPos" class="forMessage"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divMain_RegistrationPos" style="margin-top: 10px;">
    <form id="frmRegistrationPos" name="frmHistory">
        <div id="divVariableFieldPos">

        </div>
    </form>
    </div>
</div>

<%
End Sub
%>


<%
Function afCountTenpo_ConfigZentenElse(byVal vlngKigyoCd, byVal vlngPosType)
'************************************************************************
'*  関数名      : Sub afCountTenpo_ConfigZentenElse
'*  機能概要    : 当該企業配下に指定POS以外で「全店設定」があるかを確認
'*  引数        : ByVal vlngKigyoCd  : 対象企業CD
'*              : ByVal vlngPosType  : 除外とするPOS種別
'*  戻り値      : TRUE/FALSE
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afCountTenpo_ConfigZentenElse = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  COUNT(TBL_付加.店舗CD) AS 件数 "
    xSql = xSql & "FROM "
    xSql = xSql & "  M_売上ﾃﾞｰﾀ取込管理_付加情報 TBL_付加 WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "      TBL_付加.企業CD = ? "
    xSql = xSql & "  AND TBL_付加.店舗CD = 0 "
    xSql = xSql & "  AND TBL_付加.POS種別 <> ? "

    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)      '企業CD          , numeric(8, 0)
    Call xParameterList.AddNumeric(vlngPosType, 2, 0)      'POS種別         , numeric(2, 0)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afCountTenpo_ConfigZentenElse(default_vbsfunction.asp)")

    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngConfigZentenElse = CLng(xDBResult.FirstData)
        afCountTenpo_ConfigZentenElse = True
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

End Function
%>


<%
Function afCountTenpo_FollowZenten(byVal vlngKigyoCd, byVal vlngPosType)
'************************************************************************
'*  関数名      : Sub afCountTenpo_FollowZenten
'*  機能概要    : 全店準拠設定に配下の店舗があるかの確認
'*  引数        : ByVal vlngKigyoCd  : 対象企業CD
'*              : ByVal vlngPosType  : 対象POS種別
'*  戻り値      : TRUE/FALSE
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afCountTenpo_FollowZenten = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  COUNT(TBL_付加.店舗CD) AS 件数 "
    xSql = xSql & "FROM "
    xSql = xSql & "  M_売上ﾃﾞｰﾀ取込管理_付加情報 TBL_付加 WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "  NOT EXISTS "
    xSql = xSql & "  ( "
    Select Case aplngPosType
        Case P_CON_POSTYPE_CXD
            xSql = xSql & "  SELECT * FROM M_ｼｽﾃﾑ連携企業変換 TBL_管理 WITH(NOLOCK) " 
            xSql = xSql & "  WHERE  "
            xSql = xSql & "    TBL_管理.ASPIT企業CD = TBL_付加.企業CD "
            xSql = xSql & "    AND TBL_管理.ASPIT店舗CD = TBL_付加.店舗CD "
            xSql = xSql & "    AND TBL_管理.POS区分 = TBL_付加.POS種別 "
        Case P_CON_POSTYPE_SHARP, P_CON_POSTYPE_FOODADDRESS
            xSql = xSql & "  SELECT * FROM M_端末番号企業店舗変換 TBL_管理 WITH(NOLOCK) " 
            xSql = xSql & "  WHERE  "
            xSql = xSql & "    TBL_管理.ASPIT企業CD = TBL_付加.企業CD "
            xSql = xSql & "    AND TBL_管理.ASPIT店舗CD = TBL_付加.店舗CD "
            xSql = xSql & "    AND TBL_管理.POS種別 = TBL_付加.POS種別 "
        Case P_CON_POSTYPE_NECF1OLD
            xSql = xSql & "  SELECT * FROM M_NECIﾃﾞｰﾀ取込管理 TBL_管理 WITH(NOLOCK) " 
            xSql = xSql & "  WHERE  "
            xSql = xSql & "    TBL_管理.企業CD = TBL_付加.企業CD "
            xSql = xSql & "    AND TBL_管理.店舗CD = TBL_付加.店舗CD "
        Case Else
            xSql = xSql & "  SELECT * FROM M_売上ﾃﾞｰﾀ取込管理 TBL_管理 WITH(NOLOCK) " 
            xSql = xSql & "  WHERE  "
            xSql = xSql & "    TBL_管理.企業CD = TBL_付加.企業CD "
            xSql = xSql & "    AND TBL_管理.店舗CD = TBL_付加.店舗CD "
            xSql = xSql & "    AND TBL_管理.POS種別 = TBL_付加.POS種別 "
    End Select
    xSql = xSql & "  ) "
    xSql = xSql & "  AND TBL_付加.企業CD = ? "
    xSql = xSql & "  AND TBL_付加.POS種別 = ? "

    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)      '企業CD          , numeric(8, 0)
    Call xParameterList.AddNumeric(vlngPosType, 2, 0)      'POS種別         , numeric(2, 0)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afCountTenpo_FollowZenten(default_vbsfunction.asp)")

    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngFollowZentenOrNot = CLng(xDBResult.FirstData)
        afCountTenpo_FollowZenten = True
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

End Function
    
%>

<%
Function afMakefolderJounalize()
'************************************************************************
'*  関数名      : afMakefolderJounalize()
'*  機能概要    : フォルダ作成振り分け処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.5.11  No.16_099 売上速報対応（ASPIT標準）(s-597) by 吉村み
'************************************************************************

    afMakefolderJounalize = false
    If aplngKeiroCd = 0 Then
        '経路無し時は、フォルダ自体の作成も無し
        afMakefolderJounalize = true
        Exit Function
    End If
    Call csOutputLogDebug("asMakeBaseInformation(default_vbsfunction.asp)", "フォルダ作成ふりわけ判定（PUTGET、TSUSHIN）:" & apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_PUTGET, 0) & "、" & apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_TSUSHIN, 0), agblnDebugMode)

    'AirTriqでGETしにいく場合、ローカルにもフォルダを用意する
    If cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_PUTGET, 0)) = P_CON_PUTGETTYPE_GET And _
       cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_TSUSHIN, 0)) = P_CON_TSUSHIN_AIRTRIQ Then

        'AirTriqの場合
        If Not afMakeFolder_AirTriq() Then
            Exit Function
        End If
    Else
        If cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_PUTGET, 0)) = P_CON_PUTGETTYPE_GET And _
           cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_TSUSHIN, 0)) = P_CON_TSUSHIN_FTP Then
            'FTPのGetしにいく場合
            If Not afMakeFolder_FTPGet() Then
                Exit Function
            End If
        ElseIf cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_PUTGET, 0)) = P_CON_PUTGETTYPE_PUT Then
            'FTPのPutしてもらう場合
            '基本フォルダの作成
            If Not afMakeFolder_BasePath() Then
                Exit Function
            End If
            '個別フォルダ（個別企業受信パス）の作成
            If Not afMakeFolder_KobetsuPath() Then
                Exit Function
            End If
            '速報フォルダ（速報データ受信パス）の作成
            If Not afMakeFolder_SokuhouPath() Then
                Exit Function
            End If
        End If

    End If
    afMakefolderJounalize = true

End Function

Function afMakeFolder_AirTriq()
'************************************************************************
'*  関数名      : afMakeFolder_AirTriq()
'*  機能概要    : AirTriqのローカルフォルダ作成処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xstrPath
    Dim xstrLocalPath

    afMakeFolder_AirTriq = false
    If aplngTenpoCd = 0 Then
        '全店設定（店舗0）の場合は、ファイルパスに「0」は不要
        xstrLocalPath = cStr(aplngKigyoCd)
    Else
        xstrLocalPath = cStr(aplngKigyoCd) & "\" & cStr(aplngTenpoCd)
    End If

    '[master]の作成
    xstrPath = P_CON_AIRTRIQ_LOCALPATH_MASTER & xstrLocalPath 
    Call asCheckAndMakeFolder(xstrPath)

    '[localdata]の作成
    xstrPath = P_CON_AIRTRIQ_LOCALPATH_LOCALDATA & xstrLocalPath 
    Call asCheckAndMakeFolder(xstrPath)

    afMakeFolder_AirTriq = true

End Function

Function afMakeFolder_FTPGet()
'************************************************************************
'*  関数名      : afMakeFolder_FTPGet()
'*  機能概要    : FTPGet時のフォルダの作成処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xstrPath
    afMakeFolder_FTPGet = false

    If apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_LOCALFOLDER, 0) <> "" Then
        xstrPath = apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_LOCALFOLDER, 0)
        xstrPath = afReplaceString(xstrPath,      _     
                                   P_CON_FOLDER_KIGYOCD,  _
                                   cStr(aplngKigyoCd),    _
                                   cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_LOCALFOLDERCHANGEKIGYOCD, 0)), _
                                   8)
        If aplngTenpoCd = 0 Then
            '全店設定の場合、「店舗０」のフォルダは不要
            xstrPath = Replace(xstrPath, P_CON_FOLDER_TENPOCD, "")
        Else
            xstrPath = afReplaceString(xstrPath,      _     
                                       P_CON_FOLDER_TENPOCD,  _
                                       cStr(aplngTenpoCd),    _
                                       cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_LOCALFOLDERCHANGETENPOCD, 0)), _
                                       4)
        End If
        Call asCheckAndMakeFolder(xstrPath)
    End If
    afMakeFolder_FTPGet = true

End Function


Function afMakeFolder_BasePath()
'************************************************************************
'*  関数名      : afMakeFolder_BasePath()
'*  機能概要    : 基本フォルダの作成処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xstrPath
    afMakeFolder_BasePath = false

    If apSelectedKeiro.RecordTbl(P_CON_IDX_KEIROSOKAN_BASE_PATH, 0) <> "" Then
        xstrPath = apSelectedKeiro.RecordTbl(P_CON_IDX_KEIROSOKAN_BASE_PATH, 0)
        xstrPath = afReplaceString(xstrPath,      _     
                                   P_CON_FOLDER_KIGYOCD,  _
                                   cStr(aplngKigyoCd),    _
                                   cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIROSOKAN_BASE_KIGYOSWAPCD, 0)), _
                                   8)
        xstrPath = afReplaceString(xstrPath,      _     
                                   P_CON_FOLDER_TENPOCD,  _
                                   cStr(aplngTenpoCd),    _
                                   cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIROSOKAN_BASE_TENPOSWAPCD, 0)), _
                                   4)
        Call asCheckAndMakeFolder(xstrPath)
    End If
    afMakeFolder_BasePath = true

End Function

Function afMakeFolder_KobetsuPath()
'************************************************************************
'*  関数名      : afMakeFolder_KobetsuPath()
'*  機能概要    : 個別フォルダ（個別企業受信パス）の作成処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xstrPath
    afMakeFolder_KobetsuPath = false

    If apSelectedKeiro.RecordTbl(P_CON_IDX_KEIROSOKAN_EACH_PATH, 0) <> "" Then
        xstrPath = apSelectedKeiro.RecordTbl(P_CON_IDX_KEIROSOKAN_EACH_PATH, 0)
        xstrPath = afReplaceString(xstrPath,      _     
                                   P_CON_FOLDER_KIGYOCD,  _
                                   cStr(aplngKigyoCd),    _
                                   cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIROSOKAN_EACH_KIGYOSWAPCD, 0)), _
                                   8)
        xstrPath = afReplaceString(xstrPath,      _     
                                   P_CON_FOLDER_TENPOCD,  _
                                   cStr(aplngTenpoCd),    _
                                   cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIROSOKAN_EACH_TENPOSWAPCD, 0)), _
                                   4)
        Call asCheckAndMakeFolder(xstrPath)
    End If
    afMakeFolder_KobetsuPath = true

End Function

Function afMakeFolder_SokuhouPath()
'************************************************************************
'*  関数名      : afMakeFolder_SokuhouPath()
'*  機能概要    : 速報フォルダ（速報データ受信パス）の作成処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 17.5.11  No.16_099 売上速報対応（ASPIT標準）(s-597) by 吉村み
'************************************************************************
    Dim xstrPath
    afMakeFolder_SokuhouPath = false

    '速報を取り込む店舗のみフォルダを作成
    If apSelectedKeiro.RecordTbl(P_CON_IDX_KEIROSOKAN_SOKUHOU_PATH, 0) <> "" And apblnUriageSokuhouTorikomiFlg Then
        Call asMakeSokuhouDataPath(xstrPath,aplngKigyoCd,aplngTenpoCd,apSelectedKeiro)
        Call asCheckAndMakeFolder(xstrPath)
    End If
    afMakeFolder_SokuhouPath = true

End Function

Sub asCheckAndMakeFolder(byval vstrPath)
'************************************************************************
'*  関数名      : asCheckAndMakeFolder()
'*  機能概要    : フォルダの存在チェックおよび作成の実処理
'*  引数        : byval vstrPath：作成対象ファイルパス
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************

    Dim xobjFSO
    Dim xobjTST
    Dim wshShell

    Dim xstrPath
    Dim xarrPathSplit
    Dim xstrMkdirPath
    Dim xstrCopySourceFilePath
    Dim xstrCopyTargetFilePath
    Dim xIdx

    Const P_CON_MDRIVE_UPPER = "M:\"
    Const P_CON_MDRIVE_LOWER = "m:\"

On Error Resume Next

    'FTP実行ファイル作成
    Set xobjFSO = CreateObject("Scripting.FileSystemObject")

    'ファイルパス「/」を「\」に置き換え
    xstrPath = Replace(vstrPath, "/", "\")
    'ファイルパス「m:\」を「M:\」に置き換え
    xstrPath = Replace(xstrPath, P_CON_MDRIVE_LOWER, P_CON_MDRIVE_UPPER)
    '先頭に「M:\」がなければ付加（DB定義では「M:\」を付けないパス指定のPOS種別・経路ありのため）
    If Mid(xstrPath, 1, 3) <> P_CON_MDRIVE_UPPER Then
        xstrPath = P_CON_MDRIVE_UPPER & xstrPath
    End If
    
    xarrPathSplit = Split(xstrPath, "\")

    xstrCopySourceFilePath = P_CON_PHISICAL_PATH & "\FTP_Uriage\template\ftpcmd.txt"
    xstrCopyTargetFilePath = P_CON_PHISICAL_PATH & "\FTP_Uriage\runfile\ftpcmd_" & cStr(aplngPosType) & "_" & apstrSessionId & "_" & apstrServerName &".txt"

    Call csOutputLogDebug("asCheckAndMakeFolder(default_vbsfunction.asp)", "FTP用ファイル作成：…" & xstrCopyTargetFilePath, agblnDebugMode)

    Call xobjFSO.CopyFile(xstrCopySourceFilePath, xstrCopyTargetFilePath, False)
    Set xobjTST = xobjFSO.OpenTextFile(xstrCopyTargetFilePath, 8)

    xstrMkdirPath = ""
    xobjTST.WriteLine("cd " & xarrPathSplit(1))
    For xIdx = 2 To UBound(xarrPathSplit)
        '「M:\????」部分は飛ばす（実質3つ目のSPLITから実施）
        If xstrMkdirPath <> "" Then
            xstrMkdirPath = xstrMkdirPath & "\"
        End If
        xstrMkdirPath = xstrMkdirPath & xarrPathSplit(xIdx)
        Call xobjTST.WriteLine("mkdir " & xstrMkdirPath)
    Next 
    Call xobjTST.WriteLine("bye")
    Call csOutputLogDebug("asCheckAndMakeFolder(default_vbsfunction.asp)", "FTP用ファイル追記：…" & xstrCopyTargetFilePath, agblnDebugMode)

    'FTP実施
	Set wshShell = Server.CreateObject("WScript.Shell")
	'バッチ起動
    Dim vret
    vret = wshShell.Run("ftp -s:" & xstrCopyTargetFilePath, 0, true) 
    Call csOutputLogDebug("asCheckAndMakeFolder(default_vbsfunction.asp)", "WSH（FTPのMKDIR）のリターンステータス…" & vret, agblnDebugMode)
	Set wshShell = Nothing
    Set xobjTST = Nothing

    Call xobjFSO.DeleteFile(xstrCopyTargetFilePath)
    Set xobjFSO = Nothing

End Sub

Sub asMakeSokuhouDataPath(ByRef rstrPath,ByVal vKigyoCD,ByVal vTenpoCD,ByVal vSelectedKeiro)
'************************************************************************
'*  関数名      : asMakeSokuhouDataPath()
'*  機能概要    : 速報データフォルダパスの生成処理
'*  引数        : ByRef rstrPath:速報データフォルダパス(OUT)
'*              : ByVal vKigyoCD:企業CD(IN)
'*              : ByVal vTenpoCD:店舗CD(IN)
'*              : ByVal vSelectedKeiro:選択経路情報(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 選択経路情報は"afGetSelectedKeiro"の関数で常に1件取得するため配列の先頭から情報を取得
'*  更新履歴    : Rev 17.5.11  No.16_099 売上速報対応（ASPIT標準）(s-597) by 吉村み
'************************************************************************

    rstrPath = vSelectedKeiro.RecordTbl(P_CON_IDX_KEIROSOKAN_SOKUHOU_PATH, 0)
    rstrPath = afReplaceString(rstrPath,      _     
                                P_CON_FOLDER_KIGYOCD,  _
                                cStr(vKigyoCD),    _
                                cLng(vSelectedKeiro.RecordTbl(P_CON_IDX_KEIROSOKAN_SOKUHOU_KIGYOSWAPCD, 0)), _
                                8)
    rstrPath = afReplaceString(rstrPath,      _     
                                P_CON_FOLDER_TENPOCD,  _
                                cStr(vTenpoCD),    _
                                cLng(vSelectedKeiro.RecordTbl(P_CON_IDX_KEIROSOKAN_SOKUHOU_TENPOSWAPCD, 0)), _
                                4)
End Sub
%>