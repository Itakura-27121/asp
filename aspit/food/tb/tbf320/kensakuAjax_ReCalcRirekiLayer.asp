<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tbf320/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_ReCalcRirekiLayer.asp
'*  機能概要    : 再計算実行履歴のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If
    Dim apblnReDisplayFlg '履歴レイヤ再表示フラグ
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    agstrLogName                = apRequestDataMap.GetStr("strLogName")
    aplngFcMode                 = apRequestDataMap.GetLng("idSelect_Common_Mode", G_CON_FC_MODE_NORMAL)
    apblnReDisplayFlg = False
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    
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
    Call asCreateHtml_ReCalcRirekiLayer()
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    
    '再実行履歴データを取得
    If Not afGetRecalcRirekiMeisai() Then
        Exit Sub
    End If
    
End Sub

Function afGetRecalcRirekiMeisai() 
'************************************************************************
'*  関数名      : Function afGetRecalcRirekiMeisai()
'*  機能概要    : 再実行履歴データを取得する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode

    afGetRecalcRirekiMeisai = False

    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & " SELECT TOP 10"
    xSql = xSql & " [開始日時]"
    xSql = xSql & ",[終了日時]"
    xSql = xSql & ",[実行ﾕｰｻﾞID]"
    xSql = xSql & ",[処理ｽﾃｰﾀｽ]"
    xSql = xSql & ",[対象月度]"
    xSql = xSql & ",[再計算実行対象]"
    xSql = xSql & ",[対象件数]"
    xSql = xSql & ",[処理件数]"
    xSql = xSql & ",[ｴﾗｰ件数]"
    xSql = xSql & ",[ID]"
    xSql = xSql & " FROM [L_違算人件費再計算] WITH(NOLOCK)"
    xSql = xSql & " WHERE [実行ﾕｰｻﾞ企業CD] = ?" 
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         'ﾛｸﾞｵﾝ企業CD, numeric(8, 0)
    If apblnIsTenpo Then
        xSql = xSql & " AND [実行ﾕｰｻﾞ店舗CD] = ?"
        Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)     'ﾛｸﾞｵﾝ店舗CD, numeric(4, 0)
    End If
    If aplngFcMode = G_CON_FC_MODE_SEE Then
        xSql = xSql & " AND [実行ﾕｰｻﾞ店舗CD] = ?"
        xSql = xSql & " AND [実行ﾕｰｻﾞID] = ?"
        Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)     'ﾛｸﾞｵﾝ店舗CD, numeric(4, 0)
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)         'ﾛｸﾞｵﾝﾕｰｻﾞID, varchar(8)
    End If
    xSql = xSql & " ORDER BY ID DESC"

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apMeisaiCnt, apMeisaiTbl, "afGetRecalcRirekiMeisai(kensakuAjax_ReCalcRirekiLayer.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
    Case Else
        'SQL_NG
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)

        Set xParameterList = Nothing
        Exit Function
    End Select

    afGetRecalcRirekiMeisai = True
End Function


Sub asCreateHtml_ReCalcRirekiLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_ReCalcRirekiLayer()
'*  機能概要    : 再計算実行履歴レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim xIdx
%>

    <form id="frmReCalcRireki" name="frmReCalcRireki">
        <label class="right">直近の10件のみ表示</label><br />
        <table class="tbl_radius tbl_shadow tbl_border">

<%
    If apMeisaiCnt > 0 Then
        Call asCreateHtml_ReCalcRirekiLayer_Header()

        For xIdx = 0 To apMeisaiCnt - 1 
            Call asCreateHtml_ReCalcRirekiLayer_Meisai(xIdx)
        Next
    End If
%>
        </table>
    </form>


<% Call csWriteHiddenHtml("hidResultCode_ReCalcRireki", "", aplngResultCode, agblnDebugMode) %>
<% Call csWriteHiddenHtml("hidReDisplayFlg", "", apblnReDisplayFlg, agblnDebugMode) %>

<%'ファイルダウンロード用フォーム%>
<form name="frmDownload" id="frmDownload" action="../tbf320/downloadFile_ReCalcRireki.asp" method="post">
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden" name="hidLogName" id="hidLogName" value="<% = agstrLogName %>" />
    <input type="hidden" name="hidlngID" id="hidlngID"/> 
</form>
<%
End Sub

Sub asCreateHtml_ReCalcRirekiLayer_Header()
'************************************************************************
'*  関数名      : Sub asCreateHtml_ReCalcRirekiLayer_Header()
'*  機能概要    : 再計算実行履歴レイヤのHTMLを出力する(ヘッダ部)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
%>
    <tr>
        <td class="cell_header cell_center" width="130px" nowrap>再計算開始日時</td>
        <td class="cell_header cell_center" width="130px" nowrap>再計算終了日時</td>
        <td class="cell_header cell_center" width="100px" nowrap>実行ユーザ</td>
        <td class="cell_header cell_center" width="100px" nowrap>結果</td>
        <td class="cell_header cell_center" width="100px" nowrap>対象月度</td>
        <td class="cell_header cell_center" width="70px" nowrap>処理対象</td>
        <td class="cell_header cell_center" width="70px" nowrap>対象件数</td>
        <td class="cell_header cell_center" width="70px" nowrap>処理件数</td>
        <td class="cell_header cell_center" width="70px" nowrap>エラー件数</td>
        <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %> 
        <td class="cell_header cell_center" width="40px" nowrap>詳細</td>
        <% End If %>
    </tr>

<%
End Sub

Sub asCreateHtml_ReCalcRirekiLayer_Meisai(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_ReCalcRirekiLayer_Meisai()
'*  機能概要    : 再計算実行履歴レイヤのHTMLを出力する(明細部)
'*  引数        : vIdx:Index
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
%>
    <tr>
        <td class="cell_field cell_center" nowrap>
            <% cwStr(apMeisaiTbl(0 ,vIdx)) %>
        </td>
        <td class="cell_field cell_center" nowrap>
            <% cwStr(apMeisaiTbl(1 ,vIdx)) %>
        </td>
        <td class="cell_field cell_left" nowrap>
            <% cwStr(apMeisaiTbl(2 ,vIdx)) %>
        </td>
        <% 
        Select Case CLng(apMeisaiTbl(3 ,vIdx))
        Case P_CON_STATUS_SHOIRI_NONE
        %>
            <td class="cell_field cell_center font_blue" nowrap>未処理</td>
        <%
        Case P_CON_STATUS_PROCESSED
            apblnReDisplayFlg = True
        %>
            <td class="cell_field cell_center font_blue" nowrap>処理中</td>
        <%
        Case P_CON_STATUS_SHORI_END
        %>
            <td class="cell_field cell_center" nowrap>正常終了</td>
        <%
        Case P_CON_STATUS_DATA_NONE
        %>
            <td class="cell_field cell_center" nowrap>処理対象無し</td>
        <%
        Case P_CON_STATUS_DATA_ERROR
        %>
            <td class="cell_field cell_center font_red" nowrap>エラーデータあり</td>
        <%
        Case P_CON_STATUS_SHORI_ERROR
        %>
            <td class="cell_field cell_center font_red" nowrap>異常終了</td>
        <%
        End Select
        %>
        <td class="cell_field cell_left" nowrap>
            <% cwStr(Left(apMeisaiTbl(4 ,vIdx),4) & "年" & Mid(apMeisaiTbl(4 ,vIdx),6,2) & "月度") %>
        </td>
        <td class="cell_field cell_center" nowrap>
            <%
            Select Case CLng(apMeisaiTbl(5 ,vIdx))
            Case P_CON_MODE_RECALC_JINKENHI
                cwStr("人件費のみ")
            Case P_CON_MODE_RECALC_KOUTSUHI
                cwStr("交通費のみ")
            Case P_CON_MODE_RECALC_ALL
                cwStr("全て")
            End Select
            %>
        </td>
        <td class="cell_field cell_right" nowrap>
            <% cwStr(apMeisaiTbl(6 ,vIdx)) %>
        </td>
        <td class="cell_field cell_right" nowrap>
            <% cwStr(apMeisaiTbl(7 ,vIdx)) %>
        </td>
        <td class="cell_field cell_right" nowrap>
            <% cwStr(apMeisaiTbl(8 ,vIdx)) %>
        </td>
        <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %> 
        <td class="cell_field cell_center" nowrap>
            <% If CLng(apMeisaiTbl(3 ,vIdx)) >= P_CON_STATUS_SHORI_END  Then %>
            <img src="<% cwStr(G_CON_IMG_BTN_FILE) %>" class="img_button" alt="詳細" title="詳細"
                onclick="asDownloadFile(<% cwStr(CLng(apMeisaiTbl(9 ,vIdx))) %>);return false;"/>
            <% End If %>
        </td>
        <% End If %>
    </tr>
<%
End Sub



%>
