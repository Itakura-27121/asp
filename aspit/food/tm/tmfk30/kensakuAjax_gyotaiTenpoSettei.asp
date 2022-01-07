<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfk30/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_GyotaiTenpoSettei.asp
'*  機能概要    : 業態or店舗設定のAjax処理
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'*              : Rev 22.1.7   No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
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
    aplngGyotaiCode             = apRequestDataMap.GetLng("lngGyotaiCode", 0) 
    aplngTenpoCode              = apRequestDataMap.GetLng("lngTenpoCode", 0)
    apstrGyotaiTenpoName        = apRequestDataMap.GetStr("strGyotaiTenpoName")
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")

    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL

    '設定単位（業態or店舗)
    If aplngGyotaiCode = 0 Then 
        aplngSetteiTani = P_CON_SETTTEITANI_TENPO
    Else
        aplngSetteiTani = P_CON_SETTTEITANI_GYOTAI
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
        Call asCreateHtml_GyotaiTenpoSetteiMeisai()
    Else
        Call asCreateHtml_GyotaiTenpoSettei_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    

    If apstrSourceId = "" Then
        '--------------------------------------------------------
        ' 指定業態or店舗のM_生産時間帯を取得
        '--------------------------------------------------------
        If Not afGetSeisanJikantaiData() Then
            Exit Sub
        End If
    Else

    End If
    
End Sub


Function afGetSeisanJikantaiData()
'************************************************************************
'*  関数名      : Function afGetSeisanJikantaiData
'*  機能概要    : 指定業態or店舗のM_生産時間帯を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    
    afGetSeisanJikantaiData = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & " CASE WHEN [業態店舗設定].企業CD IS NULL THEN 0 ELSE 1 END "
    For xIdx = 1 To 9
        xSql = xSql & ",[業態店舗設定].[時間帯" & xIdx & "使用有無]"
        xSql = xSql & ",[業態店舗設定].[時間帯" & xIdx & "名称]"
        xSql = xSql & ",[企業基本設定].[時間帯" & xIdx & "開始時刻]"
        xSql = xSql & ",[企業基本設定].[時間帯" & xIdx & "終了時刻]"
        xSql = xSql & ",[企業基本設定].[時間帯" & xIdx & "名称]"
        xSql = xSql & ",[企業基本設定].[時間帯" & xIdx & "使用有無]"
    Next
    xSql = xSql & " FROM ("
    xSql = xSql & "   SELECT * FROM M_生産時間帯"
    xSql = xSql & "     WHERE 企業CD=?"
    xSql = xSql & "       AND 業態CD=0"
    xSql = xSql & "       AND 店舗CD=0"
    xSql = xSql & "   ) AS 企業基本設定"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)             '企業CD, numeric(8, 0)
    
    xSql = xSql & " LEFT JOIN (SELECT * FROM [M_生産時間帯]"
    xSql = xSql & " WHERE [M_生産時間帯].企業CD=?"
    xSql = xSql & "   AND [M_生産時間帯].業態CD=?"
    xSql = xSql & "   AND [M_生産時間帯].店舗CD=?"
    xSql = xSql & "   ) AS 業態店舗設定 "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)             '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngGyotaiCode, 8, 0)               '業態CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCode, 8, 0)                '店舗CD, numeric(8, 0)
    xSql = xSql & "   ON  [業態店舗設定].企業CD=企業基本設定.企業CD"
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetSeisanJikantaiData(kensakuAjax_gyotaiTenpoSettei.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        For xIdx = 0 To 8
            aplngJikantaiFlag_GyoutaiTenpo(xIdx) = cfTryCLng(xDBResult.RecordTbl(6 * xIdx + 1 , 0), 0)
            apstrJikantaiName_GyoutaiTenpo(xIdx) = xDBResult.RecordTbl(6 * xIdx + 2 , 0)
            apstrJikantaiStartTime(xIdx)         = xDBResult.RecordTbl(6 * xIdx + 3 , 0)
            apstrJikantaiEndTime(xIdx)           = xDBResult.RecordTbl(6 * xIdx + 4 , 0)
            apstrJikantaiName(xIdx)              = xDBResult.RecordTbl(6 * xIdx + 5 , 0)
            aplngJikantaiFlag(xIdx)              = cfTryCLng(xDBResult.RecordTbl(6 * xIdx + 6 ,0), 0)
        Next
        aplngGyotaiTenpoRecordUmu = xDBResult.RecordTbl(0 , 0)
    Case SQL_DATA_NONE
        For xIdx = 0 To 8
            aplngJikantaiFlag_GyoutaiTenpo(xIdx) = 0
            apstrJikantaiName_GyoutaiTenpo(xIdx) = ""
            apstrJikantaiStartTime(xIdx)         = ""
            apstrJikantaiEndTime(xIdx)           = ""
            apstrJikantaiName(xIdx)              = ""
            aplngJikantaiFlag(xIdx)              = 0
        Next
        aplngGyotaiTenpoRecordUmu = 0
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
   
    afGetSeisanJikantaiData = True
    
End Function

Sub asCreateHtml_GyotaiTenpoSetteiMeisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_GyotaiTenpoSetteiMeisai()
'*  機能概要    : 企業基本設定のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'*              : Rev 22.1.7   No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
Dim xIdxJikantai
Dim xIdx
Dim xSetteiTaniName
Dim xDefaultJikantaiName

    If aplngSetteiTani = P_CON_SETTTEITANI_GYOTAI Then
        xSetteiTaniName = "業態"
    Else
        xSetteiTaniName = "店舗"
    End If

        
%>
<form id="frmGyotaiTenpoSettei" name="frmGyotaiTenpoSettei">
<div id="divGyotaiTenpoSettei">
        <table width="550px">
        <tr>
            <td class="cell_header cell_center" width="300px" nowrap>
                <% cwStr(apstrGyotaiTenpoName & " " & xSetteiTaniName) %>設定
            </td>
            <td >
            <% If Not (apblnIsTenpo and aplngSetteiTani = P_CON_SETTTEITANI_GYOTAI) Then%>
              <img src="<% cwStr(G_CON_IMG_BTN_SUB_RESET) %>" name="imgGyotaiTenpoSettei_Reset" class="img_button right" 
                 alt="入力リセット" title="入力リセット" />
            <% End If%>
            </td>
        </tr>
        </table></br>
        <table class="tbl_radius tbl_shadow tbl_border">
        <tr>
            <td class="cell_header cell_center" width="70px">
                時間帯
            </td>
            <td class="cell_header cell_center" width="220px">
                企業設定内容
            </td>
            <td class="cell_header cell_center" width="50px">
                選択
            </td>
            <td class="cell_header cell_center" width="210px">
                生産時間帯名称　 [全角８文字]
            </td>
        </tr>
     <% For xIdxJikantai = 1 To 9  %>
        <tr>
            <td class="cell_header cell_center">
                <% cwStr(xIdxJikantai)  %>
            </td>
        <% If aplngJikantaiFlag(xIdxJikantai-1) = 1 Then%>
            <td class="cell_field" nowrap>
                <table><tr>
                <td width="110px">
                <% cwStr(apstrJikantaiName(xIdxJikantai-1))%>
                </td>
                <td>
                <% cwStr("(" & apstrJikantaiStartTime(xIdxJikantai-1) & "～" & apstrJikantaiEndTime(xIdxJikantai-1) & ")")%>
                </td></tr></table>
            </td>
            <% If apblnIsTenpo = True and aplngSetteiTani = P_CON_SETTTEITANI_GYOTAI Then 'ラベル表示%>
                <td class="cell_field cell_center" nowrap>
                    <% cwStr(cfIIf(aplngJikantaiFlag_GyoutaiTenpo(xIdxJikantai-1)= 1, "有", "")) %>
                </td>
                <td class="cell_field" nowrap>
                    <% cwStr(apstrJikantaiName_GyoutaiTenpo(xIdxJikantai-1)) %>
                </td>
                <input type="hidden" id="strJikantaiName_<% cwStr(xIdxJikantai-1)%>" value=""  />
                <input type="hidden" id="lngJikantaiFlag_GyoutaiTenpo_<% cwStr(xIdxJikantai-1)%>" value=""  />

            <% Else
                    If aplngGyotaiTenpoRecordUmu = 0 Then
                        xDefaultJikantaiName = apstrJikantaiName(xIdxJikantai-1)
                    Else 
                        xDefaultJikantaiName = apstrJikantaiName_GyoutaiTenpo(xIdxJikantai-1)
                    End If
                %>
                <td class="cell_field cell_center" nowrap>
                    <input type="checkbox" id="lngJikantaiFlag_GyoutaiTenpo_<% cwStr(xIdxJikantai-1)%>" value="1" 
                     <% cwStr(cfIIf(aplngJikantaiFlag_GyoutaiTenpo(xIdxJikantai-1)= 1, "checked", "")) %> 
                     onchange="asChangeCheckSentaku(<% cwStr(xIdxJikantai-1)%>)"/>
                </td>
                <td class="cell_field " nowrap>
                    <input type="text" id="strJikantaiName_<% cwStr(xIdxJikantai-1)%>"  maxlength="16"
                     <% cwStr(cfIIf(aplngJikantaiFlag_GyoutaiTenpo(xIdxJikantai-1)= 1, "", "disabled")) %> 
                     value="<% cwStr(xDefaultJikantaiName)  %>" />
                </td>

            <% End If%>
        <% Else%>
            <td class="cell_field" nowrap>
                (設定なし)
            </td>
            <td class="cell_field" nowrap>
            </td>
            <td class="cell_field cell_center" nowrap>
            </td>
            <input type="hidden" id="strJikantaiName_<% cwStr(xIdxJikantai-1)%>" value=""  />
            <input type="hidden" id="lngJikantaiFlag_GyoutaiTenpo_<% cwStr(xIdxJikantai-1)%>" value=""  />

        <% End If%>
        </tr>        
        <input type="hidden" id="hidJikantaiFlag_GyoutaiTenpo_Old_<%cwStr(xIdxJikantai-1)%>" value="<% cwStr(aplngJikantaiFlag_GyoutaiTenpo(xIdxJikantai-1))  %>"  />
     <% Next %>
     </table>
    <input type="hidden" id="hidMeisaiSearchResult_GyotaiTenpoSettei" value="0"  />
    <input type="hidden" id="lngSetteiTani" value="<% cwStr(aplngSetteiTani) %>" />
    <input type="hidden" id="lngGyotaiCode" value="<% cwStr(aplngGyotaiCode) %>" />
    <input type="hidden" id="lngTenpoCode" value="<% cwStr(aplngTenpoCode) %>" />
    <input type="hidden" id="lngGyotaiTenpoRecordUmu" value="<% cwStr(aplngGyotaiTenpoRecordUmu) %>" />
</div>
</form>

<%
End Sub


Sub asCreateHtml_GyotaiTenpoSettei_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_GyotaiTenpoSettei_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult_GyotaiTenpoSettei" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>

