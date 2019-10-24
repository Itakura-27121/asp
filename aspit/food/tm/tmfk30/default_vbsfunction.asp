<!-- default_vbsfunction.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_vbsfunction.asp
'*  機能概要    : プログラム固有の画面共通関数VBScript
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************

Function afGetMessage(ByVal vErrorCode)
'************************************************************************
'*  関数名      : Function afGetMessage
'*  機能概要    : エラーメッセージを取得
'*  引数        : ByVal vErrorCode : エラーコード(IN)
'*  戻り値      : エラーメッセージ
'*  備考        :
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    Dim xMessage
    
    Select Case vErrorCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        xMessage = ""
    Case 101
        xMessage = Replace(MSG_INF005, "{0}", "企業")
    Case 102
        xMessage = Replace(MSG_INF005, "{0}", "店舗")
    Case 103
        xMessage = "企業基本設定が登録されていません"
    Case 104
        xMessage = "生産管理機能に必要な内部マスタが設定されていません。<br>ヘルプデスクにご連絡ください。"
    Case Else
        xMessage = MSG_ERR001
    End Select
    
    afGetMessage = xMessage
    
End Function

Sub asCreateHtml_Common_Message()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Common_Message() 
'*  機能概要    : メッセージ表示用のHTMLを生成する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
<div id="idCommonMessageBlock" class="nodisp messageBlock" style="margin-top:20px; margin-bottom:20px;">
    <div class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center;"></div>
</div>
<%
End Sub

Function afGetKessanDayGatsudoFlg(ByVal vlngKigyoCd, ByRef rlngKessanDay, ByRef rlngGatsudoFlg)
'************************************************************************
'*  関数名      : Function afGetKessanDayGatsudoFlg
'*  機能概要    : 決算日と月度ﾌﾗｸﾞを取得
'*  引数        : ByVal vlngKigyoCd    : 企業CD(OUT)
'*              : ByRef rlngKessanDay  : 決算日(OUT)
'*              : ByRef rlngGatsudoFlg : 月度ﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetKessanDayGatsudoFlg = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [M_企業].[決算日]"
    xSql = xSql & ",[M_企業].[月度ﾌﾗｸﾞ]"
    xSql = xSql & " FROM [M_企業] WITH(NOLOCK)"
    If vlngKigyoCd > 0 Then
        xSql = xSql & " WHERE [企業CD] = ?"
        Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
    Else
        xSql = xSql & " WHERE EXISTS "
        xSql = xSql & "(SELECT * FROM ("
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, 0, "0", xParameterList)
        xSql = xSql & ") AS WK_店舗"
        xSql = xSql & " WHERE WK_店舗.企業CD = [M_企業].[企業CD]"
        xSql = xSql & ")"
        xSql = xSql & " ORDER BY [M_企業].[企業CD]"
    End If
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetKessanDayGatsudoFlg(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rlngKessanDay     = CLng(xDBResult.RecordTbl(0,0))
        rlngGatsudoFlg    = CLng(xDBResult.RecordTbl(1,0))
        afGetKessanDayGatsudoFlg = True
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(default_vbsfunction.asp):SQL_DATA_NONE", xSql, xParameterList)
    Case Else
        'SQL_NG
    End Select
    Set xParameterList = Nothing
    
End Function

Sub asCreateHtml_KigyoKihonSettei()
'************************************************************************
'*  関数名      : Sub asCreateHtml_KigyoKihonSettei()
'*  機能概要    : 企業基本設定のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
Dim xIdxJikantai
Dim xIdx
%>
<form id="frmKigyoKihonSettei" name="frmKigyoKihonSettei">
<div id="divKigyoKihonSettei" style="display:none">
        <table width="550px">
        <tr>
            <td class="cell_header cell_center" width="150px">
                企業基本設定
            </td>
            <td >
            <% If apblnIsTenpo = False Then%>
              <img src="<% cwStr(G_CON_IMG_BTN_SUB_RESET) %>" name="imgKigyoKihonSettei_Reset" class="img_button right" 
                 alt="入力リセット" title="入力リセット" />
            <% End If%>
            </td>
        </tr>
        </table></br>
        <table width="550px" class="tbl_radius tbl_shadow tbl_border">
        <tr>
            <td class="cell_header cell_center" width="70px">
                時間帯
            </td>
            <td class="cell_header cell_center" width="220px">
                生産時間帯名称　 [全角８文字]
            </td>
            <td class="cell_header cell_center" width="130px">
                開始時刻
            </td>
            <td class="cell_header cell_center" width="130px">
                終了時刻
            </td>
        </tr>
     <% For xIdxJikantai = 1 To 9  %>
        <tr>
            <td class="cell_header cell_center">
                <% cwStr(xIdxJikantai)  %>
            </td>
        <% If apblnIsTenpo = True Then%>
            <td class="cell_field" nowrap>
                <% cwStr(apstrJikantaiName(xIdxJikantai-1))%>
            </td>
            <td class="cell_field cell_center" nowrap>
                <% cwStr(apstrJikantaiStartTime(xIdxJikantai-1))%>
            </td>
            <td class="cell_field cell_center" nowrap>
                <% cwStr(apstrJikantaiEndTime(xIdxJikantai-1))%>
            </td>
        <% Else%>
            <td class="cell_field" nowrap>
                <input type="text" id="strJikantaiName_<% cwStr(xIdxJikantai-1) %>"  maxlength="16"
                 value="<% cwStr(apstrJikantaiName(xIdxJikantai-1))  %>" />
            </td>
            <td class="cell_field cell_center" nowrap>
                <select id="intStartTimeH_<%cwStr(xIdxJikantai-1)%>" class="selNum2">
                    <option value="NOSELECT"></option>
                <% For xIdx = 0 To 23 %>
                    <option value="<% cwStr(cfZeroFill(xIdx,2)) %>" <% cwStr(cfCompareToSelected(cfTryCLng(left(apstrJikantaiStartTime(xIdxJikantai-1),2),""), xIdx)) %>><% cwStr(xIdx) %></option>
                <% Next %>
                </select>
                ：
                <select id="intStartTimeM_<%cwStr(xIdxJikantai-1)%>" class="selNum2">
                    <option value="NOSELECT"></option>
                    <option value="00" <% cwStr(cfCompareToSelected(right(apstrJikantaiStartTime(xIdxJikantai-1),2), "00")) %>>00</option>
                    <option value="30" <% cwStr(cfCompareToSelected(right(apstrJikantaiStartTime(xIdxJikantai-1),2), "30")) %>>30</option>
                </select>
            </td>
            <td class="cell_field cell_center" nowrap>
                <select id="intEndTimeH_<%cwStr(xIdxJikantai-1)%>" class="selNum2">
                    <option value="NOSELECT"></option>
                <% For xIdx = 0 To 23 %>
                    <option value="<%  cwStr(cfZeroFill(xIdx,2)) %>" <% cwStr(cfCompareToSelected(cfTryCLng(left(apstrJikantaiEndTime(xIdxJikantai-1),2),""), xIdx)) %>><% cwStr(xIdx) %></option>
                <% Next %>
                </select>
                ：
                <select id="intEndTimeM_<%cwStr(xIdxJikantai-1)%>" class="selNum2">
                    <option value="NOSELECT" ></option>
                    <option value="00" <% cwStr(cfCompareToSelected(right(apstrJikantaiEndTime(xIdxJikantai-1),2), "00")) %>>00</option>
                    <option value="30" <% cwStr(cfCompareToSelected(right(apstrJikantaiEndTime(xIdxJikantai-1),2), "30")) %>>30</option>
            </td>
        <% End If%>
        </tr>
        <input type="hidden" id="hidJikantaiFlag_Old_<%cwStr(xIdxJikantai-1)%>" value="<% cwStr(aplngJikantaiFlag(xIdxJikantai-1))  %>"  />
     <% Next %>
     </table>
    <input type="hidden" id="hidMeisaiSearchResult_KigyoKihonSettei" value="0"  />
    <input type="hidden" id="lngSetteiTani" value="<% cwStr(P_CON_SETTTEITANI_KIGYO) %>" />
</div>
</form>

<%
End Sub
%>
