<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmf400/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_registLayer.asp
'*  機能概要    : 企業仕入先設定レイヤから立ち上がる食材検索レイヤajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.7.13   引き継ぎ製造 by 藤本
'*              : Rev 15.11.10 No.15_055 伝票制御の区分追加 by 末永
'*        　　　: Rev 19.3.27 No.18_015 軽減税率対応(s-57) by 藤本
'************************************************************************
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfValidateSessionConnection) Then
        Response.End
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName         = apRequestDataMap.GetStr("strLogName")
    apintSetUpKubun      = apRequestDataMap.GetInt("intSetUpKubun",0)
    aplngShiiresakiCode  = apRequestDataMap.GetLng("lngShiiresakiCode",0)
    apintResultCode      = G_CON_RESULT_CODE_NG
    
    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    Call asMain_registLayer()
    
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
    If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_MeisaiSearch()
    Else
        Call asCreateHtml_MeisaiSearch_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asMain_registLayer()
'************************************************************************
'*  関数名      : Sub asMain_registLayer()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.7.13   新規作成 by 藤本
'************************************************************************

    '--------------------------------------------------------
    ' データ取得処理(M_企業食材)
    '--------------------------------------------------------
    If Not afGetKigyoShokuzaiList() Then
        Exit Sub
    End If

    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL

End Sub


Function afGetKigyoShokuzaiList()
'************************************************************************
'*  関数名      : Function afGetKigyoShokuzaiList
'*  機能概要    : M_企業食材より必要情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.7.13  引き継ぎ製造 by 藤本
'*              : Rev 15.11.10 No.15_055 伝票制御の区分追加 by 末永
'*        　　　: Rev 19.3.27 No.18_015 軽減税率対応(s-57) by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xSystemDate
    xSystemDate = LEFT(cfSetDatetime(),10)
    
    afGetKigyoShokuzaiList = False
    
    Set xParameterList = New ParameterList
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & "   [M_企業食材].[企業食材CD]"                '0
    xSql = xSql & " , [M_企業食材].[企業食材名称]"              '1
    xSql = xSql & " FROM [M_企業食材] WITH(NOLOCK)"
    xSql = xSql & " WHERE [M_企業食材].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8,0)   '企業CD  , numeric(8, 0)
    xSql = xSql & "   AND EXISTS( "
    xSql = xSql & "     SELECT * "
    xSql = xSql & "       FROM M_業者企業食材 "
    xSql = xSql & "         WHERE "
    xSql = xSql & "              M_業者企業食材.企業CD = M_企業食材.企業CD "
    xSql = xSql & "          AND M_業者企業食材.企業食材CD = M_企業食材.企業食材CD "
    xSql = xSql & "          AND M_業者企業食材.業者CD = ? "
    Call xParameterList.AddNumeric(aplngShiiresakiCode, 8,0) '仕入先CD, numeric(8, 0)
    xSql = xSql & "          AND M_業者企業食材.諸口区分 = 1 "

    Select Case apintSetUpKubun
    Case P_CON_SHOKUZAI_KENSAKU_CENTER_FEE_NORMAL
        xSql = xSql & "          AND M_業者企業食材.消費税率区分 = " & G_CON_TAXRATE_KUBUN_STANDARD
        xSql = xSql & "          AND CASE WHEN (CASE WHEN ISNULL(新消費税区分開始日, '') = '' THEN '9999/99/99' ELSE 新消費税区分開始日 END) > ? "
        Call xParameterList.AddVarchar(xSystemDate, 10)  'システム日付, varchar(10)
        xSql = xSql & "                   THEN 消費税区分 ELSE 新消費税区分 END "
        xSql = xSql & "              <> " & P_CON_SHOHIZEI_KUBUN_HIKAZEI
    Case P_CON_SHOKUZAI_KENSAKU_CENTER_FEE_KEIGEN
        xSql = xSql & "          AND M_業者企業食材.消費税率区分 = " & G_CON_TAXRATE_KUBUN_REDUCED
        xSql = xSql & "          AND CASE WHEN (CASE WHEN ISNULL(新消費税区分開始日, '') = '' THEN '9999/99/99' ELSE 新消費税区分開始日 END) > ? "
        Call xParameterList.AddVarchar(xSystemDate, 10)  'システム日付, varchar(10)
        xSql = xSql & "                   THEN 消費税区分 ELSE 新消費税区分 END "
        xSql = xSql & "              <> " & P_CON_SHOHIZEI_KUBUN_HIKAZEI
    Case P_CON_SHOKUZAI_KENSAKU_CENTER_FEE_HIKAZEI    
        xSql = xSql & "          AND CASE WHEN (CASE WHEN ISNULL(新消費税区分開始日, '') = '' THEN '9999/99/99' ELSE 新消費税区分開始日 END) > ? "
        Call xParameterList.AddVarchar(xSystemDate, 10)  'システム日付, varchar(10)
        xSql = xSql & "                   THEN 消費税区分 ELSE 新消費税区分 END "
        xSql = xSql & "               = " & P_CON_SHOHIZEI_KUBUN_HIKAZEI
    End Select

    xSql = xSql & "   ) "
    xSql = xSql & " ORDER BY M_企業食材.企業食材CD"
    
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, aplngShokuzaiCnt, aparrShokuzaiTbl, "afGetKigyoShokuzaiList(kensakuAjax_shokuzaiLayer.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
        Erase aparrShokuzaiTbl
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    
    afGetKigyoShokuzaiList = True
    
End Function


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.7.13  新規作成 by 藤本
'************************************************************************
Dim xIdx
%>
    <table width="100%" id="tbl_Shiiresaki" class="tbl_radius tbl_shadow tbl_border tbl_Tab">
        <tr>
            <td class="cell_header cell_center">食材コード</td>
            <td class="cell_header cell_center">食材名称</td>
            <td class="cell_header cell_center">設定</td>
        </tr>
        <% For xIdx = 0 to aplngShokuzaiCnt - 1 %>
            <tr>
                <td class="cell_field cell_left"><% cwStr(aparrShokuzaiTbl(0,xIdx)) %></td>
                <td class="cell_field cell_left"><% cwStr(aparrShokuzaiTbl(1,xIdx)) %></td>
                <td class="cell_field cell_center"><img src="<% = G_CON_IMG_BTN_SUB_CONFIG2 %>" id="Setting_<% cwStr(xIdx) %>" alt="設定" name="imgSettingShokuzai" class="img_center img_button" style="vertical-align: middle;" /></td>
                <input type="hidden" id="hidstrShokuzaiCode_<% cwStr(xIdx) %>" name="hidstrShokuzaiCode" value="<% cwStr(aparrShokuzaiTbl(0,xIdx)) %>" />
                <input type="hidden" id="hidstrShokuzaiName_<% cwStr(xIdx) %>" name="hidstrShokuzaiName" value="<% cwStr(aparrShokuzaiTbl(1,xIdx)) %>" />
            </tr>
        <% Next %>
    </table>
    <input type="hidden" id="hidSetUpKubun" value="<% cwStr(apintSetUpKubun) %>" />
    <input type="hidden" id="hidMeisaiSearchResult_ShokuzaiLayer" value="<% cwStr(apintResultCode) %>" />
<%
End Sub


Sub asOutputRowByArrIndex(vStrHeaderTitle,vColumnIdx)
'************************************************************************
'*  関数名      : Sub asOutputRowByArrIndex
'*  機能概要    : 企業仕入先設定レイヤのHTMLで、明細1行分(ラベル行)を出力する
'*  引数        : vStrHeaderTitle : 左のﾍｯﾀﾞ部分の文字列
'*              : vColumnIdx      : 右のﾌｨｰﾙﾄﾞ部分の値が入っている配列のカラム値
'*  備考        : 
'*  更新履歴    : Rev 15.7.13   新規作成 by 藤本
'************************************************************************
%>
    <tr>
        <td class="cell_header" width="200px" nowrap>
            <% cwStr(vStrHeaderTitle) %>
        </td>
        <td class="cell_field" nowrap>
            <% cwStr(aparrRecordTbl_Setting(vColumnIdx, 0)) %>
        </td>
    </tr>

<%
End Sub


Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.7.13  新規作成 by 藤本
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult_ShokuzaiLayer" value="<% cwStr(apintResultCode) %>" />
<%  
End Sub
%>
