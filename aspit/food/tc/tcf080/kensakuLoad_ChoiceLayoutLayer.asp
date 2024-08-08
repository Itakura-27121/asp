<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tcf080/include_ajax.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->

<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_ChoiceLayoutLayer.asp
'*  機能概要    : レイアウト選択レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 17.2.2 No.16_059 レシピPJ(調理工程表) 新規作成 by 佐藤
'*              : Rev 24.8.7 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'************************************************************************
Dim aplngCurrentLayoutCd   
Dim apstrCurrentLayoutName    
Dim apstrBeginDate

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
    agstrLogName            = apRequestDataMap.GetStr("strLogName")

    apstrChouriKouteihyoId  = apRequestDataMap.GetStr("strChouriKouteihyoId")
    aplngChouriKouteiKubun  = apRequestDataMap.GetLng("lngChouriKouteiKubun", 1)

    aplngNewOldKubun        = apRequestDataMap.GetLng("lngNewOldKubun", 0)
    apstrMenuCode           = apRequestDataMap.GetStr("strMenuCd")

    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    If apstrSourceId = "" Then
        Call csCollectOperationLog("レイアウト選択レイヤ表示")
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
'*  更新履歴    : Rev 17.2.2 No.16_059 レシピPJ(調理工程表) 新規作成 by 佐藤
'************************************************************************
 

    '--------------------------------------------------
    ' レイアウトリストの取得
    '--------------------------------------------------
    Set apLayoutListDBResult = afSelectLayoutList()
    Select Case apLayoutListDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        aplngResultCode = P_CON_RESULT_CODE_KOTEIHYO_NONE
        Exit Sub
    Case Else
        'SQL_NG
        If apLayoutListDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Sub
    End Select


    '--------------------------------------------------
    ' メニュー情報or半製品情報の取得
    '--------------------------------------------------
    If (aplngChouriKouteiKubun = P_CON_CHOURI_KBN_HANSEIHIN) Then
        '半製品
        If Not afGetHanseihinData() Then
            Exit Sub
        End If
    Else
        '業態/店舗ﾒﾆｭｰ
        If Not afGetMenuData() Then
            Exit Sub
        End If
    End If

    '--------------------------------------------------
    ' 現調理工程表の選択レイアウト情報の取得
    '--------------------------------------------------
    If (apstrChouriKouteihyoId <> "0") Then
        If Not afGetCurrentLayoutData() Then
            Exit Sub
        End If
    End If


    '--------------------------------------------------
    ' 調理工程表データの存在チェック
    '--------------------------------------------------
    If (apstrChouriKouteihyoId = "0") Then
        If Not afIsExistLayoutData() Then
            Exit Sub
        End If
    End If    
End Sub

Function afGetHanseihinData()
'************************************************************************
'*  関数名      : Function afGetHanseihinData
'*  機能概要    : 半製品食材情報の取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.2 No.16_059 レシピPJ(調理工程表) 新規作成 by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetHanseihinData = False
    
    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [企業食材名称]"

    If (aplngNewOldKubun = P_CON_NEWOLD_KBN_OLD) Then
        xSql = xSql & " ,[半製品取扱開始日] "
    Else
        xSql = xSql & " ,[新半製品開始日] "
    End If

    xSql = xSql & " FROM [M_企業食材] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD:Numeric(8, 0)
    xSql = xSql & "   AND [企業食材CD] = ? "
    Call xParameterList.AddVarchar(apstrMenuCode, 13)       '企業食材CD:varchar(13)
   
    If (aplngNewOldKubun = P_CON_NEWOLD_KBN_NEW) Then
        xSql = xSql & "   AND [新半製品開始日] <> '9999/99/99' "
    End If

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetHanseihinData(kensakuLoad_ChoiceLayoutLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        'OK
        apstrMenuName = xDBResult.RecordTbl(0,0)
        apstrBeginDate = xDBResult.RecordTbl(1,0)

    Case SQL_DATA_NONE
        aplngResultCode = P_CON_RESULT_CODE_OTHER_DEL
        Set xParameterList = Nothing
        Exit Function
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
    
    afGetHanseihinData = True
    
End Function

Function afGetMenuData()
'************************************************************************
'*  関数名      : Function afGetMenuData
'*  機能概要    : ﾒﾆｭｰ食材情報の取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.2 No.16_059 レシピPJ(調理工程表) 新規作成 by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetMenuData = False
    
    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"

    If (aplngNewOldKubun = P_CON_NEWOLD_KBN_OLD) Then
        xSql = xSql & "  [ﾒﾆｭｰ名称]"
        xSql = xSql & " ,[予約日] "
    Else
        xSql = xSql & "  [新ﾒﾆｭｰ名称]"
        xSql = xSql & " ,[新予約日] "
    End If

    If (aplngChouriKouteiKubun = P_CON_CHOURI_KBN_GYOTAI) Then
        '業態
        xSql = xSql & " FROM [M_ﾒﾆｭｰ] WITH(NOLOCK)"
    Else
        '店舗
        xSql = xSql & " FROM [M_店舗ﾒﾆｭｰ] WITH(NOLOCK)"
    End If

    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD:Numeric(8, 0)

    If (aplngChouriKouteiKubun = P_CON_CHOURI_KBN_GYOTAI) Then
        xSql = xSql & "   AND [業態CD] = ? "
    Else
        xSql = xSql & "   AND [店舗CD] = ? "
    End If
    Call xParameterList.AddNumeric(apRequestDataMap.GetLng("lngTenpoGyotaiCd", 0), 4, 0)      '店舗/業態CD:Numeric(4, 0)

    xSql = xSql & "   AND [ﾒﾆｭｰCD] = ? "
    Call xParameterList.AddVarchar(apstrMenuCode, 20)             'ﾒﾆｭｰCD:varchar(20)

    If (aplngNewOldKubun = P_CON_NEWOLD_KBN_NEW) Then
        xSql = xSql & "   AND [新予約日] <> '9999/99/99' "
    End If

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetMenuData(kensakuLoad_ChoiceLayoutLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        'OK
        apstrMenuName = xDBResult.RecordTbl(0,0)
        apstrBeginDate = xDBResult.RecordTbl(1,0)

    Case SQL_DATA_NONE
        aplngResultCode = P_CON_RESULT_CODE_OTHER_DEL
        Set xParameterList = Nothing
        Exit Function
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
    
    afGetMenuData = True
    
End Function

Function afGetCurrentLayoutData()
'************************************************************************
'*  関数名      : Function afGetCurrentLayoutData
'*  機能概要    : 現調理工程表の選択レイアウト情報の取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.2 No.16_059 レシピPJ(調理工程表) 新規作成 by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetCurrentLayoutData = False
    
    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
    xSql = xSql & "SELECT TOP 1 "
    xSql = xSql & "  調理工程.レイアウトCD"
    xSql = xSql & " ,レイアウト名称"
    xSql = xSql & " FROM ( "
    xSql = xSql & "     SELECT 1 AS 一時保存区分, "
    xSql = xSql & "         選択レイアウトCD AS レイアウトCD "
    xSql = xSql & "     FROM C_調理工程表 "
    xSql = xSql & "     WHERE 調理工程表ID = ? "
    Call xParameterList.AddNumeric(apstrChouriKouteihyoId, 32, 0) '調理工程表ID:Numeric(32, 0)

    xSql = xSql & "     UNION ALL "
    xSql = xSql & "     SELECT 2 AS 一時保存区分, "
    xSql = xSql & "         選択レイアウトCD AS レイアウトCD "
    xSql = xSql & "     FROM C_一時保存_調理工程表 "
    xSql = xSql & "     WHERE 調理工程表ID = ? "
    Call xParameterList.AddNumeric(apstrChouriKouteihyoId, 32, 0) '調理工程表ID:Numeric(32, 0)

    xSql = xSql & "     ) AS 調理工程 "
    xSql = xSql & " INNER JOIN M_調理工程帳票レイアウト "
    xSql = xSql & " ON 調理工程.レイアウトCD=M_調理工程帳票レイアウト.レイアウトCD "
    xSql = xSql & " ORDER BY 一時保存区分 DESC "


    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetCurrentLayoutData(kensakuLoad_ChoiceLayoutLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS

        aplngCurrentLayoutCd = xDBResult.RecordTbl(0,0)
        apstrCurrentLayoutName = xDBResult.RecordTbl(1,0)

    Case SQL_DATA_NONE
        aplngResultCode = P_CON_RESULT_CODE_OTHER_DEL
        Set xParameterList = Nothing
        Exit Function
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
    
    afGetCurrentLayoutData = True
    
End Function

Function afIsExistLayoutData()
'************************************************************************
'*  関数名      : Function afIsExistLayoutData
'*  機能概要    : 調理工程表データの存在チェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.2 No.16_059 レシピPJ(調理工程表) 新規作成 by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afIsExistLayoutData = False
    
    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
    xSql = xSql & "SELECT * "
    xSql = xSql & " FROM C_調理工程表 "
    xSql = xSql & " WHERE 企業CD = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)

    xSql = xSql & " AND   業態CD = ? "
    xSql = xSql & " AND   店舗CD = ? "

    Select Case aplngChouriKouteiKubun
    Case P_CON_CHOURI_KBN_HANSEIHIN
        Call xParameterList.AddNumeric(0, 4, 0)     '業態CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(0, 4, 0)     '店舗CD:Numeric(4, 0)

    Case P_CON_CHOURI_KBN_GYOTAI
        Call xParameterList.AddNumeric(apRequestDataMap.GetLng("lngTenpoGyotaiCd", 0), 4, 0)     '業態CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(0, 4, 0)     '店舗CD:Numeric(4, 0)

    Case P_CON_CHOURI_KBN_TENPO
        Call xParameterList.AddNumeric(0, 4, 0)     '業態CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(apRequestDataMap.GetLng("lngTenpoGyotaiCd", 0), 4, 0)     '店舗CD:Numeric(4, 0)

    End Select

    xSql = xSql & " AND   調理工程区分 = ? "
    Call xParameterList.AddNumeric(aplngChouriKouteiKubun, 1, 0) 

    xSql = xSql & " AND   ﾒﾆｭｰCD = ? "
    Call xParameterList.AddVarchar(apstrMenuCode, 20)

    xSql = xSql & " AND   新旧区分 = ? "
    Call xParameterList.AddNumeric(aplngNewOldKubun, 1, 0) 

    Set xDBResult = cfIsExistData(xSql, xParameterList, "afIsExistLayoutData(kensakuLoad_ChoiceLayoutLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngResultCode = P_CON_RESULT_CODE_KOTEIHYO_EXIST
        Set xParameterList = Nothing
        Exit Function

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
    
    afIsExistLayoutData = True
    
End Function
Sub asCreateHtml_Layer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Layer()
'*  機能概要    : レイヤHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.2 No.16_059 レシピPJ(調理工程表) 新規作成 by 佐藤
'*              : Rev 24.8.7 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'************************************************************************
%>

<div id="divChoiceLayoutLayer_Main" style="margin-top: 30px;width:680px;">


    <table style="padding: 0px;width:670px;">
    <tr>
        <td class="cell_header cell_center" style="width:50px">
            新区分
        </td>
        <td class="cell_header cell_center" style="width:80px">
            開始日
        </td>
    <% If (aplngChouriKouteiKubun <> P_CON_CHOURI_KBN_HANSEIHIN) Then %>
        <td class="cell_header cell_center" style="width:50px">
        <% If (aplngChouriKouteiKubun = P_CON_CHOURI_KBN_GYOTAI) Then %>
            業態ｺｰﾄﾞ
        <% Else %>
            店舗ｺｰﾄﾞ
        <% End If %>
        </td>
        <td class="cell_header cell_center" style="width:100px">
        <% If (aplngChouriKouteiKubun = P_CON_CHOURI_KBN_GYOTAI) Then %>
            業態名称
        <% Else %>
            店舗名称
        <% End If %>
        </td>
    <% End If %>

        <td class="cell_header cell_center" style="width:80px">
        <% If (aplngChouriKouteiKubun = P_CON_CHOURI_KBN_HANSEIHIN) Then %>
            食材ｺｰﾄﾞ
        <% Else %>
            ﾒﾆｭｰｺｰﾄﾞ
        <% End If %>
        </td>        
        <td class="cell_header cell_center" style="width:150px">
        <% If (aplngChouriKouteiKubun = P_CON_CHOURI_KBN_HANSEIHIN) Then %>
            食材名称
        <% Else %>
            ﾒﾆｭｰ名称
        <% End If %>
        </td>
    </tr>
    <tr>
        <td class="cell_field cell_center">
        <% If (aplngNewOldKubun = P_CON_NEWOLD_KBN_NEW) Then %>
            新
        <% End If %>
        </td>
        <td class="cell_field cell_center">
        <% If (apstrBeginDate <> "0000/00/00" And apstrBeginDate <> "9999/99/99") Then 
            cwStr(apstrBeginDate)
        End If %>
        </td>
    <% If (aplngChouriKouteiKubun <> P_CON_CHOURI_KBN_HANSEIHIN) Then %>
        <td class="cell_field cell_right">
        <% cwStr(apRequestDataMap.GetLng("lngTenpoGyotaiCd", 0)) %>
        </td>
        <td class="cell_field cell_left">
        <% cwStr(apRequestDataMap.GetStr("strTenpoGyotaiName")) %>
        </td>
    <% End If %>

        <td class="cell_field cell_left">
        <%  cwStr(apstrMenuCode) %>
        </td>
        <td class="cell_field cell_left">
        <%  cwStr(apstrMenuName) %>
        </td>
    </tr>
    </table>

    <table style="padding: 0px;width:670px;margin-top: 30px;">
    <% If (apstrChouriKouteihyoId <> "0") Then %>
    <% '編集' %>
    <tr>
        <td class="cell_header cell_left" style="width:170px">
            現在の選択レイアウト
        </td>
        <td class="cell_field cell_left"  style="width:280px">
            <%  cwStr(apstrCurrentLayoutName) %>
        </td>
        <td class="cell_field cell_center" style="width:130px">
            <%'レイアウト変更をしない場合は一覧に戻り「編集」ボタンを押しなおす運用にするため、「続行」ボタンは非表示とする %>
            <img src="<% cwStr(G_CON_IMG_BTN_CONTINUE_CHOICE_LAYOUT) %>" id="imgChoiceLayout_Continue" class="img_button img_nodisp"
             alt="続行" title="続行" />
        </td>
    </tr>
    <% End If %>

    <tr>
        <td class="cell_header cell_left" style="width:170px">
        <% If (apstrChouriKouteihyoId = "0") Then %>
            調理工程表レイアウト選択
        <% Else %>
            調理工程表レイアウト変更
        <% End If %>
        </td>
        <td class="cell_field cell_left"  style="width:280px">
            <select id="lngChoiceLayout_Layout" class="sel_100per">
            <%
            Call csMakeTblList3(apLayoutListDBResult.RecordTbl, apLayoutListDBResult.RecordCnt, 0, 1, "0", "0", "選択無し")
            %>
            </select>
        </td>
        <td class="cell_field cell_center" style="width:130px">
        <% If (apstrChouriKouteihyoId = "0") Then %>
            <% '新規作成' %>
            <img src="<% cwStr(G_CON_IMG_BTN_CREATE_CHOICE_LAYOUT) %>" id="imgChoiceLayout_Create" class="img_button"
             alt="調理工程表作成" title="調理工程表作成" />
        <% Else %>
            <% '編集' %>
            <img src="<% cwStr(G_CON_IMG_BTN_CHANGE_CHOICE_LAYOUT) %>" id="imgChoiceLayout_Change" class="img_button"
             alt="レイアウトを変更して編集" title="レイアウトを変更して編集" />
        <% End If %>
        </td>
    </tr>
    </table>

</div>
<form name="frmChoiceLayoutLayer_TCF090" action="../../../food/tc/tcf090/default.asp" target="TCF090" method="post">
    <input type="hidden" name="kouteihyoid"     value="<% cwStr(apstrChouriKouteihyoId) %>" />
    <input type="hidden" name="layoutcode"      value="<% cwStr(aplngCurrentLayoutCd) %>" />
    <input type="hidden" name="kigyocode"       value="<% cwStr(aplngLogonKigyoCd) %>" />
    <input type="hidden" name="gyotaicode"      value="<% cwStr(cfIIf(aplngChouriKouteiKubun = P_CON_CHOURI_KBN_GYOTAI, apRequestDataMap.GetLng("lngTenpoGyotaiCd", 0), 0)) %>" />
    <input type="hidden" name="tenpocode"       value="<% cwStr(cfIIf(aplngChouriKouteiKubun = P_CON_CHOURI_KBN_TENPO, apRequestDataMap.GetLng("lngTenpoGyotaiCd", 0), 0)) %>" />
    <input type="hidden" name="menukubun"       value="<% cwStr(cfIIf(aplngChouriKouteiKubun = P_CON_CHOURI_KBN_HANSEIHIN, 1, 0)) %>" />
    <input type="hidden" name="menucode"        value="<% cwStr(apstrMenuCode) %>" />
    <input type="hidden" name="newoldkubun"     value="<% cwStr(aplngNewOldKubun) %>" />
    <input type="hidden" name="zeihyojiKubun"     value="<% cwStr(apRequestDataMap.GetStr("lngZeihyojiKubun")) %>" />
    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
</form>
<input type="hidden" id="hidChoiceLayoutLayer_lngCurrentLayoutCd" value="<% cwStr(aplngCurrentLayoutCd) %>" />
<input type="hidden" id="hidChoiceLayoutLayer_Result" value="<% cwStr(aplngResultCode) %>" />


<%
End Sub

Sub asCreateHtml_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.2 No.16_059 レシピPJ(調理工程表) 新規作成 by 佐藤
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidChoiceLayoutLayer_Result" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
