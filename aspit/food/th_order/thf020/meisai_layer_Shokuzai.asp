<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../thf020/const.asp"-->
<!--#INCLUDE FILE="../thf020/common.asp"-->
<!--#INCLUDE FILE="../thf020/UserActionLog.asp"-->
<!--#INCLUDE FILE="../thf020/default_html.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_layer_Shokuzai.asp
'*  機能概要    : 食材レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 14.8.29 商品情報表示レイヤーを利用 by 末永
'*              : Rev 15.05.21 No.15_014 全部門発注タブレット対応（Edge対応） by 安田
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 17.4.24  「Request("strLogName")」→「apstrLogName」 by 吉村
'*              : Rev 18.4.2  【保守対応】商品情報レイヤの摘要文言テキストボックスでEnter押下時のエラー対応 by 末永
'*              : Rev 21.8.5   No.253 接続APサーバー切替り対応_ASP発注入力 SESSIONID削除 AspitID追加 by 横尾
'************************************************************************
	'■変数宣言
	Dim apProcessingResult	            '処理結果(P_CON_AJAX_RESULT_～～が格納される)
    Dim apTekiyoMeishoData()            '摘要名称データ
    Dim apWorkTekiyoData()              'ワーク摘要データ
    Dim apReqSql
	Dim apImgSrc
    Dim apRequestDataMap

	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not cfValidateSessionConnection() Then
		Response.End
	End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName            = apRequestDataMap.GetStr("strLogName")
    Set apRequestDataMap = Nothing
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Select Case apProcessingResult
	Case P_CON_AJAX_RESULT_SUCCESS	                    '処理成功
        '処理成功時は生成したHTMLを返す
        Select Case CLng(Request("intShoriMode"))
        Case P_CON_SHORI_MODE_SHOKUZAI_HYOJI
            Call asCreateHtml_Display()
        Case P_CON_SHORI_MODE_TEKIYO_UPDATE
            Call asCreateHtml_Update()
        End Select
    Case Else   '各種エラー
	    Response.Clear()
        Call asErrorHtml()
	End Select
	
'************************************************************************
'*  関数名      : asMain()
'*  機能概要    : メイン
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 14.8.29 商品情報表示レイヤーを利用 by 末永
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
Sub asMain()

    Select Case CLng(Request("intShoriMode"))
    Case P_CON_SHORI_MODE_SHOKUZAI_HYOJI
        '摘要名称を表示する場合
        If afIsDisplayTekiyoMeisho() Then
            '摘要名称データ取得
            If Not afGetTekiyoMeishoData() Then
                Exit Sub
            End If
        End If

        '摘要を表示する場合
        If afIsDisplayTekiyo() Then
            'ワークデータ取得
            If Not afGetWorkTekiyoData() Then
                Exit Sub
            End If
        End If
        
    Case P_CON_SHORI_MODE_TEKIYO_UPDATE
        Call csCollectOperationLog("摘要更新")
        '摘要更新処理
        If Not afUpdateTekiyo() Then
            Exit Sub
        End If
    End Select

    apProcessingResult = P_CON_AJAX_RESULT_SUCCESS
End Sub

'************************************************************************
'*  関数名      : afGetTekiyoMeishoData
'*  機能概要    : M_摘要名称データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
Function afGetTekiyoMeishoData()
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
    Dim xResultCode
	afGetTekiyoMeishoData = False
	Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      M.摘要CD "
    xSql = xSql & "    , M.摘要名称 "
    xSql = xSql & "    , M.摘要文言 "
    xSql = xSql & "FROM M_摘要名称 AS M  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    M.企業CD = ? "
    xSql = xSql & "    AND M.仕入先CD = ? "
	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)       '企業CD
	Call xParameterList.AddNumeric(Request("lngShiiresakiCD"), 8, 0) '仕入先CD
    xSql = xSql & "UNION ALL  "
    xSql = xSql & "SELECT "
    xSql = xSql & "      0 "
    xSql = xSql & "    , '選択無し' "
    xSql = xSql & "    , ''  "
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    摘要CD "

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList,xTempCnt, apTekiyoMeishoData, "afGetTekiyoMeishoData(meisai_layer_Shokuzai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afGetTekiyoMeishoData = True
    Case SQL_DATA_NONE
        apProcessingResult = G_CON_RESULT_CODE_NG
    Case Else
        'SQL_NG
        apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

	Set xParameterList = Nothing


End Function

'************************************************************************
'*  関数名      : afGetWorkTekiyoData
'*  機能概要    : ワークの摘要データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 21.8.5   No.253 SESSIONID削除 AspitID追加 by 横尾  
'************************************************************************
Function afGetWorkTekiyoData()
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xResultCode

    afGetWorkTekiyoData = False
	Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      W.摘要CD "
    xSql = xSql & "    , W.摘要文言  "
    xSql = xSql & "    , W.部門CD  "
    xSql = xSql & "    , M.部門名称  "
    xSql = xSql & "    , W.納品日 "
    xSql = xSql & "FROM WH_発注入力更新2014 AS W  "
    xSql = xSql & "    LEFT JOIN M_部門 AS M  "
    xSql = xSql & "        ON M.企業CD = W.企業CD  "
    xSql = xSql & "        AND M.店舗CD = W.店舗CD  "
    xSql = xSql & "        AND M.部門CD = W.部門CD  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    W.作成日時 = ? "
    xSql = xSql & "    AND W.AspitID = ? "
    xSql = xSql & "    AND W.企業CD = ? "
    xSql = xSql & "    AND W.店舗CD = ? "
    If Request("intZenBumonFlag") = 0 Then
        xSql = xSql & "    AND W.部門CD = ? "
    End If
    xSql = xSql & "    AND W.食材CD = ? "
    xSql = xSql & "    AND W.仕入先CD = ? "
    xSql = xSql & "    AND W.配送部門CD = ? "
    xSql = xSql & "    AND W.配送ﾊﾟﾀｰﾝCD = ? "

    Call xParameterList.AddVarchar(Request("strCreateDateTime"), 19)      '作成日時
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)                'AspitID
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)             '企業CD
    Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)           '店舗CD
    If Request("intZenBumonFlag") = 0 Then
        Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0)           '部門CD
    End If
    Call xParameterList.AddVarchar(Request("strShokuzaiCD"), 13)          '食材CD
	Call xParameterList.AddNumeric(Request("lngShiiresakiCD"), 8, 0)      '仕入先CD
	Call xParameterList.AddNumeric(Request("lngHaisoBumonCD"), 8, 0)      '配送部門CD
	Call xParameterList.AddNumeric(Request("intHaisoPatternCD"), 4, 0)    '配送パターンCD

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList,xTempCnt, apWorkTekiyoData, "afGetWorkTekiyoData(meisai_layer_Shokuzai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afGetWorkTekiyoData = True
    Case SQL_DATA_NONE
        apProcessingResult = G_CON_RESULT_CODE_NG
    Case Else
        'SQL_NG
        apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

	Set xParameterList = Nothing

    

End Function

Function afUpdateTekiyo()
'************************************************************************
'*  関数名      : afUpdateTekiyo
'*  機能概要    : 摘要情報をワークに反映
'*  引数        : 無し
'*  戻り値      : True ：正常
'*              : False：異常
'*  備考        : 
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 21.8.6   No.253 SESSIONID削除 AspitID追加 by 横尾  
'************************************************************************
    Dim xSql
    Dim xTempCnt
    Dim xIdx
    Dim xErrorFlag
    Dim xResultCode

    'パラメータクエリ用
    Dim xParameterList
    Set xParameterList = New ParameterList

    Dim xArrBumonCD      '部門CD
    Dim xArrTekiyoCD     '摘要CD
    Dim xArrTekiyoMongon '摘要文言
    Dim xstrTekiyoMongon '登録用摘要文言
    Dim xArrNohimbi      '納品日

    '摘要文言をデコード
    Dim xTempTekiyoMongon
    Dim objBASP
    Set objBASP = Server.CreateObject("BASP21")
    xTempTekiyoMongon = cfRequestToCStrWithBASP("strTekiyoMongonCsv", objBASP)
    Set objBASP = Nothing

    'CSV形式で受け取った値を配列に変換
    xArrBumonCD      = Split(Request("intBumonCDCsv"),",")
    xArrTekiyoCD     = Split(Request("intTekiyoCDCsv"),",")
    xArrTekiyoMongon = Split(xTempTekiyoMongon,",")
    xArrNohimbi      = Split(Request("strNohimbiCsv"),",")

    xErrorFlag = False

    'トランザクション開始
	objConn.BeginTrans
    For xIdx = 0 To Ubound(xArrTekiyoCD)
        xParameterList.Clear()
        xSql = ""
        xSql = xSql & "UPDATE WH_発注入力更新2014  "
        xSql = xSql & "SET "
        xSql = xSql & "    摘要CD = ? "
        xSql = xSql & "    , 摘要文言 = ? "
        xSql = xSql & "    , 摘要更新ﾌﾗｸﾞ = 1 "
        xSql = xSql & "WHERE "
        xSql = xSql & "    作成日時 = ? "
        xSql = xSql & "    AND AspitID = ? "
        xSql = xSql & "    AND 企業CD = ? "
        xSql = xSql & "    AND 店舗CD = ? "
        xSql = xSql & "    AND 部門CD = ? "
        xSql = xSql & "    AND 納品日 = ? "
        xSql = xSql & "    AND 食材CD = ? "
        xSql = xSql & "    AND 仕入先CD = ? "
        xSql = xSql & "    AND 配送部門CD = ? "
        xSql = xSql & "    AND 配送ﾊﾟﾀｰﾝCD = ? "

        Call xParameterList.AddNumeric(xArrTekiyoCD(xIdx), 4, 0)              '摘要CD
        If Len(xTempTekiyoMongon) Then
            xstrTekiyoMongon = xArrTekiyoMongon(xIdx)
        Else
            xstrTekiyoMongon = ""
        End If
        Call xParameterList.AddVarchar(xstrTekiyoMongon, 60)                  '摘要文言

        Call xParameterList.AddVarchar(Request("strCreateDateTime"), 19)      '作成日時
        Call xParameterList.AddVarchar(SESSION("AspitID"), 60)                'AspitID
        Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)             '企業CD
        Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)           '店舗CD
        Call xParameterList.AddNumeric(xArrBumonCD(xIdx), 4, 0)               '部門CD
        Call xParameterList.AddVarchar(xArrNohimbi(xIdx), 10)                 '納品日
        Call xParameterList.AddVarchar(Request("strShokuzaiCD"), 13)          '食材CD
	    Call xParameterList.AddNumeric(Request("lngShiiresakiCD"), 8, 0)      '仕入先CD
	    Call xParameterList.AddNumeric(Request("lngHaisoBumonCD"), 8, 0)      '配送部門CD
	    Call xParameterList.AddNumeric(Request("intHaisoPatternCD"), 4, 0)    '配送パターンCD

        'アクションログ出力
        Call asPutUserActionLog_Tekiyo_Update_Start(Request("strShokuzaiCD"),Request("intHaisoPatternCD"),xArrNohimbi(xIdx),xArrTekiyoCD(xIdx),xstrTekiyoMongon)
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afUpdateTekiyo(meisai_layer_Shokuzai.asp)", apstrLogName, apblnConst_DebugMode)
        If xResultCode <> SQL_SUCCESS Then
            'DBアクセスエラー
            apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
            objConn.RollbackTrans
            Set xParameterList = Nothing
            'アクションログ出力
            Call asPutUserActionLog_Tekiyo_Update_End("NG")
            Exit Function
        End If
    Next
    objConn.CommitTrans
    'アクションログ出力
    Call asPutUserActionLog_Tekiyo_Update_End("OK")

    afUpdateTekiyo = True

    Set xParameterList = Nothing

End Function

'************************************************************************
'*	関数名	    : asCreateHtml_Display
'*	機能概要    : HTMLを生成
'*	引数	    : 無し
'*	備考	    :
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 14.8.29 商品情報表示レイヤーを利用 by 末永
'*              : Rev 15.05.21 No.15_014 全部門発注タブレット対応（Edge対応） by 安田
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 18.4.2  【保守対応】商品情報レイヤの摘要文言テキストボックスでEnter押下時のエラー対応 by 末永
'************************************************************************
Sub asCreateHtml_Display()
    Dim xIdx
    Dim xIdx_Tekiyo

'レイヤ内HTMLを作成%>
<%'摘要入力%>
<%If afIsDisplayTekiyo() Then%>
<form name='frmTekiyo'>
    【摘要入力】
    <div id='idDivTekiyo'>
        <table>
            <tr>
                <td>
                    <table class="tbl_radius tbl_shadow">
                        <%If cfGetDeviceTypeWithoutOS() <> G_CON_DEVICE_SMARTPHONE Then%>
                            <!--PC・タブレットの場合-->
                            <tr>
                                <td class="sub_cell_header cell_center Nouhinbi_Width">
                                    納品日
                                </td>
                                <%If Request("intZenBumonFlag") = 1 Then%>
                                    <td class="sub_cell_header cell_center BumonMei_Width">
                                        部門名
                                    </td>
                                <%End If%>
                                <%If afIsDisplayTekiyoMeisho() Then%>
                                    <td class="sub_cell_header cell_center TekiyoMeisho_Width">
                                        摘要名称
                                    </td>
                                <%End If%>
                                <%If afIsDisplayTekiyoMongon() Then%>
                                    <td class="sub_cell_header cell_center TekiyoMongon_Width">
                                        摘要文言(全角30文字)
                                    </td>
                                <%End If%>
                            </tr>
                            <%For xIdx_Tekiyo = 0 To Ubound(apWorkTekiyoData,2) %>
                                <tr>
                                    <!--納品日-->
                                    <%If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_SMARTPHONE Then%>
                                        <td class="sub_cell_header cell_center">
                                            納品日
                                        </td>
                                    <%End If%>
                                    <td class="sub_cell_field cell_center">
                                        <span><%=Right(apWorkTekiyoData(4,xIdx_Tekiyo),5)%></span>
                                        <input type="hidden" class='clsHidTekiyoNohimbi' value="<%=apWorkTekiyoData(4,xIdx_Tekiyo)%>" />
                                    </td>
                                    <!--部門名-->
                                    <%If Request("intZenBumonFlag") = 1 Then%>
                                        <td class="sub_cell_field cell_left">
                                            <span><%=apWorkTekiyoData(3,xIdx_Tekiyo)%></span>
                                        </td>
                                    <%End If %>
                                    <input type="hidden" class='clsHidBumonCD' value="<%=apWorkTekiyoData(2,xIdx_Tekiyo)%>" />
                                    <!--摘要名称-->
                                    <%If afIsDisplayTekiyoMeisho() Then%>
                                        <%If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_SMARTPHONE Then%>
                                            </tr>
                                            <tr>
                                            <td class="sub_cell_header cell_center">
                                                摘要名称
                                            </td>
                                        <%End If%>
                                        <td class="sub_cell_field">
	                                        <select id="idTekiyoMeishoSelector" class="sel_100per clsTekiyoMeishoSelector">
                                                <%Call csMakeTblList(apTekiyoMeishoData,Ubound(apTekiyoMeishoData),0,1,apWorkTekiyoData(0,xIdx_Tekiyo)) %>
	                                        </select>
                                            <%For xIdx = 0 To Ubound(apTekiyoMeishoData,2)%>
                                                <input type="hidden" class='clsHidTekiyoMongon' value="<%=apTekiyoMeishoData(2,xIdx) %>" />
                                            <%Next%>
                                        </td>
                                    <%End If %>
                                    <!--摘要文言-->
                                    <%If afIsDisplayTekiyoMongon() Then%>
                                        <%If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_SMARTPHONE Then%>
                                            </tr>
                                            <tr>
                                            <td class="sub_cell_header cell_center">
                                                摘要文言(全角30文字)
                                            </td>
                                        <%End If%>
                                        <td class="sub_cell_field">
                                            <input type="text" id='idTekiyoMongon' class="txt_100per clsTekiyoMongon" maxlength="60" value='<%=apWorkTekiyoData(1,xIdx_Tekiyo)%>'/>
                                        </td>
                                    <%End If %>
                                </tr>
                            <%Next%>
                        <%Else%>
                            <!--スマホの場合-->
                            <colgroup>
	                            <col width="40%">
	                            <col width="*">
                            </colgroup>
                            <%For xIdx_Tekiyo = 0 To Ubound(apWorkTekiyoData,2) %>
                                <tr>
                                    <!--納品日-->
                                    <td class="sub_cell_header cell_center">
                                        納品日
                                    </td>
                                    <td class="sub_cell_field cell_center">
                                        <span><%=Right(Request("strNohimbi"),5)%></span>
                                        <input type="hidden" class='clsHidTekiyoNohimbi' value="<%=Request("strNohimbi")%>" />
                                    </td>
                                    <!--部門名-->
                                    <input type="hidden" class='clsHidBumonCD' value="<%=apWorkTekiyoData(2,xIdx_Tekiyo)%>" />
                                </tr>
                                <!--摘要名称-->
                                <%If afIsDisplayTekiyoMeisho() Then%>
                                    <tr>
                                        <td class="sub_cell_header cell_center">
                                            摘要名称
                                        </td>
                                        <td class="sub_cell_field">
	                                        <select id="idTekiyoMeishoSelector" class="sel_100per clsTekiyoMeishoSelector">
                                                <%Call csMakeTblList(apTekiyoMeishoData,Ubound(apTekiyoMeishoData),0,1,apWorkTekiyoData(0,xIdx_Tekiyo)) %>
	                                        </select>
                                            <%For xIdx = 0 To Ubound(apTekiyoMeishoData,2)%>
                                                <input type="hidden" class='clsHidTekiyoMongon' value="<%=apTekiyoMeishoData(2,xIdx) %>" />
                                            <%Next%>
                                        </td>
                                    </tr>
                                <%End If %>
                                <!--摘要文言-->
                                <%If afIsDisplayTekiyoMongon() Then%>
                                    <tr>
                                        <td class="sub_cell_header cell_center">
                                            摘要文言<br />
                                            (全角30文字)
                                        </td>
                                        <td class="sub_cell_field">
                                            <input type="text" id='idTekiyoMongon' class="txt_100per clsTekiyoMongon" maxlength="60" value='<%=apWorkTekiyoData(1,xIdx_Tekiyo)%>'/>
                                        </td>
                                    </tr>
                                <%End If %>
                            <%Next%>
                        <%End If%>
                    </table>
                </td>
            </tr>
            <tr>
                <td align="right">
                    <img src="<% = G_CON_IMG_BTN_SUB_RESET %>" alt="入力リセット" class="img_button" id='idReset'>
                    <img src="<% = G_CON_IMG_BTN_SUB_INSERT %>" alt="登録" class="img_button" id='idTouroku'>
                </td>
            </tr>
        </table>
    </div>
    <%If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_SMARTPHONE Then%>
        <br />
        <br />
        <br />
    <%End If %>
    <input type="hidden" id='idHidTekiyoMeishoSelector' />
    <input type="hidden" id='idHidTekiyoMongon' />
    <% 'テキストボックスが1つの場合にEnter押下時submitが動くので、ダミーテキストボックスで対応 %>
    <input type="text" id='Dummy' style="display:none;"/> 

</form>
<%End If %>
<script type="text/javascript">
<!--
    $(function () {

<%If afIsDisplayTekiyo() Then%>
        //摘要名称変更時、摘要文言をセットする
        $(".clsTekiyoMeishoSelector").bind("keyup change", function (e) {
            var xIdx_Row
            var xIdx_Meisho

            //変更された行のインデックスを取得
            xIdx_Row = $(".clsTekiyoMeishoSelector").index(this);

            //変更された行の選択された摘要名称のインデックスを取得
            xIdx_Meisho = $('.clsTekiyoMeishoSelector option:selected').eq(xIdx_Row).index();

            //変更された行の摘要文言に摘要名称をセット
            $(".clsTekiyoMongon").eq(xIdx_Row).val($(".clsHidTekiyoMongon").eq(xIdx_Meisho).val());
        })

        //入力リセット押下時
        $("#idReset").click(function () {
            frmTekiyo.reset();
        });

        //登録押下時
        $("#idTouroku").click(function () {
            asTekiyoUpdate();
        });
<%End If %>

<%If Len(apImgSrc) Then %>
        //画像押下時
        $("#idImage").click(function () {
            asPopupImage();
        });
<%End If%>

            <%If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_SMARTPHONE Then%>
                $("#idLayer_Shokuzai").width('auto');
            <%End If%>
    })

<%If afIsDisplayTekiyo() Then%>
<%
'************************************************************************
'*	JS関数名    : asTekiyoUpdate
'*	機能概要    : 摘要登録処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 15.05.21 No.15_014 全部門発注タブレット対応（Edge対応） by 安田
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function asTekiyoUpdate() {

	// 入力チェック
	if (!afCheckInput()) {
        return;
    };

    //登録してよろしいですか？
    if (!confirm('<%=MSG_COMF002 %>')) {
        return;
    }

	// ajaxWait画像を表示
	afAjaxWaitShow()

    //摘要CDと適用文言をloadされるDIVの外に退避、コールバックで使用
    $("#idHidTekiyoMeishoSelector").val($("#idTekiyoMeishoSelector").val());
    $("#idHidTekiyoMongon").val($("#idTekiyoMongon").val());
    $("#idDivTekiyo").removeClass('BoldRed');

    //更新内容をCSV形式で生成
    var xBumonCDCsv      = '';  //部門CD
    var xTekiyoCDCsv     = '';  //摘要CD
    var xTekiyoMongonCsv = '';  //摘要文言
    var xNohimbiCsv      = '';  //納品日
    var xIdx_Bumon
    var xTekiyoExistFlag = false;
    $(".clsHidBumonCD").each(function(){
        if (xBumonCDCsv != '') {
            xBumonCDCsv      += ',';
            xTekiyoCDCsv     += ',';
            xTekiyoMongonCsv += ',';
            xNohimbiCsv      += ',';
        }
        xIdx_Bumon = $(".clsHidBumonCD").index(this);
        xBumonCDCsv      += $(".clsHidBumonCD").eq(xIdx_Bumon).val();
        if ($(".clsTekiyoMeishoSelector").eq(xIdx_Bumon).val() == undefined) {
            xTekiyoCDCsv     += 0;
        } else {
            xTekiyoCDCsv     += $(".clsTekiyoMeishoSelector").eq(xIdx_Bumon).val();
        }
        xNohimbiCsv      += $(".clsHidTekiyoNohimbi").eq(xIdx_Bumon).val();
        if ($(".clsTekiyoMongon").eq(xIdx_Bumon).val() == undefined) {
            xTekiyoMongonCsv += '';
        }else {
            xTekiyoMongonCsv += $(".clsTekiyoMongon").eq(xIdx_Bumon).val();
        }

        if ($(".clsTekiyoMeishoSelector").eq(xIdx_Bumon).val() != 0 || ($(".clsTekiyoMongon").eq(xIdx_Bumon).val() !='' && $(".clsTekiyoMongon").eq(xIdx_Bumon).val() != undefined )) {
            xTekiyoExistFlag = true;
        }
    });

	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName          : '<%=apstrLogName%>'
		, intShoriMode        : '<%=P_CON_SHORI_MODE_TEKIYO_UPDATE%>'
		, strCreateDateTime   : '<%=Request("strCreateDateTime")%>'
		, intTenpoCD          : <%=Request("intTenpoCD")%>
		, intBumonCD          : <%=Request("intBumonCD")%>
		, intBumonCDCsv       : xBumonCDCsv
		, intTekiyoCDCsv      : xTekiyoCDCsv
		, strTekiyoMongonCsv  : afAjaxSearch_EscapeSJIS(xTekiyoMongonCsv)
		, strNohimbiCsv       : xNohimbiCsv
		, intTekiyoKubun      : <%=Request("intTekiyoKubun")%>
		, strNohimbi          : '<%=Request("strNohimbi")%>'
		, strShokuzaiCD       : '<%=Request("strShokuzaiCD")%>'
		, lngShiiresakiCD     : <%=Request("lngShiiresakiCD")%>
		, lngHaisoBumonCD     : <%=Request("lngHaisoBumonCD")%>
		, intHaisoPatternCD   : <%=Request("intHaisoPatternCD")%>
        , intTekiyoExistFlag  : xTekiyoExistFlag
	}

	asDebugShowMap(xDataMap)

	csAspitLoad({
	    selector   : "#idDivTekiyo"
        ,name       : "asTekiyoUpdate"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../thf020/meisai_layer_Shokuzai.asp"
        ,data       : xDataMap
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            switch (responseText) {
                case '<%=G_CON_RESULT_CODE_NG_RETRY_POSSIBLE %>':   // タイムアウト
                    afShowErrorMessage("idDivTekiyo", "<%=MSG_ERR001%>");
                    break;
                case '<%=G_CON_RESULT_CODE_NG %>':   // エラー
                    afShowErrorMessage("idDivTekiyo", "<%=MSG_ERR057%>");
                    break;
                default:	                            // 正常終了
                    //一覧の摘要列を更新
                    if ($("#idTekiyoExistFlag").val() == "true"){
                        //いずれかの摘要CD != 0 or 適用文言 != '' の場合
                        $(".TEKIYO_Meisai").eq(<%=Request("intIndex")%>).text('有');
                    }else{
                        //摘要CD = 0 かつ 適用文言 = '' の場合
                        $(".TEKIYO_Meisai").eq(<%=Request("intIndex")%>).text('');
                    }
                    break;
            }
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            // ajaxエラー
            afShowErrorMessage("idDivTekiyo", "<%=MSG_ERR057%>");
            <%If apblnConst_DebugMode Then%>
            // エラー内容をHTML表示
            $("#idDivTekiyo").html(responseText);
            $("#idDivTekiyo").show();
            <%End If%>
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            // ajaxWait画面非表示化
            afAjaxWaitHide();
        }
	});

}

<%
'************************************************************************
'*	JS関数名    : afCheckInput
'*	機能概要    : 適用文言の入力チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 14. 1.21 新規作成 by 田坂
'************************************************************************
%>
function afCheckInput(){
    var xflg;	
    xflg = true;
	/*---------------------- */
	/* 適用文言              */
	/*---------------------- */	
    $(".clsTekiyoMongon").each(function(){

        //SQLチェック
        cfValidateSQL($(this).get()[0])

        //半角カンマチェック
	    if ($(this).val().indexOf(",") != -1) {
		    alert("半角カンマは使用できません");
		    $(this).focus();
            xflg = false;
		    return false;
	    }

        //全角文字数チェック
        if (!cfValidateZenkakuLength($(this).get()[0],60)) {
            xflg = false;
		    return false;
        }
    })

    return xflg;
}

<%End If %>

// -->
</script>
<%
End Sub

'************************************************************************
'*  関数名      : afIsDisplayTekiyo
'*  機能概要    : 摘要の表示非表示を取得
'*  引数        : 無し
'*  戻り値      : True:表示、False:非表示
'*  備考        :
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'************************************************************************
Function afIsDisplayTekiyo
    afIsDisplayTekiyo = False
    If CLng(Request("intTekiyoKubun")) <> P_CON_TEKIYOKUBUN_SHIYOFUKA Then
        afIsDisplayTekiyo = True
    End If
End Function

'************************************************************************
'*  関数名      : afIsDisplayTekiyoMeisho
'*  機能概要    : 摘要名称の表示非表示を取得
'*  引数        : 無し
'*  戻り値      : True:表示、False:非表示
'*  備考        :
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'************************************************************************
Function afIsDisplayTekiyoMeisho
    afIsDisplayTekiyoMeisho = False
    If CLng(Request("intTekiyoKubun")) = P_CON_TEKIYOKUBUN_CD Or CLng(Request("intTekiyoKubun")) = P_CON_TEKIYOKUBUN_CD_MONGON Then
        afIsDisplayTekiyoMeisho = True
    End If
End Function

'************************************************************************
'*  関数名      : afIsDisplayTekiyoMongon
'*  機能概要    : 摘要文言の表示非表示を取得
'*  引数        : 無し
'*  戻り値      : True:表示、False:非表示
'*  備考        :
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'************************************************************************
Function afIsDisplayTekiyoMongon
    afIsDisplayTekiyoMongon = False
    If CLng(Request("intTekiyoKubun")) = P_CON_TEKIYOKUBUN_MONGON Or CLng(Request("intTekiyoKubun")) = P_CON_TEKIYOKUBUN_CD_MONGON Then
        afIsDisplayTekiyoMongon = True
    End If
End Function

Sub asCreateHtml_Update()
'************************************************************************
'*  関数名      : asCreateHtml_Update
'*  機能概要    : 更新時Htmlを作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*              : Rev 15.10.2  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
    <span class="BoldRed DispCenter"><%=MSG_INF001%></span>
    <input type="hidden" id="idTekiyoExistFlag" value="<%=Request("intTekiyoExistFlag") %>" />
<%
End Sub

Sub asErrorHtml()
'************************************************************************
'*  関数名      : asErrorHtml
'*  機能概要    : エラーHtmlを作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
    <br />
    <br />
    <%If apProcessingResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE Then%>
    <div class="BoldRed DispCenter"><%=MSG_ERR001%></div>
    <%Else %>
    <div class="BoldRed DispCenter"><%=MSG_ERR057%></div>
    <%End If %>
    <br />
<%
End Sub

%>
