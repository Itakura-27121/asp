<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>

<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../tmf990/const.asp"-->
<!--#INCLUDE FILE="../tmf990/upload_iframe_js.asp"-->

<%
'************************************************************************
'*  ファイル名  : upload_iframe.asp
'*  機能概要    : アップロード用インラインフレーム
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
    Dim aplngTani
    Dim aplngTaisho

    Dim apstrTaniNm
    Dim apstrCreateDate
    Dim aplngKigyoCd 

    Dim apDataCnt
    Dim apDataTbl()
    Dim xCellClass
    Dim apstrMenuMsg
    Dim aplngMenuMKbn
    Dim apstrMessage
    Dim apTani
    Dim apTaishoData

	'DB接続
	If Not cfConnectDatabase Then Response.End

    Call csCollectOperationLog("アップロード画面表示")

    apTani = cfRequestToCLng("lngTani",0)
    apTaishoData = cfRequestToCLng("lngTaisho",0)
	apstrCreateDate = cfSetDatetime()
    aplngKigyoCd = cfRequestToCLng("lngKigyoCd",0)

    '明細情報取得
    If Not(asGetTaishoData()) Then
        Response.Clear()
        Call asErrorHtml()
    Else
        Response.Clear()
        Call asMainHtml()
    End If

    Call cfCloseDatabase


Sub asMainHtml()
'************************************************************************
'*  関数名      : Sub asMainHtml() 
'*  機能概要    : 明細画面表示
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************	
    Dim xIdx

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<%
'CSS読み込み
Call csIncludeCommonCssHtmlHeader()
'Javascript読込
Call csIncludeCommonJavascriptHtmlHeader()
Call asCreateJavascriptHtml_UploadIframe
%>
<link rel="StyleSheet" type="text/css" href="<%= TA_CSS %>">
<link rel="StyleSheet" type="text/css" href="../tmf990/program.css">
<title><%= P_CON_TITLE_BROWSER%></title>
</head>
<body>

    <form enctype="multipart/form-data" id="frmUploadLayer" name="frmUploadLayer" action="upload_layer_ajax_upload.asp" method="post">
                
        <table style="width:760px;">
            <tr><td class="cell_gray" style="width:30px;"></td>
                <td>：<%=apstrMenuMsg%></td>
            </tr>
        </table>
        <table style ="width:800px;">
            <tr>
                <td width="340px">
                    <table class="tbl_radius tbl_shadow tbl_border" style="width:340px;"> 
                        <tr>
	                        <td class="common_search_cell_header cell_center" colspan="2" style="width:100px;">
		                        更新対象
	                        </td>
                        </tr>
                        <tr>
	                        <td class="common_search_cell_header cell_center" style="width:100px;">
		                        <%= apstrTaniNm%>コード
	                        </td>
	                        <td class="common_search_cell_header cell_center" style="width:200px;">
		                        <%= apstrTaniNm%>名称
	                        </td>
                        </tr>
                    </table>
                    <div id="divMeisai_Header" style="overflow-y:auto; height:170px;width:360px;margin-top:-1px;">
                        <table style ="border-color:blue;width:340px;"> 
                            <%For xIdx = 0 To Ubound(apDataTbl,2)
                                If (apDataTbl(2, xIdx) = "0") Then
                                    xCellClass = "cell_gray"
                                Else
                                    xCellClass = "cell_field"
                                End If    
                            %>
                            <tr>
	                            <td class="<%= xCellClass%> cell_right" style="width:100px;">
		                            <% = apDataTbl(0, xIdx) %>
	                            </td>
	                            <td class="<%= xCellClass%> cell_left" style="width:200px;">
		                            <% = apDataTbl(1, xIdx) %>
	                            </td>
                            </tr>
                            <%Next%>
                        </table>
                    </div>         
                </td>
                <td width="20px">
                </td>
                <td width="400px" style="vertical-align: top;padding-top:30px;">
                    <table class="tbl_radius tbl_shadow tbl_border" style="width:100%;">
                        <tr>
	                        <td class="common_search_cell_header cell_center" style="width:80px;">
		                        送信ファイル
	                        </td>
	                        <td class="cell_field cell_center">
                                <input type="file" id="idFilePath" name="nameFilePath" style="background-color:white;width:100%;" onKeyPress="return submitStop(event);"/>
	                        </td>
                        </tr>
                    </table>
                    <br />
                     <div>
                        <img class="img_right img_button" id="idSend" alt="送信" title='送信' src="<% = G_CON_IMG_BTN_SUB_TRANSMIT %>">
                    </div>                                 
                </td>
            </tr>
        </table>
 
        <br /> 
        <input type="hidden" id="hidCreateDate" name="hidCreateDate" value="<% = apstrCreateDate %>">
        <input type="hidden" id="hidTani" name="hidTani" value="<% = apTani %>">
        <input type="hidden" id="hidTaishoData" name="hidTaishoData" value="<% = apTaishoData %>">
    </form>

</body>
</html>
<%
End Sub
%>
<%
Function asGetTaishoData()
'************************************************************************
'*  関数名      : Function asGetTaishoData
'*  機能概要    : 対象データ取得処理
'*  引数        : なし
'*  戻り値      : なし
'*  備考        :
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'************************************************************************
    asGetTaishoData = False

    aplngTani = cfRequestToCLng("lngTani",0)
    aplngTaisho = cfRequestToCLng("lngTaisho",0)
    aplngMenuMKbn = 0

    If (aplngTani = 0) Then
    '業態
        apstrTaniNm = "業態"

        If (aplngTaisho = 0) Then
        '対象データ：ﾒﾆｭｰ⇒WM_ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞ
            If Not(afInsGetMenu()) Then
                Exit Function
            End If
            apstrMenuMsg = "メニューグループが設定されていないため、アップロードによる更新の対象外となります"
        Else
        '対象データ：ﾒﾆｭｰ部門⇒WM_ﾒﾆｭｰ部門ｱｯﾌﾟﾛｰﾄﾞ
            If Not(afInsGetMenuBumon()) Then
                Exit Function
            End If
            apstrMenuMsg = "メニューグループが設定されていないため、メニュー部門マスタは登録されません"
        End If

    Else
    '店舗
        apstrTaniNm = "店舗"
        If (aplngTaisho = 0) Then
        '対象データ：ﾒﾆｭｰ⇒WM_店舗ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞ
            If Not(afInsGetTenpoMenu()) Then
                Exit Function
            End If
            apstrMenuMsg = "メニューグループが設定されていないため、アップロードによる更新の対象外となります"
            aplngMenuMKbn = 1
        Else
        '対象データ：ﾒﾆｭｰ部門⇒WM_店舗ﾒﾆｭｰ部門ｱｯﾌﾟﾛｰﾄﾞ 
            If Not(afInsGetTenpoMenuBumon()) Then
                Exit Function
            End If
            apstrMenuMsg = "メニューグループが設定されていないため、店舗メニュー部門マスタは登録されません"
        End If

    End If    
    	
    asGetTaishoData = True
End Function
%>
<%
Function afDelWMTable(ByVal WMTableName)
'************************************************************************
'*  関数名      : Function afDelWM_Menu
'*  機能概要    : WM_ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞの事前削除処理
'*  引数        : WMTableName : 事前削除するワークテーブル名
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 藤本
'************************************************************************
Dim xSql
Dim xParameterList
Dim xResultCode
Dim xRecCnt

	afDelWMTable = False
	
	Set xParameterList = New ParameterList

    xSql = "DELETE FROM " & WMTableName
	xSql = xSql & " WHERE SESSIONID = ? AND 作成日付 = ? "
    Call xParameterList.AddVarchar(session.SessionID, 20)
    Call xParameterList.AddVarchar(apstrCreateDate, 19)

    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, "afDelWMTable(upload_iframe.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    'DBエラー発生時
		    apstrMessage = MSG_ERR001
        Else
		    'DBエラー発生時
		    apstrMessage = MSG_ERR057
        End If
        Set xParameterList = Nothing
		Exit Function
    End Select
    
    Set xParameterList = Nothing

    afDelWMTable = True
End Function
%>
<%
Function afInsGetMenu()
'************************************************************************
'*  関数名      : Function afInsGetMenu
'*  機能概要    : WM_ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞの登録・取得処理
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'************************************************************************
Dim xSql
Dim xParameterList
Dim xRecCnt
Dim xResultCode
Dim xGyotaiArray
Dim xIdx	

	afInsGetMenu = False

    'WM_ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞの事前削除
	afDelWMTable("WM_ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞ")

	Set xParameterList = New ParameterList

    xGyotaiArray = Split(cfRequestToCStr("strGyotaiCd"),",")

	xSql = "INSERT INTO WM_ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞ "
	xSql = xSql & " (SESSIONID,作成日付,企業CD,業態CD) "
	xSql = xSql & " SELECT ?, ?, 企業CD, 業態CD "
	xSql = xSql & " FROM M_業態 "
	xSql = xSql & " WHERE 企業CD = ? "
    Call xParameterList.AddVarchar(session.SessionID, 20)
    Call xParameterList.AddVarchar(apstrCreateDate, 19)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)

    If (cfRequestToCStr("strGyotaiCd") <> "") Then
	    xSql = xSql & " AND 業態CD IN ( "
        For xIdx = 0 To Ubound(xGyotaiArray)
            If xIdx <> 0 Then
                xSql = xSql & ","
            End If
            xSql = xSql & "?"
		    Call xParameterList.AddNumeric(xGyotaiArray(xIdx), 4, 0)	'業態CD:Numeric(4, 0)
        Next 
	    xSql = xSql & " ) "
    End If

    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, "afInsGetMenu(upload_iframe.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    'DBエラー発生時
		    apstrMessage = MSG_ERR001
        Else
		    'DBエラー発生時
		    apstrMessage = MSG_ERR057
        End If
        Set xParameterList = Nothing
		Exit Function
    End Select
        
    xParameterList.Clear()

	'SQL文
	xSql = "SELECT"
	xSql = xSql & " WM_ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞ.業態CD "
	xSql = xSql & ",M_業態.業態名称 "
	xSql = xSql & ",CASE WHEN M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD IS NULL THEN 0 ELSE 1 END AS ﾒﾆｭｰｸﾞﾙｰﾌﾟﾌﾗｸﾞ "

	xSql = xSql & " FROM WM_ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞ "
	xSql = xSql & " INNER JOIN M_業態 "
	xSql = xSql & " ON  WM_ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞ.企業CD = M_業態.企業CD "
	xSql = xSql & " AND WM_ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞ.業態CD = M_業態.業態CD "
	xSql = xSql & " LEFT JOIN M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ "
	xSql = xSql & " ON  WM_ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞ.企業CD = M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD "
	xSql = xSql & " AND WM_ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞ.業態CD = M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.業態CD "

	xSql = xSql & " WHERE WM_ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞ.SESSIONID = ? "
	xSql = xSql & " AND WM_ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞ.作成日付 = ? "

	xSql = xSql & " GROUP BY WM_ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞ.業態CD "
	xSql = xSql & "         ,M_業態.業態名称 "
	xSql = xSql & "         ,CASE WHEN M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD IS NULL THEN 0 ELSE 1 END "

	xSql = xSql & " ORDER BY CASE WHEN M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD IS NULL THEN 0 ELSE 1 END "
	xSql = xSql & "         ,WM_ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞ.業態CD "


    Call xParameterList.AddVarchar(session.SessionID, 20)
    Call xParameterList.AddVarchar(apstrCreateDate, 19)
	
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apDataCnt, apDataTbl, "afInsGetMenu(upload_iframe.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        apstrMessage = MSG_ERR001
        Set xParameterList = Nothing
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apstrMessage = MSG_ERR001
        Else
			apstrMessage = MSG_ERR057
        End If
        Set xParameterList = Nothing
		Exit Function
    End Select

	Set xParameterList = Nothing

    afInsGetMenu = True
	
End Function
Function afInsGetMenuBumon()
'************************************************************************
'*  関数名      : Function afInsGetMenuBumon
'*  機能概要    : WM_ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞの登録・取得処理
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'************************************************************************
Dim xSql
Dim xParameterList
Dim xRecCnt
Dim xResultCode
Dim xGyotaiArray
Dim xIdx	

	afInsGetMenuBumon = False

    'WM_ﾒﾆｭｰ部門ｱｯﾌﾟﾛｰﾄﾞの事前削除
	afDelWMTable("WM_ﾒﾆｭｰ部門ｱｯﾌﾟﾛｰﾄﾞ")
	
	Set xParameterList = New ParameterList
    xGyotaiArray = Split(cfRequestToCStr("strGyotaiCd"),",")

	xSql = "INSERT INTO WM_ﾒﾆｭｰ部門ｱｯﾌﾟﾛｰﾄﾞ "
	xSql = xSql & " (SESSIONID,作成日付,企業CD,業態CD) "
	xSql = xSql & " SELECT ?, ?, 企業CD, 業態CD "
	xSql = xSql & " FROM M_業態 "
	xSql = xSql & " WHERE 企業CD = ? "
    Call xParameterList.AddVarchar(session.SessionID, 20)
    Call xParameterList.AddVarchar(apstrCreateDate, 19)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)

    If (cfRequestToCStr("strGyotaiCd") <> "") Then
	    xSql = xSql & " AND 業態CD IN ( "
        For xIdx = 0 To Ubound(xGyotaiArray)
            If xIdx <> 0 Then
                xSql = xSql & ","
            End If
            xSql = xSql & "?"
		    Call xParameterList.AddNumeric(xGyotaiArray(xIdx), 4, 0)	'店舗CD:Numeric(4, 0)
        Next 
	    xSql = xSql & " ) " 
    End If

    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, "afInsGetMenuBumon(upload_iframe.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    'DBエラー発生時
		    apstrMessage = MSG_ERR001
        Else
		    'DBエラー発生時
		    apstrMessage = MSG_ERR057
        End If
        Set xParameterList = Nothing
		Exit Function
    End Select

    xParameterList.Clear()

	'SQL文
	xSql = "SELECT"
	xSql = xSql & " WM_ﾒﾆｭｰ部門ｱｯﾌﾟﾛｰﾄﾞ.業態CD "
	xSql = xSql & ",M_業態.業態名称 "
	xSql = xSql & ",CASE WHEN M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD IS NULL THEN 0 ELSE 1 END AS ﾒﾆｭｰｸﾞﾙｰﾌﾟﾌﾗｸﾞ "

	xSql = xSql & " FROM WM_ﾒﾆｭｰ部門ｱｯﾌﾟﾛｰﾄﾞ "
	xSql = xSql & " INNER JOIN M_業態 "
	xSql = xSql & " ON  WM_ﾒﾆｭｰ部門ｱｯﾌﾟﾛｰﾄﾞ.企業CD = M_業態.企業CD "
	xSql = xSql & " AND WM_ﾒﾆｭｰ部門ｱｯﾌﾟﾛｰﾄﾞ.業態CD = M_業態.業態CD "
	xSql = xSql & " LEFT JOIN M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ "
	xSql = xSql & " ON  WM_ﾒﾆｭｰ部門ｱｯﾌﾟﾛｰﾄﾞ.企業CD = M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD "
	xSql = xSql & " AND WM_ﾒﾆｭｰ部門ｱｯﾌﾟﾛｰﾄﾞ.業態CD = M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.業態CD "

	xSql = xSql & " WHERE WM_ﾒﾆｭｰ部門ｱｯﾌﾟﾛｰﾄﾞ.SESSIONID = ? "
	xSql = xSql & " AND WM_ﾒﾆｭｰ部門ｱｯﾌﾟﾛｰﾄﾞ.作成日付 = ? "

	xSql = xSql & " GROUP BY WM_ﾒﾆｭｰ部門ｱｯﾌﾟﾛｰﾄﾞ.業態CD "
	xSql = xSql & "         ,M_業態.業態名称 "
	xSql = xSql & "         ,CASE WHEN M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD IS NULL THEN 0 ELSE 1 END "

	xSql = xSql & " ORDER BY CASE WHEN M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD IS NULL THEN 0 ELSE 1 END "
	xSql = xSql & "         ,WM_ﾒﾆｭｰ部門ｱｯﾌﾟﾛｰﾄﾞ.業態CD "


    Call xParameterList.AddVarchar(session.SessionID, 20)
    Call xParameterList.AddVarchar(apstrCreateDate, 19)
	
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apDataCnt, apDataTbl, "afInsGetMenuBumon(upload_iframe.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        apstrMessage = MSG_ERR001
        Set xParameterList = Nothing
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apstrMessage = MSG_ERR001
        Else
			apstrMessage = MSG_ERR057
        End If
        Set xParameterList = Nothing
		Exit Function
    End Select

	Set xParameterList = Nothing

    afInsGetMenuBumon = True
	
End Function

Function afInsGetTenpoMenu()
'************************************************************************
'*  関数名      : Function afInsGetTenpoMenu
'*  機能概要    : WM_店舗ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞの登録・取得処理
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'************************************************************************
Dim xSql
Dim xParameterList
Dim xRecCnt
Dim xResultCode
Dim xTenpoArray
Dim xGyotaiArray
Dim xIdx	

	afInsGetTenpoMenu = False

    'WM_店舗ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞの事前削除
	afDelWMTable("WM_店舗ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞ")
	
	Set xParameterList = New ParameterList
    xTenpoArray = Split(cfRequestToCStr("strTenpoCd"),",")
    xGyotaiArray = Split(cfRequestToCStr("strGyotaiCd"),",")

	xSql = "INSERT INTO WM_店舗ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞ "
	xSql = xSql & " (SESSIONID,作成日付,企業CD,店舗CD) "
	xSql = xSql & " SELECT ?, ?, M_店舗.企業CD, M_店舗.店舗CD "
    Call xParameterList.AddVarchar(session.SessionID, 20)
    Call xParameterList.AddVarchar(apstrCreateDate, 19)

	xSql = xSql & " FROM M_店舗 "
    xSql = xSql & " INNER JOIN ("			
    xSql = xSql &   cfGetSelectedTenpoSubQuery_Param(Right(SESSION("PROCID"),1), aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, cfRequestToCStr("strKitenDay"), aplngKigyoCd, "0",xParameterList)			
    xSql = xSql & " ) WK_選択店舗 "			
    xSql = xSql & " ON  M_店舗.企業CD = WK_選択店舗.企業CD"			
    xSql = xSql & "	AND	M_店舗.店舗CD = WK_選択店舗.店舗CD "	
    xSql = xSql & "	Where M_店舗.店舗区分 = 0 "	

    '業態・店舗選択時
	If (cfRequestToCStr("strGyotaiCd") <> "" And  cfRequestToCStr("strTenpoCd") <> "") Then
	    xSql = xSql & " AND (M_店舗.業態CD IN ( "
        For xIdx = 0 To Ubound(xGyotaiArray)
            If xIdx <> 0 Then
                xSql = xSql & ","
            End If
            xSql = xSql & "?"
		    Call xParameterList.AddNumeric(xGyotaiArray(xIdx), 4, 0)	    '業態CD:Numeric(4, 0)
        Next 
	    xSql = xSql & " ) "

	    xSql = xSql & " Or WK_選択店舗.表示順 IN ( "
        For xIdx = 0 To Ubound(xTenpoArray)
            If xIdx <> 0 Then
                xSql = xSql & ","
            End If
            xSql = xSql & "?"
		    Call xParameterList.AddNumeric(xTenpoArray(xIdx), 4, 0)	        '店舗CD:Numeric(4, 0)
        Next 
	    xSql = xSql & " )) "
		    
	Else
		'業態選択時
        If (cfRequestToCStr("strGyotaiCd") <> "") Then
	        xSql = xSql & " AND M_店舗.業態CD IN ( "
            For xIdx = 0 To Ubound(xGyotaiArray)
                If xIdx <> 0 Then
                    xSql = xSql & ","
                End If
                xSql = xSql & "?"
		        Call xParameterList.AddNumeric(xGyotaiArray(xIdx), 4, 0)	'業態CD:Numeric(4, 0)
            Next 
	        xSql = xSql & " ) "
        End If

		'店舗選択時
		if (cfRequestToCStr("strTenpoCd") <> "") Then
	        xSql = xSql & " AND WK_選択店舗.表示順 IN ( "
            For xIdx = 0 To Ubound(xTenpoArray)
                If xIdx <> 0 Then
                    xSql = xSql & ","
                End If
                xSql = xSql & "?"
		        Call xParameterList.AddNumeric(xTenpoArray(xIdx), 4, 0)	    '店舗CD:Numeric(4, 0)
            Next 
	        xSql = xSql & " ) "

		End If
	End If

    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, "afInsGetTenpoMenu(upload_iframe.asp.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    'DBエラー発生時
		    apstrMessage = MSG_ERR001
        Else
		    'DBエラー発生時
		    apstrMessage = MSG_ERR057
        End If
        Set xParameterList = Nothing
		Exit Function
    End Select

        
    xParameterList.Clear()

	'SQL文
	xSql = "SELECT"
	xSql = xSql & " WM_店舗ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞ.店舗CD "
	xSql = xSql & ",M_店舗.店舗名称 "
	xSql = xSql & ",CASE WHEN M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD IS NULL THEN 0 ELSE 1 END AS ﾒﾆｭｰｸﾞﾙｰﾌﾟﾌﾗｸﾞ "

	xSql = xSql & " FROM WM_店舗ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞ "
	xSql = xSql & " INNER JOIN M_店舗 "
	xSql = xSql & " ON  WM_店舗ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞ.企業CD = M_店舗.企業CD "
	xSql = xSql & " AND WM_店舗ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞ.店舗CD = M_店舗.店舗CD "
	xSql = xSql & " LEFT JOIN M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ "
	xSql = xSql & " ON  M_店舗.企業CD = M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD "
	xSql = xSql & " AND M_店舗.業態CD = M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.業態CD "

	xSql = xSql & " WHERE WM_店舗ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞ.SESSIONID = ? "
	xSql = xSql & " AND WM_店舗ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞ.作成日付 = ? "

	xSql = xSql & " GROUP BY WM_店舗ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞ.店舗CD "
	xSql = xSql & "         ,M_店舗.店舗名称 "
	xSql = xSql & "         ,CASE WHEN M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD IS NULL THEN 0 ELSE 1 END "

	xSql = xSql & " ORDER BY CASE WHEN M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD IS NULL THEN 0 ELSE 1 END "
	xSql = xSql & "         ,WM_店舗ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞ.店舗CD "


    Call xParameterList.AddVarchar(session.SessionID, 20)
    Call xParameterList.AddVarchar(apstrCreateDate, 19)
	
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apDataCnt, apDataTbl, "afInsGetTenpoMenu(upload_iframe.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        apstrMessage = P_CON_MSG_SHORI_TAISHO_NASHI
        Set xParameterList = Nothing
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apstrMessage = MSG_ERR001
        Else
			apstrMessage = MSG_ERR057
        End If
        Set xParameterList = Nothing
		Exit Function
    End Select

	Set xParameterList = Nothing

    afInsGetTenpoMenu = True
	
End Function
Function afInsGetTenpoMenuBumon()
'************************************************************************
'*  関数名      : Function afInsGetTenpoMenuBumon
'*  機能概要    : WM_店舗ﾒﾆｭｰ部門ｱｯﾌﾟﾛｰﾄﾞの登録・取得処理
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'************************************************************************
Dim xSql
Dim xParameterList
Dim xRecCnt
Dim xResultCode
Dim xTenpoArray
Dim xGyotaiArray
Dim xIdx	

	afInsGetTenpoMenuBumon = False

    'WM_店舗ﾒﾆｭｰ部門ｱｯﾌﾟﾛｰﾄﾞの事前削除
	afDelWMTable("WM_店舗ﾒﾆｭｰ部門ｱｯﾌﾟﾛｰﾄﾞ")
	
	Set xParameterList = New ParameterList
    xTenpoArray = Split(cfRequestToCStr("strTenpoCd"),",")
    xGyotaiArray = Split(cfRequestToCStr("strGyotaiCd"),",")

	xSql = "INSERT INTO WM_店舗ﾒﾆｭｰ部門ｱｯﾌﾟﾛｰﾄﾞ "
	xSql = xSql & " (SESSIONID,作成日付,企業CD,店舗CD) "
	xSql = xSql & " SELECT ?, ?, M_店舗.企業CD, M_店舗.店舗CD "
    Call xParameterList.AddVarchar(session.SessionID, 20)
    Call xParameterList.AddVarchar(apstrCreateDate, 19)

	xSql = xSql & " FROM M_店舗 "
    xSql = xSql & " INNER JOIN ("			
    xSql = xSql &   cfGetSelectedTenpoSubQuery_Param(Right(SESSION("PROCID"),1), aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, cfRequestToCStr("strKitenDay"), aplngKigyoCd, "0",xParameterList)			
    xSql = xSql & " ) WK_選択店舗 "			
    xSql = xSql & " ON  M_店舗.企業CD = WK_選択店舗.企業CD"			
    xSql = xSql & "	AND	M_店舗.店舗CD = WK_選択店舗.店舗CD "	
    xSql = xSql & "	Where M_店舗.店舗区分 = 0 "	

    '業態・店舗選択時
	If (cfRequestToCStr("strGyotaiCd") <> "" And  cfRequestToCStr("strTenpoCd") <> "") Then
	    xSql = xSql & " AND (M_店舗.業態CD IN ( "
        For xIdx = 0 To Ubound(xGyotaiArray)
            If xIdx <> 0 Then
                xSql = xSql & ","
            End If
            xSql = xSql & "?"
		    Call xParameterList.AddNumeric(xGyotaiArray(xIdx), 4, 0)	    '業態CD:Numeric(4, 0)
        Next 
	    xSql = xSql & " ) "

	    xSql = xSql & " Or WK_選択店舗.表示順 IN ( "
        For xIdx = 0 To Ubound(xTenpoArray)
            If xIdx <> 0 Then
                xSql = xSql & ","
            End If
            xSql = xSql & "?"
		    Call xParameterList.AddNumeric(xTenpoArray(xIdx), 4, 0)	        '店舗CD:Numeric(4, 0)
        Next 
	    xSql = xSql & " )) "
		    
	Else
		'業態選択時
        If (cfRequestToCStr("strGyotaiCd") <> "") Then
	        xSql = xSql & " AND M_店舗.業態CD IN ( "
            For xIdx = 0 To Ubound(xGyotaiArray)
                If xIdx <> 0 Then
                    xSql = xSql & ","
                End If
                xSql = xSql & "?"
		        Call xParameterList.AddNumeric(xGyotaiArray(xIdx), 4, 0)	'業態CD:Numeric(4, 0)
            Next 
	        xSql = xSql & " ) "
        End If

		'店舗選択時
		if (cfRequestToCStr("strTenpoCd") <> "") Then
	        xSql = xSql & " AND WK_選択店舗.表示順 IN ( "
            For xIdx = 0 To Ubound(xTenpoArray)
                If xIdx <> 0 Then
                    xSql = xSql & ","
                End If
                xSql = xSql & "?"
		        Call xParameterList.AddNumeric(xTenpoArray(xIdx), 4, 0)	    '店舗CD:Numeric(4, 0)
            Next 
	        xSql = xSql & " ) "

		End If
	End If

    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, "afInsGetTenpoMenuBumon(upload_iframe.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    'DBエラー発生時
		    apstrMessage = MSG_ERR001
        Else
		    'DBエラー発生時
		    apstrMessage = MSG_ERR057
        End If
        Set xParameterList = Nothing
		Exit Function
    End Select

        
    xParameterList.Clear()

	'SQL文
	xSql = "SELECT"
	xSql = xSql & " WM_店舗ﾒﾆｭｰ部門ｱｯﾌﾟﾛｰﾄﾞ.店舗CD "
	xSql = xSql & ",M_店舗.店舗名称 "
	xSql = xSql & ",CASE WHEN M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD IS NULL THEN 0 ELSE 1 END AS ﾒﾆｭｰｸﾞﾙｰﾌﾟﾌﾗｸﾞ "

	xSql = xSql & " FROM WM_店舗ﾒﾆｭｰ部門ｱｯﾌﾟﾛｰﾄﾞ "
	xSql = xSql & " INNER JOIN M_店舗 "
	xSql = xSql & " ON  WM_店舗ﾒﾆｭｰ部門ｱｯﾌﾟﾛｰﾄﾞ.企業CD = M_店舗.企業CD "
	xSql = xSql & " AND WM_店舗ﾒﾆｭｰ部門ｱｯﾌﾟﾛｰﾄﾞ.店舗CD = M_店舗.店舗CD "
	xSql = xSql & " LEFT JOIN M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ "
	xSql = xSql & " ON  M_店舗.企業CD = M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD "
	xSql = xSql & " AND M_店舗.業態CD = M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.業態CD "

	xSql = xSql & " WHERE WM_店舗ﾒﾆｭｰ部門ｱｯﾌﾟﾛｰﾄﾞ.SESSIONID = ? "
	xSql = xSql & " AND WM_店舗ﾒﾆｭｰ部門ｱｯﾌﾟﾛｰﾄﾞ.作成日付 = ? "

	xSql = xSql & " GROUP BY WM_店舗ﾒﾆｭｰ部門ｱｯﾌﾟﾛｰﾄﾞ.店舗CD "
	xSql = xSql & "         ,M_店舗.店舗名称 "
	xSql = xSql & "         ,CASE WHEN M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD IS NULL THEN 0 ELSE 1 END "

	xSql = xSql & " ORDER BY CASE WHEN M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD IS NULL THEN 0 ELSE 1 END "
	xSql = xSql & "         ,WM_店舗ﾒﾆｭｰ部門ｱｯﾌﾟﾛｰﾄﾞ.店舗CD "


    Call xParameterList.AddVarchar(session.SessionID, 20)
    Call xParameterList.AddVarchar(apstrCreateDate, 19)
	
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apDataCnt, apDataTbl, "afInsGetTenpoMenuBumon(upload_iframe.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        apstrMessage = P_CON_MSG_SHORI_TAISHO_NASHI
        Set xParameterList = Nothing
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apstrMessage = MSG_ERR001
        Else
			apstrMessage = MSG_ERR057
        End If
        Set xParameterList = Nothing
		Exit Function
    End Select

	Set xParameterList = Nothing

    afInsGetTenpoMenuBumon = True
	
End Function
%>
<%
Sub asErrorHtml()
'************************************************************************
'*  関数名      : Sub asErrorHtml() 
'*  機能概要    : エラーメッセージ表示
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'************************************************************************	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<%
'CSS読み込み
Call csIncludeCommonCssHtmlHeader()
%>
<link rel="StyleSheet" type="text/css" href="<%= TA_CSS%>">
<link rel="StyleSheet" type="text/css" href="../tmf990/program.css">
<title><%= P_CON_TITLE_BROWSER%></title>
</head>
<body>

<table width="100%" height="70%">
<tr>
	<td class="forMessage cell_center">
		<%= apstrMessage%>
	</td>
</tr>
</table>

</body>
</html>
<%
End Sub
%>
