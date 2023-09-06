<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_shiiresaki/eigyosho/EigyoshoSelect.asp"-->
<%
'************************************************************************
'*  モジュール名    : EigyoshoSelect_ajax.asp
'*  機能概要        : 営業所セレクトボックス(仕入先ログイン用)の中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 13.10.24 新規作成 by 吉村
'*                  : Rev 14.3.20  VALUE_TYPE追加 by 吉村
'*                  : Rev 16.9.12 「EnableNoConfig」、「NoDataToNoConfig」オプションを追加 by 末永
'*                  : Rev 23.4.26  V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 吉村
'************************************************************************
	'■変数宣言
	'・引継パラメータ
	Dim xstrSelectId			'セレクトボックスのID
	Dim xintMstReferType		'※使用しない・マスタ参照区分（0:M_企業選択を参照、1:M_企業仕入先を参照、2:M_仕入先営業所設定）
	Dim xblnFlagMaintenanceOnly	'※使用しない・メンテナンス企業限定フラグ
	Dim xlngLogonShiiresakiCd	'ログオン仕入先CD
	Dim xintLogonEigyoshoCd		'ログオン営業所CD
	Dim xintTenpoKubun			'※使用しない・表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
	Dim xstrKitenDay			'※使用しない・基点日
	Dim xintFlgNoSelect			'選択無し表示フラグ(0:表示しない 1:表示する)
	Dim xintNoSelectLabelType	'選択なし項目のラベル区分(0:"選択無し"、4:"全営業所"、12:"全ての営業所")
    Dim xlngEnableNoConfig		'未設定有効化フラグ(0:「営業所設定無し」を表示しない 1:「営業所設定無し」を表示する)
    Dim xlngNoDataToNoConfig	'データ無し時未設定フラグ(0:設定OFF 1:データ無し時「営業所設定無し」のみを表示する)
	Dim xintValueType			'値の持ち方（100:営業所CD、101:営業所CD(テキスト部にもコード)、その他:エラー）
	Dim xint9999AllAnd0None		'ほかの設定を無視して、値＝9999の"全ての営業所"と値＝0の"営業所設定無し"を表示する場合1
	Dim xblnDebugMode			'デバッグモードフラグ
	'・その他
	Dim xDataListCnt
	Dim xDataListTbl()
	Dim xSql
	Dim xParameterList
	Dim xValue
	Dim xText
	Dim xOptionId
	Dim xIdx
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	xstrSelectId				= cfRequestToCStr("strSelectId")
	xintMstReferType			= cfRequestToCInt("intMstReferType", 0)
	xblnFlagMaintenanceOnly		= (cfRequestToCInt("intFlagMaintenanceOnly", 0) = 1)
	xlngLogonShiiresakiCd		= cfRequestToCLng("lngLogonShiiresakiCd", 0)
	xintLogonEigyoshoCd			= cfRequestToCLng("intLogonEigyoshoCd", 0)
	xintTenpoKubun				= cfRequestToCInt("intTenpoKubun", 9)
	xstrKitenDay				= cfRequestToCStr("strKitenDay")
	xintFlgNoSelect				= cfRequestToCInt("intFlgNoSelect", 0)
	xintNoSelectLabelType		= cfRequestToCInt("intNoSelectLabelType", G_CON_NOSELECT_LABEL_TYPE_DEFAULT)
    xlngEnableNoConfig			= cfRequestToCInt("lngEnableNoConfig", 0)
    xlngNoDataToNoConfig		= cfRequestToCInt("lngNoDataToNoConfig", 0)
	xintValueType				= cfRequestToCInt("intValueType", G_CON_S_EIGYOSHO_SELECT_VALUE_TYPE_CODE)
	xint9999AllAnd0None			= cfRequestToCInt("int9999AllAnd0None", 0)
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
	
	'--------------------------------------------------------
	' 表示営業所リスト取得
	'--------------------------------------------------------
	'DB接続
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "cfConnectDatabase(EigyoshoSelect_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
	End If
	
	Set xParameterList = New ParameterList
	xSql = "SELECT DISTINCT"
	xSql = xSql & " [M_仕入先営業所].[営業所CD]"
	xSql = xSql & ",[M_仕入先営業所].[営業所略称]"
	xSql = xSql & ",[M_仕入先営業所].[仕入先CD]"
	xSql = xSql & ",[M_仕入先営業所].[営業所名称]"
	xSql = xSql & " FROM [M_仕入先営業所] WITH(NOLOCK)"
	xSql = xSql & " WHERE [仕入先CD] = ?"
	Call xParameterList.AddNumeric(xlngLogonShiiresakiCd, 8, 0)	'仕入先CD…Numeric(8, 0)
	xSql = xSql & " ORDER BY"
	xSql = xSql & " [M_仕入先営業所].[営業所CD]"
	
	'SQL実行
	If cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(EigyoshoSelect_ajax.asp)", "selectbox_param", xblnDebugMode) = SQL_NG Then
		Set xParameterList = Nothing
		Call cfCloseDatabase
		Response.End()
	End If
	Set xParameterList = Nothing
	'DB接続解除
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
If xint9999AllAnd0None = 1 Then
    '先頭の全ての営業所<option>を作成
        xValue = "9999"
        xText  = "全ての営業所"
        xOptionId = "idOption0_" & xstrSelectId
    %><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
    '営業所設定無し<option>を作成
        xValue = "0"
        xText  = "営業所設定無し"
        xOptionId = "idOption-1_" & xstrSelectId
    %><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
Else
    If xlngEnableNoConfig = 1 Then
        If xlngNoDataToNoConfig = 1 Then
            If xintFlgNoSelect = 1 And xDataListCnt > 0 Then
		        '先頭の選択無し<option>を作成
			        xValue = "0"
			        xText  = cfGetNoSelectLabelName(xintNoSelectLabelType)
			        xOptionId = "idOption0_" & xstrSelectId
		        %><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
            End If
		    '営業所設定無し<option>を作成
			    xValue = "-1"
			    xText  = "営業所設定無し"
			    xOptionId = "idOption-1_" & xstrSelectId
		    %><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
        
        Else
 	        If xintFlgNoSelect = 1 Then
		        '先頭の選択無し<option>を作成
			        xValue = "0"
			        xText  = cfGetNoSelectLabelName(xintNoSelectLabelType)
			        xOptionId = "idOption0_" & xstrSelectId
		        %><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
	        End If   
        End If

    Else
	    If xintFlgNoSelect = 1 Then
		    '先頭の選択無し<option>を作成
			    xValue = "0"
			    xText  = cfGetNoSelectLabelName(xintNoSelectLabelType)
			    xOptionId = "idOption0_" & xstrSelectId
		    %><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
	    End If
    End If
End If
	'DB取得項目から<option>を作成
	If xDataListCnt > 0 Then
		For xIdx = 0 To UBound(xDataListTbl, 2)
			Select Case xintValueType
			Case G_CON_S_EIGYOSHO_SELECT_VALUE_TYPE_CODE
				xValue = xDataListTbl(0, xIdx)
				xText  = xDataListTbl(1, xIdx)
				xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
			Case G_CON_S_EIGYOSHO_SELECT_VALUE_TYPE_CODE_TEXT
				xValue = xDataListTbl(0, xIdx)
				xText  = "(" & xDataListTbl(0, xIdx) & ")" & xDataListTbl(1, xIdx)
				xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
			End Select
			'※xOptionIdはValueTypeが一意性を持ち、日本語を含まない場合のみxIdxでなくxValue
			%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = cfHtmlEncode(xText) %></option><%
		Next
	End If
%>
