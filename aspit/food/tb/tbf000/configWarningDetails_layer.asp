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
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tbf000/configWarningDetails.asp"-->
<!--#INCLUDE FILE="../tbf000/configWarningDetails_layer_js.asp"-->

<%
'************************************************************************
'*  ファイル名  : configWarningDetails_layer.asp
'*  機能概要    : レイヤヘッダーのajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.10.27 勤怠シフト４次対応　by 安田
'************************************************************************
	'■変数宣言
	Dim objBASP
	Dim apintPortal_FcMode			'FC処理モード(0:通常 1:ｼﾞｰ 2:ｻﾞｰ 3:SVR)
	Dim apstrPortal_SessionID		'-- ｾｯｼｮﾝID
   '-- 元画面からの引継項目
	Dim apstrPresentYear      '現在の年度
	Dim apintPatternCD	      'パターンCD
	Dim aparrCopyMotoList()   '複写元セレクト
	Dim apintCopyMotoCnt      '複写元セレクト件数
	Dim apintResultCode
	
	'POSTされた値を取得
	'JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
On Error Resume Next
	apintHenkeiWork     	= cfRequestToCInt("intHenkeiWork",0)
	apstrYearStartDate   	= cfRequestToCStr("strYearStartDate")
	apstrCreateDate	   		= cfRequestToCStr("strCreateDate")
	apintPatternCD	   		= cfRequestToCLng("intPatternCD",-1)
	apstrPortal_SessionID   = cfRequestToCStr("strPortal_SessionID")
	apintPortal_FcMode   	= cfRequestToCInt("intPortal_FcMode",0)
	apintWarningDetailsSelectFlg   	= cfRequestToCInt("intWarningDetailsSelectFlg",0)
On Error GoTo 0
	apintResultCode = SQL_SUCCESS
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------------
	'開始月取得
	'--------------------------------------------------------
	If Left(apstrYearStartDate,2) > Mid(apstrCreateDate,6,2) Then
		apstrPresentYear = Left(DateAdd("yyyy", -1, Left(apstrCreateDate,10)),4)
	Else
		apstrPresentYear = Left(apstrCreateDate,4)
	End If
	
	'--------------------------------------------------------
	'複写元年度リスト情報を取得
	'--------------------------------------------------------
	If Not(afGetYearList()) Then
		apintResultCode = SQL_NG
	End If
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase

	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	If apintResultCode = SQL_SUCCESS Then
		Call asCreateHtml_configWarningDetails_layer()

	Else
		Response.Clear()
		Call asCreateHtml_WorkTimeLayer_Error()
	End If

Function afGetYearList()
'************************************************************************
'*  関数名　　: Function afGetYearList() 
'*  機能概要　: 複写元年度リスト情報を取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 14.10.27 勤怠シフト４次対応　by 安田
'************************************************************************
Dim xSql

	afGetYearList = False
	
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "     年度 "
	xSql = xSql & " FROM"
	xSql = xSql & "		M_企業年変形月労働時間 "
	xSql = xSql & " WHERE"
	xSql = xSql & " 		企業CD = " & Trim(CStr(Session("wk_ComCd")))
	xSql = xSql & "   AND	変形詳細ﾊﾟﾀｰﾝCD = " & apintPatternCD
	xSql = xSql & "   AND(  年度 = 0 "
	xSql = xSql & " 	OR	年度 >= " & Cint(apstrPresentYear) - 10 & ")"
	xSql = xSql & " GROUP BY 年度 "
	xSql = xSql & " ORDER BY CASE WHEN 年度 = 0 Then 9999 ELSE 年度 END DESC "
	
	
	Select Case cfMkArraySearchData(xSql, apintCopyMotoCnt, aparrCopyMotoList, False)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afGetYearList(configSecurity.asp):" & err.description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
		Exit Function
	End Select
	
	afGetYearList = True
	
End Function


Sub asCreateHtml_configWarningDetails_layer()
'************************************************************************
'*  レイヤHTML
'************************************************************************
	Dim xIdx
%>
<%
'--------------------------------------------------
' 検索条件表示部
'--------------------------------------------------
%>
<form id="frmWorkTimeSearch">
	<%If apintCopyMotoCnt > 0 And apintWarningDetailsSelectFlg <> "1" Then%>
		<table width="750px"  class="tbl_radius tbl_shadow tbl_border" >
			<tr>
				<td class="common_search_cell_field cell_center">
					<label for="intTourokuMethod_<%=P_CON_NORMAL_TOUROKU%>">
						<input type="radio" name="intTourokuMethod"
						 id="intTourokuMethod_<%=P_CON_NORMAL_TOUROKU%>"
						 value="<%=P_CON_NORMAL_TOUROKU%>" checked
						 />通常登録
					</label>
					<label for="intTourokuMethod_<%=P_CON_COPY_TOUROKU%>">
						<input type="radio" name="intTourokuMethod"
						 id="intTourokuMethod_<%=P_CON_COPY_TOUROKU%>"
						 value="<%=P_CON_COPY_TOUROKU%>"
						 />複写登録
					</label>
				</td>
			</tr>
		</table>
		<br>
	<%Else%>
		<input type="radio" name="intTourokuMethod"  id="intTourokuMethod_<%=P_CON_NORMAL_TOUROKU%>" value="<%=P_CON_NORMAL_TOUROKU%>" checked 
		       style="display:none;"/>
	<%End If%>
	
	<table width="750px"  class="tbl_radius tbl_shadow tbl_border">
		<tr>
			<td class="common_search_cell_header cell_center" colspan="4">
				<span  style="vertical-align: middle;"  >検　索　条　件</span>
				<img src="<%=G_CON_IMG_BTN_MINIMIZE%>" 
				    id="btnMinimize" name="btnMinimize" class="img_button" 
				    style="vertical-align: middle;position: relative; left: 300px;"  width="20px" height="20px"
				    alt="検索条件の表示切替"/>
			</td>
		</tr>
	</table>
	<br>
	<div id="divHedderOpenClose">
	<table width="750px"  class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="150px">
		<col width="300px">
	</colgroup>
		<tr id="tr_CopyMotoLine">
			<td class="common_search_cell_header">
				複写元
			</td>
			<td class="cell_left common_search_cell_field">
				<select id="idCopyMotoYear">
					<%For xIdx = 0 To apintCopyMotoCnt - 1 %>
						<%If Cint(aparrCopyMotoList(0,xIdx)) = 0 Then %>
							<option value="<%= aparrCopyMotoList(0,xIdx)%>">基本設定</option>
						<%Else%>
							<option value="<%= aparrCopyMotoList(0,xIdx)%>"><%= aparrCopyMotoList(0, xIdx)%></option>
						<%End If%>
					<%Next%>
				</select><span id="strNendo"></span>
			</td>
		</tr>
		<tr>
			<td class="common_search_cell_header">
				設定条件
			</td>
			<td class="cell_left common_search_cell_field">
				<label for="intSettingMethod_<%=P_CON_KIHON_SETTING%>">
					<input type="radio" name="intSettingMethod"
					 id="intSettingMethod_<%=P_CON_KIHON_SETTING%>"
					 value="<%=P_CON_KIHON_SETTING%>"
					 />基本設定
				</label>
				<label for="intSettingMethod_<%=P_CON_NENDO_SETTING%>">
					<input type="radio" name="intSettingMethod"
					 id="intSettingMethod_<%=P_CON_NENDO_SETTING%>"
					 value="<%=P_CON_NENDO_SETTING%>"
					 />年度設定　
				</label>
				<select id="idSetteiYear">
					<% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, apstrPresentYear, NULL) %>
				</select>年度
			</td>
		</tr>
		<tr>
			<td class="common_search_cell_header">
				表示内容
			</td>
			<td class="cell_left common_search_cell_field">
				<div class="left">
				<label for="intNornalSetting">
					<input type="checkbox" name="intNornalSetting"
					 id="intNornalSetting" value="1" checked
					 />一般設定
				</label>
				<label for="intRyugakuSetting">
					<input type="checkbox" name="intRyugakuSetting"
					 id="intRyugakuSetting"	 value="1" checked
					 />留学生設定
				</label>
			</div>
			</td>
		</tr>
	</table>

	<br>
	<table width="100%">
		<tr>
			<td class="cell_right">
			<img class="img_button" name="imgSubClear"  alt="クリア"   src="<%= G_CON_IMG_BTN_SUB_CLEAR%>">
			<img class="img_button" name="imgSubSearch"  alt="検索"   src="<%= G_CON_IMG_BTN_SUB_SEARCH%>">
			</td>
		</tr>
	</table>
	</div>
	<input type="hidden" id="hidintResultCode" value="<% = apintResultCode %>" />
</form>
<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
%>
<div id="idMessageBlock_WorkTime" class="nodisp" style="width:100%; padding: 10px 20px;">
	<div class="forMessage" id="spanMessage_WorkTime"  style="width:100%; text-align:center;"></div>
</div>

<%
'--------------------------------------------------
' 明細部
'--------------------------------------------------
%>
<div id="idSetWorkTimeLayerMeisai"></div>

<%
'--------------------------------------------------
' Javascript読み込み
'--------------------------------------------------
Call asCreateChangeJavascriptHtml_WorkTime
%>

<%
End Sub

Sub asCreateHtml_WorkTimeLayer_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : ReRev 14.10.27 勤怠シフト４次対応　by 安田
'************************************************************************
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidintResultCode" value="<% = apintResultCode %>" />
<%	
End Sub
%>
