<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>

<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/include.asp"-->

<!--#INCLUDE FILE="../tmfi70/const.asp"-->
<!--#INCLUDE FILE="../tmfi70/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmfi70/meisai_showLayer_setKamoku_js.asp"-->
<!--#INCLUDE FILE="bumon/BumonSelect_js.asp"-->
<!--#INCLUDE FILE="tenpo_layer/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="shokuzai_chu_bunrui_layer/ShokuzaiChuBunruiSelect_js.asp"-->

<%
'************************************************************************
'*  ファイル名	: meisai_ajax_showLayer.asp
'*  機能概要	: 登録/更新時のajax処理
'*  備考		: 
'*  更新履歴    : Rev 13.6.12 新規作成 by 江崎
'*  　　　　    : Rev 22.1.14 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************

	'■変数宣言
	Dim apstrKeyCd					'科目変換マスタキー項目
	Dim apintMeisai_UpdateListCnt	'更新対象カウント
	Dim aparrMeisai_UpdateList()	'更新対象明細
	Dim apintMode					'モード(0：登録/1：更新)
	Dim apstrSelKigyo
	Dim apstrSelTenpo
	Dim apstrSelBumon
	Dim apstrSelDaiBunrui
	Dim apstrSelChuBunrui
	Dim apstrSelKamoku
	
	'POSTされた値を取得
	apstrLogName     = cfRequestToCStr("strLogName")
	apstrKeyCd       = cfRequestToCStr("hidKeyCd")
	apintMode        = cfRequestToCStr("hidMode")

	apstrSelKigyo    = CStr(Session("Wk_ComCd"))
	
	'--------------------------------------------------
	' セッションチェック
	'--------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' データ取得処理実行
	'--------------------------------------------------
	'エラーコードクリア	
	apintDefault_ErrCd = 0
		
	If CInt(apintMode) = P_CON_LAYER_MODE_UPDATE Then
		'SQL実行
		Call asCreateSql_LayerMeisai
	End If

	'--------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------
	Response.Clear()
	Select Case apintDefault_ErrCd
	Case SQL_SUCCESS
		Response.ContentType = "text/html"
		Response.Charset = "Shift_JIS"
		'セレクトボックス用のデータ取得
		Call asCreate_SelectBox
	Case SQL_DATA_NONE
		'データなし
		Response.Write("data_none")
	Case SQL_NG
		'エラー
		Response.Write("err")
	End Select

	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase

	If apintDefault_ErrCd = 0 Then
		If CInt(apintMode) = P_CON_LAYER_MODE_INSERT Then
			'明細表示(登録モード)
			Call asCreateHtml_LayerMeisai_Insert
		Else
			'明細表示(更新モード)
			Call asCreateHtml_LayerMeisai_Update
		End If
	End If
%>

<%
Sub asCreateHtml_LayerMeisai_Insert()
'************************************************************************
'*  関数名      : Sub asCreateHtml_LayerMeisai_Insert() 
'*  機能概要    : 明細表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.6.12 新規作成 by 江崎
'*  　　　　    : Rev 22.1.14 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************

	'-------------------------------------------------------------
	' 科目変換設定レイヤーで使用するセレクトインクルードの読込
	'-------------------------------------------------------------
	'[店舗セレクト]
	'店舗セレクトボックスを利用(「全店舗」が必要なため、独自関数)
	Call asIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnConst_DebugMode)
	'店舗検索レイヤーを利用
	Call csIncludeTenpoSearchHeader_Param(true, apblnConst_DebugMode)
	'Call csIncludeTenpoSecondSearchHeader()
	'部門セレクト
	Call asIncludeBumonSelectHeader()
	'食材大分類セレクト
	Call csIncludeShokuzaiDaiBunruiSelectHeader_Param("idDaiBunruiSelector" ,apblnConst_DebugMode)
	'食材中分類セレクト(「全中分類」が必要なため、独自関数)
	Call asIncludeShokuzaiChuBunruiSelectHeader_Param("idChuBunruiSelector" ,apblnConst_DebugMode)
	'変換前科目名称取得
	Call asIncludeKamokuHeader()
	Call asIncludeKamokuNameSet_Insert()

%>
<form action="default.asp" method="post" name="frmLayer" id="frmLayer" onsubmit="return false">
<table width="100%">
	<br>
	<table style="width:500px;">
		<colgroup>
			<col width="150px">
			<col width="*">
		</colgroup>
		<tr>
			<td class="common_search_cell_header cell_center" colspan="2">
				変換設定対象
			</td>
		</tr>
		<tr>
			<td class="cell_header_search cell_select_header TenpoSearchAreaOpenerSecond">
				店舗<img src="<%= G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
				<!-- param -->
				<input type="hidden" class="Id_SelectBox" value="idTenpoSelector" / id=hidden1 name=hidden1>
				<input type="hidden" class="LayerTop" value="100" / id=hidden2 name=hidden2>
				<input type="hidden" class="LayerLeft" value="100" / id=hidden3 name=hidden3>
				<!-- param -->
			</td>
			<td class="cell_field">
				<select id="idTenpoSelector" name="selTenpo" class="sel_100per">
				</select>
				<!-- param -->
				<input type="hidden" id="idTenpoSelector_InitValue"     value="<% = apstrSelTenpo %>">
				<input type="hidden" id="idTenpoSelector_FlagNoSelect"  value="0">
				<input type="hidden" id="idTenpoSelector_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
				<input type="hidden" id="idTenpoSelector_IdKigyoSelect" value="idKigyoSelector">
				<!-- param -->

			    <input type="hidden" id="idSelect_Tenpo_InitValue"    name="Select_Tenpo_InitValue"    value="<%= apstrSelTenpo%>">
			    <input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="0">

			    <input type="hidden" id="idSearch_Tenpo_LayerTop" value="100">
			    <input type="hidden" id="idSearch_Tenpo_LayerLeft" value="100">

			</td>
		</tr>
		<tr>
			<td class="common_search_cell_header cell_left">
				部門
			</td>
			<td class="cell_field">
				<select id="idBumonSelector" name="selBumon" class="sel_100per">
				</select>
			    <input type="hidden" id="idSelect_Bumon_InitValue"    name="Select_Bumon_InitValue"    value="<%= apstrSelBumon%>">
			    <input type="hidden" id="idSelect_Bumon_FlagNoSelect" name="Select_Bumon_FlagNoSelect" value="0">
			</td>
		</tr>
		<tr>
			<td class="common_search_cell_header cell_left">
				大分類
			</td>
			<td class="cell_field">
				<select id="idDaiBunruiSelector" name="selDaiBunruiList" class="sel_100per">
				</select>
				<input type="hidden" id="idDaiBunruiSelector_InitValue" name="Select_DaiBunrui_InitValue" value="<%= apstrSelDaiBunrui %>">
				<input type="hidden" id="idDaiBunruiSelector_FlagNoSelect" name="Select_DaiBunrui_FlagNoSelect" value="0">
				<input type="hidden" id="idDaiBunruiSelector_ValueType" value="<% = G_CON_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_KIGYO_DAI_BUNRUI %>">
			</td>
		</tr>
		<tr>
			<td class="common_search_cell_header cell_left">
				中分類
			</td>
			<td class="cell_field">
				<select id="idChuBunruiSelector" name="selChuBunruiList" class="sel_100per" >
				</select>
				<input type="hidden" id="idChuBunruiSelector_InitValue" name="Select_ChuBunrui_InitValue" value="<%= apstrSelChuBunrui %>">
				<input type="hidden" id="idChuBunruiSelector_FlagNoSelect" name="Select_ChuBunrui_FlagNoSelect" value="0">
				<input type="hidden" id="idChuBunruiSelector_IdDaiBunrui" value="idDaiBunruiSelector">
			</td>
		</tr>
	</table>
	<br>
	<%
	Call asCreateHtml_Kamoku
	%>
	<br>
	<img src="<% = G_CON_IMG_BTN_SUB_INSERT %>" name="imgInsert" alt="登録" class="img_right img_button">

</table>
<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= P_CON_FCKBN%>">
<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= CStr(Session("Wk_ComCd"))%>">
<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= Session("LogonId")%>">
<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= P_CON_TENPOKBN%>">
<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay%>">
<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"       value="frmLayer">
<input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
<input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
<input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />
<!-- 検索条件hidden項目	-->
<input type="hidden" name="hidSelDaiBunrui"	 value="<%= apstrSelDaiBunrui %>">
<input type="hidden" name="hidSelChuBunrui"	 value="<%= apstrSelChuBunrui %>">
<input type="hidden" name="hidSelBumon"		 value="<%= apstrSelBumon %>">

<input type="hidden" name="hidSelKigyo"      value="<%= apstrSelKigyo%>">
</form>
<%
End Sub
%>

<%
Sub asCreateHtml_LayerMeisai_Update()
'************************************************************************
'*  関数名      : Sub asCreateHtml_LayerMeisai_Update() 
'*  機能概要    : 明細表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.6.12 新規作成 by 江崎
'************************************************************************

%>
<table width="100%">
<%If apintMeisai_UpdateListCnt > 0 Then

	'変換前科目名称取得
	Call asIncludeKamokuHeader()
	Call asIncludeKamokuNameSet_Update(apstrSelKigyo, aparrMeisai_UpdateList(P_CON_COL_LAYER_DAIBUNRUI_CD, 0))

%>
	<br>
	<form action="default.asp" method="post" name="frmLayer" id="frmLayer" onsubmit="return false">
	<table style="width:500px;">
		<colgroup>
			<col width="150px">
			<col width="*">
		</colgroup>
		<tr>
			<td class="common_search_cell_header cell_center" colspan="2">
				変換設定対象
			</td>
		</tr>
		<tr>
			<td class="common_search_cell_header cell_left">
				店舗
			</td>
			<td class="cell_field">
				<%=aparrMeisai_UpdateList(P_CON_COL_LAYER_TENPO_NAME, 0)%>
			</td>
		</tr>
		<tr>
			<td class="common_search_cell_header cell_left">
				部門
			</td>
			<td class="cell_field">
				<%=aparrMeisai_UpdateList(P_CON_COL_LAYER_BUMON_NAME, 0)%>
			</td>
		</tr>
		<tr>
			<td class="common_search_cell_header cell_left">
				大分類
			</td>
			<td class="cell_field">
				<%=aparrMeisai_UpdateList(P_CON_COL_LAYER_DAIBUNRUI_NAME, 0)%>
			</td>
		</tr>
		<tr>
			<td class="common_search_cell_header cell_left">
				中分類
			</td>
			<td class="cell_field">
				<%=aparrMeisai_UpdateList(P_CON_COL_LAYER_CHUBUNRUI_NAME, 0)%>
			</td>
		</tr>
	</table>
	<br>
	<%
	Call asCreateHtml_Kamoku
	%>
	
	<!-- 更新用引き継ぎ項目 -->
	<input type="hidden" name="hidSelKigyo"     value="<%= apstrSelKigyo%>">
	<input type="hidden" name="hidSelTenpo"     value="<%= aparrMeisai_UpdateList(P_CON_COL_LAYER_TENPO_CD, 0)%>">
	<input type="hidden" name="hidSelBumon"     value="<%= aparrMeisai_UpdateList(P_CON_COL_LAYER_BUMON_CD, 0)%>">
	<input type="hidden" name="hidSelDaibunrui" value="<%= aparrMeisai_UpdateList(P_CON_COL_LAYER_DAIBUNRUI_CD, 0)%>">
	<input type="hidden" name="hidSelChubunrui" value="<%= aparrMeisai_UpdateList(P_CON_COL_LAYER_CHUBUNRUI_CD, 0)%>">
	</form>
<%End If%>
	<br>
	<img src="<% = G_CON_IMG_BTN_SUB_UPDATE %>" name="imgUpdate" alt="更新" class="img_right img_button">
</table>
<%
End Sub
%>

<%
Sub asCreateSql_LayerMeisai()
'************************************************************************
'*  関数名      : Sub asCreateSql_LayerMeisai() 
'*  機能概要    : 明細表示画面のSQLを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.6.12 新規作成 by 江崎
'************************************************************************
	Dim xSql
	Dim xarrKey				'キー配列(企業CD＋店舗CD＋部門CD＋大分類CD＋中分類CD＋変換後科目CD)
	Dim xParameterList
	
	'キー項目を分割する
	xarrKey = Split(apstrKeyCd, ",")
	
	'企業コードをセット
	apstrSelKigyo = xarrKey(0)
	apstrSelKamoku = xarrKey(5)
	
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "           M_科目変換設定.店舗CD "
	xSql = xSql & "          ,CASE WHEN M_科目変換設定.店舗CD = 0 THEN "
	xSql = xSql & "                     '全店舗' "
	xSql = xSql & "                ELSE M_店舗.店舗名称 "
	xSql = xSql & "           END AS 店舗名称 "
	xSql = xSql & "          ,M_科目変換設定.部門CD "
	xSql = xSql & "          ,CASE WHEN M_科目変換設定.店舗CD = 0 THEN "
	xSql = xSql & "                     '(' + CAST(M_部門_全店舗.部門CD AS VARCHAR)  + ') ' + M_部門_全店舗.部門名称 "
	xSql = xSql & "                ELSE '(' + CAST(M_部門.部門CD AS VARCHAR)  + ') ' + M_部門.部門名称 "
	xSql = xSql & "           END AS 部門名称 "
	xSql = xSql & "          ,M_科目変換設定.大分類CD "
	xSql = xSql & "          ,M_大分類.大分類名称 "
	xSql = xSql & "          ,M_科目変換設定.中分類CD "
	xSql = xSql & "          ,CASE WHEN M_科目変換設定.中分類CD = 0 THEN "
	xSql = xSql & "                     '全中分類' "
	xSql = xSql & "                ELSE M_中分類.中分類名称 "
	xSql = xSql & "           END AS 中分類名称 "
	xSql = xSql & "          ,M_科目変換設定.変換後科目CD "
	xSql = xSql & "      FROM "
	xSql = xSql & "           M_科目変換設定 "
	
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & "           M_店舗 "
	xSql = xSql & "        ON     M_科目変換設定.企業CD       = M_店舗.企業CD "
	xSql = xSql & "           AND M_科目変換設定.店舗CD       = M_店舗.店舗CD "
	
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & "           (SELECT TOP 1 "
	xSql = xSql & "                   企業CD "
	xSql = xSql & "                  ,店舗CD "
	xSql = xSql & "                  ,部門CD "
	xSql = xSql & "                  ,部門名称 "
	xSql = xSql & "              FROM M_部門 " 
	xSql = xSql & "             WHERE M_部門.企業CD = ? ) "
	Call xParameterList.AddNumeric(xarrKey(0), 8, 0)
	xSql = xSql & "           M_部門_全店舗 "
	xSql = xSql & "        ON     M_科目変換設定.企業CD       = M_部門_全店舗.企業CD "
	xSql = xSql & "           AND M_科目変換設定.部門CD       = M_部門_全店舗.部門CD "
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & "           M_部門 "
	xSql = xSql & "        ON     M_科目変換設定.企業CD       = M_部門.企業CD "
	xSql = xSql & "           AND M_科目変換設定.店舗CD       = M_部門.店舗CD "
	xSql = xSql & "           AND M_科目変換設定.部門CD       = M_部門.部門CD "
	
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & "           M_大分類 "
	xSql = xSql & "        ON     M_科目変換設定.企業CD       = M_大分類.企業CD "
	xSql = xSql & "           AND M_科目変換設定.大分類CD     = M_大分類.大分類CD "
	
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & "           M_中分類 "
	xSql = xSql & "        ON     M_科目変換設定.企業CD       = M_中分類.企業CD "
	xSql = xSql & "           AND M_科目変換設定.大分類CD     = M_中分類.大分類CD "
	xSql = xSql & "           AND M_科目変換設定.中分類CD     = M_中分類.中分類CD "
	
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & "           (    SELECT "
	xSql = xSql & "                       M_大分類.企業CD "
	xSql = xSql & "                      ,M_大分類.大分類CD "
	xSql = xSql & "                      ,M_科目.科目CD "
	xSql = xSql & "                      ,M_科目.科目名称 "
	xSql = xSql & "                  FROM "
	xSql = xSql & "                         M_大分類 "
	xSql = xSql & "               LEFT JOIN "
	xSql = xSql & "                         M_科目 "
	xSql = xSql & "                      ON "
	xSql = xSql & "                             M_大分類.企業CD = M_科目.企業CD "
	xSql = xSql & "                         AND M_大分類.科目CD = M_科目.科目CD "
	xSql = xSql & "           ) 変換前科目   "	
	xSql = xSql & "        ON     M_科目変換設定.企業CD   = 変換前科目.企業CD "
	xSql = xSql & "           AND M_科目変換設定.大分類CD = 変換前科目.大分類CD "
	
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & "           M_科目 "
	xSql = xSql & "        ON     M_科目変換設定.企業CD       = M_科目.企業CD "
	xSql = xSql & "           AND M_科目変換設定.変換後科目CD = M_科目.科目CD "

	xSql = xSql & "     WHERE M_科目変換設定.企業CD = ?"
	Call xParameterList.AddNumeric(xarrKey(0), 8, 0)
	xSql = xSql & "       AND M_科目変換設定.店舗CD = ?"
	Call xParameterList.AddNumeric(xarrKey(1), 4, 0)
	xSql = xSql & "       AND M_科目変換設定.部門CD = ?"
	Call xParameterList.AddNumeric(xarrKey(2), 4, 0)
	xSql = xSql & "       AND M_科目変換設定.大分類CD = ?"
	Call xParameterList.AddNumeric(xarrKey(3), 4, 0)
	xSql = xSql & "       AND M_科目変換設定.中分類CD = ?"
	Call xParameterList.AddNumeric(xarrKey(4), 4, 0)
	
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintMeisai_UpdateListCnt, aparrMeisai_UpdateList, "asCreateSql_LayerMeisai(meisai_vbs.asp)" ,apstrLogName ,apblnConst_DebugMode)
		Case SQL_DATA_NONE
			apintDefault_ErrCd = SQL_DATA_NONE
			Exit Sub
		Case SQL_NG
			apintDefault_ErrCd = SQL_NG
			Exit Sub
	End Select

End Sub
%>


<%
Sub asCreateHtml_Kamoku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kamoku() 
'*  機能概要    : 科目表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.6.12 新規作成 by 江崎
'************************************************************************
	Dim xIdx
	Dim xDefaultSelect

	'科目セレクト初期値を設定
	If CInt(apintMode) <> P_CON_LAYER_MODE_UPDATE Then
		'選択無し
		xDefaultSelect = P_CON_NO_SELECT
	Else
		xDefaultSelect = apstrSelKamoku
	End If

%>
	<table style="width:500px;">
		<colgroup>
			<col width="150px">
			<col width="*">
		</colgroup>
		<tr>
			<td class="common_search_cell_header cell_left">
				<div align="right" style="height:20px">変換前</div>
				<div style="height:20px">科目変換設定</div>
				<div align="right" style="height:20px">変換後</div>
			</td>
			<td class="cell_field" style="height:70px">
				<div id="idDaibunruiLayerMeisai" style="height:20px">
				</div>
				<div style="height:20px">
					&nbsp;↓
				</div>
				<div style="height:20px">
					<%If apintMeisai_KamokuListCnt > 0 Then%>
					<select style="width: 100%" id="idSelLayerKamoku" name="selLayerKamoku">
						<%Call csMakeTblList(aparrMeisai_KamokuList, apintMeisai_KamokuListCnt, 0, 1, xDefaultSelect)%>
					</select>
					<%End If%>
				</div>
			</td>
		</tr>

	</table>
<%
End Sub
%>

<%
Sub asCreate_SelectBox()
'************************************************************************
'*  関数名      : Sub asCreate_SelectBox() 
'*  機能概要    : セレクトボックス用データの取得
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.6.12 新規作成 by 江崎
'************************************************************************
	Dim xSql
	Dim xTempTbl()
	Dim xParameterList
	
	Set xParameterList = New ParameterList

	'--------------------------------------------------
	'　科目セレクトデータの取得
	'--------------------------------------------------
	xSql = ""
	xSql = "SELECT "
	xSql = xSql & "  M_科目.科目CD "
	xSql = xSql & " ,M_科目.科目名称 "
	xSql = xSql & "  FROM M_科目 "
	xSql = xSql & " WHERE M_科目.企業CD = ?"
	Call xParameterList.AddNumeric(apstrSelKigyo, 8, 0)
	xSql = xSql & "   AND M_科目.集計区分 = 0 "
	xSql = xSql & " ORDER BY M_科目.科目CD"
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintMeisai_KamokuListCnt, aparrMeisai_KamokuList,"（asCreate_SelectBox(meisai_ajax_insert_setKamoku.asp)）",SESSION("PROCID"),apblnConst_DebugMode)
		Case SQL_DATA_NONE ,SQL_NG
			apintDefault_ErrCd = P_CON_NO_EXIST_KAMOKU
			Exit Sub
	End Select

End Sub
%>
