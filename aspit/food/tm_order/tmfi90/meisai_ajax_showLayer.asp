<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kamoku/KamokuSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kamoku/KamokuSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->

<!--#INCLUDE FILE="../tmfi90/const.asp"-->
<!--#INCLUDE FILE="../tmfi90/default_vbs.asp"-->


<%
'************************************************************************
'*  ファイル名	: meisai_ajax_showLayer.asp
'*  機能概要	: 登録/更新時のajax処理
'*  備考		: 
'*  更新履歴    : Rev 13.8.6 新規作成 by 原田
'*              : Rev 13.10.1 科目セレクトのhidden項目を新しいものに変更 by 原田
'*              : Rev 15.4.2  部門セレクトボックスに在庫ｺﾝﾄﾛｰﾙの棚卸実施区分値を考慮 by 佐藤
'************************************************************************
	
	'■変数宣言
    Dim objBASP

	Dim apstrKeyCd					'振替目的CD
	Dim apintMode					'モード(0：追加/1：設定)
	Dim apStartDay
	Dim apTanaoroshiKbn             '棚卸実施区分(1：部門単位/2：店舗単位)

	Dim apstrMokuteki				'振替目的
	Dim apstrKamokuSeigyo		    '振替先科目制御
	Dim apstrKamokuCd			    '振替先科目CD
	Dim apstrTenpoBumonSeigyo		'振替先店舗部門制御
	Dim apstrTenpoCd				'振替先店舗CD
	Dim apstrBumonCd				'振替先部門CD
	Dim apstrShiyouSeigyo			'振替目的使用制御
	Dim apintTenpoCd	            '店舗CD


    Dim apintHyojiJyun              '店舗表示順
	
	Dim apintMeisai_UpdateListCnt	'更新対象カウント
	Dim aparrMeisai_UpdateList()	'更新対象明細
	
	'POSTされた値を取得
	apstrLogName     = cfRequestToCStr("strLogName")
	apstrKeyCd       = cfRequestToCStr("hidKeyCd")
	apintMode        = cfRequestToCStr("hidMode")
	apStartDay       = cfRequestToCStr("hidStartDay")
	apTanaoroshiKbn  = cfRequestToCInt("hidTanaoroshiKbn",1) 
	
	
	'POSTされた値(既に登録されている明細の表示用)
	Set objBASP = Server.CreateObject("BASP21")
	apstrMokuteki           = cfRequestToCStrWithBASP("hidMokuteki",objBASP)
	apstrKamokuSeigyo       = cfRequestToCStr("hidKamokuSeigyo")
	apstrKamokuCd           = cfRequestToCStr("hidKamoku")
	apstrTenpoBumonSeigyo   = cfRequestToCStr("hidTenpoBumonSeigyo")
	apstrTenpoCd            = cfRequestToCStr("hidTenpo")
	apstrBumonCd            = cfRequestToCStr("hidBumon")
	apstrShiyouSeigyo       = cfRequestToCStr("hidShiyouSeigyo")
	Set objBASP = Nothing
	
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

    '既に登録されている場合の処理
    If CInt(apintMode) = P_CON_INSERT_ERROR Then
		'店舗INDEXから店舗CD取得
	    apintTenpoCd = cfGetTenpoCd_Param(G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrStartDay, aplngLogonKigyoCd, apstrTenpoCd, apblnConst_DebugMode)
    
        apintMeisai_UpdateListCnt = 1
        Redim aparrMeisai_UpdateList(P_CON_COL_LAYER_TENPO_HYOJIJYUN ,0)
        aparrMeisai_UpdateList(P_CON_COL_LAYER_MOKUTEKI_CD ,0) = apstrKeyCd
        aparrMeisai_UpdateList(P_CON_COL_LAYER_MOKUTEKI_NAME, 0) = apstrMokuteki
        aparrMeisai_UpdateList(P_CON_COL_LAYER_KAMOKU_SEIGYO, 0) = apstrKamokuSeigyo
        aparrMeisai_UpdateList(P_CON_COL_LAYER_KAMOKU_CD, 0) = apstrKamokuCd
        aparrMeisai_UpdateList(P_CON_COL_LAYER_TENPOBUMON_SEIGYO, 0) = apstrTenpoBumonSeigyo
        aparrMeisai_UpdateList(P_CON_COL_LAYER_TENPO_HYOJIJYUN, 0) = apintTenpoCd
        aparrMeisai_UpdateList(P_CON_COL_LAYER_BUMON_CD, 0) = apstrBumonCd
        aparrMeisai_UpdateList(P_CON_COL_LAYER_SHIYOU_SEIGYO, 0) = apstrShiyouSeigyo
    End If

	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase

	If apintDefault_ErrCd = 0 Then
		
		Call asCreateHtml_LayerMeisai	
		
	End If
	
%>

<%
Sub asCreateSql_LayerMeisai()
'************************************************************************
'*  関数名      : Sub asCreateSql_LayerMeisai() 
'*  機能概要    : 振替目的情報の取得SQL作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.8.6 新規作成 by 原田
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Set xParameterList = New ParameterList
	
    'SQL文
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [M_振替目的].[振替目的CD],"
	xSql = xSql & " [M_振替目的].[振替目的],"
	xSql = xSql & " [M_振替目的].[振替先科目制御],"
	xSql = xSql & " [M_振替目的].[振替先科目CD],"
	xSql = xSql & " [M_振替目的].[振替先店舗部門制御],"
	xSql = xSql & " [M_振替目的].[振替先店舗CD],"
	xSql = xSql & " [M_振替目的].[振替先部門CD],"
	xSql = xSql & " [M_振替目的].[振替目的使用制御],"
	xSql = xSql & " [WK_店舗].[表示順]"
	xSql = xSql & " FROM [M_振替目的]"
	xSql = xSql & " LEFT JOIN ( "
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(P_CON_FCKBN, aplngLogonKigyoCd, apstrLogonUserId, P_CON_TENPOKBN, apStartDay, aplngLogonKigyoCd, "0", xParameterList)
	xSql = xSql & ") AS [WK_店舗]"
	xSql = xSql & "  ON [WK_店舗].[企業CD] = [M_振替目的].[企業CD]"
	xSql = xSql & " AND [WK_店舗].[店舗CD] = [M_振替目的].[振替先店舗CD]"
	xSql = xSql & " WHERE [M_振替目的].[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & " AND	[M_振替目的].[振替目的CD] = ?"
    Call xParameterList.AddNumeric(apstrKeyCd, 4, 0)
	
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
Sub asCreateHtml_LayerMeisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_LayerMeisai_Insert() 
'*  機能概要    : 振替目的登録画面のHTMLを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.8.6 新規作成 by 原田
'*              : Rev 15.4.2  部門セレクトボックスに在庫ｺﾝﾄﾛｰﾙの棚卸実施区分値を考慮 by 佐藤
'************************************************************************
Dim xMessage

    ' 登録画面JS関数
	'レイヤーの読込

	'振替マスタレイヤーで使用するセレクトインクルードの読込
	Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnConst_DebugMode)	    '店舗セレクト
	Call csIncludeBumonSelectHeader_Param("idBumonSelector", apblnConst_DebugMode)	    '部門セレクト
	Call csIncludeKamokuSelectHeader_Param("idKamokuSelector", apblnConst_DebugMode)    '科目セレクト	
	
    '既に登録されている場合の処理
    If CInt(apintMode) = P_CON_INSERT_ERROR Then
        xMessage = Replace(MSG_ERR042,"{0}","振替目的")
        xMessage = Replace(xMessage,"{1}",aparrMeisai_UpdateList(P_CON_COL_LAYER_MOKUTEKI_CD, 0))
	    Call asCreateHtml_CreateMessageHtml(xMessage)
	End If
%>

<form action="default.asp" method="post" name="frmLayer" id="frmLayer" onsubmit="return false">
	<table width="750px" border="1" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="150px">
		<col width="600px">
	</colgroup>
	<tr>
		<td class="cell_header cell_left">
			振替目的CD
		</td>
		<td class="cell_field">
		    <!--追加モード・既に登録されている場合-->
		    <% If (CInt(apintMode) = P_CON_LAYER_MODE_INSERT) Or CInt(apintMode) = P_CON_INSERT_ERROR Then %>
			    <div id="CdTuika">
				    <input type="text" id="idMokutekiCd" name = "MokutekiCd" style="width:40px;" maxlength="4">
				    <img src="<% = G_CON_IMG_ICON_REQUIRED %>">
			    </div>
			    
			    <!--既に登録されている場合-->
			    <% If CInt(apintMode) = P_CON_INSERT_ERROR Then %>
			    <script>
				        $("#idMokutekiCd").val("<%=aparrMeisai_UpdateList(P_CON_COL_LAYER_MOKUTEKI_CD, 0)%>");
	            </script>
			    <% End If %>
			    
			<!--設定モード-->
			<% Else %>
			    <label><%=aparrMeisai_UpdateList(P_CON_COL_LAYER_MOKUTEKI_CD, 0)%></label>
		    <% End If %>
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_left">
			振替目的
		</td>
		<td class="cell_field">
		
		    <input type="text" id="idMokuteki" style="width:300px;" maxlength="50">
			<img src="<% = G_CON_IMG_ICON_REQUIRED %>">
			
		    <!--設定モード・既に登録されている場合-->
		    <% If CInt(apintMode) = P_CON_LAYER_MODE_UPDATE Or CInt(apintMode) = P_CON_INSERT_ERROR Then %>
			<script>
	　		    $("#idMokuteki").val("<%=aparrMeisai_UpdateList(P_CON_COL_LAYER_MOKUTEKI_NAME, 0)%>");
	        </script>
	        <% End If %>
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_left">
			振替先科目制御
		</td>
		<td class="cell_field">
			<input type="radio" id="rdoKamoku0" name="rdoKamoku" value="0" checked onclick="asRadSeigyo('rdoKamoku')"><label for="rdoKamoku0">科目変更有り</label>
			<input type="radio" id="rdoKamoku1" name="rdoKamoku" value="1"         onclick="asRadSeigyo('rdoKamoku')" ><label for="rdoKamoku1">科目変更無し</label>
			
		    <!--設定モード・既に登録されている場合-->
		    <% If CInt(apintMode) = P_CON_LAYER_MODE_UPDATE Or CInt(apintMode) = P_CON_INSERT_ERROR Then %>
			    <script>
	　		        document.frmLayer.rdoKamoku["<%=aparrMeisai_UpdateList(P_CON_COL_LAYER_KAMOKU_SEIGYO, 0)%>"].checked = "true";
	            </script>
		    <% End If %>
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_left">
			振替先科目
		</td>
		<td class="cell_field">
            <select id="idKamokuSelector" name="selKamoku" style="width:300px">
	        </select>
			
		    <!--設定モード・既に登録されている場合-->
		    <% If CInt(apintMode) = P_CON_LAYER_MODE_UPDATE Or CInt(apintMode) = P_CON_INSERT_ERROR Then %>
			    <input type="hidden" id="idKamokuSelector_InitValue"            value="<%=aparrMeisai_UpdateList(P_CON_COL_LAYER_KAMOKU_CD, 0)%>">
			    <input type="hidden" id="idKamokuSelector_FlagNoSelect"         value="1">
			    <input type="hidden" id="idKamokuSelector_ValueType"            value="<% = G_CON_KAMOKU_SELECT_VALUE_TYPE_CODE %>">
			    <input type="hidden" id="idKamokuSelector_SummaryKubun"         value="<% = G_CON_KAMOKU_SELECT_SUMMARY_KUBUN_ALL %>">
			    <input type="hidden" id="idKamokuSelector_DisplayGyomuKubun"    value="">
		    <% End If %>
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_left">
			振替先店舗部門制御
		</td>
		<td class="cell_field">
			<input type="radio" id="rdoTenpoBumon0" name="rdoTenpoBumon" value="0" checked onclick="asRadSeigyo('rdoTenpoBumon')"><label for="rdoTenpoBumon0">店舗（部門）入力有り</label>
			<input type="radio" id="rdoTenpoBumon1" name="rdoTenpoBumon" value="1"         onclick="asRadSeigyo('rdoTenpoBumon')"><label for="rdoTenpoBumon1">店舗（部門）入力有り（固定）</label>
			<input type="radio" id="rdoTenpoBumon2" name="rdoTenpoBumon" value="2"         onclick="asRadSeigyo('rdoTenpoBumon')"><label for="rdoTenpoBumon2">店舗（部門）入力無し（自店舗自部門）</label>
			
		    <!--設定モード・既に登録されている場合-->
		    <% If CInt(apintMode) = P_CON_LAYER_MODE_UPDATE Or CInt(apintMode) = P_CON_INSERT_ERROR Then %>
			    <script>
				        document.frmLayer.rdoTenpoBumon["<%=aparrMeisai_UpdateList(P_CON_COL_LAYER_TENPOBUMON_SEIGYO, 0)%>"].checked = "true";
	            </script>
		    <% End If %>
			
		</td>
	</tr>
	
	<!--振替先店舗------------------------------------------------->
	<tr>
		<td class="cell_header_search TenpoSearchAreaOpenerSecond" nowrap id="idTenpoSearch">
		    振替先店舗<img src="<%= G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" >
		    
			<input type="hidden" class="Id_SelectBox" value="idTenpoSelector">
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="350" />
		</td>
		
		<td class="cell_field">
		    <!--設定モード・既に登録されている場合-->
		    <% If CInt(apintMode) = P_CON_LAYER_MODE_UPDATE Or CInt(apintMode) = P_CON_INSERT_ERROR Then %>
		        <% If Cint(aparrMeisai_UpdateList(P_CON_COL_LAYER_TENPOBUMON_SEIGYO, 0)) = P_CON_RDO_TENPOBUMON_NASHI then %>
			    <select id="idTenpoSelector" name="selTenpo" style="width:300px" disabled>
			    </select>
    		    
		        <% Else %>
		        <select id="idTenpoSelector" name="selTenpo" style="width:300px">
			    </select>
    			
			    <% End if %>
                   
                <input type="hidden" id="idTenpoSelector_InitValue" value="<%=aparrMeisai_UpdateList(P_CON_COL_LAYER_TENPO_HYOJIJYUN, 0)%>">
 
            <!--追加モード--> 
		    <% Else %>
		        <select id="idTenpoSelector" name="selTenpo" style="width:300px">
			    </select>
			    
			    <input type="hidden" id="idTenpoSelector_InitValue" value="0">
  
			<% End if %>
            
            <input type="hidden" id="idTenpoSelector_FlagNoSelect"  value="1">
		    <input type="hidden" id="idTenpoSelector_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
		</td>
	</tr>
	
	<!--振替先部門------------------------------------------------->
	<tr>
		<td class="cell_header cell_left">
			振替先部門
		</td>
		<td class="cell_field">
		    
		    <!--設定モード・既に登録されている場合-->
		    <% If CInt(apintMode) = P_CON_LAYER_MODE_UPDATE Or CInt(apintMode) = P_CON_INSERT_ERROR Then %>
		        <% If Cint(aparrMeisai_UpdateList(P_CON_COL_LAYER_TENPOBUMON_SEIGYO, 0)) = P_CON_RDO_TENPOBUMON_NASHI then %>
			    <select id="idBumonSelector" name="selBumon" style="width:300px" disabled>
			    </select> 
    		    
		        <% Else %>
		        <select id="idBumonSelector" name="selBumon" style="width:300px">
			    </select> 
    			
			    <% End if %>
                <input type="hidden" id="idBumonSelector_InitValue" name="Select_Bumon_InitValue" value="<%=aparrMeisai_UpdateList(P_CON_COL_LAYER_BUMON_CD, 0)%>"> <!--初期値-->

            
            <!--追加モード-->
		    <% Else %>
		        <select id="idBumonSelector" name="selBumon" style="width:300px">
			    </select>
			    
		    <% End If %>		    
	        
	        <input type="hidden" id="idBumonSelector_ValueType"      name="Select_Bumon_ValueType"       value="<% = G_CON_BUMON_SELECT_VALUE_TYPE_CODE %>">               <!--値の持ち方-->
	        <input type="hidden" id="idBumonSelector_IdTenpoSelect"  name="Select_Bumon_IdTenpoSelect"   value="idTenpoSelector">                                          <!--連動させる店舗セレクトボックス-->
	      
			<% If CInt(apTanaoroshiKbn) = P_CON_TANAOROSHI_BUMON Then %>
	        <!--棚卸実施区分：部門単位-->
	        	<input type="hidden" id="idBumonSelector_EnableNoConfig" 	name="Select_Bumon_EnableNoConfig" 		value="0">	<!--未設定表示フラグ-->
	            <input type="hidden" id="idBumonSelector_FlagNoSelect"   	name="Select_Bumon_FlagNoSelect" 		value="1">	<!--選択無し表示フラグ-->
	            <input type="hidden" id="idBumonSelector_NoSelectLabelType" name="Select_Bumon_NoSelectLabelType" 	value="<% = G_CON_NOSELECT_LABEL_TYPE_BLANK %>">	<!--選択なし項目のラベル区分 -->
	        <% Else %>
	        <!--棚卸実施区分：店舗単位-->
	        	<input type="hidden" id="idBumonSelector_EnableNoConfig" 	name="Select_Bumon_EnableNoConfig"  	value="1">	<!--未設定表示フラグ-->
	            <input type="hidden" id="idBumonSelector_FlagNoSelect"   	name="Select_Bumon_FlagNoSelect" 		value="0">	<!--選択無し表示フラグ-->
	        <% End If %>
		
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_left">
			振替目的使用制御
		</td>
		<td class="cell_field">
			<input type="radio" id="rdoShiyou0" name="rdoShiyou" value="0" checked><label for="rdoShiyou0">本部、店舗で使用</label>
			<input type="radio" id="rdoShiyou1" name="rdoShiyou" value="1"        ><label for="rdoShiyou1">本部のみ使用</label>
			<input type="radio" id="rdoShiyou2" name="rdoShiyou" value="2"        ><label for="rdoShiyou2">店舗のみ使用</label>
			                                                                     
		    <!--設定モード・既に登録されている場合-->
		    <% If CInt(apintMode) = P_CON_LAYER_MODE_UPDATE Or CInt(apintMode) = P_CON_INSERT_ERROR Then %>
			<script>
	　			    document.frmLayer.rdoShiyou["<%=aparrMeisai_UpdateList(P_CON_COL_LAYER_SHIYOU_SEIGYO, 0)%>"].checked = "true";
	        </script>
		    <% End If %>
		    
		</td>
	</tr>
	</table>
	

   
    <%'共通セレクトボックス・レイヤー用hidden項目 %>
    <!-- 更新用引き継ぎ項目 -->
    <% If CInt(apintMode) = P_CON_LAYER_MODE_UPDATE Then %>
	    <input type="hidden" name="hidMokutekiCD"     value="<%=aparrMeisai_UpdateList(P_CON_COL_LAYER_MOKUTEKI_CD, 0)%>">
	<% End If %>
    <input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= P_CON_FCKBN %>">
    <input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd %>">
    <input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId %>">
    <input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= P_CON_TENPOKBN%>">
    <input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apStartDay %>">
    <input type="hidden" id="idSelect_Common_FormId"            value="frmLayer" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
    <input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />
    
</FORM>
    
<% If CInt(apintMode) = P_CON_LAYER_MODE_INSERT Or CInt(apintMode) = P_CON_INSERT_ERROR Then %>
    <% '登録ボタン'%>
    <img src="<% = IMG_INSERT %>" id="imgInsert" name="imgInsert" alt="登録" class="img_button img_right">
    
<% Else %>
    <% '更新ボタン'%>
    <img src="<% = IMG_UPDATE %>" id="imgUpdate" name="imgUpdate" alt="更新" class="img_button img_right">
    
    <% '削除ボタン'%>
    <img src="<% = IMG_DELETE %>" id="imgDelete" name="imgDelete" alt="削除" class="img_button img_right">
    
<% End If %>

<%
End Sub
%>
