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
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf740/const.asp"-->
<%
'************************************************************************
'*  ファイル名  : upload_layeriframe_Form.asp
'*  機能概要    : アップロード処理のファイルアップロードフォーム画面の処理
'*  備考        : (レイヤ内インラインフレーム)
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'*              : Rev 14.7.8 仕入先ログイン時処理修正 by 福岡
'************************************************************************
	'■変数宣言
	Dim apstrKitenDay				'基点日
	Dim apintKessanDay				'決算日
	Dim apintGatsudoFlg				'月度ﾌﾗｸﾞ
	Dim apstrGatsudo				'月度
	Dim apstrEndDay					'月度終了日
' Add -S- Rev 14.7.8
	Dim aplngKigyoCd				'企業CD
' Add -E- Rev 14.7.8
    
	'POSTされた値を取得
	apstrLogName     = cfRequestToCStr("strLogName")
' Add -S- Rev 14.7.8
	aplngKigyoCd     = cfRequestToCLng("lngKigyoCd", 0)
' Add -E- Rev 14.7.8
	
	'セッションチェック
	If Not(cfSessionCheck_t) Then Response.End
	
	'DB接続
	If Not cfConnectDatabase Then Response.End
	
	'閉店店舗の判断基準となる基点日を取得する
	Call asGetKitenDay()
	
	'DB接続解除
	Call cfCloseDatabase
	
'インラインフレーム内HTMLを作成
Response.Clear()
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
<link rel="StyleSheet" type="text/css" href="<%= TM_CSS %>">
<link rel="StyleSheet" type="text/css" href="../tmf740/tmf740.css">
<title><%= P_CON_TITLE_BROWSER%></title>
</head>
<body>

<%' ファイルアップロードなので"multipart/form-data" %>
<form enctype="multipart/form-data" name="frmUpload" action="upload_layeriframe_Start.asp" method="post">
    <!-- 店舗ﾏﾙﾁｾﾚｸﾄ -->
    <!--◆店舗ログイン以外 -->
    <% If apstrComType <> CON_TENPO Then %>        
        <table width="90%" style="margin-left:25px; margin-bottom:5px;">
	        <tr>
		        <td>
			        <img class="img_button" src="<%= G_CON_IMG_BTN_GYOTAI_TENPO %>" alt="業態・店舗指定" onclick="asShowUnit()">
		        </td>			    
	        </tr>
        </table>
        <%'■ログインユーザが「仕入先」の場合 %>
        <% If apstrComType = CON_SIIRE Then %>
 			<input type="hidden" class="Id_SelectBox" id="idKigyoSelector" value="<%=aplngKigyoCd%>" />
        <% End If %>
   
        <table name="LayerTable" id="LayerTable" width="90%" align="center" style="display:none;">
        <tr>
            <td class="common_search_cell_header" style="width:120px">
                発注分類設定単位
            </td>
            <td class="cell_field">
                <input type="radio" name="rdoUnitL" id="rdoUnitL_<%=P_CON_UNIT_GYOTAI %>" value="<%=P_CON_UNIT_GYOTAI %>" checked onclick="asChangeUnitL();">
	            <label for="rdoUnitL_<%=P_CON_UNIT_GYOTAI %>">業態</label>
		        <input type="radio" name="rdoUnitL" id="rdoUnitL_<%=P_CON_UNIT_TENPO %>" value="<%=P_CON_UNIT_TENPO %>" onclick="asChangeUnitL();">
	            <label for="rdoUnitL_<%=P_CON_UNIT_TENPO %>">店舗</label>
            </td>
        </tr>
        <tr name="LGyotai">
            <td class="common_search_cell_header">
			    業態名			
		    </td>
		    <td class="cell_field" style="padding: 3px; width:400px">
			    <select id="idGyotaiSelector_Layer" class="sel_100per" size="5" multiple>
			    </select>
			    <input type="hidden" id="idGyotaiSelector_Layer_InitValue"          value="<% = 0 %>">
                <input type="hidden" id="idGyotaiSelector_Layer_FlagNoSelect"       value="1">
                <input type="hidden" id="idGyotaiSelector_Layer_FlagHacchuBunrui"   value="0">      
                <%'■ログインユーザが「仕入先」以外の場合 %>
                <% If Not apstrComType = CON_SIIRE Then %>
                    <input type="hidden" id="idGyotaiSelector_Layer_ValueType" value="<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>" >
                <%'■ログインユーザが「仕入先」の場合%>
                <% Else %>
                    <input type="hidden" id="idGyotaiSelector_Layer_ValueType" value="<% = G_CON_S_GYOTAI_SELECT_VALUE_TYPE_CODE %>" >                    
                    <input type="hidden" id="idGyotaiSelector_Layer_IdKigyoSelect" value="idKigyoSelector" >
                <% End If %>
		    </td>
	    </tr>
        <tr name="LTenpo" style="display:none">
            <td class="common_search_cell_header">           
	            店舗名	            
            </td>
	        <td class="cell_field" style="padding: 3px; width:400px">
		        <select id="idTenpoSelector_Layer" class="sel_100per" size="5" multiple>
		        </select>			        
		        <input type="hidden" id="idTenpoSelector_Layer_InitValue"           value="0">
                <input type="hidden" id="idTenpoSelector_Layer_FlagNoSelect"        value="1">
                <input type="hidden" id="idTenpoSelector_Layer_FlagTenpoTanka"      value="9">
                <input type="hidden" id="idTenpoSelector_Layer_FlagHacchuBunrui"    value="0">	            	                
                
                <%'■ログインユーザが「仕入先」以外の場合 %>
                <% If Not apstrComType = CON_SIIRE Then %>
                    <input type="hidden" id="idTenpoSelector_Layer_ValueType" value="<%= G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
                <%'■ログインユーザが「仕入先」の場合%>
                <% Else %>
                    <input type="hidden" id="idTenpoSelector_Layer_ValueType" value="<%= G_CON_S_TENPO_SELECT_VALUE_TYPE_CODE %>">                    
                    <input type="hidden" id="idTenpoSelector_Layer_IdKigyoSelect" value="idKigyoSelector" >
                <% End If %>                    
	        </td>
	    </tr><td></td>
	    <tr>
	        <td colspan="2">		            
	            <span style="color:Red"><b>業態名・店舗名を指定する場合は、ファイルに指定した業態・店舗は無視されます</b></span>	
	        </td>
	    </tr>
	    </table>
    <% End If %>    	
	
	<!-- ULﾓｰﾄﾞ,送信ファイル -->
    <table width="90%" align="center" style="margin-top:20px">
    <colgroup>
	    <col width="114px">
	    <col width="*">
    </colgroup>
    <tr>
        <td class="common_search_cell_header cell_center">
		    アップロードモード
	    </td>
	    <td class="cell_field cell_left">
		    <input type="radio" name="rdo_UMode" id="UMode_OverWrite" value="0" checked>
	        <label for="UMode_OverWrite">再作成</label>
	        <input type="radio" name="rdo_UMode" id="UMode_Add" value="1">
	        <label for="UMode_Add">追記</label>
	    </td>
    </tr>
    <tr>
        <td class="common_search_cell_header cell_center">送信ファイル</td>
	    <td class="cell_field cell_left">
			<input type="file" name="uploadFile1" id="uploadFile1" style="width:340px; background-color:white;" onKeyPress="return false;">
		</td>
    </tr>
    </table>
	
	<table width="90%" align="right" style="margin-top:5px; margin-right:28px">
	    <tr>
		    <td style="height:35px; text-align:right; vertical-align:bottom;">
			    <img src="<%= G_CON_IMG_BTN_SUB_TRANSMIT %>" class="divLinkClass" id="btnSendData" alt="送信" onclick="asUploadStart()">&nbsp&nbsp
			    <img src="<%= G_CON_IMG_BTN_SUB_RESET %>" class="divLinkClass img_button" name="imgResetU" id="btnReset" alt="入力リセット">
		    </td>			    
	    </tr>
    </table>
    
    <%'共通セレクトボックス・レイヤー用hidden項目 %>
    <input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode %>">
    <input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd %>">
    <input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId %>">
    <input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn %>">
    <input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay %>">
    <input type="hidden" id="idSelect_Common_FormId"            value="divKensaku" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
    <input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />
    
    <input type="hidden" id="idSelect_Common_MstReferType"			name="Common_MstReferType"				value="<%= apintMstReferType %>">
    <!--<input type="hidden" id="idSelect_Common_FlagMaintenanceOnly"	name="Common_FlagMaintenanceOnly"		value="<%= cfIIf(apblnFlagMaintenanceOnly, 1, 0) %>">-->
    <input type="hidden" id="idSelect_Common_LogonShiiresakiCd"		name="Select_Common_LogonShiiresakiCd"	value="<%= aplngLogonKigyoCd %>">
    
    <%'サブミット用 %>
    <input type="hidden" id="hidTaisyo" name="hidTaisyo">
    <input type="hidden" id="hidWrite"  name="hidWrite">
    <input type="hidden" id="hidTenpo"  name="hidTenpo">
    <input type="hidden" id="hidGyotai" name="hidGyotai">
    <input type="hidden" id="hidKiten"  name="hidKiten">
    <input type="hidden" id="hidUnit"   name="hidUnit">    
<%'Add -S- Rev 14.7.8 %>
    <input type="hidden" id="hidKigyoCd" name="hidKigyoCd" value="<%=aplngKigyoCd%>">    
<%'Add -E- Rev 14.7.8 %>
</form>
<%
' 共通Javascript読み込み
Call csIncludeCommonJavascriptHtmlHeader_FixKeyCookie()
' ⇒二番目のレイヤが不要な場合は「csCommonDivHtml」に変更してください
Call csCommonDivHtmlSecond()
' セレクトボックス読み込み
Call asCreateSelectBox_Upload()
%>

<%
Function asGetKitenDay()
'************************************************************************
'*  関数名      : Function asGetKitenDay
'*  機能概要    : 閉店店舗の判断基準となる基点日を取得する
'*  引数        : なし
'*  戻り値      : なし
'*  備考        :
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************

	'◆ログインユーザが「仕入先」以外の場合
	If Not apstrComType = CON_SIIRE Then
	    '当年当月度を取得
	    If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
		    Response.End
	    End If
	    
        '月度開始日を取得
	    Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
	    '基点日を取得
	    Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
    	
	'◆ログインユーザが「仕入先」の場合
	Else
	    '基点日を取得
	    Call cfGetKitenDay_Shiiresaki(aplngLogonKigyoCd, cfSetDatetime, apstrKitenDay, apblnConst_DebugMode)
    End If	
End Function
%>

<%
Function afGetKessanDayGatsudoFlg(ByRef rintKessanDay, ByRef rintGatsudoFlg)
'************************************************************************
'*  関数名      : Function afGetKessanDayGatsudoFlg
'*  機能概要    : 決算日と月度ﾌﾗｸﾞを取得
'*  引数        : ByRef rintKessanDay  : 決算日(OUT)
'*              : ByRef rintGatsudoFlg : 月度ﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetKessanDayGatsudoFlg = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [M_企業].[決算日]"
	xSql = xSql & ",[M_企業].[月度ﾌﾗｸﾞ]"
	xSql = xSql & " FROM [M_企業]"
	xSql = xSql & " WHERE [M_企業].[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKessanDayGatsudoFlg(search_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(search_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
	Case Else
		'SQL_SUCCESS
		rintKessanDay     = CInt(xTempTbl(0,0))
		rintGatsudoFlg    = CInt(xTempTbl(1,0))
		afGetKessanDayGatsudoFlg = True
	End Select
	Set xParameterList = Nothing
	
End Function
%>

<%
Sub asCreateSelectBox_Upload()
'************************************************************************
'*  関数名      : Sub asCreateSelectBox_Upload() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************

	'【レイヤーの読込】
	'◆ログインユーザが「仕入先」以外の場合
    If apstrComType <> CON_SIIRE Then
        Call csCreateTenpoSearchLayerHtml_Param(false)          '店舗検索レイヤー
    '◆ログインユーザが「仕入先」の場合
    Else        
        Call csCreateTenpoSearchLayerHtml_Shiiresaki(false)     '店舗検索レイヤー
    End If
	
	'【セレクト・検索用インクルードの読込】
    '◆ログインユーザーが「店舗」以外の場合
    If apstrComType <> CON_TENPO Then
	    '◆ログインユーザが「仕入先」以外の場合
	    If apstrComType <> CON_SIIRE Then	        
            Call csIncludeTenpoSelectHeader_Param("idTenpoSelector_Layer", apblnConst_DebugMode)    '店舗セレクト(アップロードレイヤー)
            Call csIncludeGyotaiSelectHeader_Param("idGyotaiSelector_Layer", apblnConst_DebugMode)  '業態セレクト
            Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)                      '店舗検索レイヤー
        '◆ログインユーザが「仕入先」の場合
	    Else 
	        Call csIncludeTenpoSelectHeader_Shiiresaki("idTenpoSelector_Layer", apblnConst_DebugMode)   '店舗セレクト(アップロードレイヤー)
	        Call csIncludeGyotaiSelectHeader_Shiiresaki("idGyotaiSelector_Layer", apblnConst_DebugMode) '業態セレクト
	        Call csIncludeTenpoSearchHeader_Shiiresaki(False , apblnConst_DebugMode)                    '店舗検索レイヤー
        End If   
    End If
End Sub
%>

<script type="text/javascript">
<!--
$(function(){	
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$(".img_button").live("click", function(){		
		// 全画像ボタンをdisabled化
		$(".img_button").attr("disabled", "true");
		
		// name属性からどの画像ボタンが押下されたかを判断
		var xName = $(this).attr("name");
		switch (xName) {
		    case "imgResetU":	    //入力リセット
			if (confirm(MSG_COMF016)) {
				frmUpload.reset()
			}
			break;
		}
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");		
	})
})

<%
'************************************************************************
'*  JS関数名    : asUploadStart
'*  機能概要    : 添付ファイルのチェックとアップロード処理の開始
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
%>
function asUploadStart() {
	$("#uploadFile1").attr("disabled", "true");
	// 送信ファイル必須チェック
	if ($("#uploadFile1").val() == "") {
		alert("ファイルを選択してください");
		$("img.img_button").show();
		$("#uploadFile1").removeAttr("disabled");
		return;
	}
	// 送信ファイル拡張子チェック
	if($("#uploadFile1").val().slice(-4) !=".csv" ){
	    alert("選択ファイルが不正です（拡張子「csv」）");
	    $("img.img_button").show();
		$("#uploadFile1").removeAttr("disabled");
		return;
	}
	
	// 店舗必須チェック
    if (<%= apstrComType %> != <%= CON_TENPO %>){
        if ($("#idTenpoSelector_Layer").val() == null) {
	        alert(cfReplaceMessage(MSG_ERR001, '店舗名'));
	        $("#idTenpoSelector_Layer").focus();
	        $("img.img_button").show();
	        $("#uploadFile1").removeAttr("disabled");
	        return false;
        }
    }
    
	$("#uploadFile1").removeAttr("disabled");
	
	//hidden項目にサブミット用として値格納	
	$("#hidWrite").val($("input[name=rdo_UMode]:checked").val());
	
    if (<%= apstrComType %> != <%= CON_TENPO %>){
	    $("#hidTenpo").val($("#idTenpoSelector_Layer").val().join());
	    $("#hidGyotai").val($("#idGyotaiSelector_Layer").val().join());
	    
	    if (document.getElementById('LayerTable').style.display == 'none'){     	
    	    $("#hidUnit").val(0);
        }else{
            $("#hidUnit").val($("input[name=rdoUnitL]:checked").val());
        }
	}else{
	    $("#hidTenpo").val(<%=aplngTenpoCd %>);
	    $("#hidGyotai").val(0);
	    $("#hidUnit").val(0);
	}
	
	$("#hidKiten").val("<%= apstrKitenDay %>");
	

	frmUpload.submit();
}

<%
'************************************************************************
'*	JS関数名    : asChangeUnitL
'*	機能概要    : 発注分類設定単位の変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
%>
function asChangeUnitL() {
    // 業態選択時
    if($("#rdoUnitL_<%=P_CON_UNIT_GYOTAI %>").attr("checked") == true){        
        $("[name=LGyotai]").show();
        $("[name=LTenpo]").hide();
    }else{ 
    // 店舗選択時
        $("[name=LGyotai]").hide();
        $("[name=LTenpo]").show();
    }
}

<%
'************************************************************************
'*	JS関数名    : asShowUnit
'*	機能概要    : 発注分類設定単位のテーブル表示
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
%>
function asShowUnit() {    
    // Table表示
    if (document.getElementById('LayerTable').style.display == 'none'){      
        $("[name=LayerTable]").show();
    }else{ 
    // Table非表示
        $("[name=LayerTable]").hide();
    }
}
// -->
</script>
</body>
</html>
