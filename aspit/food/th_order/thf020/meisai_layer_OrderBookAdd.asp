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
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_hacchu/HacchuBunruiHacchu.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_hacchu/HacchuBunruiHacchu_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/shiiresaki_thf020/Shiiresaki_thf020_Select.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/shiiresaki_thf020/Shiiresaki_thf020_Select_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/shiiresaki_thf020/Shiiresaki_thf020_Search.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/shiiresaki_thf020/Shiiresaki_thf020_Search_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/haisou_pattern_thf020/HaisouPatternSelect_js.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_layer_OrderBookAdd.asp
'*  機能概要    : オーダーブック追加レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】エラー改善を実施・「Request("strLogName")」→「apstrLogName」 by 吉村
'************************************************************************
	'■変数宣言
	Dim apProcessingResult	                    '処理結果(P_CON_AJAX_RESULT_～～が格納される)
	Dim apblnHatchuBunruiSelectDisplayFlag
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
    Case Else   '各種エラー(javascript側でメッセージを表示)
	    Response.Clear()    'エラー時は定数のみを返す
        Response.Write(apProcessingResult)
	End Select
	
'************************************************************************
'*  関数名      : asMain()
'*  機能概要    : メイン
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】エラー改善を実施 by 吉村
'************************************************************************
Sub asMain()

    Select Case CLng(Request("intShoriMode"))
    Case P_CON_SHORI_MODE_ORDERBOOK_HYOJI

        '店舗発注分類セレクトの存在チェック（meisai_vbs.aspから処理を移動 ※レイヤ表示毎のチェックが必要）
        If cfIsExistHacchuBunruiHacchuList_Param(Request("intTenpoCD"), Request("intBumonCD"), Request("intReqHaisoKubun"), Request("lngReqShiiresakiCD"), 1, apblnConst_DebugMode) Then
            apblnHatchuBunruiSelectDisplayFlag = True
        Else
            apblnHatchuBunruiSelectDisplayFlag = False
        End If

        '【レイヤ用】
        If apblnHatchuBunruiSelectDisplayFlag Then
            '発注分類セレクト(発注用)を利用
            Call csIncludeHacchuBunruiHacchuSelectHeader_Param("idHacchuBunruiSelector_OrderBook_Add", apblnConst_DebugMode)
        End If

        'HTML生成
        Call asCreateHtml()

    Case P_CON_SHORI_MODE_ORDERBOOK_INSERT
        'オーダーブック登録処理
        Call csCollectOperationLog("オーダーブック更新")
        If Not afInsertOrderBook() Then
            Exit Sub
        End If
    End Select

    apProcessingResult = P_CON_AJAX_RESULT_SUCCESS
End Sub

'************************************************************************
'*  関数名      : afInsertOrderBook
'*  機能概要    : オーダーブック登録
'*  引数        : 無し
'*  戻り値      : True ：正常
'*              : False：異常
'*  備考        : OB設定の削除ボタン押下時の処理
'*              : 業態オーダーブックは当画面では削除不可
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
Function afInsertOrderBook()
    Dim xSql
    Dim xTempCnt
    Dim xResultCode

    'アクションログ出力
    Call asPutUserActionLog_Add_OrderBook_Start(Request("strShokuzaiCD"),Request("intHatchuBunruiCD"))

    'パラメータクエリ用
    Dim xParameterList
    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      'X'  "
    xSql = xSql & "FROM M_ｵｰﾀﾞﾌﾞｯｸ  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    企業CD = ? "
    xSql = xSql & "    AND 店舗CD = ? "
    xSql = xSql & "    AND 発注分類CD = ? "
    xSql = xSql & "    AND 食材CD = ? "

    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)          '企業CD
    Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)        '店舗CD
    Call xParameterList.AddNumeric(Request("intHatchuBunruiCD"), 4, 0) '発注分類CD
    Call xParameterList.AddVarchar(Request("strShokuzaiCD"), 13)       '食材CD

    xResultCode = cfIsExistData_CPT(xSql, xParameterList,"afInsertOrderBook(meisai_layer_OrderBookAdd.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        xParameterList.Clear()
        xSql = ""
        xSql = xSql & "UPDATE M_ｵｰﾀﾞﾌﾞｯｸ SET "
        xSql = xSql & "      ﾕｰｻﾞID = ? "
        xSql = xSql & "    , 更新日付 = CONVERT(VARCHAR, GETDATE(), 111) + ' ' + CONVERT(CHAR (8), GETDATE(), 108) "
        xSql = xSql & "WHERE "
        xSql = xSql & "    企業CD = ? "
        xSql = xSql & "    AND 店舗CD = ? "
        xSql = xSql & "    AND 発注分類CD = ? "
        xSql = xSql & "    AND 食材CD = ? "

        Call xParameterList.AddVarchar(Session("LogonID"), 8)              'ﾕｰｻﾞID
        Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)          '企業CD
        Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)        '店舗CD
        Call xParameterList.AddNumeric(Request("intHatchuBunruiCD"), 4, 0) '発注分類CD
        Call xParameterList.AddVarchar(Request("strShokuzaiCD"), 13)       '食材CD
    Case SQL_DATA_NONE
        xParameterList.Clear()
        xSql = ""
        xSql = xSql & "INSERT INTO M_ｵｰﾀﾞﾌﾞｯｸ(  "
        xSql = xSql & "    企業CD "
        xSql = xSql & "    , 店舗CD "
        xSql = xSql & "    , 発注分類CD "
        xSql = xSql & "    , 食材CD "
        xSql = xSql & "    , 優先順位 "
        xSql = xSql & "    , ﾕｰｻﾞID "
        xSql = xSql & "    , 更新日付 "
        xSql = xSql & "    , 登録日付 "
        xSql = xSql & ")  "
        xSql = xSql & "VALUES (  "
        xSql = xSql & "    ? "
        xSql = xSql & "    , ? "
        xSql = xSql & "    , ? "
        xSql = xSql & "    , ? "
        xSql = xSql & "    , 9999 "
        xSql = xSql & "    , ? "
        xSql = xSql & "    , CONVERT(VARCHAR, GETDATE(), 111) + ' ' + CONVERT(CHAR (8), GETDATE(), 108) "
        xSql = xSql & "    , CONVERT(VARCHAR, GETDATE(), 111) + ' ' + CONVERT(CHAR (8), GETDATE(), 108) "
        xSql = xSql & ")  "

        Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)          '企業CD
        Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)        '店舗CD
        Call xParameterList.AddNumeric(Request("intHatchuBunruiCD"), 4, 0) '発注分類CD
        Call xParameterList.AddVarchar(Request("strShokuzaiCD"), 13)       '食材CD
        Call xParameterList.AddVarchar(Session("LogonID"), 8)              'ﾕｰｻﾞID
    Case Else
        'SQL_NG
        'アクションログ出力
        Call asPutUserActionLog_Add_OrderBook_End("NG")
        apProcessingResult = P_CON_AJAX_RESULT_ORDERBOOK_INSERT_FAILED
        Set xParameterList = Nothing
        Exit Function
    End Select

    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afInsertOrderBook(meisai_layer_OrderBookAdd.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        'DBアクセスエラー
        'アクションログ出力
        Call asPutUserActionLog_Add_OrderBook_End("NG")
        apProcessingResult = P_CON_AJAX_RESULT_ORDERBOOK_INSERT_FAILED
        Set xParameterList = Nothing
        Exit Function
    End If

    'アクションログ出力
    Call asPutUserActionLog_Add_OrderBook_End("OK")

    Set xParameterList = Nothing
    afInsertOrderBook = True

End Function

'************************************************************************
'*	関数名	    : asCreateHtml
'*	機能概要    : HTMLを生成
'*	引数	    : 無し
'*	備考	    :
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'************************************************************************
Sub asCreateHtml()

'レイヤ内HTMLを作成%>

    <%If apblnHatchuBunruiSelectDisplayFlag Then%>
        <div id='idDummy'>
        </div>
        <div style="margin-top: 10px;">
            <span>リストから追加したい発注分類を選択し、登録ボタンを押下してください。</span>
        </div>
        <br />
        <table>
            <tr>
                <td>
                    <table class="tbl_radius tbl_shadow">
                    <!--発注分類-->
	                    <tr>
		                    <td class="cell_header" width="100">
			                    発注分類
		                    </td>
		                    <td class="cell_field" width="520">
			                    <select id="idHacchuBunruiSelector_OrderBook_Add" class="sel_100per">
			                    </select>
			                    <input type="hidden" id="idHacchuBunruiSelector_OrderBook_Add_InitValue"          value="">
			                    <input type="hidden" id="idHacchuBunruiSelector_OrderBook_Add_IdTenpoSelect"      value="">
			                    <input type="hidden" id="idHacchuBunruiSelector_OrderBook_Add_IdBumonSelect"      value="">
			                    <input type="hidden" id="idHacchuBunruiSelector_OrderBook_Add_IdShiiresakiSelect" value="">
			                    <input type="hidden" id="idHacchuBunruiSelector_OrderBook_Add_TenpoCD"            value="<%=Request("intTenpoCD")%>">
			                    <input type="hidden" id="idHacchuBunruiSelector_OrderBook_Add_BumonCD"            value="<%=Request("intBumonCD")%>">
			                    <input type="hidden" id="idHacchuBunruiSelector_OrderBook_Add_ShiiresakiCD"       value="">
               		            <input type="hidden" id="idHacchuBunruiSelector_OrderBook_Add_FlagKeepSelected"   value="">
                                <input type="hidden" id="idHacchuBunruiSelector_OrderBook_Add_OutputType"         value="1">
		                    </td>
	                    </tr>
                    </table>
                </td>
            </tr>
            <tr>
                <td align="right">
                    <img src="<% = G_CON_IMG_BTN_SUB_INSERT %>" alt="登録" class="img_button" id='idInsertOderBook'>
                </td>
            </tr>
        </table>
    <%Else%>
        <br />
        <span class="BoldRed">追加対象の発注分類が存在しません。</span>
    <%End If%>

<script type="text/javascript">
<!--
    $(function () {

        $("#idInsertOderBook").click(function () {
            asInsertOrderBook();
        });        

        <%If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_SMARTPHONE Then%>
            $("#idLayer_OrderBookAdd").width('auto');
        <%End If%>
    })

<%
'************************************************************************
'*	JS関数名    : asInsertOrderBook
'*	機能概要    : OB設定(追加)押下時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function asInsertOrderBook() {
    //確認メッセージを表示
    if (!confirm('<%=MSG_COMF002%>')) {
        return;
    }

    var xHatchuBunruiCD
    xHatchuBunruiCD = $("#idHacchuBunruiSelector_OrderBook_Add").val().substring(3);

	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName        : '<%=apstrLogName%>'
		, intShoriMode      : <% = P_CON_SHORI_MODE_ORDERBOOK_INSERT %>
		, intTenpoCD        : <%=Request("intTenpoCD")%>
		, intHatchuBunruiCD : xHatchuBunruiCD
		, strShokuzaiCD     : $('#idLayer_OrderBookAdd_ShokuzaiCD').text()
	}
	asDebugShowMap(xDataMap)

    // Ajax実行
	csAspitLoad({
	    selector   : "#idDummy"
        ,name       : "asInsertOrderBook"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../thf020/meisai_layer_OrderBookAdd.asp"
        ,data       : xDataMap
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            var xHatchuBunruiMeisho;
            xHatchuBunruiMeisho = $("#idHacchuBunruiSelector_OrderBook_Add option:selected").text();
            switch (responseText) {
                case '<%=P_CON_AJAX_RESULT_ORDERBOOK_INSERT_FAILED %>': //オーダーブック登録失敗
                    afShowErrorMessage("idLayer_OrderBookAddMeisai", '「' + xHatchuBunruiMeisho + ' 」への追加処理に失敗しました。');
                    break;
                default:	                                            // 正常終了
                    afShowErrorMessage("idLayer_OrderBookAddMeisai", '「' + xHatchuBunruiMeisho + ' 」への追加が完了しました。');
                    break;
            }
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            // ajaxエラー
            afShowErrorMessage("idLayer_OrderBookAddMeisai", "<%=MSG_ERR057%>");
            <%If apblnConst_DebugMode Then%>
            // エラー内容をHTML表示
            $("#divMeisai").html(responseText);
            $("#divMeisai").show();
            <%End If%>
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            // ajaxWait画面非表示化
            afAjaxWaitHide();
        }
	});

}

// -->
</script>
<%
End Sub
%>
