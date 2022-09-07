<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : '*  備考        : tmfi50をもとに新規作成 (tmfj70が標準。tmfi50はアメイズ専用)
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'*              : Rev 18.4.17 No.18_011  棚卸数の原価への反映と食材管理マスタの改修(s-833)  by 矢俣
'*              : Rev 19.6.10 No.19_007  イートアンド新受発注対応_発注支援（s-898）by 白水
'*              : Rev 22.7.14  V2A9-410 【保守対応】食材管理設定マスタのタイムアウトエラーについて by 松尾
'*				: Rev 22.8.17 V2A9-352 食材管理設定マスタへのDL/UL機能の追加 by大隈 
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	'仕入先セレクトボックスを利用
	Call csIncludeShiiresakiSelectHeader_Param("idShiiresakiSelector", apblnConst_DebugMode)
	'仕入先セレクトボックスを利用
	Call csIncludeShiiresakiSelectHeader_Param("idShiiresakiSelector_tenpo", apblnConst_DebugMode)
	'仕入先検索レイヤーを利用
	Call csIncludeShiiresakiSearchHeader_Param(False, apblnConst_DebugMode)
	
	If  apstrComType <> CON_TENPO Then
		'店舗セレクトボックスを利用
		Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnConst_DebugMode)
	    '店舗検索レイヤーを利用
	    Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)	
		'業態セレクトボックスを利用
		Call csIncludeGyotaiSelectHeader_Param("idGyotaiSelector", apblnConst_DebugMode)
	    '業態検索レイヤーを利用
	    Call csIncludeGyotaiSearchHeader_Param(False, apblnConst_DebugMode)	
	End If
	
	'店舗発注分類セレクトボックス・検索レイヤを利用  店舗
	Call csIncludeHacchuBunruiTenpoSelectHeader_Param("idHacchuBunruiSelector_Tenpo", apblnConst_DebugMode)
	Call csIncludeHacchuBunruiTenpoSearchHeader_Param(False, apblnConst_DebugMode)
	
	'店舗発注分類セレクトボックス・検索レイヤを利用  業態
	Call csIncludeHacchuBunruiGyotaiSelectHeader_Param("idHacchuBunruiSelector_Gyotai", apblnConst_DebugMode)
	Call csIncludeHacchuBunruiGyotaiSearchHeader_Param(False, apblnConst_DebugMode)
	
	'大分類セレクトボックス・検索レイヤを利用
	Call csIncludeShokuzaiDaiBunruiSelectHeader_Param("idDaiBunruiSelector", apblnConst_DebugMode)
	Call csIncludeDaiBunruiSearchHeader_Param(False, apblnConst_DebugMode)
	
	'中分類セレクトボックス・検索レイヤを利用
	Call csIncludeShokuzaiChuBunruiSelectHeader_Param("idChuBunruiSelector", apblnConst_DebugMode)
	Call csIncludeChuBunruiSearchHeader_Param(False, apblnConst_DebugMode)
	
%>

<script type="text/javascript">
<!--


<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼'%>

var apKensakuParameter;
var apMeisaiParameter;
var apUpdateDateFrom;
var apUpdateDateTo;
var apSetteiTanni;

    $(function(){
        <%
        '---------------------------------------------------'
        ' パラメータ用変数初期化処理                        '
        ' （使い方はjs_common.jsを参照）                    '
        '---------------------------------------------------'
        %>
        <%'ParameterObj取得'%>
        apKensakuParameter = cfCreateParameterObj("frmKensaku");
        apKensakuParameter.addCookieDef("lngDisplayCount");
        apMeisaiParameter = cfCreateParameterObj();
        <%'DateObj取得'%>
        apUpdateDateFrom = cfCreateDateObj("dateUpdateDateFrom", "更新日付(From)");
        apUpdateDateFrom.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
        apUpdateDateFrom.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
        apUpdateDateTo = cfCreateDateObj("dateUpdateDateTo", "更新日付(To)");
        apUpdateDateTo.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
        apUpdateDateTo.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
    //ログオンユーザによって設定単位を設定する
    if($("input[name=hidSessionCheck_wkComType]").val() == "<%=CON_TENPO%>"){
        apSetteiTanni = "<% = P_CON_RDO_SETTEITANNI_TENPO %>";
    } else {
        apSetteiTanni = $("input[name=rdoSetteiTanni]:checked").val()
    }

	<%'ParameterObj取得 '%>
	apKensakuParameter = cfCreateParameterObj("frmKensaku");
	apKensakuParameter.addCookieDef("intDisplayCount");
	apKensakuParameter.addCookieDef("rdoTeiryoNyuryokuTanni");
	apKensakuParameter.addCookieDef("rdoToriatukaiShokuzai");
	apKensakuParameter.addCookieDef("rdoSettei");
	if($("#idHacchuShienFukugouSetteiKubun").val() == 1 && $("input[name=rdoSetteiTanni]:checked").val() == "<% = P_CON_RDO_SETTEITANNI_TENPO %>"){
	    apKensakuParameter.addCookieDef("rdoGyotaiSettei");
	}
	apMeisaiParameter = cfCreateParameterObj();
	

	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$(document).on("click", "img.img_button", function() {
		
		<%'全画像ボタンをdisabled化 '%>
		$(".img_button").prop("disabled", true);
		
		<%'name属性からどの画像ボタンが押下されたかを判断 '%>
		var xName = $(this).attr("name");
		switch (xName) {
			case "imgCmdSearch":	<%'『検索実行』（コマンド） '%>
			
				<%'一番上にスクロールさせる '%>
				$(window).scrollTop(0);
				
				<%'入力検索条件を検証する '%>
				if (!afValidateInput()) {
					break;
				}
				
				<%'クッキー値保存 '%>
				apKensakuParameter.saveCookie();
				<%'検索実行 '%>
				asMeisaiSearch(true);
				break;
		    case "imgDownload":	<%'『ダウンロード』（コマンド） '%>
			
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
		        <%'入力検索条件を検証する '%>
                if (!afValidateInput()) {
                    break;
                }
            
		        <%'クッキー値保存 '%>
                apKensakuParameter.saveCookie();
            
		        <%'ダウンロード準備'%>
                asPrepareDownload();
		        break;

			case "imgCmdSupport":	<%'『マスタ作成支援』（コマンド） '%>
			    <%'処理モードをセット '%>
			    $("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_SUPPORT%>" );
			    frmReload.submit();			    
				break;
			
			case "imgCmdPatternName":	<%'『パターン名称設定』（コマンド） '%>
			    <%'処理モードをセット '%>
			    $("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_PATTERN_NAME %>" );
			    frmReload.submit();			    
				break;
				
			case "imgCmdUpdate":	<%'『更新』（コマンド） '%>
				<%'一番上にスクロールさせる '%>
				$(window).scrollTop(0);
				
				<%'入力値を検証する '%>
				if (!afValidateInput_MeisaiSearch()) {
					break;
				}

				if (!confirm(MSG_COMF003)) {
					break;
				}
				
				<%'明細更新実行 '%>
				asUpdate_Meisai(<%=P_CON_UPDATE_PHASE_UPDATE%>);
				break;
			case "imgUpdateDateFrom_Calender":	<%' 『更新日付(From)』（カレンダー） '%>
				apUpdateDateFrom.showCalendar();
				break;
			case "imgUpdateDateTo_Calender":	<%' 『更新日付(To)』（カレンダー） '%>
				apUpdateDateTo.showCalendar();
				break;
			case "imgReset":	<%' 『入力リセット』（ボタン） '%>
				if (confirm(MSG_COMF016)) {
					asInitialize(true);
				}
				break;
		    case "imgCmdUpload": <%' 『アップロード』（コマンド）'%>
                <%'一番上にスクロールさせる '%>
                $(window).scrollTop(0);
            
		        <%'アップロードレイヤ表示'%>
                asOpenPopupUploadLayer();
		        break;
			
		    case "imgCmdUploadHistory": <%' 『アップロード履歴』（コマンド）'%>
		        <%'一番上にスクロールさせる '%>
                $(window).scrollTop(0);
            
		        <%'アップロード履歴レイヤ表示'%>
                asOpenPopupUploadHistoryLayer();
		        break;

		}
		
		<%'全画像ボタンのDisabled解除 '%>
		$(".img_button").prop("disabled", false);
		
	});
	
	<%'コード・指定方法 '%>
	$("input[name=intShiteiMethod]").click(asChangeCodeShiteiMethod);
	
	<%'表示初期化処理 '%>
	asInitialize(false);

    //発注支援方式変更時
    $(document).on('change', '.clsShienKubun', function() {
        var xId = $(this).attr('id');
        var xIdx = xId.substring(xId.lastIndexOf('_') + 1);
        
        asjOnChangeHatchuShienHoshiki(xIdx);
    });

    switch (<%=apintDefault_ShoriMode%>) {
    case <%=P_CON_SHORI_MODE_FUKUSHA_COMPLETE%>:
        asToggleDivKensaku(false);
        afShowMessage("<%= MSG_INF022 %>");
         break;
    case <%=P_CON_SHORI_MODE_JISSEKI_COMPLETE%>:
         asToggleDivKensaku(false);
        afShowMessage("<%= MSG_INF003 %>");
         break;
    default:
    }
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲'%>


<%'
'************************************************************************
'*  JS関数名    : asInitialize
'*  機能概要    : 表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'*              : Rev 18.4.17 No.18_011  棚卸数の原価への反映と食材管理マスタの改修(s-833)  by 矢俣
'*              : Rev 19.6.10 No.19_007  イートアンド新受発注対応_発注支援（s-898）by 白水
'************************************************************************
%>
function asInitialize(vResetFlg) {
	if (vResetFlg) {
		<%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
		frmKensaku.reset();
		rdoSetteiTanniChange("<% = P_CON_RDO_SETTEITANNI_TENPO %>","rdoSetteiTanni");
		selHacchuShienKbnChange("<% = P_CON_SEL_HACCHU_SHIEN_HACCHUTEN %>");
	}
	<%'クッキー値の適用 '%>
	$("#intDisplayCount").val(csLoadCookie("intDisplayCount", <% = apintDisplayCount %>));
	$("input[name=rdoTeiryoNyuryokuTanni]").val([csLoadCookie("rdoTeiryoNyuryokuTanni", 1)]);
	$("input[name=rdoToriatukaiShokuzai]").val([csLoadCookie("rdoToriatukaiShokuzai", "<% = P_CON_RDO_TORIATUKAI_SHOKUZAI_TORIATUKAICHU %>")]);
	$("input[name=rdoSettei]").val([csLoadCookie("rdoSettei", "<% = P_CON_RDO_SETTEI_SETTEIZUMI %>")]);
	if($("#idHacchuShienFukugouSetteiKubun").val() == 1 && $("input[name=rdoSetteiTanni]:checked").val() == "<% = P_CON_RDO_SETTEITANNI_TENPO %>"){
	    $("input[name=rdoGyotaiSettei]").val([csLoadCookie("rdoGyotaiSettei", "<% = P_CON_RDO_SETTEI_SETTEIZUMI %>")]);
	}
	<%'表示制御 '%>
	asChangeCodeShiteiMethod();
	asToggleDivKensaku(true);
	if (!vResetFlg) {
		<%'コマンドボタンの表示制御 '%>
		$("img[name=imgCmdSearch]").show();
		$("img[name=imgCmdSupport]").show();
		$("img[name=imgCmdUploadHistory]").show();
		$("img[name=imgCmdUpload]").show();
		$("img[name=imgDownload]").show();

		<%'コマンド部の横幅調整 '%>
		csSetCommandWidth();
	}
}


<%
'************************************************************************
'*  JS関数名    : afValidateInput
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    :Rev 15.1.6 新規作成  by 藤本
'************************************************************************
%>
function afValidateInput(){
	
	//G_CON_SHITEI_METHOD_VALUE					= 1		'値指定
	//G_CON_SHITEI_METHOD_RANGE					= 4		'範囲指定
	//G_CON_SHITEI_METHOD_MULTIPLE				= 2		'複数指定
	//G_CON_SHITEI_METHOD_PREFIX_SEARCH 		= 3		'前方一致
	
	<%'コード：コードチェック・半角文字数チェック(8)・大小比較チェック '%>
	var $xObj;
	var $xObj2;
	var xMethod = $("#frmKensaku input[name=intShiteiMethod]:checked").val();
	switch(xMethod) {
	case "<% = G_CON_SHITEI_METHOD_RANGE %>":
	case "<% = G_CON_SHITEI_METHOD_VALUE %>":
    case "<% = G_CON_SHITEI_METHOD_PREFIX_SEARCH %>":
		$xObj = $("#strCodeFrom");
		$xObj2 = $("#strCodeTo");
		if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj,"",true)) {
			return false;
		}
		if (xMethod == "<% = G_CON_SHITEI_METHOD_RANGE %>") {
			if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj2,"",true)) {
				return false;
			}
			if ($xObj.val() != "" && $xObj2.val() != "") {
				if ($xObj.val() > $xObj2.val()) {
					alert("コードの範囲指定が誤っています");
					$xObj.focus();
					return false;
				}
			}
		} else {
			$xObj2.val("");
		}
		break;
	case "<%=G_CON_SHITEI_METHOD_MULTIPLE%>":
	    $xObj = $("#strCode");
	    $xObj2 = $("#strCodeTemp");
	    cfValidateSQL_jQueryObj($xObj);
	    cfConvertToHankaku_jQueryObj($xObj);
	    <%'空白削除・配列に分解'%>
	    var xArray = $xObj.val().replace(/ |　/g, "").split(/\r\n|\r|\n/);
	    xArray = _.filter(xArray, function(str) {return (str != "")});
	    $xObj.val(xArray.join("\n"));
	    for (var xIdx in xArray) {
	        var xTempValue = xArray[xIdx].trim();
	        if (xTempValue != "") {
	            $xObj2.val(xTempValue);
	            if (!cfValidateHankakuLength_jQueryObj($xObj2, 13)) {
	                $xObj.focus();
	                return false;
	            }
	        } else {
	            xArray.splice(xIdx, 1);
	        }
	    }
	    if (xArray.length > <%=P_CON_MAX_CODE_MULTIPLE%>) {
	        alert("<%=P_CON_MAX_CODE_MULTIPLE%>件まで指定可能です");
	        $xObj.focus();
	        return false;
	    }
	    $xObj.val(xArray.join("\n"));
	    break;
	}
	<%'名称：禁則チェック・全角文字数チェック(50) '%>
	$xObj = $("#strShokuzaiMeisho");
	cfValidateSQL_jQueryObj($xObj);
	if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
		return false;
	}

	return true;
}


<%'
'************************************************************************
'*  JS関数名    : asChangeKensakuDisplay
'*  機能概要    : 検索条件入力部の表示切替
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
%>
function asChangeKensakuDisplay() {
	asToggleDivKensaku($("#divKensaku").css("display") !== "block");
}
<%'
'************************************************************************
'*  JS関数名    : asToggleDivKensaku
'*  機能概要    : 検索条件入力部の表示設定
'*  引数        : vFlg：true:表示する、false:非表示にする
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
%>
function asToggleDivKensaku(vFlg) {
	$("#divKensaku").toggle(vFlg);
	<%'画像を変更 '%>
	if (vFlg) {
		$("#idSearchLayer").attr("title","検索条件を閉じる")
						   .attr("alt","検索条件を閉じる")
						   .attr("src","<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>");
						   
	} else {
		$("#idSearchLayer").attr("title","検索条件を開く")
						   .attr("alt","検索条件を開く")
						   .attr("src","<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA%>");
	}
}
<%'
'************************************************************************
'*  JS関数名    : asChangeCodeShiteiMethod
'*  機能概要    : コード・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
%>
function asChangeCodeShiteiMethod() {
	var xPrototypeCodeShiteiMethod = $("input[name=intShiteiMethod]:checked").val();
	switch (xPrototypeCodeShiteiMethod) {
	case "<%=G_CON_SHITEI_METHOD_VALUE%>":
    case "<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>":
		//値指定
		$("#strCodeFrom").prop("disabled", false).removeClass("txtDisabled");
		$("#strCodeTo").prop("disabled", true).addClass("txtDisabled");
		$("#strCode").prop("disabled", true).addClass("txtDisabled");
        $("#strCodeFromText").show();
        $("#strCodeFromTextArea").hide();
		break;
    case "<%=G_CON_SHITEI_METHOD_MULTIPLE%>":
        //複数指定
        $("#strCodeFrom").prop("disabled", true).addClass("txtDisabled");
        $("#strCodeTo").prop("disabled", true).addClass("txtDisabled");
        $("#strCode").prop("disabled", false).removeClass("txtDisabled");
        $("#strCodeFromText").hide();
        $("#strCodeFromTextArea").show();
        break;
	case "<%=G_CON_SHITEI_METHOD_RANGE%>":
		//範囲指定
		$("#strCodeFrom").prop("disabled", false).removeClass("txtDisabled");
		$("#strCodeTo").prop("disabled", false).removeClass("txtDisabled");
		$("#strCode").prop("disabled", true).addClass("txtDisabled");
        $("#strCodeFromText").show();
        $("#strCodeFromTextArea").hide();
		break;
	}
}

<%'
'************************************************************************
'*  JS関数名    : rdoSetteiTanniChange
'*  機能概要    : 設定単位変更時のイベント
'*  引数        : vObj : クリックしたオブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
'*              : Rev 18.4.17 No.18_011  棚卸数の原価への反映と食材管理マスタの改修(s-833)  by 矢俣
'*              : Rev 19.6.10 No.19_007  イートアンド新受発注対応_発注支援（s-898）by 白水
'************************************************************************
%>
function rdoSetteiTanniChange(vObjValue,vObjName){
	switch (vObjValue) {
	case "<% = P_CON_RDO_SETTEITANNI_GYOTAI %>":
		//業態単位選択時
		if( $("#selHacchuShienKbn").val() == <% = P_CON_SEL_HACCHU_SHIEN_SYUKAN %> ){
			//『週間必要数量発注方式のときに業態単位は選択できません。』
			alert("<% = MSG_TMFJ70_INF005 %>");
			$("input[name=" + vObjName + "]").val(['<% = P_CON_RDO_SETTEITANNI_TENPO %>']);
			break;
	    }
	    if( $("#selHacchuShienKbn").val() == <% = P_CON_COL_SHIEN_KUBUN_HITANNI %> ){
	        //『日単位の必要数量発注方式のときに業態単位は選択できません。』
            alert("<% = MSG_TMFJ70_INF008 %>");
	        $("input[name=" + vObjName + "]").val(['<% = P_CON_RDO_SETTEITANNI_TENPO %>']);
	        break;
        }

		$("#TenpoSelectDisp").hide();
		$("#GyotaiSelectDisp").show();

		$("#trHacchuBunruiSelector_Gyotai").show();
		$("#trHacchuBunruiSelector_Tenpo").hide();
		
		$("#trShiiresakiSelector").show();
		$("#trShiiresakiSelector_tenpo").hide();
		cfLoadSelect_idShiiresakiSelector();

		if( $("#idHacchuShienFukugouSetteiKubun").val() == 1 ){
		    $("#gyotaiSetteiDisp").hide();
		    $("#setteiName").text("設定");
        }
		break;
	case "<% = P_CON_RDO_SETTEITANNI_TENPO %>":
		//店舗単位選択時
		$("#TenpoSelectDisp").show();
		$("#GyotaiSelectDisp").hide();

		$("#trHacchuBunruiSelector_Gyotai").hide();
		$("#trHacchuBunruiSelector_Tenpo").show();
		
		$("#trShiiresakiSelector").hide();
		$("#trShiiresakiSelector_tenpo").show();
		cfLoadSelect_idShiiresakiSelector_tenpo();

		if( $("#idHacchuShienFukugouSetteiKubun").val() == 1 ){
		    $("#gyotaiSetteiDisp").show();
		    $("#setteiName").text("店舗設定");
		}
		break;
	}
}


<%'
'************************************************************************
'*  JS関数名    : asChangePrototypeCodeShiteiMethod
'*  機能概要    : コード・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 22.9.6 V2A9-352 新規作成  by 大隈
'************************************************************************
%>
        function asChangePrototypeCodeShiteiMethod() {
            var xPrototypeCodeShiteiMethod = $("#idPrototypeCodeShiteiMethod input[name=lngPrototypeCodeShiteiMethod]:checked").val();
            switch (xPrototypeCodeShiteiMethod) {
                case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
                case "<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>":
                    //値指定 or 前方一致
                    $("#strPrototypeCodeFrom").prop("disabled", false).removeClass("txtDisabled");
                    $("#strPrototypeCodeTo").prop("disabled", true).addClass("txtDisabled");
                    $("#strPrototypeCode").prop("disabled", true).addClass("txtDisabled");
                    $("#idPrototypeCodeTextArea").hide();
                    $("#idPrototypeCodeText").show();
                    break;
                case "<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>":
                    //複数指定
                    $("#strPrototypeCodeFrom").prop("disabled", true).addClass("txtDisabled");
                    $("#strPrototypeCodeTo").prop("disabled", true).addClass("txtDisabled");
                    $("#strPrototypeCode").prop("disabled", false).removeClass("txtDisabled");
                    $("#idPrototypeCodeText").hide();
                    $("#idPrototypeCodeTextArea").show();
                    break;
                case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
                    //範囲指定
                    $("#strPrototypeCodeFrom").prop("disabled", false).removeClass("txtDisabled");
                    $("#strPrototypeCodeTo").prop("disabled", false).removeClass("txtDisabled");
                    $("#strPrototypeCode").prop("disabled", true).addClass("txtDisabled");
                    $("#idPrototypeCodeTextArea").hide();
                    $("#idPrototypeCodeText").show();
                    break;
            }
        }
<%'
'************************************************************************
'*  JS関数名    : asPrepareDownload
'*  機能概要    : ダウンロード準備(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 22.9.5 V2A9-352 新規作成  by 大隈
'************************************************************************
        %>
        function asPrepareDownload() {
            <%' 明細Divを非表示 '%>
            $("#divMeisai").hide();
            <%' ajaxWait画像を表示 '%>
            afAjaxWaitShow()
            <%'パラメータ取得 '%>
            var xDataMap = apKensakuParameter.getDataMap();
            asDebugShowMap(xDataMap, "asPrepareDownload")
            <%' 明細Divをクリア '%>
            $("#divMeisai").html("");
            <%' Ajax実行 '%>
            csAspitLoad({
                selector   : "#divMeisai"
                ,name       : "asPrepareDownload"
                ,url        : "../tmfj70/download_ajax_search.asp"
                ,data       : xDataMap
                ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
                    switch ($("#hidPrepareDownloadResult").val() - 0) {
                        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                            <%'明細Divを表示 '%>
                            $("#divMeisai").show();
                            frmDownloadData.submit();
                            break;
                        case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
                            <%' データ無し '%>
                            asShowMessage("<% Response.Write MSG_INF007 %>");
                            break;
                        case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
                            <%' エラー（リトライ可能） '%>
                            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>");
                            break;
                        default:
                            <%' エラー '%>
                            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
                            break;
                    }
                }
                ,error      : function (responseText, textStatus, jqXHR) { // Ajaxエラー時処理
                    <%' ajaxエラー '%>
                    asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
                    <%If agblnDebugMode Then%>
                    <%'エラー内容を明細部に表示 '%>
                    $("#divMeisai").html(responseText);
                    $("#divMeisai").show();
                    <%End If%>
                    }
                ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
                    <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
                    asToggleDivKensaku(false);
                    afAjaxWaitHide();
                }
            });
        }
<%'
'************************************************************************
'*  JS関数名    : asOpenPopupUploadLayer
'*  機能概要    : アップロードレイヤ表示(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 22.9.6 V2A9-352 新規作成  by 大隈
'************************************************************************
%>
        function asOpenPopupUploadLayer() {
            <%'レイヤを非表示化'%>
            $("#divUploadLayer").hide();
            $("#divUploadHistoryLayer").hide();
            <%' 明細Divをクリア '%>
            $("#divMeisai").html("");
            <%' フォームの設定 '%>
            document.uploadFrame.location = "kensakuIFrame.asp?strLogName=<% cwStr(apstrLogName) %>";
            <%' レイヤーを表示 '%>
            afShowLayer("divUploadLayer");
        }

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupUploadHistoryLayer
'*  機能概要    : アップロード履歴レイヤ表示(ajax)
'*  引数        : vstrShoriId : 処理ID
'*  備考        : 無し
'*  更新履歴    : Rev 22.9.6 V2A9-352 新規作成  by 大隈
'************************************************************************
        %>
        function asOpenPopupUploadHistoryLayer(vstrShoriId) {
            var xstrShoriId = vstrShoriId ? vstrShoriId : "0";
            <%'レイヤを非表示化'%>
            $("#divUploadLayer").hide();
            $("#divUploadHistoryLayer").hide();
            <%' ajaxWait画像を表示 '%>
            afAjaxWaitShow()
            <%'パラメータ取得 '%>
            var xDataMap = {
                strLogName : "<% cwStr(apstrLogName) %>"
                ,strShoriId : vstrShoriId
            }
            <%' 明細Divをクリア '%>
            $("#divMeisai").html("");
            <%' Ajax実行 '%>
            csAspitLoad({
                selector   : "#idUploadHistoryLayerMeisai"
                ,name       : "asOpenPopupUploadHistoryLayer"
                ,url        : "../tmfj70/kensakuLoad_uploadHistoryLayer.asp"
                ,data       : xDataMap
                ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
                    <%' レイヤーを表示 '%>
                    afShowLayer("divUploadHistoryLayer");
                    var xReloadShoriId = $("#hidUploadHistoryLayer_ReloadShoriId").val();
                    if (xReloadShoriId != "0") {
                        <%' 5秒後にリロード '%>
                        setTimeout(function(){asOpenPopupUploadHistoryLayer(xReloadShoriId);}, 5000);
                    }
                }
                ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
                    <%' ajaxエラー '%>
                    afShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
                    <%If agblnDebugMode Then%>
                    <%'エラー内容を明細部に表示 '%>
                    $("#divMeisai").html(responseText);
                    $("#divMeisai").show();
                    <%End If%>
                    }
                ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
                    <%' ajaxWait画面非表示化 '%>
                    afAjaxWaitHide();
                }
            });

        }

<%'
'************************************************************************
'*  JS関数名    : selHacchuShienKbnChange
'*  機能概要    : 発注支援区分セレクト変更時のイベント
'*  引数        : vObj : 発注支援区分セレクトのオブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
'*              : Rev 18.4.17 No.18_011  棚卸数の原価への反映と食材管理マスタの改修(s-833)  by 矢俣
'************************************************************************
%>
function selHacchuShienKbnChange(vObjValue){
	switch (vObjValue) {
	case "<% = P_CON_SEL_HACCHU_SHIEN_HACCHUTEN %>":
		//発注点発注方式 選択時
	    $("#trHacchuSuryouPattern").show();
	    $("#trTeiryoNyuryokuTanni").hide();
		break;
	case "<% = P_CON_SEL_HACCHU_SHIEN_SYUKAN %>":
		//週間必要数量発注方式 選択時
	    $("#trHacchuSuryouPattern").hide();
	    $("#trTeiryoNyuryokuTanni").hide();
		
		if( $("input[name=rdoSetteiTanni]:checked").val() == <% = P_CON_RDO_SETTEITANNI_GYOTAI %> ){
			//『週間必要数量発注方式のときに業態単位は選択できません。』
			alert("<% = MSG_TMFJ70_INF005 %>");
			$("input[name=rdoSetteiTanni]").val(['<% = P_CON_RDO_SETTEITANNI_TENPO %>']);
			rdoSetteiTanniChange('<% = P_CON_RDO_SETTEITANNI_TENPO %>','rdoSetteiTanni');
		}
	    break;
	case "<% = P_CON_COL_SHIEN_KUBUN_HITANNI %>":
        //日単位の必要数量発注方式 選択時
        $("#trHacchuSuryouPattern").hide();
        $("#trTeiryoNyuryokuTanni").show();
     		
        if( $("input[name=rdoSetteiTanni]:checked").val() == <% = P_CON_RDO_SETTEITANNI_GYOTAI %> ){
            //『日単位の必要数量発注方式のときに業態単位は選択できません。』
            alert("<% = MSG_TMFJ70_INF008 %>");
        $("input[name=rdoSetteiTanni]").val(['<% = P_CON_RDO_SETTEITANNI_TENPO %>']);
        rdoSetteiTanniChange('<% = P_CON_RDO_SETTEITANNI_TENPO %>','rdoSetteiTanni');
        }
        break;
	}
}
	


<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'*              : Rev 18.4.17 No.18_011  棚卸数の原価への反映と食材管理マスタの改修(s-833)  by 矢俣
'*              : Rev 19.6.10 No.19_007  イートアンド新受発注対応_発注支援（s-898）by 白水
'************************************************************************
%>
function asMeisaiSearch(vIsSearch) {

	<%' 明細Div・コマンドボタンを非表示 '%>
	$("#divMeisai").hide();
	$("img[name=imgCmdUpdate]").hide();
	
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()

	<%' 検索条件表示用 '%>
    $("#idTenpoMeisho").val($("#idTenpoSelector option:selected").text());
    $("#idGyotaiMeisho").val($("#idGyotaiSelector option:selected").text());
    if( $("input[name=rdoSetteiTanni]:checked").val() - 0 == <% = P_CON_RDO_SETTEITANNI_GYOTAI %> ){
    	$("#idHattyuBunruiMeisho").val($("#idHacchuBunruiSelector_Gyotai option:selected").text());
    	$("#idShiiresakiMeisho").val($("#idShiiresakiSelector option:selected").text());
    }else{
    	$("#idShiiresakiMeisho").val($("#idShiiresakiSelector_tenpo option:selected").text());
        $("#idHattyuBunruiMeisho").val($("#idHacchuBunruiSelector_Tenpo option:selected").text());
    }
    $("#idDaiBunruiMeisho").val($("#idDaiBunruiSelector option:selected").text());
    $("#idChuBunruiMeisho").val($("#idChuBunruiSelector option:selected").text());
    if( $("#selHacchuSuryouPattern option:selected").text() != undefined ){
        $("#idHacchutenSuryouPattern").val($("#selHacchuSuryouPattern option:selected").text());
    }
    $("#idToriatukaiShokuzaiMeisho").val($("input[name=rdoToriatukaiShokuzai]:checked").next().text());

	<%'パラメータ取得 '%>
	var xDataMap = apKensakuParameter.getDataMap();
	asDebugShowMap(xDataMap, "asMeisaiSearch")
	for (name in xDataMap) {
	    $("#idCsvDownload_"+name).val(xDataMap[name]);
	}
	    <%' 明細Divをクリア '%>
        $("#divMeisai").html("");
	    xDataMap.idParameter = '1';
	    <%' Ajax実行 '%>
        $.ajaxSetup({timeout:<%= cfIIf(aplngLogonKigyoCd = 73440271, 600000, P_CON_AJAX_TIMEOUT)%>, type:"POST"});
	$("#divMeisai").load
            (  "../tmfj70/meisai_ajax_search.asp"
              , xDataMap
              , function(text, status) {asMeisaiSearch_CallBack(text, status);}
            );
	
	}
    
function asMeisaiSearch_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	
	<%' 処理結果確認 '%>
	if (status === "success") {
		switch ($("#hidMeisaiSearchResult").val() - 0) {
		case <% = G_CON_RESULT_CODE_SUCCESSFUL %>:
			<%'明細Div・コマンドボタンを表示 '%>
			$("#divMeisai").show();
			$("img[name=imgCmdUpdate]").show();
			
			<%'明細ParameterObjの初期化 '%>
			asConsoleLog("明細ParameterObjの初期化");
			apMeisaiParameter.initialize();
			apMeisaiParameter.addFormDefById("intCurrentPage");
			apMeisaiParameter.addFormDefById("intMeisaiDisplayCount");
			apMeisaiParameter.addFormDefById("strWorkCreateDate");
			apMeisaiParameter.addFormDefById("lngRecordCnt");
			apMeisaiParameter.addFormDefById("hidCurrentPage");
			apMeisaiParameter.addFormDefById("hidMaxPage");
			apMeisaiParameter.addFormDefById("strSourceId");
			apMeisaiParameter.addFormDefById("idTenpoSelector");
			apMeisaiParameter.addFormDefById("idTenpoGyotaiCd");

			apMeisaiParameter.addFormDefById("idTenpoMeisho");
			apMeisaiParameter.addFormDefById("idGyotaiMeisho");
			apMeisaiParameter.addFormDefById("hidSetteiTanni");
			apMeisaiParameter.addFormDefById("idShiiresakiMeisho");
			apMeisaiParameter.addFormDefById("idHattyuBunruiMeisho");
			apMeisaiParameter.addFormDefById("idDaiBunruiMeisho");
			apMeisaiParameter.addFormDefById("idToriatukaiShokuzaiMeisho");
			apMeisaiParameter.addFormDefById("idChuBunruiMeisho");
			
			apMeisaiParameter.addFormDefById("idHacchutenSuryouPattern");
			
			apMeisaiParameter.addFormDefById("intShiteiMethod");
			apMeisaiParameter.addFormDefById("hidCodeFrom");
			apMeisaiParameter.addFormDefById("hidCodeTo");
			apMeisaiParameter.addFormDefById("strShokuzaiMeisho");

			apMeisaiParameter.addFormDefById("idTenpoCd");
			apMeisaiParameter.addFormDefById("idGyotaiCd");
			if( $("#hidHacchuShienKbn").val() == <% = P_CON_SEL_HACCHU_SHIEN_SYUKAN %> || $("#hidHacchuShienKbn").val() == <% = P_CON_SEL_HACCHU_SHIEN_HITANNI %> ){	
				apMeisaiParameter.addFormDefById("idKijunUriageKingaku");  //週間/日単位必要 限定要素
				apMeisaiParameter.addFormDefById("intShienKubun_Ikkatu");
			}else{
				if( $("#hidHacchuSuryouPattern").val() == "<% = P_CON_HACCHUTEN_SURYOU_PATTERN_ALL %>" ){
					apMeisaiParameter.addFormDefById("intShienKubun_Ikkatu");
				}
			}

			apMeisaiParameter.addFormDefById("idKijunNissu");
			
			apMeisaiParameter.addFormDefById("hidHacchuSuryouPattern");
			apMeisaiParameter.addFormDefById("hidHacchuShienKbn");
			apMeisaiParameter.addFormDefById("hidTeiryoNyuryokuTanni");
			apMeisaiParameter.addFormDefById("idHacchuShienFukugouSetteiKubun");
			

			var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
			
			for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
			    apMeisaiParameter.addFormDefById("hidMeisaiHenkoFlg_" + xIdx);
			    apMeisaiParameter.addFormDefById("hidGyotaiDataHenkoFlg_" + xIdx);
			    apMeisaiParameter.addFormDefById("strShokuzaiCode_" + xIdx);
				apMeisaiParameter.addFormDefById("hidPatternCd_" + xIdx);
				if( $("#hidHacchuShienKbn").val() == <%= P_CON_COL_SHIEN_KUBUN_HITANNI %> && $("input[name=rdoTeiryoNyuryokuTanni]:checked").val() == <% = P_CON_RDO_HACCHUTANNI_NYURYOKU  %> ){	
				    apMeisaiParameter.addFormDefById("txtTeiryoHacchu_" + xIdx);
				    apMeisaiParameter.addFormDefById("hidTeiryosu_TankaTanni_" + xIdx);
                }else{
				    apMeisaiParameter.addFormDefById("txtTeiryo_" + xIdx);
				    apMeisaiParameter.addFormDefById("hidTeiryosu_HacchuTanni_" + xIdx);
				}
                apMeisaiParameter.addFormDefById("intShienKubun_" + xIdx);
				if( $("#hidHacchuShienKbn").val() == <% = P_CON_SEL_HACCHU_SHIEN_HACCHUTEN %> ){
					apMeisaiParameter.addFormDefById("txtHacchuTen_" + xIdx);
					apMeisaiParameter.addFormDefById("txtTekiseiZaikoSu_" + xIdx);
				}
			}
			
			asConsoleLog("明細ParameterObjの初期化完了");
			break;
		case <% = G_CON_RESULT_CODE_NO_DATA %>:
			<%' データ無し '%>
			afShowMessage("<%= MSG_INF007 %>");
			break;
		case <% = P_CON_RESULT_CODE_NO_PATTERN %>:
			<%'発注点選択時のパターンデータなし '%>
			afShowMessage("<%= MSG_TMFJ70_INF002 %>");
			break;
		default:
			<%' エラー '%>
			afShowMessage("<%= MSG_ERR001 %>");
			break;
		}
	} else {
		<%' ajaxエラー '%>
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 '%>
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		
		if (window.console) {
			window.console.log(text);
		}
		
	}
	<%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
	asToggleDivKensaku(false);
	afAjaxWaitHide();
}
<%
'************************************************************************
'*  JS関数名    : afValidateInput_MeisaiSearch
'*  機能概要    : 入力項目を検証する(明細表示部)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'*              : Rev 18.4.17 No.18_011  棚卸数の原価への反映と食材管理マスタの改修(s-833)  by 矢俣
'*              : Rev 19.6.10 No.19_007  イートアンド新受発注対応_発注支援（s-898）by 白水
'************************************************************************
%>
function afValidateInput_MeisaiSearch() {
	var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
	var $xObj;

	if( $("#hidHacchuShienKbn").val() == <% = P_CON_SEL_HACCHU_SHIEN_SYUKAN %> || $("#hidHacchuShienKbn").val() == <% = P_CON_COL_SHIEN_KUBUN_HITANNI %>){	//週間/日単位発注
	    $xObj = $("#idKijunUriageKingaku");
	    //必須チェック
		if (!cfValidateIsBlank_jQueryObj($xObj,'基準売上金額')) {
	        return false;
		}
	    //全角文字から半角文字へ変換
	    if (!cfConvertToHankaku_jQueryObj($xObj,0)) {
	        return false;
	    }
		if (!cfValidateMinus_jQueryObj($xObj)) {
	        return false;
		}
		if (!cfValidateIsNumeric2_jQueryObj($xObj, 8, 0)) {
	        return false;
		}
	}
	
    for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {

        var validatecheckFlg = 1;
        if($("#hidMeisaiHenkoFlg_" + xIdx).val() == 0 && $("#hidGyotaiDataHenkoFlg_" + xIdx).val() == 1){
            validatecheckFlg = 0;
        }

        if(validatecheckFlg == 1){  
            switch ($("#intShienKubun_" + xIdx).val()) {
                case "<% = P_CON_SHIEN_KUBUN_RENDO %>":   //定量(売上連動)
                case "<% = P_CON_SHIEN_KUBUN_KOTEI %>":   //定量(固定)
                    <%'定量数：数値チェック(6,0) '%>
                    if( !asValidateTextBoxNumericChk("txtTeiryo",xIdx,"定量数",6,0) ){
                        return false;
                    }
                    break;
                case "<% = P_CON_SHIEN_KUBUN_TEKISEI_HACCHUTEN %>":
                    <%'発注点：数値チェック(6,1) '%>
                    if( !asValidateTextBoxNumericChk("txtHacchuTen",xIdx,"発注点",6,1) ){
                        return false;
                    }
                    <%'適正在庫数：数値チェック(6,0) '%>
                    if( !asValidateTextBoxNumericChk("txtTekiseiZaikoSu",xIdx,"適正在庫数",6,0) ){
                        return false;
                    }
                    <%'発注点・適正在庫数：大小チェック '%>
                    if( $("#txtHacchuTen_" + xIdx).val() - 0 != 0 || $("#txtTekiseiZaikoSu_" + xIdx).val() - 0 != 0 ){
                        if( $("#txtHacchuTen_" + xIdx).val() - 0 >= $("#txtTekiseiZaikoSu_" + xIdx).val() - 0 ){
                            alert("<% = MSG_TMFJ70_INF006 %>");
                            $("#txtHacchuTen_" + xIdx).focus();
                            return false;
                        }
                    }
                    break;
                case "<% = P_CON_SHIEN_KUBUN_TEIRYO_HACCHUTEN %>":   //定量(発注点)
                    <%'発注点：数値チェック(6,1) '%>
                    if( !asValidateTextBoxNumericChk("txtHacchuTen",xIdx,"発注点",6,1) ){
                        return false;
                    }
                    <%'定量数：数値チェック(6,0) '%>
                    if( !asValidateTextBoxNumericChk("txtTeiryo",xIdx,"定量数",6,0) ){
                        return false;
                    }
                    break;
                case "<% = P_CON_SHIEN_KUBUN_TEKISEI_HACCHUTEN_NASHI %>":   //適正(発注点無し)
                    <%'適正在庫数：数値チェック(6,0) '%>
                    if( !asValidateTextBoxNumericChk("txtTekiseiZaikoSu",xIdx,"適正在庫数",6,0) ){
                        return false;
                    }
                    break;
                case "<% = P_CON_SHIEN_KUBUN_YOSOKU_RENDO %>":   //定量(売上予測連動)
                    if($("input[name=rdoTeiryoNyuryokuTanni]:checked").val() == <% = P_CON_RDO_TANKATANNI_NYURYOKU %>){
                        <%'定量数(単価単位)：数値チェック(8,3) '%>
                        if( !asValidateTextBoxNumericChk("txtTeiryo",xIdx,"定量数(単価単位)",8,3) ){
                            return false;
                        }
                        <%'定量数(発注単位)：数値チェック(6,3) '%>
                        if( !asValidateTextBoxNumericChk("hidTeiryosu_HacchuTanni",xIdx,"定量数(発注単位)",6,3) ){
                            csFocus($("#txtTeiryo_" + xIdx))
                            return false;
                        }
                    }else{
                        <%'定量数(単価単位)：数値チェック(8,3) '%>
                        if( !asValidateTextBoxNumericChk("txtTeiryoHacchu",xIdx,"定量数(発注単位)",6,3) ){
                            return false;
                        }
                        <%'定量数(発注単位)：数値チェック(6,3) '%>
                        if( !asValidateTextBoxNumericChk("hidTeiryosu_TankaTanni",xIdx,"定量数(単価単位)",8,3) ){
                            csFocus($("#txtTeiryoHacchu" + xIdx))
                            return false;
                        }
                    }
                    break;
                default:
            }
        }
	}
	return true;
}

<%'
'************************************************************************
'*  JS関数名    : asValidateTextBoxNumericChk
'*  機能概要    : 入力項目を検証する(明細表示部)(各数値テキストボックス入力チェック)
'*  引数        : vId : テキストボックスのid(インデックス,アンダーバー含まない)
'*              : vIdx: インデックス
'*              : vKoumokumei : 項目名
'*              : seisuketa : 整数桁
'*              : shosuketa : 小数桁
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
'*              : Rev 18.4.17 No.18_011  棚卸数の原価への反映と食材管理マスタの改修(s-833)  by 矢俣
'************************************************************************
%>
function asValidateTextBoxNumericChk(vId,vIdx,vKoumokumei,seisuketa,shosuketa) {
    $xObj = $("#" + vId + "_" + vIdx);
    if (!cfValidateIsBlank_jQueryObj($xObj,vKoumokumei)) {
        return false;
    }
    //全角文字から半角文字へ変換
    if (!cfConvertToHankaku_jQueryObj($xObj,0)) {
        return false;
    }		        
    if (!cfValidateMinus_jQueryObj($xObj)) {
        return false;
    }
    if (!cfValidateIsNumeric2_jQueryObj($xObj, seisuketa, shosuketa ,vKoumokumei)) {
        return false;
    }
    return true;
}

<%'
'************************************************************************
'*  JS関数名    : asReDisplay_MeisaiSearch
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
%>
function asReDisplay_MeisaiSearch(vObj) {

	if (vObj != undefined) {
		$("#strSourceId").val(vObj.id);
		
		if( vObj.id != "imgIkkatsu_Settei" ){
			<%'入力値を検証する '%>
			if (!afValidateInput_MeisaiSearch()) {
		        if (vObj.tagName.toLowerCase() == "select") {
		            vObj.value = vObj.prevValue;
		        }
				return;
			}
		}
		switch (vObj.id) {
		case "imgPagePrev2_MeisaiSearch":	<%'先頭ページに戻る'%>
			$("#hidCurrentPage").val(1);
			break;
		case "imgPagePrev_MeisaiSearch":	<%'前ページに戻る'%>
			$("#hidCurrentPage").val($("#intCurrentPage").val() - 1);
			break;
		case "intCurrentPage":				<%'指定ページへ移動'%>
			$("#hidCurrentPage").val($("#intCurrentPage").val());
			break;
		case "imgPageNext_MeisaiSearch":	<%'次ページに進む'%>
			$("#hidCurrentPage").val($("#intCurrentPage").val() - 0 + 1);
			break;
		case "imgPageNext2_MeisaiSearch":	<%'最終ページに進む'%>
			$("#hidCurrentPage").val($("#hidMaxPage").val());
			break;
		case "intMeisaiDisplayCount":		<%'表示件数変更'%>
			$("#hidCurrentPage").val(1);
			break;
		case "imgIkkatsu_Settei":			<%'一括設定ボタン'%>
			if( $("#intShienKubun_Ikkatu").val() == "9" ){
				alert("<% = MSG_TMFJ70_INF004 %>");
				return false;
			}
			$("#hidCurrentPage").val($("#intCurrentPage").val());
			break;
		}
	}
	<%' 明細Div・コマンドボタンを非表示 '%>
	$("#divMeisai").hide();
	$("img[name=imgCmdUpdate]").hide();
	
	<%' ajaxWait画像を表示 '%>
	asConsoleLog("ajaxWait画像を表示");
	afAjaxWaitShow()
	
	<%' パラメータ取得 '%>
	<%'apMeisaiParameterの初期化(パラメータ項目探索)は、asMeisaiSearch_CallBack内で実施。'%>
	asConsoleLog("パラメータ取得");
	
	var xDataMap = apMeisaiParameter.getDataMap();
	xDataMap["intDisplayCount"] = xDataMap["intMeisaiDisplayCount"];
	xDataMap["intCurrentPage"] = xDataMap["hidCurrentPage"];
    xDataMap.KijunUriageKingaku = $("#idKijunUriageKingaku").val();
    xDataMap.KijunNissu = $("#idKijunNissu").val();
	asConsoleLog("パラメータ取得完了");
	
	asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
	<%' 明細Divをクリア '%>
	asConsoleLog("明細Divをクリア");
	$("#divMeisai").html("");
	
	<%' Ajax実行 '%>
	asConsoleLog("Ajax実行");
	$.ajaxSetup({timeout:<%= cfIIf(aplngLogonKigyoCd = 73440271, 600000, P_CON_AJAX_TIMEOUT)%>, type:"POST"});
	$("#divMeisai").load
		(  "../tmfj70/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);
}

<%'
'************************************************************************
'*  JS関数名    : asjOnChangeHatchuShienHoshiki
'*  機能概要    : 発注支援方式変更時処理
'*  引数        : vid : 行index
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'*              : Rev 18.4.17 No.18_011  棚卸数の原価への反映と食材管理マスタの改修(s-833)  by 矢俣
'*              : Rev 19.6.10 No.19_007  イートアンド新受発注対応_発注支援（s-898）by 白水
'************************************************************************
%>
function asjOnChangeHatchuShienHoshiki(vid) {

	var xShienKbn = $("#intShienKubun_" + vid).val();
	var xSyokuzaiCd = $("#strShokuzaiCode_" + vid).val()
	
	$(".cls_hidShienKbn_syokuzai_" + xSyokuzaiCd).val(xShienKbn);

	switch (xShienKbn) {
	case "<% = P_CON_SHIEN_KUBUN_RENDO %>": //定量(売上連動)
	case "<% = P_CON_SHIEN_KUBUN_KOTEI %>": //定量(固定)
		$(".clsTeiryo_syokuzai_" + xSyokuzaiCd).prop("disabled", false);
		$(".clsTeiryo_syokuzai_" + xSyokuzaiCd).removeClass("txtDisabled");
		$(".clsHacchuTeiryo_syokuzai_" + xSyokuzaiCd).toggleClass("cell_field_gray",false);
		break;
	case "<% = P_CON_SHIEN_KUBUN_TEKISEI_HACCHUTEN %>": //適正(発注点)
			//発注点ロック解除
		$(".clsHacchuten_syokuzai_" + xSyokuzaiCd).prop("disabled", false);
		$(".clsHacchuten_syokuzai_" + xSyokuzaiCd).removeClass("txtDisabled");
			//定量数ロック
		$(".clsTeiryo_syokuzai_" + xSyokuzaiCd).prop("disabled",true);
		$(".clsTeiryo_syokuzai_" + xSyokuzaiCd).addClass("txtDisabled");
			//適用在庫数ロック解除
		$(".clsTekiseiZaikoSu_syokuzai_" + xSyokuzaiCd).prop("disabled", false);
		$(".clsTekiseiZaikoSu_syokuzai_" + xSyokuzaiCd).removeClass("txtDisabled");
			//発注点 テキスト表示
		$(".cls_lblHacchuten_syokuzai_" + xSyokuzaiCd).hide();
		$(".clsHacchuten_syokuzai_" + xSyokuzaiCd).show();
			//発注単位部分のセルをグレー表示
		$(".clsHacchuTeiryo_syokuzai_" + xSyokuzaiCd).toggleClass("cell_field_gray",true);
		break;
	case "<% = P_CON_SHIEN_KUBUN_TEIRYO_HACCHUTEN %>": //定量(発注点)
		$(".clsHacchuten_syokuzai_" + xSyokuzaiCd).prop("disabled", false);
		$(".clsHacchuten_syokuzai_" + xSyokuzaiCd).removeClass("txtDisabled");
		$(".clsTeiryo_syokuzai_" + xSyokuzaiCd).prop("disabled", false);
		$(".clsTeiryo_syokuzai_" + xSyokuzaiCd).removeClass("txtDisabled");
		$(".clsTekiseiZaikoSu_syokuzai_" + xSyokuzaiCd).prop("disabled",true);
		$(".clsTekiseiZaikoSu_syokuzai_" + xSyokuzaiCd).addClass("txtDisabled");
			//発注点 テキスト表示
		$(".cls_lblHacchuten_syokuzai_" + xSyokuzaiCd).hide();
		$(".clsHacchuten_syokuzai_" + xSyokuzaiCd).show();
		
		$(".clsHacchuTeiryo_syokuzai_" + xSyokuzaiCd).toggleClass("cell_field_gray",false);
		break;
	case "<% = P_CON_SHIEN_KUBUN_TEKISEI_HACCHUTEN_NASHI %>": //適正(発注点なし)
		$(".clsHacchuten_syokuzai_" + xSyokuzaiCd).prop("disabled",true);
		$(".clsHacchuten_syokuzai_" + xSyokuzaiCd).addClass("txtDisabled");
		$(".clsTeiryo_syokuzai_" + xSyokuzaiCd).prop("disabled",true);
		$(".clsTeiryo_syokuzai_" + xSyokuzaiCd).addClass("txtDisabled");
		$(".clsTekiseiZaikoSu_syokuzai_" + xSyokuzaiCd).prop("disabled", false);
		$(".clsTekiseiZaikoSu_syokuzai_" + xSyokuzaiCd).removeClass("txtDisabled");
			//発注点 ラベル表示
		cfTekiseiZaikoSu_Hacchuten_Copy(vid);
		$(".cls_lblHacchuten_syokuzai_" + xSyokuzaiCd).show();
		$(".clsHacchuten_syokuzai_" + xSyokuzaiCd).hide();
     		
		$(".clsHacchuTeiryo_syokuzai_" + xSyokuzaiCd).toggleClass("cell_field_gray",true);
		break;
    case "<% = P_CON_SHIEN_KUBUN_YOSOKU_RENDO %>": //定量(売上予測連動)
            $(".clsTeiryo_syokuzai_" + xSyokuzaiCd).prop("disabled",false);
            $(".clsTeiryo_syokuzai_" + xSyokuzaiCd).removeClass("txtDisabled");	
            $(".clsHacchuTeiryo_syokuzai_" + xSyokuzaiCd).toggleClass("cell_field_gray",false);
        break;
    default:
		$(".clsHacchuten_syokuzai_" + xSyokuzaiCd).prop("disabled",true);
		$(".clsHacchuten_syokuzai_" + xSyokuzaiCd).addClass("txtDisabled");
		
		$(".clsTeiryo_syokuzai_" + xSyokuzaiCd).prop("disabled",true);
		$(".clsTeiryo_syokuzai_" + xSyokuzaiCd).addClass("txtDisabled");
		
		$(".clsTekiseiZaikoSu_syokuzai_" + xSyokuzaiCd).prop("disabled",true);
		$(".clsTekiseiZaikoSu_syokuzai_" + xSyokuzaiCd).addClass("txtDisabled");
		
		$(".cls_lblHacchuten_syokuzai_" + xSyokuzaiCd).hide();
		$(".clsHacchuten_syokuzai_" + xSyokuzaiCd).show();
		
		$(".clsHacchuTeiryo_syokuzai_" + xSyokuzaiCd).toggleClass("cell_field_gray",true);
		break;
	}
	switch (xShienKbn) {
	    case "<% = P_CON_SHIEN_KUBUN_TEKISEI_HACCHUTEN %>": //適正(発注点)
	    case "<% = P_CON_SHIEN_KUBUN_TEIRYO_HACCHUTEN %>": //定量(発注点)
	    case "<% = P_CON_SHIEN_KUBUN_TEKISEI_HACCHUTEN_NASHI %>": //適正(発注点なし)
	        if( $("#idHacchuShienFukugouSetteiKubun").val() == 1 && apSetteiTanni == "<% = P_CON_RDO_SETTEITANNI_TENPO %>"){
	            //更新対象（発注点、適正在庫数、定量数）が全て０の時は更新しない
	            if( $("#txtHacchuTen_"+ vid).val() == 0 && $("#txtTekiseiZaikoSu_"+ vid).val() == 0){
	                $("#hidMeisaiHenkoFlg_" + vid).val(0);
	            }
	        }
	        break;
	}
}

<%'
'************************************************************************
'*  JS関数名    : cfTekiseiZaikoSuChange
'*  機能概要    : 適正在庫数 text 変更イベント
'*  引数        : vObj : オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
'************************************************************************
%>
function cfTekiseiZaikoSuChange(vObj) {
		var xId = $(vObj).attr('id');
		var xIdx = xId.substring(xId.lastIndexOf('_') + 1);
		if( $("#intShienKubun_" + xIdx).val() == <% = P_CON_SHIEN_KUBUN_TEKISEI_HACCHUTEN_NASHI %> ){
			cfTekiseiZaikoSu_Hacchuten_Copy(xIdx);
		}
}


<%'
'************************************************************************
'*  JS関数名    : cfTekiseiZaikoSu_Hacchuten_Copy
'*  機能概要    : 適正在庫数→発注点へ内容をコピーする
'*  引数        : vIdx : 行index
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
'************************************************************************
%>
function cfTekiseiZaikoSu_Hacchuten_Copy(vIdx) {
	var xCopyValue
	if( $("#txtTekiseiZaikoSu_" + vIdx).val() != '' ){
		xCopyValue = $("#txtTekiseiZaikoSu_" + vIdx).val()
	}else{
		xCopyValue = '0';
	}
	$("#lblHacchuten_" + vIdx).html(xCopyValue);
}


<%'
'************************************************************************
'*  JS関数名    : asTeiryoChange_HacchuTanniCalc
'*  機能概要    : 定量数が変更された際に定量数(発注単位)のラベルの値を再計算する
'*  引数        : vObj : 変更されたテキストのオブジェクトID
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
'************************************************************************
%>
function asTeiryoChange_HacchuTanniCalc(vObjId){
	var xIdx = vObjId.substring(vObjId.lastIndexOf('_') + 1);
	
	var xHacchuValue
	xHacchuValue = $("#txtTeiryo_" + xIdx).val() / $("#hidHacchuIrisu_" + xIdx).val();
	xHacchuValue = Math.ceil(xHacchuValue);
	
	$("#lblTeiryosu_HacchuTanni_" + xIdx).html(xHacchuValue);
	$("#hidTeiryosu_HacchuTanni_" + xIdx).val(xHacchuValue);
}

<%'
'************************************************************************
'*  JS関数名    : asTeiryoChange_HacchuTanniNyuryokuCalc
'*  機能概要    : 定量入力単位が発注単位の場合、定量数(単価単位)のラベルの値を再計算する
'*  引数        : vObj : 変更されたテキストのオブジェクトID
'*  備考        : 無し
'*  更新履歴    : Rev 18.4.17 新規作成 by 矢俣
'************************************************************************
%>
function asTeiryoChange_HacchuTanniNyuryokuCalc(vObjId){
    var xIdx = vObjId.substring(vObjId.lastIndexOf('_') + 1);	
    var xHacchuValue
    xHacchuValue = $("#txtTeiryoHacchu_" + xIdx).val() * $("#hidHacchuIrisu_" + xIdx).val();
    //小数点第4位は切り上げる
    xHacchuValue = xHacchuValue * 1000;
    xHacchuValue = (Math.ceil(xHacchuValue)) / 1000;
	
    $("#lblTeiryosu_TankaTanni_" + xIdx).html(xHacchuValue);
    $("#hidTeiryosu_TankaTanni_" + xIdx).val(xHacchuValue);
}

<%'
'************************************************************************
'*  JS関数名    : asTeiryoChange_TankaTanniNyuryokuCalc
'*  機能概要    : 定量入力単位が単価単位の場合、定量数(発注単位)のラベルの値を再計算する
'*  引数        : vObj : 変更されたテキストのオブジェクトID
'*  備考        : 無し
'*  更新履歴    : Rev 18.4.17 新規作成 by 矢俣
'************************************************************************
%>
function asTeiryoChange_TankaTanniNyuryokuCalc(vObjId){
    var xIdx = vObjId.substring(vObjId.lastIndexOf('_') + 1);
    var xHacchuValue
    xHacchuValue = $("#txtTeiryo_" + xIdx).val() / $("#hidHacchuIrisu_" + xIdx).val();
    //小数点第4位は切り上げる
    xHacchuValue = xHacchuValue * 1000;
    xHacchuValue = (Math.ceil(xHacchuValue))/ 1000;
	
    $("#lblTeiryosu_HacchuTanni_" + xIdx).html(xHacchuValue);
    $("#hidTeiryosu_HacchuTanni_" + xIdx).val(xHacchuValue);
}

<%'
'************************************************************************
'*  JS関数名    : asSyokuzaiTanniTextVerticaCopy
'*  機能概要    : コピーボタンクリック時イベント
'*  引数        : CopyMotoIdx : コピー元の行インデックス
'*              : SyokuzaiCd  : 食材CD
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
'*              : Rev 19.6.10 No.19_007  イートアンド新受発注対応_発注支援（s-898）by 白水
'************************************************************************
%>
function asSyokuzaiTanniTextVerticaCopy(CopyMotoIdx,SyokuzaiCd) {
	var xValue_Hacchuten			= $("#txtHacchuTen_" + CopyMotoIdx).val();
	var xValue_Teiryosu				= $("#txtTeiryo_" + CopyMotoIdx).val();
	var xValue_TekiseiZaikoSu		= $("#txtTekiseiZaikoSu_" + CopyMotoIdx).val();
	var xValue_TeiryoHacchuTanni	= $("#lblTeiryosu_HacchuTanni_" + CopyMotoIdx).html();
	var xValue_GyotaiDataHenkoFlg	= $("#hidGyotaiDataHenkoFlg_" + CopyMotoIdx).val();
	var xValue_MeisaiHenkoFlg	    = $("#hidMeisaiHenkoFlg_" + CopyMotoIdx).val();
	
	//それぞれ値を、任意のクラス内テキストへコピー
		//発注点テキスト
	$(".clsHacchuten_syokuzai_" + SyokuzaiCd).val(xValue_Hacchuten);
		//発注点ラベル（「発注点無し」用）
	$(".cls_lblHacchuten_syokuzai_" + SyokuzaiCd).html(xValue_TekiseiZaikoSu);
		//定量テキスト
	$(".clsTeiryo_syokuzai_" + SyokuzaiCd).val(xValue_Teiryosu);
		//適正在庫テキスト
	$(".clsTekiseiZaikoSu_syokuzai_" + SyokuzaiCd).val(xValue_TekiseiZaikoSu);
	
		//定量数 再計算span
	$(".clsTeiryoHacchuTanni_syokuzai_" + SyokuzaiCd).html(xValue_TeiryoHacchuTanni);
	$(".clshidTeiryoHacchuTanni_syokuzai_" + SyokuzaiCd).val(xValue_TeiryoHacchuTanni);
	
	if( $("#idHacchuShienFukugouSetteiKubun").val() == 1 && apSetteiTanni == "<% = P_CON_RDO_SETTEITANNI_TENPO %>"){
        //明細変更ﾌﾗｸﾞに１を設定する
	    $(".clsMeisaiHenkoFlg_syokuzai_" + SyokuzaiCd).val(1);
        //業態データの場合、以下の項目の背景色を通常色に戻す
	    //発注点テキスト
	    $(".clsHacchuten_syokuzai_" + SyokuzaiCd).parent().removeClass("cell_field_Gyotai");
	    //発注点ラベル（「発注点無し」用）
	    $(".cls_lblHacchuten_syokuzai_" + SyokuzaiCd).parent().removeClass("cell_field_Gyotai");
	    //定量テキスト
	    $(".clsTeiryo_syokuzai_" + SyokuzaiCd).parent().removeClass("cell_field_Gyotai");
	    //適正在庫テキスト
	    $(".clsTekiseiZaikoSu_syokuzai_" + SyokuzaiCd).parent().removeClass("cell_field_Gyotai");
        //コピー元が業態データだった場合は、背景色をセットし直す
	    if(xValue_GyotaiDataHenkoFlg == 1 && xValue_MeisaiHenkoFlg == 0){
	        //明細変更ﾌﾗｸﾞに0を設定する
	        $("#hidMeisaiHenkoFlg_" + CopyMotoIdx).val(0);
	        //背景色を業態データ用に変更する
            $("#hacchuTenCell_" + CopyMotoIdx).addClass("cell_field_Gyotai");
	        $("#tekiseiZaikoSuCell_" + CopyMotoIdx).addClass("cell_field_Gyotai");
	        $("#teiryoCell_" + CopyMotoIdx).addClass("cell_field_Gyotai");
	    
	    }
	}
}


<%'
'************************************************************************
'*  JS関数名    : asBtnPlusMinusTapped
'*  機能概要    : (タブレット)＋/－のプラスボタン押下時処理
'*  引数        : vTextId : 値を操作するテキストボックスのId
'*              : vAddValue : 加算する値（減算の場合はマイナス値）
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
'************************************************************************
%>
function asBtnPlusMinusTapped(vTextId,vAddValue,xSyousuten) {
	var xValue = $("#" + vTextId).val() - 0;
	var xAddValue = vAddValue - 0;
	xValue = xValue + xAddValue;
	
	//計算不能(数値以外文字の混入)は、処理を抜ける
	if( isNaN(xValue) == true ){
		return false;
	}
	
	//0以上1000000以下の数値以外の場合、処理を抜ける
	if( xValue >= 1000000 || xValue < 0){
		return false;
	}
	
	$("#" + vTextId).val(xValue.toFixed(xSyousuten));
	cfTekiseiZaikoSuChange(document.getElementById(vTextId));
	asTeiryoChange_HacchuTanniCalc(vTextId);
}

<%'
'************************************************************************
'*  JS関数名    : asUpdate_Meisai
'*  機能概要    : 明細更新処理（明細表示部）
'*  引数        : vPhase(P_CON_UPDATE_PHASE_CHECK:チェック、P_CON_UPDATE_PHASE_UPDATE:更新)
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
%>
function asUpdate_Meisai(vPhase) {
    var xDiv
    if (vPhase == <%=P_CON_UPDATE_PHASE_CHECK %>) {
        xDiv = "#divDummy";
    }else {
	    <%' 明細Div・コマンドボタンを非表示 '%>
	    $("#divMeisai").hide();
	    $("img[name=imgCmdUpdate]").hide();
        xDiv = "#divMeisai";
    }
	
	<%' ajaxWait画像を表示 '%>
	asConsoleLog("ajaxWait画像を表示");
	afAjaxWaitShow()

	<%' パラメータ取得 '%>
	asConsoleLog("パラメータ取得");
	var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap.UpdatePhase = vPhase;
		
	asConsoleLog("パラメータ取得完了");
	asDebugShowMap(xDataMap, "asUpdate_Meisai");
	
	asConsoleLog("Ajax実行");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});

	$(xDiv).load
		(  "../tmfj70/meisai_ajax_update.asp"
		  , xDataMap
		  , function(text, status) {asUpdate_Meisai_CallBack(text, status);}
		);
}
function asUpdate_Meisai_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		try {
			var xResult = $.parseJSON(text);

            switch (xResult.intUpdatePhase) {
                case <%=P_CON_UPDATE_PHASE_CHECK%>:
//                    if (xResult.intResultCode == <%=P_CON_RESULT_CODE_UPDATE_CHECK_NEED %>) {
                        //定量(売上連動)の設定が店舗内に存在する場合のみ基準売上をチェック
//                        var $xObj;
//                        $xObj = $("#idKijunUriageKingaku");
//                        
//                        //全角文字から半角文字へ変換
//                        if (!cfConvertToHankaku_jQueryObj($xObj,0)) {
//	                        break;
//                        }
//	                    if (!cfValidateMinus_jQueryObj($xObj)) {
//                            break;
//	                    }
//	                    if (!cfValidateIsNumeric2_jQueryObj($xObj, 8, 0)) {
//                            break;
//	                    }
//                    }

//				    if (!confirm(MSG_COMF003)) {
//					    break;
//				    }

                    //実際の更新処理へ
                    asUpdate_Meisai(<%=P_CON_UPDATE_PHASE_UPDATE%>);
                    return;
                    break;
                default:
            }

			afShowMessage(xResult.strResultMessage);
		} catch (e) {
			afShowMessage("<%= MSG_ERR001%>");
			if (window.console) {
				window.console.log(e);
			}
		}
	} else {
		<%' ajaxエラー '%>
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 '%>
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
	}
	<%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
	asToggleDivKensaku(false);
	afAjaxWaitHide();
}
<%'
'************************************************************************
'*  JS関数名    : asChangeBackgroundColor
'*  機能概要    : 値変更時の背景色変更イベント
'*  引数        : vIdx : インデックス
'*  備考        : 無し
'*  更新履歴    : Rev 19.6.13 新規作成 by 白水
'************************************************************************
%>
function asChangeBackgroundColor(vIdx){
    $("#hidMeisaiHenkoFlg_" + vIdx).val(0);
    if( $("#idHacchuShienFukugouSetteiKubun").val() == 1 && apSetteiTanni == "<% = P_CON_RDO_SETTEITANNI_TENPO %>"){
        if($("#hidGyotaiDataHenkoFlg_" + vIdx).val() == "1" ){
            <%'背景色を店舗データ用に変更する '%>
            $("#hacchuTenCell_" + vIdx).removeClass("cell_field_Gyotai");
            $("#tekiseiZaikoSuCell_" + vIdx).removeClass("cell_field_Gyotai");
            $("#teiryoCell_" + vIdx).removeClass("cell_field_Gyotai");
        }
        <%'明細変更フラグを１に設定 '%>
        $("#hidMeisaiHenkoFlg_" + vIdx).val(1);
    }
}
<%'
'************************************************************************
'*  JS関数名    : asChangeShienKubun
'*  機能概要    : 発注支援方式の変更イベント
'*  引数        : vIdx : インデックス
'*  引数        : vRowSpan : RowSpanの値
'*  備考        : 無し
'*  更新履歴    : Rev 19.7.09 新規作成 by 白水
'************************************************************************
%>
function asChangeShienKubun(vIdx,vRowSpan){
    var xPatternCount = vIdx + vRowSpan;
   
    if( $("#idHacchuShienFukugouSetteiKubun").val() == 1 && apSetteiTanni == "<% = P_CON_RDO_SETTEITANNI_TENPO %>"){        
        <%'店舗表示データのみ更新ﾌﾗｸﾞを立てる '%>
        for (var xIdx = vIdx; xIdx < xPatternCount ; xIdx++) {
            $("#hidMeisaiHenkoFlg_" + xIdx).val(0);
            if($("#hidGyotaiDataHenkoFlg_" + xIdx).val() == "0" ){
                <%'明細変更フラグを１に設定 '%>
                $("#hidMeisaiHenkoFlg_" + xIdx).val(1);
            }
        }
    }
}
// -->
</script>
<%
End Sub
%>
