<!-- default_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Default()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Default()
'*  機能概要    : 必要なJavascriptの読込制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.8.5 新規作成 by 森川
'************************************************************************
	
	'--------------------------------------------------
	' 全機能共通JS
	'--------------------------------------------------
	Call csIncludeCommonJavascriptHtmlHeader()
%>
<script type="text/javascript">
<!--
history.forward();

// Ajaxエンコーディング用Javascriptの読み込み
$(function(){
	var script_tag     = document.createElement("script");
	script_tag.type    = "text/javascript";
	script_tag.src     = "../../../food/common_t/js_ajax_escape.js";
	$("body").append(script_tag);
});
// -->
</script>

<%
	'--------------------------------------------------
	' プログラム共通JS
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	'クッキー値の設定・取得用
	Call csSetCookie()
	Call csGetCookie()
	
	
%>
<script type="text/javascript">
<!--
<%
'************************************************************************
'*  JS関数名    : afShowLayer
'*  機能概要    : レイヤーを表示する
'*  引数        : vLayerId : レイヤーのID
'*  備考        : 
'*  更新履歴    : Rev 13.8.5 新規作成 by 森川
'************************************************************************
%>
function afShowLayer(vLayerId) {
	cfOpenPopup(vLayerId, (document.documentElement.scrollTop || document.body.scrollTop) + 30, 30);
}
<%
'************************************************************************
'*  JS関数名    : afShowMessage
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : 
'*  更新履歴    : Rev 13.8.5 新規作成 by 森川
'************************************************************************
%>
function afShowMessage(vMessage) {
	$("#spanJyokenMessage").html(vMessage);
	$("#idCommonMessageBlock").show();
	// ajaxWait画像を非表示に
	afAjaxWaitHide();
}
<%
'************************************************************************
'*  JS関数名    : afAjaxWaitShow
'*  機能概要    : ajaxWait画像の表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.8.5 新規作成 by 森川
'************************************************************************
%>
function afAjaxWaitShow() {
	$("#imgAjaxWait").show();
	$("#idAjaxWaitBlock").show();
	//$("#idAjaxWaitBlockIFrame").show(); ←https環境で警告が出るため表示切替方法を修正
	$("#idAjaxWaitBlockIFrame").css("display", "block");
	// メッセージ表示部を非表示に
	$("#idCommonMessageBlock").hide();
}
<%
'************************************************************************
'*  JS関数名    : afAjaxWaitHide
'*  機能概要    : ajaxWait画像の非表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.8.5 新規作成 by 森川
'************************************************************************
%>
function afAjaxWaitHide() {
	$("#imgAjaxWait").hide();
	$("#idAjaxWaitBlock").hide();
	//$("#idAjaxWaitBlockIFrame").hide(); ←https環境で警告が出るため表示切替方法を修正
	$("#idAjaxWaitBlockIFrame").css("display", "none");
}
<%
'************************************************************************
'*	JS関数名    : asDebugShowMap
'*	機能概要    : 連想配列の中身をalert表示する(apblnConst_DebugMode=True時のみ)
'*	引数        : vMap : 連想配列
'*	備考        : 無し
'*  更新履歴    : Rev 13.8.5 新規作成 by 森川
'************************************************************************
%>
function asDebugShowMap(vMap) {
<% If apblnConst_DebugMode Then %>
	try{
		var xKey;
		var xMsg = "{\n  ";
		var xFlg = true;
		for (xKey in vMap) {
			if (xFlg) {
				xMsg += xKey + " : " + vMap[xKey]
				xFlg = false;
			} else {
				xMsg += "\n, " + xKey + " : " + vMap[xKey]
			}
		}
		xMsg += "\n}"
		alert(xMsg);
	} catch(e) {
	}
<% End If %>
}

<%
'************************************************************************
'*	JS関数名    : asCheckInput
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13.8.5 新規作成 by 森川
'************************************************************************
%>
function asCheckInput(){
	
<%If apstrComType = CON_ASPIT Then 
	'管理者ログイン時
	'対象年・必須チェック %>
	if (!cfValidateIsBlank_ById("idFromYear", "対象年")) {
		return false;
	}
	<%'対象年・数値チェック %>
	if (!cfValidateIsNumeric_ById("idFromYear")) {
		return false;
	}
	<%'対象年・範囲チェック %>
	if (!cfValidateYearRange_ById("idFromYear")) {
		return false;
	}
<%End If %>
	<%'対象年月・未来月チェック %>
	<%if apintKessanDay = 99 then '決算日が月末の場合%>
	    if (!cfValidateNotFutureDate_ById("idFromYear","idFromMonth","hidDefaultDay")) {
		    return false;
	    }
	<%else %>
	    var xYear_sub =  $("#idFromYear").val();    //日付計算用・年
	    var xMonth_sub = $("#idFromMonth").val();    //日付計算用・月
	    var xYear                                   //未来日チェック用・年
	    var xMonth                                  //未来日チェック用・月
	    var xDay =  $("#hidDefaultDay").val();      //未来日チェック用・日
	    
	    var rep = new RegExp("^0+0?");  //0埋め除去用
	    
	    var xDate = xMonth_sub.replace(rep,'') + '/' + xDay.replace(rep,'') + '/' + xYear_sub;   //"m/d/yyyy"型の日付
	    

	    <%if apintGatsudoFlg = 0 then '決算日が開始月の場合%>
	        xYear =  $("#idFromYear").val();
	        xMonth = $("#idFromMonth").val();
	    <%else  '決算日が終了月の場合%>
	        xDate = new Date(xDate);
	        xDate.setMonth(xDate.getMonth() -1);    //前月を求める
	        xYear = xDate.getFullYear()             //前月の年
	        xMonth =  xDate.getMonth() +1           //前月の月はgetMonth()で実際より1少ない値で帰ってくるので元に戻す
	        xMonth =('0' + xMonth).slice(-2);       //月を０埋めにする
	    <%End if %>  
	    if (!cfValidateNotFutureDate_ByVal(xYear,xMonth,xDay)) {
		    	alert("未来日は入力できません");
		        if(!$("#idFromYear").attr("disabled")){
			        if (cfEqDeviceType(G_CON_DEVICE_ANDROID)){
				        //Android無限ループ対応
				        setTimeout(function(){$("#idFromYear").focus();}, 600);
			        }else{
				        $("#idFromYear").focus();
			        }
		        }
		    return false;
	    }
	<%End if %>

//選択店舗名称をセット
	<%If apstrwkComType = CON_HONBU Then%>
		document.frmKensaku.hidTaisyoTenpo.value = document.frmKensaku.selTenpo.options[document.frmKensaku.selTenpo.selectedIndex].text;
	<%Else%>
		document.frmKensaku.hidTaisyoTenpo.value = '<%= Session("wk_BrcName") %>'
	<%End If%>
}



<%
'************************************************************************
'*	JS関数名    : asChangeKensakuDisplay
'*	機能概要    : 検索条件入力部の表示切替
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.8.5 新規作成 by 森川
'************************************************************************
%>
function asChangeKensakuDisplay() {
	
	if (document.getElementById('divKensaku').style.display == 'none'){
		//表示させる
		asSetKensakuDisplay(1);
	} else {
		//非表示にする
		asSetKensakuDisplay(0);
	}
}

<%
'************************************************************************
'*	JS関数名    : asSetKensakuDisplay
'*	機能概要    : 検索条件入力部の表示設定
'*	引数        : 0:非表示化、0以外:表示化
'*	備考        : 無し
'*  更新履歴    : Rev 13.8.5 新規作成 by 森川
'************************************************************************
%>
function asSetKensakuDisplay(vFlg) {
	if (vFlg == 0){
		document.getElementById('divKensaku').style.display = 'none';
		//画像はOPENの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA%>'
		document.imgSearchLayer.alt = '出力条件を表示します'
	}else{
		$("#idMainWrapper").css("display","");
		$("#idTenpoSelector").css("display","");
		$("#idKigyoSelector").css("display","");
		$("#divKensaku").toggle()
		document.getElementById('divKensaku').style.display = 'block';
		//画像はCLOSEの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>'
		document.imgSearchLayer.alt = '出力条件を非表示にします'
	}
}



<%
'************************************************************************
'*	JS関数名    : asMeisaiSearch
'*	機能概要    : 検索実行(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.8.5 新規作成 by 森川
'************************************************************************
%>
function asMeisaiSearch() {

	
	// 明細Divをクリア
	$("#divMeisai").html("");
	$("#divMeisai").hide();
	// ajaxWait画像を表示
		afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName      : "<% = apstrLogName %>"
		, strStartMode	  : "<% = apstrStartMode %>"
		, strTaisyoYear   : $("#idFromYear" ).val()
		, strTaisyoMonth  : $("#idFromMonth" ).val()
		, strKitenDay     : $("#idSelect_Common_KitenDay" ).val()	//検索条件部・基点日
		, strTaisyoTenpo  : afAjaxSearch_EscapeSJIS($("#hidTaisyoTenpo" ).val())		//検索条件ラベル用店舗名
		, intTenpo        : $("#idTenpoSelector" ).val()
		, intWStartDay    : $("#idWeekStartDay" ).val()		//週初曜日
		, strWStartDate   : $("#idWeekStartDate" ).val()		//週初日
		, intKessanMonth  : $("#idKessanMonth" ).val()			//決算月
		, intKessanDay    : $("#idKessanDay" ).val()			//決算日
		, intNendoFlg     : $("#idNendoFlg" ).val()			//年度ﾌﾗｸﾞ
		, intGatsudoFlg   : $("#idGatsudoFlg" ).val()			//月度ﾌﾗｸﾞ
		, intBunseki      : $("#idBunseki" ).val()			//分析金額
		
	}
	asDebugShowMap(xDataMap)
	
	
	
	$("#divMeisai").load
		(  "../tafa80/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);
}


function asMeisaiSearch_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'disabled':	// 登録不可
			afShowMessage("<%= MSG_ERR021%>");
			break;
		case 'err':	// エラー
			afShowMessage("<%= MSG_ERR001%>");
			break;
		case 'data_none':	// 検索データ無し
			afShowMessage("<%= MSG_INF007%>");
			break;
		default:	// 正常終了					
			// 明細Divを表示化
			$("#divMeisai").show();
			//更新ボタンを表示化
			$("#imgUpdate").toggle(true);
			break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		//検索条件（ラベル）を非表示
		$(".divKensakuJyoken").hide();
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
	}
	// 検索条件入力部非表示化
	asSetKensakuDisplay(0);
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}



<%
'************************************************************************
'*	JS関数名    : afClickReset
'*	機能概要    : 検索リセットボタン押下時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.8.5 新規作成 by 森川
'************************************************************************
%>
//検索リセットボタン押下
function afClickReset(){

	//対象日のリセット
	document.frmKensaku.Taisyo_Year.value  =document.frmKensaku.hidDefaultYear.value;
	document.frmKensaku.Taisyo_Month.value =document.frmKensaku.hidDefaultMonth.value;
	
	
<%If apstrwkComType = CON_HONBU Then%>
	//店舗のリセット
	if (document.frmKensaku.hidResetTenpoIdx.value == 0){
		//先頭行を指定
		document.frmKensaku.selTenpo.options[0].selected = true;
	}else{
		//選択した店舗を指定
		document.frmKensaku.selTenpo.value = document.frmKensaku.hidResetTenpoIdx.value;
	}
	
<%End If%>
}

<%
'************************************************************************
'*	JS関数名    : asCheckKoushinData
'*	機能概要    : 入力データのチェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13.8.5 新規作成 by 森川
'*              : Rev 19.8.22 No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'************************************************************************
%>
//入力データのチェック
function asCheckKoushinData(){
	for(var xIdx = 0; xIdx <= $("#hidEndofMonth" ).val()-1; xIdx++){
		
		//総売上・カンマ編集からカンマを外す
		$("#idSouUriage"+xIdx).val($("#idSouUriage"+xIdx).val().replace(/,/g,''));
		
		if($("#idSouUriage"+xIdx).val() != ""){
			//総売上・数値チェック
			if (!cfValidateIsNumeric2_ById("idSouUriage"+xIdx,9,0)) {
				return false;
			}
			//総売上・マイナスチェック
			if (!cfValidateMinus_ById("idSouUriage"+xIdx)) {
				return false;
			}
		
			//総売上の値を純売上にセット
			$("#idJunUriage"+xIdx).text(cfNumericToCommaString($("#idSouUriage"+xIdx).val()));
			$("#idHidJunUriage"+xIdx).val($("#idSouUriage"+xIdx).val());
			
		    //標準税率分・カンマ編集からカンマを外す
			$("#idHidStandardTaxRate"+xIdx).val($("#idHidStandardTaxRate"+xIdx).val().replace(/,/g,''));
			
		    //標準税率分・数値チェック
			if (!cfValidateIsNumeric2_ById("idHidStandardTaxRate"+xIdx,9,0)) {
			    $("#idStandardTaxRate_" + xIdx).focus();
			    return false;
			}
		    //標準税率分・マイナスチェック
			if (!cfValidateMinus_ById("idHidStandardTaxRate"+xIdx)) {
			    $("#idStandardTaxRate_" + xIdx).focus();
			    return false;
			}
			
		    //軽減税率分・カンマ編集からカンマを外す
			$("#idHidReducedTaxRate"+xIdx).val($("#idHidReducedTaxRate"+xIdx).val().replace(/,/g,''));
			
		    //軽減税率分・数値チェック
			if (!cfValidateIsNumeric2_ById("idHidReducedTaxRate"+xIdx,9,0)) {
			    $("#idReducedTaxRate_" + xIdx).focus();
			    return false;
			}
		    //軽減税率分・マイナスチェック
			if (!cfValidateMinus_ById("idHidReducedTaxRate"+xIdx)) {
			    $("#idReducedTaxRate_" + xIdx).focus();
			    return false;
			}
			
		    //消費税・カンマ編集からカンマを外す
			$("#idHidSyouhizei"+xIdx).val($("#idHidSyouhizei"+xIdx).val().replace(/,/g,''));
			
		    //消費税・桁数チェック（軽減税率時）
			if ($("#idStandardTaxRate_" + xIdx).val()){
			    if ($("#idHidSyouhizei"+xIdx).val() > 999999999){
			        alert("消費税（合計）が9桁以内となるように標準税率分と軽減税率分を入力してください。");
			        $("#idStandardTaxRate_" + xIdx).focus();
			        return false;
			    }
			}
		    //消費税・数値チェック
			if (!cfValidateIsNumeric2_ById("idHidSyouhizei"+xIdx,9,0)) {
			    if ($("#idStandardTaxRate_" + xIdx).val()){
			        $("#idStandardTaxRate_" + xIdx).focus();
			    } else {
			        $("#idSyouhizei" + xIdx).focus();
			    }
			    return false;
			}
		    //消費税・マイナスチェック
			if (!cfValidateMinus_ById("idHidSyouhizei"+xIdx)) {
			    if ($("#idStandardTaxRate_" + xIdx).val()){
			        $("#idStandardTaxRate_" + xIdx).focus();
			    } else {
			        $("#idSyouhizei" + xIdx).focus();
			    }
			    return false;
			}
			
			//組数・カンマ編集からカンマを外す
			$("#idGroupNumb"+xIdx).val($("#idGroupNumb"+xIdx).val().replace(/,/g,''));
			
			//組数・数値チェック
			if (!cfValidateIsNumeric2_ById("idGroupNumb"+xIdx,6,0)) {
				return false;
			}
			//組数・マイナスチェック
			if (!cfValidateMinus_ById("idGroupNumb"+xIdx)) {
				return false;
			}
			
			//客数・カンマ編集からカンマを外す
			$("#idKyakuNumb"+xIdx).val($("#idKyakuNumb"+xIdx).val().replace(/,/g,''));
			
			//客数・数値チェック
			if (!cfValidateIsNumeric2_ById("idKyakuNumb"+xIdx,6,0)) {
				return false;
			}
			//客数・マイナスチェック
			if (!cfValidateMinus_ById("idKyakuNumb"+xIdx)) {
				return false;
			}
		}else{
		//空の場合は、値だけセットして、チェック等はなにもせず。
			$("#idJunUriage"+xIdx).text('');
			$("#idHidJunUriage"+xIdx).val('');
		}
		
		
	}
}

<%
'************************************************************************
'*	JS関数名    : afCanmaFormat
'*	機能概要    : カンマ編集処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.8.5 新規作成 by 森川
'************************************************************************
%>
 //数値チェック & カンマ編集 ※入力チェックは行わない
    function afCanmaFormat(vObjct) {

        if (afDeleteCanma(vObjct) == false) { return false; }
        vObjct.value = cfNumericToCommaString(vObjct.value);
        return true;
    }
    
	function afDeleteCanma(vObjct) {

        //入力が無い場合、処理を抜ける
	    if (vObjct.value == ''){
            vObjct.value = 0;
            return true;
        }
        
        //カンマ編集からカンマをはずす
        vObjct.value = vObjct.value.replace(/,/g,'');
        if (vObjct.value == null) { 
        	vObjct.value = 0;
        	return true; 
        }

        return true;
    }
    
    

// -->
</script>
<%
	'--------------------------------------------------
	' 画面別JS
	'--------------------------------------------------
	If apintDefault_ErrCd = P_CON_ERR_CODE_SUCCESS Then
		'画面表示前処理でエラーが発生していない場合のみ読み込み実行
		'Select Case apintDefault_ShoriMode
		'	Case P_CON_SHORI_MODE_MEISAI 
				Call asCreateJavascriptHtml_Meisai()
		'End Select
	End If
	
End Sub
%>
