<!-- kensaku_js.asp -->
<%
'************************************************************************
'*  ファイル名　  : kensaku_js.asp
'*  機能概要　　　: 検索部・コマンド部用JavaScript
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.11.7 新規作成 by 井上
'*  　　　　　　　: Rev 13.2.19 発注分類・中分類・適正在庫用項目を追加 by 神田
'************************************************************************
%>

<%
Sub asCreateJavascriptForSearch()
'************************************************************************
'*  関数名　　: Sub asCreateJavascriptForSearch() 
'*  機能概要　: 検索部用JavaScript関数
'*  備考　　　:
'*  更新履歴　: Rev 12.11.7 新規作成 by 井上
'*  　　　　　: Rev 13.2.19 発注分類・中分類・適正在庫用項目を追加 by 神田
'************************************************************************
%>
<script Language="JavaScript">
<!--

$(function () {
	
	//------------------------------------------------
	// 出力条件指定(出力条件変更)押下時処理
	//------------------------------------------------
	$("#idSearchLayer").click(function () {
		$("#divKensaku").toggle()
		if ($("#divKensaku").is(':visible')){
			$("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TH %>");
			$("#idSearchLayer").attr("alt","出力条件を非表示にします");
		}else{
			$("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TH %>");
			$("#idSearchLayer").attr("alt","出力条件を表示します");
		}
	});


    //------------------------------------------------
    // 設定単位の変更時処理
    //------------------------------------------------
	$("input[name=rdoSettingMode]").change(function(){
		//業態Select・店舗Select表示設定
		asjTaniChange($(this).val());
		//発注分類Select再設定
		cfLoadHacchuBunruiSelect();
		//仕入先Select再設定
		cfLoadShiiresakiSelect();
	})

	//------------------------------------------------
	// コマンドボタン押下時処理処理
	//------------------------------------------------
	// 更新ボタン押下時処理
	$("#imgUpdate").click(function(){
		asjUpdate();
	});

	if ($("#idhidPhase").val() == 1) {
		asToggleDivKensaku(false);
	}
})


function asToggleDivKensaku(flag) {
	if (flag) {
		$("#divKensaku").show();
		$("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TH %>");
		$("#idSearchLayer").attr("alt","出力条件を非表示にします");
	} else {
		$("#divKensaku").hide();
		$("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TH %>");
		$("#idSearchLayer").attr("alt","出力条件を表示します");
	}
}
// ==========================================
// 機能概要: 設定単位による検索条件切替
// ==========================================
function asjTaniChange(vFlg){
	//設定単位：企業単位
	if (vFlg == 1){
		// 表示ブロック切替
		$("#idGyotaiSelector").hide();
		$("#areaGyotai").hide();
		$("#idTenpoSelector").hide();
		$("#areaTenpo").hide();
	}
	//設定単位：業態単位
	if (vFlg == 2){
		// 表示ブロック切替
		$("#idGyotaiSelector").show();
		$("#areaGyotai").show();
		$("#idTenpoSelector").hide();
		$("#areaTenpo").hide();
	}
	//設定単位：店舗単位
	if (vFlg == 3){
		// 表示ブロック切替
		$("#idGyotaiSelector").hide();
		$("#areaGyotai").hide();
		$("#idTenpoSelector").show();
		$("#areaTenpo").show();
	}
}

// ==========================================
// 機能概要: 食材CD値指定切替
// ==========================================
function asjOnChangeCodeType(vCodeType) {
	if (vCodeType == 0) {
		$("#txtSyokuzaiCD_To").attr("disabled","disabled");
		$("#txtSyokuzaiCD_To").addClass("txtDisabled");
	} else {
		$("#txtSyokuzaiCD_To").removeAttr("disabled");
		$("#txtSyokuzaiCD_To").removeClass("txtDisabled");
	}
}

// ==========================================
// 機能概要: ﾏｽﾀﾃﾞｰﾀなしｴﾗｰ時、項目非表示
// ==========================================
function asjSetItemHide(){

	asjSetImgKensakuDisplay(0);		// 検索実行ﾎﾞﾀﾝ
	asjSetImgCopyDisplay(0);		// 複写登録ﾎﾞﾀﾝ
	asjSetImgUpdateDisplay(0);      // 更新ﾎﾞﾀﾝ
	
	// ﾀｲﾄﾙ部横(検索条件表示)ﾎﾞﾀﾝ
	$("#idSearchLayer").hide();
}

// ==========================================
// 機能概要: ｺﾏﾝﾄﾞ(検索実行)ﾎﾞﾀﾝ表示切替
// ==========================================
function asjSetImgKensakuDisplay(vFlg){
	if (vFlg == 0){
		$("#imgSearch").hide();
	}else{
		$("#imgSearch").show();
	}
}

// ==========================================
// 機能概要: ｺﾏﾝﾄﾞ(複写登録)ﾎﾞﾀﾝ表示切替
// ==========================================
function asjSetImgCopyDisplay(vFlg){
	if (vFlg == 0){
		$("#imgCopy").hide();
	}else{
		$("#imgCopy").show();
	}
}

// ==========================================
// 機能概要: ｺﾏﾝﾄﾞ(更新)ﾎﾞﾀﾝ表示切替
// ==========================================
function asjSetImgUpdateDisplay(vFlg){
	if (vFlg == 0){
		$("#imgUpdate").hide();
	}else{
		$("#imgUpdate").show();
	}
}

// ==========================================
// 機能概要: 検索条件のCookie保存
// ==========================================
function asjSetCookie(){
    csSetCookie("SelectKensu",$("#selKensu").val());									//--- 表示件数
	csSetCookie("RdoSeteiTani",$("input[name=rdoSettingMode]:checked").val());          //--- 設定単位
	
	// 検索条件用hidden項目への値セット
	asjSethidItemsForSearch();
}

// ==========================================
// 機能概要: 検索条件用隠し項目設定
// ==========================================
function asjSethidItemsForSearch(){

	frmKensaku.hidHyojiKensu.value        = csGetCookie('SelectKensu');			//--- 表示件数
	frmKensaku.hidSetteiTani.value        = csGetCookie('RdoSeteiTani');		//--- 設定単位
	frmKensaku.hidSelGyotai.value         = frmKensaku.selGyotaiList.value;		//--- 業態
	frmKensaku.hidSelTenpo.value          = frmKensaku.selTenpoList.value;		//--- 店舗
	frmKensaku.hidSelHacchuBunrui.value   = frmKensaku.selHacchuBunruiList.value;	//--- 発注分類
	frmKensaku.hidSelShiire.value         = frmKensaku.selShiireList.value;		//--- 仕入先
	frmKensaku.hidSelDaiBunrui.value      = frmKensaku.selDaiBunruiList.value;	//--- 大分類
	frmKensaku.hidSelChuBunrui.value      = frmKensaku.selChuBunruiList.value;	//--- 中分類
	frmKensaku.hidSyokuzaiCd_From.value   = $("#txtSyokuzaiCD_From").val();		//--- 食材CDFrom
	if ($("input[name=rdoSearchSyokuzai_CodeType]:checked").val() == 1){
		frmKensaku.hidSyokuzaiCd_To.value = $("#txtSyokuzaiCD_To").val();		//--- 食材CDTo
	} else {
		frmKensaku.hidSyokuzaiCd_To.value = ''
	}
	frmKensaku.hidSyokuzaiCodeType.value  = $("input[name=rdoSearchSyokuzai_CodeType]:checked").val();	//--- 食材CD設定方法
	frmKensaku.hidSyokuzaiName.value      = $("#txtSyokuzaiName").val();								//--- 食材名称
	frmKensaku.hidSettei.value            = $("input[name=rdoSettei]:checked").val();					//--- 設定
}

// ==========================================
// 機能概要: 検索条件Cookie読込
// ==========================================
function asjLoadCookie(){

	var jRdoVal;
	
	//--- 表示件数
	jRdoVal = csGetCookie("SelectKensu");
	if (jRdoVal == ''){jRdoVal=10;}
	$("#selKensu").val(jRdoVal);

	//--- 価格設定単位
	jRdoVal = csGetCookie("RdoSeteiTani");
	if (jRdoVal == ''){jRdoVal=1;}
	$("input[name=rdoSettingMode]").val([jRdoVal]);
	//-- 検索条件のﾘｽﾄ表示制御（企業、業態、店舗）
	asjTaniChange(jRdoVal);		
	
	// --- 検索表示指定（食材コード）
	asjOnChangeCodeType($("input[name=rdoSearchSyokuzai_CodeType]:checked").val());
	
}

// ==========================================
// 機能概要: コマンドボタン押下
//			（検索実行、複写登録）
// ==========================================
 function asjPrepareExecute(vBtnMode){
//--- vBtnMode　1:検索実行、2:複写登録

	var jSetteiTani;		//--- 設定単位（1:企業単位、2:業態単位、3:店舗単位）
	
	//--- 画面ﾓｰﾄﾞ取得、設定

	if (vBtnMode == 1){
	
		frmKensaku.hidPageIndex.value = 0;
	
		//--- 設定単位の設定
		jSetteiTani = $("input[name=rdoSettingMode]:checked").val();

		//--- 入力チェック処理
		if (asjCheckKensaku()==false){return false;}

		// 検索条件のｸｯｷｰ保存
		asjSetCookie();
	}

	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjSetImgKensakuDisplay(0);		// 検索実行ボタン
	asjSetImgCopyDisplay(0);		// 複写登録ﾎﾞﾀﾝ
	if (vBtnMode == 1){
		asjSetImgUpdateDisplay(0);      // 更新ﾎﾞﾀﾝ
	}

	// Wait画像表示
	$("#Ajax_divWait").show();

	// Ajax処理開始（検索実行）
	asjExecute(vBtnMode, 1);
 }
 
// ==========================================
// 機能概要: 入力リセット実行
// ==========================================
function asjSearchMaster_Clear() {

	frmKensaku.reset();
	asjLoadCookie();	
}

// ==========================================
// 機能概要: 入力チェック
// ==========================================
function asjCheckKensaku(){

	//食材CDFrom
	if (asjCheckShokuzaiCode('txtSyokuzaiCD_From')==false){return false;}
	if ($("input[name=rdoSearchSyokuzai_CodeType]:checked").val() == 1){
		//食材CDTo
		if (asjCheckShokuzaiCode('txtSyokuzaiCD_To')==false){return false;}
		//大小チェック
		if (cfValidateNumCompare_ById('txtSyokuzaiCD_From', 'txtSyokuzaiCD_To')==false){return false;}
	}

	//食材名称
	//  SQL文チェック
	cfValidateSQL_ById('txtSyokuzaiName');
	//  桁数チェック
	if (cfValidateZenkakuLength_ById('txtSyokuzaiName', 50)==false){return false;}
	
	return true;
}

// ==========================================
// 機能概要: 入力チェック(食材CD)
// ==========================================
function asjCheckShokuzaiCode(vIdName){

	//全角⇒半角
	cfConvertToHankaku_ById(vIdName);
	//SQL文チェック
	cfValidateSQL_ById(vIdName);
	//食材CDチェック
	if (cfValidateIsSyokuzaiCd_ById(vIdName, '', true)==false){return false;}
	//桁数チェック
	if (cfValidateHankakuLength_ById(vIdName, 13)==false){return false;}

	return true;
}

// ==========================================
// 機能概要: 明細表示処理実行
// ==========================================
 function asjExecute(vBtnMode,vSearchTable){
//--- vBtnMode　		1:検索実行、2:複写登録、3:ページ遷移
//--- vSearchTable      1:初期検索、2:ページ遷移時
	
	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({timeout:180000, type:"GET"});

	if(vBtnMode != 2){

		//検索条件非表示
		$("#divKensaku").hide();
	
		//出力条件ボタン制御
		$("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TH %>");
		$("#idSearchLayer").attr("alt","出力条件を表示します");
		
		//複写登録からのページ遷移かどうかチェック
		var jPhase = 0;
		if (vBtnMode != 1){
			if ($("#idhidHyojiPhase").size!=0) {
				if ($("#idhidHyojiPhase").val()==1){
					jPhase = 1;
				}
			}
		}
		
		//パラメータ作成
		var jdataMap = {
			 hidSearchTable        : vSearchTable
			,hidPageIndex		   : frmKensaku.hidPageIndex.value
			,hidSearchTime         : frmKensaku.hidKensakuSearchTime.value
			,hidHyojiKensu		   : frmKensaku.hidHyojiKensu.value
			,hidSetteiTani		   : frmKensaku.hidSetteiTani.value
			,hidSelGyotai          : frmKensaku.hidSelGyotai.value
			,hidSelTenpo		   : frmKensaku.hidSelTenpo.value
			,hidSelHacchuBunrui    :  frmKensaku.selHacchuBunruiList.value
			,hidSelShiire		   : frmKensaku.hidSelShiire.value
			,hidSelDaiBunrui	   : frmKensaku.hidSelDaiBunrui.value
			,hidSelChuBunrui       : frmKensaku.hidSelChuBunrui.value
			,hidSyokuzaiCd_From	   : frmKensaku.hidSyokuzaiCd_From.value
			,hidSyokuzaiCd_To	   : frmKensaku.hidSyokuzaiCd_To.value
			,hidSyokuzaiCodeType   : frmKensaku.hidSyokuzaiCodeType.value
			,hidSyokuzaiName	   : EscapeSJIS(frmKensaku.hidSyokuzaiName.value)
            ,hidSettei             : frmKensaku.hidSettei.value
            ,hidPhase              : jPhase
		}
			
		if (jPhase == 0){
			jdataMap["hidCopySakiSetteiTani"]   = 0;
			jdataMap["hidCopySakiCd"]           = 0;
		} else {
			jdataMap["hidCopySakiSetteiTani"]   = $("#idhidCopySakiSetteiTani").val();
			jdataMap["hidCopySakiCd"]           = $("#idhidCopySakiCd").val();			
		}
				
		//ページ遷移時はワークテーブルに更新情報を登録する
		if (vSearchTable == 2){
		
			var jMax = $("#idhidUpdCnt").val() - 1;
			
			for (var jIdx=0; jIdx <= jMax; jIdx++){
				jdataMap["hidUpdateCode_" + jIdx]           = $("#idhidUpdCode_" + jIdx).val();
				jdataMap["hidUpdateHacchuShienKbn_" + jIdx] = $("#idhidUpdHacchuShienKbn_" + jIdx).val();
				jdataMap["hidUpdateTeiryosu_" + jIdx]       = $("#idhidUpdTeiryosu_" + jIdx).val();
				jdataMap["hidUpdateTeiryoNissu_" + jIdx]    = $("#idhidUpdTeiryoNissu_" + jIdx).val();
				jdataMap["hidUpdHacchuTen_" + jIdx]         = $("#idhidUpdHacchuTen_" + jIdx).val();
				jdataMap["hidUpdTekiseiZaikoSu_" + jIdx]    = $("#idhidUpdTekiseiZaikoSu_" + jIdx).val();
			}
			jdataMap["hidUpdateDataCnt"]    = $("#idhidUpdCnt").val();

		}
		
		//明細画面をｸﾘｱ
		$("#divMeisai").html('');
		
		$("#divMeisai").load
			(  "../tmfi50/meisai.asp"
			, jdataMap
			, function(text, status) {
				if (csjExecute_CallBack(text, status)){
					//ｺﾏﾝﾄﾞﾎﾞﾀﾝ使用可
					asjSetImgKensakuDisplay(1);  // 検索実行ﾎﾞﾀﾝ
					asjSetImgCopyDisplay(1);	 // 複写登録ﾎﾞﾀﾝ
					if ($("#idhidMeisaiRowIdx").val() > 0){
						asjSetImgUpdateDisplay(1);   // 更新ﾎﾞﾀﾝ
					} else {
						asjSetImgUpdateDisplay(0);   // 更新ﾎﾞﾀﾝ(エラー時)
					}
				}else{
					//ｺﾏﾝﾄﾞﾎﾞﾀﾝ
					asjSetImgKensakuDisplay(1);  // 検索実行ﾎﾞﾀﾝ
					asjSetImgCopyDisplay(1);	 // 複写登録ﾎﾞﾀﾝ
					asjSetImgUpdateDisplay(0);   // 更新ﾎﾞﾀﾝ(使用不可)
				}
				
			  }
			);
	}else{

		//複写登録画面をｸﾘｱ
		$("#divCopy").html('');
		
		$("#divCopy").load
			(  "../tmfi50/copy.asp"
			, {KitenDay           : $("#idSelect_Common_KitenDay").val()}
			, function(text, status) {
				if (csjExecute_CallBack(text, status)){
					//ｺﾏﾝﾄﾞﾎﾞﾀﾝ使用可
					asjSetImgKensakuDisplay(1);  // 検索実行ﾎﾞﾀﾝ
					asjSetImgCopyDisplay(1);	 // 複写登録ﾎﾞﾀﾝ
					cfOpenPopup("divCopy");
				}else{
					//ｺﾏﾝﾄﾞﾎﾞﾀﾝ使用可
					asjSetImgKensakuDisplay(1);  // 検索実行ﾎﾞﾀﾝ
					asjSetImgCopyDisplay(1);	 // 複写登録ﾎﾞﾀﾝ
				}
			}
			);
	}
}

// ==========================================
// 機能概要: ｺｰﾙﾊﾞｯｸ処理
// ==========================================
function csjExecute_CallBack(text, status) {

	// Wait画像非表示
	$("#Ajax_divWait").hide();
	if (!csSessionCheck_Ajax(text)) {
　　    return;
　　}

	if (status == "success") {
		// 通信成功
		return true;
	} else if (status == "timeout") {
		// ﾀｲﾑｱｳﾄ
		asToggleDivKensaku(false);
		asjSetTimeOutHtml();
		return false;
	} else {
		// 通信失敗
		$("#divMeisai").html('');
		alert(MSG_ERR010);
		return false;
	}

}

// ==========================================
// 機能概要: Ajaxﾀｲﾑｱｳﾄ時のｴﾗｰﾒｯｾｰｼﾞ表示
// ==========================================
function asjSetTimeOutHtml(){
var jHtml = '';
	jHtml = jHtml + '<table align="center" height="200px" width="100%">'
	jHtml = jHtml + '	<tr valign="center">'
	jHtml = jHtml + '		<td nowrap align="center">'
	jHtml = jHtml + '			<span class="forMessage">処理がタイムアウトになりました<br>時間をおいて再度実行してください</span>'
	jHtml = jHtml + '		</td>'
	jHtml = jHtml + '	</tr>'
	jHtml = jHtml + '</table>'
	$("#divMeisai").html(jHtml);
}

-->
</script>
<%
End Sub
%>