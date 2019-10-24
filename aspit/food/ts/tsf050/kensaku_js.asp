<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asCreateJavascriptHtml_Layer1()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Pattern() 
'*  機能概要    : 食材検索設定画面(ﾚｲﾔｰ)のJavascriptを出力する
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 13. 2. 1 新規作成 by 安田
'*              : Rev 16.2.22  No.15_015 食材ステータス管理 画面遷移制御追加 by 末永
'************************************************************************
%>

<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>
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
			case "imgSubSearch":	// 『検索』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
				// クッキー値保存
				asjSetCookie();
				
				// 入力検索条件をチェック
				if (asCheckInput_Layer() == false) {break;};
				
				// 検索実行
				asLayerMeisaiSearch();
				break;

				break;
			case "imgSetting":	// 『設定』（コマンド）

				// 処理モードをセット
				var xIdx //インデックス(押下された行)
		        xIdx = $("img[name=imgSetting]").index(this); //インデックスをセット
				
				//設定処理
				afLineAddition(xIdx)
				
				break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	}).css("cursor","pointer");

	//検索条件部画像押下
	$("#idMinimize").live("click", function(){
		asChangeCommonRecipeHedderDisplay();
	})
})
<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>
// -->
</script>
<%
End Sub
%>

<%
Sub asCreateJavascriptHtml_Layer2()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Layer2() 
'*  機能概要    : 食材検索設定画面(ﾚｲﾔｰ)のJavascriptを出力する
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 13. 2. 1 新規作成 by 安田
'************************************************************************	

	'大分類セレクトボックスを利用
	Call csIncludeShokuzaiDaiBunruiSelectHeader_Param("idDaiBunruiSelector", apblnConst_DebugMode)
	'中分類セレクトボックスを利用
	Call csIncludeShokuzaiChuBunruiSelectHeader_Param("idChuBunruiSelector", apblnConst_DebugMode)
	'企業セレクトボックスを利用
	Call csIncludeKigyoSelectHeader_Param("idKigyoSelector2", apblnConst_DebugMode)
%>

<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>

$(function(){
	
  //食材コードのラジオボタン変更時処理
	$("input[name=rdoShokuzai]").click(asChangeSyokuzaiCodeShiteiMethod);
	
	//Cookie読込
	asjLoadCookie();

});

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>
<%
'************************************************************************
'*	JS関数名    : afLineAddition
'*	機能概要    : 親画面の明細追加処理
'*	引数        : vIdx:押下されたIndex
'*	備考        : 
'*  更新履歴    : Rev 14. 2. 1 新規作成 by 安田
'************************************************************************
%>
function afLineAddition(vIdx) {

	var xMIdx 	//追加する行取得
	xMIdx = 0;
	for (var i=0;i<6;i++){
		if ($("input[name=hidKoushin]").eq(i).val() == "9"){
			xMIdx = i;
			break;
		}
	}
	
	//==========================================
	//  仕入単価・店舗単価判断
	//==========================================
	
	//食材検索：本部売価
	var xHonbuBaika = $("input[name=hidKensaku_HonbuBaika]").eq(vIdx).val()
	
	//食材検索：店舗売価
	var xTenpoBaika = $("input[name=hidKensaku_TenpoBaika]").eq(vIdx).val()
	
	//【仕入単価】
	var xShiireTanka = xHonbuBaika
	//【店舗単価】
	var xTenpoTanka  = xTenpoBaika
	
	//■VM摘要FLG=1(VM_店舗仕入単価設定が設定されている場合)
	if ($("input[name=hidKensaku_VBTekiyouFLG]").eq(vIdx).val() == 1){
	<%'▼ログイン店舗=本部の場合
		If apintWkComType = CON_HONBU Then	%>
			//諸口=1または(相場品区分=2 かつ FC区分=0)の場合
			if ($("input[name=hidKensaku_Syokuti]").eq(vIdx).val() == 1 || ($("input[name=hidKensaku_SoubaKubun]").eq(vIdx).val() == 2 && $("input[name=hidFCKbn]").val() == "0")){
				//【仕入単価】:店舗売価 
				xShiireTanka = xTenpoBaika
			//FC区分=1の場合(店舗単価摘要区分がすでに設定されている場合)
			}else if ($("input[name=hidFCKbn]").val() == "1"){
			   //【店舗単価】:店舗売価
			   	 xTenpoTanka = xTenpoBaika
	  		}
	<%'▼ログイン店舗<>本部の場合
		Else %>
			//諸口=1または(相場品区分=2 かつ FC区分=0)の場合 
			if ($("input[name=hidKensaku_Syokuti]").eq(vIdx).val() == 1 || ($("input[name=hidKensaku_SoubaKubun]").eq(vIdx).val() == 2 &&$("input[name=hidFCKbn]").val() == "0")){
				//【仕入単価】:本部売価
				xTenpoTanka = xHonbuBaika
	  		}
	  <%End If%>
	//■VM摘要FLG<>1:VM_店舗仕入先単価設定が設定されていない場合
	}else{
	 <%'▼ログイン店舗=本部の場合
		If apintWkComType = CON_HONBU Then	%>
		   //諸口=1または(相場品区分=2 かつ FC区分=0)の場合
			if ($("input[name=hidKensaku_Syokuti]").eq(vIdx).val() == 1 || ($("input[name=hidKensaku_SoubaKubun]").eq(vIdx).val() == 2 && $("input[name=hidFCKbn]").val() == "0")){
				//【仕入単価】:本部売価
				xShiireTanka = xHonbuBaika
		 	//FC区分=1の場合
			}else if ($("input[name=hidFCKbn]").val() == "1"){
				//【店舗単価】:店舗売価
				xTenpoTanka = xTenpoBaika
			 	 }
	<%'▼ログイン店舗<>本部の場合
		Else%>
			//諸口=1または(相場品区分=2 かつ FC区分=0)の場合
			if ($("input[name=hidKensaku_Syokuti]").eq(vIdx).val() == 1 || ($("input[name=hidKensaku_SoubaKubun]").eq(vIdx).val() == 2 && $("input[name=hidFCKbn]").val() == "0")){
				//【仕入単価】:店舗売価 
				xTenpoTanka = xTenpoBaika
		  	}
		<%End If%>
	}
	
	if ($("input[name=hidKensaku_Syokuti]").eq(vIdx).val() == "1"){
		//諸口
		xShiireTanka = ""
		xTenpoTanka = ""
	}
	

	//==========================================
	//  隠し項目に追加
	//==========================================
	$("input[name=hidRowCnt]").eq(xMIdx).val(xMIdx + 1);                                                            <%'行番号%>
	$("input[name=hidZeiKbn]").eq(xMIdx).val($("input[name=hidKensaku_SyouhizeiKubun]").eq(vIdx).val());            <%'消費税区分%>
	$("input[name=hidKoushin]").eq(xMIdx).val($("input[name=hidUpdate_DataMode]").val());	                        <%'データフェーズ%>
	$("input[name=hidKigyoSyokuzaiCd]").eq(xMIdx).val($("input[name=hidKensaku_SyokuzaiCD]").eq(vIdx).val());	    <%'企業食材CD%>
	$("input[name=hidGyosyaSyokuzaiCd]").eq(xMIdx).val($("input[name=hidKensaku_GyosyaSyokuzaiCD]").eq(vIdx).val());<%'業者食材CD%>
	$("input[name=hidSyokuzaiNm]").eq(xMIdx).val($("input[name=hidKensaku_KigyoSyokuzaiName]").eq(vIdx).val());     <%'食材名%>
	$("input[name=hidKikakuNm]").eq(xMIdx).val($("input[name=hidKensaku_Kikaku]").eq(vIdx).val());	                <%'規格%>
	$("input[name=hidIrisu]").eq(xMIdx).val($("input[name=hidKensaku_HacchuIrisu]").eq(vIdx).val());	            <%'入数%>
	$("input[name=hidHattyuSu]").eq(xMIdx).val("0");	                                                            <%'発注数量%>
	$("input[name=hidSyukkaSu]").eq(xMIdx).val("0");	                                                            <%'出荷数量%>
	$("input[name=hidTani]").eq(xMIdx).val($("input[name=hidKensaku_HacchuTani]").eq(vIdx).val());	                <%'発注単位%>
	$("input[name=hidShiire]").eq(xMIdx).val("0");	                                                                <%'仕入数量%>
	$("input[name=hidShiireTani]").eq(xMIdx).val($("input[name=hidKensaku_ShiireTani]").eq(vIdx).val());	        <%'数量単位%>
	$("input[name=hidTanka]").eq(xMIdx).val(xShiireTanka);	                                                        <%'仕入単価%>
	$("input[name=hidTenpoTanka]").eq(xMIdx).val(xTenpoTanka);	                                                    <%'店舗仕入単価%>
	$("input[name=hidNomalTenpoTanka]").eq(xMIdx).val(xTenpoTanka);	                                                <%'店舗仕入単価(固定値用)%>
	$("input[name=hidTanka_M]").eq(xMIdx).val("0");	                                                                <%'売上単価(出荷情報用)%>
	$("input[name=hidTankaKbn]").eq(xMIdx).val($("input[name=hidKensaku_TenpoTankaTekiyouKubun]").eq(vIdx).val());	<%'店舗単価適用区分(単価設定)%>
	$("input[name=hidUpTanka]").eq(xMIdx).val($("input[name=hidKensaku_MotoTenpoBaika]").eq(vIdx).val());	            <%'店舗単価マスタ = 元店舗売価%>
	$("input[name=hidKingaku]").eq(xMIdx).val("0");                                                                 <%'仕入金額%>
	$("input[name=hidTenpoKingaku]").eq(xMIdx).val("0");                                                            <%'店舗仕入金額%>
	$("input[name=hidTenpoTanka_M]").eq(xMIdx).val("0");                                                            <%'店舗売上単価%>
	$("input[name=hidSoubaKbn]").eq(xMIdx).val($("input[name=hidKensaku_SoubaKubun]").eq(vIdx).val());              <%'相場品区分%>
	$("input[name=hidSyokuti]").eq(xMIdx).val($("input[name=hidKensaku_Syokuti]").eq(vIdx).val());                  <%'諸口区分%>
	$("input[name=hidTekiyoCd]").eq(xMIdx).val("0");                                                                <%'摘要CD%>
	$("input[name=hidTekiyoMongon]").eq(xMIdx).val("");	                                                            <%'摘要文言%>
	$("input[name=hidShokuzaiDel]").eq(xMIdx).val();	                                                            <%'食材削除判断ﾌﾗｸﾞ%>
	$("input[name=hidVMFLG]").eq(xMIdx).val($("input[name=hidKensaku_VBTekiyouFLG]").eq(vIdx).val());	   			<%'VB摘要FLG(VM単価の使用判断ﾌﾗｸﾞ)%>
	$("input[name=hidVMTanka]").eq(xMIdx).val($("input[name=hidKensaku_MotoTenpoBaika]").eq(vIdx).val());			<%'VM店舗売価%>
	$("input[name=hidVMTekiFlg]").eq(xMIdx).val($("input[name=hidKensaku_VMTenpoTankaTekiyouFlg]").eq(vIdx).val()); <%'店舗単価摘要ﾌﾗｸﾞ%>
	$("input[name=hidVMUPRt]").eq(xMIdx).val($("input[name=hidKensaku_UPRate]").eq(vIdx).val());	                <%'UP率%>
	$("input[name=hidVMUPKn]").eq(xMIdx).val($("input[name=hidKensaku_UPMoney]").eq(vIdx).val());	                <%'UP額%>
	$("input[name=hidVMHasuKbn]").eq(xMIdx).val($("input[name=hidKensaku_HasuSyoriKubun]").eq(vIdx).val());         <%'端数処理区分%>
	$("input[name=hidVMHsuketa]").eq(xMIdx).val($("input[name=hidKensaku_HasuKeta]").eq(vIdx).val());	            <%'端数桁数%>
	$("input[name=hidSyokuzaiID]").eq(xMIdx).val($("input[name=hidKensaku_SyokuzaiID]").eq(vIdx).val());	        <%'食材ID%>
	$("input[name=hidTankaHensyuFlg]").eq(xMIdx).val($("input[name=hidKensaku_TankaHensyuFlg]").eq(vIdx).val());	<%'単価編集Flg%>
	
	//==========================================
	//  親画面の仕入伝票画面明細部に食材を追加
	//==========================================

	//【食材名】
	$("font[name=fontSyokuzaiaName]").eq(xMIdx).text($("input[name=hidSyokuzaiNm]").eq(xMIdx).val());
	//【規格】
	<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
		$("font[name=fontKikaku]").eq(xMIdx).text($("input[name=hidKikakuNm]").eq(xMIdx).val());
	<%Else%>
		if($("input[name=hidKikakuNm]").eq(xMIdx).val() == ""){
			$("font[name=fontKikaku]").eq(xMIdx).text($("input[name=hidKikakuNm]").eq(xMIdx).val());
		}else{
			$("font[name=fontKikaku]").eq(xMIdx).text("【" + $("input[name=hidKikakuNm]").eq(xMIdx).val() + "】");
		}
	<%End If%>
	
	//【仕入数量】※新規登録の際は、仕入数量編集可
	$("input[name=txtShiireQuantity]").eq(xMIdx).val("");
	$("input[name=txtShiireQuantity]").eq(xMIdx).css("display","block");
	//【仕入単位】
	$("font[name=fontShiireTani]").eq(xMIdx).text($("input[name=hidShiireTani]").eq(xMIdx).val());
	
	//【仕入単価】
	xShiireTanka =  cfFmtPoint(xShiireTanka,2);  		//小数変換
	xShiireTanka = cfTextChgNumToStr(xShiireTanka,1);	//本部売価：3桁区切り
	//ラベル
	$("font[name=fontShiireTanka]").eq(xMIdx).text(xShiireTanka);
	//テキストボックス
	$("input[name=txtShiireTanka]").eq(xMIdx).val(xShiireTanka);
	
	//【店舗単価】
	xTenpoTanka =  cfFmtPoint(xTenpoTanka,2); 		//小数変換	
	xTenpoTanka = cfTextChgNumToStr(xTenpoTanka,1);	//3桁区切り
	//ラベル
	$("font[name=fontTenpoTanka]").eq(xMIdx).text(xTenpoTanka);
	$("input[name=txtTenpoTanka]").eq(xMIdx).val(xTenpoTanka);
	
	//【入数】
	$("font[name=fontIrisuu]").eq(xMIdx).text($("input[name=hidKensaku_HacchuIrisu]").eq(vIdx).val());
	//【発注数】
	$("font[name=fontHacchuSuu]").eq(xMIdx).text("0");
	//【発注単位】
	$("font[name=fontHacchuTani]").eq(xMIdx).text($("input[name=hidKensaku_HacchuTani]").eq(vIdx).val());
	//【食材ｺｰﾄﾞ】
	$("font[name=fontSyokuzaiCD]").eq(xMIdx).text($("input[name=hidKensaku_SyokuzaiCD]").eq(vIdx).val());
	//【金額】
	$("font[name=fontKingaku]").eq(xMIdx).text("0");
	//【店舗金額】
	$("font[name=fontTenpoKingaku]").eq(xMIdx).text("0");
	//以下の項目は、新規登録の際、表示されない項目
	//【摘要名称】
    //【摘要文言】
    
	<% 'ソフメリ項目の制御' %>
    <%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
	if( $("#hidSoftoMeritUseFlg").val() == "1" ){
	    $("img[name=imgJisshiDateCalender]").eq(xMIdx).css("display","inline");
	    $("input[name=hidJisshiDateY]").eq(xMIdx).val($("#idShiireYear").val());
	    $("input[name=hidJisshiDateM]").eq(xMIdx).val($("#idShiireMonth").val());
	    $("input[name=hidJisshiDateD]").eq(xMIdx).val($("#idShiireDay").val());
	    afJisshiDateLabelSet(xMIdx);
	    $("span[name=lblJisshiDate]").eq(xMIdx).css("display","inline");
	    $("select[name=selTeikyoTime]").eq(xMIdx).css("display","block");
	    $("input[name=txtShokusyu]").eq(xMIdx).css("display","block");
	    $("input[name=txtRyoriName]").eq(xMIdx).css("display","block");
    }
    <% End If %>

	
	//=========================================
	//端末別処理
	//=========================================	
	<%If cfEqDeviceType(G_CON_DEVICE_PC) Then
	'PC%>
		//親画面明細件数=MAX処理
		if(xMIdx==5){
			$("#imgDenpyoSyokuzaiTuika").css("display","none");
			$("#imgCloser").click();
		}
		
		//「単価修正する/しない」ラジオボタン判断(PC時のみ)
		afTankaSyuuseiJudge();

		
	<%ElseIf cfEqDeviceType(G_CON_DEVICE_IPHONE) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then
	'ｽﾏｰﾄﾌｫﾝ端末 %>
		//明細ブロックの表示
		$("div[name=CloneMoto]").eq(xMIdx).toggle(true);
		
		if($("input[name=hidTankaHensyuFlg]").eq(xMIdx).val() == "1"){
			<%If apintWkComType = CON_HONBU Then%>
			$("font[name=fontShiireTanka]").eq(xMIdx).css("display","none");
			$("input[name=txtShiireTanka]").eq(xMIdx).css("display","block");
			<%End If%>
			$("font[name=fontTenpoTanka]").eq(xMIdx).css("display","none");
			$("input[name=txtTenpoTanka]").eq(xMIdx).css("display","block");
		}else{
			<%If apintWkComType = CON_HONBU Then%>
				$("input[name=txtShiireTanka]").eq(xMIdx).css("display","none");
				$("font[name=fontShiireTanka]").eq(xMIdx).css("display","block");
			<%End If%>
			$("input[name=txtTenpoTanka]").eq(xMIdx).css("display","none");
			$("font[name=fontTenpoTanka]").eq(xMIdx).css("display","block");
		}
		
		//親画面明細件数=MAX処理
		if (xMIdx < 6-1) {
			return true;
		} else {
			cfSlidePage("divSearchPage_Syokuzai", "divDisplayAll", "right");
			//検索明細部リセット
			asjClearSubWin_Return()
			//追加ボタン：非表示
			$("#tblAddMeisaiRow").css("display","none");
		}
		
	<%Else
	'ﾀﾌﾞﾚｯﾄ端末%>
		//明細ブロックの表示
		$("tr[name=CloneMoto]").eq(xMIdx).toggle(true);
		
		if($("input[name=hidTankaHensyuFlg]").eq(xMIdx).val() == "1"){
			<%If apintWkComType = CON_HONBU Then%>
			$("font[name=fontShiireTanka]").eq(xMIdx).css("display","none");
			$("input[name=txtShiireTanka]").eq(xMIdx).css("display","block");
			<%End If%>
			$("font[name=fontTenpoTanka]").eq(xMIdx).css("display","none");
			$("input[name=txtTenpoTanka]").eq(xMIdx).css("display","block");
		}else{
			<%If apintWkComType = CON_HONBU Then%>
				$("input[name=txtShiireTanka]").eq(xMIdx).css("display","none");
				$("font[name=fontShiireTanka]").eq(xMIdx).css("display","block");
			<%End If%>
			$("input[name=txtTenpoTanka]").eq(xMIdx).css("display","none");
			$("font[name=fontTenpoTanka]").eq(xMIdx).css("display","block");
		}
		
		//親画面明細件数=MAX処理
		if (xMIdx < 6-1) {
			return true;
		} else {
			cfSlidePage("divSearchPage_Syokuzai", "divDisplayAll", "right");
			//検索明細部リセット
			asjClearSubWin_Return()
			//追加ボタン:非表示
			$("#tblAddMeisaiRow").css("display","none");
		}
	<%End If%>
}

<%
'************************************************************************
'*	JS関数名    : asChangeSyokuzaiCodeShiteiMethod
'*	機能概要    : 食材コード・指定方法の変更時処理
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 14. 2. 1 新規作成 by 安田
'************************************************************************
%>
function asChangeSyokuzaiCodeShiteiMethod() {
	var xMenuCodeShiteiMethod = $("input[name=rdoShokuzai]:checked").val();
	
	switch (xMenuCodeShiteiMethod) {
	
	//【値指定】【前方一致】
	case "0":
	case "2":

		$("#txtSyokuzaiCode_To").attr("disabled", "disabled");
		$("#txtSyokuzaiCode_To").addClass("txtDisabled");
		$("#txtSyokuzaiCode_To").val('');
	
		$("#txtSyokuzaiCode_From").show();
		$("#txtSyokuzaiCode").hide();
		
		break;
		
	//【範囲指定】
	case "3": 
		$("#txtSyokuzaiCode_To").removeAttr("disabled");
		$("#txtSyokuzaiCode_To").removeClass("txtDisabled");
		$("#txtSyokuzaiCode_To").val('');

		$("#txtSyokuzaiCode_From").show();
		$("#txtSyokuzaiCode").hide();
		break;
		
	//【複数指定】
	case "1": 
		$("#txtSyokuzaiCode_To").attr("disabled", "disabled");
		$("#txtSyokuzaiCode_To").addClass("txtDisabled");
		$("#txtSyokuzaiCode_To").val('');

		$("#txtSyokuzaiCode_From").hide();
		$("#txtSyokuzaiCode").show();
		
		break;
	}
}

<%
'************************************************************************
'*	JS関数名    : asCheckInput_Layer
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : 
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴	: Rev 14. 2. 1 新規作成 by 安田
'************************************************************************
%>
function asCheckInput_Layer(){
	//【食材コード】
	if ($("input[name=rdoShokuzai]:checked").val() == "1") {
		//複数指定	
		// 改行ごとに配列化して各要素に対してチェックを行う
		var xShokuzaiF =  $("#txtSyokuzaiCode").val()
		xShokuzaiF = xShokuzaiF.replace(/\r\n/g, ",");
		xShokuzaiF = xShokuzaiF.replace(/\r/g, ",");
		xShokuzaiF = xShokuzaiF.replace(/\n/g, ",");
		xShokuzaiF = xShokuzaiF.replace(",,", ",");	
	
		var xTempArray = xShokuzaiF.split(",");
		
		for (var i in xTempArray) {
			if (xTempArray[i] != "") {
				$("#hidSyokuzaiCodeTmp").val( $.trim(xTempArray[i]) );
				
				//桁数チェック
				if (!cfValidateHankakuLength_ById("hidSyokuzaiCodeTmp",13)) {
					$("#txtSyokuzaiCode").focus();
					return false;
				}
				
				//英数値チェック(かつ必須チェック)
				if (!cfValidateIsSyokuzaiCd_ById('hidSyokuzaiCodeTmp','食材コード',true)){
					$("#txtSyokuzaiCode").focus();
					return false;
				}

			} else {
				xTempArray.splice(i, 1);
			}
		}
		
		if (xTempArray.length > 50) {
			alert("50件まで指定可能です");
			$("#txtSyokuzaiCode").focus();
			return false;
		}
	} else {
	
		//英数値チェック
		if ( cfValidateIsSyokuzaiCd_ById('txtSyokuzaiCode_From','食材コードFrom',true)==false ){return false;}
	
		if ($("input[name=rdoShokuzai]:checked").val() == "3") {
		//範囲指定
			//英数値チェック
			if ( cfValidateIsSyokuzaiCd_ById('txtSyokuzaiCode_To','食材コードTo',true)==false ){return false;}
			// 大小比較チェック
			if (!(afValidateValCompare_ById('txtSyokuzaiCode_From', 'txtSyokuzaiCode_To'))) {return false;}
		}
	}
	
	//【食材名称】	
	//名称SQLチェック
	cfValidateSQL_ById('txtSyokuzaiNm');
	//桁数チェック
	//if (cfValidateZenkakuLength_ById('txtSyokuzaiNm', 50)==false){return false;}
	
	//【規格】
	//名称SQLチェック
	cfValidateSQL_ById('txtKikaku');
	//桁数チェック
	//if (cfValidateZenkakuLength_ById('txtKikaku', 50)==false){return false;}
	
	return true;
}

//機能概要 文字大小比較チェック
function afValidateValCompare_ById(xId1,xId2) {
	return afValidateValCompare_jQueryObj($("#"+xId1), $("#"+xId2))
}
function afValidateValCompare(xObj1,xObj2) {
	return afValidateValCompare_jQueryObj($(xObj1), $(xObj2))
}
function afValidateValCompare_jQueryObj($Obj1, $Obj2) {

	var xValue1=$Obj1.val();
	var xValue2=$Obj2.val();
	if (xValue1!="" && xValue2!=""){
		if (xValue1 > xValue2){
			alert("範囲指定が誤っています");
			csFocus($Obj1);
			return false;
		}
	}
	return true;
}
<%
'************************************************************************
'*	JS関数名    : aslayerMeisaiSearch
'*	機能概要    : 検索実行(ajax)
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 14. 2. 1 新規作成 by 安田
'*              : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'************************************************************************
%>
function asLayerMeisaiSearch() {
    // 明細Divをクリア
    $("#divLayerMessage1").hide();
    $("#divLayerMessage2").hide();
	$("#divDummyMeisaiLayer").html("");
	$("#divDummyMeisaiLayer").hide();
	$("#imgCmdConfirm").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	
	// Ajax実行
	//食材コード:複数選択時
	if($("input[name=rdoShokuzai]:checked").val() == 1){
		jShokuzaiF =  $("#txtSyokuzaiCode").val()
		jShokuzaiF = jShokuzaiF.replace(/\r\n/g, ",");
		jShokuzaiF = jShokuzaiF.replace(/\r/g, ",");
		jShokuzaiF = jShokuzaiF.replace(/\n/g, ",");
		jShokuzaiF = jShokuzaiF.replace(",,", ",");
		
	}else{
		//複数選択以外
		jShokuzaiF =  $("#txtSyokuzaiCode_From" ).val();
	}
	
	if ($("SELECT[name=selShiiresaki]").css("display") == "block"){
		var xShiiresakiCD = $("#idShiiresakiSelector option:selected").val()
	
	}else{
		var xShiiresakiCD = $("#idShiiresakiSelector").val()
	}

	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName      			: "<% = apstrLogName %>"
		, lngDaibunruiCD			: $("#idDaiBunruiSelector option:selected").val()
		, lngChubunruiCD			: $("#idChuBunruiSelector option:selected").val()
		, intrdoShokuzai	    	: $("input[name=rdoShokuzai]:checked").val()
		, strShokuzaiCdF	    	: jShokuzaiF
		, strShokuzaiCdT	    	: $("#txtSyokuzaiCode_To" ).val()
		, strSyokuzaiNm        		: afAjaxSearch_EscapeSJIS($("#txtSyokuzaiNm").val())
		, strKikaku       			: afAjaxSearch_EscapeSJIS($("#txtKikaku").val())
		, intToriatukaiSyokuzai 	: $("input[name=rdoToriatukaiSyokuzai]:checked" ).val()
		, intOrderBookTouroku 		: $("input[name=rdoOrderBookTouroku]:checked" ).val()
		, strHedderShiirebi			: $("#idShiireYear").val()+"/"+ $("#idShiireMonth").val()+"/"+$("#idShiireDay").val()
		, intHedderTenpo        	: $("input[name=hidTenpoIdx]").val()<%'店舗Index%>
		, lngHedderShiiresakiCD     : xShiiresakiCD
		, OnePageKensu				: $("#sel_MaxCount").val()
		, strKitenDay	 		 	: $("#idSelect_Common_KitenDay").val()
		, intFcMode			 	 	: $("#idSelect_Common_Mode").val()
		, lngSentakuKigyoCD			: $("input[name=hidSentakuKigyoCd]").val()
		, intFCKbn      			: $("input[name=hidFCKbn]").val()
	}
	asDebugShowMap(xDataMap, "asLayerMeisaiSearch")

	csAspitLoad({
	    selector   : "#divDummyMeisaiLayer"
        ,name       : "aslayerMeisaiSearch"
        ,url        : "../tsf050/kensaku_ajax_search.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            switch (responseText) {
                case 'err':	// エラー
                    afShowMessage_Layer("<%= MSG_ERR057%>");
                    break;
                case 'timeout': // タイムアウト
                    afShowMessage_Layer("<%= MSG_ERR001%>");
                    break;
                case 'data_none':	// 検索データ無し
                    $("#divLayerMessage1").show();
                    $("#divLayerMessage2").show();
                    $("#imgCmdConfirm").show();
                    break;
                default:	// 正常終了
                    // 明細Divを表示化
                    $("#divDummyMeisaiLayer").show();
                    break;
            }
	    }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            // ajaxエラー
            afShowMessage_Layer("<%= MSG_ERR057%>");
            <%If apblnConst_DebugMode Then%>
            // エラー内容をHTML表示
            $("#divDummyMeisaiLayer").html(responseText);
            $("#divDummyMeisaiLayer").show();
            <%End If%>   
	    }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            // 検索条件入力部表示化
            asSetHedderDisplay(1);
	
            // ajaxWait画面非表示化
            afAjaxWaitHide();
	    }
    });

}

<%
'************************************************************************
'*  JS関数名    : asPageMove
'*  機能概要    : 明細部のページ遷移時の実行処理（ajax画面更新）
'*  引数        : vObj : ページ遷移アクション起点オブジェクト
'*	備考        : 
'*  更新履歴    : Rev 14. 2. 1 新規作成 by 安田
'************************************************************************
%>
function asPageMove(vObj) {
    var xintPageHoukou;
	var xlngRcdNumber = $("#hidRcdNumber").val();
	
	switch (vObj.id) {
	case "imgPagePrev2":
		xintPageHoukou = 1;
		xlngRcdNumber = ($("#hidMaxCount").val() - 0) * (-1);
		break;
	case "imgPagePrev":
		xintPageHoukou = 2;
		break;
	case "selPage":
		xintPageHoukou = 1;
		xlngRcdNumber = ($("#hidMaxCount").val() - 0) * (vObj.value - 2);
		break;
	case "imgPageNext":
		xintPageHoukou = 1;
		break;
	case "imgPageNext2":
		xintPageHoukou = 1;
		xlngRcdNumber = ($("#hidMaxCount").val() - 0) * ($("#hidPageMax").val() - 2);
		break;
	}
	// divMeisaiへのAjax呼出
	var xDataMap = {
		 intPageHoukou       			: xintPageHoukou
		 , lngRcdNumber        			: xlngRcdNumber
		 , strLogName      				: "<% = apstrLogName %>"
		 , OnePageKensu	        		: $("#hidMaxCount").val()		 
		 , lngDaibunruiCD 				: $("#hidDaibunruiCD").val()
		 , lngChubunruiCD 				: $("#hidChubunruiCDr").val()
		 , intrdoShokuzai 				: $("#hidrdoShokuzai").val()
		 , strShokuzaiCdF 				: $("#hidShokuzaiCdF").val()
		 , strShokuzaiCdT 				: $("#hidShokuzaiCdT").val()
		 , strSyokuzaiNm 				: afAjaxSearch_EscapeSJIS($("#histrSyokuzaiNm").val())
		 , strKikaku 					: afAjaxSearch_EscapeSJIS($("#hidKensakuHedderKikaku").val())
		 , intToriatukaiSyokuzai 		: $("#hidToriatukaiSyokuzai").val()
		 , intOrderBookTouroku 			: $("#hidOrderBookTouroku").val()
		 , strHedderShiirebi 			: $("#hidHedderShiirebi").val()
		 , intHedderTenpo 				: $("#hidHedderTenpo").val()
		 , lngHedderShiiresakiCD 		: $("#hidHedderShiiresakiCD").val()
		 , strKitenDay	 		 		: $("#idSelect_Common_KitenDay").val()
		 , intFcMode			 	 	: $("#idSelect_Common_Mode").val()
		 , lngSentakuKigyoCD			: $("input[name=hidSentakuKigyoCd]").val()
		 , intFCKbn      				: $("input[name=hidFCKbn]").val()
	}
	asReDisplay(xDataMap);
}
<%
'************************************************************************
'*  JS関数名    : asReDisplay
'*  機能概要    : divMeisaiの再表示（ajax画面更新）
'*  引数        : vDataMap : キーと値の組み合わせデータ
'*  備考        : 
'*  更新履歴    : Rev 14. 2. 1 新規作成 by 安田
'*              : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'************************************************************************
%>
function asReDisplay(vDataMap) {
	// 明細Divをクリア
	$("#divDummyMeisaiLayer").html("");
	$("#divDummyMeisaiLayer").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	asDebugShowMap(vDataMap, "asLayerMeisaiSearch")
    // Ajax実行
	csAspitLoad({
	    selector   : "#divDummyMeisaiLayer"
        ,name       : "asReDisplay"
        ,url        : "../tsf050/kensaku_ajax_search.asp"
        ,data       : vDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            switch (responseText) {
                case 'err':	// エラー
                    afShowMessage_Layer("<%= MSG_ERR057%>");
                    break;
                case 'timeout': //タイムアウト
                    afShowMessage_Layer("<%= MSG_ERR001%>");
                    break;
                case 'data_none':	// 検索データ無し
                    afShowMessage_Layer("<%= MSG_INF007%>");
                    break;
                default:	// 正常終了
                    // 明細Divを表示化
                    $("#divDummyMeisaiLayer").show();
                    break;
            }
	    }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            // ajaxエラー
            afShowMessage_Layer("<%= MSG_ERR057%>");
            <%If apblnConst_DebugMode Then%>
            // エラー内容をHTML表示
            $("#divDummyMeisaiLayer").html(responseText);
            $("#divDummyMeisaiLayer").show();
            <%End If%>
	    }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            // ajaxWait画面非表示化
            afAjaxWaitHide();
	    }
    });
}

<%
'************************************************************************
'*	Javascript関数名: asjClearSubWin
'*	機能概要		: クリア押下時の処理
'*	引数			: 
'*	備考			:
'*	更新履歴		: Rev 14. 2. 1 新規作成 by 安田
'************************************************************************
%>
function asjClearSubWin() {
	if (confirm(MSG_COMF016)) {
        <%'リセット処理 %>
        
		//大分類・中分類
		ag_idDaiBunruiSelector = "0"
		ag_idDaiBunruiSelector_InitFlag = true;
		cfLoadSelect_idDaiBunruiSelector();
		
		$("#txtSyokuzaiCode_From").val("");				//食材CDFrom
		$("#txtSyokuzaiCode_To").val("");				//食材CDTo
		$("#txtSyokuzaiCode").val("");                  //複数食材CD
		$("#txtSyokuzaiNm").val("");					//食材名称
		$("#txtKikaku").val("");						//規格
		
		//明細部非表示
		$("#divSyokuzaiMeisai").hide();
		$("#divLayerMessage1").hide();
		$("#divLayerMessage2").hide();
		// 検索条件入力部表示化
		asSetHedderDisplay(0);
		
		//Cookieの読み込み
		asjLoadCookie();
	}
}

<%
'************************************************************************
'検索条件Cookie読込・保存
'************************************************************************
%>

// ==========================================
// 機能概要: 検索条件Cookie読込
// ==========================================
function asjLoadCookie(){
	var xValue;

	//▼表示件数
	xValue = csGetCookie("tsf050Hyouji");
	if (xValue == "" || xValue == "undefined") {
		xValue = "10";
	}
	$("#sel_MaxCount").val(xValue);
	
	//▼食材コード(ラジオボタン)
	xValue = csGetCookie("tsf050SyokuzaiCD");
	if (xValue == "" || xValue == "undefined") {
		xValue = "0";
	}
	frmSyokuzaiSearch.rdoShokuzai[xValue].click();
	
	//▼取扱食材
	xValue = csGetCookie("tsf050ToriatukaiSyokuzai");
	if (xValue == "" || xValue == "undefined") {
		xValue = "0";
	}
	frmSyokuzaiSearch.rdoToriatukaiSyokuzai[xValue].click();
	
	//▼ｵｰﾀﾞｰﾌﾞｯｸ登録状況
	xValue = csGetCookie("tsf050OrderbookTouroku");
	if (xValue == "" || xValue == "undefined") {
		xValue = "0";
	}
	frmSyokuzaiSearch.rdoOrderBookTouroku[xValue].click();

}

// ==========================================
// 機能概要: 検索条件のCookie保存
// ==========================================
function asjSetCookie(){
	csSetCookie("tsf050Hyouji", $("#sel_MaxCount").val());	//表示件数
	csSetCookie("tsf050SyokuzaiCD",$("input[name=rdoShokuzai]:checked").val());	//食材コード
	csSetCookie("tsf050ToriatukaiSyokuzai",$("input[name=rdoToriatukaiSyokuzai]:checked").val());	//取扱食材
	csSetCookie("tsf050OrderbookTouroku",$("input[name=rdoOrderBookTouroku]:checked").val());	//ｵｰﾀﾞｰﾌﾞｯｸ登録状況
}

<%'【▼ﾀﾌﾞﾚｯﾄ/ｽﾏｰﾄﾌｫﾝ処理】▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼%>

//=======================================================================
//  機能概要      : 共通ﾚｼﾋﾟﾍｯﾀﾞｰ開閉ﾎﾞﾀﾝｸﾘｯｸ処理
//=======================================================================
function asChangeCommonRecipeHedderDisplay(){
	if (document.getElementById('divHedderOpenClose').style.display == 'none'){
		//表示させる
		asSetHedderDisplay(0);
	}else{
		//非表示にする
		asSetHedderDisplay(1);
	}
}

//=======================================================================
//  機能概要      : 明細部ﾍｯﾀﾞｰ表示･非表示切替
//=======================================================================
function asSetHedderDisplay(vFlg){
	switch(vFlg){
		case 0:
			$("#divHedderOpenClose").show();
			//画像はOPENの画像に
			$("#idMinimize").attr("src","<%=G_CON_IMG_BTN_MINIMIZE_BLACK%>");
			break;
		case 1:
			$("#divHedderOpenClose").hide();
			//画像はOPENの画像に
			$("#idMinimize").attr("src","<%=G_CON_IMG_BTN_MAXIMIZE_BLACK%>");
			break;
	}
}

// =====================================================
// 機能概要:ﾀﾌﾞﾚｯﾄ、ｽﾏｰﾄﾌｫﾝの食材検索画面javascript
// =====================================================

// 元のページに戻る
function cfSearchSyokuzai_Return() {
	cfSlidePage("divSearchPage_Syokuzai", "divDisplayAll", "right");
}

<%
'************************************************************************
'*	Javascript関数名: asjClearSubWin_Return
'*	機能概要		: 食材検索から戻る押下時の処理
'*	引数			: 
'*	備考			:
'*	更新履歴		: Rev 14. 2. 1 新規作成 by 安田
'************************************************************************
%>
function asjClearSubWin_Return() {
    <%'リセット処理 %>
        
	//大分類・中分類
	ag_idDaiBunruiSelector = "0"
	ag_idDaiBunruiSelector_InitFlag = true;
	cfLoadSelect_idDaiBunruiSelector();
		
	$("#txtSyokuzaiCode_From").val("");				//食材CDFrom
	$("#txtSyokuzaiCode_To").val("");				//食材CDTo
	$("#txtSyokuzaiNm").val("");					//食材名称
	$("#txtKikaku").val("");						//規格
		
	//明細部非表示
	$("#divSyokuzaiMeisai").hide();
	
	//Cookieの読み込み
	asjLoadCookie();
}

<%'▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲%>
// -->
</script>
<%
End Sub
%>