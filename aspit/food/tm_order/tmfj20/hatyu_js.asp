<!-- hatyu_js.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateJavascriptHtml_Hatyu()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Hatyu() 
'*  機能概要    : 発注入力項目制御設定画面のJavascriptを出力する
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 13.10.25 新規作成 by 安田
'*              : Rev 16.7.21  No.16_026 レスポンス対応（前週実績）by 藤本
'*              : Rev 21.12.6  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************

	'共通使用DIV
	Call csCommonDivHtml()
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
			case "imgCmdSearch":	// 『発注基本設定』（コマンド）
				// 処理モードをセット
				$("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_KIHON%>" );
				frmReload.submit();
				break;

			case "imgCmdHatyu":	// 『発注入力項目制御設定』（コマンド）
				// 処理モードをセット
				$("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_HATYU%>" );
				frmReload.submit();
				break;

			case "imgCmdSyukan":	// 『週間発注入力制御設定』（コマンド）
				// 処理モードをセット
				$("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_SYUKAN%>" );
				frmReload.submit();
				break;

			case "imgCmdUpdate":	// 『更新』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);

				//表示項目件数(右表)を取得
				var xintKensu = $("#tbodyHyojiKoumoku tr");

				//★表示項目件数0件
				if(xintKensu.length == 0){
					//★標準表示項目がある
					if ($("#hidHyojiListCnt").val() != 0){
						//確認メッセージ
    					if (!confirm("表示設定が全て解除されますがよろしいですか？")){break;}

					}else{
					//★標準表示項目が1つも設定されていない
						alert("更新データがありません。");
						break;
					}
				}else{
				//★表示項目を1以上選択している
					//★入力チェック(表示項目設定を行うときのみ)
					if($("img[name=imgBtnDokujiKoumoku]").css("display") == "none"){
						if (asCheckInput() == false) {break;}
					}

					//確認メッセージ(「更新してもよろしいですか?」)
    				if (!confirm(MSG_COMF003)){break;}
				}
				// 更新実行
				asMeisaiUpdate();
				break;

			//▽▼▽▼▽▼コマンドボタン以外のボタンの制御▽▼▽▼▽▼
			case "imgBtnSubAdd":	// 『追加』（ボタン）
				//警告メッセージ(標準表示項目画面時、追加ボタン押下)
				if($("img[name=imgBtnHyojunKoumoku]").css("display") == "none"){
					alert('「表示項目設定を行う」ボタンを押した後追加を行ってください。');
					break;}

				$("#hidHyoji_Num").val(0);										//表示順(連番)に初期値セット(空白)
				var intKoumokuId_tuika = $(this).attr("value");					//押下された追加ボタンのvalue値(項目ID)を取得
				asjChoiceColumn(intKoumokuId_tuika);							//追加処理
				break;
		
			case "imgBtnSubRemove":	// 『解除』（ボタン）
				var intKoumokuId = $(this).attr("value");						//押下された追加ボタンのvalue値(項目ID)を取得
				
				if($("#hidTekiyou_Gray").val() == intKoumokuId ){				//「グレーの表示項目は…」メッセージ表示判断
					$(".cell_gray_tekiyou").css("display","none");
				}
				$("#idBtnSubAdd_" + intKoumokuId).css("display","block");		//追加ボタン表示
				$("#idBtnSubAdd_" + intKoumokuId).attr("style", "vertical-align: middle;");
				$("#idTextSubAdd_" + intKoumokuId).css("display","none");		//済ラベル非表示
				$("#idSentakuRetu_" + intKoumokuId).remove();					//押下された解除ボタン行削除
				break;
		
			case "imgBtnRemoveAll":	// 『全て解除』（ボタン）
				$("img[name=imgBtnSubAdd]").css("display","block");				//追加ボタン表示
				$("img[name=imgBtnSubAdd]").attr("style", "vertical-align: middle;");
				$("label[name=textBtnSubAdd]").css("display","none");			//済ラベル非表示
	    		$("#tbodyHyojiKoumoku").empty();								//表示項目(右表)削除
	    		$(".cell_gray_tekiyou").css("display","none");
	    		break;

			case "imgBtnAddAll":	// 『全て追加』（ボタン）
				//警告メッセージ(標準表示項目画面時、追加ボタン押下)
				if($("img[name=imgBtnHyojunKoumoku]").css("display") == "none"){
					alert('「表示項目設定を行う」ボタンを押した後追加を行ってください。');
					break;
				}
				//右に1項目でもあったら判定
				var xintrightKensu = $("img[name=imgBtnSubRemove]");
				if(xintrightKensu.length > 0 ){
					if(!confirm("右に表示されている内容は全てクリアされますが、よろしいですか？")){break;} 
				}
				$("#hidHyoji_Num").val(1);										//表示順(連番)に初期値セット
				$("#tbodyHyojiKoumoku").empty();								//表示項目(右表)削除
	    		var intSumiCount = $("#hidKanouCount").val();					//表示可能項目(左表)件数取得
		    	for (var i = 0 ; i <= intSumiCount ; i++){
		    		var intSumiKoumokuId = $("#hidKanouCount_" + i ).val();		//項目ID取得
		    		asjChoiceColumn(intSumiKoumokuId);							//追加処理を呼び出す
		    	}
		    	
		    	$(".cell_gray_tekiyou").css("display","none");
	    		break;
	    		
	    	case "imgBtnHyojunKoumoku":	// 『標表示項目に戻す』（ボタン）
	    		//確認メッセージ
	    		if(!confirm("表示設定が全て解除されますがよろしいですか？")){break;} 
				asjHyojunHyojiKoumoku();

				$("#aspit_hyouji").css("display","block");		//※ASPITでの標準項目です。
				$(".cell_gray_tekiyou").css("display","none");
		    	break;

	    	case "imgBtnDokujiKoumoku":	// 『表示項目設定を行う』（ボタン）
				$("#tbodyHyojiKoumoku").empty();								//表示項目(右表)削除
	    		var intSumiCount = $("#hidKanouCount").val();					//表示可能項目(左表)件数取得
	    		$("#hidHyoji_Num").val(1);										//表示順(連番)に初期値セット

		    	for (var i = 0 ; i <= intSumiCount ; i++){
		    		var intHyojunCheck = $("#hidKanouHyojun_" + i).val();		//表示可能項目：標準表示項目取得				
		    		var intSumiKoumokuId = $("#hidKanouCount_" + i ).val();		//表示可能項目：項目ID取得
		    		
		    		if(intHyojunCheck == 1){
		    			asjChoiceColumn(intSumiKoumokuId);						//追加処理を呼び出す
					}
		    	}
		    	
		    	$("img[name=imgBtnDokujiKoumoku]").css("display","none");		//「表示項目設定」ボタン非表示
				$("img[name=imgBtnHyojunKoumoku]").css("display","block");		//「標準表示項目に戻す」ボタン表示
				$("img[name=imgBtnRemoveAll]").css("display","block");			//「全て解除」ボタン表示
	
				$("#aspit_hyouji").css("display","none");						//※ASPITでの標準項目です。						
	    		break;
	    	//△▲△▲△▲コマンドボタン以外のボタンの制御△▲△▲△▲
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	})
    
    
	// コマンドボタンの表示制御
	$("img[name=imgCmdSearch]").css("display", "block");
	$("img[name=imgCmdHatyu]").css("display", "block");	
	$("img[name=imgCmdSyukan]").css("display", "block");
	$("img[name=imgCmdUpdate]").css("display", "block");
	
	// コマンド部の横幅調整
	csSetCommandWidth();
	
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

<%
'************************************************************************
'*	JS関数名    : asCheckInput
'*	機能概要    : 表示項目の表示順入力チェック
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 13.10.25 新規作成 by 安田
'************************************************************************
%>
function asCheckInput(){
	var intSumiCount = $("#hidKanouCount").val();					//表示可能項目件数

	for (var i = 0 ; i <= intSumiCount ; i++){						
		var intHissuCheck 	 = $("#hidKanouHissu_" + i).val();		//表示可能項目：選択必須項目取得
		var intSumiKoumokuId = $("#hidKanouCount_" + i ).val();		//表示可能項目：項目ID取得

		if(intHissuCheck == 1){	
			//選択必須項目チェック
			if($("#idTextSubAdd_" + intSumiKoumokuId).css("display") == "none"){
				alert(cfReplaceMessage(MSG_ERR001, '選択必須項目'));
				return false;
			}
		}	
	}
	
	var xintKensu = $("img[name=imgBtnSubRemove]");
	for(var i = 0 ; i < xintKensu.length ; i++ ){
	 	xstrKoumokuId = xintKensu[i];
	 	xstrKoumokuId = $(xstrKoumokuId).attr("value");

		//ブランクチェック
		if (!cfValidateIsBlank_ById("txtHyojiNum_" + xstrKoumokuId,"表示順")){ return false; }
		//コードチェック(数字のみ許可)(xNum:最小値)
		if (!cfValidateIsCode_ById("txtHyojiNum_" + xstrKoumokuId,1)){ return false; }

	}
	
	
}

<%
'************************************************************************
'*  JS関数名    : asjChoiceColumn
'*  機能概要    : 『追加』・『全て追加』・『表示項目設定を行う』押下時共通処理
'*  引数        : vIdx：選択元項目ID
'*  備考        :
'*  更新履歴    : Rev 13.10.25 新規作成 by 安田
'*              : Rev 16.7.21  No.16_026 レスポンス対応（前週実績）by 藤本
'*              : Rev 21.12.6  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
%>
function asjChoiceColumn(vIdx) {

	//追加ボタン：非表示、済ラベル：表示
	$("#idBtnSubAdd_" + vIdx).css("display","none");
	$("#idTextSubAdd_" + vIdx).css("display","block");

	//追加ボタン押下された箇所のコピーを作る
	var xClone = $("#idSentakuGyo_" + vIdx).clone();
	
	//★標準表示項目★★選択表示項目★
	//削除
		xClone.find(".cell_sakujo").remove();
	
	//★tr★
	//idを設定
		xClone.find("tr").attr("id","idSentakuRetu_"+vIdx);
		
	//★★表示順★★
	//td内の子要素全て削除
		xClone.find(".cell_hyoujijun").empty();
	//テキストボックスを挿入
		xClone.find(".cell_hyoujijun").append("<input type='text'/>");
		xClone.find("input").attr("name","txtHyojiNum");
//2014/05/21 Upd Start
//		xClone.find("input").attr("maxlength","2");
		xClone.find("input").attr("maxlength","3");
//2014/05/21 Upd End
		xClone.find("input").attr("class","txtNum6");
		xClone.find("input").attr("id","txtHyojiNum_"+vIdx);
	//テキストボックスvalue値設定
		if($("#hidHyoji_Num").val() == 0){	//「追加」押下時(表示順テキストボックス：空白)
			xClone.find("input").attr("value","");
		}else{								//「全て追加」押下時,「表示項目設定を行う」押下時(表示順：連番[xintCount])
	 		var xintCount = parseInt($("#hidHyoji_Num").val());
	 		xClone.find("input").attr("value",xintCount * 10);
	 	
			$("#hidHyoji_Num").val(xintCount + 1);
		}
	//Classを変更(中央揃えに)
		xClone.find(".cell_hyoujijun").attr("class","cell_field cell_center");
		
	//★★項目★★
		xClone.find("span",".spanDescriptionLink").contents().unwrap();
		xClone.find(".img_construction").remove();

	//★★選択★★
	//td内の子要素全て削除
		xClone.find(".cell_Senteku").empty();
	//項目「選択」に解除ボタンを追加
		xClone.find(".cell_Senteku").append("<img name='imgBtnSubRemove'/>");	
	//解除ボタンに値セット
		xClone.find(".cell_Senteku").find("img").attr("class","img_center img_button");
		//xClone.find("img").attr("name", "imgBtnSubRemove");
		xClone.find(".cell_Senteku").find("img").attr("alt", "解除");
		xClone.find(".cell_Senteku").find("img").attr("src", "<% = G_CON_IMG_BTN_SUB_REMOVE %>");
		xClone.find(".cell_Senteku").find("img").attr("value", vIdx);
		xClone.find(".cell_Senteku").find("img").attr("style", "vertical-align: middle;");
	
	//最後の行に追加
	$("#tbodyHyojiKoumoku").append(xClone.children());
}


<%
'************************************************************************
'*  JS関数名    : asjHyojunHyojiKoumoku
'*  機能概要    : 『標準表示項目に戻す』押下時の処理
'*  引数        :
'*  備考        :
'*  更新履歴    : Rev 13.10.25 新規作成 by 安田
'*              : Rev 16.7.21  No.16_026 レスポンス対応（前週実績）by 藤本
'*              : Rev 21.12.6  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
%>
function asjHyojunHyojiKoumoku() {
	$("#tbodyHyojiKoumoku").empty();								// 表示項目(右表)削除
	$("img[name=imgBtnSubAdd]").css("display","block");				//「追加」ボタン		:表示
	$("img[name=imgBtnSubAdd]").attr("style", "vertical-align: middle;");
	$("label[name=textBtnSubAdd]").css("display","none");			//「済」ラベル			:非表示
	$("img[name=imgBtnDokujiKoumoku]").css("display","block");		//「表示項目設定」		:表示
	$("img[name=imgBtnHyojunKoumoku]").css("display","none");		//「標準表示項目に戻す」:非表示
	$("img[name=imgBtnRemoveAll]").css("display","none");			//「全て解除」			:非表示
	$("#hidHyoji_Num").val(1);										// 表示順(連番)に初期値セット
	var intSumiCount = $("#hidKanouCount").val();					// 表示可能項目全件数

	for (var i = 0 ; i <= intSumiCount ; i++){						
		var intHyojunCheck = $("#hidKanouHyojun_" + i).val();		//表示可能項目：標準表示項目取得
		var intSumiKoumokuId = $("#hidKanouCount_" + i ).val();		//表示可能項目：項目ID取得

		if(intHyojunCheck == 1){
			$("#idBtnSubAdd_" + intSumiKoumokuId).css("display","none");
			$("#idTextSubAdd_" + intSumiKoumokuId).css("display","block");

			//追加ボタン押下された箇所のコピーを作る
			var xClone = $("#idSentakuGyo_" + intSumiKoumokuId).clone();
			
			//★標準表示項目★★選択表示項目★
			//削除
			xClone.find(".cell_sakujo").remove();
			
			//項目「表示順」の数字、項目「選択」の「済」を削除
			//xClone.find("label").remove();
			
			//追加ボタン削除
			//xClone.find("img").empty();
			
			//★tr★
			//idを設定
			xClone.find("tr").attr("id","idSentakuRetu_"+intSumiKoumokuId);
			
			//★★表示順★★
			//idを追加
			xClone.find("label").attr("id","idHyoujijun_" + intSumiKoumokuId);
			xClone.find("label").attr("name","txtHyojiNum");
			
			 var xintCount = parseInt($("#hidHyoji_Num").val());
			xClone.find("label").text(xintCount);

			$("#hidHyoji_Num").val(xintCount+ 1);
			
			//★★項目★★
			xClone.find("span",".spanDescriptionLink").contents().unwrap();
			xClone.find(".img_construction").remove();
			
			//★★選択★★
			//td内の子要素全て削除
				xClone.find(".cell_Senteku").empty();
				
			//最後の行に追加
			$("#tbodyHyojiKoumoku").append(xClone.children());
		}
	}
}

<%
'************************************************************************
'*	JS関数名    : asMeisaiUpdate
'*	機能概要    : 更新処理(ajax)
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 13.10.25 新規作成 by 安田
'************************************************************************
%>
function asMeisaiUpdate() {
	// 明細Divをクリア
//	$("#divMeisai").html("");
	$("#divMeisai").hide();
	
	//表示項目(右表)表示順
	if($("img[name=imgBtnDokujiKoumoku]").css("display") == "none"){
		var xstrHyojijunList = new Array();
		afGamenSyutoku(xstrHyojijunList);
		var xstrHyojiNum_Id = xstrHyojijunList.join(",")
		var xintHyojunKoumokuFlug = 0;
	}else{
		var xstrHyojiNum_Id = 0;
		var xintHyojunKoumokuFlug = 1;
	}
		
	
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName      		: "<% = apstrLogName %>"
		 , strHyojijunList    :  xstrHyojiNum_Id
		 , intHyojunKoumokuFlug : xintHyojunKoumokuFlug

	}
	asDebugShowMap(xDataMap)
	$("#divMeisai").load
		(  "../tmfj20/hatyu_ajax_update.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiUpdate_CallBack(text, status);}
		);
}
function asMeisaiUpdate_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
			afShowMessage("<%= MSG_ERR001%>");
			$("img[name=imgCmdUpdate]").css("display", "none");
			break;
		default:	// 正常終了
			// 終了メッセージを表示
			afShowMessage($("#hidstrMessage").val());

			$("img[name=imgCmdUpdate]").css("display", "none");
			break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
	//	$("#divMeisai").html(text);
	//	$("#divMeisai").show();
		<%End If%>
	}

	// ajaxWait画面非表示化
	afAjaxWaitHide();
}


// ==========================================
// 機能概要: 画面に表示されている値の取得
// ==========================================
function afGamenSyutoku(xstrHyojijunList){
	var xstrKoumokuId;
	var xstrHyojijun;

	var xintKensu = $("img[name=imgBtnSubRemove]");
	for(var i = 0 ; i < xintKensu.length ; i++ ){
	 	xstrKoumokuId = xintKensu[i];
	 	xstrKoumokuId = $(xstrKoumokuId).attr("value");
		xstrHyojijun = $("#txtHyojiNum_" + xstrKoumokuId ).val();
		xstrHyojijun = ("000" + xstrHyojijun).slice(-3);
		xstrKoumokuId = ("00" + xstrKoumokuId).slice(-2);
			
		xstrHyojijunList.push(xstrHyojijun + xstrKoumokuId);
	}	


	//配列をソート
	xstrHyojijunList.sort(
		function(a,b){
    		if( a < b ) return -1;
        	if( a > b ) return 1;
        	return 0;
    	}
	);
}

// -->
</script>
<%
End Sub
%>
