<!-- jouken_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Jouken()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Jouken() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'*				: Rev 15.2.11 在庫照会からの遷移機能追加 by  末永
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
    
    '科目セレクトボックスを利用
	'Call csIncludeKamokuSelectHeader_Param2("idKensakuFurikaeMotoKamokuSelector", apblnConst_DebugMode)'検索-振替元科目セレクト
	'Call csIncludeKamokuSelectHeader_Param2("idKensakuFurikaeSakiKamokuSelector", apblnConst_DebugMode)'検索-振替先科目セレクト
	
	'店舗セレクトボックスを利用
	'Call csIncludeTenpoSelectHeader_Param("idKensakuFurikaeMotoTenpoSelector", apblnConst_DebugMode)'検索-振替元店舗セレクト
	'Call csIncludeTenpoSelectHeader_Param("idKensakuFurikaeSakiTenpoSelector", apblnConst_DebugMode)'検索-振替先店舗セレクト
	
	'部門セレクトボックスを利用
	'Call csIncludeBumonSelectHeaderAll_Param("idKensakuFurikaeMotoBumonSelector", apblnConst_DebugMode)'検索-振替元部門セレクト
	'Call csIncludeBumonSelectHeaderAll_Param("idKensakuFurikaeSakiBumonSelector", apblnConst_DebugMode)'検索-振替先部門セレクト

	'店舗検索レイヤーを利用
	'Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)
	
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
			case "imgCmdSearch":	// 『検索実行』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
				// 検索結果エリア初期化
				//$("#idKensakuKekka").html("");
				
				// クッキー値保存
				csSetCookie("selFurikaeDenpyouKensakuKensu", $("#idSelKensu").val()); // 表示件数
				csSetCookie("rdoFurikaeDenpyouKensakuInputType", $("input[name=rdoHyoujijun]:checked").val()); //表示順
				
				// 入力検索条件をチェック
				if (asCheckInput() == false) {break;};
				
				// 検索実行
				asJoukenSearch();
				asSetKensakuDisplay(0);
				
				break;
				
			case "imgCmdInsert":	// 『新規登録』
				// 処理モードをセット
				$("#hidPhase").val( "<%= P_CON_SHORI_MODE_MEISAI%>" );
				frmReload.submit();
				break;

		    case "imgJoukenReset":  // 『入力リセット』
		        csSetCookie("TGF430PageNumber", $("#selPage").val());
		        csSetCookie("TGF430HyojiNumber", $("#selMeisai_MaxCount").val());
		        asKensakuJoukenReset();
		        afGetKensakuYoubiFrom();
		        afGetKensakuYoubiTo();
		        
				break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	})

	$(".forLinkText").live("click", function(){
		
		var xName = $(this).attr("name");
		switch (xName) {

			case "linkFurikaeDenpyouMeisai":
				// 検索した振替伝票番号をクリックした際の処理
				
				csSetCookie("FurikaeDenpyouLastRecNumber", $("#hidRcdNumber").val()); // レコード位置
				csSetCookie("FurikaeDenpyouLastMaxCount", $("#selMeisai_MaxCount").val());  //Maxカウント
				
				$("#hidPhase").val( "<%= P_CON_SHORI_MODE_MEISAI%>" );
				$("#hidDenpyouBangou").val($(this).text());
				
				frmReload.submit();
				break;
				
		}
		
	});
	

	if ("<%= apintDefault_ShoriMode %>" == 0){

	    var xParam = "Shokuzai";
        asChangeCodeShiteiMethod(xParam)
        xParam = "Menu";
        asChangeCodeShiteiMethod(xParam)
    }
	
	//asKensakuJoukenReset();
	
	// 表示件数の初期値設定
	<%' 表示件数 %>
	//var xValue = asGetCookieWithDefault("selFurikaeDenpyouKensakuKensu", "<%= P_CON_SEL_COUNT_DEFAULT %>");
	//$("#idSelKensu").val(xValue);
	<%' 生産数入力方法 %>
	//xValue = asGetCookieWithDefault("rdoFurikaeDenpyouKensakuInputType", "<% = P_CON_RAD_SORT_DEFAULT %>");
	//$("input[name=rdoHyoujijun]").val([xValue]);
	
	
	// 検索-食材コードのラジオボタン変更時処理
	$("input[name=rdoShokuzai]").live("click",function(){
	        var xParam = "Shokuzai";
	        asChangeCodeShiteiMethod(xParam)
	        });
	// 検索-メニューコードのラジオボタン変更時処理
	$("input[name=rdoMenu]").live("click",function(){
	        var xParam = "Menu";
	        asChangeCodeShiteiMethod(xParam)
	        });
	
    
	// コマンドボタンの表示制御
	//alert('【tgf430】コマンドボタンの表示制御を行います');
    $("img[name=imgCmdSearch]").css("display", "block");
    $("img[name=imgCmdInsert]").css("display", "block");
	
	// コマンド部の横幅調整
	//alert('【tgf430】コマンドボタン表示レイヤーの横幅調整を行います');
	csSetCommandWidth();
	
	// 曜日取得処理実行
	afGetKensakuYoubiFrom();
	afGetKensakuYoubiTo();
	
	if ("<%= apintDefault_ShoriMode %>" == 2){
	    asSetKensakuDisplay(0);
	    // 作成日時がクッキーから取得できたらその作成日時のWTの情報を表示する
	    var xValue = asGetCookieWithDefault("FDLSTime", "");
//alert("通過：クッキーに保存した検索条件セット処理スタート");
        // 検索条件をクッキーから取得し要素へセット
        var xFurikaeYFromTxt = asGetCookieWithDefault("FDLSFurikaeYFromTxt", ""); // 振替年（From）テキスト
        var xFurikaeYFromSel = asGetCookieWithDefault("FDLSFurikaeYFromSel", ""); // 振替年（From）セレクトボックス
        var xFurikaeMFromSel = asGetCookieWithDefault("FDLSFurikaeMFromSel", ""); // 振替月（From）セレクトボックス
        var xFurikaeDFromSel = asGetCookieWithDefault("FDLSFurikaeDFromSel", ""); // 振替日（From）セレクトボックス
		if ("<%= Trim(CStr(Session("ComType"))) %>" == "1" ){
	        $("#idSelKensakuYearFrom").val(xFurikaeYFromTxt);
		} else {
		    $("#idSelKensakuYearFrom").val(xFurikaeYFromSel);
		}
        $("#idSelKensakuMonthFrom").val(xFurikaeMFromSel);
        $("#idSelKensakuDayFrom").val(xFurikaeDFromSel).trigger('selected');
        
        var xFurikaeYToTxt = asGetCookieWithDefault("FDLSFurikaeYToTxt", ""); // 振替年（To）テキスト
        var xFurikaeYToSel = asGetCookieWithDefault("FDLSFurikaeYToSel", ""); // 振替年（To）セレクトボックス
        var xFurikaeMToSel = asGetCookieWithDefault("FDLSFurikaeMToSel", ""); // 振替月（To）セレクトボックス
        var xFurikaeDToSel = asGetCookieWithDefault("FDLSFurikaeDToSel", ""); // 振替日（To）セレクトボックス
		if ("<%= Trim(CStr(Session("ComType"))) %>" == "1" ){
	        $("#idSelKensakuYearTo").val(xFurikaeYToTxt);
		} else {
			$("#idSelKensakuYearTo").val(xFurikaeYToSel);
        }
        $("#idSelKensakuMonthTo").val(xFurikaeMToSel);
        $("#idSelKensakuDayTo").val(xFurikaeDToSel).trigger('selected');

        var xFurikaeBikou = asGetCookieWithDefault("FDLSFurikaeBikou", ""); // 備考

        $("#idKensakuBikou").val(xFurikaeBikou);


        var xFurikaeShokuzaiCodeFrom = asGetCookieWithDefault("FDLSFurikaeShokuzaiCodeFrom", ""); // 食材コード（From）
        var xFurikaeShokuzaiCodeTo = asGetCookieWithDefault("FDLSFurikaeShokuzaiCodeTo", ""); // 食材コード（To）
        var xFurikaeShokuzaiCodeTxt = asGetCookieWithDefault("FDLSFurikaeShokuzaiCodeTxt", ""); // 食材コード（複数指定）
        var xFurikaeRdoShokuzai = asGetCookieWithDefault("FDLSFurikaeRdoShokuzai", ""); // 食材コード指定方法※ラジオボタン
        var xFurikaeShokuzaiNm = asGetCookieWithDefault("FDLSFurikaeShokuzaiNm", ""); // 食材名称

        $("#txtShokuzaiCode_From").val(xFurikaeShokuzaiCodeFrom);
        $("#txtShokuzaiCode_To").val(xFurikaeShokuzaiCodeTo);
        $("#txtShokuzaiCode").val(xFurikaeShokuzaiCodeTxt);
        $("input[name=rdoShokuzai]").val([xFurikaeRdoShokuzai]);
        $("#idShokuzaiNm").val(xFurikaeShokuzaiNm);

        var xFurikaeMenuCodeFrom = asGetCookieWithDefault("FDLSFurikaeMenuCodeFrom", ""); // メニューコード（From）
        var xFurikaeMenuCodeTo = asGetCookieWithDefault("FDLSFurikaeMenuCodeTo", ""); // メニューコード（To）
        var xFurikaeMenuCodeTxt = asGetCookieWithDefault("FDLSFurikaeMenuCodeTxt", ""); // メニューコード（複数指定）
        var xFurikaeRdoMenu = asGetCookieWithDefault("FDLSFurikaeRdoMenu", ""); // メニューコード指定方法※ラジオボタン
        var xFurikaeMenuNm = asGetCookieWithDefault("FDLSFurikaeMenuNm", ""); // メニュー名称
        
        $("#txtMenuCode_From").val(xFurikaeMenuCodeFrom);
        $("#txtMenuCode_To").val(xFurikaeMenuCodeTo);
        $("#txtMenuCode").val(xFurikaeMenuCodeTxt);
        $("input[name=rdoMenu]").val([xFurikaeRdoMenu]);

        $("#idMenuNm").val(xFurikaeMenuNm);


        var xFurikaeDenpyouBangou = asGetCookieWithDefault("FDLSFurikaeDenpyouBangou", ""); // 伝票番号

        $("#idDenpyouBangou").val(xFurikaeDenpyouBangou);

        var xFurikaeMKS = asGetCookieWithDefault("FDLSFurikaeMKS", ""); // 振替元科目Index
        var xFurikaeMTS = asGetCookieWithDefault("FDLSFurikaeMTS", ""); // 振替元店舗Index
        var xFurikaeMBS = asGetCookieWithDefault("FDLSFurikaeMBS", ""); // 振替元部門Index
        
        $("#idKensakuFurikaeMotoTenpoSelector_InitValue").val(xFurikaeMTS);
        $("#idKensakuFurikaeMotoKamokuSelector_InitValue").val(xFurikaeMKS);
        $("#idKensakuFurikaeMotoBumonSelector_InitValue").val(xFurikaeMBS);

        var xFurikaeSKS = asGetCookieWithDefault("FDLSFurikaeSKS", ""); // 振替先科目Index
        var xFurikaeSTS = asGetCookieWithDefault("FDLSFurikaeSTS", ""); // 備考先店舗Index
        var xFurikaeSBS = asGetCookieWithDefault("FDLSFurikaeSBS", ""); // 振替先部門Index
        
        $("#idKensakuFurikaeSakiKamokuSelector_InitValue").val(xFurikaeSKS);
        $("#idKensakuFurikaeSakiTenpoSelector_InitValue").val(xFurikaeSTS);
        $("#idKensakuFurikaeSakiBumonSelector_InitValue").val(xFurikaeSBS);
     
	    var xPageNumber = asGetCookieWithDefault("FurikaeDenpyouLastRecNumber",5);  //5件ずつ表示時
		var xPageMaxCount = asGetCookieWithDefault("FurikaeDenpyouLastMaxCount", 5);
		
		var xHyojijun = asGetCookieWithDefault("rdoFurikaeDenpyouKensakuInputType",1)   //表示順
		$("input[name=rdoHyoujijun]").val([xHyojijun]);
		
		var xParam = "Shokuzai";
		//入力値は消さない
        asChangeCodeShiteiReturnMethod(xParam)
        xParam = "Menu";
        asChangeCodeShiteiReturnMethod(xParam)
	    
	    if (xValue != ""){
	        asPageMoveReturn(xPageNumber,xPageMaxCount,xHyojijun);
	    }
	    
	    
	}
    
    if ( $("#hidTransitFlag").val() == 1 ) {
		var xFrom = $("#hidFurikaebiFrom").val();
		var xTo = $("#hidFurikaebiTo").val();
		$("#idSelKensakuYearFrom").val(xFrom.substring(0,4))
		$("#idSelKensakuMonthFrom").val(xFrom.substring(5,7))
		$("#idSelKensakuDayFrom").val(xFrom.substring(8,10))

		$("#idSelKensakuYearTo").val(xTo.substring(0,4))
		$("#idSelKensakuMonthTo").val(xTo.substring(5,7))
		$("#idSelKensakuDayTo").val(xTo.substring(8,10))
		afGetKensakuYoubiFrom();
		afGetKensakuYoubiTo();
	    $("#idKensakuFurikaeMotoTenpoSelector_InitValue").val($("#hidMotoTenpo_Idx").val());
	    $("#idKensakuFurikaeSakiTenpoSelector_InitValue").val($("#hidSakiTenpo_Idx").val());
	
		$("#idKensakuFurikaeMotoBumonSelector_InitValue").val($("#hidMotoBumon").val());
		$("#idKensakuFurikaeSakiBumonSelector_InitValue").val($("#hidSakiBumon").val());

		$("#txtShokuzaiCode_From").val($("#hidShokuzaiCd").val());
		
		// 検索実行
		asJoukenSearch();
		asSetKensakuDisplay(0);	
		$("#hidTransitFlag").val(0);
	}
		
});



<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>
<%
'************************************************************************
'*	JS関数名    : asKensakuJoukenReset
'*	機能概要    : 検索条件フォームのリセットを実施
'*	引数        : 
'*	備考        : 
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'************************************************************************
%>
function asKensakuJoukenReset(){
    
    var xValue;
    var xMenuValue;
    
    <%' 表示件数 %>
	xValue = asGetCookieWithDefault("selFurikaeDenpyouKensakuKensu", "<%= P_CON_SEL_COUNT_DEFAULT %>");
	
	$("#idSelKensu").val(xValue);
	
	<%' 表示順 %>
	xValue = asGetCookieWithDefault("rdoFurikaeDenpyouKensakuInputType", "<% = P_CON_RAD_SORT_DEFAULT %>");
	if (isNaN(xValue) == true) {
		xValue = 1;
	}
	$("input[name=rdoHyoujijun]").val([xValue]);
	
	<%' フォームのリセット %>
	frmFurikaeDenpyouKensakuJouken.reset();
	
	asChangeCodeShiteiMethod("Shokuzai");
	asChangeCodeShiteiMethod("Menu");
}

<%
'************************************************************************
'*	JS関数名    : asGetCookieWithDefault
'*	機能概要    : クッキー保存された値を取り出し戻す。値がなかった場合はValue値を返却
'*	引数        : クッキー値
'*	備考        : 
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'************************************************************************
%>
function asGetCookieWithDefault(vKey, vDefault) {
	var xValue = csGetCookie(vKey);
	//alert("キー：" + vKey + " / 値：" +xValue);
	return ((xValue == "DN") ? vDefault : xValue);
}

<%
'************************************************************************
'*	JS関数名    : asCheckInput
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'************************************************************************
%>
function asCheckInput(){
	//alert('【tgf430】検索条件の入力チェックを行います。common_t/js_check.jsの共通チェック処理を利用。');
	<%' 伝票番号指定検索時は入力チェックをスルー %>
    if ($("#idDenpyouBangou").val() == "") {
		<%' 管理者権限ログイン時のチェック %>
		if ("<%= Trim(CStr(Session("ComType"))) %>" == "1" ){
		
			<%' 最小年・最大年のチェック %>	
			if (!cfValidateYearRange_ById("idSelKensakuYearFrom")) {
				return false;
			}
		}
		
		<%' 振替日（From）：妥当性チェック%>
		if ($("#idSelKensakuYearFrom").val() != "    " || $("#idSelKensakuMonthFrom").val() != "  " || $("#idSelKensakuDayFrom").val() != "  ") {
			if (!cfValidateIsDate_ById("idSelKensakuYearFrom", "idSelKensakuMonthFrom", "idSelKensakuDayFrom")) {
				return false;
			}
		}
		
		<%' 振替日（To）：妥当性チェック%>
		if ($("#idSelKensakuYearTo").val() != "    " || $("#idSelKensakuMonthTo").val() != "  " || $("#idSelKensakuDayTo").val() != "  ") {
			if (!cfValidateIsDate_ById("idSelKensakuYearTo", "idSelKensakuMonthTo", "idSelKensakuDayTo")) {
				return false;
			}
		}
		
		<%' 日付の範囲チェック%>	
		if ($("#idSelKensakuYearFrom").val() != "    " && $("#idSelKensakuMonthFrom").val() != "  " && $("#idSelKensakuDayFrom").val() != "  "
		 && $("#idSelKensakuYearTo").val() != "    " && $("#idSelKensakuMonthTo").val() != "  " && $("#idSelKensakuDayTo").val() != "  ") {
			if (!cfValidateDateCompare_ById("idSelKensakuYearFrom", "idSelKensakuMonthFrom", "idSelKensakuDayFrom", 
											"idSelKensakuYearTo", "idSelKensakuMonthTo", "idSelKensakuDayTo")) {
				return false;
			}
		}
		
		<%' 店舗ログイン時のチェック%>
		if ("<%=apstrComType %>" == "4"){

			if ($("#idKensakuFurikaeMotoTenpoSelector option:selected").val() != "<%= apintTenpoIndex %>"){
				if ($("#idKensakuFurikaeSakiTenpoSelector option:selected").val() != "<%= apintTenpoIndex %>"){
					alert("振替元または振替先にログインした店舗コードを選択して下さい");
					return false;
				}
			}  
		    
		}
	}
}



<%
'************************************************************************
'*	JS関数名    : asChangeKensakuDisplay
'*	機能概要    : 検索条件入力部の表示切替
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'************************************************************************
%>
function asChangeKensakuDisplay() {
	//alert('【tgf430】検索条件の表示を切り替えます');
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
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'************************************************************************
%>
function asSetKensakuDisplay(vFlg) {
	if (vFlg == 0){
		document.getElementById('divKensaku').style.display = 'none';
		//画像はOPENの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TG%>'
		document.imgSearchLayer.alt = '出力条件を表示します'
	}else{
		$("#idMainWrapper").css("display","");
		$("#idTenpoSelector").css("display","");
		$("#idKigyoSelector").css("display","");
		$("#divKensaku").toggle()
		document.getElementById('divKensaku').style.display = 'block';
		//画像はCLOSEの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TG%>'
		document.imgSearchLayer.alt = '出力条件を非表示にします'
	}
}


<%
'************************************************************************
'*	JS関数名    : asChangeCodeShiteiMethod
'*	機能概要    : 食材コード・指定方法の変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'************************************************************************
%>
//var xstrIdName;
function asChangeCodeShiteiReturnMethod(xstrIdName) {
    
	var xMenuCodeShiteiMethod = $("input[name=rdo" + xstrIdName + "]:checked").val();
	switch (xMenuCodeShiteiMethod) {
	
	//【値指定】【前方一致】
	case "<%= P_CON_MEISAI_SYOKUZAI_VALUE %>":
	case "<%= P_CON_MEISAI_SYOKUZAI_FRONTMATCH %>":
		$("#txt" + xstrIdName + "Code_To").attr("disabled", "disabled");
		$("#txt" + xstrIdName + "Code_To").addClass("txtDisabled");
		$("#txt" + xstrIdName + "Code_To").val('');

		$("#txt" + xstrIdName + "Code_From").show();
		$("#txt" + xstrIdName + "Code").hide();
		break;
		
	//【範囲指定】
	case "<%= P_CON_MEISAI_SYOKUZAI_FANGE %>": 
		$("#txt" + xstrIdName + "Code_To").removeAttr("disabled");
		$("#txt" + xstrIdName + "Code_To").removeClass("txtDisabled");

		$("#txt" + xstrIdName + "Code_From").show();
		$("#txt" + xstrIdName + "Code").hide();
		break;
		
	//【複数指定】
	case "<%= P_CON_MEISAI_SYOKUZAI_VALUES %>": 
		$("#txt" + xstrIdName + "Code_To").attr("disabled", "disabled");
		$("#txt" + xstrIdName + "Code_To").addClass("txtDisabled");
		$("#txt" + xstrIdName + "Code_To").val('');

		$("#txt" + xstrIdName + "Code_From").hide();
		$("#txt" + xstrIdName + "Code").show();
		
		break;
	}
}

<%
'************************************************************************
'*	JS関数名    : asChangeCodeShiteiMethod
'*	機能概要    : 食材コード・指定方法の変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'************************************************************************
%>
//var xstrIdName;
function asChangeCodeShiteiMethod(xstrIdName) {
    
	var xMenuCodeShiteiMethod = $("input[name=rdo" + xstrIdName + "]:checked").val();
	switch (xMenuCodeShiteiMethod) {
	
	//【値指定】【前方一致】
	case "<%= P_CON_MEISAI_SYOKUZAI_VALUE %>":
	case "<%= P_CON_MEISAI_SYOKUZAI_FRONTMATCH %>":
		$("#txt" + xstrIdName + "Code_To").attr("disabled", "disabled");
		$("#txt" + xstrIdName + "Code_To").addClass("txtDisabled");
		$("#txt" + xstrIdName + "Code_To").val('');

		$("#txt" + xstrIdName + "Code_From").show();
		$("#txt" + xstrIdName + "Code").hide();
		break;
		
	//【範囲指定】
	case "<%= P_CON_MEISAI_SYOKUZAI_FANGE %>": 
		$("#txt" + xstrIdName + "Code_To").removeAttr("disabled");
		$("#txt" + xstrIdName + "Code_To").removeClass("txtDisabled");
		$("#txt" + xstrIdName + "Code_To").val('');

		$("#txt" + xstrIdName + "Code_From").show();
		$("#txt" + xstrIdName + "Code").hide();
		break;
		
	//【複数指定】
	case "<%= P_CON_MEISAI_SYOKUZAI_VALUES %>": 
		$("#txt" + xstrIdName + "Code_To").attr("disabled", "disabled");
		$("#txt" + xstrIdName + "Code_To").addClass("txtDisabled");
		$("#txt" + xstrIdName + "Code_To").val('');

		$("#txt" + xstrIdName + "Code_From").hide();
		$("#txt" + xstrIdName + "Code").show();
		
		break;
	}
}

<%
'************************************************************************
'*	JS関数名    : afGetYoubiFrom
'*	機能概要    :振替日の曜日取得
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'************************************************************************
%>
// 開始日の曜日取得
function afGetYoubiFrom() {
	<% csGetDayname "$('#idSelYearFrom')[0]", "$('#idSelMonthFrom')[0]", "$('#idSelDayFrom')[0]","idYoubiFrom" %>
}

<%
'************************************************************************
'*	JS関数名    : afGetKensakuYoubiFrom
'*	機能概要    : 検索振替日の曜日取得(From)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'************************************************************************
%>
// 開始日の曜日取得
function afGetKensakuYoubiFrom() {
	<% csGetDayname "$('#idSelKensakuYearFrom')[0]", "$('#idSelKensakuMonthFrom')[0]", "$('#idSelKensakuDayFrom')[0]","idKensakuYoubiFrom" %>
}

<%
'************************************************************************
'*	JS関数名    : afGetKensakuYoubiTo
'*	機能概要    : 検索振替日の曜日取得(To)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'************************************************************************
%>
// 開始日の曜日取得
function afGetKensakuYoubiTo() {
	<% csGetDayname "$('#idSelKensakuYearTo')[0]", "$('#idSelKensakuMonthTo')[0]", "$('#idSelKensakuDayTo')[0]","idKensakuYoubiTo" %>
}

<%
'************************************************************************
'*	JS関数名    : asJoukenSearch
'*	機能概要    : 検索実行(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function asJoukenSearch() {
    // 明細Divをクリア
	$("#idKensakuKekka").html("");
	$("#idKensakuKekka").hide();
	
	// 最終検索時刻
	csSetCookie("FDLSTime", $("#idStartUpDateTime").val()); // 検索結果WTの作成日時
	//csSetCookie("FurikaeDenpyouLastRecNumber", $("#hidRcdNumber").val()); // レコード位置
	
	// 検索条件をクッキーに保存
	csSetCookie("FDLSFurikaeYFromTxt", $("#idSelKensakuYearFrom").val()); // 振替年（From）テキスト
	csSetCookie("FDLSFurikaeYFromSel", $("#idSelKensakuYearFrom option:selected").val()); // 振替年（From）セレクトボックス
	csSetCookie("FDLSFurikaeMFromSel", $("#idSelKensakuMonthFrom option:selected").val()); // 振替月（From）セレクトボックス
	csSetCookie("FDLSFurikaeDFromSel", $("#idSelKensakuDayFrom option:selected").val()); // 振替日（From）セレクトボックス

    csSetCookie("FDLSFurikaeYToTxt", $("#idSelKensakuYearTo").val()); // 振替年（To）テキスト
	csSetCookie("FDLSFurikaeYToSel", $("#idSelKensakuYearTo option:selected").val()); // 振替年（To）セレクトボックス
	csSetCookie("FDLSFurikaeMToSel", $("#idSelKensakuMonthTo option:selected").val()); // 振替月（To）セレクトボックス
	csSetCookie("FDLSFurikaeDToSel", $("#idSelKensakuDayTo option:selected").val()); // 振替日（To）セレクトボックス
	
	//csSetCookie("FDLSFurikaeBikou", $("#idKensakuBikou").val()); // 備考
	csSetCookie("FDLSFurikaeBikou",$("#idKensakuBikou").val() == "" ? "DN" : $("#idKensakuBikou").val());// 備考
	
	//csSetCookie("FDLSFurikaeShokuzaiCodeFrom", $("#txtShokuzaiCode_From").val()); // 食材コード（From）
	csSetCookie("FDLSFurikaeShokuzaiCodeFrom", $("#txtShokuzaiCode_From").val() == "" ? "DN" : $("#txtShokuzaiCode_From").val()); // 食材コード（From）
	
	//csSetCookie("FDLSFurikaeShokuzaiCodeTo", $("#txtShokuzaiCode_To").val()); // 食材コード（To）
	csSetCookie("FDLSFurikaeShokuzaiCodeTo", $("#txtShokuzaiCode_To").val()  == "" ? "DN" : $("#txtShokuzaiCode_To").val() ); // 食材コード（To）
	
	//csSetCookie("FDLSFurikaeShokuzaiCodeTxt", $("#txtShokuzaiCode").val()); // 食材コード（複数指定）
	csSetCookie("FDLSFurikaeShokuzaiCodeTxt", $("#txtShokuzaiCode").val()  == "" ? "DN" : $("#txtShokuzaiCode").val()); // 食材コード（複数指定）
	
	csSetCookie("FDLSFurikaeRdoShokuzai", $("input[name=rdoShokuzai]:checked").val()); // 食材コード指定方法※ラジオボタン
	
	//csSetCookie("FDLSFurikaeShokuzaiNm", $("#idShokuzaiNm").val()); // 食材名称
	csSetCookie("FDLSFurikaeShokuzaiNm", $("#idShokuzaiNm").val() == "" ? "DN" : $("#idShokuzaiNm").val()); // 食材名称
	
	//csSetCookie("FDLSFurikaeMenuCodeFrom", $("#txtMenuCode_From").val()); // メニューコード（From）
	csSetCookie("FDLSFurikaeMenuCodeFrom", $("#txtMenuCode_From").val() == "" ? "DN" : $("#txtMenuCode_From").val()); // メニューコード（From）

	//csSetCookie("FDLSFurikaeMenuCodeTo", $("#txtMenuCode_To").val()); // メニューコード（To）
	csSetCookie("FDLSFurikaeMenuCodeTo", $("#txtMenuCode_To").val() == "" ? "DN" : $("#txtMenuCode_To").val()); // メニューコード（To）
	
	//csSetCookie("FDLSFurikaeMenuCodeTxt", $("#txtMenuCode").val()); // メニューコード（複数指定）
	csSetCookie("FDLSFurikaeMenuCodeTxt", $("#txtMenuCode").val() == "" ? "DN" : $("#txtMenuCode").val()); // メニューコード（複数指定）
	
	csSetCookie("FDLSFurikaeRdoMenu", $("input[name=rdoMenu]:checked").val()); // メニューコード指定方法※ラジオボタン
	//csSetCookie("FDLSFurikaeMenuNm", $("#idMenuNm").val()); // メニュー名称
	csSetCookie("FDLSFurikaeMenuNm", $("#idMenuNm").val() == "" ? "DN" : $("#idMenuNm").val()); // メニュー名称
	
	//csSetCookie("FDLSFurikaeDenpyouBangou", $("#idDenpyouBangou").val()); // 伝票番号
	csSetCookie("FDLSFurikaeDenpyouBangou", $("#idDenpyouBangou").val() == "" ? "DN" : $("#idDenpyouBangou").val()); // 伝票番号
	
	csSetCookie("FDLSFurikaeMKS", $("#idKensakuFurikaeMotoKamokuSelector option:selected").val()); // 振替元科目Index
	csSetCookie("FDLSFurikaeMTS", $("#idKensakuFurikaeMotoTenpoSelector option:selected").val()); // 振替元店舗Index
	csSetCookie("FDLSFurikaeMBS", $("#idKensakuFurikaeMotoBumonSelector option:selected").val()); // 振替元部門Index
	
	csSetCookie("FDLSFurikaeSKS", $("#idKensakuFurikaeSakiKamokuSelector option:selected").val()); // 振替先科目Index
	csSetCookie("FDLSFurikaeSTS", $("#idKensakuFurikaeSakiTenpoSelector option:selected").val()); // 備考先店舗Index
	csSetCookie("FDLSFurikaeSBS", $("#idKensakuFurikaeSakiBumonSelector option:selected").val()); // 振替先部門Index

	// ajaxWait画像を表示
	afAjaxWaitShow()

	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	
	// 振替日
	var xFurikaeDateFrom = $("#idSelKensakuYearFrom").val() + "/" + $("#idSelKensakuMonthFrom").val() + "/" + $("#idSelKensakuDayFrom").val();
	var xFurikaeDateTo = $("#idSelKensakuYearTo").val() + "/" + $("#idSelKensakuMonthTo").val() + "/" + $("#idSelKensakuDayTo").val();
	
	//-- 食材コード
	var xShokuzaiCd_From;
	if($("input[name=rdoShokuzai]:checked").val() == <%= P_CON_MEISAI_SYOKUZAI_VALUES %>){
		// 複数選択時
		xShokuzaiCd_From = $("#txtShokuzaiCode").val();
		xShokuzaiCd_From = xShokuzaiCd_From.replace(/\r\n/g, ",");
		xShokuzaiCd_From = xShokuzaiCd_From.replace(/\r/g, ",");
		xShokuzaiCd_From = xShokuzaiCd_From.replace(/\n/g, ",");
		xShokuzaiCd_From = xShokuzaiCd_From.replace(",,", ",");
		
	}else{
		// 複数選択以外
		xShokuzaiCd_From = $("#txtShokuzaiCode_From").val();
	}
	
	//-- メニューコード
	var xMenuCd_From;
	if($("input[name=rdoMenu]:checked").val() == <%= P_CON_MEISAI_SYOKUZAI_VALUES %>){
		// 複数選択時
		xMenuCd_From = $("#txtMenuCode").val();
		xMenuCd_From = xMenuCd_From.replace(/\r\n/g, ",");
		xMenuCd_From = xMenuCd_From.replace(/\r/g, ",");
		xMenuCd_From = xMenuCd_From.replace(/\n/g, ",");
		xMenuCd_From = xMenuCd_From.replace(",,", ",");
		
	}else{
		// 複数選択以外
		xMenuCd_From = $("#txtMenuCode_From").val();
	}
	if ($("#hidTransitFlag").val() == 1) {

		var xFrom = $("#hidFurikaebiFrom").val();
		var xTo = $("#hidFurikaebiTo").val();	
		// クッキー値保存
		csSetCookie("selFurikaeDenpyouKensakuKensu", $("#idSelKensu").val()); // 表示件数
		csSetCookie("rdoFurikaeDenpyouKensakuInputType", $("input[name=rdoHyoujijun]:checked").val()); //表示順

		// 検索条件をクッキーに保存
		csSetCookie("FDLSFurikaeYFromTxt", xFrom.substring(0,4)); // 振替年（From）テキスト
		csSetCookie("FDLSFurikaeYFromSel", xFrom.substring(0,4)); // 振替年（From）セレクトボックス
		csSetCookie("FDLSFurikaeMFromSel", xFrom.substring(5,7)); // 振替月（From）セレクトボックス
		csSetCookie("FDLSFurikaeDFromSel", xFrom.substring(8,10)); // 振替日（From）セレクトボックス

		csSetCookie("FDLSFurikaeYToTxt", xTo.substring(0,4)); // 振替年（To）テキスト
		csSetCookie("FDLSFurikaeYToSel", xTo.substring(0,4)); // 振替年（To）セレクトボックス
		csSetCookie("FDLSFurikaeMToSel", xTo.substring(5,7)); // 振替月（To）セレクトボックス
		csSetCookie("FDLSFurikaeDToSel", xTo.substring(8,10)); // 振替日（To）セレクトボックス	
		
		csSetCookie("FDLSFurikaeMTS", $("#hidMotoTenpo_Idx").val()); // 振替元店舗Index
		csSetCookie("FDLSFurikaeMBS", $("#hidMotoBumon").val()); // 振替元部門Index
		
		csSetCookie("FDLSFurikaeSTS", $("#hidSakiTenpo_Idx").val()); // 備考先店舗Index
		csSetCookie("FDLSFurikaeSBS", $("#hidSakiBumon").val()); // 振替先部門Index
			
		var xDataMap = {  FurikaeDateFrom : xFurikaeDateFrom
						, FurikaeDateTo   : xFurikaeDateTo
						, Bikou           : ""
	                    
						, ShokuzaiNm      : ""
						, shokuzaiCd_kbn  : $("input[name=rdoShokuzai]:checked").val()
						, ShokuzaiCd_FromList : xShokuzaiCd_From
						, ShokuzaiCd_To       : ""
						, ShokuzairdoVal  : $("input[name=rdoShokuzai]:checked").val()
	                    
						, MenuNm          : ""
						, MenuCd_kbn      : $("input[name=rdoMenu]:checked").val()
						, MenuCd_FromList : ""
						, MenuCd_To       : ""	
						, MenurdoVal      : $("input[name=rdoMenu]:checked").val()
	                    
						, FurikaeDenpyouBangou : $("#idDenpyouBangou").val()
	                    
						, FurikaeMotoKamokuCd  : "0"
						, FurikaeSakiKamokuCd  : "0"
	                    
						, FurikaeMotoTenpoCd  : $("#hidMotoTenpo_Idx").val()
						, FurikaeSakiTenpoCd  : $("#hidSakiTenpo_Idx").val()
	                    
						, FurikaeMotoBumonCd  : $("#hidMotoBumon").val()
						, FurikaeSakiBumonCd  : $("#hidSakiBumon").val()
						, xstrKitenDay        : "<%= apstrKitenDay %>"
	                    
						, strStartUpDateTime  : $("#idStartUpDateTime").val()
						, Kensu               : $("#idSelKensu").val()
						, Sort                : $("input[name=rdoHyoujijun]:checked").val()
						, strLogName          : "<% = apstrLogName %>"
						}
	} else {
		var xDataMap = {  FurikaeDateFrom : xFurikaeDateFrom
						, FurikaeDateTo   : xFurikaeDateTo
						, Bikou           : afAjaxSearch_EscapeSJIS($("#idKensakuBikou").val())
	                    
						, ShokuzaiNm      : afAjaxSearch_EscapeSJIS($("#idShokuzaiNm").val())
						, shokuzaiCd_kbn  : $("input[name=rdoShokuzai]:checked").val()
						, ShokuzaiCd_FromList : xShokuzaiCd_From
						, ShokuzaiCd_To       : $("#txtShokuzaiCode_To").val()	
						, ShokuzairdoVal  : $("input[name=rdoShokuzai]:checked").val()
	                    
						, MenuNm          : afAjaxSearch_EscapeSJIS($("#idMenuNm").val())
						, MenuCd_kbn      : $("input[name=rdoMenu]:checked").val()
						, MenuCd_FromList : xMenuCd_From
						, MenuCd_To       : $("#txtMenuCode_To").val()	
						, MenurdoVal      : $("input[name=rdoMenu]:checked").val()
	                    
						, FurikaeDenpyouBangou : $("#idDenpyouBangou").val()
	                    
						, FurikaeMotoKamokuCd  : $("#idKensakuFurikaeMotoKamokuSelector").val()
						, FurikaeSakiKamokuCd  : $("#idKensakuFurikaeSakiKamokuSelector").val()
	                    
						, FurikaeMotoTenpoCd  : $("#idKensakuFurikaeMotoTenpoSelector").val()
						, FurikaeSakiTenpoCd  : $("#idKensakuFurikaeSakiTenpoSelector").val()
	                    
						, FurikaeMotoBumonCd  : $("#idKensakuFurikaeMotoBumonSelector").val()
						, FurikaeSakiBumonCd  : $("#idKensakuFurikaeSakiBumonSelector").val()
						, xstrKitenDay                 : afAjaxSearch_EscapeSJIS("<%= apstrKitenDay %>")
	                    
						, strStartUpDateTime  : afAjaxSearch_EscapeSJIS($("#idStartUpDateTime").val())
						, Kensu               : $("#idSelKensu").val()
						, Sort                : $("input[name=rdoHyoujijun]:checked").val()
						, strLogName          : "<% = apstrLogName %>"
						}
	}
	asDebugShowMap(xDataMap)

	csAspitLoad({
	    selector   : "#idKensakuKekka"
        ,name       : "asJoukenSearch"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../tgf430/jouken_ajax_search.asp"
        ,data       : xDataMap
        ,success    : function(text) { // 正常系処理
            switch (text) {
                case 'err':	// エラー		
                    afShowMessage("<%= MSG_ERR057%>");
                    break;
                case 'timeout': //タイムアウト
                    afShowMessage("<%= MSG_ERR001%>");
                    break;
                case 'data_none':	// 検索データ無し
                    afShowMessage("<%= MSG_INF007%>");
                    break;
                default:	// 正常終了	
                    // 結果表示
                    asJoukenDisplay();
                    // 明細Divを表示化
                    //$("#idKensakuKekka").show();
                    break;
            }
        }
        ,error      : function(text) { // 通信タイムアウト時処理
            // ajaxエラー
            afShowMessage("<%= MSG_ERR057%>");
            <%If apblnConst_DebugMode Then%>
            // エラー内容をHTML表示
            $("#idKensakuKekka").html(text);
            $("#idKensakuKekka").show();
            <%End If%>
        }
        ,complete   : function(text) { // 共通後処理
            // ajaxWait画面非表示化
            afAjaxWaitHide();
        }
	});

}

<%
'************************************************************************
'*	JS関数名    : asJoukenDisplay
'*	機能概要    : 検索結果表示(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function asJoukenDisplay() {
    // 明細Divをクリア
	$("#idKensakuKekka").html("");
	$("#idKensakuKekka").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()

	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	
	var xDataMap = {  strStartUpDateTime  : afAjaxSearch_EscapeSJIS($("#idStartUpDateTime").val())
                    , intMaxCount         : $("#idSelKensu").val()
                    , Sort                : $("input[name=rdoHyoujijun]:checked").val()
                    , strLogName          : "<% = apstrLogName %>"
                    }
	asDebugShowMap(xDataMap)

	csAspitLoad({
	    selector   : "#idKensakuKekka"
        ,name       : "asJoukenDisplay"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../tgf430/jouken_ajax_display.asp"
        ,data       : xDataMap
        ,success    : function(text, status) { // 正常系処理
            switch (text) {
                case 'err':	// エラー
                    afShowMessage("<%= MSG_ERR057%>");
                    break;
                case 'timeout': //タイムアウト
                    afShowMessage("<%= MSG_ERR001%>");
                    break;
                case 'data_none':	// 検索データ無し
                    afShowMessage("<%= MSG_INF007%>");
                    break;
                default:	// 正常終了
                    //在庫締処理中
                    if (text.length == 7) {
                        afShowMessage(text.substring(0,4) + "年" + text.substring(5,7) + "月度の在庫締め処理中です。<br>時間をおいて再度実行してください。");
                    } else {			
                        // 明細Divを表示化
                        $("#idKensakuKekka").show();
                    }
                    break;
            }
        }
        ,error      : function(text, status) { // 通信タイムアウト時処理
            // ajaxエラー
            afShowMessage("<%= MSG_ERR057%>");
            <%If apblnConst_DebugMode Then%>
            // エラー内容をHTML表示
            $("#idKensakuKekka").html(text);
            $("#idKensakuKekka").show();
            <%End If%>
        }
        ,complete   : function(text, status) { // 共通後処理
            // ajaxWait画面非表示化
            afAjaxWaitHide();
        }
	});


}

<%
'************************************************************************
'*  JS関数名    : asPageMoveReturn(戻るボタン押下時)
'*  機能概要    : 明細部のページ遷移時の実行処理（ajax画面更新）
'*  引数        : vObj : ページ遷移アクション起点オブジェクト
'*	備考        : 無し
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'************************************************************************
%>
function asPageMoveReturn(xNumber,xMaxCount,xHyoji) {

    var xintPageHoukou = 1;
	var xlngRcdNumber = (xMaxCount - 0) * ( ( xNumber/xMaxCount )  - 1);
		
	// divMeisaiへのAjax呼出
	var xDataMap = {
		 intPageHoukou       	: xintPageHoukou
		 , intMaxCount     		: xMaxCount
		 , lngRcdNumber        	: xlngRcdNumber
		 , strMethod           	: "asPageMoveReturn"
		 , strLogName      		: "<% = apstrLogName %>"
		 , OnePageKensu	        : ""
		 , strStartUpDateTime  : $("#idStartUpDateTime").val()
		 , Sort                : xHyoji
	}

	asReDisplay(xDataMap);
}



<%
'************************************************************************
'*  JS関数名    : asPageMove
'*  機能概要    : 明細部のページ遷移時の実行処理（ajax画面更新）
'*  引数        : vObj : ページ遷移アクション起点オブジェクト
'*	備考        : 無し
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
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
		 intPageHoukou       	: xintPageHoukou
		 , intMaxCount     		: $("#hidMaxCount").val()
		 , lngRcdNumber        	: xlngRcdNumber
		 , strMethod           	: "asPageMove"
		 , strLogName      		: "<% = apstrLogName %>"
		 , OnePageKensu	        : $("input[name=rdoKensaku]:checked").val()
		 , strStartUpDateTime  : afAjaxSearch_EscapeSJIS($("#idStartUpDateTime").val())
		 , Sort                : $("input[name=rdoHyoujijun]:checked").val()
	}

	asReDisplay(xDataMap);
}

<%
'************************************************************************
'*  JS関数名    : onChange_MaxCount
'*  機能概要    : 明細部の表示件数変更時の実行処理（ajax画面更新）
'*  引数        : vintMaxCount : データ表示件数
'*  備考        : 無し
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'************************************************************************
%>
function onChange_MaxCount(vintMaxCount) {

	var  xOnePageKensu = vintMaxCount;

	var xDataMap = {
	       intPageHoukou       	: 0
		 , intMaxCount     		: xOnePageKensu
		 , lngRcdNumber        	: 0
		 , strMethod           	: "asPageMove"
		 , strLogName      		: "<% = apstrLogName %>"
		 , OnePageKensu	        : xOnePageKensu
		 , strStartUpDateTime  : afAjaxSearch_EscapeSJIS($("#idStartUpDateTime").val())
		 , Sort                : $("input[name=rdoHyoujijun]:checked").val()
	}
		 
	
	asReDisplay(xDataMap);
}

<%
'************************************************************************
'*  JS関数名    : asReDisplay
'*  機能概要    : divMeisaiの再表示（ajax画面更新）
'*  引数        : vDataMap : キーと値の組み合わせデータ
'*  備考        : 無し
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function asReDisplay(vDataMap) {
	// ajaxWait画像を表示
	afAjaxWaitShow()

	asDebugShowMap(vDataMap);

	csAspitLoad({
	    selector   : "#idKensakuKekka"
        ,name       : "asReDisplay"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../tgf430/jouken_ajax_display.asp"
        ,data       : vDataMap
        ,success    : function(text, status) { // 正常系処理
            switch (text) {
                case 'err':	// エラー
                    afShowMessage("<%= MSG_ERR057%>");
                    break;
                case 'timeout':	// タイムアウト
                    afShowMessage("<%= MSG_ERR001%>");
                    break;
                case 'data_none':	// 検索データ無し
                    afShowMessage("<%= MSG_INF007%>");
                    break;
                default:	// 正常終了
                    //在庫締処理中
                    if (text.length == 7) {
                        afShowMessage(text.substring(0,4) + "年" + text.substring(5,7) + "月度の在庫締め処理中です。<br>時間をおいて再度実行してください。");
                    } else {
                        // 明細Divを表示化
                        $("#idKensakuKekka").show();
                    }
                    break;
            }
        }
        ,error      : function(text, status) { // 通信タイムアウト時処理
            // ajaxエラー
            afShowMessage("<%= MSG_ERR057%>");
            <%If apblnConst_DebugMode Then%>
            // エラー内容をHTML表示
            $("#idKensakuKekka").html(text);
            $("#idKensakuKekka").show();
            <%End If%>
        }
        ,complete   : function(text, status) { // 共通後処理
            // ajaxWait画面非表示化
            afAjaxWaitHide();
        }
	});
	
}

// -->
</script>

<%
'--------------------------------------------------
' 明細画面JS関数
' (必要な関数を追加・削除してください)
'--------------------------------------------------

'科目セレクトボックスを利用
Call csIncludeKamokuSelectHeader_Param2("idKensakuFurikaeMotoKamokuSelector", apblnConst_DebugMode)'検索-振替元科目セレクト
Call csIncludeKamokuSelectHeader_Param2("idKensakuFurikaeSakiKamokuSelector", apblnConst_DebugMode)'検索-振替先科目セレクト

'店舗セレクトボックスを利用
Call csIncludeTenpoSelectHeader_Param("idKensakuFurikaeMotoTenpoSelector", apblnConst_DebugMode)'検索-振替元店舗セレクト
Call csIncludeTenpoSelectHeader_Param("idKensakuFurikaeSakiTenpoSelector", apblnConst_DebugMode)'検索-振替先店舗セレクト

'部門セレクトボックスを利用
Call csIncludeBumonSelectHeaderAll_Param("idKensakuFurikaeMotoBumonSelector", apblnConst_DebugMode)'検索-振替元部門セレクト
Call csIncludeBumonSelectHeaderAll_Param("idKensakuFurikaeSakiBumonSelector", apblnConst_DebugMode)'検索-振替先部門セレクト

'店舗検索レイヤーを利用
Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)

%>

<%
End Sub
%>
