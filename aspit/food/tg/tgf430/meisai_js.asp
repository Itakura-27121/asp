<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'*              : Rev 15.1.14  データ修正不可時食材表示機能追加(不具合対応) by tamura
'*				: Rev 15.2.11  在庫照会からの遷移機能追加 by  末永
'*              : Rev 15.8.6   新規登録時、振替数量が全て０の場合の振替データの不整合対応 by 高木
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 20.10.1  No.191 help-5956 振替伝票のマイナス数量・単価入力を不可とする対応 by 西野
'*              : Rev 21.1.25  No.181 在庫締と在庫操作のタイミング重複時の不正データ生成回避対応（s-1078） by 鈴木
'*				: Rev 22.4.11   No.224 在庫棚卸管理システムにおける本部単価関連項目の表示改修（s-1098）by 横尾
'************************************************************************
Dim xShime
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
    
    '科目セレクトボックスを利用
	Call csIncludeKamokuSelectHeader_Param2("idFurikaeMotoKamokuSelector", apblnConst_DebugMode)'振替元科目セレクト
	Call csIncludeKamokuSelectHeader_Param2("idFurikaeSakiKamokuSelector", apblnConst_DebugMode)'振替先科目セレクト
	
	'店舗セレクトボックスを利用
	Call csIncludeTenpoSelectHeader_Param("idFurikaeMotoTenpoSelector", apblnConst_DebugMode)'振替元店舗セレクト
	Call csIncludeTenpoSelectHeader_Param("idFurikaeSakiTenpoSelector", apblnConst_DebugMode)'振替先店舗セレクト
	
	'部門セレクトボックスを利用
	Call csIncludeBumonSelectHeaderAll_Param("idFurikaeMotoBumonSelector", apblnConst_DebugMode)'振替元部門セレクト
	Call csIncludeBumonSelectHeaderAll_Param("idFurikaeSakiBumonSelector", apblnConst_DebugMode)'振替先部門セレクト
	
	'振替目的セレクトボックスを利用
    Call asIncludeFurikaeMokutekiSelectHeader_Param("idSelFurikaeMokutekiSelector", apblnConst_DebugMode)
    
	'店舗検索レイヤーを利用
	Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)
	'振替目的検索レイヤーを利用
	Call asIncludeFurikaeMokutekiSearchHeader_Param(False, apblnConst_DebugMode)
	
	'食材検索レイヤーを利用
	Call csCreateJavascriptHtml_ShokuzaiSearchLayer("idFurikaeMotoTenpoSelector","idFurikaeSakiTenpoSelector","idFurikaeMotoBumonSelector","idFurikaeSakiBumonSelector", apintTenpoIndex, apHaisouFurikaeShokuzaiFlg, apLogonTenpoCd)
	'メニュー検索レイヤーを利用
	Call asCreateJavascriptHtml_SearchLayer()

	xShime = Left(DateAdd("m",1,apstrShimeNengetsu & "/01"),7)
%>

<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>
	var xShokuzaiCdList = $("#hidShokuzaiCdList").val();
	var xShokuzaiNmList = $("#hidShokuzaiNmList").val();
	var xShokuzaiTaniList = $("#hidShokuzaiTaniList").val();
	var xShokuzaiTankaList = $("#hidShokuzaiTankaList").val();

	var xShokuzaiCdTbl = xShokuzaiCdList.split(",");
	var xShokuzaiNmTbl = xShokuzaiNmList.split(",");
	var xShokuzaiTaniTbl = xShokuzaiTaniList.split(",");
	var xShokuzaiTankaTbl = xShokuzaiTankaList.split(",");
	var xShokuzaiCnt = xShokuzaiCdTbl.length;
$(function(){

	$("img[name='imgCmdUptate']").hide();

	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$(".img_button").live("click", function(){
		
		// 全画像ボタンをdisabled化
		$(".img_button").attr("disabled", "true");
		
		// name属性からどの画像ボタンが押下されたかを判断
		var xName = $(this).attr("name");
		switch (xName) {

			case "imgCmdFurikaeDenpyouSearch":
			    // 一番上にScrollTopさせる
				$(window).scrollTop(0);
				// 入力検索条件以外の値をフォームにセット
				$("#hidPhase"   ).val( "<%= P_CON_SHORI_MODE_JOUKEN%>" );
				frmReload.submit();
				break;
				
			case "imgJoukenKensakuReturn":
				//TITLE部の【戻る】ボタン押下時
				$("#hidPhase").val( "<%= P_CON_SHORI_MODE_RETURN%>" );
				frmReload.submit();
				break;
				
			case "imgSyokuzaiSearch":
				// 【食材検索レイヤー】表示
				$("#idExistFubi").val(0);
				
				<%' 振替目的：必須チェック%>
				if(Number($("#idSelFurikaeMokutekiSelector").val()) == 0){
					alert("振替目的が選択されていません。");
					$("#idSelFurikaeMokutekiSelector").focus();
					break;
				}
				if (cfIsSelectBox("idFurikaeMotoBumonSelector")) {
					<%' 振替元部門入力チェック%>
					if( $("#idFurikaeMotoBumonSelector").val() == 0 && $("#idFurikaeMotoBumonSelector").children().length != 1) {
						alert("振替元部門を選択してください。");
						$("#idFurikaeMotoBumonSelector").focus();
						break;
					}
				}
				afAjax_ReloadSyokuzaiSearchLayer();
				break;
				
			case "imgMenuSearch":
			    // 【メニュー検索レイヤー】表示
			    $("#idExistFubi").val(0);
			    
				<%' 振替目的：必須チェック%>				
				if(Number($("#idSelFurikaeMokutekiSelector").val()) == 0){
					alert("振替目的が選択されていません。");
					$("#idSelFurikaeMokutekiSelector").focus();
					break;
				}
				if (cfIsSelectBox("idFurikaeMotoBumonSelector")) {
					<%' 振替元部門入力チェック%>
					if( $("#idFurikaeMotoBumonSelector").val() == 0 && $("#idFurikaeMotoBumonSelector").children().length != 1) {
						alert("振替元部門を選択してください。");
						$("#idFurikaeMotoBumonSelector").focus();
						break;
					}			
				}
				afAjax_ReloadMenuSearchLayer();
				break;
			    
			case "imgSyokuzaibetuHyouji":
			    // 【食材表示レイヤー】表示
			    afAjax_ReloadSyokuzaibetuHyoujiSearchLayer();
			    break;
			    
			case "imgCmdUptate":
			    // 【更新ボタン】押下
				<%' 部門セレクタ空白チェック %>
				if (cfIsSelectBox("idFurikaeMotoBumonSelector") && cfIsSelectBox("idFurikaeSakiBumonSelector")) {
					if( $("#idFurikaeMotoBumonSelector").val() == 0 && $("#idFurikaeMotoBumonSelector").children().length != 1) {
						alert("振替元部門を選択してください。");
						$("#idFurikaeMotoBumonSelector").focus();
						break;
					}
					if( $("#idFurikaeSakiBumonSelector").val() == 0 && $("#idFurikaeSakiBumonSelector").children().length != 1) {
						alert("振替先部門を選択してください。");
						$("#idFurikaeSakiBumonSelector").focus();
						break;
					}
				}
				<%' 元先同じとき %>
				if($("#idFurikaeMotoKamokuSelector").val() == $("#idFurikaeSakiKamokuSelector").val() &&
				    $("#idFurikaeMotoTenpoSelector").val() == $("#idFurikaeSakiTenpoSelector").val() && 
				      $("#idFurikaeMotoBumonSelector").val() == $("#idFurikaeSakiBumonSelector").val() ){
					alert("振替元と振替先が同じです");
					$("#idFurikaeSakiBumonSelector").focus();
					break;
				}
                
			    if (asCheckInput() == false) {break;}
			    if($("#idhidDenpyuNumber").size() == 0 && (Number($("#idFurikaeMotoBumonSelector").val()) == -1 || Number($("#idFurikaeSakiBumonSelector").val()) == -1) ){
			        if(confirm("部門の指定が未設定になっていますがよろしいですか？") == false){
			            break;
			        }
			    }
			    
	    		//更新してよろしいですか？？
		        if (confirm(MSG_COMF003) == false){
			        break;
		        }

			    // [食材]か[ﾒﾆｭｰ]かによって呼び出しメソッド切り替え
			    var xNyuryokuHouhou = $("input[name=rdoNyuryokuHouhou]:checked").val();
			    if (xNyuryokuHouhou == 1 ){
			        // 食材の場合
			        afShokuzaiWtUpdateMethod();
			    }else{
			        // ﾒﾆｭｰの場合
			    	afMenuWtUpdateMethod();
			    }
			    break;
			    
			case "imgMoveSearch":
			    $("#hidPhase").val( "<%= P_CON_SHORI_MODE_JOUKEN%>" );
			    $("img[name='imgCmdUptate']").show();
				frmReload.submit();
				break;
				
			case "imgMoveInsert":
			    $("#hidPhase").val( "<%= P_CON_SHORI_MODE_MEISAI%>" );
			    $("#hidDenpyouBangou").val("");
			    $("img[name='imgCmdUptate']").show();
				frmReload.submit();
				break;
	        case "imgCmdInsert":	// 『新規登録』
				// 処理モードをセット
				$("#hidPhase").val( "<%= P_CON_SHORI_MODE_MEISAI%>" );
				frmReload.submit();
				break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
		
		
	});
    
    asChangeNyuryokuHouhouMethod();

    // 食材/メニューのラジオボタン変更時処理
	$('input[name="rdoNyuryokuHouhou"]').click(function(){
	    asChangeNyuryokuHouhouMethod();
	    afDeleteWT($("input[name=rdoNyuryokuHouhou]:checked").val());
	    <%' WTS_振替伝票MF_ﾒﾆｭｰのデリート %>
	    afDeleteWT(3);
	    });
    
	// コマンドボタンの表示制御
	$("img[name=imgCmdInsert]").css("display", "block");
	$("img[name=imgCmdFurikaeDenpyouSearch]").css("display", "block");
<% if apstrMessage="" then	%>
    $("img[name=imgCmdUptate]").css("display", "block");
<% end if %>    
    if (<%= xFurikaeDenpyouHFCnt %> != 0){
        $('input[name="rdoNyuryokuHouhou"]').attr('disabled', 'disabled');
    }
    
    // 振替数量-数値変更時（入力方法：食材/半製品）
    $('.MeisaiShokuzaiInput').change(function(event){
        afShokuzaiFurikaeSuryoChange($(this));
    });
    
    // 振替数量-数値変更時（入力方法：メニュー）
    // $(".MeisaiMenuShokuzaiInput").change(function(event){
    //     afMenuFurikaeSuryoChange($(this));
    // });
    
    $(".MeisaiMenuSyokuzaibetuHyouji").click(function(event){
        afAjax_ReloadSyokuzaibetuHyoujiSearchLayer();
        
        // name属性に持たせてあるIndexを取得
        //var xSyokuzaiHyoujiIdx  = $(this).attr("name");
        //xSyokuzaiHyoujiIdx = parseInt( xSyokuzaiHyoujiIdx, 10 );
        //var xGyouBangou = xSyokuzaiHyoujiIdx + 1;

        var xSyokuzaibetuHyoujiTitle = $(this).closest('tr').children('td:eq(1)').text();
        $(".SyokuzaibetuHyoujiTitle").text(xSyokuzaibetuHyoujiTitle);
        
        var xId = $(this).attr("id").replace("MeisaiMenuSyokuzaHyouji","idMeisaiMenuFurikaeSuryou");
        var xFurikaeSuryo = $("#"+xId).val();
        
        
        var xMenuCd = $(this).closest('tr').children('td:eq(0)').text();
        // 食材別表示名細部表示ajax呼び出し
        afReloadShokuzaibetsuHyoujiLayerMeisai(xMenuCd,xFurikaeSuryo);
        
    });
    
    // 振替目的で選択した内容を備考欄へコピー
    $("#idSelFurikaeMokutekiSelector").change(function(event){
    
        //更新
        if( 0 < $("#idhidDenpyuNumber").size() ){
            if($("#idhidBikoFirst").val() == ""){
                $("#idFurikaeMokutekiBikouReset").val($("#idFurikaeMokutekiBikou").val());
                $("#idhidBikoFirst").val("false");
            }
        //新規
        }else{
            $("#idFurikaeMokutekiBikou").val($('#idSelFurikaeMokutekiSelector option:selected').text());
            if($("#idhidBikoFirst").val() == ""){
                $("#idFurikaeMokutekiBikouReset").val($("#idFurikaeMokutekiBikou").val());
                $("#idhidBikoFirst").val("false");
            }
        }
        
        var xFurikaeSakiSeigyo = $('#idSelFurikaeMokutekiSelector option:selected').attr("name");
        if (xFurikaeSakiSeigyo == "0"){
            afSetDisabled_FurikaesakiTenpoSelector(false);
            $("#idFurikaeSakiBumonSelector").removeAttr("disabled");
        }else{
            $("#idFurikaeSakiTenpoSelector").val($('#idFurikaeMotoTenpoSelector').val());
            $("#idFurikaeSakiBumonSelector").val($('#idFurikaeMotoBumonSelector').val());
            afSetDisabled_FurikaesakiTenpoSelector(true);
            $("#idFurikaeSakiBumonSelector").attr("disabled", "true");
        }
        
        //振替目的
        var xKamokuseigyo = $("#idFurikaeMokutekiKamokuseigyo_"+$(this).val()).val();
        var xTenpoBumonseigyo = $("#idFurikaeMokutekiTenpoBumonseigyo_"+$(this).val()).val();
        var xKamokuCD = $("#idFurikaeMokutekiKamokuCD_"+$(this).val()).val();
        var xBumonCD = $("#idFurikaeMokutekiBumonCD_"+$(this).val()).val();
        var xTenpoCD = $("#idFurikaeMokutekiTenpoCD_"+$(this).val()).val();
		
        // 振替先科目セレクト制御
        $("#idFurikaeSakiKamokuSelector").val(xKamokuCD);
        if(Number(xKamokuseigyo) == 0){
            //科目変更有り
            $("#idFurikaeSakiKamokuSelector").removeAttr("disabled");
        }else if(Number(xKamokuseigyo) == 1){
            //科目変更無し
            $("#idFurikaeSakiKamokuSelector").attr("disabled", "true");
        }
		
        if (isNaN(xBumonCD) == true) {
            xBumonCD = 0;
        }
        if(Number(xTenpoBumonseigyo) == 0){
            //店舗CDをセット
            $("#idFurikaeSakiTenpoSelector").val(xTenpoCD);
            $("#idFurikaeSakiTenpoSelector").change();
            afSetDisabled_FurikaesakiTenpoSelector(false);
            //部門CDをセット
            //$("#idFurikaeSakiBumonSelector").val(xBumonCD);
            afSetSelectValue_FurikaesakiBumon(xBumonCD);
            $("#idFurikaeSakiBumonSelector").removeAttr("disabled");
        }else if(Number(xTenpoBumonseigyo) == 1){
            //店舗CDをセット
            $("#idFurikaeSakiTenpoSelector").val(xTenpoCD);
            $("#idFurikaeSakiTenpoSelector").change();
            afSetDisabled_FurikaesakiTenpoSelector(true);
            //部門CDをセット
            //$("#idFurikaeSakiBumonSelector").val(xBumonCD);
            afSetSelectValue_FurikaesakiBumon(xBumonCD);
            $("#idFurikaeSakiBumonSelector").attr("disabled", "true");
        }else if(Number(xTenpoBumonseigyo) == 2){
            //店舗CDをセット
            $("#idFurikaeSakiTenpoSelector").val($("#idFurikaeMotoTenpoSelector").val());
            $("#idFurikaeSakiTenpoSelector").change();
            afSetDisabled_FurikaesakiTenpoSelector(true);
            //部門CDをセット
            //$("#idFurikaeSakiBumonSelector").val($("#idFurikaeMotoBumonSelector").val());
            afSetSelectValue_FurikaesakiBumon($("#idFurikaeMotoBumonSelector").val());
            $("#idFurikaeSakiBumonSelector").attr("disabled", "true");
        }
		
	});
	
	// コマンド部の横幅調整
	csSetCommandWidth();
	
	// 曜日取得処理実行
	afGetYoubiFrom();
	
    <%'他画面からの遷移時'%>
    if ($("#hidTransitFlag").val() == 1) {
		<%'関数afAjaxSearch_EscapeSJISが読み込まれるまで検索実行を行わない'%>
		var xWaitSearch = (function() {
			return function() {
				if (afAjaxSearch_EscapeSJIS) {
					// 必要データを取得
					var xIdx ;
					afAjaxWaitShow();
					$("#idFurikaeDenpyouMeisai_ShokuzaiTbl").hide();
					if (xShokuzaiCnt > 0) {
						afTargetShokuzaiSentakuMethod(xShokuzaiCdTbl[0],xShokuzaiNmTbl[0], xShokuzaiTaniTbl[0], 0);
					}
					
				} else {
					setTimeout(xWaitSearch,1000);
				}
			};
		})();
		setTimeout(xWaitSearch,1000);
    }	
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

<%
'************************************************************************
'*  JS関数名    : afSetDisabled_FurikaesakiTenpoSelector
'*  機能概要    : 振替先店舗のdisabled制御
'*  引数        : vFlag : true or false
'*  備考        : 
'*  更新履歴	: Rev 13.11.19 新規作成 by 鈴木
'************************************************************************
%>
function afSetDisabled_FurikaesakiTenpoSelector(vFlag) {
	if (vFlag == true) {
		$("#idFurikaeSakiTenpoSelector").attr("disabled", "true");
		$("#idHeaderCell_FurikaeSakiTenpo").removeClass("TenpoSearchAreaOpener");
		$("#idSearchGlass_FurikaeSakiTenpo").removeClass("display_inline");
		$("#idSearchGlass_FurikaeSakiTenpo").addClass("display_none");
	} else {
		$("#idFurikaeSakiTenpoSelector").removeAttr("disabled");
		$("#idHeaderCell_FurikaeSakiTenpo").addClass("TenpoSearchAreaOpener");
		$("#idSearchGlass_FurikaeSakiTenpo").removeClass("display_none");
		$("#idSearchGlass_FurikaeSakiTenpo").addClass("display_inline");
	}
}

<%
'************************************************************************
'*  JS関数名    : afSetSelectValue_FurikaesakiBumon
'*  機能概要    : 振替先部門の選択値制御
'*  引数        : vValue : 選択部門CD
'*  備考        : 店舗セレクト変更後の部門セレクト再作成の最中は部門セレクトの選択が行えないので
'*              : 部門セレクト再作成が完了するのを待ってから選択値変更を行う。
'*              : 判断に利用している「ag_idFurikaeSakiBumonSelector_LoadFlag」という変数は
'*              : セレクトボックスの共通処理側にて宣言されている変数。
'*  更新履歴	: Rev 13.11.19 新規作成 by 鈴木
'************************************************************************
%>
function afSetSelectValue_FurikaesakiBumon(vValue) {
	// 部門セレクトがロード中の場合は時間を置いて再帰実行
	if (ag_idFurikaeSakiBumonSelector_LoadFlag == true) {
		setTimeout(function(){afSetSelectValue_FurikaesakiBumon(vValue);}, 100);
	} else {
		$("#idFurikaeSakiBumonSelector").val(vValue);
	}
}


<%
'************************************************************************
'*  JS関数名    : afShowUpdateResult
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : 
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'************************************************************************
%>
function afShowUpdateResult(vMessage) {
	$("#spanMeisaiMessage").html(vMessage);
	$("#idUpdateResultBlock").show();
	// ajaxWait画像を非表示に
	afAjaxWaitHide();
}

<%
'************************************************************************
'*	JS関数名    : asCheckInput
'*	機能概要    : 振替伝票ヘッダー部の入力チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'*              : Rev 15.8.6   新規登録時、振替数量が全て０の場合の振替データの不整合対応 by 高木
'*              : Rev 20.10.1  No.191 help-5956 振替伝票のマイナス数量・単価入力を不可とする対応 by 西野
'************************************************************************
%>
function asCheckInput(){
	//alert('【tgf430】検索条件の入力チェックを行います。common_t/js_check.jsの共通チェック処理を利用。');
	
	<%' 店舗ログイン時のチェック%>
	if ("<%=apstrComType %>" == "4"){
		if ($("#idFurikaeMotoTenpoSelector").val() != "<%= apintTenpoIndex %>"){
			if ($("#idFurikaeSakiTenpoSelector").val() != "<%= apintTenpoIndex %>"){
			alert("振替元または振替先にログインした店舗コードを選択して下さい");
			return false;
			}
		}  
	}

    
    //
	var xNyuryokuHouhou = $("input[name=rdoNyuryokuHouhou]:checked").val();
	var xQuantity0CheckFlg = false;		//-- 振替数量ALL0チェックフラグ（false：全て数量0、true：数量>0あり）

    if (xNyuryokuHouhou == 1 ){
        var len = $("#idFurikaeDenpyouMeisai_ShokuzaiTbl tbody").children().length;
        
        if (len <= 1){
            alert("食材が設定されていません。");
            // Wait画像非表示
	        afAjaxWaitHide();
		    return false;
        }
        
        var xflag = 0;
        $("[id^='idMeisaiSyokuzaiFurikaeSuryou']").each(function() {
            if( $(this).val().replace(/(^\s+)|(\s+$)/g, "") == "" ){
                alert("明細をキャンセルしたい場合は数量０で入力してください");
                $(this).focus();
                xflag = 1;
                return false;
            }

            //数量のマイナスチェック
            if( $(this).val() < 0 ){
                alert("振替数量がマイナスの値になっています。");
                $(this).focus();
                xflag = 1;
                return false;
            }

            <%' 新規登録で数量>0のデータあり、または、更新時、振替数量ALL0チェックフラグ=true %>
            if ((<%= xFurikaeDenpyouHFCnt %> == 0 && $(this).val().replace(/(^\s+)|(\s+$)/g, "") !=0) || (<%= xFurikaeDenpyouHFCnt %> != 0)) {
                xQuantity0CheckFlg = true;
            }
        });
        
        <%' 単価の必須ﾁｪｯｸ %>
	    $("[id^='idMeisaiSyokuzaiTanka']").each(function() {
		    if( $(this).val().replace(/(^\s+)|(\s+$)/g, "") == "" ){
			    alert("振替単価を入力してください");
                $(this).focus();
                xflag = 1;
                return false;
		    }

            //単価のﾏｲﾅｽﾁｪｯｸ
		    if( $(this).val() < 0 ){
		        alert("振替単価がマイナスの値になっています。");
		        $(this).focus();
		        xflag = 1;
		        return false;
		    }
	    });
        
        
        if(xflag == 1){
            return false;
        }
        
    }else{
        var len = $("#idFurikaeDenpyouMeisai_MenuTbl tbody").children().length;
    
        if (len <= 1){
            alert("ﾒﾆｭｰが設定されていません。");
            // Wait画像非表示
	        afAjaxWaitHide();
		    return false;
        }
        
        var xflag = 0;
        $("[id^='idMeisaiMenuFurikaeSuryou']").each(function() {
            if( $(this).val().replace(/(^\s+)|(\s+$)/g, "") == "" ){
                alert("明細をキャンセルしたい場合は数量０で入力してください");
                $(this).focus();
                xflag = 1;
                return false;
            }

            //数量のマイナスチェック
            if( $(this).val() < 0 ){
                alert("振替数量がマイナスの値になっています。");
                $(this).focus();
                xflag = 1;
                return false;
            }

            <%' 新規登録で数量>0のデータあり、または、更新時、振替数量ALL0チェックフラグ=true %>
            if ((<%= xFurikaeDenpyouHFCnt %> == 0 && $(this).val().replace(/(^\s+)|(\s+$)/g, "") !=0) || (<%= xFurikaeDenpyouHFCnt %> != 0)) {
                xQuantity0CheckFlg = true;
            }
        });
        
        <%' 単価の必須ﾁｪｯｸ %>
	    $("[id^='idMeisaiSyokuzaiTanka']").each(function() {
		    if( $(this).val().replace(/(^\s+)|(\s+$)/g, "") == "" ){
		        alert("振替単価を入力してください。");
                $(this).focus();
                xflag = 1;
                return false;
		    }

	        //単価のﾏｲﾅｽﾁｪｯｸ
		    if( $(this).val() < 0 ){
		        alert("振替単価がマイナスの値になっています。");
		        $(this).focus();
		        xflag = 1;
		        return false;
		    }
	    });
        
        if(xflag == 1){
            return false;
        }
    }

    <%' 数量ALL0ﾁｪｯｸ %>
    if (xQuantity0CheckFlg == false) {
        alert("新規登録で数量が全て０の場合、伝票登録できません");
        $("#idMeisaiSyokuzaiFurikaeSuryou").focus();
        return false;
    }

    <%' 振替日：妥当性チェック%>
	if ($("#idSelYearFrom").val() != "    " || $("#idSelMonthFrom").val() != "  " || $("#idSelDayFrom").val() != "  ") {
		if (!cfValidateIsDate_ById("idSelYearFrom", "idSelMonthFrom", "idSelDayFrom")) {
			return false;
		}
	}
	
	<%' 振替目的：必須チェック%>
	if(Number($("#idSelFurikaeMokutekiSelector").val()) == 0){
	    alert("振替目的が選択されていません")
        $("#idSelFurikaeMokutekiSelector").focus();
        return false;
    }
	
	if(Number($("#idExistFubi").val()) == 1){
	    alert("入力内容に不備があります");
	    return false;
	}
	
	
	//マイナス入力の確認
	var xMinusFlag = false
	$(".MeisaiMenuShokuzaiInput").each(function(i) {
		if ($(this).val() < 0) {
			xMinusFlag = true;
			return false;
		}
	});
	$(".MeisaiShokuzaiInput").each(function(i) {
		if ($(this).val() < 0) {
			xMinusFlag = true;
			return false;
		}
	});
	if (xMinusFlag == true) {
		if (confirm('振替数量がマイナスですがよろしいですか？') == false){return false;}
	}
	
}

<%
'************************************************************************
'*  関数名		: afMenuFurikaeSuryoChange() 
'*  機能概要	: メニューでの入力チェック・処理
'*  引数		: vObj:idオブジェクト
'*  備考		: 
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'*              : Rev 20.10.1  No.191 help-5956 振替伝票のマイナス数量・単価入力を不可とする対応 by 西野
'************************************************************************
%>
function afMenuFurikaeSuryoChange(vObj){
    
    var xLength;
    // name属性に持たせてあるIndexを取得
    var xMenuIdx  = vObj.attr("name");
    var xObjId = vObj.attr("id");
        
    var xMenuBaika = vObj.closest('tr').children('td:eq(3)').text();//売価
    xMenuBaika = xMenuBaika.replace(/,/g,"");
    
    var xMenuGenka = vObj.closest('tr').children('td:eq(5)').text();//原価
    xMenuGenka = xMenuGenka.replace(/,/g,"");
        
    var xMenuSuryou = $('#' + xObjId).val();
    
    
    // 振替数量-数値ﾁｪｯｸ
    if (!cfValidateIsNumeric_ById(xObjId)){
		$("#" + xObjId).focus();
        $("#idExistFubi").val(1);
	    return false;
    }

    // 振替数量-ﾏｲﾅｽﾁｪｯｸ 
    if (Number(xMenuSuryou) < 0 ){
        alert("振替数量がマイナスの値になっています。");
        $("#" + xObjId).focus();
        $("#idExistFubi").val(1);
        return false;
    }
	    
	if(Number(xMenuSuryou) > 9999999.999 || (Number(xMenuSuryou)+'.').match(/\.\d*/)[0].length - 1 > 3){
        alert("数量桁数が制限を超えています。");
        $("#" + xObjId).focus();
        $("#idExistFubi").val(1);
        return false;
    }
    
    var xMenuBaikaKingaku = xMenuBaika * xMenuSuryou;
    //四捨五入
    xMenuBaikaKingaku = Math.round(xMenuBaikaKingaku);  //整数のみ
    
    if (!afNumChk(xMenuBaikaKingaku,8)){
        alert("売価金額が想定以上の数値になっています。");
		$("#" + xObjId).focus();
        $("#idExistFubi").val(1);
        return false;
    } 

    var xMenuGenkaKingaku = xMenuGenka * xMenuSuryou;
    //四捨五入
    xMenuGenkaKingaku = Math.round(xMenuGenkaKingaku);  //整数のみ
    
    if (!afNumChk(xMenuGenkaKingaku,8)){
        alert("原価金額が想定以上の数値になっています。");
		$("#" + xObjId).focus();
        $("#idExistFubi").val(1);
        return false;
    } 
    
    $("#idExistFubi").val(0);
    
    vObj.closest('tr').children('td:eq(4)').text(cfNumericToCommaString(xMenuBaikaKingaku));
    vObj.closest('tr').children('td:eq(6)').text(cfNumericToCommaString(xMenuGenkaKingaku));
}

<%
'************************************************************************
'*  関数名		: afMenuFurikaeSuryoChange() 
'*  機能概要	: 指定桁数の数値かチェックし判定を返却
'*  引数		: vNum:数値 vlen:桁数
'*  備考		: 
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'************************************************************************
%>
function afNumChk(vNum,vlen){
    var xlenCnt = vNum.toString().length;

    if (xlenCnt > vlen){
        return false;
    }
    return true;
}

<%
'************************************************************************
'*  関数名		: afMenuFurikaeSuryoChange() 
'*  機能概要	: 食材での入力チェック・処理
'*  引数		: vObj:idオブジェクト
'*  備考		: 
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'*              : Rev 20.10.1  No.191 help-5956 振替伝票のマイナス数量・単価入力を不可とする対応 by 西野
'************************************************************************
%>
function afShokuzaiFurikaeSuryoChange(vObj){

    // name属性に持たせてあるIndexを取得
    var xSyokuzaiIdx  = vObj.attr("name");
    var xSyokuzaiSuryou = $('#idMeisaiSyokuzaiFurikaeSuryou_' + xSyokuzaiIdx).val();
    var xSyokuzaiTanka = $('#idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx).val();
    var xTekiyo = $('#idMeisaiSyokuzaiTekiyou_' + xSyokuzaiIdx).val();

    // 振替数量-数値ﾁｪｯｸ
    if (!cfValidateIsNumeric_ById('idMeisaiSyokuzaiFurikaeSuryou_' + xSyokuzaiIdx)){
		$('#idMeisaiSyokuzaiFurikaeSuryou_' + xSyokuzaiIdx).focus();
		$("#idExistFubi").val(1);
	    return false;
	}
	
    // 振替数量-ﾏｲﾅｽﾁｪｯｸ 
    if (Number(xSyokuzaiSuryou) < 0 ){
        alert("振替数量がマイナスの値になっています。");
        $('#idMeisaiSyokuzaiFurikaeSuryou_' + xSyokuzaiIdx).focus();
        $("#idExistFubi").val(1);
        return false;
    }

	if(Number(xSyokuzaiSuryou) > 9999999.999 || (Number(xSyokuzaiSuryou)+'.').match(/\.\d*/)[0].length - 1 > 3){
	    alert("数量桁数が制限を超えています。");
	    $('#idMeisaiSyokuzaiFurikaeSuryou_' + xSyokuzaiIdx).focus();
	    $("#idExistFubi").val(1);
	    return false;
	}
	
	//単価-ﾏｲﾅｽﾁｪｯｸ
    if ( Number($("#idMeisaiSyokuzaiTanka_" + xSyokuzaiIdx).val()) < 0 ){
        alert("振替単価がマイナスの値になっています。")
        $('#idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx).focus();
        $("#idExistFubi").val(1);
        return false;
        }
	
	// 単価-数値ﾁｪｯｸ
	if (!cfValidateIsNumeric_ById('idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx)){
		$('#idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx).focus();
		$("#idExistFubi").val(1);
	    return false;
	    }
	
	if(Number(xSyokuzaiTanka) > 9999999.99 || (Number(xSyokuzaiTanka)+'.').match(/\.\d*/)[0].length - 1 > 2){
	    alert("単価桁数が制限を超えています。");
	    $("#idExistFubi").val(1);
	    $('#idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx).focus();
	    return false;
	}
    
    var xSyokuzaiKingaku = xSyokuzaiSuryou * xSyokuzaiTanka;
    //四捨五入
    xSyokuzaiKingaku = Math.round(xSyokuzaiKingaku);  //整数のみ
    
    if (!afNumChk(xSyokuzaiKingaku,8)){
        alert("金額が想定以上の数値になっています。");
		$('#idMeisaiSyokuzaiFurikaeSuryou_' + xSyokuzaiIdx).focus();
		$("#idExistFubi").val(1);
        return false;
    }
    
    //摘要-桁数チェック
    <%' 桁数チェック 50バイト %>
    if (cfValidateLength_ById('idMeisaiSyokuzaiTekiyou_' + xSyokuzaiIdx,50)==false){
        $("#idExistFubi").val(1);
        return false;
    }
    $("#idExistFubi").val(0);
    
    vObj.closest('tr').children('td:eq(5)').text(cfNumericToCommaString(xSyokuzaiKingaku));
}

<%
'************************************************************************
'*	JS関数名    : afChangeMotoTenpoSelector
'*	機能概要    : 振替元店舗セレクター変更時の処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'************************************************************************
%>
function afChangeMotoTenpoSelector(){

	
    <%' 振替元店舗セレクターの初期処理によるonChangeイベントをスルーするための処理  %>
    var xFirstFlg = $("#idFirstFlg").val();
    if (xFirstFlg != 0){
        afDeleteWT($("input[name=rdoNyuryokuHouhou]:checked").val());
        $("[name='rdoNyuryokuHouhou']").removeAttr("disabled");
        $("#idFurikaeDenpyouMeisai_syokuzai tr.meisai").remove();
        $("#idFurikaeDenpyouMeisai_MenuTbl tr.meisai").remove();
        afDeleteWT(3);
        }
    $("#idFirstFlg").val(1);
    
    var xFurikaeSakiSeigyo = $('#idSelFurikaeMokutekiSelector option:selected').attr("name");
        if (xFurikaeSakiSeigyo == "2"){// 振替先店舗部門制御が2の場合は振替元店舗部門を振替先に設定し非活性化
            $("#idFurikaeSakiTenpoSelector").val($('#idFurikaeMotoTenpoSelector').val()).change();
            $("#idFurikaeSakiBumonSelector").val($('#idFurikaeMotoBumonSelector').val()).change();
            $("#idFurikaeSakiTenpoSelector").attr('disabled', 'disabled');
	        $("#idFurikaeSakiBumonSelector").attr('disabled', 'disabled');  
        }
    
    // 伝票番号を引き継いで画面表示される場合の入力制御
    var xintDenpyouBangou;
	xintDenpyouBangou = <%= apintMeisai_DenpyouBangou %>;
	if ( xintDenpyouBangou != 0){
		$("#idSelYearFrom").attr('disabled', 'disabled');
		$("#idSelMonthFrom").attr('disabled', 'disabled');
		$("#idSelDayFrom").attr('disabled', 'disabled');

		$("#idFurikaeSakiTenpoSelector").attr('disabled', 'disabled');
		$("#idFurikaeSakiBumonSelector").attr('disabled', 'disabled');  
	}

	afGetTenpoKnb_ajax($('#idFurikaeMotoTenpoSelector').val())
	afGetTenpoCd_ajax($('#idFurikaeMotoTenpoSelector').val(), 1)

}

<%
'************************************************************************
'*	JS関数名    : afChangeSakiTenpoSelector
'*	機能概要    : 振替先店舗セレクター変更時の処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴	: Rev 14.6.13 新規作成 by 福岡
'************************************************************************
%>
function afChangeSakiTenpoSelector(){
   
   //変更前店舗CDの店舗区分、FC区分を取得
   afGetHenkouMotoTenpoFCKbn_ajax($('#idFurikaeSakiTenpoSelector_TenpoCd').val(), 1)

   afGetTenpoCd_ajax($('#idFurikaeSakiTenpoSelector').val(), 2)

}

<%
'************************************************************************
'*	JS関数名    : afChangeMotoBumonSelector
'*	機能概要    : 振替元部門セレクター変更時の処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'************************************************************************
%>
function afChangeMotoBumonSelector(){

    var xFurikaeSakiSeigyo = $('#idSelFurikaeMokutekiSelector option:selected').attr("name");
        if (xFurikaeSakiSeigyo == "2"){
        
            $("#idFurikaeSakiTenpoSelector").val($('#idFurikaeMotoTenpoSelector').val());
            $("#idFurikaeSakiBumonSelector").val($('#idFurikaeMotoBumonSelector').val());
            $("#idFurikaeSakiTenpoSelector").attr('disabled', 'disabled');
	        $("#idFurikaeSakiBumonSelector").attr('disabled', 'disabled'); 
        }
        // 伝票番号を引き継いで画面表示される場合の入力制御
    var xintDenpyouBangou;
	xintDenpyouBangou = <%= apintMeisai_DenpyouBangou %>;
	if ( xintDenpyouBangou != 0){
	    $("#idSelYearFrom").attr('disabled', 'disabled');
	    $("#idSelMonthFrom").attr('disabled', 'disabled');
	    $("#idSelDayFrom").attr('disabled', 'disabled');

	    $("#idFurikaeSakiTenpoSelector").attr('disabled', 'disabled');
	    $("#idFurikaeSakiBumonSelector").attr('disabled', 'disabled');

	}

}


<%
'************************************************************************
'*	JS関数名    : afChangeMenuFurikaeSuryouMethod
'*	機能概要    : 振替数量変更時の処理（メニュー）
'*	引数        : xIdx 変更した行のインデックス
'*	備考        : 無し
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'************************************************************************
%>
function afChangeMenuFurikaeSuryou(xIdx){
	var xFurikaeSuryou
	xFurikaeSuryou = $("#MeisaiMenuFurikaeSuryou_0").val();
}


<%
'************************************************************************
'*	JS関数名    : afChangeFurikaeDay
'*	機能概要    : 振替日の変更時の処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴	: Rev 13.11.19 新規作成 by 鈴木
'************************************************************************
%>
function afChangeFurikaeDay(){
	afDeleteWT($("input[name=rdoNyuryokuHouhou]:checked").val());
	$("[name='rdoNyuryokuHouhou']").removeAttr("disabled");
	$("#idFurikaeDenpyouMeisai_syokuzai tr.meisai").remove();
	$("#idFurikaeDenpyouMeisai_MenuTbl tr.meisai").remove();
	afDeleteWT(3);
	afGetYoubiFrom();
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
'*	JS関数名    : asChangeNyuryokuHouhouMethod
'*	機能概要    : 入力方法変更時の処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'************************************************************************
%>
function asChangeNyuryokuHouhouMethod() {

	var xNyuryokuHouhouMethod = $("input[name=rdoNyuryokuHouhou]:checked").val();

	switch (xNyuryokuHouhouMethod) {
	
	//【食材/半製品】
	case "<%= P_CON_MEISAI_NYURYOKUHOUHOU_SYOKUZAI %>":
		$("#idFurikaeDenpyouMeisai_syokuzai").show();
		
		// ﾒﾆｭｰ明細TBLの内容を削除
		//$("#idFurikaeDenpyouMeisai_MenuTbl tr td").parent().remove();
		$("#idFurikaeDenpyouMeisai_menu").hide();
		break;
		
	//【メニュー】
	case "<%= P_CON_MEISAI_NYURYOKUHOUHOU_MENU %>": 
		$("#idFurikaeDenpyouMeisai_menu").show();
		//$("#idFurikaeDenpyouMeisai_ShokuzaiTbl tr td").parent().remove();
		$("#idFurikaeDenpyouMeisai_syokuzai").hide();
		break;
	}
}

<%
'************************************************************************
'*	JS関数名    : afDeleteWT
'*	機能概要    : WTS_振替伝票MF_ﾒﾆｭｰ食材・食材テーブルのレコード削除処理
'*	引数        : 処理対象区分/ 1：WTS_振替伝票MF_食材
'*                              2：WTS_振替伝票MF_ﾒﾆｭｰ食材
'*                              3：WTS_振替伝票MF_ﾒﾆｭｰ
'*	備考        : 無し
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function afDeleteWT(vShoriKbn){

    // 画面読み込み時刻取得
    var xData = afAjaxSearch_EscapeSJIS($("#idStartUpDateTime").val());
    var xDataMap = {
        strLogName          : "<% = apstrLogName %>"
		, strStartUpDateTime: xData
		, intShoriKbn       : vShoriKbn
    }
    asDebugShowMap(xDataMap)    
    csAspitAjax({
        name       : "afDeleteWT"
        ,url        : "../tgf430/ajax_Delete_WorkTable.asp"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,data       : xDataMap
        ,success    : function(text, status) { // 正常系処理
            var xstrResult 		= $(text).find("#idResult").val();

            switch (xstrResult) {
                case 'timeout':		// タイムアウト
                    afShowMessage("<%= MSG_ERR001%>");
                    break;
                case 'err':			// エラー
                    afShowMessage("<%= MSG_ERR057%>");
                    break;
                default:	// 正常終了
                    break;
            }
        }
        ,error      : function(text, status) { // 通信タイムアウト時処理
            // ajaxエラー
            afShowMessage("<%= MSG_ERR057%>");
            <%If apblnConst_DebugMode Then%>
            // エラー内容をHTML表示
			$("#divMeisai").html(text);
            $("#divMeisai").show();
            <%End If%>        
        }
        ,complete   : function(text, status) { // 共通後処理
        
        }
    });
    
}



<%
'************************************************************************
'*	JS関数名    : asShokuzaiCheckInput
'*	機能概要    : 食材情報入力部の入力チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'************************************************************************
%>
function asShokuzaiCheckInput(v){
	
	<%'テキスト入力・必須チェック %>
	if (!cfValidateIsBlank_ById("txtTest", "テキスト入力")) {
		return false;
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
'*	JS関数名    : afReloadShokuzaibetsuHyoujiLayerMeisai
'*	機能概要    : 食材別表示ﾚｲﾔｰ名細部表示処理(ajax)
'*	引数        : vMenuCd:ﾒﾆｭｰCD
'*	備考        : 無し
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'*              : Rev 15.1.14  データ修正不可時食材表示機能追加(不具合対応) by tamura
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function afReloadShokuzaibetsuHyoujiLayerMeisai(vMenuCd,xFurikaeSuryo) {
	// 明細Divをクリア
	$("#idSyokuzaibetuHyoujiLayerMeisai").html("");
	$("#idSyokuzaibetuHyoujiLayerMeisai").hide();
	
	// ajaxWait画像を表示
	afAjaxWaitShow()

	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strStartUpDateTime  : afAjaxSearch_EscapeSJIS($("#idStartUpDateTime").val())
		, strMenuCd             : vMenuCd
		, xFurikaeSuryo         : xFurikaeSuryo
		, intReadOnlyFlag       : $("#idLayerReadOnlyFlag").val()
	}

	asDebugShowMap(xDataMap)
    // Ajax実行
	csAspitLoad({
	    selector   : "#idSyokuzaibetuHyoujiLayerMeisai"
        ,name       : "afReloadShokuzaibetsuHyoujiLayerMeisai"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../tgf430/ajax_reload_layer_SyokuzaibetuHyouji.asp"
        ,data       : xDataMap
        ,success    : function(text, status) { // 正常系処理
            switch (text) {
                case 'err':	// エラー
                    afDisplayMessage_SyokuzaibetuHyoujiLayer("<%= MSG_ERR057%>");
                    break;
                case 'timeout':	// エラー
                    afDisplayMessage_SyokuzaibetuHyoujiLayer("<%= MSG_ERR001%>");
                    break;
                case 'data_none':	// 検索データ無し
                    afDisplayMessage_SyokuzaibetuHyoujiLayer("<%= MSG_INF007%>");
                    break;
                default:	// 正常終了
                    // 明細Divを表示化
                    $("#idSyokuzaibetuHyoujiLayerMeisai").show();
                    break;
            }
        }
        ,error      : function(text, status) { // 通信タイムアウト時処理
            // ajaxエラー
            afDisplayMessage_SyokuzaibetuHyoujiLayer("<%= MSG_ERR057%>");
            <%If apblnConst_DebugMode Then%>
            // エラー内容をHTML表示
            $("#idSyokuzaibetuHyoujiLayerMeisai").html(text);
            $("#idSyokuzaibetuHyoujiLayerMeisai").show();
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
'*	JS関数名    : asSyokuzaiHyoujiCheckInput
'*	機能概要    : 食材表示ﾚｲﾔｰ更新時の入力チェック
'*	引数        : 対象区分：vCheckKbn 1.振替数量/2.単価　3.摘要
'*              : オブジェクト名称:vObjNm
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'*              : Rev 14.6.13  引継パラメータ変更(店舗Idx→店舗CD) by 福岡
'*              : Rev 20.10.1  No.191 help-5956 振替伝票のマイナス数量・単価入力を不可とする対応 by 西野
'************************************************************************
%>
function asSyokuzaiHyoujiCheckInput(vCheckKbn,vObjNm,vIdx){
    
    if (vCheckKbn == 1 || vCheckKbn == 2){
        <%' 数値チェック %>
	    if (!cfValidateIsNumeric_ById(vObjNm + vIdx)){
		    $("#"+ vObjNm + vIdx).focus();
	        $("#idExistFubi").val(1);
	        return false;
	    }
	    
	    var xFurikaeSuryo = $(vObjNm + vIdx).val();
	    
	    if(Number(xFurikaeSuryo) > 9999999.999 || (Number(xFurikaeSuryo)+'.').match(/\.\d*/)[0].length - 1 > 3){
            alert("数量桁数が制限を超えています。");
            $("#"+ vObjNm + vIdx).focus();
            $("#idExistFubi").val(1);
            return false;
        }
	    
	    if (vCheckKbn == 2){
	    
	        // 単価-数値ﾁｪｯｸ
            if (!cfValidateIsNumeric_ById(vObjNm + vIdx)){
                //$('#idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx).val("0");
                $("#"+ vObjNm + vIdx).focus();
                //$('#MeisaiSyokuzaiKingaku_' + xSyokuzaiIdx).text("0");
                $("#idExistFubi").val(1);
                return false;
            }
	        
	        <%' ﾏｲﾅｽﾁｪｯｸ(単価) %>
	        if ( Number($("#"+vObjNm + vIdx).val()) < 0 ){
	            alert("振替単価がマイナスの値になっています。");
		        $("#"+ vObjNm + vIdx).focus();
	            $("#idExistFubi").val(1);
	            return false;
	        }
	        
	        var xFurikaeTanka = $(vObjNm + vIdx).val();
	        
	        if(Number(xFurikaeTanka) > 9999999.99 || (Number(xFurikaeTanka)+'.').match(/\.\d*/)[0].length - 1 > 2){
                alert("単価桁数が制限を超えています。");
                $("#idExistFubi").val(1);
                $("#"+ vObjNm + vIdx).focus();
                return false;
            }
	        
	    }
	    
		//単価（調理単位）変更
		var xChoribairitsu = Number($("#idShokuzaibetsu_Bairitu_"+vIdx).val());
		var xInputTanka = Number($("#idInputShokuzaibetsu_Tanka_"+vIdx).val());
		var xTankaChoritanni = Math.round((xInputTanka / xChoribairitsu) * 100) / 100;
		$("#idShokuzaibetsu_ChoriTanka_"+vIdx).text(xTankaChoritanni.toFixed(2));
		
		//金額変更
		var xFurikaeSuryo = Number($("#idShokuzaibetsu_FurikaeSuryo_"+vIdx).html());
		var xSyokuzaiKingaku = Math.round((xInputTanka / xChoribairitsu) * xFurikaeSuryo);
		if (!afNumChk(xSyokuzaiKingaku,8)){
			alert("金額が想定以上の数値になっています。");
			$("#"+ vObjNm + vIdx).focus();
			$("#idExistFubi").val(1);
			return false;
		}
		$("#idShokuzaibetsu_Kingaku_"+vIdx).text(cfNumericToCommaString(xSyokuzaiKingaku));
		
		$("#idExistFubi").val(0);
		
    }else{
        <%' 不正文字チェック（SQL不正文字は削除） %>
        //メニュー名称不正文字削除
        var checkTextId = "#" + vObjNm + vIdx
	    if (!cfValidateSQL_ById(vObjNm + vIdx)) {
	        $("#idExistFubi").val(1);
		    return false;
	    }
	    
	    //摘要-桁数チェック
        <%' 桁数チェック 50バイト %>
        if (cfValidateLength_ById(vObjNm + vIdx,50)==false){
            $("#idExistFubi").val(1);
            return false;
        }
        $("#idExistFubi").val(0);
    }
	
	
}

<%
'************************************************************************
'*  関数名		: afShokuzaiWtUpdateMethod() 
'*  機能概要	: 明細画面（食材）選択時に更新ボタンを押下した際の処理
'*  引数		: なし
'*  備考		: 
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function afShokuzaiWtUpdateMethod(){

    var len = $("#idFurikaeDenpyouMeisai_ShokuzaiTbl tbody").children().length;
    
    if (len <= 1){
        alert("食材が設定されていません。");
        // Wait画像非表示
	    afAjaxWaitHide();
		return false;
    }

    var xstrDataList_GyouBangou		= new Array();  // 行番号(条件用)
    var xstrDataList_Tanka			= new Array();  // 単価（更新用）
    var xstrDataList_FurikaeSuryo	= new Array();  // 振替数量（更新用）
    var xstrDataList_Kingaku		= new Array();  // 金額（更新用）
    var xstrDataList_Tekiyou		= new Array();  // 摘要（更新用）
    
    $("#idFurikaeDenpyouMeisai_ShokuzaiTbl tr.meisai").each(function(i){
	    // 1行あたりの処理
	    xstrDataList_GyouBangou.push($("#MeisaiSyokuzaiGyouBangou_"+ i).val());
	    xstrDataList_Tanka.push($("#idMeisaiSyokuzaiTanka_"+ i).val());
	    xstrDataList_FurikaeSuryo.push($("#idMeisaiSyokuzaiFurikaeSuryou_"+ i).val());
	    var Kingaku = $("#MeisaiSyokuzaiKingaku_"+ i).text().replace(/,/g,"");
	    xstrDataList_Kingaku.push(Kingaku);
	    xstrDataList_Tekiyou.push($("#idMeisaiSyokuzaiTekiyou_"+ i).val());
    });
    // ajaxWait画像を表示
	afAjaxWaitShow();
	
    var xDataMap = {
	      strDataList_GyouBangou    : xstrDataList_GyouBangou.join("\n")
	    , strDataList_Tanka         : xstrDataList_Tanka.join("\n")
	    , strDataList_FurikaeSuryo	: xstrDataList_FurikaeSuryo.join("\n")
	    , strDataList_Kingaku	    : xstrDataList_Kingaku.join("\n")
	    , strDataList_Tekiyou	    : afAjaxSearch_EscapeSJIS(xstrDataList_Tekiyou.join("\n"))
	    , strStartUpDateTime        : afAjaxSearch_EscapeSJIS($("#idStartUpDateTime").val())
    }
    // 食材の振替情報をワークテーブルに更新する(ajax)
    csAspitAjax({
        name       : "afShokuzaiWtUpdateMethod"
        ,url        : "../tgf430/ajax_Update_ShokuzaiWork.asp"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,data       : xDataMap
        ,success    : function(text, status) { // 正常系処理
            var data = text.split(",")
            
            switch(data[0]){
                case "SUCCESS":
                    afFurikaeDenpyouMethod();
                    break;
                case "err":
                    // サーバーエラー
                    afShowMessage("<%= MSG_ERR057%>");
                    // Wait画像非表示
                    afAjaxWaitHide();
                    break;
                case "timeout":
                    // Insert・DeleteなどでのSQLエラー
                    afShowMessage("<%= MSG_ERR001%>");
                    // Wait画像非表示
                    afAjaxWaitHide();
                    break;
            }
        }
        ,error      : function(text, status) { // 通信タイムアウト時処理
            // ajaxエラー
            afDisplayMessage_SyokuzaibetuHyoujiLayer("<%= MSG_ERR057%>");
        }
        ,complete   : function(text, status) { // 共通後処理
        }
    });
  
}

<%
'************************************************************************
'*  関数名		: afMenuWtUpdateMethod() 
'*  機能概要	: 明細画面（ﾒﾆｭｰ）選択時に更新ボタンを押下した際の処理
'*  引数		: なし
'*  備考		: 
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function afMenuWtUpdateMethod(){

   var len = $("#idFurikaeDenpyouMeisai_MenuTbl tbody").children().length;
    
    if (len <= 1){
        alert("ﾒﾆｭｰが設定されていません。");
        // Wait画像非表示
	    afAjaxWaitHide();
		return false;
    }

    var xstrDataList_GyouBangou		= new Array();  // 行番号(条件用)
    var xstrDataList_FurikaeSuryo	= new Array();  // 振替数量（更新用）
    var xstrDataList_Baika			= new Array();  // 売価（更新用）
    var xstrDataList_BaikaKingaku	= new Array();  // 売価金額（更新用）
    var xstrDataList_Genka  		= new Array();  // 原価（更新用）
    var xstrDataList_GenkaKingaku	= new Array();  // 原価金額（更新用）

    $("#idFurikaeDenpyouMeisai_MenuTbl tr.meisai").each(function(i){

	    // 1行あたりの処理
	    xstrDataList_GyouBangou.push($("#MeisaiMenuGyouBangou_"+ i).val());
	    if($("#idMeisaiMenuFurikaeSuryou_"+ i).val().replace(/(^\s+)|(\s+$)/g, "") == ""){
	        xstrDataList_FurikaeSuryo.push(0);
	    }else{
	        xstrDataList_FurikaeSuryo.push($("#idMeisaiMenuFurikaeSuryou_"+ i).val());
	    }
	    //xstrDataList_FurikaeSuryo.push($("#idMeisaiMenuFurikaeSuryou_"+ i).val());
	    xstrDataList_Baika.push($("#MeisaiMenuBaika_"+ i).text().replace(/,/g,""));
	    xstrDataList_BaikaKingaku.push($("#MeisaiMenuBaikaKingaku_"+ i).text().replace(/,/g,""));
	    xstrDataList_Genka.push($("#MeisaiMenuGenka_"+ i).text().replace(/,/g,""));
	    xstrDataList_GenkaKingaku.push($("#MeisaiMenuGenkaKingaku_"+ i).text().replace(/,/g,""));
    });
    
    
    // ajaxWait画像を表示
	afAjaxWaitShow();

    var xDataMap = {
	      strDataList_GyouBangou    : xstrDataList_GyouBangou.join("\n")
	    , strDataList_FurikaeSuryo	: xstrDataList_FurikaeSuryo.join("\n")
	    , strDataList_Baika         : xstrDataList_Baika.join("\n")
	    , strDataList_BaikaKingaku	: xstrDataList_BaikaKingaku.join("\n")
	    , strDataList_Genka         : xstrDataList_Genka.join("\n")
	    , strDataList_GenkaKingaku	: xstrDataList_GenkaKingaku.join("\n")
	    , strStartUpDateTime        : afAjaxSearch_EscapeSJIS($("#idStartUpDateTime").val())
    }
    // 食材の振替情報をワークテーブルに更新する(ajax)
    csAspitAjax({
        name       : "afMenuWtUpdateMethod"
        ,url        : "../tgf430/ajax_Update_MenuWork.asp"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,data       : xDataMap
        ,success    : function(text, textStatus, jqXHR) { // 正常系処理
            var data = text.split(",")
            
            switch(data[0]){
                case "SUCCESS":
                    afFurikaeDenpyouMethod();
                    break;
                case "err":
                    // サーバーエラー
                    afShowMessage("<%= MSG_ERR057%>");
                    // Wait画像非表示
                    afAjaxWaitHide();
                    break;
                case "timeout":
                    // Insert・DeleteなどでのSQLエラー
                    afShowMessage("<%= MSG_ERR001%>");
                    // Wait画像非表示
                    afAjaxWaitHide();
                    break;
            }
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // 通信タイムアウト時処理
            // ajaxエラー
            afDisplayMessage_SyokuzaibetuHyoujiLayer("<%= MSG_ERR057%>");
            // Wait画像非表示
            afAjaxWaitHide();
        }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
        }
    });

  
}

<%
'************************************************************************
'*  関数名		: afFurikaeDenpyouMethod() 
'*  機能概要	: 更新ボタンを押下した際の処理-振替伝票発行処理
'*  引数		: なし
'*  備考		: 
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 21.1.25  No.181 在庫締と在庫操作のタイミング重複時の不正データ生成回避対応（s-1078） by 鈴木
'************************************************************************
%>

function afFurikaeDenpyouMethod(){
    // ajaxWait画像を表示
    afAjaxWaitShow();
    
    <%' 【伝票番号】 %>
    var xblnNewDenpyouFlg = true;
    var xintDenpyouBangou;
    <% if apintMeisai_DenpyouBangou <> "" Then %>
        xintDenpyouBangou = <%= apintMeisai_DenpyouBangou %>;
    xblnNewDenpyouFlg = false;
    <% End If %>
    
    <%' 【振替日】-------------------------------------------------- %>
    var xstrFurikaebi;
    xstrFurikaebi = $("#idSelYearFrom").val() + "/" + $("#idSelMonthFrom").val() + "/" + $("#idSelDayFrom").val();
    <%' 【備考】---------------------------------------------------- %>
    var xstrBikou;
    xstrBikou = $("#idFurikaeMokutekiBikou").val();
    
    <%' 【振替元科目CD】-------------------------------------------- %>
    var xintFurikaeMotoKamokuCd;
    xintFurikaeMotoKamokuCd = $("#idFurikaeMotoKamokuSelector").val();
    <%' 【振替元店舗CD】-------------------------------------------- %>
    var xintFurikaeMotoTenpoCd;
    xintFurikaeMotoTenpoCd = $("#idFurikaeMotoTenpoSelector_TenpoCd").val();

    <%' 【振替元部門CD】-------------------------------------------- %>
    var xintFurikaeMotoBumonCd;
    xintFurikaeMotoBumonCd = $("#idFurikaeMotoBumonSelector").val();
    
    if(Number(xintFurikaeMotoBumonCd) == -1 ){
        xintFurikaeMotoBumonCd = 0
    }
    
    
    <%' 【振替先科目CD】-------------------------------------------- %>
    var xintFurikaeSakiKamokuCd;
    xintFurikaeSakiKamokuCd = $("#idFurikaeSakiKamokuSelector").val();
    <%' 【振替先先舗CD】-------------------------------------------- %>
    var xintFurikaeSakiTenpoCd;

    xintFurikaeSakiTenpoCd = $("#idFurikaeSakiTenpoSelector_TenpoCd").val();

    <%' 【振替先部門CD】-------------------------------------------- %>
    var xintFurikaeSakiBumonCd;
    xintFurikaeSakiBumonCd = $("#idFurikaeSakiBumonSelector").val();
    
    if(Number(xintFurikaeSakiBumonCd) == -1 ){
        xintFurikaeSakiBumonCd = 0
    }
    
    <%' 【入力方法】------------------------------------------------ %>
    var xintNyuryokuHouhou = $("input[name=rdoNyuryokuHouhou]:checked").val()

    <%' 【配送ﾊﾟﾀｰﾝCD】------------------------------------------------ %>
    var xintHaisoPtnCd;
    var xintHaisoPtnCd = $("#idHaisoPtnSelector").val();

    var xDataMap = {
        xintDenpyouBangou           : xintDenpyouBangou
	      , xstrFurikaebi               : afAjaxSearch_EscapeSJIS(xstrFurikaebi)
	      , xstrBikou                   : afAjaxSearch_EscapeSJIS(xstrBikou)
	      , xintFurikaeMotoKamokuCd     : xintFurikaeMotoKamokuCd
	      , xintFurikaeMotoTenpoCd      : xintFurikaeMotoTenpoCd
	      , xintFurikaeMotoBumonCd      : xintFurikaeMotoBumonCd
	      , xintFurikaeSakiKamokuCd     : xintFurikaeSakiKamokuCd
	      , xintFurikaeSakiTenpoCd      : xintFurikaeSakiTenpoCd
	      , xintFurikaeSakiBumonCd      : xintFurikaeSakiBumonCd
	      , xintNyuryokuHouhou          : xintNyuryokuHouhou
	      , xintHaisoPtnCd          	: xintHaisoPtnCd
	      , xstrStartUpDateTime         : afAjaxSearch_EscapeSJIS($("#idStartUpDateTime").val())
	      , xstrKitenDay                : afAjaxSearch_EscapeSJIS("<%= apstrKitenDay %>")
          , strLogName                  : "<% = apstrLogName %>"
    }


    
    csAspitAjax({
        name       : "afFurikaeDenpyouMethod"
        ,url        : "../tgf430/ajax_execute_FurikaeDenpyou.asp"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,data       : xDataMap
        ,success    : function(text, status) { // 正常系処理
            var data = text.split(",")
            
            switch(data[0]){
                case "SUCCESS":
                    // 処理成功
                    $("#hidDenpyouBangou").val(data[1]);
                    if (xblnNewDenpyouFlg == true) {
                        afShowUpdateResult("登録が終了しました。（登録伝票番号：" + data[1] + "）");
			            
                    }else{
                        afShowUpdateResult("更新が終了しました。（登録伝票番号：" + data[1] + "）");

                    }
                    $("#hidDenpyouBangou").val("");
                    break;
    			
                case "ERROR":
                    // サーバーエラー
                    afShowMessage("<%= MSG_ERR057%>");
                    break;
                case "TIMEOUT":
                    // Insert・DeleteなどでのSQLエラー
                    afShowMessage("<%= MSG_ERR001%>");
                    break;
                case "FURIKAE_OVER":
                    // 振替金額の合計値桁数オーバー
                    afShowMessage("振替金額が想定以上の数値のため更新できませんでした。");
                    break;
    			    
                case "SQL_DATA_NONE":
                    // 取得ﾃﾞｰﾀ無し
                    afShowMessage("<%= MSG_INF007%>");
                    break;
    			    
                case "SQL_NG":
                    afShowMessage("<%= MSG_ERR001%>");
                    break;
			    
                case "SHIMEBI_ERROR":
                    afShowMessage("在庫締済みの為、登録・修正は行えません。");
                    break;
			    
                case "UPDATE_DATE_NG":
                    // 取得ﾃﾞｰﾀ無し
                    afShowMessage("『<%=Left(xShime,4) %>年<%=CLng(Right(xShime,2)) %>月度』の在庫締処理が行われていません");
                    break;
                case "NUMBER_OVER_NG":
                    afShowMessage("<%=MSG_ERR054%>");
                    break;
				case "ZAIKO_SHIME":
					afShowMessage("在庫締処理中のため更新処理を行えませんでした。時間をおいて再度実行してください。");
					break;
                default:
                    //在庫締処理中
                    if (data[0].length == 7) {
                        afShowMessage(data[0].substring(0,4) + "年" + data[0].substring(5,7) + "月度の在庫締め処理中です。<br>時間をおいて再度実行してください。");
                        break;	
                    }		
            }
        }
        ,error      : function(text, status) { // 通信タイムアウト時処理
            $("img[name='imgCmdUptate']").hide();
            // Wait画像非表示
            afAjaxWaitHide();
            afShowMessage("<%= MSG_ERR057%>");
        }
        ,complete   : function(text, status) { // 共通後処理
            $("img[name='imgCmdUptate']").hide();
            // Wait画像非表示
            afAjaxWaitHide();
            $("#idFurikaeDenpyouMeisai").hide();
            $("#idFurikaeDenpyouMeisai_syokuzai").hide();
            $("#idFurikaeDenpyouMeisai_menu").hide();
        }
    });
}
<%
'************************************************************************
'*	JS関数名    : afGetTenpoKnb_ajax
'*	機能概要    : 店舗区分再取得(ajax)
'*	引数        : vTenpoCd:店舗CD
'*	備考        : 無し
'*  更新履歴	: Rev 13.11.19 新規作成 by yamamura
'*              : Rev 14.6.13  引継パラメータ変更(店舗Idx→店舗CD) by 福岡
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function afGetTenpoKnb_ajax(vTenpoCd) {
	
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		 strTenpoCd             : vTenpoCd
	}

	csAspitLoad({
	    selector   : "#idDivFurikaeMotoTenpoSelector_TenpoKbn"
        ,name       : "afGetTenpoKnb_ajax"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../tgf430/ajax_Get_TenpoInfo.asp"
        ,data       : xDataMap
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
                    // 明細Divを表示化
                    if ($('#idFurikaeMotoTenpoSelector_TenpoKbn').val()=="2"){
                        $("#idTdHaisoPtnSelector").css("display","block");
                    }else{
                        $("#idTdHaisoPtnSelector").css("display","none");
                    }
            }
        }
        ,error      : function(text, status) { // 通信タイムアウト時処理
            // ajaxエラー
            afShowMessage("<%= MSG_ERR057%>");
        }
        ,complete   : function(text, status) { // 共通後処理
        }
	});

}


<%
'************************************************************************
'*	JS関数名    : afGetTenpoCd_ajax
'*	機能概要    : 店舗CD再取得(ajax)
'*	引数        : vTenpoCd:店舗CD
'*	備考        : 無し
'*  更新履歴	: Rev 14.6.13 新規作成 by 福岡
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function afGetTenpoCd_ajax(vTenpoCd, vMotoSaki) {

    var xLoadDiv;
    
    if (vMotoSaki == 1) {
        xLoadDiv = "#idDivFurikaeMotoTenpoSelector_TenpoCd"
    } else {
        xLoadDiv = "#idDivFurikaeSakiTenpoSelector_TenpoCd"
    }

	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
        strTenpoCd             : vTenpoCd
	  , strGetColumn           : 1
	  , strMotoSaki            : vMotoSaki
	}

	csAspitLoad({
	    selector   : xLoadDiv
        ,name       : "afGetTenpoCd_ajax"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../tgf430/ajax_Get_TenpoInfo.asp"
        ,data       : xDataMap
        ,success    : function(text, status) { // 正常系処理
            switch (text) {
                case 'err':	// エラー
                    afDisplayMessage_SyokuzaibetuHyoujiLayer("<%= MSG_ERR001%>");
                    break;
                case 'data_none':	// 検索データ無し
                    afDisplayMessage_SyokuzaibetuHyoujiLayer("<%= MSG_INF007%>");
                    break;
                default:	// 正常終了
                    break;
            }
        }
        ,error      : function(text, status) { // 通信タイムアウト時処理
            // ajaxエラー
            afDisplayMessage_SyokuzaibetuHyoujiLayer("<%= MSG_ERR057%>");
        }
        ,complete   : function(text, status) { // 共通後処理
        }
	});

}
 
<%
'************************************************************************
'*	JS関数名    : afGetHenkouMotoTenpoFCKbn_ajax
'*	機能概要    : 変更元店舗区分、FC区分再取得(ajax)
'*  引数        : xTenpoCd  :  店舗CD
'*		        : xMotoSaki :  1：変更元、2：変更先
'*	備考        : 無し
'*  更新履歴	: Rev 22.4.11 新規作成 by 横尾
'************************************************************************
%>
function afGetHenkouMotoTenpoFCKbn_ajax(vTenpoCd,vMotoSaki) {

    if(vTenpoCd == ""){
        return
    } 

    // ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
    // ⇒英数字のみの項目をエスケープするべきではありません
    var xDataMap = {
        strTenpoCd             : vTenpoCd
      , strMotoSaki            : vMotoSaki

    }

    csAspitLoad({
        selector   : "#idDivHenkouMotoTenpoSelector_TenpoKbn"
        ,name       : "afGetHenkouMotoTenpoFCKbn_ajax"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../tgf430/ajax_Get_FurikaeHonbuTankaSeigyoInfo.asp"
        ,data       : xDataMap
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
              
            }
        }
        ,error      : function(text, status) { // 通信タイムアウト時処理
            // ajaxエラー
            afShowMessage("<%= MSG_ERR057%>");
        }
        ,complete   : function(text, status) { // 共通後処理

            //変更後店舗CDの店舗区分、FC区分を取得
            afGetHenkouSakiTenpoFCKbn_ajax($('#idFurikaeSakiTenpoSelector').val(), 2)        
        }
    });

    }

    <%
'************************************************************************
'*	JS関数名    : afGetHenkouSakiTenpoFCKbn_ajax
'*	機能概要    : 変更先店舗区分、FC区分再取得(ajax)
'*  引数        : xTenpoCd  :  店舗CD
'*		        : xMotoSaki :  1：変更元、2：変更先
'*	備考        : 無し
'*  更新履歴	: Rev 22.4.11 新規作成 by 横尾
'************************************************************************
%>
function afGetHenkouSakiTenpoFCKbn_ajax(vTenpoCd,vMotoSaki) {

    if(vTenpoCd == ""){
        return
    }
  
    // ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
    // ⇒英数字のみの項目をエスケープするべきではありません
    var xDataMap = {
        strTenpoCd             : vTenpoCd
      , strMotoSaki            : vMotoSaki

    }

    csAspitLoad({
        selector   : "#idDivHenkouSakiTenpoSelector_TenpoKbn"
        ,name       : "afGetHenkouSakiTenpoFCKbn_ajax"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../tgf430/ajax_Get_FurikaeHonbuTankaSeigyoInfo.asp"
        ,data       : xDataMap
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
              
            }
        }
        ,error      : function(text, status) { // 通信タイムアウト時処理
            // ajaxエラー
            afShowMessage("<%= MSG_ERR057%>");
        }
        ,complete   : function(text, status) { // 共通後処理

            //変更元と単価計算方法が変わっていないか判断
            if($('#idFurikaeHonbuTankaHyoujiFlg').val() == "<%= G_CON_FURIKAE_HONBUTANKA_HYOUJI_SEIGYO %>"){
                
                //変わっていたら食材行をクリア
                if( $('#idHenkouMotoTenpoSelector_TenpoKbn').val() != $('#idFurikaeSakiTenpoSelector_TenpoKbn').val() &&
                $('#idFurikaeMotoTenpoSelector_FCKbn').val() != $('#idFurikaeSakiTenpoSelector_FCKbn').val() ){
                    afDeleteWT($("input[name=rdoNyuryokuHouhou]:checked").val());
                    $("[name='rdoNyuryokuHouhou']").removeAttr("disabled");
                    $("#idFurikaeDenpyouMeisai_syokuzai tr.meisai").remove();
                    $("#idFurikaeDenpyouMeisai_MenuTbl tr.meisai").remove();
                    afDeleteWT(3);
                }

             }
        }
});

}


<%
'************************************************************************
'*	JS関数名    : afTargetShokuzaiSentakuMethod
'*	機能概要    : 在庫照会からの遷移時に、食材を選択する処理
'*	引数        : なし
'*	備考        : 追加食材が一つ以上ある場合の処理
'*  更新履歴    : Rev 15.3.30 新規作成 by 末永
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 20.10.1  No.191 help-5956 振替伝票のマイナス数量・単価入力を不可とする対応 by 西野
'************************************************************************
%>
function afTargetShokuzaiSentakuMethod(vShokuzaiCd,vShokuzaiNm,vShokuzaiTani, vIdx){
	//四捨五入
	var xShokuzaiKingaku = 0;//Math.round(xShokuzaiTanka);
	var xIdx;
    var xstrFurikaebi;
    xstrFurikaebi = $("#idSelYearFrom").val() + "/" + $("#idSelMonthFrom").val() + "/" + $("#idSelDayFrom").val();
	xIdx = vIdx;
	
	// ajaxに渡す情報を生成
	var xDataMap =
			{
				strStartUpDateTime  : afAjaxSearch_EscapeSJIS("<% = apstrStartUpDateTime%>")
				, strShokuzaiCd     : afAjaxSearch_EscapeSJIS(vShokuzaiCd)
				, strShokuzaiNm		: afAjaxSearch_EscapeSJIS(vShokuzaiNm)
				, strShokuzaiTani	: afAjaxSearch_EscapeSJIS(vShokuzaiTani)
				, strShokuzaiTanka	: ""
				, xintMaxGyouBangou	: xIdx
				, xintSenniFlg		: 1
				, strFurikaebi		: xstrFurikaebi
				, intTenpoCd		: $("#hidMotoTenpo").val()
				, intBumonCd		: $("#hidMotoBumon").val()
			}
	
    // 選択したメニューを構成する食材をワークテーブルに追加する(ajax)

	csAspitAjax({
	    name       : "afTargetShokuzaiSentakuMethod"
        ,url        : "../common/layer_shokuzai/ajax_Insert_ShokuzaiWork.asp"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,data       : xDataMap
        ,success    : function(rText, status) { // 正常系処理
            var data = rText.split(",")
            if (data[0] == "SUCCESS"){ 
						
                xShokuzaiAddArray.push(vShokuzaiCd);
                $("[name='rdoNyuryokuHouhou']").attr("disabled", "disabled");
                var xintTanka = data[2];
                var xHtml = "<tr class='meisai'>";
                xHtml = xHtml + "<td class='cell_field' id='MeisaiSyokuzaiCode_" + xIdx + "'>" + vShokuzaiCd +  "</td>";
                xHtml = xHtml + "<td class='cell_field'  id='MeisaiSyokuzaiMei_" + xIdx + "'>" + vShokuzaiNm +  "</td>";
                xHtml = xHtml + "<td class='cell_field cell_right' id='MeisaiSyokuzaiFurikaeSuryou_" + xIdx + "'><input class='MeisaiShokuzaiInput' type='text' name='" + xIdx + "' id='idMeisaiSyokuzaiFurikaeSuryou_" + xIdx + "' value='0' maxlength='11' size='12' style='ime-mode:disabled;width:100%;text-align:right'></td>";
                xHtml = xHtml + "<td class='cell_field cell_center' id='MeisaiSyokuzaiTani_" + xIdx + "'>" + vShokuzaiTani +  "</td>";
                <%if Cstr(Session("Wk_ComType"))="3" then %> 
                    xHtml = xHtml + "<td class='cell_field cell_right' id='MeisaiSyokuzaiTanka_" + xIdx + "'><input class='MeisaiShokuzaiInput' type='text' name='" + xIdx + "' id='idMeisaiSyokuzaiTanka_" + xIdx + "' value='" + xintTanka + "' maxlength='10' size='11' style='ime-mode:disabled;width:100%;text-align:right'></td>";
                <%else %> 
                    xHtml = xHtml + "<td class='cell_field cell_right' id='MeisaiSyokuzaiTanka_" + xIdx + "'><input type='hidden' name='" + xIdx + "' id='idMeisaiSyokuzaiTanka_" + xIdx + "' value='" + xintTanka + "' >" + cfNumericToCommaString(xintTanka) + "</td>";
                <%end if %> 

                    xHtml = xHtml + "<td class='cell_field cell_right' id='MeisaiSyokuzaiKingaku_" + xIdx + "'>" + xShokuzaiKingaku + "</td>";
                xHtml = xHtml + "<td class='cell_field' id='MeisaiSyokuzaiTekiyou_" + xIdx + "'><input type='text' class='MeisaiShokuzaiInput' name='txtMeisaiSyokuzaiTekiyou_" + xIdx + "' id='idMeisaiSyokuzaiTekiyou_" + xIdx + "' value='' maxlength='50' style='width:100%;'></td>";
                xHtml = xHtml + "<input type='hidden' id='MeisaiSyokuzaiGyouBangou_" + xIdx+ "' name='" + xIdx + "' value='"+ parseInt(data[1]) +"' />";
                xHtml = xHtml + "</tr>";
						
                // 振替伝票画面の明細TBLにレコードを追加する
                $('#idFurikaeDenpyouMeisai_ShokuzaiTbl').append(xHtml);
						
                // 動的に追加された要素にchangeイベントをバインドする
                $("#idMeisaiSyokuzaiFurikaeSuryou_" + xIdx).bind('change',function(){
                    var xSyokuzaiIdx  = xIdx;
                    var xSyokuzaiSuryou = $("#idMeisaiSyokuzaiFurikaeSuryou_" + xSyokuzaiIdx).val();
                    var xSyokuzaiTanka = $("#idMeisaiSyokuzaiTanka_" + xSyokuzaiIdx).val();
						
                    // 振替数量-数値ﾁｪｯｸ
                    if (!cfValidateIsNumeric_ById("idMeisaiSyokuzaiFurikaeSuryou_" + xSyokuzaiIdx)){
                        $('#idMeisaiSyokuzaiFurikaeSuryou_' + xSyokuzaiIdx).focus();
                        $("#idExistFubi").val(1);
                        return false;
                    }

                    //振替数量-ﾏｲﾅｽﾁｪｯｸ 
                    if (Number(xSyokuzaiSuryou) < 0 ){
                        alert("振替数量がマイナスの値になっています。")
                        $('#idMeisaiSyokuzaiFurikaeSuryou_' + xSyokuzaiIdx).focus();
                        $("#idExistFubi").val(1);
                        return false;
                    }
						
                    if(Number(xSyokuzaiSuryou) > 9999999.999 || (Number(xSyokuzaiSuryou)+'.').match(/\.\d*/)[0].length - 1 > 3){
                        alert("数量桁数が制限を超えています。");
                        $('#idMeisaiSyokuzaiFurikaeSuryou_' + xSyokuzaiIdx).focus();
                        $("#idExistFubi").val(1);
                        return false;
                    }
						
                    //必須
                    if(cfValidateIsBlank_ById('idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx,"振替単価") == false){
                        $('#idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx).focus();
                        $("#idExistFubi").val(1);
                        return false;
                    }
						
                    //単価-ﾏｲﾅｽﾁｪｯｸ
                    if ( Number($("#idMeisaiSyokuzaiTanka_" + xSyokuzaiIdx).val()) < 0 ){
                        alert("振替単価がマイナスの値になっています。")
                        $('#idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx).focus();
                        $("#idExistFubi").val(1);
                        return false;
                    }
						
                    // 単価-数値ﾁｪｯｸ
                    if (!cfValidateIsNumeric_ById('idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx)){
                        $('#idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx).focus();
                        $("#idExistFubi").val(1);
                        return false;
                    }
						
                    if(Number(xintTanka) > 9999999.99 || (Number(xintTanka)+'.').match(/\.\d*/)[0].length - 1 > 2){
                        alert("単価桁数が制限を超えています。");
                        $("#idExistFubi").val(1);
                        $('#idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx).focus();
                        return false;
                    }
						
                    // 金額-桁数ﾁｪｯｸ
                    var xSyokuzaiKingaku = xSyokuzaiSuryou * xintTanka;
                    //四捨五入
                    xSyokuzaiKingaku = Math.round(xSyokuzaiKingaku);
						
                    if (!cfNumChk(xSyokuzaiKingaku,8)){
                        alert("金額が想定以上の数値になっています。");
                        $('#idMeisaiSyokuzaiFurikaeSuryou_' + xSyokuzaiIdx).focus();
                        $("#idExistFubi").val(1);
                        return false;
                    } 
						
                    //摘要-桁数チェック
                    if (cfValidateLength_ById('idMeisaiSyokuzaiTekiyou_'+ xSyokuzaiIdx,50)==false){
                        $("#idExistFubi").val(1);
                        return false;
                    }
                    $("#idExistFubi").val(0);
                    $('#MeisaiSyokuzaiKingaku_' + xSyokuzaiIdx ).text(cfNumericToCommaString(xSyokuzaiKingaku));
                });
					
                // 動的に追加された要素にchangeイベントをバインドする
                $("#"+'idMeisaiSyokuzaiTanka_' + xIdx).bind('change',function(){
                    var xSyokuzaiIdx  = xIdx;
                    var xSyokuzaiSuryou = $('#idMeisaiSyokuzaiFurikaeSuryou_' + xSyokuzaiIdx).val();
                    var xSyokuzaiTanka = $('#idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx).val();
						
                    // 振替数量-数値ﾁｪｯｸ
                    if (!cfValidateIsNumeric_ById('idMeisaiSyokuzaiFurikaeSuryou_' + xSyokuzaiIdx)){
                        $('#idMeisaiSyokuzaiFurikaeSuryou_' + xSyokuzaiIdx).focus();
                        $("#idExistFubi").val(1);
                        return false;
                    }
                    
                    //振替数量-ﾏｲﾅｽﾁｪｯｸ 
                    if (Number(xSyokuzaiSuryou) < 0 ){
                        alert("振替数量がマイナスの値になっています。")
                       $('#idMeisaiSyokuzaiFurikaeSuryou_' + xSyokuzaiIdx).focus();
                       $("#idExistFubi").val(1);
                        return false;
                    }
						
                    if(Number(xSyokuzaiSuryou) > 9999999.999 || (Number(xSyokuzaiSuryou)+'.').match(/\.\d*/)[0].length - 1 > 3){
                        alert("数量桁数が制限を超えています。");
                        $('#idMeisaiSyokuzaiFurikaeSuryou_' + xSyokuzaiIdx).focus();
                        $("#idExistFubi").val(1);
                        return false;
                    }
						
                    //必須
                    if(cfValidateIsBlank_ById('idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx,"振替単価") == false){
                        $('#idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx).focus();
                        $("#idExistFubi").val(1);
                        return false;
                    }
						
                    //単価-ﾏｲﾅｽﾁｪｯｸ
                    if ( Number($("#idMeisaiSyokuzaiTanka_" + xSyokuzaiIdx).val()) < 0 ){
                        alert("振替単価がマイナスの値になっています。")
                        $('#idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx).focus();
                        $("#idExistFubi").val(1);
                        return false;
                    }
						
                    // 単価-数値ﾁｪｯｸ
                    if (!cfValidateIsNumeric_ById('idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx)){
                        $('#idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx).focus();
                        $("#idExistFubi").val(1);
                        return false;
                    }
						
                    if(Number(xintTanka) > 9999999.99 || (Number(xintTanka)+'.').match(/\.\d*/)[0].length - 1 > 2){
                        alert("単価桁数が制限を超えています。");
                        $("#idExistFubi").val(1);
                        $('#idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx).focus();
                        return false;
                    }
						
                    // 金額-桁数ﾁｪｯｸ
                    var xSyokuzaiKingaku = xSyokuzaiSuryou * xintTanka;
                    //四捨五入
                    xSyokuzaiKingaku = Math.round(xSyokuzaiKingaku);
						
                    if (!cfNumChk(xSyokuzaiKingaku,8)){
                        alert("金額が想定以上の数値になっています。");
                        $('#idMeisaiSyokuzaiFurikaeSuryou_' + xSyokuzaiIdx).focus();
                        $("#idExistFubi").val(1);
                        return false;
                    } 
						
                    //摘要-桁数チェック
                    if (cfValidateLength_ById('idMeisaiSyokuzaiTekiyou_'+ xSyokuzaiIdx,50)==false){
                        $("#idExistFubi").val(1);
                        return false;
                    }
						
                    $("#idExistFubi").val(0);
                    $('#MeisaiSyokuzaiKingaku_' + xSyokuzaiIdx ).text(cfNumericToCommaString(xSyokuzaiKingaku));
                });
					
                // 動的に追加された要素にchangeイベントをバインドする
                $("#"+'idMeisaiSyokuzaiTekiyou_' + xIdx).bind('change',function(){
						
                    var xSyokuzaiIdx  = xIdx;
                    var xSyokuzaiSuryou = $('#idMeisaiSyokuzaiFurikaeSuryou_' + xSyokuzaiIdx).val();
                    var xSyokuzaiTanka = $('#idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx).val();
						
                    // 振替数量-数値ﾁｪｯｸ
                    if (!cfValidateIsNumeric_ById('idMeisaiSyokuzaiFurikaeSuryou_' + xSyokuzaiIdx)){
                        $('#idMeisaiSyokuzaiFurikaeSuryou_' + xSyokuzaiIdx).focus();
                        $("#idExistFubi").val(1);
                        return false;
                    }

                    //振替数量-ﾏｲﾅｽﾁｪｯｸ
                    if ( Number(xSyokuzaiSuryou) < 0 ){
                       alert("振替数量がマイナスの値になっています。")
                        $('#idMeisaiSyokuzaiFurikaeSuryou_' + xSyokuzaiIdx).focus();
                        $("#idExistFubi").val(1);
                       return false;
                    }
						
                    if(Number(xSyokuzaiSuryou) > 9999999.999 || (Number(xSyokuzaiSuryou)+'.').match(/\.\d*/)[0].length - 1 > 3){
                        alert("数量桁数が制限を超えています。");
                        $('#idMeisaiSyokuzaiFurikaeSuryou_' + xSyokuzaiIdx).focus();
                        $("#idExistFubi").val(1);
                        return false;
                    }
						
                    //必須
                    if(cfValidateIsBlank_ById('idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx,"振替単価") == false){
                        $('#idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx).focus();
                        $("#idExistFubi").val(1);
                        return false;
                    }
						
                    //単価-ﾏｲﾅｽﾁｪｯｸ
                    if ( Number($("#idMeisaiSyokuzaiTanka_" + xSyokuzaiIdx).val()) < 0 ){
                        alert("振替単価がマイナスの値になっています。")
                        $('#idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx).focus();
                        $("#idExistFubi").val(1);
                        return false;
                    }
						
                    // 単価-数値ﾁｪｯｸ
                    if (!cfValidateIsNumeric_ById('idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx)){
                        $('#idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx).focus();
                        $("#idExistFubi").val(1);
                        return false;
                    }
						
                    if(Number(xintTanka) > 9999999.99 || (Number(xintTanka)+'.').match(/\.\d*/)[0].length - 1 > 2){
                        alert("単価桁数が制限を超えています。");
                        $("#idExistFubi").val(1);
                        $('#idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx).focus();
                        return false;
                    }
						
                    // 金額-桁数ﾁｪｯｸ
                    var xSyokuzaiKingaku = xSyokuzaiSuryou * xintTanka;
                    //四捨五入
                    xSyokuzaiKingaku = Math.round(xSyokuzaiKingaku);
						
                    if (!cfNumChk(xSyokuzaiKingaku,8)){
                        alert("金額が想定以上の数値になっています。");
                        $('#idMeisaiSyokuzaiFurikaeSuryou_' + xSyokuzaiIdx).focus();
                        $("#idExistFubi").val(1);
                        return false;
                    } 
						
                    //摘要-桁数チェック
                    <%' 桁数チェック 50バイト %>
                    if (cfValidateLength_ById('idMeisaiSyokuzaiTekiyou_'+ xSyokuzaiIdx,50)==false){
                        $("#idExistFubi").val(1);
                        return false;
                    }
						
                    $("#idExistFubi").val(0);
                });
            }
            if (xShokuzaiCnt > xIdx + 1) {
                afTargetShokuzaiSentakuMethod(xShokuzaiCdTbl[xIdx + 1],xShokuzaiNmTbl[xIdx + 1], xShokuzaiTaniTbl[xIdx + 1],xIdx + 1);
            } else {
                $("#idFurikaeDenpyouMeisai_ShokuzaiTbl").show();
                afAjaxWaitHide();
            } 
        }
        ,error      : function(jqXHR, status, errorThrown) { // 通信タイムアウト時処理
        }
        ,complete   : function(jqXHR, status) { // 共通後処理
        }
	});

}

// -->
</script>
<%



End Sub
%>

