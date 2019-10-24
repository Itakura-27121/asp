<!-- command_js.asp -->
<%
'************************************************************************
'*  ファイル名: command_js.asp
'*  機能概要　: コマンド画面用JavaScript
'*  備考　　　:
'*  更新履歴　: Rev.11.8.1 新規作成 by 田坂
'*			  : Rev 18.8.6 No.18_035  売上カレンダーと売上比較分析の対象曜日に祝日項目の追加(s-831) by 松尾み
'************************************************************************
%>
<script type="text/javascript">
//=================================================
// 画面ロード時
//=================================================
$(function () {
		
    //詳細分析非表示
    $("#imgDetail").hide();

    //------------------------------------------------
    // 日計比較押下時処理
    //------------------------------------------------
    $("#imgNikkei").click(function () {
		asjload(<%= P_CON_PHASE_HIKAKU_NIKKEI %>);
    });

    //------------------------------------------------
    // 時間帯比較押下時処理
    //------------------------------------------------
    $("#imgJikantai").click(function () {
		asjload(<%= P_CON_PHASE_HIKAKU_JIKANTAI %>);
    });
    
    //------------------------------------------------
    // 時間比較押下時処理
    //------------------------------------------------
    $("#imgJikan").click(function () {
		asjload(<%= P_CON_PHASE_HIKAKU_JIKAN %>);
    });
    
    //------------------------------------------------
    // 部門比較押下時処理
    //------------------------------------------------
    $("#imgBumon").click(function () {
		asjload(<%= P_CON_PHASE_HIKAKU_BUMON %>);
    });
    
    //------------------------------------------------
    // メニュー比較押下時処理
    //------------------------------------------------
    $("#imgMenu").click(function () {
		asjload(<%= P_CON_PHASE_HIKAKU_MENU %>);
    });
    
})
    
//=================================================
// 検索処理
//=================================================
function asjload(jPhase){
	var jKigyoCD
	var jTenpoIdx
	var jBunsekiGroup
	
 	if ($("input[name=nextSearchExecuteFlg]").val() != "1" || $("#ExecuteCommand").val()==""){
	//画面遷移でない場合、または画面遷移5画面以内に売上比較分析が無い場合

		 //入力チェック
		 if (!csjInputChk()){
		 	return false;
		 }

		//クッキー保存
		asjSaveCookieData();

		//検索条件のCookie保存(ﾍﾟｰｼﾞ遷移用)
		asjSetCookieForPageMove(jPhase);

		//企業コード設定
		switch ("<%= Session("PROCID") %>") {
		case "<%= P_CON_PROGRAM_ID_HONBU %>":
		case "<%= P_CON_PROGRAM_ID_SVR %>":
			jKigyoCD = <%= Session("Wk_ComCD") %>;
			break;
		default:
		    jKigyoCD = $("#idKigyoSelector").val()
		}

		//店舗Idx設定
		if ("<%= Cstr(apintTenpoKbn) %>" != "<%= CON_TENPO %>"){
			jTenpoIdx = ""+$("#idTenpoSelector").val()
		}else{
			jTenpoIdx = 0
		}
	
		//分析グループコード設定
		jBunsekiGroup = String($("#selBunsekiGroup option:selected").val());
		
	}else{
	//画面遷移時
		//企業コード設定
		jKigyoCD = $("#idSelect_Kigyo_InitValue").val();

		//店舗Idx設定
		jTenpoIdx = $("#idSelect_Tenpo_InitValue").val();
		
		//分析グループコード設定
		jBunsekiGroup = String($("#idSelect_BunsekiGroup_InitValue").val());
		
		$("input[name=nextSearchExecuteFlg]").val(0);
	}

	 //ボタン非表示
	 asjDisplayProcessing(true,true,true);
	 
	//出力条件ボタン制御
	$("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA %>");
	$("#idSearchLayer").attr("alt","出力条件を表示します");
	 
//	 $(".divTitleBox3").text($(".divTitleBox3").text() + "\n              " + new Date())
	 
	 //Ajax処理
	 $("#divMeisai_jouken").load("../tar810/ajax.asp"
	, {
	 processing			    : jPhase
	,rdoDateKikan		    : $("input[name=rdoDateKikan]:checked").val()
	,hidJyoken			    : $("input[name=rdoDateJyoken]:checked").val()
	,TaisyoFrom_Year	    : $("#idFromYear").val()
	,TaisyoFrom_Month	    : $("#idFromMonth").val()
	,TaisyoFrom_Day         : $("#idFromDay").val()
	,TaisyoTo_Year		    : $("#idToYear").val()
	,TaisyoTo_Month         : $("#idToMonth").val()
	,TaisyoTo_Day           : $("#idToDay").val()
	,selKigyoList           : jKigyoCD
	,selTenpoList           : jTenpoIdx
	,kitenbi                : $("#idSelect_Common_KitenDay").val()
	,rdoHikakuTaishou	    : $("input[name=rdoHikakuTaishou]:checked").val()
	,Youbi_niti			    : $("#chkTaishouYoubi_1").attr("checked")
	,Youbi_getu			    : $("#chkTaishouYoubi_2").attr("checked")
	,Youbi_ka			    : $("#chkTaishouYoubi_3").attr("checked")
	,Youbi_sui			    : $("#chkTaishouYoubi_4").attr("checked")
	,Youbi_moku			    : $("#chkTaishouYoubi_5").attr("checked")
	,Youbi_kin			    : $("#chkTaishouYoubi_6").attr("checked")
	,Youbi_do			    : $("#chkTaishouYoubi_7").attr("checked")
    ,Youbi_Holiday		    : $("#chkTaishouYoubi_Holiday").attr("checked")
	,Youbi_Before_Holiday	: $("#chkTaishouYoubi_BeforeHoliday").attr("checked")
    ,rdoHoliday_HikakuSettei: $("input[name=rdoHoliday_HikakuSettei]:checked").val()
	,JunuriFrom			    : asChgStrToNum($("#txtJunuriFrom").val())
	,JunuriTo			    : asChgStrToNum($("#txtJunuriTo").val())
	,YosanFrom			    : asChgStrToNum($("#txtYosanFrom").val())
	,YosanTo			    : asChgStrToNum($("#txtYosanTo").val())
	,KyakusuFrom		    : asChgStrToNum($("#txtKyakusuFrom").val())
	,KyakusuTo			    : asChgStrToNum($("#txtKyakusuTo").val())
	,KyakusuYosanFrom	    : asChgStrToNum($("#txtKyakusuYosanFrom").val())
	,KyakusuYosanTo		    : asChgStrToNum($("#txtKyakusuYosanTo").val())
	,rdoHikakuKoumoku	    : $("input[name=rdoHikakuKoumoku]:checked").val()
	,rdoHyoujijun		    : $("input[name=rdoHyoujijun]:checked").val()
    ,selBunsekiGroup	    : jBunsekiGroup
	}
	, function(text, status) {
//	 $(".divTitleBox3").text($(".divTitleBox3").text() + "\n              " + new Date())
	    if (asjExecute_CallBack(text, status)){
			//検索実行押下時、詳細分析ボタン表示
	 		$("#imgDetail").show();
		}
//	 $(".divTitleBox3").text($(".divTitleBox3").text() + "\n              " + new Date())
	})
}
</script>
