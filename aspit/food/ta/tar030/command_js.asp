<!-- command_js.asp -->
<%
'************************************************************************
'*  ファイル名: command_js.asp
'*  機能概要　: コマンド画面用JavaScript
'*  備考　　　:
'*  更新履歴　: Rev.11.7.7 新規作成 by 田坂
'*  　　　　　: Rev.13.2.27 IN/OUT別時間別売上一覧追加(虎Corp) by 福岡
'*            : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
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
    // 検索実行押下時処理
    //------------------------------------------------
    $("#imgSearch").click(function () {
            
		asjload("#divMeisai_jouken",<%= P_CON_PHASE_SEARCH %>);
		   
    });

    //------------------------------------------------
    // プレビュー押下時処理
    //------------------------------------------------
    $("#imgPreview").click(function () {
			
		asjload("#divMeisaiForPDF",<%= P_CON_PHASE_PREVIEW %>);
    });
    
    //------------------------------------------------
    // グラフ出力押下時処理
    //------------------------------------------------
    $("#imgGraph").click(function () {
		asjload("#divMeisaiForPDF",$("input[name=rdoGraph]:checked").val());
    });
    
})
    
//=================================================
// 検索処理
//=================================================
function asjload(jTarget,jPhase){
	var jKigyoCD
	var jTenpoIdx

 	if ($("input[name=nextSearchExecuteFlg]").val() != "1"){
	//画面遷移でない場合
		//クッキー保存
		asjSaveCookieData();

		 //入力チェック
		 if (!csjInputChk()){
		 	return false;
		 }

		//企業コード設定
		switch ("<%= Session("PROCID") %>") {
		case "<%= P_CON_PROGRAM_ID_HONBU %>":
		case "<%= P_CON_PROGRAM_ID_SVR %>":
// Add -S- Rev 13.2.27
		case "<%= P_CON_PROGRAM_ID_HONBU_TORA %>":
		case "<%= P_CON_PROGRAM_ID_SVR_TORA %>":
// Add -S- Rev 13.2.27
			jKigyoCD = <%= Session("Wk_ComCD") %>;
			break;
		default:
		    jKigyoCD = $("#idKigyoSelector").val()
		}
	
		//店舗Idx設定
		if ("<%= Cstr(apintTenpoKbn) %>" != "<%= CON_TENPO %>"){
			jTenpoIdx = ""+$("#idTenpoSelector").val()
// Add -S- Rev 13.2.27
			// 検索時、店舗セレクトをクリア
			if (jPhase == <%= P_CON_PHASE_SEARCH %>){
				$("#hidselTenpo_meisai").val("0");
			}
// Add -E- Rev 13.2.27
		}else{
			jTenpoIdx = 0
		}

	}else{
	//画面遷移時
		//企業コード設定
		jKigyoCD = $("#idSelect_Kigyo_InitValue").val();

		//店舗Idx設定
		jTenpoIdx = $("#idSelect_Tenpo_InitValue").val();

	}	
	
	//ボタン非表示
	asjDisplayProcessing(true,true,true);

	//検索条件非表示
	$("#divKensaku").hide();

	//出力条件ボタン制御
	$("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA %>");
	$("#idSearchLayer").attr("alt","出力条件を表示します");

// Add -S- Rev 13.2.27
	var jOutputType = 0;
	
	if ($("input[name=rdoOutputType]:checked").val()){
		jOutputType = $("input[name=rdoOutputType]:checked").val();
	}
// Add -E- Rev 13.2.27

	 //Ajax処理
	 $(jTarget).load("../tar030/crw.asp"
	, {
	 processing			: jPhase
	,rdoDateKikan		: $("input[name=rdoDateKikan]:checked").val()
	,hidJyoken			: $("input[name=rdoDateJyoken]:checked").val()
	,TaisyoFrom_Year	: $("#idFromYear").val()
	,TaisyoFrom_Month	: $("#idFromMonth").val()
	,TaisyoFrom_Day     : $("#idFromDay").val()
	,TaisyoTo_Year		: $("#idToYear").val()
	,TaisyoTo_Month     : $("#idToMonth").val()
	,TaisyoTo_Day       : $("#idToDay").val()
	,selKigyoList       : jKigyoCD
	,selTenpoList       : jTenpoIdx
	,kitenbi            : $("#idSelect_Common_KitenDay").val()
	,hidPrevFlg			: jPhase
	,hidJikan			: $("input[name=rdoJikan]:checked").val()
	,hidSort			: $("input[name=rdoSortOrder]:checked").val()
	,Shuturyoku			: $("input[name=rdoShuturyoku]:checked").val()
	,hidPage			: csGetCookie('hidPage')
	,hidDate			: csGetCookie('hidDate')
	,hidTime			: csGetCookie('hidTime')
// Add -S- Rev 13.2.27
	,ToraCorpFlg		: $("input[name=hidToraCorpFlg]").val()
	,OutputType			: jOutputType
	,hidProcId			: $("input[name=hidProcId]").val()
// Add -E- Rev 13.2.27
	}
	, function(text, status) {
	    if (asjExecute_CallBack(text, status)){
	 		if (jPhase == <%= P_CON_PHASE_SEARCH %>){
				//検索実行押下時、詳細分析ボタン表示
	 			$("#imgDetail").show();
	 			asjSetCookieForPageMove(<%=P_CON_PHASE_SEARCH%>);
			}
		}
	})
}
</script>
