<!-- command_js.asp -->
<%
'************************************************************************
'*  ファイル名: command_js.asp
'*  機能概要　: コマンド画面用JavaScript
'*  備考　　　:
'*  更新履歴　: Rev.11.7.13 新規作成 by 田坂
'*          　: Rev.19.9.4   No.18_051 売上データ取込設定（売上区分設定）に売上区分「現金」を項目追加(s-893) by 廣瀬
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
	}else{
	//画面遷移時
		//企業コード設定
		jKigyoCD = $("#idSelect_Kigyo_InitValue").val();

		//店舗Idx設定
		jTenpoIdx = $("#idSelect_Tenpo_InitValue").val();
	}

	 //ボタン非表示
	 asjDisplayProcessing(true,true,true);
	 
	//出力条件ボタン制御
	$("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA %>");
	$("#idSearchLayer").attr("alt","出力条件を表示します");
	 
	 //Ajax処理
	 $(jTarget).load("../tar830/crw.asp"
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
	,Naiyou				: $("input[name=rdoNaiyou]:checked").val()
	,Shuturyoku			: $("input[name=rdoShuturyoku]:checked").val()
	,hidPage			: csGetCookie('hidPage')
	,hidDate			: csGetCookie('hidDate')
	,hidTime			: csGetCookie('hidTime')
    ,hidProcId          : $("#idKeepProcId").val()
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
