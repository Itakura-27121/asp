<!-- kensaku_js.asp -->
<%
'************************************************************************
'*  ファイル名　  : kensaku_js.asp
'*  機能概要　　　: 検索部・コマンド部用JavaScript
'*  備考　　　　　:
'*  更新履歴　　  : 2011/06/20 Rev 11.6.17 新規作成  by 池松
'*  　　　　　　　: Rev 13.1.24 直営FC別売上表示機能追加 by 神田
'*                : Rev 16.5.23  [No.16_011] 検索条件制御(売上一部機能) by 江崎
'*                : Rev 19.10.29 No.19_035  ios12,android9対応(s-978) by 川浪
'*                : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'************************************************************************
Const P_CON_SELECT_KIGYO  = "0"         '企業セレクトボックス
Const P_CON_SELECT_TENPO  = "3"         '店舗セレクトボックス
%>

<%
Sub asCreateJavascriptForSearch()
'************************************************************************
'*  関数名　　: Sub asCreateJavascriptForSearch() 
'*  機能概要　: 検索部用JavaScript関数
'*  備考　　　:
'*  更新履歴　: 2011/06/20 Rev 11.6.17 新規作成  by 池松
'*  　　　　　: Rev 13.1.24 直営FC別売上表示機能追加 by 神田
'*            : Rev 16.5.23  [No.16_011] 検索条件制御(売上一部機能) by 江崎
'*            : Rev 19.10.29 No.19_035  ios12,android9対応(s-978) by 川浪
'*            : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'************************************************************************
%>
<script Language="JavaScript">
<!--
    var xSelId;

$(function () {
    //------------------------------------------------
    // 出力条件指定(出力条件変更)押下時処理
    //------------------------------------------------
    $("#idSearchLayer").click(function () {
        $("#divKensaku").toggle()
		if ($("#divKensaku").is(':visible')){
		    $("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA %>");
		    $("#idSearchLayer").attr("alt","出力条件を非表示にします");
		    $("#idTenpoSelector").css("display","");
		    $("#idKigyoSelector").css("display","");
		}else{
		    $("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA %>");
		    $("#idSearchLayer").attr("alt","出力条件を表示します");
		}
			
		//企業ｾﾚｸﾄを表示する
		if ($("#idKigyoSelector").length > 0){
			$("#idKigyoSelector").css("display","");
		}
		//店舗ｾﾚｸﾄを表示する
		if ($("#idTenpoSelector").length > 0){
			$("#idTenpoSelector").css("display","");
		}
    });


    //------------------------------------------------
    // 出力区分押下時処理
    //------------------------------------------------
	$("input[name=rdoFcChokuei]").click(function () {
		asjChangeFcChokuei();
	});




    //------------------------------------------------
    // 参照期間再表示
    //------------------------------------------------
	<%' 管理者ログイン以外 ' %>
    <% If Trim(Session("ComType")) <> CON_ASPIT Then %>
        $("#idKigyoSelector").change(function(){
            if ($("#idSanshoSel").val() != $("#idKigyoSelector").val()) {
                asDispSanshoDate("<%=P_CON_SELECT_KIGYO%>");
            }
        })

        <%' FCｼﾞｰ・FCｻﾞｰ・SVRログインのときのみ ' %>
        <% If (CLng(Right(Trim(CStr(SESSION("PROCID"))), 1)) = SYS_PORTAL_ID_LOGIN_KBN_SVR) Or _
              (CLng(Right(Trim(CStr(SESSION("PROCID"))), 1)) = SYS_PORTAL_ID_LOGIN_KBN_SOR) Or _
              (CLng(Right(Trim(CStr(SESSION("PROCID"))), 1)) = SYS_PORTAL_ID_LOGIN_KBN_SEE) Then %>
            <%' 企業が選択されている場合と企業セレクタが存在しない場合は処理を行わない ' %>
               $("#idTenpoSelector").change(function(){
                   if (($("#idKigyoSelector").val()  == undefined) || ($("#idKigyoSelector").val() == "0")) {
                       if ($("#idTenpoSelector").val() != null) {
                           if ($("#idSanshoSel").val() != $("#idTenpoSelector").val()) {
                               asDispSanshoDate("<%=P_CON_SELECT_TENPO%>");
                           }
                       }
                   }
               })

            <%' 検索ウインドウで選択された際、changeイベントが起こらないため、検索レイヤーのclose時のイベントで処理を行う ' %>
            cfPostClosePopup = function() {
                if (($("#idKigyoSelector").val()  == undefined) || ($("#idKigyoSelector").val() == "0")) {
                    if ($("#idTenpoSelector").val() != null) {
                        asDispSanshoDate("<%=P_CON_SELECT_TENPO%>");
                    }
                }
            };

        <% End If %>

    <% End If %>

    //-------------------------------------------------------
    // 参照期間再表示に伴い、カレンダのFromも変更される
    //-------------------------------------------------------
    $('#idCalenderFrom1').click(function(){
        csSetCalender('idFromYear','idFromMonth','idFromDay','対象From','',cfGetYoubi_From,$("#idTaCommon_MinYear_Day_From").val(),$("#idTaCommon_MaxYear_Day_From").val(),10,100);
    });
    $('#idCalenderTo1').click(function(){
        csSetCalender('idToYear','idToMonth','idToDay','対象To','',cfGetYoubi_To,$("#idTaCommon_MinYear_Day_To").val(),$("#idTaCommon_MaxYear_Day_To").val(),10,100);
    });    
})

// ==========================================
// 機能概要: ﾏｽﾀﾃﾞｰﾀなしｴﾗｰ時、項目非表示
// ==========================================
function asjSetItemHide(jErrCd){
	
	if(jErrCd == 2 || jErrCd == 3){
		asjSetImgKensakuDisplay(0);		// 検索実行ボタン
		asjSetImgPrevDisplay(0);		// プレビューボタン
		asjSetImgBunsekiDisplay(0);		// 詳細分析ボタン
		asjSetImgPdfSetDisplay(0);		// 帳票設定ボタン
	
		// ﾀｲﾄﾙ部横(検索条件表示)ﾎﾞﾀﾝ
		$("#idSearchLayer").hide();
	}
}

// ==========================================
// 機能概要: ｺﾏﾝﾄﾞ(検索実行)ﾎﾞﾀﾝ表示切替
// ==========================================
function asjSetImgKensakuDisplay(jFlg){
	if (jFlg == 0){
		$("#imgSearch").hide();
	}else{
		$("#imgSearch").show();
	}
}

// ==========================================
// 機能概要: ｺﾏﾝﾄﾞ(ﾌﾟﾚﾋﾞｭｰ)ﾎﾞﾀﾝ表示切替
// ==========================================
function asjSetImgPrevDisplay(jFlg){
	if (jFlg == 0){
		$("#imgPreview").hide();
	}else{
		$("#imgPreview").show();
	}
}

// ==========================================
// 機能概要: ｺﾏﾝﾄﾞ(詳細分析)ﾎﾞﾀﾝ表示切替
// ==========================================
function asjSetImgBunsekiDisplay(jFlg){
	if (jFlg == 0){
		$("#imgDetail").hide();
	}else{
		$("#imgDetail").show();
	}
}

// ==========================================
// 機能概要: ｺﾏﾝﾄﾞ(帳票設定)ﾎﾞﾀﾝ表示切替
// ==========================================
function asjSetImgPdfSetDisplay(jFlg){
	if (jFlg == 0){
		$("#imgPdfBase").hide();
	}else{
		$("#imgPdfBase").show();
	}
}

// ==========================================
// 機能概要: 明細ボタン(全データ出力・選択データ出力)表示切替
// ==========================================
function asjSetImgMeisaiButtonSetDisplay(jFlg){
	if (jFlg == 0){
		$("#btnPrevData").hide();
		$("#btnNextData").hide();
		$("#btnOutPDFAll").css('visibility', 'hidden');
		$("#btnOutPDF").css('visibility', 'hidden');
		$("#btnOutPDFForTenpo").css('visibility', 'hidden');
	}else{
		$("#btnPrevData").show();
		$("#btnNextData").show();
		$("#btnOutPDFAll").css('visibility', 'visible');
		$("#btnOutPDF").css('visibility', 'visible');
		$("#btnOutPDFForTenpo").css('visibility', 'visible');
	}
}

// ==========================================
// 機能概要: 検索条件のCookie保存
// ==========================================
function asjSetCookie(){
	csSetCookie("RdoJyoken",$("input[name=rdoDateJyoken]:checked").val());		// 対象期間(年月日)
	csSetCookie("RdoKikan" ,$("input[name=rdoDateKikan]:checked").val());		// 対象期間条件(単日/範囲)
	csSetCookie("RdoSort"  ,$("input[name=rdoSort]:checked").val());			// 出力順
	if ( $("input[name=rdoFcChokuei]").length ){
		csSetCookie("RdoFcChokuei",$("input[name=rdoFcChokuei]:checked").val());	// 出力区分
	}
	if (frmKensaku.hidTenpoKbn.value == "1"){
		csSetCookie("RdoShuturyoku",$("input[name=rdoShuturyoku]:checked").val());		// 出力内容(店舗別の場合)
		csSetCookie("RdoShuturyoku_Fc",$("input[name=rdoShuturyoku_Fc]:checked").val());// 出力内容(直営/FC別の場合)
	}

	// 検索条件Cookie保存用hidden項目への値セット
	asjSethidItemsForSearch();
}

// ==========================================
// 機能概要: 出力区分の押下処理
// ==========================================
function asjChangeFcChokuei(){

	if ( $("input[name=rdoFcChokuei]").length ){
		if ( $("input[name=rdoFcChokuei]:checked").val()=='1' ){
			//直営／ＦＣ別
			$("#divShuturyoku_Tenpo").hide();
			$("#divShuturyoku_FcChokuei").show();
			$('.td-select-tenpo').hide();
			$('.td-select-fc-owner').show();
		}else{
			//店舗別
			$("#divShuturyoku_Tenpo").show();
			$("#divShuturyoku_FcChokuei").hide();
			$('.td-select-tenpo').show();
			$('.td-select-fc-owner').hide();
		}
	}
}


// ==========================================
// 機能概要: 検索条件用隠し項目設定
// ==========================================
function asjSethidItemsForSearch(){

	// 対象期間
	if(frmKensaku.selFromYear) {frmKensaku.hidSelYF.value = frmKensaku.selFromYear.value;}	// 対象年（FROM)
	if(frmKensaku.selFromMonth){frmKensaku.hidSelMF.value = frmKensaku.selFromMonth.value;}	// 対象月（FROM)
	if(frmKensaku.selFromDay)  {frmKensaku.hidSelDF.value = frmKensaku.selFromDay.value;}	// 対象日（FROM)
	if(csGetCookie("RdoKikan") == 2){
		if(frmKensaku.selToYear) {frmKensaku.hidSelYT.value = frmKensaku.selToYear.value;}	// 対象年(TO)
		if(frmKensaku.selToMonth){frmKensaku.hidSelMT.value = frmKensaku.selToMonth.value;}	// 対象月(TO)
		if(frmKensaku.selToDay)  {frmKensaku.hidSelDT.value = frmKensaku.selToDay.value;}	// 対象日(TO)
	}
	
	frmKensaku.hidRdoJyoken.value = $("input[name=rdoDateJyoken]:checked").val();			// 対象期間(年/月/日)
	frmKensaku.hidRdoKikan.value  = $("input[name=rdoDateKikan]:checked").val();			// 対象期間(単日/範囲)
	frmKensaku.hidRdoSort.value   = $("input[name=rdoSort]:checked").val();					// 出力順
	if ( $("input[name=rdoFcChokuei]").length ){
		frmKensaku.hidRdoFcChokuei.value = $("input[name=rdoFcChokuei]:checked").val();		// 出力区分
	}
	
	frmKensaku.hidSelRank.value  = frmKensaku.selRankList.value;	// ﾗﾝｸ
	frmKensaku.hidSelKigyo.value = frmKensaku.selKigyo.value;		// 企業CD
	
	// 選択店舗CDを隠し項目にｾｯﾄ
	// 本部ﾛｸﾞｲﾝ時は、ﾏﾙﾁｾﾚｸﾄﾎﾞｯｸｽより選択された店舗ﾘｽﾄ
	if (frmKensaku.hidTenpoKbn.value == "1"){
		frmKensaku.hidSelTenpo.value         = asjGetMultipleValue(frmKensaku.selTenpoList);
		if ( frmKensaku.selKigyoFcOwnerList ){
			frmKensaku.hidSelFcKigyo.value   = asjGetMultipleValue(frmKensaku.selKigyoFcOwnerList);
		}
		frmKensaku.hidRdoShuturyoku.value    = $("input[name=rdoShuturyoku]:checked").val();
		frmKensaku.hidRdoShuturyoku_Fc.value = $("input[name=rdoShuturyoku_Fc]:checked").val();
	}else{
		// 店舗ﾛｸﾞｲﾝ時は、ﾛｸﾞｲﾝ店舗ｺｰﾄﾞ
		frmKensaku.hidSelTenpo.value         = frmKensaku.selTenpoList.value;
		frmKensaku.hidRdoShuturyoku.value    = 0;
		frmKensaku.hidRdoShuturyoku_Fc.value = 0;
	}
	
	// PDF出力設定(Cookie値より取得)
	frmKensaku.hidPage.value = csGetCookie('hidPage');
	frmKensaku.hidDate.value = csGetCookie('hidDate');
	frmKensaku.hidTime.value = csGetCookie('hidTime');
}

// ==========================================
// 機能概要: 検索条件のCookie保存(ﾍﾟｰｼﾞ遷移用)
// ==========================================
function asjSetCookieForPageMove(){

	// 検索条件のCookie保存(画面遷移用)
	// 検索条件全てを連想配列にして保存
	var kensakudata = new Array();
	var vackflg;
	var count;
	var jTenpoTani = frmKensaku.hidRdoFcChokuei.value;
	
	if (String(jTenpoTani)=='1'){
		//直営／FC別
		jTenpoTani = 5;
	}else{
		//店舗別
		jTenpoTani = 3;
	}
	
	backflg = frmKensaku.hidBackflg.value;
	count   = frmKensaku.hidCookieCount.value

	// ---- 対象期間 ----
	kensakudata['rdoDateJyoken']        = frmKensaku.hidRdoJyoken.value;		// 検索条件(年/月/日)
	kensakudata['rdoDateKikan']         = frmKensaku.hidRdoKikan.value;			// 対象期間条件(単日/範囲)
	kensakudata['selFromYear']          = frmKensaku.hidSelYF.value				// 対象年（FROM)
	kensakudata['selFromMonth']         = frmKensaku.hidSelMF.value				// 対象月（FROM)
	kensakudata['selFromDay']           = frmKensaku.hidSelDF.value				// 対象日（FROM)
	kensakudata['selToYear']            = frmKensaku.hidSelYT.value				// 対象年（TO)
	kensakudata['selToMonth']           = frmKensaku.hidSelMT.value				// 対象月（TO)
	kensakudata['selToDay']             = frmKensaku.hidSelDT.value				// 対象日（TO)
	kensakudata['rdoSort']	            = frmKensaku.hidRdoSort.value;			// 出力順
	kensakudata['rdoFcChokuei']         = frmKensaku.hidRdoFcChokuei.value;		// 出力区分
	kensakudata['rdoTenpoTani']         = jTenpoTani							// 出力区分(他画面への遷移用)
	kensakudata['selRankList']          = frmKensaku.hidSelRank.value;			// ﾗﾝｸ
	kensakudata['KigyoCd']              = frmKensaku.hidSelKigyo.value;			// 企業CD
	kensakudata['TenpoCd']              = frmKensaku.hidSelTenpo.value;			// 選択店舗のﾘｽﾄ(本部ログイン時のみ設定)
	kensakudata['selKigyoFcOwnerList']  = frmKensaku.hidSelFcKigyo.value;		// 選択直営/FCのﾘｽﾄ(本部ログイン時のみ設定)
	kensakudata['MeisaiselTenpo']       = frmKensaku.hidSelMeisaiTenpoCd.value;	// 抽出対象店舗CD
	kensakudata['MeisaiselKigyo']       = frmKensaku.hidSelMeisaiKigyoCd.value;	// 抽出対象企業CD
	kensakudata['MeisaiselChikuGyotai'] = frmKensaku.hidSelMeisaiFcKigyoCd.value//抽出対象FC企業CD
	if (frmKensaku.hidTenpoKbn.value == "1"){
		kensakudata['rdoShuturyoku']    = frmKensaku.hidRdoShuturyoku.value;	// 出力内容(店舗/総合計/店+総)
		kensakudata['rdoShuturyoku_Fc'] = frmKensaku.hidRdoShuturyoku_Fc.value;	// 出力内容(店舗/合計のみ)
		kensakudata['rdoListFc']        = Number(frmKensaku.hidRdoShuturyoku_Fc.value) + 1	// 出力内容(店舗/合計のみ)
	}

	// ﾄﾞﾘﾙﾀﾞｳﾝ用項目
	kensakudata['hidDispCount']   = frmKensaku.hidDispCount.value;
	kensakudata['hidCookieCount'] = frmKensaku.hidCookieCount.value;
	kensakudata['hidBackflg']     = frmKensaku.hidBackflg.value;
	kensakudata['hidKensakuOn']   = frmKensaku.hidKensakuOn.value;
	kensakudata['hidSeniMot']     = frmKensaku.hidSeniMot.value;

	// 次画面での検索実行ﾌﾗｸﾞ
	kensakudata['nextSearchExecuteFlg'] = 1;

	// 検索条件のCookie保存
	csSetCookieDdown(kensakudata,backflg,count);
}

// ==========================================
// 機能概要: 検索条件Cookie読込
// ==========================================
function asjLoadCookie(){
	var jRdoVal;
	var jDispCnt
	
	jDispCnt = '<%=request("hidDispCount")%>';
	
	// ﾒﾆｭｰからの遷移時のみ、Cookieから値を設定する
	if (jDispCnt == "" ){
	
		//対象期間(年度/月度/日)
		jRdoVal = csGetCookie("RdoJyoken");
		if (jRdoVal == ''){jRdoVal=3}
		document.frmKensaku.rdoDateJyoken[jRdoVal-1].checked = true;

		//対象期間条件(単日/範囲)
		jRdoVal = csGetCookie("RdoKikan");
		if (jRdoVal == ''){jRdoVal=2}
		document.frmKensaku.rdoDateKikan[jRdoVal-1].checked = true;

		// 対象期間の初期化
		cfInitDateSelect();
	
		//出力順
		jRdoVal = csGetCookie("RdoSort");
		if (jRdoVal == ''){jRdoVal=1}
		frmKensaku.rdoSort[jRdoVal-1].checked = true;

		//出力区分
		jRdoVal = csGetCookie("RdoFcChokuei");
		if (jRdoVal == ''){jRdoVal=2}
		if ( document.frmKensaku.rdoFcChokuei ){
			frmKensaku.rdoFcChokuei[jRdoVal-1].checked = true;
		}

		//出力内容(本部ログイン時のみ)
		if (frmKensaku.hidTenpoKbn.value == "1"){
			jRdoVal = csGetCookie("RdoShuturyoku");
			if (jRdoVal == ''){jRdoVal=2}
			document.frmKensaku.rdoShuturyoku[jRdoVal].checked = true;

			jRdoVal = csGetCookie("RdoShuturyoku_Fc");
			if (jRdoVal == ''){jRdoVal=0}
			document.frmKensaku.rdoShuturyoku_Fc[jRdoVal].checked = true;
		}
		
		//企業ｾﾚｸﾄを表示する
		if ($("#idKigyoSelector").length > 0){
			$("#idKigyoSelector").css("display","");
		}
		//店舗ｾﾚｸﾄを表示する
		if ($("#idTenpoSelector").length > 0){
			$("#idTenpoSelector").css("display","");
		}
	}
	
	//出力区分押下処理を実行
	asjChangeFcChokuei();
}

// ==========================================
// 機能概要: 画面遷移時、ﾌﾗｸﾞがONの場合は検索処理実行
// ==========================================
function asjSearchExecute() {

	if(frmKensaku.nextSearchExecuteFlg.value == 1){
		DelayExecute("asjPrepareExecuteForPageMove()")
	}
}

// ==========================================
// 機能概要: コマンドボタン押下
// ==========================================
 function asjPrepareExecute(jBtnMode){

	// 新規の検索時は抽出対象店舗CDをｸﾘｱする
	frmKensaku.hidSelMeisaiKigyoCd.value   = "";
	frmKensaku.hidSelMeisaiTenpoCd.value   = "";
	frmKensaku.hidSelMeisaiFcKigyoCd.value = "";
	
	// 年が1900～9999の範囲でなければエラー(特に管理者ﾛｸﾞｲﾝでの手入力時)
	if(!csjCheckYear()){
		return false;
	}
	
	// 入力チェックを実施
	if (!csjTaisyobiChk()){
		return false;
	}

	var jValue = 2;
	if (document.frmKensaku.rdoFcChokuei){
		if ( $("input[name=rdoFcChokuei]:checked").val()=='1' ){
			jValue = 1;
		}
	}

	if ( jValue == 2 ){
		// 店舗が1件も選択されていない場合、エラー
		if (frmKensaku.hidTenpoKbn.value == "1"){
			var jSelTenpo = asjGetMultipleValue(frmKensaku.selTenpoList);
			if (jSelTenpo == ""){
				alert(cfReplaceMessage(MSG_ERR001, '店舗'));
				return false;
			}
		}
	}else{
		// 直営/FCが1件も選択されていない場合、エラー
		if ( document.frmKensaku.selKigyoFcOwnerList ){
			var jSelTenpo = asjGetMultipleValue(frmKensaku.selKigyoFcOwnerList);
			if (jSelTenpo == ""){
				alert(cfReplaceMessage(MSG_ERR001, '企業名'));
				return false;
			}
		}
	}
	
	// 表示制御 - ボタン、検索条件エリアを非表示に
	// asjSetKensakuDisplay(0);		// 条件指定
	asjSetImgKensakuDisplay(0);		// 検索実行ボタン
	asjSetImgPrevDisplay(0);		// プレビューボタン
	asjSetImgBunsekiDisplay(0);		// 詳細分析ボタン
	asjSetImgPdfSetDisplay(0);		// 帳票設定ボタン

	// 検索条件のｸｯｷｰ保存
	asjSetCookie();
	
	var jSelTenpoCd = 0;
	if(jBtnMode == 1){
		// ｺﾏﾝﾄﾞﾎﾞﾀﾝ押下での明細出力時、検索条件に店舗CDを含む
		jSelTenpoCd = 1;
	}
	
	// Ajax処理開始
	asjExecute(jBtnMode, 1, jSelTenpoCd);
 }
 
// ==========================================
// 機能概要: 検索処理実行(ﾍﾟｰｼﾞ遷移時)
// ==========================================
 function asjPrepareExecuteForPageMove(){

	// 表示制御 - ボタン、検索条件エリアを非表示に
	// asjSetKensakuDisplay(0);		// 条件指定

	// 画面表示設定
	asjChangeFcChokuei();

	asjSetImgKensakuDisplay(0);		// 検索実行ボタン
	asjSetImgPrevDisplay(0);		// プレビューボタン
	asjSetImgBunsekiDisplay(0);		// 詳細分析ボタン
	asjSetImgPdfSetDisplay(0);		// 帳票設定ボタン
	
	// Ajax処理開始
	asjExecute(1, 1, 1);
 }
 
// ==========================================
// 機能概要: 入力チェック(対象期間範囲)
// ==========================================
function csjTaisyobiChk()
{
//ブランクチェック
<%	Call csFuncIsBlank %>
// 数値チェック
<%  Call csFuncIsNumeric %>

	var jHani;
	
	jHani = $("input[name=rdoDateKikan]:checked").val();
	jYMD  = $("input[name=rdoDateJyoken]:checked").val();
	
	//年(FROM)の入力チェック
	if (!csFuncIsBlank(frmKensaku.selFromYear, '対象年(FROM)')){ return false; }
	if (!csFuncIsNumeric(frmKensaku.selFromYear, '対象年(FROM)')){ return false; }
	
	if(jHani == "2"){
		//年(TO)の入力チェック(範囲指定の場合のみ)
		if (!csFuncIsBlank(frmKensaku.selToYear, '対象年(TO)')){ return false; }
		if (!csFuncIsNumeric(frmKensaku.selToYear, '対象年(TO)')){ return false; }
	}
	
	if (jYMD == 1){
	//年
		//対象年(From,To)大小比較チェック(範囲指定の場合のみ)
		if(jHani == "2"){
			if (frmKensaku.selFromYear.value > frmKensaku.selToYear.value){
				// 「年の範囲指定が間違っています」
				alert(cfReplaceMessage(MSG_ERR002_1, '年'));
				frmKensaku.selFromYear.focus();
				return false;
			}
		}
		
	//月(範囲指定の場合のみ)	
	}else if (jYMD == 2){
		if(jHani == "2"){
			if (frmKensaku.selFromYear.value + "/" + frmKensaku.selFromMonth.value > frmKensaku.selToYear.value + "/" + frmKensaku.selToMonth.value) {
				// 「月の範囲指定が間違っています」
				alert(cfReplaceMessage(MSG_ERR002_1, '月'));
				frmKensaku.selFromYear.focus();
				return false;
			}
		}
		
	//日	
	}else{
		//対象年月日(From,To)妥当チェック
		<% csChkDate "frmKensaku.selFromYear", "frmKensaku.selFromMonth", "frmKensaku.selFromDay" %>
		
		// Toのチェック、大小比較は範囲指定時のみ
		if(jHani == "2"){
			<% csChkDate "frmKensaku.selToYear", "frmKensaku.selToMonth", "frmKensaku.selToDay" %>
		
			//対象年月日(From,To)大小比較チェック
			var dayF
			var dayT
			
			dayF = frmKensaku.selFromYear.value + "/" + frmKensaku.selFromMonth.value + "/" + frmKensaku.selFromDay.value;
			dayT = frmKensaku.selToYear.value + "/" + frmKensaku.selToMonth.value + "/" + frmKensaku.selToDay.value;
			if(dayF > dayT){
				// 「日付の範囲指定が間違っています」
				alert(cfReplaceMessage(MSG_ERR002_1, '日付'));
				frmKensaku.selFromYear.focus();
				return false;
			}
		}
	}
	return true;
}

// ==========================================
// 機能概要: ﾏﾙﾁｾﾚｸﾄﾎﾞｯｸｽからの選択値取得
// ==========================================
function asjGetMultipleValue(vObject){
	var jLength = vObject.length;
	var jValueTxt = '';

	if (jLength > 0){
		if (vObject[0].selected == true){
		//選択無しが一つでもあれば、0を返す
			return '0';
		}
	
		for (var jIdx=0; jIdx < jLength; jIdx++){
	
			if (vObject[jIdx].selected == true){
			//選択されている
				if (jValueTxt == ''){
					jValueTxt = jValueTxt + vObject[jIdx].value;
				} else {
					jValueTxt = jValueTxt + ',' + vObject[jIdx].value;
				}
			}
		}
	}else{
		jValueTxt = vObject.value;
	}
	return jValueTxt;
}

// ==========================================
// 機能概要: 明細表示処理実行
// ==========================================
 function asjExecute(jBtnMode, jWkCreateFlg, jTenpoSelFlg){
	// jWkCreateFlg:1　････ WKの作成う
	// jWkCreateFlg:0　････ WKの作成を行わない

	// jBtnMode:1 ････ 検索実行(明細表示)
	// jBtnMode:2 ････ PDFプレビュー

	// jTenpoSelFlg:0 ････ 店舗CDを条件に含まない
	// jTenpoSelFlg:1 ････ 店舗CDを条件に含む


	// WK未作成時用ﾊﾟﾗﾒｰﾀ
	var jWkCreateDate = '';		// ワーク作成日付
	var jWkExistFlg   = '0';	// ﾜｰｸ存在ﾁｪｯｸﾌﾗｸﾞ
	var jErrorCd      = '0';	// 総合計出力ﾁｪｯｸ用ﾌﾗｸﾞ
	if (jWkCreateFlg != 1){
		// WK未作成時ﾊﾟﾗﾒｰﾀ設定
		jWkCreateDate = frmMeisai.hidWkCreateDate.value;
		jWkExistFlg   = frmMeisai.hidDataExistFlg.value;
		jErrorCd      = frmMeisai.hidErrorCd.value;
	}

	// 検索部引継値
	var jShuturyoku = frmKensaku.hidRdoShuturyoku.value;
	if ( frmKensaku.hidRdoFcChokuei.value == '1' ){
		jShuturyoku = frmKensaku.hidRdoShuturyoku_Fc.value;
	}


	//明細画面をｸﾘｱ
	// PDF出力 かつ Wk未作成時は明細をクリアしない
	if(jBtnMode != 2 || jWkCreateFlg != 0){
		$("#divMeisai").html('');
	}
	
	$("#divMeisaiForPDF").html('');
	
	// Wait画像表示
	$("#Ajax_divWait").show();
	
	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({timeout:180000, type:"GET"});
	
	// Load先を決定する
	var jLoad;
	
	jLoad = "#divMeisai";
	if(jBtnMode == 2 && jWkCreateFlg == 0){
		jLoad = "#divMeisaiForPDF";
	}
	
     //検索条件非表示
    $("#divKensaku").hide();
	
	//出力条件ボタン制御
	$("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA %>");
	$("#idSearchLayer").attr("alt","出力条件を表示します");
	
	$(jLoad).load
		(  "../tar170/crw.asp"
		 , {
		   selFromYear          : frmKensaku.hidSelYF.value
		   ,selFromMonth        : frmKensaku.hidSelMF.value
		   ,selFromDay          : frmKensaku.hidSelDF.value
		   ,selToYear           : frmKensaku.hidSelYT.value
		   ,selToMonth          : frmKensaku.hidSelMT.value
		   ,selToDay            : frmKensaku.hidSelDT.value
		   ,rdoJyoken           : frmKensaku.hidRdoJyoken.value
		   ,rdoKikan	        : frmKensaku.hidRdoKikan.value
		   ,rdoSort             : frmKensaku.hidRdoSort.value
		   ,selRankList         : frmKensaku.hidSelRank.value
		   ,selKigyoList        : frmKensaku.hidSelKigyo.value
		   ,selTenpoList        : frmKensaku.hidSelTenpo.value
		   ,selFcOwnerList      : frmKensaku.hidSelFcKigyo.value
		   ,rdoFcChokuei        : frmKensaku.hidRdoFcChokuei.value
		   ,shuturyokuKbn       : jShuturyoku
		   ,dispMode            : jBtnMode
		   ,wkCreateFlg         : jWkCreateFlg
		   ,addJyokenTenpo      : jTenpoSelFlg
		   ,searchKigyoCd       : frmKensaku.hidSelMeisaiKigyoCd.value
		   ,searchTenpoCd       : frmKensaku.hidSelMeisaiTenpoCd.value
		   ,searchFcKigyoCd     : frmKensaku.hidSelMeisaiFcKigyoCd.value
		   ,wkCreateDate        : jWkCreateDate
		   ,kitenbi             : frmKensaku.Select_Common_KitenDay.value
		   ,wkDataExist         : jWkExistFlg
		   ,totalDataChkError   : jErrorCd
		   ,hidPage			    : frmKensaku.hidPage.value
		   ,hidDate				: frmKensaku.hidDate.value
		   ,hidTime			    : frmKensaku.hidTime.value
		 }
         , function(text, status) {asjExecute_CallBack(text, status);}
        );
}

// ==========================================
// 機能概要: ｺｰﾙﾊﾞｯｸ処理
// ==========================================
function asjExecute_CallBack(text, status) {

	// Wait画像非表示
	$("#Ajax_divWait").hide();
	
	if (!csSessionCheck_Ajax(text)) {
　　    return;
　　} else {
		if (status == "success") {
			// 通信成功
		} else if (status == "timeout") {
			// ﾀｲﾑｱｳﾄ
			asjSetTimeOutHtml();
		} else {
			// 通信失敗
			alert(MSG_ERR010);
		}

		//ｺﾏﾝﾄﾞﾎﾞﾀﾝ使用可
		asjSetImgKensakuDisplay(1);			// 検索実行ボタン
		asjSetImgPrevDisplay(1);			// プレビューボタン
		asjSetImgPdfSetDisplay(1);			// 帳票設定ボタン
		asjSetImgMeisaiButtonSetDisplay(1)	// 明細ボタン
	}
}

// ==========================================
// 機能概要: Ajaxﾀｲﾑｱｳﾄ時のｴﾗｰﾒｯｾｰｼﾞ表示
// ==========================================
function asjSetTimeOutHtml(){
var jHtml = '';
	jHtml = jHtml + '<table align="center" height="100px" width="100%">'
	jHtml = jHtml + '	<tr valign="center">'
	jHtml = jHtml + '		<td nowrap align="center">'
	jHtml = jHtml + '			<span style="color: red; font-weight: bold;">処理がタイムアウトになりました<br>時間をおいて再度実行してください</span>'
	jHtml = jHtml + '		</td>'
	jHtml = jHtml + '	</tr>'
	jHtml = jHtml + '</table>'
	$("#divMeisai").html(jHtml);
}

<%'
'************************************************************************
'*  JS関数名    : asDispSanshoDate
'*  機能概要    : 参照日付取得処理(ajax)
'*  　　        : vintOutKbn  : 選択セレクトボックス(0:企業/1:地区/2:業態/3:店舗)
'*  備考        : FCｼﾞｰ、ｻﾞｰ、SVRのときのみ(管理者を除く)
'*  更新履歴    : Rev 16.5.23  [No.16_011] 検索条件制御(売上一部機能) 新規作成　by 江崎
'************************************************************************
%>
function asDispSanshoDate(vintOutKbn) {
    var xDataMap;
    var xSelData;
    var xValue;

    <%' ajaxWait画像を表示 '%>
	$("#Ajax_divWait").show();

    <%' 参照日付表示エリアをクリア '%>
    $("#idSanshoArea").html("");

    switch (vintOutKbn){
        case "0":
            <%' 企業 ' %>
            xSelId = "idKigyoSelector";
            break;
        case "3":
            <%' 店舗 ' %>
            xSelId = "idTenpoSelector";
            break;
    }
    xValue = $("#" + xSelId).val();

    <%' セレクトボックスにて選択していた値を隠し項目に入れておく(複数起動チェック用) '%>
    <%' (同じ値が入っていた場合は処理を行わないようにするため。) '%>
    $("#idSanshoSel").val(xValue);

    if (cfIsMultchSelectBox(xSelId)) {
        xSelData = xValue.join();
    } else {
        xSelData = xValue;
    }

    var xDataMap = {
        lngselCdList   : xSelData
        , intOutKbn      : vintOutKbn
        , strPGID        : '<%=apstrPGID%>'
    }

    <%' Ajax実行 '%>
    $("#idSanshoArea").load
        ("../tar170/sanshoAjax_disp.asp"
        , xDataMap
        , function(text, status) {
            asExecute_CallBack(text, status);
        })
}

//Ajax終了処理
function asExecute_CallBack(text, status) {
    var xFromYear_Value;
    var xToYear_Value;

    //Ajax用ｾｯｼｮﾝﾁｪｯｸ関数
    if (!csSessionCheck_Ajax(text)) {
        return false;
    }

    // Wait画像非表示
    $("#Ajax_divWait").hide();

    if (status == "success") {
        // 通信成功
        var xResult = $.parseJSON(text);
        $("#idSanshoArea").html(xResult.strSanshoString);

        xFromYear_Value = $("#idFromYear").val();
        xToYear_Value = $("#idToYear").val();
        
        // 日付の最小値をセット
        // 参照年度がシステム年度より大きくなる場合、システム年度をセット
        if (xResult.strSanshoNendo.substring(0, 4) > xResult.strSanshoSysDate.substring(0, 4)) {
            $("#idTaCommon_MinYear_Nendo_From").val(xResult.strSanshoSysDate.substring(0, 4));
        } else {
            $("#idTaCommon_MinYear_Nendo_From").val(xResult.strSanshoNendo.substring(0, 4));
        }
        $("#idTaCommon_MinYear_Gatsudo_From").val(xResult.strSanshoGatudo.substring(0, 4));
        $("#idTaCommon_MinYear_Day_From").val(xResult.strSanshoDay.substring(0, 4));
        if (xResult.strSanshoNendo.substring(0, 4) > xResult.strSanshoSysDate.substring(0, 4)) {
            $("#idTaCommon_MinYear_Nendo_To").val(xResult.strSanshoSysDate.substring(0, 4));
        } else {
            $("#idTaCommon_MinYear_Nendo_To").val(xResult.strSanshoNendo.substring(0, 4));
        }
        $("#idTaCommon_MinYear_Gatsudo_To").val(xResult.strSanshoGatudo.substring(0, 4));
        $("#idTaCommon_MinYear_Day_To").val(xResult.strSanshoDay.substring(0, 4));

        // 最大日付セット
        $("#idTaCommon_MaxYear_Nendo_From").val(xResult.strSanshoSysDate.substring(0, 4));
        if (xResult.strSanshoGatudo.substring(0, 4) > $("#idTaCommon_MaxYear_Gatsudo_From").val()) {
            $("#idTaCommon_MaxYear_Gatsudo_From").val(xResult.strSanshoGatudo.substring(0, 4));
        }
        if (xResult.strSanshoDay.substring(0, 4) > $("#idTaCommon_MaxYear_Day_From").val()) {
            $("#idTaCommon_MaxYear_Day_From").val(xResult.strSanshoDay.substring(0, 4));
        }
        $("#idTaCommon_MaxYear_Nendo_To").val(xResult.strSanshoSysDate.substring(0, 4));
        if (xResult.strSanshoGatudo.substring(0, 4) > $("#idTaCommon_MaxYear_Gatsudo_To").val()) {
            $("#idTaCommon_MaxYear_Gatsudo_To").val(xResult.strSanshoGatudo.substring(0, 4));
        }
        if (xResult.strSanshoDay.substring(0, 4) > $("#idTaCommon_MaxYear_Day_To").val()) {
            $("#idTaCommon_MaxYear_Day_To").val(xResult.strSanshoDay.substring(0, 4));
        }

        // 年のOption値を設定
        cfSetYearSelectOption(true);
        cfSetYearSelectOption(false);

        // もとの値に戻す
        $("#idFromYear").val(xFromYear_Value);
        $("#idToYear").val(xToYear_Value);

        return true;
    } else if (status == "timeout") {
        // ﾀｲﾑｱｳﾄ
        asjSetTimeOutHtml();
        return false;
    } else {
        // 通信失敗
        alert(MSG_ERR010);
        //alert(text.substring(text.length - 1000));
        return false;
    }
}
    
-->
</script>
<%
End Sub
%>