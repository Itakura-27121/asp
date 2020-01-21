<!-- kensaku_js.asp -->
<%
'************************************************************************
'*  ファイル名　  : kensaku_js.asp
'*  機能概要　　　: 検索部・コマンド部用JavaScript
'*  備考　　　　　:
'*  更新履歴　　  : Rev 11.6.2 新規作成  by 池松
'*  　　　　　　　: Rev 13.1.18 直営FC別売上表示機能追加 by 神田
'*      　　　　　: Rev 14.11.10 Aaxのタイムアウトを3分→5分に延長 by 福岡
'*                : Rev 16.5.23  [No.16_011] 検索条件制御(売上一部機能) by 江崎
'*                : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'************************************************************************
Const P_CON_SELECT_KIGYO  = "0"         '企業セレクトボックス
Const P_CON_SELECT_CHIKU  = "1"         '地区セレクトボックス
Const P_CON_SELECT_GYOTAI = "2"         '業態セレクトボックス
Const P_CON_SELECT_TENPO  = "3"         '店舗セレクトボックス
%>

<%
Sub asCreateJavascriptForSearch()
'************************************************************************
'*  関数名　　: Sub asCreateJavascriptForSearch() 
'*  機能概要　: 検索部用JavaScript関数
'*  備考　　　:
'*  更新履歴　: Rev 11.6.2 新規作成  by 池松
'*  　　　　　: Rev 13.1.18 直営FC別売上表示機能追加 by 神田
'*  　　　　　: Rev 14.11.10 Aaxのタイムアウトを3分→5分に延長 by 福岡
'*            : Rev 16.5.23  [No.16_011] 検索条件制御(売上一部機能) by 江崎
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
		    
		    //企業ｾﾚｸﾄを表示する
			if ($("#idKigyoSelector").length > 0){
				$("#idKigyoSelector").css("display","");
			}
			//地区ｾﾚｸﾄを表示する
			if ($("#idChikuSelector").length > 0){
				$("#idChikuSelector").css("display","");
			}
			//業態ｾﾚｸﾄを表示する
			if ($("#idGyotaiSelector").length > 0){
				$("#idGyotaiSelector").css("display","");
			}
			//店舗ｾﾚｸﾄを表示する
			if ($("#idTenpoSelector").length > 0){
				$("#idTenpoSelector").css("display","");
			}
			
		}else{
		    $("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA %>");
		    $("#idSearchLayer").attr("alt","出力条件を表示します");
		}
    });

    //------------------------------------------------
    // 参照期間再表示
    //------------------------------------------------
    <%' 管理者ログイン以外 ' %>
    <% If Trim(Session("ComType")) <> CON_ASPIT Then %>
        $("#idKigyoSelector").change(function(){
            asDispSanshoDate("<%=P_CON_SELECT_KIGYO%>");
        })

        <%' FCｼﾞｰ・FCｻﾞｰ・SVRログインのときのみ ' %>
        <% If (CLng(Right(Trim(CStr(SESSION("PROCID"))), 1)) = SYS_PORTAL_ID_LOGIN_KBN_SVR) Or _
              (CLng(Right(Trim(CStr(SESSION("PROCID"))), 1)) = SYS_PORTAL_ID_LOGIN_KBN_SOR) Or _
              (CLng(Right(Trim(CStr(SESSION("PROCID"))), 1)) = SYS_PORTAL_ID_LOGIN_KBN_SEE) Then %>
            $("#idChikuSelector").change(function(){
                if (afjCheckSanshoExec("idChikuSelector")) {
                    asDispSanshoDate("<%=P_CON_SELECT_CHIKU%>");
                }
            })
            $("#idGyotaiSelector").change(function(){
                if (afjCheckSanshoExec("idGyotaiSelector")) {
                    asDispSanshoDate("<%=P_CON_SELECT_GYOTAI%>");
                }
            })
            $("#idTenpoSelector").change(function(){
                if (afjCheckSanshoExec("idTenpoSelector")) {
                    asDispSanshoDate("<%=P_CON_SELECT_TENPO%>");
                }
            })

            <%' 検索ウインドウで選択された際、changeイベントが起こらないため、検索レイヤーのclose時のイベントで処理を行う ' %>
            cfPostClosePopup = function() {
                if (afjCheckSanshoExec("idTenpoSelector")) {
                    asDispSanshoDate("<%=P_CON_SELECT_TENPO%>");
                }
            };

            $("input:radio[name=rdoTenpoTani]").change(function() {
                switch ($("input[name=rdoTenpoTani]:checked").val()){
                    case "1":
                        <%' 地区 ' %>
                        xSelId = "idChikuSelector";
                        break;
                    case "2":
                        <%' 業態 ' %>
                        xSelId = "idGyotaiSelector";
                        break;
                    case "3":
                        <%' 店舗 ' %>
                        xSelId = "idTenpoSelector";
                        break;
                }
                if (afjCheckSanshoExec(xSelId)) {
                    asDispSanshoDate($(this).val());
                }
            })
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

// =============================================
// 機能概要: 参照期間取得を行うかのチェック
// =============================================
function afjCheckSanshoExec(vIdSel) {
    <%' 企業が選択されている場合と企業セレクタが存在しない場合は処理を行わない ' %>
    if (!(($("#idKigyoSelector").val()  == undefined) || ($("#idKigyoSelector").val() == "0"))) {
        return false;
    }
    if (vIdSel != "") {    
        <%' 対象セレクタが選択されていない場合は処理を行わない ' %>
        if ($("#" + vIdSel).val() == null) {
            return false;
        }
    }
    <%' セレクトボックスで選択した値が前選択した値と同じだったら、処理を行わない ' %>
    if ($("#idSanshoSel").val() == $("#" + vIdSel).val()) {
        return false;
    }
    return true;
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
// 機能概要: コマンドボタン押下
// ==========================================
 function asjPrepareExecute(jBtnMode){
	var jAddJyoken;
	
	// 新規の検索時は抽出対象店舗CDをｸﾘｱする
	frmKensaku.hidselMeisaiTenpo.value = "";
	frmKensaku.hidselMeisaiKigyo.value = "";
	
	// 年が1900～9999の範囲でなければエラー(特に管理者ﾛｸﾞｲﾝでの手入力時)
	if(!csjCheckYear()){
		return false;
	}

	// 対象日入力チェック実施(妥当性・大小チェック)
	if (!afTaisyobiChk()){
		return false;
	}
	
	// ﾏﾙﾁﾘｽﾄ未選択チェック
	if (frmKensaku.hidTenpoKbn.value == "1"){
		if (!asjMultiListNoSelectChk()){
			return false;
		}
	}
	
	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjSetImgKensakuDisplay(0);		// 検索実行ボタン
	asjSetImgPrevDisplay(0);		// プレビューボタン
	asjSetImgBunsekiDisplay(0);		// 詳細分析ボタン
	asjSetImgPdfSetDisplay(0);		// 帳票設定ボタン
	
	// 検索条件のｸｯｷｰ保存
	asjSetCookie();
	
	// 店舗CDを検索条件に含めるか否か
	if(jBtnMode == 1){
		// 検索実行時、店舗CDを条件に含める
		asjExecute(jBtnMode, 1, 1);
	} else {
		// プレビュー押下時、店舗CDを条件に含めない
		asjExecute(jBtnMode, 1, 0);
	}
 }

// ==========================================
// 機能概要: 検索処理実行(ﾍﾟｰｼﾞ遷移時)
// ==========================================
 function asjPrepareExecuteForPageMove(){
	
	// 検索条件部の制御
	//出力区分(本部ログイン時のみ)
	if (frmKensaku.hidTenpoKbn.value == "1"){
		var jValue = frmKensaku.hidRdoOutKbn.value;

		// 項目の制御
		asKbnChange(jValue-1);
	}

	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjSetImgKensakuDisplay(0);		// 検索実行ボタン
	asjSetImgPrevDisplay(0);		// プレビューボタン
	asjSetImgBunsekiDisplay(0);		// 詳細分析ボタン
	asjSetImgPdfSetDisplay(0);		// 帳票設定ボタン
	
	// Ajax処理開始
	asjExecute(1, 1, 1);
 }
 

// ==========================================
// 機能概要: 明細表示処理実行
// ==========================================
 function asjExecute(jBtnMode, jWkCreateFlg, jAddTenpo){
	// jBtnMode:1 ････ 検索実行(明細表示)
	// jBtnMode:2 ････ PDFプレビュー
	
	// jWkCreateFlg:0 ････ Wkを作成しない
	// jWkCreateFlg:1 ････ Wkを作成する 
	
	// jAddTenpo:0 ････ 検索条件に店舗CDを含めない
	// jAddTenpo:1 ････ 検索条件に店舗CDを含める
	
  var jMeisaiTenpo  = '0';		// 検索条件(店舗)
  var jMeisaiData   = '0';		// 検索条件(業態、地区)
  var jTyohyoKbn    = '';		// 帳票区分
  var jWkCreateDate = '';		// ワーク作成日付
  var jDataExist    = '0';		// Insert対象ﾃﾞｰﾀ有無ﾌﾗｸﾞ
  var jErrorCd      = '0';		// 総合計出力ｴﾗｰ判定ｺｰﾄﾞ
  var jShuturyoku   = '0';		// 出力内容(店舗)
  var jSumFcCodeFlg = 'false';	// FC店計表示ﾌﾗｸﾞ

	// 検索条件を設定 - ﾏﾙﾁ選択ﾘｽﾄ値の設定
	// 地区・業態の場合、selTenpoListは"0" / 総合計の場合、selMeiai、selTenpoListは"0"
	var jTenpoTani;
	jTenpoTani = frmKensaku.hidRdoOutKbn.value;
	
	// 出力区分 = 地区の場合
	if(jTenpoTani == 1){
		jMeisaiTenpo = '0';
		jMeisaiData  = frmKensaku.hidSelChiku.value;
		jTyohyoKbn   = frmKensaku.hidRdoSortChiku.value;
	}
	
	// 出力区分 = 業態の場合
	if(jTenpoTani == 2){
		jMeisaiTenpo = '0';
		jMeisaiData  = frmKensaku.hidSelGyotai.value;
		jTyohyoKbn   = frmKensaku.hidRdoSortGyotai.value;
	}
	
	// 出力区分 = 店舗の場合
	if(jTenpoTani == 3){
		jMeisaiTenpo = frmKensaku.hidSelTenpo.value;
		jMeisaiData  = frmKensaku.hidSelTenpo.value;
		jShuturyoku  = frmKensaku.hidRdoShuturyoku.value;
	}

	// 出力区分 = FCｵｰﾅｰ企業の場合
	if(jTenpoTani == 4){
		jMeisaiTenpo = '0';
		jMeisaiData  = frmKensaku.hidSelKigyoFcOwner.value;
		jTyohyoKbn   = frmKensaku.hidRdoSortFcOwner.value;
	}

	// Wk未作成時、ﾊﾟﾗﾒｰﾀの設定
	if(jWkCreateFlg == 0){
		jWkCreateDate = frmMeisai.hidWkCreateDate.value;
		jTyohyoKbn    = frmMeisai.hidRdoList.value;
		jDataExist    = frmMeisai.hidDataExistFlg.value;
		jErrorCd      = frmMeisai.hidErrorCd.value;
		jSumFcCodeFlg = frmMeisai.hidSumFcCodeFlg.value;
	}

	//明細画面をｸﾘｱ
	// PDF出力 かつ Wk未作成時は明細をクリアしない
	if(jBtnMode != 2 || jWkCreateFlg != 0){
		$("#divMeisai").html('');
	}
	
	$("#divMeisaiForPDF").html('');
	
	// Wait画像表示
	$("#Ajax_divWait").show();
	
	// Ajax処理実行  timeoutの設定は(3分→5分に延長)
	$.ajaxSetup({timeout:300000, type:"GET"});
	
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
		(  "../tar160/crw.asp"
		 , {
		   TaisyoFrom_Year      : frmKensaku.hidSelYF.value
		   ,TaisyoFrom_Month    : frmKensaku.hidSelMF.value
		   ,TaisyoFrom_Day      : frmKensaku.hidSelDF.value
		   ,TaisyoTo_Year       : frmKensaku.hidSelYT.value
		   ,TaisyoTo_Month      : frmKensaku.hidSelMT.value
		   ,TaisyoTo_Day        : frmKensaku.hidSelDT.value
		   ,rdoJyoken           : frmKensaku.hidRdoJyoken.value
		   ,rdoTaisyoHani       : frmKensaku.hidRdoKikan.value
		   ,rdoSort             : frmKensaku.hidRdoSort.value
		   ,rdoPrevTani         : frmKensaku.hidRdoPtn.value
		   ,rdoTenpoTani        : frmKensaku.hidRdoOutKbn.value
		   ,selKigyoList        : frmKensaku.hidSelKigyo.value
		   ,chkZeinukiKbn       : frmKensaku.hidChkUri.value
		   ,selRankList         : frmKensaku.hidSelRank.value
		   ,tenpoKbn            : frmKensaku.hidTenpoKbn.value
		   ,selMeisaiList       : jMeisaiData
		   ,selTenpoList        : jMeisaiTenpo
		   ,rdoList             : jTyohyoKbn
		   ,searchKigyoCd       : frmKensaku.hidselMeisaiKigyo.value
		   ,searchTenpoCd       : frmKensaku.hidselMeisaiTenpo.value
		   ,searchChikuGyoCd    : frmKensaku.hidselMeisaiChiGyo.value
		   ,shuturyokuKbn       : jShuturyoku
		   ,dispMode            : jBtnMode
		   ,wkCreateFlg         : jWkCreateFlg 
		   ,wkCreateDate        : jWkCreateDate
		   ,addJyokenTenpo      : jAddTenpo
		   ,kitenbi             : frmKensaku.Select_Common_KitenDay.value
		   ,wkDataExist         : jDataExist
		   ,totalDataChkError   : jErrorCd
		   ,hidSumFcCodeFlg     : jSumFcCodeFlg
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
	jHtml = jHtml + '<div id="divError" style="width:100%; min-height:200px; height: auto !important; height:200px;">'
	jHtml = jHtml + '<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">'
	jHtml = jHtml + '	<tr valign="center">'
	jHtml = jHtml + '		<td nowrap align="center">'
	jHtml = jHtml + '			<font color="red"><strong>処理がタイムアウトになりました<br>時間をおいて再度実行してください</strong></font>'
	jHtml = jHtml + '		</td>'
	jHtml = jHtml + '	</tr>'
	jHtml = jHtml + '</table>'
	jHtml = jHtml + '</div>'
	$("#divMeisai").html(jHtml);
}

// ==========================================
// 機能概要: 検索条件のCookie保存
// ==========================================
function asjSetCookie(){

	csSetCookie("RdoSort",$("input[name=rdoSort]:checked").val());			// 出力順
	csSetCookie("RdoJyoken",$("input[name=rdoDateJyoken]:checked").val());	// 検索条件(年度/月度/日)
	csSetCookie("RdoPatern",$("input[name=rdoPrevTani]:checked").val());	// 出力パターン
	csSetCookie("RdoKikan",$("input[name=rdoDateKikan]:checked").val());	// 対象期間条件(単日/範囲)
	if (frmKensaku.hidTenpoKbn.value == "1"){
		csSetCookie("RdoKbn",$("input[name=rdoTenpoTani]:checked").val());	// 出力区分(本部ログイン時のみ)
		
	}

	// 検索条件Cookie保存用hidden項目への値セット
	asjSethidItemsForSearch();
}

// ==========================================
// 機能概要: 検索条件用隠し項目設定
// ==========================================
function asjSethidItemsForSearch(){

	frmKensaku.hidRdoJyoken.value = $("input[name=rdoDateJyoken]:checked").val();	// 対象期間(年/月/日)
	frmKensaku.hidRdoKikan.value  = $("input[name=rdoDateKikan]:checked").val();	// 対象期間(単日/範囲)
	frmKensaku.hidRdoSort.value   = $("input[name=rdoSort]:checked").val();			// 出力順
	frmKensaku.hidRdoPtn.value    = $("input[name=rdoPrevTani]:checked").val();		// 出力ﾊﾟﾀｰﾝ
	frmKensaku.hidSelRank.value   = frmKensaku.selRankList.value;	// ﾗﾝｸ
	frmKensaku.hidSelKigyo.value  = frmKensaku.selKigyo.value;		// 企業CD
	
	// 対象期間
	if(frmKensaku.selFromYear) {frmKensaku.hidSelYF.value = frmKensaku.selFromYear.value;}	// 対象年（FROM)
    if(frmKensaku.selFromMonth){frmKensaku.hidSelMF.value = frmKensaku.selFromMonth.value;}	// 対象月（FROM)
    if(frmKensaku.selFromDay)  {frmKensaku.hidSelDF.value = frmKensaku.selFromDay.value;}	// 対象日（FROM)
    if(frmKensaku.hidRdoKikan.value == 2){
		if(frmKensaku.selToYear) {frmKensaku.hidSelYT.value = frmKensaku.selToYear.value;}	// 対象年(TO)
		if(frmKensaku.selToMonth){frmKensaku.hidSelMT.value = frmKensaku.selToMonth.value;}	// 対象月(TO)
		if(frmKensaku.selToDay)  {frmKensaku.hidSelDT.value = frmKensaku.selToDay.value;}	// 対象日(TO)
	}
	
	// 売上金額
    if(frmKensaku.chkZeinukiKbn){
		if(frmKensaku.chkZeinukiKbn.checked == true){
			frmKensaku.hidChkUri.value = 1;
		}else{
			frmKensaku.hidChkUri.value = "";
		}
	}
	
	// 選択店舗CDを隠し項目にｾｯﾄ
	// 本部ﾛｸﾞｲﾝ時は、ﾏﾙﾁｾﾚｸﾄﾎﾞｯｸｽより選択された店舗ﾘｽﾄ
	if (frmKensaku.hidTenpoKbn.value == "1"){
		frmKensaku.hidRdoOutKbn.value       = $("input[name=rdoTenpoTani]:checked").val();			// 出力区分
		frmKensaku.hidSelTenpo.value        = asjGetMultipleValue(frmKensaku.selTenpoList);			// 選択店舗
		frmKensaku.hidSelChiku.value        = asjGetMultipleValue(frmKensaku.selChikuList);			// 選択地区
		frmKensaku.hidSelGyotai.value       = asjGetMultipleValue(frmKensaku.selGyotaiList);		// 選択業態
		frmKensaku.hidSelKigyoFcOwner.value = asjGetMultipleValue(frmKensaku.selKigyoFcOwnerList);	// 選択FCｵｰﾅｰ企業
		frmKensaku.hidRdoSortChiku.value    = $("input[name=rdoListChiku]:checked").val();			// 出力内容(地区)
		frmKensaku.hidRdoSortGyotai.value   = $("input[name=rdoListGyotai]:checked").val();			// 出力内容(業態)
		frmKensaku.hidRdoSortFcOwner.value  = $("input[name=rdoListFc]:checked").val();				// 出力内容(FCｵｰﾅｰ企業)
		frmKensaku.hidRdoShuturyoku.value   = $("input[name=rdoShuturyoku]:checked").val();			// 出力内容(店舗)
	}else{
	 	// 店舗ﾛｸﾞｲﾝ時は、ﾛｸﾞｲﾝ店舗ｺｰﾄﾞ・店舗別店舗明細
		frmKensaku.hidSelTenpo.value      = frmKensaku.selTenpoList.value;
		frmKensaku.hidRdoOutKbn.value     = "3";
		frmKensaku.hidRdoShuturyoku.value = "0";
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
	var jTenpoTani = frmKensaku.hidRdoOutKbn.value;
	if (String(jTenpoTani)=='4'){
		//詳細分析遷移用の値に変更
		jTenpoTani = '5';
	}

	backflg = frmKensaku.hidBackflg.value;
    count   = frmKensaku.hidCookieCount.value

	// ---- 対象期間 ----
	kensakudata['rdoDateJyoken']        = frmKensaku.hidRdoJyoken.value;		// 検索条件(年/月/日)
	kensakudata['rdoDateKikan']         = frmKensaku.hidRdoKikan.value;			// 対象期間条件(単日/範囲)
	kensakudata['selFromYear']          = frmKensaku.hidSelYF.value;			// 対象年（FROM)
	kensakudata['selFromMonth']         = frmKensaku.hidSelMF.value;			// 対象月（FROM)
	kensakudata['selFromDay']           = frmKensaku.hidSelDF.value;			// 対象日（FROM)
	kensakudata['selToYear']            = frmKensaku.hidSelYT.value;			// 対象年（TO)
	kensakudata['selToMonth']           = frmKensaku.hidSelMT.value;			// 対象月（TO)
	kensakudata['selToDay']             = frmKensaku.hidSelDT.value;			// 対象日（TO)
	kensakudata['rdoSortABC']           = frmKensaku.hidRdoSort.value;			// 出力順
	kensakudata['rdoPrevTani']          = frmKensaku.hidRdoPtn.value;			// 出力ﾊﾟﾀｰﾝ
	kensakudata['selRankList']          = frmKensaku.hidSelRank.value;			// ﾗﾝｸ
	kensakudata['KigyoCd']              = frmKensaku.hidSelKigyo.value;			// 企業CD
	kensakudata['rdoTenpoTani']         = jTenpoTani;							// 出力区分(本部ログイン時のみ)
	kensakudata['selChikuList']         = frmKensaku.hidSelChiku.value;			// 地区ﾘｽﾄ選択値
	kensakudata['selGyotaiList']        = frmKensaku.hidSelGyotai.value;		// 業態ﾘｽﾄ選択値
	kensakudata['selKigyoFcOwnerList']  = frmKensaku.hidSelKigyoFcOwner.value;	// FCｵｰﾅｰ企業ﾘｽﾄ選択値
	kensakudata['TenpoCd']              = frmKensaku.hidSelTenpo.value;			// 店舗ﾘｽﾄ選択値
	kensakudata['rdoListChiku']         = frmKensaku.hidRdoSortChiku.value;		// 出力内容(地区)
	kensakudata['rdoListGyotai']        = frmKensaku.hidRdoSortGyotai.value;	// 出力内容(業態)
	kensakudata['rdoListFc']            = frmKensaku.hidRdoSortFcOwner.value;	// 出力内容(FCｵｰﾅｰ企業)
	kensakudata['rdoShuturyoku']        = frmKensaku.hidRdoShuturyoku.value;	// 出力内容(店舗)
	kensakudata['chkZeinukiKbn']        = frmKensaku.hidChkUri.value;			// 税抜き区分
	kensakudata['MeisaiselTenpo']       = frmKensaku.hidselMeisaiTenpo.value;	// 抽出対象店舗CD
	kensakudata['MeisaiselKigyo']       = frmKensaku.hidselMeisaiKigyo.value;	// 抽出対象企業CD
	kensakudata['MeisaiselChikuGyotai'] = frmKensaku.hidselMeisaiChiGyo.value;	// 抽出対象地区業態CD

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

	// メニューからの遷移時のみ、検索条件よりCookieを読み込む
	if (jDispCnt == ""){
		//出力順
		jRdoVal = csGetCookie("RdoSort");
		if (jRdoVal == ''){jRdoVal=1}
		frmKensaku.rdoSort[jRdoVal-1].checked = true;


		//検索条件(年度/月度/日)
		jRdoVal = csGetCookie("RdoJyoken");
		if (jRdoVal == ''){jRdoVal=3}
		document.frmKensaku.rdoDateJyoken[jRdoVal-1].checked = true;
	
		//対象期間条件(単日/範囲)
		jRdoVal = csGetCookie("RdoKikan");
		if (jRdoVal == ''){jRdoVal=2}
		document.frmKensaku.rdoDateKikan[jRdoVal-1].checked = true;
	
		// 対象期間の初期化
		cfInitDateSelect();
	
		//出力パターン
		jRdoVal = csGetCookie("RdoPatern");
		if (jRdoVal == ''){jRdoVal=1}
		document.frmKensaku.rdoPrevTani[jRdoVal-1].checked = true;

		//出力区分(本部ログイン時のみ)
		if (frmKensaku.hidTenpoKbn.value == "1"){
			jRdoVal = csGetCookie("RdoKbn");
			if (jRdoVal == ''){jRdoVal=1}
//			document.frmKensaku.rdoTenpoTani[jRdoVal-1].checked = true;
			if (String(jRdoVal)=='4'){
				if ($('#rdoTenpoTani_4').length){
				}else{
					//初期値にセット
					jRdoVal=1
				}
			}
			$('input[name=rdoTenpoTani]').val([jRdoVal]);
			
			// 項目の制御
			asKbnChange(jRdoVal-1);
		}
	}else{
		// 単にFormResetの場合、項目の制御のみを行う(本部ログイン時のみ) 
		if (frmKensaku.hidTenpoKbn.value == "1"){
			jRdoVal = $("input[name=rdoTenpoTani]:checked").val();
			
			// 項目の制御
			asKbnChange(jRdoVal-1);
		}
	}
}

// ==========================================
// 機能概要: 入力チェック(対象期間範囲)
// ==========================================
function afTaisyobiChk()
{
//ブランクチェック
<%	Call csFuncIsBlank %>
// 数値チェック
<%  Call csFuncIsNumeric %>

	var apstrHaniJyoken;
	var apstrInputGetsudo;
	
	apstrHaniJyoken = $("input[name=rdoDateKikan]:checked").val();
	
	//年の入力チェック
	if (!csFuncIsBlank(frmKensaku.selFromYear, '対象年(FROM)')){ return false; }
	if (!csFuncIsNumeric(frmKensaku.selFromYear, '対象年(FROM)')){ return false; }
	
	if(apstrHaniJyoken == "2"){
		//年の入力チェック
		if (!csFuncIsBlank(frmKensaku.selToYear, '対象年(TO)')){ return false; }
		if (!csFuncIsNumeric(frmKensaku.selToYear, '対象年(TO)')){ return false; }
	}
	
	if (document.frmKensaku.rdoDateJyoken[0].checked==true){
	//年
		//対象年(From,To)大小比較チェック(範囲指定の場合のみ)
		if(apstrHaniJyoken == "2"){
			if (frmKensaku.selFromYear.value > frmKensaku.selToYear.value){
				// 「年の範囲指定が間違っています」
				alert(cfReplaceMessage(MSG_ERR002_1, '年'));
				frmKensaku.selFromYear.focus();
				return false;
			}
		}
		
	//月(範囲指定の場合のみ)	
	}else if (document.frmKensaku.rdoDateJyoken[1].checked==true){
		if(apstrHaniJyoken == "2"){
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
		if(apstrHaniJyoken == "2"){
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
// 機能概要: ﾏﾙﾁｾﾚｸﾄﾎﾞｯｸｽ未選択ﾁｪｯｸ
// ==========================================
function asjMultiListNoSelectChk(){

	var jTani = $("input[name=rdoTenpoTani]:checked").val();
	var jMeisaiList;
	var jErrStr;
		
	if(jTani == 1){
		jMeisaiList = asjGetMultipleValue(frmKensaku.selChikuList);
		jErrStr = "地区名称"
	}
		
	if(jTani == 2){
		jMeisaiList = asjGetMultipleValue(frmKensaku.selGyotaiList);
		jErrStr = "業態名称"
	}
		
	if(jTani == 3){
		jMeisaiList = asjGetMultipleValue(frmKensaku.selTenpoList);
		jErrStr = "店舗名"
	}

	if(jTani == 4){
		jMeisaiList = asjGetMultipleValue(frmKensaku.selKigyoFcOwnerList);
		jErrStr = "企業名"
	}

	if (jMeisaiList == ""){
		alert(cfReplaceMessage(MSG_ERR001, jErrStr));
		return false;
	}
	
	// ﾁｪｯｸOK
	return true;
}

// ==========================================
// 機能概要: 出力区分による検索条件切替
// ==========================================
function asKbnChange(jFlg){

	//地区選択時
	if (jFlg == 0) {
		// 表示ブロック切替
		document.getElementById('areaTiku').style.display   = "block";
		document.getElementById('areaGyotai').style.display = "none";
		document.getElementById('areaTenpo').style.display  = "none";
		if ($('#areaFc').length){
			document.getElementById('areaFc').style.display = "none";
		}
	}

	//業態選択時
	if (jFlg == 1){
		// 表示ブロック切替
		document.getElementById('areaTiku').style.display   = "none";
		document.getElementById('areaGyotai').style.display = "block";
		document.getElementById('areaTenpo').style.display  = "none";
		if ($('#areaFc').length){
			document.getElementById('areaFc').style.display = "none";
		}
	}

	//店舗選択時
	if (jFlg == 2){
		// 表示ブロック切替
		document.getElementById('areaTiku').style.display   = "none";
		document.getElementById('areaGyotai').style.display = "none";
		document.getElementById('areaTenpo').style.display  = "block";
		if ($('#areaFc').length){
			document.getElementById('areaFc').style.display = "none";
		}
	}

	//直営／ＦＣ選択時
	if (jFlg == 3){
		// 表示ブロック切替
		document.getElementById('areaTiku').style.display   = "none";
		document.getElementById('areaGyotai').style.display = "none";
		document.getElementById('areaTenpo').style.display  = "none";
		document.getElementById('areaFc').style.display     = "block";
	}

	return true;
}
 
// ==========================================
// 機能概要: ﾏﾙﾁｾﾚｸﾄﾎﾞｯｸｽからの選択値取得
// ==========================================
function asjGetMultipleValue(vObject){

	if (vObject){
	}else{
		//存在しない場合
		return '';
	}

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
        case "1":
            <%' 地区 ' %>
            xSelId = "idChikuSelector";
            break;
        case "2":
            <%' 業態 ' %>
            xSelId = "idGyotaiSelector";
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
        ("../tar160/sanshoAjax_disp.asp"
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