<!-- kensaku_js.asp -->
<%
'************************************************************************
'*  ファイル名: kensaku_js.asp
'*  機能概要　: 検索画面用JavaScript
'*  備考　　　:
'*  更新履歴　: Rev.11.7.13 新規作成 by 田坂
'************************************************************************
%>
<script type="text/javascript">
//=================================================
// 画面ロード時
//=================================================
$(function () {
	//遷移してきた場合は、初期設定値のロードを行わない
	if ("<%= request("hidDispCount") %>" == ""){
		//クッキー取得
		asjLoadCookieData();
		$("#idTenpoSelector").css("display","");
		$("#idKigyoSelector").css("display","");
    }

	if(frmKensaku.nextSearchExecuteFlg.value == 1){
		$("#imgSearch").click();
	}
	
	if ("<%= Cstr(apintTenpoKbn) %>" == "<%= CON_TENPO %>"){
		$(".tdShuturyoku").hide()
	}

    //------------------------------------------------
    // 入力リセット押下時処理
    //------------------------------------------------
    $("#imgReset").click(function () {
		frmKensaku.reset();
		cfInitDateSelect();

		if ("<%= request("hidDispCount") %>" == ""){
		//メニューから遷移時
			//クッキー取得
			asjLoadCookieData();
		}else{
		//他画面から遷移時
			//遷移時の検索条件取得
			asjLoadSenniKensakuJouken();
		}
    });
})

//=================================================
// 入力チェック
//=================================================
function csjInputChk(){

	//管理者の場合の年のチェック
	if (!csjCheckYear()){
		return false;
	}

	// 入力チェックを実施
	if (!csjTaisyobiChk()){
		return false;
	}

    if ($("#idTenpoSelector").is(':visible')){

		if ($("#idTenpoSelector").val() == null){
			alert("店舗名を選択してください");
			return false;
		}
	}
	return true;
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
				return false;
			}
		}
		
	//月(範囲指定の場合のみ)	
	}else if (jYMD == 2){
		if(jHani == "2"){
			if (frmKensaku.selFromYear.value + "/" + frmKensaku.selFromMonth.value > frmKensaku.selToYear.value + "/" + frmKensaku.selToMonth.value) {
				// 「月の範囲指定が間違っています」
				alert(cfReplaceMessage(MSG_ERR002_1, '月'));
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
			<% csDatecompare "frmKensaku.selFromYear", "frmKensaku.selFromMonth", "frmKensaku.selFromDay", _
							 "frmKensaku.selToYear","frmKensaku.selToMonth","frmKensaku.selToDay" %>
		}
	}
	return true;
}

//=================================================
// クッキー取得処理
//=================================================
function asjLoadCookieData() {
	
	// 年度・月度・日
	asjLoadCookieData_rdo("rdoDateJyoken")
	
	// 単日指定・範囲指定
	asjLoadCookieData_rdo("rdoDateKikan")

	// 値割引明細・支払内訳
	asjLoadCookieData_rdo("rdoNaiyou");

	// 店舗明細・総合計・店舗明細＋総合計
	asjLoadCookieData_rdo("rdoShuturyoku");
}

//=================================================
// クッキー取得処理(ラジオボタン)
//=================================================
function asjLoadCookieData_rdo(jId){
var xValue

	xValue = csGetCookie(jId);

	$("#" + jId + "_" + xValue).attr('checked', 'checked');
	$("#" + jId + "_" + xValue).click();
}

//=================================================
// クッキー保存処理
//=================================================
function asjSaveCookieData() {
	// 年度・月度・日
	asjSetCookieData_rdo("rdoDateJyoken");

	// 単日指定・範囲指定
	asjSetCookieData_rdo("rdoDateKikan");

	// 値割引明細・支払内訳
	asjSetCookieData_rdo("rdoNaiyou");

	// 店舗明細・総合計・店舗明細＋総合計
	asjSetCookieData_rdo("rdoShuturyoku");
}

//=================================================
// クッキー保存処理(ラジオボタン)
//=================================================
function asjSetCookieData_rdo(jId){
	csSetCookie(jId, $("input[name=" + jId + "]:checked").val());
}

//=================================================
//遷移時の検索条件取得
//=================================================
function asjLoadSenniKensakuJouken(){
	// 年度・月度・日
	$("#rdoDateJyoken_" + $("#reset_rdoDateJyoken").val()).attr('checked', 'checked');
	$("#rdoDateJyoken_" + $("#reset_rdoDateJyoken").val()).click();

	// 単日指定・範囲指定
	$("#rdoDateKikan_" + $("#reset_rdoDateKikan").val()).attr('checked', 'checked');
	$("#rdoDateKikan_" + $("#reset_rdoDateKikan").val()).click();
				
	//表示期間From
	$("#idFromYear").val($("#reset_idFromYear").val());
	$("#idFromMonth").val($("#reset_idFromMonth").val());
	$("#idFromDay").val($("#reset_idFromDay").val());

	//表示期間To
	$("#idToYear").val($("#reset_idToYear").val());
	$("#idToMonth").val($("#reset_idToMonth").val());
	$("#idToDay").val($("#reset_idToDay").val());

	// 値割引明細/支払内訳
	$("#rdoNaiyou_" + $("#reset_rdoNaiyou").val()).attr('checked', 'checked');
	$("#rdoNaiyou_" + $("#reset_rdoNaiyou").val()).click();

	// 出力内容
	$("#rdoShuturyoku_" + $("#reset_rdoShuturyoku").val()).attr('checked', 'checked');
	$("#rdoShuturyoku_" + $("#reset_rdoShuturyoku").val()).click();
}
</script>
