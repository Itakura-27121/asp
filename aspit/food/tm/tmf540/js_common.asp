<%
'************************************************************************
'*  ファイル名　  : js_common.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 共通JavaScript関数
'*  備考　　　　　:
'*  更新履歴　　　: 2011/05/20 Rev11.5.20 新規作成 by 池松
'*				  : Rev12.4.12 新勤怠2次フェーズ対応（テンポス要望分）by 佐藤
'*                : Rev17.5.12 No.16_100 売上取込エラー改善(NEC)(s-681) by 吉村み
'************************************************************************
%>

<%
Response.Buffer = TRUE
Response.Charset = "Shift_JIS"

Sub asCreateJavascript()
'************************************************************************
'*  関数名　　: Sub asCreateJavascript_Command() 
'*  版数　　　: 001
'*  機能概要　: ｺﾏﾝﾄﾞ部用JavaScript関数
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/05/20 Rev11.5.20 新規作成 by 池松
'*            : Rev17.5.12 No.16_100 売上取込エラー改善(NEC)(s-681) by 吉村み
'************************************************************************
%>
<script Language="JavaScript">
<!--

var P_CON_PHASE_UPDATE = "1"		// 更新処理
var P_CON_PHASE_DELETE = "9"		// 削除処理
var P_CON_PHASE_SEARCH = "10"		// 業態リスト表示
var P_CON_PHASE_SEARCH_S = "11"		// 閾値設定リスト表示

var P_CON_PHASE_SHIKII_M = "20"		// 閾値設定明細表示
var P_CON_PHASE_SHIKII_U = "21"		// 閾値設定明細表示(更新処理)
var P_CON_PHASE_SHIKII_D = "29"		// 閾値設定明細表示(削除処理)

var P_CON_PHASE_HANSOKU_M = "30"	// 販促設定明細表示
var P_CON_PHASE_HANSOKU_U = "31"	// 販促設定明細表示(更新処理)


<%	Call csFuncIsBlank %>		//ブランクチェック
<%	Call csFuncIsNumeric %>		//数値チェック
<%	Call csFuncIsNumeric2 %>	//数値チェック
<%	Call csFuncToHankaku %>		//全角文字から半角文字へ変換
<%	Call csFuncChkLength %>		//文字数をカウント(全角は2文字)
<%	Call csFuncChkSQL %>		//SQL文チェック
<%	Call csFuncIsCode %>		//コードチェック
<%	Call csFuncNumcompare %>	//数値大小比較チェック

/**
 *機能概要：コマンドボタン定義
 */
$(function() {

	// 基本設定ボタン押下時処理
	$("#imgConfigBase").click(function(){
		asjDisplayGyotaiList(P_CON_PHASE_SEARCH);
	});

	// 閾値設定ボタン押下時処理
	$("#imgConfigBase_s").click(function(){
		asjDisplayGyotaiList(P_CON_PHASE_SEARCH_S);
	});

	// 販促設定ボタン押下時処理
	$("#imgConfigBase_h").click(function(){
		asjDisplayMeisai();
	});	
	
	// 更新ボタン押下時処理
	$("#imgUpdate").click(function(){
		asjUpdate(frmMeisai.hidPhase.value);
	});
	
	// 削除ボタン押下時処理
	$("#imgDelete").click(function(){
		asjDelete(frmMeisai.hidPhase.value);
	});	

	// 閉じる(サブウィンドウ)ボタン押下時処理
	$("#imgSubClose").click(function(){
		asjCloseSubWin();
	});

})


/**
 *機能概要：画面表示初期処理
 */
function asInitDisp(xPhase, xBunsekiKbn, xSeigyoKbn, xGyotaiCd, xErrFlg){
	if(xErrFlg==1){
		// ｴﾗｰ発生時 ･･･ 処理終了
		return;
	}

	if(xPhase != P_CON_PHASE_UPDATE && xPhase != P_CON_PHASE_DELETE && xPhase != P_CON_PHASE_SEARCH && xPhase != P_CON_PHASE_SEARCH_S) {
		if (xPhase == '' || xPhase == 0) {
			frmMeisai.txtARank.focus();
			afChgRank();
			LockTime(xBunsekiKbn);
			if(xGyotaiCd == ""){
				ControlSeigyoDate(xSeigyoKbn);
			}
		}else if (xPhase == P_CON_PHASE_SHIKII_M){
			frmMeisai.txtJinkenhiritsu.focus();
		}
	}
	
	if(xPhase == P_CON_PHASE_SEARCH || xPhase == P_CON_PHASE_SEARCH_S) {
		// 業態リスト表示判定
		asDispGyotaiList(xPhase);
	}
}

/**
 *機能概要：開始時間終了時間制御
 */
function LockTime(jpKbn){
	if (jpKbn==0){
		frmMeisai.selKaishimin.disabled = true;
		frmMeisai.selSyuryomin.disabled = true;
	}else{
		frmMeisai.selKaishimin.disabled = false;
		frmMeisai.selSyuryomin.disabled = false;}
}

function ControlSeigyoDate(Kbn){
	if (Kbn==0){
		//念の為制御日付を0にする
		//日数
		frmMeisai.selSeigyoDate.selectedIndex = 0;
		frmMeisai.selSeigyoDate.value=0;
		//時間
		frmMeisai.selSeigyoHour.selectedIndex = 0;
		frmMeisai.selSeigyoHour.value='00';
		//分
		frmMeisai.selSeigyoMin.selectedIndex = 0;
		frmMeisai.selSeigyoMin.value='00';
		//制御無し用の表示
		//入力制御日数
		document.getElementById('divNOSeigyoDate').style.display = 'inline';
		document.getElementById('divSeigyoDate').style.display = 'none';
		//入力可能時刻
		document.getElementById('divNOSeigyoTime').style.display = 'inline';
		document.getElementById('divSeigyoTime').style.display = 'none';
	}else{
		//制御有用の表示
		frmMeisai.selSeigyoDate.style.display = 'inline';
		//入力制御日数
		document.getElementById('divNOSeigyoDate').style.display = 'none';
		document.getElementById('divSeigyoDate').style.display = 'inline';
		//入力可能時刻
		document.getElementById('divNOSeigyoTime').style.display = 'none';
		document.getElementById('divSeigyoTime').style.display = 'inline';
		}
}

<% if Request("hidPhase")<>"1" then	%>
//出力順セット
function afSetJuni(apintId)
{
var i
var apFlg
var apValue
	if (frmMeisai.txtJikanRank[apintId].value>24 || frmMeisai.txtJikanRank[apintId].value<1){return false}
	for (i=0;i<=23;i++){
		if (i!=apintId){
			if (frmMeisai.txtJikanRank[i].value!=""){
				apFlg=true;}
		}
	}
	if (apFlg!=true){
		for (i=0;i<=23;i++){
			apValue=Number(frmMeisai.txtJikanRank[apintId].value)-(apintId-i);
			if (apValue<1){
				apValue=apValue+24;}
			if (apValue>24){
				apValue=apValue-24;}
			frmMeisai.txtJikanRank[i].value=apValue;
		}
	}
}

/**
 *機能概要：ABCランク入力チェック
 */
function afChkABC()
{
	if (csFuncIsBlank(frmMeisai.txtARank,"Ａランク")==false){return false};		//ブランクチェック
	if (csFuncToHankaku(frmMeisai.txtARank)==false){return false};				//全角⇒半角
	if (csFuncIsNumeric(frmMeisai.txtARank)==false){return false};				//数値チェック
	if (frmMeisai.txtARank.value>98 || frmMeisai.txtARank.value<0){
		alert("1～98までの数値を入力してください。");
		frmMeisai.txtARank.focus();
		return false;}
	if (csFuncChkLength(frmMeisai.txtARank,2)==false){return false};			//桁数チェック

	if (csFuncIsBlank(frmMeisai.txtBRank,"Ｂランク")==false){return false};		//ブランクチェック
	if (csFuncToHankaku(frmMeisai.txtBRank)==false){return false};				//全角⇒半角
	if (csFuncIsNumeric(frmMeisai.txtBRank)==false){return false};				//数値チェック
	if (frmMeisai.txtBRank.value>99 || frmMeisai.txtBRank.value<0){
		alert("1～99までの数値を入力してください。");
		frmMeisai.txtBRank.focus();
		return false;}
	if (csFuncChkLength(frmMeisai.txtBRank,2)==false){return false};			//桁数チェック
	
	if (Number(frmMeisai.txtBRank.value)<=Number(frmMeisai.txtARank.value)){	//大小チェック
		alert("Ａランクより大きい数値を入力してください。");
		frmMeisai.txtBRank.focus();
		return false;}
		
	return true;
}

/**
 *機能概要：ABCランク開始率セット
 */
function afChgRank()
{
	var i;
	var Aflg=true;
	var Bflg=true;
	for (i=0; i<frmMeisai.txtARank.value.length; i++){
		if ("0123456789".indexOf(frmMeisai.txtARank.value.charAt(i),0) < 0){
			idBRank.innerText = " %";Aflg=false;}
	}
	for (i=0; i<frmMeisai.txtBRank.value.length; i++){
		if ("0123456789".indexOf(frmMeisai.txtBRank.value.charAt(i),0) < 0){
			idCRank.innerText = " %";Bflg=false;}
	}
	if (Aflg == true){
	idBRank.innerText=Number(frmMeisai.txtARank.value)+0.1+" %";}
	if (Bflg == true){
	idCRank.innerText=Number(frmMeisai.txtBRank.value)+0.1+" %";}
}

/**
 *機能概要：時間帯チェック(基本設定更新前の入力チェックを行っている)
 */
function afChkJikantai()
{
var i
var j
var apFlg
var apTime
var apTimeSpan
var apSMin
var apEMin


var apTimeArry = new Array
var apTimeArry2 = new Array

	for (i=0;i<=23;i++){
		apTimeArry[i]=0;
	}
		
	if (afChkABC()==false){return false};		//ABCﾗﾝｸﾁｪｯｸ
	
	//時間帯1
	for (i=0;i<=9;i++){
		csFuncChkSQL(frmMeisai.txtTimeNm[i]);		//シングルクォーテーション削除
		if (csFuncChkLength(frmMeisai.txtTimeNm[i],20)==false){return false};		//桁数チェック
		if (frmMeisai.txtTimeNm[i].value==""){
			apFlg=true;}
		else{
			//時間帯重複チェック
			apSMin = 0;
			apEMin = 0;
			if (frmMeisai.selSTimeMin[i].value == '30'){apSMin = 0.5;}
			if (frmMeisai.selETimeMin[i].value == '30'){apEMin = 0.5;}
			apTime = (Number(frmMeisai.selSTime[i].value) + apSMin) * 2
			if (Number(frmMeisai.selSTime[i].value) + apSMin>=Number(frmMeisai.selETime[i].value) + apEMin){
				apTimeSpan=48+((Number(frmMeisai.selETime[i].value) + apEMin) * 2 -(Number(frmMeisai.selSTime[i].value) + apSMin) * 2);}
			else{
				apTimeSpan=(Number(frmMeisai.selETime[i].value) + apEMin) * 2 - (Number(frmMeisai.selSTime[i].value) + apSMin) * 2;}
			for (j=0;j<=apTimeSpan-1;j++){
			
				if (apTimeArry[apTime]==1){
					alert("時間帯1が重複しないように入力してください。");
					frmMeisai.selSTime[i].focus();
					return false;}
				else{
					apTimeArry[apTime]=1;
					apTime++;
					if (apTime>47){apTime=apTime-48;}
				}
			}
		}
	}
	
	for (i=0;i<=23;i++){
		apTimeArry2[i]=0;
	}

	//時間帯2
	for (i=0;i<=1;i++){
		csFuncChkSQL(frmMeisai.txtTimeNm2[i]);		//シングルクォーテーション削除
		if (csFuncChkLength(frmMeisai.txtTimeNm2[i],20)==false){return false};		//桁数チェック
		if (frmMeisai.txtTimeNm2[i].value==""){
			apFlg=true;}
		else{
			//時間帯重複チェック
			apSMin = 0;
			apEMin = 0;
			if (frmMeisai.selSTimeMin2[i].value == '30'){apSMin = 0.5;}
			if (frmMeisai.selETimeMin2[i].value == '30'){apEMin = 0.5;}
			apTime = (Number(frmMeisai.selSTime2[i].value) + apSMin) * 2
			if (Number(frmMeisai.selSTime2[i].value) + apSMin>=Number(frmMeisai.selETime2[i].value) + apEMin){
				apTimeSpan=48+((Number(frmMeisai.selETime2[i].value) + apEMin) * 2 -(Number(frmMeisai.selSTime2[i].value) + apSMin) * 2);
			}else{
				apTimeSpan=(Number(frmMeisai.selETime2[i].value) + apEMin) * 2 - (Number(frmMeisai.selSTime2[i].value) + apSMin) * 2;
			}
			
			for (j=0;j<=apTimeSpan-1;j++){
				if (apTimeArry2[apTime]=="1"){
					alert("時間帯2が重複しないように入力してください。");
					frmMeisai.selSTime2[i].focus();
					return false;
				}else{
					apTimeArry2[apTime]=1;
					apTime++;
					if (apTime>47){
						apTime=apTime-48;
					}
				}
			}
		}
	}
	
	if($("#idASPITShiten").val()==0){
	    if (confirm("担当支店が選択されていませんがよろしいですか？")==false){
	        frmMeisai.selASPITShiten.focus();
	        return false;
	    }
	}	
	if (apFlg){
		if (confirm("時間帯名称の未入力行は削除されます。更新してもよろしいですか？")==false){
			return false;}
		else{
			return true;}
	}else{
		if (confirm("更新します。よろしいですか？")==false){
			return false;
		}else{
			return true;}
	}
}
<% end if	%>

/**
 *機能概要：業態リスト表示
 */
function asjDisplayGyotaiList(pPhase) {
	var xConfirm;
	var xDispMeisai
	
	xDispMeisai = frmMeisai.hidDispMeisaiFlg.value;
	if(xDispMeisai == 1){
		// 明細表示時のみ、ﾎﾞﾀﾝ押下時に確認ﾒｯｾｰｼﾞを表示する
		xConfirm = confirm("今回の編集内容がなくなりますが、よろしいですか?");
		if(!xConfirm){
			return;
		}
	}
	
	// 更新ボタンを非表示に
	afSetUpdEna(0);
	
	// 業態リスト表示区分を設定
	document.forms.frmMeisai.hidPhase.value = pPhase;
	document.forms.frmMeisai.submit();
	return true;
}

/**
 *機能概要：販促設定明細表示
 */
function asjDisplayMeisai() {
	var xConfirm;
	var xDispMeisai
	
	xDispMeisai = frmMeisai.hidDispMeisaiFlg.value;
	if(xDispMeisai == 1){
		// 明細表示時のみ、ﾎﾞﾀﾝ押下時に確認ﾒｯｾｰｼﾞを表示する
		xConfirm = confirm("今回の編集内容がなくなりますが、よろしいですか?");
		if(!xConfirm){
			return;
		}
	}
	
	// 業態リスト表示区分を設定
	frmMeisai.hidPhase.value = P_CON_PHASE_HANSOKU_M;
	frmMeisai.submit();
	return true;
}

/**
 *機能概要：更新処理呼び出し
 */
function asjUpdate(pPhase) {

	if (pPhase == P_CON_PHASE_UPDATE) {
	//基本設定

	    // 入力ﾁｪｯｸ
		if(!afChkJikantai()){
			return false;
		}
		
		document.forms.frmMeisai.hidPhase.value = P_CON_PHASE_UPDATE;
	
	}else if (pPhase == P_CON_PHASE_SHIKII_M) {
	//閾値設定
	
		// 入力ﾁｪｯｸ
		if(!afChkRitsu()){
			return false;
		}
		
		if (confirm("更新します。よろしいですか？")==false){
			return false;
		}
		
		document.forms.frmMeisai.hidPhase.value = P_CON_PHASE_SHIKII_U;
		
	}else{
	//販促設定
		if (confirm("更新します。よろしいですか？")==false){
			return false;
		}
		
		// 入力ﾁｪｯｸ
		document.forms.frmMeisai.hidPhase.value = P_CON_PHASE_HANSOKU_U;
		
	}
	
	
	// ﾁｪｯｸOK･･･更新処理実行
	document.forms.frmMeisai.submit();
	return true;
}

/**
 *機能概要：閾値入力チェック
 */
function afChkRitsu()
{

	if (csFuncToHankaku(frmMeisai.txtJinkenhiritsu)==false){return false};			//全角⇒半角
	if (csFuncToHankaku(frmMeisai.txtJinkenhiritsu_pa)==false){return false};		//全角⇒半角
	if (csFuncToHankaku(frmMeisai.txtGenkaritsu)==false){return false};				//全角⇒半角
	if (csFuncIsNumeric2(frmMeisai.txtJinkenhiritsu,2,1)==false){return false};		//数値チェック
	if (csFuncIsNumeric2(frmMeisai.txtJinkenhiritsu_pa,2,1)==false){return false};	//数値チェック
	if (csFuncIsNumeric2(frmMeisai.txtGenkaritsu,2,1)==false){return false};		//数値チェック

	//マイナスチェック
	if (afMinusChk(frmMeisai.txtJinkenhiritsu)==false){return false};
	if (afMinusChk(frmMeisai.txtJinkenhiritsu_pa)==false){return false};
	if (afMinusChk(frmMeisai.txtGenkaritsu)==false){return false};
	
	return true;
}

function afMinusChk(ptxtBox)
{
	if (ptxtBox.value.charAt(0)=="-") {
		alert("0未満の数値は入力できません");
		ptxtBox.focus();
		return false;
	}

}
/**
 *機能概要：更新ボタンの表示/非表示設定
 */
function afSetUpdEna(jpFlg)
{
	if (jpFlg==0){
		imgUpdate.style.visibility = "hidden";
		imgDelete.style.visibility = "hidden";
	}
	else{
		imgUpdate.style.visibility = "";
		imgDelete.style.visibility = "";
	}
}

/**
 * 機能概要：明細画面ﾘｾｯﾄ
 */
function asjReset(xGyotaiCd){
	var xBunsekiKbn;
	var xSeigyoKbn
	
	// 入力値ﾘｾｯﾄ
	frmMeisai.reset();
	
	// ﾗﾝｸ、分析区分、制御区分による項目の制御を行う
	// ﾘｾｯﾄ後の分析時間の選択値を取得
	xBunsekiKbn = frmMeisai.selBunsekiKbn.value;
	xSeigyoKbn = $("input[name=rdoSeigyoKbn]:checked").val();
	
	frmMeisai.txtARank.focus();
	afChgRank();
	LockTime(xBunsekiKbn);
	
	// 入力制御日数・時刻の制御は「企業基本」時のみ
	if(xGyotaiCd == ""){
		ControlSeigyoDate(xSeigyoKbn);
	}
}

/**
 * 機能概要：明細画面ﾘｾｯﾄ
 */
function asjReset_S(xPhase){
	
	// 入力値ﾘｾｯﾄ
	frmMeisai.reset();
	
	if(xPhase == P_CON_PHASE_SHIKII_M){
	// 閾値設定
		frmMeisai.txtJinkenhiritsu.focus();
	}else{
	// 販促設定
		frmMeisai.txtARank.focus();
	}
	
}

/**
 * 機能概要：削除ボタン押下
 */
function asjDelete(pPhase){
	var xConfirm;
	
	xConfirm = confirm("削除処理を行います。よろしいですか?");
	if(!xConfirm){
		return;
	}
	
	// 削除処理実行
	if (pPhase == P_CON_PHASE_UPDATE) {
	//基本設定
		frmMeisai.hidPhase.value = P_CON_PHASE_DELETE;
			
	}else if (pPhase == P_CON_PHASE_SHIKII_M) {
	//閾値設定
		frmMeisai.hidPhase.value = P_CON_PHASE_SHIKII_D;

	}

	frmMeisai.submit();
}

/**
 * 機能概要：業態リストの表示
 */
function asDispGyotaiList(xPhase)
{
	// Phaseの値によって業態リストを表示する
	if(xPhase == P_CON_PHASE_SEARCH){
		asjCookieLoad();
		
	}else if (xPhase == P_CON_PHASE_SEARCH_S){
		asjCookieLoad_S();
	}
	
	cfOpenPopup("divDispGyotaiListArea");

}

/**
 * 機能概要：業態リストクローズ
 */
function asjCloseSubWin(){
	cfClosePopup();
}

/**
 *機能概要：業態の検索条件をクリアする
 */
function asjClearSubWin(xPhase) {

	// 明細部をクリア
	$("#search_gyotai_divMeisaiBlock").html("");
	$("#Ajax_divWait").hide();
	
	if(xPhase == 0){
		asjCookieLoad();
	}else{
		frmSearchGyotai.reset();
		asjCookieLoad_S();
	}
	
}

/**
 *機能概要：ページ遷移処理（次のデータ）
 */
function asjMoveNextPage() {
	var xRcdNumber = $("#hidSearch_RcdNumber").val();
	asjSearch_Begin(1, xRcdNumber);
}

/**
 *機能概要：ページ遷移処理（次のデータ）(閾値設定用)
 */
function asjMoveNextPage_S() {
	var xRcdNumber = $("#hidSearch_RcdNumber").val();
	asjSearch_Begin_S(1, xRcdNumber);
}

/**
 *機能概要：ページ遷移処理（前のデータ）
 */
function asjMovePrevPage() {
	var xRcdNumber = $("#hidSearch_RcdNumber").val();
	asjSearch_Begin(2, xRcdNumber);
}

/**
 *機能概要：ページ遷移処理（前のデータ）(閾値設定用)
 */
function asjMovePrevPage_S() {
	var xRcdNumber = $("#hidSearch_RcdNumber").val();
	asjSearch_Begin_S(2, xRcdNumber);
}

/**
 *機能概要：ページ遷移処理（ページセレクトボックス変更）
 */
function asjMovePage(xPage) {

	var xDispMaxCnt = $("#selSearch_DispMaxCnt").val();
	asjSearch_Begin(1,  xDispMaxCnt * (xPage - 2));
}

/**
 *機能概要：ページ遷移処理（ページセレクトボックス変更）(閾値設定用)
 */
function asjMovePage_S(xPage) {

	var xDispMaxCnt = $("#selSearch_DispMaxCnt").val();
	asjSearch_Begin_S(1,  xDispMaxCnt * (xPage - 2));
}
/**
 *機能概要：検索押下処理(基本設定用)
 *
 * @param xHoukou 検索方向
 * @param xRcdNumber レコードナンバー
 */
function asjSearch_Begin(xHoukou, xRcdNumber) {
var xDispMaxCnt;
var xConfigStatus;
	
	// 検索ボタン使用不可の場合、処理を抜ける
	if ($("#imgSubSearch").css("opacity") != "1") {
		return;
	}
	
	// 検索条件のCookie保存
	asjSetCookie();
	
	// Wait画像表示
	$("#Ajax_divWait").show();
	
	// 明細クリア
	$("#search_gyotai_divMeisaiBlock").html("");
	
	// 検索ボタンを使用不可に
	$("#imgSubSearch").css("opacity", "0.3");
	$("#imgSubClear").css("opacity", "0.3");
	
	// 検索入力値を取得
	xDispMaxCnt = $("#selSearch_DispMaxCnt").val();
	xConfigStatus	= $("input[name=rdoSearch_ConfigStatus]:checked").val();
	
	// ajax設定
	$.ajaxSetup({timeout:10000, type:"GET"});
	
	// 明細ページ読込み開始	
	$("#search_gyotai_divMeisaiBlock").load
		(  "list.asp  #divSearchResult"
		 , {  
			  ConfigStatus	: xConfigStatus
			, DispMaxCnt	: xDispMaxCnt
			, Houkou		: xHoukou
			, RcdNumber		: xRcdNumber
		   }
		 , function(text, status) {asjSearch_CallBack(text, status);}
		);
}

/**
 *機能概要：検索押下処理(閾値設定用)
 *
 * @param xHoukou 検索方向
 * @param xRcdNumber レコードナンバー
 */
function asjSearch_Begin_S(xHoukou, xRcdNumber) {
var xDispMaxCnt;
	
	// 検索ボタン使用不可の場合、処理を抜ける
	if ($("#imgSubSearch").css("opacity") != "1") {
		return;
	}

	// 全角から半角へ変更(From)
	csFuncToHankaku(frmSearchGyotai.txtSearchTenpo_CodeFrom);


	// 数値チェック(From)
	if (!csFuncIsCode(frmSearchGyotai.txtSearchTenpo_CodeFrom, 1)) {
		return;
	}
	if ($("input[name=rdoSearchTenpo_CodeType]:checked").val() == 1) {
		// 全角から半角へ変更(To)
		csFuncToHankaku(frmSearchGyotai.txtSearchTenpo_CodeTo);
		// 数値チェック(To)
		if (!csFuncIsCode(frmSearchGyotai.txtSearchTenpo_CodeTo, 1)) {
			return;
		}
		// 大小比較チェック
		if (!csFuncNumcompare(frmSearchGyotai.txtSearchTenpo_CodeFrom, frmSearchGyotai.txtSearchTenpo_CodeTo)) {
			return;
		}
	}
	
	// Byteチェック(名称)
	if (!csFuncChkLength(frmSearchGyotai.txtSearchTenpo_Name, 50)) {
		return;
	}
	
	// Sqlチェック(名称)
	csFuncChkSQL(frmSearchGyotai.txtSearchTenpo_Name);

	
	// 検索条件のCookie保存
	asjSetCookie_S();
	
	// Wait画像表示
	$("#Ajax_divWait").show();
	
	// 明細クリア
	$("#search_gyotai_divMeisaiBlock").html("");
	
	// 検索ボタンを使用不可に
	$("#imgSubSearch").css("opacity", "0.3");
	$("#imgSubClear").css("opacity", "0.3");
	
	// ajax設定
	$.ajaxSetup({timeout:10000, type:"GET"});
	
	// 明細ページ読込み開始
	
	$("#search_gyotai_divMeisaiBlock").load
		(  "list_shikii.asp  #divSearchResult"
		 , {  
			  DispMaxCnt	: $("#selSearch_DispMaxCnt").val()
			, ConfigDisp	: $("input[name=rdoSearch_ConfigDisp]:checked").val()
			, TenpoCodeF	: $("#txtSearchTenpo_CodeFrom").val()
			, TenpoCodeT	: $("#txtSearchTenpo_CodeTo").val()
			, TenpoCodeType	: $("input[name=rdoSearchTenpo_CodeType]:checked").val()
			, TenpoName		: EscapeSJIS($("#txtSearchTenpo_Name").val())
			, TenpoNameType	: $("input[name=rdoSearchTenpo_NameType]:checked").val()
			, ConfigStatus	: $("input[name=rdoSearch_ConfigStatus]:checked").val()
			, SortOrder		: $("input[name=rdoSearchTenpo_SortOrder]:checked").val()
			, Houkou		: xHoukou
			, RcdNumber		: xRcdNumber
		   }
		 , function(text, status) {asjSearch_CallBack(text, status);}
		);
		
}


/**
 *機能概要：非同期通信終了時処理(loadのコールバック)
 *
 * @param text 応答テキスト
 * @param status 結果ステータス
 */
function asjSearch_CallBack(text, status) {
	// Wait画像非表示
	$("#Ajax_divWait").hide();
	if (status == "success") {
		// 通信成功
	} else {
		// 通信失敗
		alert("非同期通信に失敗しました。");
	}
	// 検索ボタンを使用可能に
	$("#imgSubSearch").css("opacity", "1");
	$("#imgSubClear").css("opacity", "1");
}

/**
 *機能概要：検索条件のCookie保存(基本設定用)
 */
function asjSetCookie() {

	//表示件数
	csSetCookie("SelDispMax",frmSearchGyotai.selSearch_DispMaxCnt.value);
	//基本設定
	csSetCookie("RdoStatus",$("input[name=rdoSearch_ConfigStatus]:checked").val());
}

/**
 *機能概要：検索条件のCookie保存(閾値設定用)
 */
function asjSetCookie_S() {

	//表示件数
	csSetCookie("SelDispMax",frmSearchGyotai.selSearch_DispMaxCnt.value);

	//表示内容
	csSetCookie("RdoConfigDisp",$("input[name=rdoSearch_ConfigDisp]:checked").val());

	//店舗CDタイプ
	csSetCookie("RdoCodeType",$("input[name=rdoSearchTenpo_CodeType]:checked").val());

	//店舗名タイプ
	csSetCookie("RdoNameType",$("input[name=rdoSearchTenpo_NameType]:checked").val());

	//閾値設定
	csSetCookie("RdoConfigStatus",$("input[name=rdoSearch_ConfigStatus]:checked").val());

	//表示順
	csSetCookie("RdoSortOrder",$("input[name=rdoSearchTenpo_SortOrder]:checked").val());
}

/**
 *機能概要：Cookieからの初期設定値ロード(基本設定用)
 */
function asjCookieLoad() {
	var jRdoVal;
	var jSelVal;
	
	//表示件数
	jSelVal = csGetCookie("SelDispMax");
	if (jSelVal == ''){jSelVal=5}
	frmSearchGyotai.selSearch_DispMaxCnt.value = jSelVal;
	
	//基本設定
	jRdoVal = csGetCookie("RdoStatus");
	if (jRdoVal == ''){jRdoVal=3}
	frmSearchGyotai.rdoSearch_ConfigStatus[jRdoVal-1].checked = true;
}

/**
 *機能概要：Cookieからの初期設定値ロード(閾値設定用)
 */
function asjCookieLoad_S() {
	var jSelVal;
	var xValue;

	//表示件数
	xValue = csGetCookie("SelDispMax");
	if (xValue == ''){
		xValue=5;
	}
	frmSearchGyotai.selSearch_DispMaxCnt.value = xValue;
	

	// 表示内容
	xValue = csGetCookie("RdoConfigDisp");
	if (xValue == "") {
		xValue = "1";
	}
	$("input[name=rdoSearch_ConfigDisp]").val([xValue]);
	asjOnChangeDispType(xValue-1);

	// 店舗CDタイプ
	xValue = csGetCookie("RdoCodeType");
	if (xValue == "") {
		xValue = 0;
	}
	$("input[name=rdoSearchTenpo_CodeType]").val([xValue]);
	asjOnChangeCodeType(xValue);

	// 店舗名称タイプ
	xValue = csGetCookie("RdoNameType");
	if (xValue == "") {
		xValue = "0";
	}
	$("input[name=rdoSearchTenpo_NameType]").val([xValue]);
		
	
	//閾値設定
	xValue = csGetCookie("RdoConfigStatus");
	if (xValue == ''){
		xValue=3;
	}
	$("input[name=rdoSearch_ConfigStatus]").val([xValue]);
	
	// 表示順
	xValue = csGetCookie("RdoSortOrder");
	if (xValue == "") {
		xValue = "1";
	}
	$("input[name=rdoSearchTenpo_SortOrder]").val([xValue]);

	
}

/**
 *機能概要：店舗CD値指定切り替え対応
 *
 * @param xCodeType 店舗CD値指定
 */
function asjOnChangeCodeType(xCodeType) {
	if (xCodeType == 0) {
		$("#txtSearchTenpo_CodeTo").attr("disabled","disabled");
		$("#txtSearchTenpo_CodeTo").addClass("txtDisabled");
	} else {
		$("#txtSearchTenpo_CodeTo").removeAttr("disabled");
		$("#txtSearchTenpo_CodeTo").removeClass("txtDisabled");
	}
}

/**
 *機能概要：表示内容切り替え対応(閾値設定検索画面)
 *
 * @param xCodeType 0:全て 1:業態のみ
 */
function asjOnChangeDispType(xDispType) {
var xValue;

	if (xDispType == 0) {
	//全て
		$("#txtSearchTenpo_CodeFrom").removeAttr("disabled");
		$("#txtSearchTenpo_CodeFrom").removeClass("txtDisabled");
		
		// 店舗CDタイプ
		xValue = $("input[name=rdoSearchTenpo_CodeType]:checked").val();
		asjOnChangeCodeType(xValue);		
		
		$("#txtSearchTenpo_Name").removeAttr("disabled");
		$("#txtSearchTenpo_Name").removeClass("txtDisabled");
		
		$("#rdoSearchTenpo_CodeType_0").removeAttr("disabled");
		$("#rdoSearchTenpo_CodeType_1").removeAttr("disabled");

		$("#rdoSearchTenpo_NameType_0").removeAttr("disabled");
		$("#rdoSearchTenpo_NameType_1").removeAttr("disabled");
		$("#rdoSearchTenpo_NameType_2").removeAttr("disabled");
		$("#rdoSearchTenpo_NameType_3").removeAttr("disabled");
		
		$("#rdoSearchTenpo_SortOrder_2").removeAttr("disabled");
		
		
	} else {
	//業態のみ
		
		$("#txtSearchTenpo_CodeFrom").attr("disabled","disabled");
		$("#txtSearchTenpo_CodeFrom").addClass("txtDisabled");
		$("#txtSearchTenpo_CodeTo").attr("disabled","disabled");
		$("#txtSearchTenpo_CodeTo").addClass("txtDisabled");
		$("#txtSearchTenpo_Name").attr("disabled","disabled");
		$("#txtSearchTenpo_Name").addClass("txtDisabled");
		
		
		$("#rdoSearchTenpo_CodeType_0").attr("disabled","disabled");
		$("#rdoSearchTenpo_CodeType_1").attr("disabled","disabled");

		$("#rdoSearchTenpo_NameType_0").attr("disabled","disabled");
		$("#rdoSearchTenpo_NameType_1").attr("disabled","disabled");
		$("#rdoSearchTenpo_NameType_2").attr("disabled","disabled");
		$("#rdoSearchTenpo_NameType_3").attr("disabled","disabled");

		$("#rdoSearchTenpo_SortOrder_2").attr("disabled","disabled");
		
		$("input[name=rdoSearchTenpo_SortOrder]").val([1]);
		
	}
}
-->
</script>
<%
End Sub
%>