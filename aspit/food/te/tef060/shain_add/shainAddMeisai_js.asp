<!-- shainAddMeisai_js.asp -->
<%
'************************************************************************
'*	ファイル名　: shainAddMeisai_js.asp
'*  機能概要　　: 社員追加・入替画面のJavaScript関数
'*  備考　　　　:
'*  更新履歴　　: Rev 11.12.13 新規作成 by 神田
'*  　　　　    : Rev 14.09.22 勤怠シフト改修三次 by 内田
'************************************************************************
%>

<%
Sub asJavaScript_ShainAddMeisai()
'************************************************************************
'*  関数名　　: Sub asJavaScript_ShainAddMeisai()
'*  機能概要　: 社員追加・入替部のJavaScript関数
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*  　　　　  : Rev 14.09.22 勤怠シフト改修三次 by 内田
'************************************************************************
%>
<script Language="JavaScript">
<!--

//読込処理
$(function () {

var jRcdNum;
var jMaxCnt;

//★読込時処理★

	//Android2.x 対応
	agOpenPopupHideIdName = 'idDivMain';
	//画面表示
	cfOpenPopup('divShainAdd_Meisai');
	//Wait画像を非表示
	$('#Ajax_divWait_Second').hide();

	//検索・リセット・戻るボタンを表示
	$('#imgSubShainSearch').show();
	$('#imgSubShainClear').show();
	$('#imgSubReturn').show();
	$('#divSubKensakuTitle').attr('style','float:left; margin-top:5px;');


	if ($('#hidPhase').val() == '1') {
	//従業員追加の場合

		//明細画面の再読込処理はcommon_js.aspのajaxComplete処理に記載
	}


//★各種設定★

	//「次へ」ボタン押下処理
	$('#imgSearchShainNext').click(function (){
		jRcdNum = document.frmShainAddMeisai.hidRcdNumber.value;
		$('#hidPhase').val(0); 	//ﾌｪｰｽﾞ
		$('#hidRcdNumber').val(jRcdNum); //ﾚｺｰﾄﾞ位置
		$('#hidKensakuHoukou').val(1); 	//検索方向
		asShainAddExecute();
	});

	//「前へ」ボタン押下処理
	$('#imgSearchShainPrev').click(function (){
		jRcdNum = document.frmShainAddMeisai.hidRcdNumber.value;
		$('#hidPhase').val(0); 	//ﾌｪｰｽﾞ
		$('#hidRcdNumber').val(jRcdNum); //ﾚｺｰﾄﾞ位置
		$('#hidKensakuHoukou').val(2); 	//検索方向
		asShainAddExecute();
	});

	//件数SelectBox OnChange処理
	$('#selSearchShainPage').change(function (){
		jMaxCnt = document.frmShainAddMeisai.hidSelKenssu.value;
		jRcdNum = jMaxCnt * ( this.value - 2 )
		$('#hidPhase').val(0); 	//ﾌｪｰｽﾞ
		$('#hidRcdNumber').val(jRcdNum);	//ﾚｺｰﾄﾞ位置
		$('#hidKensakuHoukou').val(1);		//検索方向
		asShainAddExecute();
	});

})


//社員CD・氏名click時処理
function asClickShainCodeName(vShainCd, vClickShainCd){

	if (vShainCd == '0'){
		asClickShainAdd(vClickShainCd);
	}else{
		asClickShainChange(vClickShainCd);
	}
}

//社員追加処理
function asClickShainAdd(vShainCd) {

    $('#hidPhase').val(1);          //ﾌｪｰｽﾞ
    $('#hidRcdNumber').val(0);      //ﾚｺｰﾄﾞ位置
    $('#hidKensakuHoukou').val(0);  //検索方向
	$('#hidClickShainCd').val(vShainCd);	//社員CD

	asShainAddExecute();
}

//社員入替処理
function asClickShainChange(vShainCd) {

//※※入替チェックはしないため、コメントアウト※※
//	//入力ﾁｪｯｸ処理
//	if (afCheckShainChange(vShainCd)==false){return false;}

	//入替用変数のセット
	document.frmTime.hidChangeMotoCode.value = "<%= aplngShainCode %>"	//入替元社員CD
	document.frmTime.hidChangeMotoDate.value = "<%= apstrDate %>"		//入替元年月日
	document.frmTime.hidChangeMotoDateCopyTo.value = "<%= apstrDateCopyTo %>"	//入替元年月日(複写)
	document.frmTime.hidChangeSakiCode.value = vShainCd					//入替先社員CD

	//レイヤーを閉じる
	$('#imgSubShainClose').click();

	//メイン画面再読込(再計算処理をClickした時の処理と同様)
	afKeisanNinzu();
}

//社員追加時再読込処理
function asShainAddReLoad() {

	//ﾌｪｰｽﾞをﾘｾｯﾄ
    $('#hidPhase').val(0);
	//従業員追加フラグをセット
	$('#idShainAddSearchDisplayFlg').val(1);
	//レイヤーを閉じる
	$('#imgSubShainClose').click();

	//メイン画面再読込(再計算処理をClickした時の処理と同様)
	afKeisanNinzu();

}

/* ※※入替チェックはしないため、コメントアウト※※

//社員入替ﾁｪｯｸ処理
function afCheckShainChange(vShainCd) {

var jIdx

	//応援かぶりが無いかﾁｪｯｸ
	if ($('input[name=hidOuenCheckCd]').length){
		for (jIdx = 0; jIdx < $('input[name=hidOuenCheckCd]').length; jIdx++){
			if ($('input[name=hidOuenCheckCd]').eq(jIdx).val()==vShainCd){
				//かぶりﾃﾞｰﾀ有り
				alert('指定した従業員は既に他店舗でシフト設定されているため入替できません');
				return false;
			}
		}
	}

	//自店舗ﾃﾞｰﾀが無いかﾁｪｯｸ
	if ($('input[name=hidJiTenpoCheckCd]').length){
		for (jIdx = 0; jIdx < $('input[name=hidJiTenpoCheckCd]').length; jIdx++){
			if ($('input[name=hidJiTenpoCheckCd]').eq(jIdx).val()==vShainCd){
				//自店舗ﾃﾞｰﾀ有り
				if (confirm('指定した従業員は既にシフト組みされていますが、上書きしてよろしいですか？')){
					return true;
				}else{
					return false;
				}
			}
		}
	}
	
	return true;
}
*/

//-->
</script>
<%
End Sub
%>
