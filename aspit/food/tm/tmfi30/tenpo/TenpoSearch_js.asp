<!-- Rev 12.5.25 TenpoSelect_js.asp -->

<%
'************************************************************************
'*  モジュール名	: TenpoSelect_js.asp
'*  機能概要		: 店舗セレクト共通Javascript処理
'*  備考			: 
'*  更新履歴		: Rev12.5.25 新規作成 by 佐藤
'************************************************************************
%>

<%
Sub asIncludeTenpoSearchHeader()
'************************************************************************
'*  関数名		: Sub asIncludeTenpoSearchHeader()
'*  機能概要	: 店舗検索レイヤー用のHTMLヘッダ内イクルード文を作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev12.5.25 新規作成 by 佐藤
'************************************************************************
%>
<script type="text/javascript" src="tenpo/TenpoSearch.js"></script>

<script type="text/javascript">
<!--

var agTenpoSearch_C_Mode         = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var agTenpoSearch_C_LogonKigyoCd = "";           // ﾛｸﾞｵﾝ企業CD
var agTenpoSearch_C_LogonUserId  = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var agTenpoSearch_C_KitenDay     = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
var agTenpoSearch_C_TenpoKbn     = "1";          // 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
var agTenpoSearch_C_LayerTop     = "";           // 店舗検索レイヤーのTOP位置
var agTenpoSearch_C_LayerLeft    = "";           // 店舗検索レイヤーのLEFT位置

var agTenpoSearch_C_TenpoTankaFlg= "";		   // 店舗単価適用ﾌﾗｸﾞ（0:適用しない、1:適用する、9:全て）

var agTenpoSearch_C_DispMaxCnt;
var agTenpoSearch_C_CodeFrom;
var agTenpoSearch_C_CodeTo;
var agTenpoSearch_C_Name;
var agTenpoSearch_C_GyotaiCd;

$(function(){
	
	// 指定値を取得
	if ($("#idSelect_Common_Mode").size()         != 0) {agTenpoSearch_C_Mode         = $("#idSelect_Common_Mode").val();}
	if ($("#idSelect_Common_LogonKigyoCd").size() != 0) {agTenpoSearch_C_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();}
	if ($("#idSelect_Common_LogonUserId").size()  != 0) {agTenpoSearch_C_LogonUserId  = $("#idSelect_Common_LogonUserId").val();}
	if ($("#idSelect_Common_KitenDay").size()     != 0) {agTenpoSearch_C_KitenDay     = $("#idSelect_Common_KitenDay").val();}
	if ($("#idSelect_Common_TenpoKubun").size()   != 0) {agTenpoSearch_C_TenpoKbn     = $("#idSelect_Common_TenpoKubun").val();}
	if ($("#idSearch_Tenpo_LayerTop").size()      != 0) {agTenpoSearch_C_LayerTop     = $("#idSearch_Tenpo_LayerTop").val();}
	if ($("#idSearch_Tenpo_LayerLeft").size()     != 0) {agTenpoSearch_C_LayerLeft    = $("#idSearch_Tenpo_LayerLeft").val();}

	if ($("#idSelect_Common_TenpoTankaFlg").size()	!= 0) {agTenpoSearch_C_TenpoTankaFlg= $("#idSelect_Common_TenpoTankaFlg").val();}
    
    // 店舗検索ボタン押下時処理
    $(".TenpoSearchAreaOpener_C").click(function(){
		afInitializeTenpoSearchArea();
		// 店舗検索レイヤーを表示
		if ((agTenpoSearch_C_LayerTop != "") && (agTenpoSearch_C_LayerLeft != "")) {
			cfOpenPopup("idTenpoSearchArea_C", agTenpoSearch_C_LayerTop, agTenpoSearch_C_LayerLeft);
		} else if (agTenpoSearch_C_LayerTop != "") {
			cfOpenPopup("idTenpoSearchArea", agTenpoSearch_C_LayerTop);
		} else if (agTenpoSearch_C_LayerLeft != "") {
			cfOpenPopup("idTenpoSearchArea_C", undefined, agTenpoSearch_C_LayerLeft);
		} else {
			cfOpenPopup("idTenpoSearchArea_C");
		}
    })
	
})



// 店舗検索画面の初期化
function afInitializeTenpoSearchArea() {
	document.frmTenpoListSearch_C.reset();
	$("input[name='hidChkTenpoCd']").val("");
	$("input[name='hidChkTenpoNm']").val("");
	$("#idTenpoSearchArea_MeisaiWrapper_C").html("");
}

// 店舗検索処理
function afExecuteTenpoSearch(xHoukou, xStartNum) {
	var xRowCnt;
	var i;
	var xSelKigyoCd;
	var xTenpoCd;
	var rows;
	var xChkTenpoCd;
	var xChkTenpoNm;
	var xTmp;
	var xChkTenpoFlg;
	var xArrChkTenpoCd;
	
	// コマンドボタンを使用不可にする
	$("#idTenpoSearchArea_C image").attr("disabled", "disabled");
	
	// 検索用値を取得(初回検索時のみ)
	if (xHoukou == 0) {
		agTenpoSearch_C_DispMaxCnt = document.frmTenpoListSearch_C.selDispNum.value;
		agTenpoSearch_C_CodeFrom   = document.frmTenpoListSearch_C.txtCodeFrom.value;
		agTenpoSearch_C_CodeTo     = document.frmTenpoListSearch_C.txtCodeTo.value;
		agTenpoSearch_C_Name       = document.frmTenpoListSearch_C.txtName.value;
		if(document.frmTenpoListSearch_C.selGyotaiList.value != 0) {
			agTenpoSearch_C_GyotaiCd   = document.frmTenpoListSearch_C.selGyotaiList.value.slice(8).replace(/^0+([0-9]+)/,"$1");
		} else {
			agTenpoSearch_C_GyotaiCd   = 0;
		}
	}
	
	// 待ち画像表示
    $("#idAjaxWaitGif_C").show();
	
	// ページ遷移時に選択したﾁｪｯｸﾎﾞｯｸｽvalue値を取得
	xChkTenpoCd = $("input[name='hidChkTenpoCd']").val();
	xChkTenpoNm = $("input[name='hidChkTenpoNm']").val();
	
	
	
	// 現在ページでの選択状態のﾁｪｯｸﾎﾞｯｸｽvalue値を取得して、hiddenへ追加(初回検索時以外)
	if(xHoukou != 0) {
		for(i = 0;i < idTenpoSearchArea_MeisaiTable_C.rows.length-2;i++) {
			xTmp = $("#tenpoChkBox" + i).val().split(":");
			
			xChkTenpoFlg = 0
			
			if(xChkTenpoCd == "") {
				if($("#tenpoChkBox" + i).attr("checked")) {
				//チェックあり
					xChkTenpoCd = xTmp[0];
					xChkTenpoNm = xTmp[1];
				}
			
			} else {
			
				xArrChkTenpoCd = xChkTenpoCd.split(",");
			
				//同じ店舗CDがないかチェック
				for(j = 0;j < xArrChkTenpoCd.length;j++) {
			
					//同じ店舗CDあり
					if (xArrChkTenpoCd[j] == xTmp[0]) {
						if ($("#tenpoChkBox" + i).attr("checked")==false) {
						//チェックなし
						
							//チェックが外した場合は店舗CDを削除
							xChkTenpoCd = xChkTenpoCd.replace(xTmp[0],"");
							xChkTenpoNm = xChkTenpoNm.replace(xTmp[1],"");
							
							//「,,」⇒「,」
							xChkTenpoCd = xChkTenpoCd.replace(",,",",");
							xChkTenpoNm = xChkTenpoNm.replace(",,",",");
							
							//先頭に「,」がある場合は削除
							if (xChkTenpoCd.substring(0,1) == ",") {
								xChkTenpoCd = xChkTenpoCd.substring(1);
								xChkTenpoNm = xChkTenpoNm.substring(1);
							}

							//後方に「,」がある場合は削除
							if (xChkTenpoCd.substring(xChkTenpoCd.length - 1) == ",") {
								xChkTenpoCd = xChkTenpoCd.substring(0,xChkTenpoCd.length - 1);
								xChkTenpoNm = xChkTenpoNm.substring(0,xChkTenpoNm.length - 1);
							}
						}
					
						xChkTenpoFlg = 1;
						break;
					}			
				}
				
				if (xChkTenpoFlg == 0) {
							
					if ($("#tenpoChkBox" + i).attr("checked")) {
					//チェックあり
						xChkTenpoCd = xChkTenpoCd + "," + xTmp[0];
						xChkTenpoNm = xChkTenpoNm + "," + xTmp[1];
					}					
				}				
			}
		}
	
	}else{
		xChkTenpoCd = "";
		xChkTenpoNm = "";
	}
	
	
	$("input[name='hidChkTenpoCd']").val(xChkTenpoCd);
	$("input[name='hidChkTenpoNm']").val(xChkTenpoNm);
	
	// 選択企業CD取得
	xSelKigyoCd = "0";
	if ($("#idKigyoSelector").size() != 0) { xSelKigyoCd = $("#idKigyoSelector").val(); }

	//行数
	xRowCnt = $("#idTenpoCnt").val();

	xTenpoCd = "";
	rows = $("#idTblTenpo")[0].rows;
	
	if(xRowCnt != "0") {
		//すでに画面表示されている店舗CDを取得(検索対象から除外するため)
		for(i = 1; i <= xRowCnt; i++) {
			if(i != xRowCnt) {
				xTenpoCd = xTenpoCd + rows[i].cells[0].innerText + ",";
			} else {
				xTenpoCd = xTenpoCd + rows[i].cells[0].innerText;
			}
		}		
	}
	
	// Ajax処理実行
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idTenpoSearchArea_MeisaiWrapper_C").load
		(  "../tmfi30/tenpo/TenpoSearch_ajax.asp"
		 , {  Mode				: agTenpoSearch_C_Mode
		    , LogonKigyoCd		: agTenpoSearch_C_LogonKigyoCd
		    , LogonId			: agTenpoSearch_C_LogonUserId
		    , KintnDay			: agTenpoSearch_C_KitenDay
		    , hidTenpoKbn		: agTenpoSearch_C_TenpoKbn
		    , CodeFrom			: agTenpoSearch_C_CodeFrom
		    , CodeTo			: agTenpoSearch_C_CodeTo
		    , Name				: cfTenpoSearch_EscapeSJIS(agTenpoSearch_C_Name)
		    , DispMaxCnt		: agTenpoSearch_C_DispMaxCnt
		    , KensakuHoukou		: xHoukou
		    , StartNum			: xStartNum
		    , FlagMultiple		: $("#idTenpoSelector").attr("multiple")
		    , SelectedVal		: $("#idTenpoSelector").val() + ""
		    , SelKigyoCd		: xSelKigyoCd
		    , SelBunsekiGroup	: $("#selBunsekiGroup").val()
			, NotInTenpoCd      : xTenpoCd
			, GyotaiCd          : agTenpoSearch_C_GyotaiCd
			, hidTenpoTankaFlg  : agTenpoSearch_C_TenpoTankaFlg		    
			, hidChkTenpoCd     : xChkTenpoCd
		   }
         , function(text, status) {afExecuteTenpoSearch_CallBack(text, status);}
        );
        
}
// 店舗検索処理(コールバック)
function afExecuteTenpoSearch_CallBack(text, status) {

	//Ajax用ｾｯｼｮﾝﾁｪｯｸ関数
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}

	// 待ち画像非表示
    $("#idAjaxWaitGif_C").hide();
    
	if (status == "success") {
		$("#idTenpoSearchArea_C image").removeAttr("disabled");
		//画面ｻｲｽﾞを設定
		csSetPopupSize();
	}
}

//反映ボタン押下時
function afOnclickTenpoHaneiBtn() {
	var i;
	var rowCnt;
	var html;
	var xTmp;
	var xChkTenpoCd;
	var xChkTenpoNm;
	var xChkTenpoFlg;
	var xArrChkTenpoCd;
	
	xChkTenpoCd = "";
	xChkTenpoNm = "";
	
	// ページ遷移時に選択したﾁｪｯｸﾎﾞｯｸｽvalue値を取得
	if($("input[name='hidChkTenpoCd']").val() != "") {
		xChkTenpoCd = $("input[name='hidChkTenpoCd']").val();
		xChkTenpoNm = $("input[name='hidChkTenpoNm']").val();
	}
	
	// 現在ページでの選択状態のﾁｪｯｸﾎﾞｯｸｽvalue値を取得して、hiddenへ追加
	for(i = 0;i < idTenpoSearchArea_MeisaiTable_C.rows.length-2;i++) {
	
		xTmp = $("#tenpoChkBox" + i).val().split(":");
		xChkTenpoFlg = 0
	
		if(xChkTenpoCd == "") {
			if($("#tenpoChkBox" + i).attr("checked")) {
			//チェックあり
				xChkTenpoCd = xTmp[0];
				xChkTenpoNm = xTmp[1];
			}
				
		} else {
				
			xArrChkTenpoCd = xChkTenpoCd.split(",");
				
			//同じ店舗CDがないかチェック
			for(j = 0;j < xArrChkTenpoCd.length;j++) {
				
				//同じ店舗CDあり
				if (xArrChkTenpoCd[j] == xTmp[0]) {
					if ($("#tenpoChkBox" + i).attr("checked")==false) {
					//チェックなし
							
						//チェックが外した場合は店舗CDを削除
						xChkTenpoCd = xChkTenpoCd.replace(xTmp[0],"");
						xChkTenpoNm = xChkTenpoNm.replace(xTmp[1],"");
								
						//「,,」⇒「,」
						xChkTenpoCd = xChkTenpoCd.replace(",,",",");
						xChkTenpoNm = xChkTenpoNm.replace(",,",",");
								
						//先頭に「,」がある場合は削除
						if (xChkTenpoCd.substring(0,1) == ",") {
							xChkTenpoCd = xChkTenpoCd.substring(1);
							xChkTenpoNm = xChkTenpoNm.substring(1);
						}

						//後方に「,」がある場合は削除
						if (xChkTenpoCd.substring(xChkTenpoCd.length - 1) == ",") {
							xChkTenpoCd = xChkTenpoCd.substring(0,xChkTenpoCd.length - 1);
							xChkTenpoNm = xChkTenpoNm.substring(0,xChkTenpoNm.length - 1);
						}
					}
						
					xChkTenpoFlg = 1;
					break;
				}			
			}
					
			if (xChkTenpoFlg == 0) {
								
				if ($("#tenpoChkBox" + i).attr("checked")) {
				//チェックあり
					xChkTenpoCd = xChkTenpoCd + "," + xTmp[0];
					xChkTenpoNm = xChkTenpoNm + "," + xTmp[1];
				}					
			}				
		}
	}
	
	xChkTenpoCd = xChkTenpoCd.split(",");
	xChkTenpoNm = xChkTenpoNm.split(",");
	
	if($("#idTenpoCnt").val() == "0") {
		rowCnt = $("#idTenpoCnt").val();
	} else {
		rowCnt = $("#idTenpoAllCnt").val();
	}
	
	if (xChkTenpoCd != "") {
		//ﾁｪｯｸON行を、親画面へ書き込む
		for(i = 0; i < xChkTenpoCd.length; i++) {		
			html = '<tr>';
			html = html + '<td class="cell_field cell_right">';
			html = html + '<label id="lblTenpoCd' + rowCnt + '">' + xChkTenpoCd[i] + '</label>';
			html = html + '</td>';
			html = html + '<td class="cell_field">';
			html = html + '<label id="lblTenpoNm' + rowCnt + '">' + xChkTenpoNm[i] + '</label>';
			html = html + '</td>';
			html = html + '<td class="cell_field cell_center">';
			html = html + '<img src="<% = G_CON_IMG_BTN_SUB_REMOVE %>" id="imgTenpoClear' + rowCnt + '" alt="解除" class="img_right img_button" onclick="afOnclickTenpoReleseBtn(this);" />';
			html = html + '</td>';
			if($("input[name='phase']").val() == "4") {
				html = html + '<td class="cell_field cell_center">';
				html = html + '<input type="checkbox" id="idChkTenpo' + rowCnt + '" checked>';
				html = html + '</td>';
			}
			html = html + '</tr>';
			
			//画面へ書き込む
			$("#idTblTenpo").append(html);
			
			// 行数をプラス
			rowCnt++;
				
			//行数(hidden)設定
			$("#idTenpoCnt").val(Number($("#idTenpoCnt").val()) + 1);
			$("#idTenpoAllCnt").val(Number($("#idTenpoAllCnt").val()) + 1);
		}	
	
	}
	
	cfClosePopup();
}

//解除ボタン押下時の処理
function afOnclickTenpoReleseBtn(xObj) {
	var objTr;

	if (confirm("選択を解除してよろしいですか？")==false){
		return false;
	}
		
	//行削除
	objTr = xObj.parentNode.parentNode;
	objTr.parentNode.deleteRow(objTr.sectionRowIndex);

	//行数(hidden)をマイナス
	$("#idTenpoCnt").val(Number($("#idTenpoCnt").val())-1);
}

// 店舗複数選択のチェックボックスボタンを全選択する
function afTenpoMultiSelectCheckBox_AllCheck() {
	$("#idTenpoSearchArea_MeisaiTable_C input:checkbox").attr("checked", true);
}

// 店舗複数選択のチェックボックスボタンを全選択解除する
function afTenpoMultiSelectCheckBox_AllCheckOff() {
	$("#idTenpoSearchArea_MeisaiTable_C input:checkbox").removeAttr("checked");
}

function afFcTenpoSelectInputCheck() {
	// 全角から半角へ変更(From)
	<% csToHankaku  "document.frmTenpoListSearch_C.txtCodeFrom" %>
	// 数値チェック(From)
	<% csIsCode     "document.frmTenpoListSearch_C.txtCodeFrom" %>
	// 全角から半角へ変更(To)
	<% csToHankaku  "document.frmTenpoListSearch_C.txtCodeTo" %>
	// 数値チェック(To)
	<% csIsCode     "document.frmTenpoListSearch_C.txtCodeTo" %>
	// 大小比較チェック
	<% csNumcompare "document.frmTenpoListSearch_C.txtCodeFrom","document.frmTenpoListSearch_C.txtCodeTo" %>
	// 名称検索SQLチェック
	<% csChkSQL     "document.frmTenpoListSearch_C.txtName" %>
	// 正常終了
	return true;
}

//-->
</script>
<%
End Sub
%>
