<!-- Rev 12.5.25 MenuSelect_js.asp -->

<%
'************************************************************************
'*  モジュール名	: MenuSelect_js.asp
'*  機能概要		: メニューセレクト共通Javascript処理
'*  備考			: 
'*  更新履歴		: Rev 12.5.25 新規作成 by 佐藤 
'************************************************************************
%>

<%
Sub asIncludeMenuSearchHeader()
'************************************************************************
'*  関数名		: Sub asIncludeMenuSearchHeader()
'*  機能概要	: メニュー検索レイヤー用のHTMLヘッダ内イクルード文を作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 12.5.25 新規作成 by 佐藤 
'************************************************************************
%>
<script type="text/javascript" src="menu/MenuSearch.js"></script>

<script type="text/javascript">
<!--

var agMenuSearch_Mode         = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var agMenuSearch_LogonKigyoCd = "";           // ﾛｸﾞｵﾝ企業CD
var agMenuSearch_LogonUserId  = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var agMenuSearch_KitenDay     = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
var agMenuSearch_TenpoKbn     = "1";          // 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
var agMenuSearch_LayerTop     = "";           // 店舗検索レイヤーのTOP位置
var agMenuSearch_LayerLeft    = "";           // 店舗検索レイヤーのLEFT位置

var agMenuSearch_DispMaxCnt;
var agMenuSearch_CodeFrom;
var agMenuSearch_CodeTo;
var agMenuSearch_Name;
var agMenuSearch_MenuBumonCd;

$(function(){
	
	// 指定値を取得
	if ($("#idSelect_Common_Mode").size()         != 0) {agMenuSearch_Mode         = $("#idSelect_Common_Mode").val();}
	if ($("#idSelect_Common_LogonKigyoCd").size() != 0) {agMenuSearch_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();}
	if ($("#idSelect_Common_LogonUserId").size()  != 0) {agMenuSearch_LogonUserId  = $("#idSelect_Common_LogonUserId").val();}
	if ($("#idSelect_Common_KitenDay").size()     != 0) {agMenuSearch_KitenDay     = $("#idSelect_Common_KitenDay").val();}
	if ($("#idSelect_Common_TenpoKubun").size()   != 0) {agMenuSearch_TenpoKbn     = $("#idSelect_Common_TenpoKubun").val();}
	if ($("#idSearch_Menu_LayerTop").size()       != 0) {agMenuSearch_LayerTop     = $("#idSearch_Menu_LayerTop").val();}
	if ($("#idSearch_Menu_LayerLeft").size()      != 0) {agMenuSearch_LayerLeft    = $("#idSearch_Menu_LayerLeft").val();}
    
  /*
    // メニュー追加ボタン押下時処理
    $(".MenuSearchAreaOpener").click(function(){

		afInitializeMenuSearchArea();
		// メニュー検索レイヤーを表示
		if ((agMenuSearch_LayerTop != "") && (agMenuSearch_LayerLeft != "")) {
			cfOpenPopup("idMenuSearchArea", agMenuSearch_LayerTop, agMenuSearch_LayerLeft);
		} else if (agMenuSearch_LayerTop != "") {
			cfOpenPopup("idMenuSearchArea", agMenuSearch_LayerTop);
		} else if (agMenuSearch_LayerLeft != "") {
			cfOpenPopup("idMenuSearchArea", undefined, agMenuSearch_LayerLeft);
		} else {
			cfOpenPopup("idMenuSearchArea");
		}
    })
    */
	
})



// メニュー検索画面の初期化
function afInitializeMenuSearchArea() {
	document.frmMenuListSearch.reset();
	afjLoadMenuBumonSelect();
	$("input[name='hidChkMenuCd']").val("");
	$("input[name='hidChkMenuNm']").val("");
	$("#idMenuSearchArea_MeisaiWrapper").html("");
}

// メニュー検索処理
function afExecuteMenuSearch(xHoukou, xStartNum) {
	var xRowCnt;
	var xMenuCd;
	var xTenpoCd;
	var xStartDay;
    var xEndDay;
	var rows;
	var i;
	var xChkMenuCd;
	var xChkMenuNm;
	var xTmp;
	var xChkMenuFlg;
	var xArrChkMenuCd;
	
	// コマンドボタンを使用不可にする
	$("#idMenuSearchArea image").attr("disabled", "disabled");
	
	// 検索用値を取得(初回検索時のみ)
	if (xHoukou == 0) {
		agMenuSearch_DispMaxCnt = document.frmMenuListSearch.selDispNum.value;
		agMenuSearch_CodeFrom   = document.frmMenuListSearch.txtCodeFrom.value;
		agMenuSearch_CodeTo     = document.frmMenuListSearch.txtCodeTo.value;
		agMenuSearch_Name       = document.frmMenuListSearch.txtName.value;
		if(document.frmMenuListSearch.selMenuBumonList.value != 0) {
			agMenuSearch_MenuBumonCd   = document.frmMenuListSearch.selMenuBumonList.value;
		} else {
			agMenuSearch_MenuBumonCd   = 0;
		}
	}
	
	// 待ち画像表示
    $("#idAjaxWaitGif_Menu").show();
 
    
    // ページ遷移時に選択したﾁｪｯｸﾎﾞｯｸｽvalue値を取得
	xChkMenuCd = $("input[name='hidChkMenuCd']").val();
	xChkMenuNm = $("input[name='hidChkMenuNm']").val();

	// 現在ページでの選択状態のﾁｪｯｸﾎﾞｯｸｽvalue値を取得して、hiddenへ追加(初回検索時以外)
	if(xHoukou != 0) {
	
		for(i = 0;i < idMenuSearchArea_MeisaiTable.rows.length-2;i++) {
			xTmp = $("#menuChkBox" + i).val().split(":");
			
			xChkMenuFlg = 0
			
			if(xChkMenuCd == "") {
				if($("#menuChkBox" + i).attr("checked")) {
				//チェックあり
					xChkMenuCd = xTmp[0];
					xChkMenuNm = xTmp[1];		
				}
				
			} else {
			
				xArrChkMenuCd = xChkMenuCd.split(",");
			
				//同じメニューCDがないかチェック
				for(j = 0;j < xArrChkMenuCd.length;j++) {
				
			
					//同じﾒﾆｭｰCDあり
					if (xArrChkMenuCd[j] == xTmp[0]) {

			
						if ($("#menuChkBox" + i).attr("checked")==false) {
						//チェックなし
				
							//チェックが外した場合はﾒﾆｭｰCDを削除
							xChkMenuCd = xChkMenuCd.replace(xTmp[0],"");
							xChkMenuNm = xChkMenuNm.replace(xTmp[1],"");
							
							//「,,」⇒「,」
							xChkMenuCd = xChkMenuCd.replace(",,",",");
							xChkMenuNm = xChkMenuNm.replace(",,",",");
							
							//先頭に「,」がある場合は削除
							if (xChkMenuCd.substring(0,1) == ",") {
								xChkMenuCd = xChkMenuCd.substring(1);
								xChkMenuNm = xChkMenuNm.substring(1);
							}

							//後方に「,」がある場合は削除
							if (xChkMenuCd.substring(xChkMenuCd.length - 1) == ",") {
								xChkMenuCd = xChkMenuCd.substring(0,xChkMenuCd.length - 1);
								xChkMenuNm = xChkMenuNm.substring(0,xChkMenuNm.length - 1);
							}
						}
						
						xChkMenuFlg = 1;
						break;
					}
					
				}
				
				if (xChkMenuFlg == 0) {
							
					if ($("#menuChkBox" + i).attr("checked")) {
					//チェックあり
						xChkMenuCd = xChkMenuCd + "," + xTmp[0];
						xChkMenuNm = xChkMenuNm + "," + xTmp[1];
					}					
				}				
			}
		}
		
	
	}else{
		xChkMenuCd = "";
		xChkMenuNm = "";
	}
	
	$("input[name='hidChkMenuCd']").val(xChkMenuCd);
	$("input[name='hidChkMenuNm']").val(xChkMenuNm);
	
	
	// 店舗CD取得
	xTenpoCd = $("#selMenuTepo").val();
	
	// 開始日・終了日取得
	xStartDay = $("#idFromYear").val() + "/" + $("#idFromMonth").val() + "/" + $("#idFromDay").val();
	xEndDay = $("#idToYear").val() + "/" + $("#idToMonth").val() + "/" + $("#idToDay").val();


	// 行数
	xRowCnt = $("#idMenuCnt").val();

	xMenuCd = "";
	rows = $("#idTblMenu")[0].rows;

	
	if(xRowCnt != "0") {
		// すでに画面表示されているﾒﾆｭｰCDを取得(検索対象から除外するため)
		for(i = 1; i <= xRowCnt; i++) {
			if(i != xRowCnt) {
				xMenuCd = xMenuCd + rows[i].cells[0].innerText + ",";
			} else {
				xMenuCd = xMenuCd + rows[i].cells[0].innerText;
			}
		}		
	}


	// Ajax処理実行
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idMenuSearchArea_MeisaiWrapper").load
		(  "../tmfi30/menu/MenuSearch_ajax.asp"
		 , {  Mode				: agMenuSearch_Mode
		    , LogonKigyoCd		: agMenuSearch_LogonKigyoCd
		    , LogonId			: agMenuSearch_LogonUserId
		    , CodeFrom			: agMenuSearch_CodeFrom
		    , CodeTo			: agMenuSearch_CodeTo
		    , Name				: cfTenpoSearch_EscapeSJIS(agMenuSearch_Name)
		    , DispMaxCnt		: agMenuSearch_DispMaxCnt
		    , KensakuHoukou		: xHoukou
		    , StartNum			: xStartNum
		    , NotInMenuCd		: xMenuCd
			, MenuBumonCd       : agMenuSearch_MenuBumonCd
			, SelTenpoCd        : xTenpoCd
            , StartDay          : xStartDay
            , EndDay            : xEndDay
            , hidChkMenuCd      : xChkMenuCd
		   }
         , function(text, status) {afExecuteMenuSearchallBack(text, status);}
        );
        
}
// メニュー検索処理(コールバック)
function afExecuteMenuSearchallBack(text, status) {


	//Ajax用ｾｯｼｮﾝﾁｪｯｸ関数
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}

	// 待ち画像非表示
    $("#idAjaxWaitGif_Menu").hide();
    
	if (status == "success") {
		$("#idMenuSearchArea image").removeAttr("disabled");
		//画面ｻｲｽﾞを設定
		csSetPopupSize();
	}
}

//反映ボタン押下時
function afOnclickMenuHaneiBtn() {
	var i;
	var rowCnt;
	var html;
	var xTmp;
	var xChkMenuCd;
	var xChkMenuNm;
	var xChkMenuFlg;
	var xArrChkMenuCd;
	
	
	xChkMenuCd = "";
	xChkMenuNm = "";
	

	// ページ遷移時に選択したﾁｪｯｸﾎﾞｯｸｽvalue値を取得
	if($("input[name='hidChkMenuCd']").val() != "") {
		xChkMenuCd = $("input[name='hidChkMenuCd']").val();
		xChkMenuNm = $("input[name='hidChkMenuNm']").val();
	}
	

	// 現在ページでの選択状態のﾁｪｯｸﾎﾞｯｸｽvalue値を取得して、hiddenへ追加
	for(i = 0;i < idMenuSearchArea_MeisaiTable.rows.length - 2;i++) {
		
		xTmp = $("#menuChkBox" + i).val().split(":");
			
		xChkMenuFlg = 0
		
		if(xChkMenuCd == "") {
			if ($("#menuChkBox" + i).attr("checked")) {
			//チェックあり
				xChkMenuCd = xTmp[0];
				xChkMenuNm = xTmp[1];
			}
			
		} else {

			xArrChkMenuCd = xChkMenuCd.split(",");
			
			//同じメニューCDがないかチェック
			for(j = 0;j < xArrChkMenuCd.length;j++) {
			
				//同じﾒﾆｭｰCDあり
				if (xArrChkMenuCd[j] == xTmp[0]) {
				
					if ($("#menuChkBox" + i).attr("checked")==false) {
					//チェックなし
				
						//チェックが外した場合はﾒﾆｭｰCDを削除
						xChkMenuCd = xChkMenuCd.replace(xTmp[0],"");
						xChkMenuNm = xChkMenuNm.replace(xTmp[1],"");
						
						//「,,」⇒「,」
						xChkMenuCd = xChkMenuCd.replace(",,",",");
						xChkMenuNm = xChkMenuNm.replace(",,",",");
						
						//先頭に「,」がある場合は削除
						if (xChkMenuCd.substring(0,1) == ",") {
							xChkMenuCd = xChkMenuCd.substring(1);
							xChkMenuNm = xChkMenuNm.substring(1);
						}

						//後方に「,」がある場合は削除
						if (xChkMenuCd.substring(xChkMenuCd.length - 1) == ",") {
							xChkMenuCd = xChkMenuCd.substring(0,xChkMenuCd.length - 1);
							xChkMenuNm = xChkMenuNm.substring(0,xChkMenuNm.length - 1);
						}
						
					}
					xChkMenuFlg = 1;
					break;
				}			
			}
				
			if (xChkMenuFlg == 0) {
				
				if ($("#menuChkBox" + i).attr("checked")) {
				//チェックあり
					xChkMenuCd = xChkMenuCd + "," + xTmp[0];
					xChkMenuNm = xChkMenuNm + "," + xTmp[1];
				}					
			}				
		}
	}

	xChkMenuCd = xChkMenuCd.split(",");
	xChkMenuNm = xChkMenuNm.split(",");

	
	if($("#idMenuCnt").val() == "0") {
		rowCnt = $("#idMenuCnt").val();
	} else {
		rowCnt = $("#idMenuAllCnt").val();
	}

	if (xChkMenuCd != "") {
	
		// ﾁｪｯｸON行を、親画面へ書き込む
		for(i = 0; i < xChkMenuCd.length; i++) {
			html = '<tr>';
			html = html + '<td class="cell_field cell_right">';
			html = html + '<label id="lblMenuCd' + rowCnt + '">' +  xChkMenuCd[i] + '</label>';
			html = html + '</td>';
			html = html + '<td class="cell_field">';
			html = html + '<label id="lblMenuNm' + rowCnt + '">' +  xChkMenuNm[i] + '</label>';
			html = html + '</td>';
			html = html + '<td class="cell_field cell_center">';
			html = html + '<input type="text" id="idHanbaisu' + rowCnt + '" name="hanbaisu' + rowCnt + '" maxlength="8" class="txtNum8" value="0">';
			html = html + '</td>';
			html = html + '<td class="cell_field cell_center">';
			html = html + '<img src="<% = G_CON_IMG_BTN_SUB_REMOVE %>" id="imgMenuClear' + rowCnt + '" alt="解除" class="img_right img_button" onclick="afOnclickMenuReleseBtn(this);" />';
			html = html + '</td></tr>';
			
			// 画面へ書き込む
			$("#idTblMenu").append(html);
			
			// 行数をプラス
			rowCnt++;
			
			// 行数(hidden)設定
			$("#idMenuCnt").val(Number($("#idMenuCnt").val()) + 1);
			$("#idMenuAllCnt").val(Number($("#idMenuAllCnt").val()) + 1);
		}	
	
	}
	
	cfClosePopup();
}

// 解除ボタン押下時の処理
function afOnclickMenuReleseBtn(xObj) {
	var objTr;
	
	if (confirm("選択を解除してよろしいですか？")==false){
		return false;
	}
	
	// 行削除
	objTr = xObj.parentNode.parentNode;
	objTr.parentNode.deleteRow(objTr.sectionRowIndex);
	
	// 行数(hidden)をマイナス
	$("#idMenuCnt").val(Number($("#idMenuCnt").val())-1);
}

// メニュー複数選択のチェックボックスボタンを全選択する
function afMenuMultiSelectCheckBox_AllCheck() {
	$("#idMenuSearchArea_MeisaiTable input:checkbox").attr("checked", true);
}

// メニュー複数選択のチェックボックスボタンを全選択解除する
function afMenuMultiSelectCheckBox_AllCheckOff() {
	$("#idMenuSearchArea_MeisaiTable input:checkbox").removeAttr("checked");
}

//メニュー検索の入力チェック
function afMenuSelectInputCheck() {
	//不正文字チェック
	if(!afChkMenuCd(document.frmMenuListSearch.txtCodeFrom)) {
		return false;
	}
	if(!afChkMenuCd(document.frmMenuListSearch.txtCodeTo)) {
		return false;
	}
	
	// Byteチェック
	<% csChkLength  "document.frmMenuListSearch.txtCodeFrom","14" %>
	<% csChkLength  "document.frmMenuListSearch.txtCodeTo","14" %>
	
	// 大小比較チェック
	<% csNumcompare "document.frmMenuListSearch.txtCodeFrom","document.frmMenuListSearch.txtCodeTo" %>
	
	// 名称検索SQLチェック
	<% csChkSQL     "document.frmMenuListSearch.txtName" %>
	
	// Byteチェック
	<% csChkLength  "document.frmMenuListSearch.txtName","20" %>
	
	// 正常終了
	return true;
}

//メニューCD不正文字チェック
function afChkMenuCd(xObj) {
	var xValue;
	var ZenByte;
	var zenkaku;
	var hankaku;
	var chkTarget;
	var i;
	
	xValue  = xObj.value;
	ZenByte = "あ".length;
	
	zenkaku = "０１２３４５６７８９．－＋＿＠＜＞／＃＄＆（）＝＊：";
	zenkaku += "ＡＢＣＤＥＦＧＨＩＪＫＬＭＮＯＰＱＲＳＴＵＶＷＸＹＺ";
	zenkaku += "ａｂｃｄｅｆｇｈｉｊｋｌｍｎｏｐｑｒｓｔｕｖｗｘｙｚ";
	
	hankaku = "0123456789.-+_@<>/#$&()=*:";
	hankaku += "ABCDEFGHIJKLMNOPQRSTUVWXYZ";
	hankaku += "abcdefghijklmnopqrstuvwxyz";
	
	//シングルクォーテーションを削除
	while(xValue.search("[']")!=-1) {
		xValue=xValue.replace("'", "");
	}
	//ダブルクォーテーションを削除
	while(xValue.search('["]')!=-1) {
		xValue=xValue.replace('"', '');
	}
	//両側半角全角スペースを削除
	while(xValue.charAt(0) == " "||xValue.charAt(0) == "　") {
		xValue = xValue.slice(1, 99);
	}
	while(xValue.charAt(xValue.length-1) == " "||xValue.charAt(xValue.length-1) == "　") {
		xValue = xValue.slice(0, xValue.length-1);
	}
	
	for(i = 0; i <= hankaku.length-1; i++) {
		chkTarget = zenkaku.substring(i*ZenByte, i*ZenByte+ZenByte);
		while(xValue.indexOf(chkTarget) >= 0) {
			xValue = xValue.substring(0,xValue.indexOf(chkTarget))
				   + hankaku.charAt(i)
	               + xValue.substring(xValue.indexOf(chkTarget)
	               + ZenByte,xValue.length);
		}
	}
	
	//不正文字チェック
	for(i = 0; i < xValue.length; i++){ 
		if(hankaku.indexOf(xValue.charAt(i),0) == -1){
			alert("不正な文字が使用されています");
			//ロックされていない場合のみセットフォーカス
			if(xObj.disabled == false){
				xObj.focus();
			}
			return false;
		}
	}
	xObj.value = xValue;
	return true;
}

//-->
</script>
<%
End Sub
%>
