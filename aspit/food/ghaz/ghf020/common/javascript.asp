<%
'************************************************************************
'*  ファイル名　  : javascript.asp
'*  機能概要　　　: 共通javascript関数
'*  備考　　　　　:
'*  更新履歴　　　: 2011/03/25 Ver 001 版数を001とする by 鈴木
'*				  : Rev 11.11.9 ﾏﾙﾁ端末対応 by 神田
'*				  : Rev 14.9.22 発注量制限対応 by 鈴木
'************************************************************************
%>


<%
Sub asJavascriptAskEnd_Common()
'************************************************************************
'*  関数名		: Sub asJavascriptAskEnd_Common() 
'*  版数		: 001
'*  機能概要	: 終了確認のJavascript(共通)
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: 2011/03/24 Ver 001 新規作成 by 鈴木
'************************************************************************
	Dim xTitle
	If CStr(Request("hidDispPhase")) = "2" Then
		xTitle = "食材別発注入力"
	Else
		xTitle = "発注入力"
	End If
%>
<script Language="JavaScript">
<!--
//プログラム終了確認
function afAskEnd()
{
	<% csAskEnd xTitle %>
	return true;
}
-->
</script>
<%
End Sub
%>

<%
Sub asJavascriptMeisai_Webkit()
'************************************************************************
'*  関数名		: Sub asJavascriptMeisai_Webkit() 
'*  版数		: 001
'*  機能概要	: 明細画面のJavascript(Webkit向け)
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: 2011/03/24 Ver 001 新規作成 by 鈴木
'************************************************************************
%>
<script Language="JavaScript">
<!--

// 開いている食材詳細インデックス
var openedIndex = ""

// 食材詳細の表示切替処理
function afFoodDetailToggle(index) {
	// 既に開いている食材詳細を閉じる
    if ((openedIndex != "") && (openedIndex != index)) {
         afFoodDetailToggle(openedIndex);
    }
    // 指定インデックスの食材詳細の表示切替
    if (document.getElementById("divFoodDetail_" + index).style.display == "none") {
		//document.getElementById("fontDispSwitch_" + index).style.-webkit-transform = "rotate(0deg)";
		$("#fontDispSwitch_" + index).css("-webkit-transform", "rotate(0deg)");
		document.getElementById("divFoodDetail_" + index).style.display = "block";
		openedIndex = index;
    } else {
		//document.getElementById("fontDispSwitch_" + index).style.-webkit-transform = "rotate(-90deg)";
		$("#fontDispSwitch_" + index).css("-webkit-transform", "rotate(-90deg)");
		document.getElementById("divFoodDetail_" + index).style.display = "none";
		openedIndex = "";
    }
    /*
    if ($("#divFoodDetail_" + index).css("display") == "none") {
        $("#fontDispSwitch_" + index).css("-webkit-transform", "rotate(0deg)");
        $("#divFoodDetail_" + index).css("display", "block"); 
        openedIndex = index;
    } else {
        $("#fontDispSwitch_" + index).css("-webkit-transform", "rotate(-90deg)");
        $("#divFoodDetail_" + index).css("display", "none"); 
        openedIndex = "";
    }
    */
}

$(function(){
    
    // 加減算ボタン押下時処理
    $(".btnAmountAdd, .btnAmountMinus").click(function(){
        var oldAmount
        var newAmount
        if ($(this).val() == "＋") {
            // 加算処理
            oldAmount = $("#" + $(this).attr("id").replace("Add", "")).val();
            if (oldAmount == "") {
                newAmount = 1;
            } else {
                newAmount = parseFloat(oldAmount) + 1;
            }
            $("#" + $(this).attr("id").replace("Add", "")).val(newAmount);
            $("#" + $(this).attr("id").replace("Add", "")).change();
        } else {
            // 減算処理
            var oldAmount = $("#" + $(this).attr("id").replace("Minus", "")).val();
            if (oldAmount == "") {
                newAmount = "";
            } else {
                newAmount = parseFloat(oldAmount) - 1;
                if (newAmount < 0) {
                    newAmount = 0;
                }
            }
            $("#" + $(this).attr("id").replace("Minus", "")).val(newAmount);
            $("#" + $(this).attr("id").replace("Minus", "")).change();
        }
    });
    
})

// 画面遷移時の確認
function afConfirmChangePage()
{
	if(confirm("更新されていないデータは破棄されます。発注入力を続けますか？") == true) {
		return false;
	}
	return true;
}

//次(前)ページへ移動
function NextPage(xNum)
{
	// 入力チェック
	if (ChkKoushin() == true){
		// ページ遷移
		frmKoushin.hidPageHoukou.value = xNum;
		frmKoushin.action = frmKoushin.frmName.value;
		frmKoushin.hidPhase.value = 2;
		if (xNum == 1) {
			frmKoushin.hidSelPage.value = parseInt(frmKoushin.hidSelPage.value) + 1;
		} else {
			frmKoushin.hidSelPage.value = parseInt(frmKoushin.hidSelPage.value) - 1;
		}
		<%If cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then%>
			//Android Tabletの場合
			scrollTo(0,0);
		<%End If%>
		frmKoushin.submit();
	}
}

// 更新処理実行
function Update()
{
	// 入力チェック
	if (ChkKoushin() == true) {
		if (confirm("更新します。よろしいですか？") == true) {
			// ボタンを使用不可に
			BtnDisabledChange(true);
			frmKoushin.action = frmKoushin.frmName.value;
			frmKoushin.submit();
		}
	}
}

// 更新前チェック
function ChkKoushin()
{
	var result;
	var index;
	result = true;
	// ボタンを使用不可に
	BtnDisabledChange(true);
	// 全数量入力をチェック
	$(".txtAmount").each(function(){
		index = $(this).attr("id").slice(-3);
		// 発注数量チェック
		if (csIsNumeric2($(this).attr("id"), 7, 1) == false) {
			BtnDisabledChange(false);
			result = false;
			return false;
		}
		// 発注数量桁チェック
		if ($(this).val() < 0){
			alert("発注量はマイナス入力できません");
			$(this).focus();
			BtnDisabledChange(false);
			result = false;
			return false;
		}
		
		// 金額桁数チェック
		if (document.getElementById("hidKingaku" + index).value > 9999999) {
			alert("金額桁数が制限を超えています");
			$(this).focus();
			BtnDisabledChange(false);
			result = false;
			return false;
		}
		
		//発注量制限チェック（制限数が0よりも多いかつ、発注数入力が存在する場合のみ）
		if ((document.getElementById("hidSeigenCalc_Seigen" + index).value > 0) && ($(this).val() != '')) {
			var xSeigensu  = parseFloat(document.getElementById("hidSeigenCalc_Seigen" + index).value);
			var xHacchuryo = parseFloat($(this).val());
			if (document.getElementById("hidSeigenCalc_Sumisu" + index).value == '') {
				xSumisu = 0;
			} else {
				xSumisu = parseFloat(document.getElementById("hidSeigenCalc_Sumisu" + index).value);
			}
			if (xSeigensu < (xHacchuryo + xSumisu)) {
				alert("発注制限数をオーバーしています");
				$(this).focus();
				BtnDisabledChange(false);
				result = false;
				return false;
			}
		}
		
	});
	
	return result;
}

// ボタンの使用可/不可変更
function BtnDisabledChange(xBoolean)
{
	$(".btnPageChange").attr("disabled", xBoolean);
}

// 金額計算
function asKingakuKeisan(xZumiRyo, xIrisu, xTanka, xHacchuRyo)
{
	var xValue = xHacchuRyo.value;
	var xFugou;
	var xDotChk = 0;
	
	if(xHacchuRyo == ""){xHacchuRyo="0";}
	// 半角全角スペースを削除
	while(xHacchuRyo.search("[ 　]")!=-1){
		xHacchuRyo=xHacchuRyo.replace(" ", "").replace("　", "");
	}
	// 先頭に符号があるなら一時退避させる
	if (xHacchuRyo.charAt(0)=="+"||xHacchuRyo.charAt(0)=="-"){
		xFugou = xHacchuRyo.charAt(0);
		xHacchuRyo = xHacchuRyo.slice(1,99);
	}
	// 先頭が"."なら0を先頭に加える
	if (xHacchuRyo.charAt(0)=="."){
		xHacchuRyo = "0" + xHacchuRyo;
	}
	
	for (i=0; i<xHacchuRyo.length; i++){
		if ("0123456789.".indexOf(xHacchuRyo.charAt(i),0) < 0){
			return ("0");
		}
		if (xHacchuRyo.charAt(i)=="."){
			xDotChk = xDotChk + 1;
		}
		if (xDotChk==2){
			return ("0");
		}
	}
	if (xFugou=="-"){
		xHacchuRyo = xFugou + xHacchuRyo;
	}else{
		xHacchuRyo = xHacchuRyo;
	}
	
	if (xIrisu==""){
		return ("0");
	}
	if (xTanka==""){
		return ("0");
	}
	
	xFugou = csRoundNumber(xIrisu * xTanka * xHacchuRyo + xIrisu * xTanka * xZumiRyo, 1, 1);
	return (xFugou);
}

// 適用入力ポップアップウィンドウを開く
var subWin;
function asOpenTekiyouNyuryoku(xShokuCd){
var apstrURL;

	apstrURL="../ghf270/update.asp?hidSakuseiDate=<%=agstrWkTime%>&hidSyokuzaiCd=" + xShokuCd + "&hidTable=WH_発注入力更新"
	asWindowClose();
//	subWin = window.open(apstrURL,'winTekiyoMongon','Width=850,Height=400,toolbar=no,menubar=no,scrollbar=no,status=no,location=no,resizable=yes');
	subWin = window.open(apstrURL,'winTekiyoMongon','');
}
function asWindowClose()
{
	if (subWin != null){
		if (subWin.closed == false){
			subWin.close();
		}
	}
}

-->
</script>
<%
End Sub
%>

