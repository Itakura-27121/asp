<!-- Rev 23.4.26 S_KamokuSelect_js.asp -->
<%
'************************************************************************
'*  モジュール名　: S_KamokuSelect_js.asp
'*  機能概要　　　: 科目セレクト共通Javascript処理
'*  備考　　　　　: id="idSKigyoSelector"と連動
'*  更新履歴　　　: Rev 11.11.16 新規作成 by 神田
'*          　　　: Rev 11.11.25 企業セレクトmultipleに対応 by 田坂
'*                : Rev 23.4.26  V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 吉村
'************************************************************************
%>

<%
Sub csIncludeSKamokuSelectHeader()
'************************************************************************
'*  関数名　　: Sub csIncludeSKamokuSelectHeader()
'*  機能概要　: 科目セレクトボックス用のHTMLヘッダ内イクルード文を作成
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.11.16 新規作成 by 神田
'*          　: Rev 11.11.25 企業セレクトmultipleに対応 by 田坂
'*            : Rev 23.4.26  V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 吉村
'************************************************************************
%>
<script type="text/javascript">
<!--

var agSKamokuSelect_Mode          = "0";	// モード(0:M_企業仕入先から取得)
var agSKamokuSelect_LogonShiireCd = "";		// ﾛｸﾞｵﾝ仕入先CD
var agSKamokuSelect_LogonEigyoCd  = "";		// ﾛｸﾞｵﾝ営業所CD
var agSKamokuSelect_InitValue     = "0";	// 初期選択値(企業CD[8] + 科目CD[4])
var agSKamokuSelect_FlagNoSelect  = "1";	// 選択無し表示ﾌﾗｸﾞ(0:表示しない 1:表示する)
var agSKamokuSelect_FormId        = "";		// 所属フォーム名

var agSKamokuSelect_SKamokuMode   = "0";	// 科目モード(0:全科目取得 1:集計科目以外)
var agSKamokuSelect_CoupledFlag   = false;	// 連動フラグ
var agSKamokuSelect_InitFlag      = true;	// 初期表示フラグ
var agSKamokuSelect_DisabledFlag  = false;	// 不活性フラグ
var agSKamokuSelect_LoadFlag      = false;	// ロード中フラグ
var agSKamokuSelect_ExistsEigyosho = false;	// 連動元営業所セレクト有無


$(function(){

	// 指定値を取得
	if ($("#idSKamokuSelector").size() != 0) {
		if ($("#idSelect_Common_Mode").size()         != 0) {agSKamokuSelect_Mode          = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonShiireCd").size()!= 0) {agSKamokuSelect_LogonShiireCd = $("#idSelect_Common_LogonShiireCd").val();}
		if ($("#idSelect_Common_LogonEigyoCd").size() != 0) {agSKamokuSelect_LogonEigyoCd  = $("#idSelect_Common_LogonEigyoCd").val();}
		if ($("#idSelect_Common_FormId").size()       != 0) {agSKamokuSelect_FormId        = $("#idSelect_Common_FormId").val();}
		if ($("#idSelect_SKamoku_InitValue").size()   != 0) {agSKamokuSelect_InitValue     = $("#idSelect_SKamoku_InitValue").val();}
		if ($("#idSelect_SKamoku_FlagNoSelect").size()!= 0) {agSKamokuSelect_FlagNoSelect  = $("#idSelect_SKamoku_FlagNoSelect").val();}
		if ($("#idSelect_SKamoku_Mode").size()        != 0) {agSKamokuSelect_SKamokuMode   = $("#idSelect_SKamoku_Mode").val();}
    }
    
    //連動元営業所セレクト有無
    agSKamokuSelect_ExistsEigyosho = cfIsSingleSelectBox("idEigyoshoSelector");
    
    // 親セレクトボックスとの連動を設定
    if (cfIsSelectBox("idSKigyoSelector") == true) {
		// 企業選択が存在する場合 ⇒ 企業選択に連動
		agSKamokuSelect_CoupledFlag = true;
		$("#idSKigyoSelector").change(function(){
		    cfLoadSKamokuSelect();
		})
	} else {
        if (agSKamokuSelect_ExistsEigyosho) {
            //営業所連動あり
            // 営業所セレクト変更時、読込処理
            $("#idEigyoshoSelector").change(function(){
                cfLoadSKamokuSelect();
            });
        } else {
            //連動無し
    		// 親セレクトが存在しない場合 ⇒ 最初のみ再読込み
    		cfLoadSKamokuSelect();
        }
	}

	// 所属フォームリセット時処理
	if (agSKamokuSelect_FormId != "") {
		if (agSKamokuSelect_CoupledFlag == true) {
			$("#" + agSKamokuSelect_FormId).bind("reset", function() {
				agSKamokuSelect_InitFlag = true
			})
		} else {
			$("#" + agSKamokuSelect_FormId).bind("reset", function() {
				agSKamokuSelect_InitFlag = true
                if (!agSKamokuSelect_ExistsEigyosho) {
    				cfLoadSKamokuSelect();
                }
			})
		}
	}
    
})

// 科目セレクトの再読込み
function cfLoadSKamokuSelect() {
	
	// セレクトボックスではない場合は処理を抜ける
	if (cfIsSelectBox("idSKamokuSelector") == false) { return; }
	
	// ロード中の場合処理を抜ける
	if (agSKamokuSelect_LoadFlag == true) { return; }
	agSKamokuSelect_LoadFlag = true;
	
	// 科目セレクト無効化
	agSKamokuSelect_DisabledFlag = $("#idSKamokuSelector").attr("disabled");
	$("#idSKamokuSelector").attr("disabled", "disabled");

    // 選択営業所CD取得
    var xEigyoshoCode = agSKamokuSelect_LogonEigyoCd;
    if (agSKigyoSelect_ExistsEigyosho) {
        xEigyoshoCode = $("#idEigyoshoSelector").val();
    }

	// 選択企業CD取得
	var xSelKigyoCd = "0";
	if ($("#idSKigyoSelector").size() != 0) {
	    xSelKigyoCd = $("#idSKigyoSelector").val();
        if ((cfIsMultchSelectBox("idSKigyoSelector") == true) && (xSelKigyoCd != null)) {
            if (xSelKigyoCd.length != 1) {
                //複数企業選択時、選択無しとみなす
	            xSelKigyoCd = 0;
	        }
	    }
	}

	// 初期値取得
	var xInitVal = "";
	if (agSKamokuSelect_InitFlag == true) { xInitVal = agSKamokuSelect_InitValue; }
	
	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idSKamokuSelector").load
		(  "../../common_t/selectbox/s_kamoku/S_KamokuSelect_ajax.asp"
		 , {  hidMode          : agSKamokuSelect_Mode
		    , hidLogonShiireCd : agSKamokuSelect_LogonShiireCd
		    , hidLogonEigyoCd  : xEigyoshoCode
		    , hidSelKigyoCd    : String(xSelKigyoCd)
		    , hidInitSelected  : xInitVal
		    , hidFlagNoSelect  : agSKamokuSelect_FlagNoSelect
		    , hidSKamokuMode   : agSKamokuSelect_SKamokuMode
           }
         , function(text, status) {cfLoadSKamokuSelect_CallBack(text, status);}
        );
}
// 科目セレクトの再読込み(コールバック)
function cfLoadSKamokuSelect_CallBack(text, status) {
	if (status == "success") {
		// 科目セレクト無効化解除(ロード前に有効だった場合のみ)
		if (!agSKamokuSelect_DisabledFlag) {
			$("#idSKamokuSelector").removeAttr("disabled");
		}
		// 科目セレクト変更イベント
		$("#idSKamokuSelector").trigger("change");
		// 初期表示フラグを下ろす
		agSKamokuSelect_InitFlag = false;
	}
	agSKamokuSelect_LoadFlag = false;
}

//-->
</script>
<%
End Sub
%>
