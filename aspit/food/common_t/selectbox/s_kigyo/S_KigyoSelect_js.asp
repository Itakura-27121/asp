<!-- Rev 23.4.26 S_KigyoSelect_js.asp -->
<%
'************************************************************************
'*  モジュール名　: S_KigyoSelect_js.asp
'*  機能概要　　　: （仕入先ユーザ用）企業セレクト共通Javascript処理
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.11.16 新規作成 by 神田
'*                : Rev 23.4.26  V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 吉村
'*                : Rev 23.12.19 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 廣瀬
'************************************************************************
%>

<%
Sub csIncludeSKigyoSelectHeader()
'************************************************************************
'*  関数名　　: Sub csIncludeSKigyoSelectHeader()
'*  機能概要　: （仕入先ユーザ用）企業セレクトボックス用のHTMLヘッダ内インクルード文を作成
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.11.16 新規作成 by 神田
'*            : Rev 23.4.26  V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 吉村
'*            : Rev 23.12.19 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 廣瀬
'************************************************************************
%>
<script type="text/javascript">
<!--

var agSKigyoSelect_Mode          = "0";		// モード(0:M_企業仕入先から取得)
var agSKigyoSelect_LogonShiireCd = "";		// ﾛｸﾞｵﾝ仕入先CD
var agSKigyoSelect_LogonEigyoCd  = "";		// ﾛｸﾞｵﾝ営業所CD
var agSKigyoSelect_LogonUserId   = "";		// ﾛｸﾞｵﾝﾕｰｻﾞID
var agSKigyoSelect_InitValue     = "0";		// 初期選択値(企業CD[8])
var agSKigyoSelect_FlagNoSelect  = "1";		// 選択無し表示ﾌﾗｸﾞ(0:表示しない 1:表示する)
var agSKigyoSelect_FormId        = "";		// 所属フォーム名

var agSKigyoSelect_InitFlag      = true;	// 初期表示フラグ
var agSKigyoSelect_DisabledFlag  = false;	// 不活性フラグ
var agSKigyoSelect_LoadFlag      = false;	// ロード中フラグ
var agSKigyoSelect_ExistsEigyosho = false;	// 連動元営業所セレクト有無

$(function(){

	// 指定値を取得
	if ($("#idSKigyoSelector").size() != 0) {
		if ($("#idSelect_Common_Mode").size()         != 0) {agSKigyoSelect_Mode          = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonShiireCd").size()!= 0) {agSKigyoSelect_LogonShiireCd = $("#idSelect_Common_LogonShiireCd").val();}
		if ($("#idSelect_Common_LogonEigyoCd").size() != 0) {agSKigyoSelect_LogonEigyoCd  = $("#idSelect_Common_LogonEigyoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()  != 0) {agSKigyoSelect_LogonUserId   = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSelect_Common_FormId").size()       != 0) {agSKigyoSelect_FormId        = $("#idSelect_Common_FormId").val();}
		if ($("#idSelect_SKigyo_InitValue").size()    != 0) {agSKigyoSelect_InitValue     = $("#idSelect_SKigyo_InitValue").val();}
		if ($("#idSelect_SKigyo_FlagNoSelect").size() != 0) {agSKigyoSelect_FlagNoSelect  = $("#idSelect_SKigyo_FlagNoSelect").val();}
    }
    
    //連動元営業所セレクト有無
    agSKigyoSelect_ExistsEigyosho = cfIsSingleSelectBox("idEigyoshoSelector");
    
    if (agSKigyoSelect_ExistsEigyosho) {
        //連動あり
        // 営業所セレクト変更時、読込処理
        $("#idEigyoshoSelector").change(function(){
            cfLoadSKigyoSelect();
        });
        // 所属フォームリセット時処理
        if (agSKigyoSelect_FormId != "") {
            $("#" + agSKigyoSelect_FormId).bind("reset", function() {
                agSKigyoSelect_InitFlag = true;
            });
        }
    } else {
        //連動無し
    	// 所属フォームリセット時処理
    	if (agSKigyoSelect_FormId != "") {
    		$("#" + agSKigyoSelect_FormId).bind("reset", function() {
    			cfLoadSKigyoSelect();
    		})
    	}

    	//読込処理
    	cfLoadSKigyoSelect();
    }
})

// 企業セレクトの再読込み
function cfLoadSKigyoSelect() {
	
	// セレクトボックスではない場合は処理を抜ける
	if (cfIsSelectBox("idSKigyoSelector") == false) { return; }
	
	// ロード中の場合処理を抜ける
	if (agSKigyoSelect_LoadFlag == true) { return; }
	agSKigyoSelect_LoadFlag = true;
	
	// 企業セレクト無効化
	agSKigyoSelect_DisabledFlag = $("#idSKigyoSelector").attr("disabled");
	$("#idSKigyoSelector").attr("disabled", "disabled");
	
    // 選択営業所CD取得
    var xEigyoshoCode = agSKigyoSelect_LogonEigyoCd;
    if (agSKigyoSelect_ExistsEigyosho) {
        xEigyoshoCode = $("#idEigyoshoSelector").val();
    }
	
	// 初期値取得
	var xInitVal = "";
	if (agSKigyoSelect_InitFlag == true) { xInitVal = agSKigyoSelect_InitValue; }
	
	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idSKigyoSelector").load
		(  "../../common_t/selectbox/s_kigyo/S_KigyoSelect_ajax.asp"
		 , {  hidMode          : agSKigyoSelect_Mode
		    , hidLogonShiireCd : agSKigyoSelect_LogonShiireCd
		    , hidLogonEigyoCd  : xEigyoshoCode
		    , hidInitSelected  : xInitVal
		    , hidFlagNoSelect  : agSKigyoSelect_FlagNoSelect
			, hidLogonUserId   : agSKigyoSelect_LogonUserId
           }
         , function(text, status) {cfLoadSKigyoSelect_CallBack(text, status);}
        );
}
// 企業セレクトの再読込み(コールバック)
function cfLoadSKigyoSelect_CallBack(text, status) {
	if (status == "success") {
		// 企業セレクト無効化解除(ロード前に有効だった場合のみ)
		if (!agSKigyoSelect_DisabledFlag) {
			$("#idSKigyoSelector").removeAttr("disabled");
		}
		// 企業セレクト変更イベント
		$("#idSKigyoSelector").trigger("change");
		// 初期表示フラグを下ろす
		agSKigyoSelect_InitFlag = false;
	}
	agSKigyoSelect_LoadFlag = false;
}

//-->
</script>
<%
End Sub
%>
