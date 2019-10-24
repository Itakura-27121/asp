<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	If (apintFcMode = G_CON_FC_MODE_SEE)  Then
		'企業セレクトを使用
		Call csIncludeKigyoSelectHeader_Param("idKigyoSelector", apblnConst_DebugMode)
	End If	
	'業態セレクトボックスを利用
	Call csIncludeGyotaiSelectHeader_Param("idGyotaiSelector", apblnConst_DebugMode)	
	'店舗セレクトボックスを利用
	Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnConst_DebugMode)
	'店舗検索レイヤーを利用
	Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)	
	'業態検索レイヤーを利用
	Call csIncludeGyotaiSearchHeader_Param(False, apblnConst_DebugMode)	
	
%>

<script type="text/javascript">
<!--


<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼'%>

var apKensakuParameter;
var apUpdateDateFrom;
var apUpdateDateTo;
var apInitializeflg_tenpo = true;
var apInitializeflg_gyotai = true;

$(function(){
	apKensakuParameter = cfCreateParameterObj("frmConfig");

	<%'DateObj取得 '%>
	apUpdateDateFrom = cfCreateDateObj("dateTargetDateFrom", "対象日","","","",250,100);
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$("img.img_button").live("click", function(){
		
		<%'全画像ボタンをdisabled化 '%>
		$(".img_button").prop("disabled", true);
		
		<%'name属性からどの画像ボタンが押下されたかを判断 '%>
		var xName = $(this).attr("name");
		switch (xName) {
			case "imgReset":	<%' 『入力リセット』（ボタン） '%>
				if (confirm(MSG_COMF016)) {
				    asInitialize();
                }
				break;
			case "imgUpdateDateFrom_Calender":	<%' 『対象日』（カレンダー） '%>
				apUpdateDateFrom.showCalendar();
				break;
		    case "imgTenpoAll":	<%' 『全選択（店舗）』（ボタン） '%>
                $("#idTenpoSelector option").prop("selected", true);
		        break;
		    case "imgTenpoAllCancel":	<%' 『全選択解除（店舗）』（ボタン） '%>
                $("#idTenpoSelector option").prop("selected", false);
		        break;
		    case "imgGyotaiAll":	<%' 『全選択（業態）』（ボタン） '%>
                $("#idGyotaiSelector option").prop("selected", true);
		        break;
		    case "imgGyotaiAllCancel":	<%' 『全選択解除（業態）』（ボタン） '%>
                $("#idGyotaiSelector option").prop("selected", false);
		        break;			
		}
		
		<%'全画像ボタンのDisabled解除 '%>
		$(".img_button").prop("disabled", false);
		
	});

    // 単位変更時処理
    $("*[name=rdoTani]").click(function(){
        asDispControl();
    })

    // 対象データ変更時処理
    $("*[name=rdoTaishoData]").click(function(){
        asDispControl();
    })

    // ファイル出力形式変更時処理
    $("*[name=rdoFileType]").click(function(){
        asDispControl();
    })

    // 店舗情報変更時処理
    $("*[name=rdoTenpoInfo]").click(function(){
        asDispControl();
    })

    // 店舗情報出力方式変更時処理
    $("*[name=rdoTenpoInfoFormat]").click(function(){
        asDispControl();
    })

	<%'カレンダーの設定 '%>
    $("#dateTargetDateFrom_Y, #dateTargetDateFrom_M, #dateTargetDateFrom_D").live("change", function(){
		apUpdateDateFrom.setWeekName();
	});

    $("#idKigyoSelector").live("change", function(){
        apInitializeflg_tenpo = true;
        asOutputTypeDispControl();
    });
    $("#idTenpoSelector").live("change", function(){
        if (apInitializeflg_tenpo) {
            <%' 店舗セレクトの初期値が設定されていないときは店舗セレクトの選択を未選択状態にする '%>
            if( $("#idTenpoSelector_InitValue").val() == "" ){
                $("#idTenpoSelector option").prop("selected", false);
            }
            apInitializeflg_tenpo = false;
        }
    });
    $("#idGyotaiSelector").live("change", function(){
        if (apInitializeflg_gyotai) {
            <%' 業態セレクトの初期値が設定されていないときは業態セレクトの選択を未選択状態にする '%>
            if( $("#idGyotaiSelector_InitValue").val() == "" ){
                $("#idGyotaiSelector option").prop("selected", false);
            }
            apInitializeflg_gyotai = false;
        }
    });

	<%'表示初期化処理 '%>
	asInitialize();
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲'%>

<%'
'************************************************************************
'*  JS関数名    : asDispControl
'*  機能概要    : 検索条件部分 表示制御処理
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 藤本
'************************************************************************
%>
function asDispControl(){
    asDispControl_TenpoSelect();
    asDispControl_FileType();
    asDispControl_KoteichoHeaderOutput();
    asDispControl_Tenpo_Gyotai_Info();
    asDispControl_Tenpo_Gyotai_InfoOutputKoumoku();
    asDispControl_Tenpo_Gyotai_InfoOutputHoushiki();
    asDispControl_ChofukuMenuOutput();
    asDispControl_SortJun();
    asDispControl_TaishoDate();
}

<%'
'************************************************************************
'*  JS関数名    : asDispControl_TenpoSelect
'*  機能概要    : 検索条件部分 表示制御処理(店舗セレクト)
'*  引数        : なし
'*  備考        : (表示/非表示制御)
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 藤本
'************************************************************************
%>
function asDispControl_TenpoSelect(){
    if ($("input[name=rdoTani]:checked").val()=="<%= P_CON_TANI_TENPO%>") {
        $("[name=idTenpoArea]").show();
    }else{
        $("[name=idTenpoArea]").hide();   
    }
}

<%'
'************************************************************************
'*  JS関数名    : asDispControl_FileType
'*  機能概要    : 検索条件部分 表示制御処理(ファイル出力形式)
'*  引数        : なし
'*  備考        : (活性/非活性制御)+(非活性時「CSV」強制選択)
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 藤本
'************************************************************************
%>
function asDispControl_FileType(){
    <%' 活性条件：単位:"店舗ﾒﾆｭｰ"  かつ  対象データが"ﾒﾆｭｰ"  のとき '%>
    if ($("input[name=rdoTani]:checked").val()=="<%= P_CON_TANI_TENPO%>"
                && $("input[name=rdoTaishoData]:checked").val()=="<%= P_CON_TAISHO_MENU%>") {
        $("#rdoFileType_CSV").prop("disabled",false);
        $("#rdoFileType_Koteicho").prop("disabled",false);
    }else{
        $("input[name=rdoFileType]").val(["<%=P_CON_FILETYPE_CSV %>"]);
        $("#rdoFileType_CSV").prop("disabled",true);
        $("#rdoFileType_Koteicho").prop("disabled",true);    
    }
}

<%'
'************************************************************************
'*  JS関数名    : asDispControl_KoteichoHeaderOutput
'*  機能概要    : 検索条件部分 表示制御処理(固定長ﾍｯﾀﾞｰ出力)
'*  引数        : なし
'*  備考        : (活性/非活性制御)
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 藤本
'************************************************************************
%>
function asDispControl_KoteichoHeaderOutput(){
    <%' 活性条件：ファイル出力形式:"固定長"  のとき '%>
    if ($("input[name=rdoFileType]:checked").val()=="<%= P_CON_FILETYPE_CSV%>") {
        $("#rdoHeader_Ari").prop("disabled",true);
        $("#rdoHeader_Nashi").prop("disabled",true);
    }else{
        $("#rdoHeader_Ari").prop("disabled",false);
        $("#rdoHeader_Nashi").prop("disabled",false);
    }
}


<%'
'************************************************************************
'*  JS関数名    : asDispControl_Tenpo_Gyotai_Info
'*  機能概要    : 検索条件部分 表示制御処理(店舗情報)
'*  引数        : なし
'*  備考        : (ﾗﾍﾞﾙ文字切り替え)+(活性/非活性制御)
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 藤本
'************************************************************************
%>
function asDispControl_Tenpo_Gyotai_Info(){
    <%' ＜ﾗﾍﾞﾙ文字切り替え '%>
    if ($("input[name=rdoTani]:checked").val()=="<%= P_CON_TANI_TENPO%>") {
        $("#lblTenpoInfo").text("店舗情報");
    }else{
        $("#lblTenpoInfo").text("業態情報");
    }

    <%' 活性条件：ファイル出力形式:"CSV"  のとき '%>
    if ($("input[name=rdoFileType]:checked").val()=="<%= P_CON_FILETYPE_CSV%>") {
        $("#rdoTenpoInfo_Ari").prop("disabled",false);
        $("#rdoTenpoInfo_Nashi").prop("disabled",false);
    }else{
        $("#rdoTenpoInfo_Ari").prop("disabled",true);
        $("#rdoTenpoInfo_Nashi").prop("disabled",true);
    }
}


<%'
'************************************************************************
'*  JS関数名    : asDispControl_Tenpo_Gyotai_InfoOutputKoumoku
'*  機能概要    : 検索条件部分 表示制御処理(店舗/業態情報出力項目)
'*  引数        : なし
'*  備考        : (ﾗﾍﾞﾙ文字切り替え)+(活性/非活性制御)
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 藤本
'************************************************************************
%>
function asDispControl_Tenpo_Gyotai_InfoOutputKoumoku() {
    <%' ＜ﾗﾍﾞﾙ文字切り替え '%>
    if ($("input[name=rdoTani]:checked").val()=="<%= P_CON_TANI_TENPO%>") {
        $("#lblTenpoInfoItem").text("店舗情報出力項目");
        $("#lblTenpoInfoItem_Cd").text("店舗ｺｰﾄﾞ");
        $("#lblTenpoInfoItem_Nm").text("店舗名");
        $("#lblTenpoInfoItem_CdNm").text("店舗ｺｰﾄﾞ/店舗名");
    }else{
        $("#lblTenpoInfoItem").text("業態情報出力項目");
        $("#lblTenpoInfoItem_Cd").text("業態ｺｰﾄﾞ");
        $("#lblTenpoInfoItem_Nm").text("業態名");
        $("#lblTenpoInfoItem_CdNm").text("業態ｺｰﾄﾞ/業態名");
    }

    <%' 活性条件：ファイル出力形式:"CSV"  かつ  店舗情報:"出力あり"  のとき '%>
    if ($("input[name=rdoTenpoInfo]:checked").val()=="<%= P_CON_TENPO_INFO_ARI%>" 
        && $("input[name=rdoFileType]:checked").val()=="<%= P_CON_FILETYPE_CSV%>") {
        $("#rdoTenpoInfoItem_Cd").prop("disabled",false);
        $("#rdoTenpoInfoItem_Nm").prop("disabled",false);
        $("#rdoTenpoInfoItem_CdNm").prop("disabled",false);
    }else{
        $("#rdoTenpoInfoItem_Cd").prop("disabled",true);
        $("#rdoTenpoInfoItem_Nm").prop("disabled",true);
        $("#rdoTenpoInfoItem_CdNm").prop("disabled",true);
    }
}

<%'
'************************************************************************
'*  JS関数名    : asDispControl_Tenpo_Gyotai_InfoOutputHoushiki
'*  機能概要    : 検索条件部分 表示制御処理(店舗/業態情報出力方式)
'*  引数        : なし
'*  備考        : (ﾗﾍﾞﾙ文字切り替え)+(活性/非活性制御)
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 藤本
'************************************************************************
%>
function asDispControl_Tenpo_Gyotai_InfoOutputHoushiki() {
    <%' ＜ﾗﾍﾞﾙ文字切り替え '%>
    if ($("input[name=rdoTani]:checked").val()=="<%= P_CON_TANI_TENPO%>") {
        $("#lblTenpoInfoFormat").text("店舗情報出力方式");
    }else{
        $("#lblTenpoInfoFormat").text("業態情報出力方式");
    }

    <%' 活性条件：ファイル出力形式:"CSV"  かつ  店舗情報:"出力あり"  のとき '%>
    if ($("input[name=rdoTenpoInfo]:checked").val()=="<%= P_CON_TENPO_INFO_ARI%>" 
        && $("input[name=rdoFileType]:checked").val()=="<%= P_CON_FILETYPE_CSV%>") {
        $("#rdoTenpoInfoFormat_H").prop("disabled",false);
        $("#rdoTenpoInfoFormat_I").prop("disabled",false);
    }else{
        $("#rdoTenpoInfoFormat_H").prop("disabled",true);
        $("#rdoTenpoInfoFormat_I").prop("disabled",true);
    }
}

<%'
'************************************************************************
'*  JS関数名    : asDispControl_ChofukuMenuOutput
'*  機能概要    : 検索条件部分 表示制御処理(重複ﾒﾆｭｰ情報出力)
'*  引数        : なし
'*  備考        : (活性/非活性制御)+(特定条件時「全て」強制選択)
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 藤本
'************************************************************************
%>
function asDispControl_ChofukuMenuOutput(){
    <%' 活性条件：ファイル出力形式:"CSV"  かつ  店舗情報:"出力なし"  のとき '%>
    if ($("input[name=rdoTenpoInfo]:checked").val()=="<%= P_CON_TENPO_INFO_NASHI%>" 
        && $("input[name=rdoFileType]:checked").val()=="<%= P_CON_FILETYPE_CSV%>") {
        $("#rdoMenuInfo_All").prop("disabled",false);
        $("#rdoMenuInfo_Merge").prop("disabled",false);
    }else{
        $("#rdoMenuInfo_All").prop("disabled",true);
        $("#rdoMenuInfo_Merge").prop("disabled",true);
    }
    
    <%' 「全て」強制選択条件：ファイル出力形式:"固定"  のとき '%>
    if ($("input[name=rdoFileType]:checked").val()=="<%= P_CON_FILETYPE_KOTEI%>") {
        $("input[name=rdoMenuInfo]").val(["<%=P_CON_MENU_INFO_ALL %>"]);
    }
}


<%'
'************************************************************************
'*  JS関数名    : asDispControl_SortJun
'*  機能概要    : 検索条件部分 表示制御処理(ソート順)
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 藤本
'************************************************************************
%>
function asDispControl_SortJun(){
    asDispControl_SortJun_TenpoCode();
    asDispControl_SortJun_MenuBumonCode();
    asDispControl_SortJun_MenuCode();
}

<%'
'************************************************************************
'*  JS関数名    : asDispControl_SortJun_TenpoCode
'*  機能概要    : 検索条件部分 表示制御処理(ソート順:店舗ｺｰﾄﾞ)
'*  引数        : なし
'*  備考        : (ﾗﾍﾞﾙ文字切り替え)+(活性/非活性制御)
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 藤本
'************************************************************************
%>
function asDispControl_SortJun_TenpoCode(){
    <%' ﾗﾍﾞﾙ文字切り替え '%>
        if ($("input[name=rdoTani]:checked").val()=="<%= P_CON_TANI_TENPO%>") {
        $("#lblTenpoCd").text("店舗ｺｰﾄﾞ：");
    }else{
        $("#lblTenpoCd").text("業態ｺｰﾄﾞ：");
    }
    
    <%' 活性条件：ファイル出力形式:"CSV"  かつ  (  店舗情報:"出力なし"  または  店舗情報出力方式:"項目追加出力" )  のとき '%>
    if ($("input[name=rdoFileType]:checked").val()=="<%= P_CON_FILETYPE_CSV%>" 
        && ( $("input[name=rdoTenpoInfo]:checked").val()=="<%= P_CON_TENPO_INFO_NASHI%>" || $("input[name=rdoTenpoInfoFormat]:checked").val()=="<%= P_CON_TENPO_FORMAT_ITEM%>" )  ) {
        $("#txtTenpoCd").prop("disabled",false);
    }else{
        $("#txtTenpoCd").prop("disabled",true);
    }
}

<%'
'************************************************************************
'*  JS関数名    : asDispControl_SortJun_MenuBumonCode
'*  機能概要    : 検索条件部分 表示制御処理(ソート順:ﾒﾆｭｰ部門ｺｰﾄﾞ)
'*  引数        : なし
'*  備考        : (活性/非活性制御)
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 藤本
'************************************************************************
%>
function asDispControl_SortJun_MenuBumonCode(){
    <%' 活性条件：ファイル出力形式:"CSV"  のとき '%>
    if ($("input[name=rdoFileType]:checked").val()=="<%= P_CON_FILETYPE_CSV%>") {
        $("#txtMenuBumonCd").prop("disabled",false);
    }else{
        $("#txtMenuBumonCd").prop("disabled",true);
    }
        }

<%'
'************************************************************************
'*  JS関数名    : asDispControl_SortJun_MenuCode
'*  機能概要    : 検索条件部分 表示制御処理(ソート順:ﾒﾆｭｰｺｰﾄﾞ)
'*  引数        : なし
'*  備考        : (活性/非活性制御)
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 藤本
'************************************************************************
%>
function asDispControl_SortJun_MenuCode(){
    <%' 活性条件：ファイル出力形式:"CSV"  かつ 対象データが"ﾒﾆｭｰ"  のとき '%>
    if ($("input[name=rdoFileType]:checked").val()=="<%= P_CON_FILETYPE_CSV%>" 
        && $("input[name=rdoTaishoData]:checked").val()=="<%= P_CON_TAISHO_MENU%>") {
        $("#txtMenuCd").prop("disabled",false);
    }else{
        $("#txtMenuCd").prop("disabled",true); 
    }
}

<%'
'************************************************************************
'*  JS関数名    : asDispControl_TaishoDate
'*  機能概要    : 検索条件部分 表示制御処理(対象日)
'*  引数        : なし
'*  備考        : (活性/非活性制御)
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 藤本
'************************************************************************
%>
function asDispControl_TaishoDate(){
    <%' 活性条件： 対象データが"ﾒﾆｭｰ"  のとき '%>
    if ($("input[name=rdoTaishoData]:checked").val()=="<%= P_CON_TAISHO_MENU%>") {
        $("#dateTargetDateFrom_Y").prop("disabled",false);
        $("#dateTargetDateFrom_M").prop("disabled",false);
        $("#dateTargetDateFrom_D").prop("disabled",false);
        asCalenderImageDisabled(false);
    }else{
        $("#dateTargetDateFrom_Y").prop("disabled",true);
        $("#dateTargetDateFrom_M").prop("disabled",true);
        $("#dateTargetDateFrom_D").prop("disabled",true);
        asCalenderImageDisabled(true);
    }
}


<%'
'************************************************************************
'*  JS関数名    : asCalenderImageDisabled
'*  機能概要    : カレンダーImage活性/非活性制御処理
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 藤本
'************************************************************************
%>
function asCalenderImageDisabled(DisabledFlg){
    if( DisabledFlg == false ){
        $("#imgUpdateDateFrom_Calender").attr("src","<%= G_CON_IMG_CALENDER%>");
        $("#imgUpdateDateFrom_Calender").attr("class","point imgCalender img_button");
        $("#imgUpdateDateFrom_Calender").attr("alt","カレンダー");
        $("#imgUpdateDateFrom_Calender").attr("title","カレンダーを表示します");
    }else{
        $("#imgUpdateDateFrom_Calender").attr("src","<%= G_CON_IMG_CALENDER_DIS%>");
        $("#imgUpdateDateFrom_Calender").attr("class","imgCalender");
        $("#imgUpdateDateFrom_Calender").attr("alt","");
        $("#imgUpdateDateFrom_Calender").attr("title","");
    }
}



<%'
'************************************************************************
'*  JS関数名    : asOutputTypeDispControl
'*  機能概要    : 出力形式についての表示制御
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 藤本
'************************************************************************
%>
function asOutputTypeDispControl() {

    <%' カンマ区切りの値から現在の企業CDを検索し、フラグを設定する %>
    var xFlgDisp = 0;
    var xArrOutputTypeDispKigyo = $("#hidOutputTypeDispKigyoList").val().split(',');
    for (var xIdx = 0; xIdx < xArrOutputTypeDispKigyo.length; xIdx++){
        if( xArrOutputTypeDispKigyo[xIdx] == $("#idKigyoSelector").val() ){
            xFlgDisp = 1;
        }
    }

    <%' ﾌﾗｸﾞによる表示制御。また、表示を消す際は、出力形式をCSVに戻す %>
    if(xFlgDisp == 1){
        $("#idOutputTypeTd").show();
    }else{
        $("#idOutputTypeTd").hide();
        $("input[name=rdoFileType]").val(['<%= P_CON_FILETYPE_CSV%>']);
    }
    $("#hidOutputType").val(xFlgDisp);
}
    

<%'
'************************************************************************
'*  JS関数名    : asInitialize
'*  機能概要    : 表示初期化処理
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'************************************************************************
%>
function asInitialize() {

    apInitializeflg_tenpo = true;
    apInitializeflg_gyotai = true;

    frmConfig.reset();

    <%'クッキー値の適用 '%>
    $("input[name=rdoTani]").val([csLoadCookie("rdoTani", <% cwStr(P_CON_TANI_TENPO) %>)])

    <%'表示制御 '%>
	apUpdateDateFrom.setWeekName();
    asDispControl();

    <%'コマンドボタンの表示制御 '%>
    <% If apintDefault_ErrCd = 0 Then %>
		$("img[name=imgCmdJoken]").show();
        $("img[name=imgCmdUpload]").show();
        $("img[name=imgCmdDownload]").show();
    <% End If %>
	<%'コマンド部の横幅調整 '%>
	csSetCommandWidth();

	<%' 出力形式の表示制御 %>
    asOutputTypeDispControl();
}


<%'
'************************************************************************
'*  JS関数名    : asOpenPopupUploadLayer
'*  機能概要    : アップロードレイヤ表示(ajax)
'*  引数        : vstrShoriId     : 処理ID
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'************************************************************************
%>
function asOpenPopupUploadLayer() {
    var xTaniNm
    var xTaishoNm
	//出力項目選択レイヤを開く

	<%' レイヤ非表示化 '%>
	$("#idUploadHistoryLayer").hide();

    //検索条件を元にアップロードレイヤのタイトルを設定
	if ($("input[name=rdoTani]:checked").val()=="<%= P_CON_TANI_GYOTAI%>") {
        xTaniNm = "業態"
	}else {
        xTaniNm = "店舗"
	}
	if ($("input[name=rdoTaishoData]:checked").val()=="<%= P_CON_TAISHO_MENU%>") {
	    xTaishoNm = "メニュー"
	}else {
	    xTaishoNm = "メニュー部門"
	}
	$("#lblUploadLayerTitle").html(xTaniNm + xTaishoNm + "アップロードファイル指定");

	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()
    <%' パラメータ取得 '%>

    var xDataMap = apKensakuParameter.getDataMap();

	<%' 明細Divをクリア '%>
    csAspitLoad({
        selector   : "#idUploadHistoryLayerMeisai"
        ,name       : "asOpenPopupUploadLayer"
        ,url        : "../tmf990/upload_layer_ajax.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            afShowLayer("idUploadHistoryLayer");
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            afShowMessage("<%= MSG_ERR001%>");
            <%If apblnConst_DebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(text);
            $("#divMeisai").show();
            <%End If%>
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            if (window.console) {
                window.console.log(text);
            }
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
});

}


// -->
</script>
<%
End Sub
%>
