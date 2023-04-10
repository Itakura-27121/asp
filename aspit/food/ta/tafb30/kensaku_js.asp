<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'*              : Rev 19.1.9  No.18_057  Be BLOOM様開発案件(s-900) by 松尾み
'*              : Rev 23.3.9  V2A9-419 iOS16・Android12対応(s-1161)ランクAB_No.28  by 川上
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku()
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'*              : Rev 19.1.9  No.18_057  Be BLOOM様開発案件(s-900) by 松尾み
'************************************************************************
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------
    If apblnTenpoSelectDispFlg Then
        '店舗セレクト・検索レイヤを使用
        Call csIncludeTenpo_tafb30_SelectHeader_Param("intTenpo", apblnConst_DebugMode)
        Call csIncludeTenpo_tafb30_SearchHeader_Param(True, apblnConst_DebugMode)
    End If
%>

<script type="text/javascript">
<!--

<%
'******
'*----- モジュールグローバル変数の宣言
'******
%>
var apKensakuParameter;
var apMeisaiParameter;
var apInsertParameter;
var apUriageDate;
var apYomikomiFlg

<%
'******
'*----- 画面ロード時の初期処理
'******
%>
$(function(){
    <%
    '---------------------------------------------------'
    ' パラメータ用変数初期化処理                        '
    ' （使い方はjs_common.jsを参照）                    '
    '---------------------------------------------------'
    %>
    <%'ParameterObj取得'%>
    apKensakuParameter = cfCreateParameterObj("frmKensaku");
    apMeisaiParameter = cfCreateParameterObj();
    <%'DateObj取得'%>
    apUriageDate = cfCreateDateObj("dateUriageDate", "売上日", null, "<% = P_CON_MIN_YEAR%>", "<% = P_CON_MAX_YEAR%>");

    apYomikomiFlg = true
    <%
    '---------------------------------------------------'
    ' 画像ボタン押下イベントに処理をバインド            '
    '---------------------------------------------------'
    %>
    $("img.img_button").live("click", function(){

        <%'全画像ボタンをdisabled化 '%>
        $("img.img_button").prop("disabled", true);

        <%'name属性からどの画像ボタンが押下されたかを判断 '%>
        var xName = $(this).attr("name");
        switch (xName) {

        //---------------------------------------------------
        //　コマンドボタン
        //---------------------------------------------------

        case "imgCmdSearch":    <%'『検索実行』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);

            <%'入力検索条件を検証する '%>
            if (!afValidateInput()) {
                break;
            }

            <%'検索実行 '%>
            asMeisaiSearch();
            break;

         case "imgCmdMenuUriage":  <%'『メニュー別売上』（コマンド） '%>
            <%'遷移確認%>
            if (!confirm("<%=P_CON_MSG_MOVE%>")) {
                break;
            }
            
            $("#frmDispTransition").attr("action","../../ta/taf130/default.asp");
            $("#idLinkTAFB40").html("");
            <%'メニュー別売上へ遷移 '%>
            frmDispTransition.submit();
            break;

         case "imgCmdTimeUriage":  <%'『時間別売上』（コマンド） '%>
            <%'遷移確認%>
            if (!confirm("<%=P_CON_MSG_MOVE%>")) {
                break;
            }
            
            $("#frmDispTransition").attr("action","../../ta/taf120/default.asp");
            $("#idLinkTAFB40").html("");
            <%'時間別売上へ遷移 '%>
            frmDispTransition.submit();
            break;

        case "imgCmdUpdate":    <%'『更新』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);

            <%'入力値を検証する '%>
            var xLabel = $("#strPortalCommentText_Honbu").text();
            var xText = $("#strPortalComment_Honbu").val();
            xText = xText.replace(/\r?\n/g, '');
            if(xText != xLabel){
                alert("本部からのコメントが未更新です");
                break;
            }

            if (!afValidateInput_MeisaiUpdate()) {
                //カンマ再フォーマット
                var xlngRecordCnt = $("#intUriageMeisaiCnt").val();
                var xObj;
                for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
                    xObj = "#lngUriageMeisaiSuryoText_" + xIdx
                    asFormatNumber(xObj);
                }
                break;
            }

            if (!confirm(MSG_COMF003)) {
                //カンマ再フォーマット
                var xlngRecordCnt = $("#intUriageMeisaiCnt").val();
                var xObj;
                for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
                    xObj = "#lngUriageMeisaiSuryoText_" + xIdx
                    asFormatNumber(xObj);
                }
                break;
            }

            <%'明細更新実行 '%>
            asUpdate_Meisai();
            break;
 
        case "imgCmdReturn":      <%'『戻る』（コマンド） '%>
            $("#frmDispTransition").attr("action","../../ta/tafb4<%=RIGHT(SESSION("PROCID"),1)%>/default.asp");
            <%'営業日報照会へ遷移 '%>
            frmDispTransition.submit();
            break;

        //---------------------------------------------------
        //　検索条件部ボタン
        //---------------------------------------------------
        case "imgBtnSearchLayer":    <%' 『検索条件開閉ボタン』（ボタン） '%>
            asChangeKensakuDisplay();
            break;
        case "imgRangeDateFrom_Calender":    <%' 『売上日』（カレンダー） '%>
            apUriageDate.showCalendar();
            break;
        case "imgReset":    <%' 『入力リセット』（ボタン） '%>
            if (confirm(MSG_COMF016)) {
                asInitialize(true);
            }
            break;

        //---------------------------------------------------
        //　売上情報部ボタン
        //---------------------------------------------------
       case "btnMiniMaxmize":	<%'最大・最小開閉ボタン '%>
            var xbtnId = $(this).attr("id");
            var xArea = $(this).attr("value");
            asOpenCloseWindow(xbtnId, xArea,0);
            break;

        case "btnNewestJisekiHanei":   <%'   『最新実績反映』（売上明細） '%>

            <%'反映実行'%>
            asNewestJisekiHanei();
            break;

        case "btnMasterHanei":         <%'   『マスタ内容に反映』（売上明細） '%>

            <%'反映実行'%>
            asMasterHanei();
            break;

        case "btnMoveTo":      <%'『遷移』 '%>
            $("#frmDispTransition").attr("action", $(this).attr("value"));
            <%'取得場所へ遷移 '%>
            frmDispTransition.submit();
            break;

        case "btnPortalComment_Honbu": <%'   『コメント更新』（ポータル本部コメント） '%>
            <%'入力値を検証する '%>
            if (!afValidateInput_Comment("strPortalComment_Honbu", 600)) {
                break;
            }
            
            <%'コメント更新実行 '%>
            asPortalCommentUpdate(0);
            break;

        case "btnPortalComment_Tenpo": <%'   『コメント更新』（ポータル店舗コメント） '%>
            <%'入力値を検証する '%>
            if (!afValidateInput_Comment("strPortalComment_Tenpo", 200)) {
                break;
            }
            
            <%'コメント更新実行 '%>
            asPortalCommentUpdate(1);
            break;
       case "btnChange_PortalHonbuComment": <%'『コメント編集』（ポータル本部コメント） '%>
            <%' ポータルコメントメッセージ部を非表示 '%>
            $("#idCommonMessageBlock_PortalComment").hide();

            $("#btnChange_PortalHonbuComment").hide();
            $("#strPortalCommentText_Honbu").hide();
            $("#strPortalComment_Honbu").show();
            $("#btnPortalComment_Honbu").show();
            break;

        case "btnChange_PortalTenpoComment": <%' 『コメント編集』（ポータル店舗コメント） '%>
            <%' ポータルコメントメッセージ部を非表示 '%>
            $("#idCommonMessageBlock_PortalComment").hide();

            $("#btnChange_PortalTenpoComment").hide();
            $("#strPortalCommentText_Tenpo").hide();
            $("#strPortalComment_Tenpo").show();
            $("#btnPortalComment_Tenpo").show();
            break;

        //---------------------------------------------------
        //　コメント情報部ボタン
        //---------------------------------------------------
       case "btnMiniMaxmize_Black":	<%'最大・最小開閉ボタン '%>
            var xbtnId = $(this).attr("id");
            var xArea = $(this).attr("value");
            asOpenCloseWindow(xbtnId, xArea,1);
            break;

        case "imgCmdKaitoshaShitei":    <%'『回答者編集』 '%>
            
            <%'レイヤ表示 '%>
            asOpenPopupKaitoushaShiteiLayer( $("#" + $(this).attr("id")).position().top);
            break;
        
        case "btnMyCommentInput":    <%'『コメント入力』 '%>
            var xIdx
            xIdx = $(this).attr("value");
            
            $("#strCommnetInfo_CommentLayeyText").val($("#spanCommentInput_" + xIdx).val());
            $("#hidCommentInsertUpdateFlg").val("1");  <%'更新%>
            
            <%'チェック判断%>
            if ($("#hidCommentInfo_KaitoMode_" + xIdx).val()  == "0") {
                $("#intCommentInputKaitKakuninKbn_" + $("#hidKaitoshaYouKaitoNum").val()).prop("checked", true);
            }else if($("#hidCommentInfo_KakuninMode_" + xIdx).val()  == "0"){
                $("#intCommentInputKaitKakuninKbn_" + $("#hidKaitoshaYouKakuninNum").val()).prop("checked", true);
            }else{
                $("#intCommentInputKaitKakuninKbn_" + $("#hidKaitoshaKakuninHuyoNum").val()).prop("checked", true);
            }

            <%'レイヤ表示 '%>
            asOpenPopupCommentInfo_CommentInputLayer(xIdx, $("#btnMyCommentInput_" +  xIdx).position().top);
            
            break;
        
        case "btnCommentInput":    <%'『コメント入力』 '%>
            var xIdx
            xIdx = $(this).attr("value");
            
            $("#strCommnetInfo_CommentLayeyText").val("");
            $("#hidCommentInsertUpdateFlg").val("0");  <%'登録%>
            
            <%'レイヤ表示 '%>
            asOpenPopupCommentInfo_CommentInputLayer(xIdx, $("#btnCommentInput_" +  xIdx).position().top);
            break;

         case "btnChangeKakunin":	<%'『確認』 '%>
            var xIdx = $(this).attr("value");
            asSetKakunin(xIdx);
            break;

        case "btnWindow_KaitosyaComment":	<%'  『回答者ｺﾒﾝﾄ：最大・最小開閉ボタン』表示 '%>
            xKaitosya = $(this).attr("value");
            asOpenCloseWindow_KaitoComment(xKaitosya);
            break;
        
        case "imgGazosetsumei":    <%'『画面説明』 '%>

            <%'レイヤ表示 '%>
            asShowLayer_Scroll_None("divCommentInfo_DispSetsumeiLayer", $("#imgGazosetsumei").position().top, 100);
            break;

        //---------------------------------------------------
        //　コメント入力レイヤボタン
        //---------------------------------------------------

        case "imgCommentInfo_CommentInsert":    <%'『登録』ボタン '%>
            <%'入力値を検証する '%>
            if (!afValidateInput_Comment("strCommnetInfo_CommentLayeyText", 200)) {
                break;
            }
            if (!confirm(MSG_COMF003)) {
                break;
            }

            <%'登録実行 '%>
            asKaitoComment_Insert();
            break;

        //---------------------------------------------------
        //　売上コメントレイヤボタン
        //---------------------------------------------------
        case "imgUriageComment_Insert":    <%'『登録』ボタン '%>
            <%'入力値を検証する '%>
            if (!afValidateInput_Comment("strUriageComment_LayeyText", 1000)) {
                break;
            }
            if (!confirm(MSG_COMF003)) {
                break;
            }

            <%'売上コメント登録実行 '%>
            asUriageCommentUpdate();
            break;
         //---------------------------------------------------
        //　回答者指定レイヤボタン
        //---------------------------------------------------
        case "imgKaitoushaShitei_Insert":    <%'『登録』ボタン '%>

            <%'回答者チェック%>
            if (!afValidateInput_KaitoShitei()) {
                break;
            }
            
            if (!confirm(MSG_COMF003)) {
                break;
            }

            <%'登録実行 '%>
            asKaitoushaShitei_Insert(1);
            break;

        case "imgSelectAll":          <%'『全選択』ボタン '%>
            $("#divKaitoshaShitei_Scroll input.intKaitoKakuninKbn").attr("disabled", false);
            $("#divKaitoshaShitei_Scroll input.intKaitoshaFlg").attr("checked",true);
            break;

        case "imgSelectAll_Cancel":   <%'『全選択解除』ボタン '%>
            $("#divKaitoshaShitei_Scroll input.intKaitoKakuninKbn").attr("disabled", true);
            $("#divKaitoshaShitei_Scroll input.intKaitoshaFlg").attr("checked",false);
            break;

        case "imgAllAnswer":          <%'『要回答一括設定』ボタン '%>
            $("#divKaitoshaShitei_Scroll input.intKaitoKakuninKbn_<%= P_CON_KENGENMEISAI_KAITO_KAKUNIN_YOUKAITO%>").attr("checked",true);
            break;

        case "imgAllConfirm":         <%'『要確認一括設定』ボタン '%>
            $("#divKaitoshaShitei_Scroll input.intKaitoKakuninKbn_<%= P_CON_KENGENMEISAI_KAITO_KAKUNIN_YOUKAKUNIN%>").attr("checked",true);
            break;

        case "imgAllConfirm_None":     <%'『確認不要一括設定』ボタン '%>
            $("#divKaitoshaShitei_Scroll input.intKaitoKakuninKbn_<%= P_CON_KENGENMEISAI_KAITO_KAKUNIN_KAKUNINHUYO%>").attr("checked",true);
            break;

        case "imgReset_KaitoushaShiteiLayer":<%'『クリア』ボタン '%>
            if (!confirm("<%= P_CON_MSG_CLEAR%>")) {
                break;
            }
            
            frmKaitoushaShiteiLayer.reset();
            
            <%'回答/確認設定の活性・非活性判断%>
            for(var xIdx = 0; xIdx < $("#hidKaitoshaCount").val() ; xIdx++) {
                afChangeAnswererCheck(xIdx);
            }
            break;
        }

        <%'全画像ボタンのDisabled解除 '%>
        $("img.img_button").prop("disabled", false);

    });
 
    <%
    '---------------------------------------------------'
    ' リンク押下イベントに処理をバインド            '
    '---------------------------------------------------'
    %>
    $("span.forLinkText").live("click", function(){
        <%'id属性からどのリンクが押下されたかを判断 '%>
        var xid = $(this).attr("id");
        switch (xid) {
        case "idLinkCommentInfo":	<%'『コメント情報部へ』%>
            var jTop = $("#CommnetInfoBlock").position().top - 80;
           $(window).scrollTop(jTop);
            break;
        case "idLinkUriageInfo":	<%'『売上情報部へ』%>
            var jTop = $("#UriageInfoBlock").position().top - 80;
           $(window).scrollTop(jTop);
            break;
        case "idLinkTAF110":	<%'『売上日報入力画面起動』%>
            $("#frmDispTransition_UriageNipo input[name=hidStartMode]").val("2");
            $("#frmDispTransition_UriageNipo input[name=selTenpo]").val($("#hidintTenpoIndex").val());
            $("#frmDispTransition_UriageNipo input[name=Taisyo_Year]").val($("#hiddateUriageDate").val().slice(0,4));
            $("#frmDispTransition_UriageNipo input[name=Taisyo_Month]").val($("#hiddateUriageDate").val().slice(5,7));
            $("#frmDispTransition_UriageNipo input[name=Taisyo_Day]").val($("#hiddateUriageDate").val().slice(8,10));

            var xtargetfrmDispTransition
            var xOption = ""
            xOption = xOption + "width=1200px,height=800px";
            xOption = xOption + ",menubar=no,toolbar=no,location=no,status=no,resizable=yes,scrollbars=yes";
            xtargetfrmDispTransition = window.open("","xtargetfrmDispTransition",xOption);

            <%'売上日報入力画面をポップアップ表示 '%>
            frmDispTransition_UriageNipo.submit();
            break;
        }
    });

    <%'レイヤ閉じる前アラート'%>
 	<%' cfClosePopupに割り込み %>
 	var funcOriginal = cfClosePopup;
 	cfClosePopup = function() {
 	    if($("#divKaitoushaShiteiLayer").css("display")=="block" && $("#hidintCommentInfoInsertCnt").val() <= 0){
    		if (confirm("回答者をマスタ内容で登録してもよろしいですか？")) {
    		    cfConfirmClosePopup = function() {return false};
			    asKaitoushaShitei_Insert(0);
		    }
	    }
		funcOriginal();
	}
                
    <%'カレンダーの設定 '%>
    $("#dateUriageDate_Y, #dateUriageDate_M, #dateUriageDate_D, #intRangeDateDays").change(apUriageDate.setWeekName);

    <%'表示初期化処理 '%>
    asInitialize(false);
})

<%
'******
'*----- 検索画面のJavascript関数
'******
%>
<%'
'************************************************************************
'*  JS関数名    : asFormatNumber
'*  機能概要    : カンマ編集
'*  引数        : vObjct         : オブジェクト
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
function asFormatNumber(vObjct) {
    $vObjct = $(vObjct)
    
    //入力が無い場合、0をｾｯﾄ
    if ($vObjct.val() == ""){return;}
    
    //全角→半角へ
    cfConvertToHankaku_jQueryObj($vObjct)

    xSuryo = $vObjct.val()
   	var xSuryoText = cfNumericToCommaString($vObjct.val(), 0);
	if (xSuryoText == "NaN") {
		$vObjct.val(xSuryo)
	}else{
		$vObjct.val(xSuryoText)
	}
    return;
}

<%'
'************************************************************************
'*  JS関数名    : asOpenCloseWindow
'*  機能概要    : 各エリアの表示切替
'*  引数        : vbtnId         : ボタンId
'*              : vOpenCloseArea : 開閉部分Id
'*              : vBtnColor      : ボタンの色(0:ｵﾚﾝｼﾞ、1:黒)
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
function asOpenCloseWindow(vbtnId, vOpenCloseArea, vBtnColor) {
    var $xbtnid = $("#" + vbtnId)
    var $xOpenCloseArea = $("#" + vOpenCloseArea)
    
    if(vBtnColor == 1){
        asToggleOpenCloseArea_BtnBlack($xOpenCloseArea.css("display") == "none", $xbtnid, $xOpenCloseArea);
    }else{
        asToggleOpenCloseArea($xOpenCloseArea.css("display") == "none", $xbtnid, $xOpenCloseArea);
    }
}

<%'
'************************************************************************
'*  JS関数名    : asOpenCloseWindow_KaitoComment
'*  機能概要    : コメント情報部：回答者コメントの表示切替
'*  引数        : vKaitosya : 回答者企業CD + ﾕｰｻﾞID
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
function asOpenCloseWindow_KaitoComment(vKaitosya) {
    var $xbtnid = $("#btnWindow_KaitosyaComment_" + vKaitosya);
    var $xOpenCloseArea = $(".kaitocomment_" + vKaitosya);

    asToggleOpenCloseArea_BtnBlack($xOpenCloseArea.css("display") == "none", $xbtnid, $xOpenCloseArea);
}

<%'
'************************************************************************
'*  JS関数名    : asToggleOpenCloseArea
'*  機能概要    : 明細部各エリアの表示設定
'*  引数        : vFlg：true:表示する、false:非表示にする
'*              : $vbtnId : ボタンId
'*              : $vOpenCloseArea : 開閉部分
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
function asToggleOpenCloseArea(vFlg, $vbtnId, $vOpenCloseArea) {
    $vOpenCloseArea.toggle(vFlg);
    <%'画像を変更 '%>
    $vbtnId.attr("title",(vFlg ? "閉じる" : "開く"))
           .attr("alt",  (vFlg ? "閉じる" : "開く"))
           .attr("src",  (vFlg ? "<%= G_CON_IMG_BTN_MINIMIZE%>" : "<%= G_CON_IMG_BTN_MAXIMIZE%>"));
}

<%'
'************************************************************************
'*  JS関数名    : asToggleOpenCloseArea_BtnBlack
'*  機能概要    : 明細部各エリアの表示設定(ボタン：黒)
'*  引数        : vFlg：true:表示する、false:非表示にする
'*              : $vbtnId : ボタンId
'*              : $vOpenCloseArea : 開閉部分
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
function asToggleOpenCloseArea_BtnBlack(vFlg, $vbtnId, $vOpenCloseArea) {
    $vOpenCloseArea.toggle(vFlg);
    <%'画像を変更 '%>
    $vbtnId.attr("title",(vFlg ? "閉じる" : "開く"))
           .attr("alt",  (vFlg ? "閉じる" : "開く"))
           .attr("src",  (vFlg ? "<%= G_CON_IMG_BTN_MINIMIZE_BLACK%>" : "<%= G_CON_IMG_BTN_MAXIMIZE_BLACK%>"));
}

<%'
'************************************************************************
'*  JS関数名    : asInitialize
'*  機能概要    : 表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
function asInitialize(vResetFlg) {
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmKensaku.reset();
    }

    <%'曜日制御 '%>
    apUriageDate.setWeekName()
    
    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdSearch]").show();

        <%If apblnMoveTo_UriageMenu Then%>
            $("img[name=imgCmdMenuUriage]").show();
        <%End If%>
        
        <%If apblnMoveTo_UriageTime Then%>
            $("img[name=imgCmdTimeUriage]").show();
        <%End If%>

        <%'コマンド部の横幅調整 '%>
        csSetCommandWidth();
        
        <%'画面遷移時処理
        If apintMoveCount > "0" Or Left(Trim(apstrMoveFrom),5) = "tafb4" Then
           '検索条件を非表示%>
            asToggleDivKensaku(false);
           <%
           '営業日報照会から遷移時
            If Left(Trim(apstrMoveFrom),5) = "tafb4" Then%>
                $("img[name=imgCmdReturn]").show();
            <%End If%>
            
            <%'全画像ボタンをdisabled化 '%>
            $("img.img_button").prop("disabled", true);
            <%'メッセージDivを非表示'%>
            $("div.messageBlock").hide();
            
            $("#dateUriageDate_Y").val("<%= cfYear(apstrMoveFrom_UriageDate)%>");
            $("#dateUriageDate_M").val("<%= cfMonth(apstrMoveFrom_UriageDate)%>");
            $("#dateUriageDate_D").val("<%= cfDay(apstrMoveFrom_UriageDate)%>");
                        
            <%
            If (Not apblnIsTenpo Or apblnTenpoSelectDispFlg) And Not apblnHeitenTenpoFlg Then%>
                $("#intTenpo").change(function(){
                    if(apYomikomiFlg){
                        // 店舗の初期値設定
                        $("#intTenpo").val("<%= apintMoveFrom_TenpoIdx%>");
                        asMeisaiSearch();
                        apYomikomiFlg = false;
                    }
                })
            <%Else%>
                setTimeout(asMeisaiSearch, 200);
            <%
            End If
           
           '全画像ボタンのDisabled解除 '%>
            $("img.img_button").prop("disabled", false);
        <%
        ELSE%>
            asToggleDivKensaku(true);
        <%
        End If%>
    }
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput
'*  機能概要    : 入力検索条件を検証する(『検索実行』押下時)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
function afValidateInput(){
    <%'売上日：[管理者ログイン時]必須チェック'
    If apblnIsAspit Then%>
        if (!cfValidateIsBlank_ById("dateUriageDate_Y", "売上日")) {
	    	return false;
	    }
    <%
    End If

    '売上日：日付妥当性チェック'%>
    var $xUriageY = $("#dateUriageDate_Y");
    var $xUriageM = $("#dateUriageDate_M");
    var $xUriageD = $("#dateUriageDate_D");
    if ($xUriageY.val() != "" && $xUriageM.val() != "" && $xUriageD.val() != "") {
        if (!cfValidateIsDate_jQueryObj($xUriageY, $xUriageM, $xUriageD)) {
            return false;
        }
    }
    return true;
}


<%'
'************************************************************************
'*  JS関数名    : asChangeKensakuDisplay
'*  機能概要    : 検索条件入力部の表示切替
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
function asChangeKensakuDisplay() {
    asToggleDivKensaku($("#divKensaku").css("display") !== "block");
}
<%'
'************************************************************************
'*  JS関数名    : asToggleDivKensaku
'*  機能概要    : 検索条件入力部の表示設定
'*  引数        : vFlg：true:表示する、false:非表示にする
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
function asToggleDivKensaku(vFlg) {
    $("#divKensaku").toggle(vFlg);
    <%'画像を変更 '%>
    $("#imgBtnSearchLayer").attr("title",(vFlg ? "検索条件を閉じる" : "検索条件を開く"))
                           .attr("alt",  (vFlg ? "検索条件を閉じる" : "検索条件を開く"))
                           .attr("src",  (vFlg ? P_CON_IMG_BTN_CLOSE_SEARCH_LAYER : P_CON_IMG_BTN_OPEN_SEARCH_LAYER));
}

<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
function asMeisaiSearch() {
    <%'メッセージDivを非表示'%>
    $("div.messageBlock").hide();

    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    $("img[name=imgCmdKaitoshaShitei]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();
    <%'パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    asDebugShowMap(xDataMap, "asMeisaiSearch");
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    $("#divMeisai").load
        (  "../tafb30/kensakuLoad_meisai.asp"
          , xDataMap
          , function(text, status, sourceid) {asMeisaiSearch_CallBack(text, status, "");}
        );
}
function asMeisaiSearch_CallBack(text, status, sourceid) {
    <%' セッション切れチェック '%>
    if (!csSessionCheck_Ajax(text)) {return;}
    <%' 処理結果確認 '%>
    if (status === "success") {
        switch ($("#hidMeisaiSearchResult").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
        
            $("#divMeisai").show();
            $("#strCommentCheckDate").val($("#strWorkCreateDate").val());
            
            if ($("#hidDispPosition").val() == "2" && $("#hidblnNipoInputFlg").val() === "1"){
                //コメント情報部表示
                var jTop = $("#CommnetInfoBlock").position().top - 80;
                $(window).scrollTop(jTop);
                $("#hidDispPosition").val("");
            }
            
            if($("#intUriageMeisaiDispCnt").val() == $("#intUriageMeisaiCnt").val()){
               //売上明細非表示
               $("#tr_UriageInfo_UriageMeisai_Hedder").hide();
            }
            
            if($("#hidUriageInfoInputKengen").val()==1){
                $("img[name=imgCmdUpdate]").show();
                if($("#hidblnNipoInputFlg").val()=="1" && $("#hidintCommentKengenNumCnt").val() > 0){
                    $("img[name=imgCmdKaitoshaShitei]").show();
                }
            }

            <%'明細ParameterObjの初期化 '%>
            asConsoleLog("明細ParameterObjの初期化");
            asGetMeisaiParameter()
            asConsoleLog("明細ParameterObjの初期化完了");

            <%'ｺﾒﾝﾄ情報部件数セット%>
            $("#idlngNewCnt").text($("#hidCommentInfo_NewCnt").val());
            $("#idlngNotAnswerCnt").text($("#hidCommentInfo_NotAnswerCnt").val());
            $("#idlngKaitoumachiCnt").text($("#hidCommentInfo_KaitoumachiCnt").val());
            $("#idlngMikakuninCnt").text($("#hidCommentInfo_xMikakuninCnt").val());
            
            <%'ﾀﾌﾞﾚｯﾄのための横幅調整
            If Not cfEqDeviceType(G_CON_DEVICE_PC) Then%>
                if($("#idintJissekiKomoku_ColNum").val() > 3){
                    $("#divResult_MeisaiSearch").width($(window).width() + "px") ;
                }
            <%End If%>
            break;
        case <% cwStr(P_CON_RESULT_CODE_NO_DATA_URIAGE) %>:
            <%' 売上基本データ無し '%>
            asShowMessage("<% Response.Write Replace(MSG_INF006,"{0}","売上基本マスタ") %>");
            break;
        default:
            <%' エラー '%>
            asShowMessage("<% Response.Write MSG_ERR001 %>");
            break;
        }
    } else {
        <%' ajaxエラー '%>
        asShowMessage("<% Response.Write MSG_ERR001 %>");
        <%If apblnConst_DebugMode Then%>
        <%'エラー内容を明細部に表示 '%>
        $("#divMeisai").html(text);
        $("#divMeisai").show();
        <%End If%>
        <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
        asConsoleLog(text, "asMeisaiSearch");
        if (text && text.length > 1024) {
            asConsoleLog(text.substr(text.length - 1024), "asMeisaiSearch");
        }
    }
    <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
    asToggleDivKensaku(false);
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asChange_CommentInfoJotai
'*  機能概要    : 状態変更時処理（コメント情報部）(ajax)
'*  引数        :
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
function asChange_CommentInfoJotai() {
    <%' コマンドボタンを非表示 '%>
    $("img[name=imgCmdUpdate]").hide();
    $("img[name=imgCmdKaitoshaShitei]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();
    <%'パラメータ取得 '%>
    var xDataMap = apMeisaiParameter.getDataMap();
	xDataMap["dateUriageDate"] = xDataMap["hiddateUriageDate"];
	xDataMap["intTenpo"] = xDataMap["hidintTenpoIndex"];
	xDataMap["strSourceId"]  = "CHANGE_SHIBORIKOMI";
	xDataMap["intJotaiShiborikomi"]  = $("#selectJotaiShiborikomi").val();
	asDebugShowMap(xDataMap, "asChange_CommentInfoJotai");
	
	if($("#hidintCommentInfoInsertCnt").val()>0){
	     var $xLoadArea = $("#CommentInfoArea");
	     	var xstrSourceId = "CHANGE_SHIBORIKOMI"
	}else{
	     var $xLoadArea = $("#CommentInfoLoadBlock");
	     	var xstrSourceId = "COMMENT_ALLYOMIKOMI"
	}
	
    <%' 明細Divをクリア '%>
    $("#CommentInfoArea").html("");
    
    <%' Ajax実行 '%>
    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    $xLoadArea.load
        (  "../tafb30/kensakuLoad_meisai_commentinfo.asp"
          , xDataMap
          , function(text, status, sourceid) {asReloadCommentInfoArea_CallBack(text, status, xstrSourceId);}
        );
}

<%'
'************************************************************************
'*  JS関数名    : asSetKakunin
'*  機能概要    : 確認ボタン押下時処理（コメント情報部）(ajax)
'*  引数        : vIdx:コメント情報部Index
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
function asSetKakunin(vIdx) {
    <%' コマンドボタンを非表示 '%>
    $("img[name=imgCmdUpdate]").hide();
    $("img[name=imgCmdKaitoshaShitei]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apMeisaiParameter.getDataMap();
	xDataMap["intCommentInfo_Hoko"] = $("#hidCommentInfo_Hoko_"+vIdx).val();
	xDataMap["lngCommentInfo_NipoKigyoCD"] = $("#hidCommentInfo_NipoKigyoCD_"+vIdx).val();
	xDataMap["strCommentInfo_NipoUserId"] = $("#hidCommentInfo_NipoUserId_"+vIdx).val();
	xDataMap["lngCommentInfo_KaitoKigyoCD"] = $("#hidCommentInfo_KaitoKigyoCD_"+vIdx).val();
	xDataMap["strCommentInfo_KaitoUserId"] = $("#hidCommentInfo_KaitoUserId_"+vIdx).val();
	xDataMap["strCommentInfo_TourokuDate"] = $("#hidCommentInfo_TourokuDate_"+vIdx).val();
	xDataMap["dateUriageDate"] = xDataMap["hiddateUriageDate"];
	xDataMap["intTenpo"] = xDataMap["hidintTenpoIndex"];
	xDataMap["strSourceId"]  = "SET_KAKUNIN";
	var xstrSourceId = "SET_KAKUNIN"

	asDebugShowMap(xDataMap, "asSetKakunin");
    <%' 明細Divをクリア '%>
    $("#CommentInfoArea").html("");

    <%' Ajax実行 '%>
    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    $("#CommentInfoArea").load
        (  "../tafb30/kensakuLoad_meisai_commentinfo.asp"
          , xDataMap
          , function(text, status, sourceid) {asReloadCommentInfoArea_CallBack(text, status, xstrSourceId);}
        );
}

function asReloadCommentInfoArea_CallBack(text, status, sourceid) {
    <%' セッション切れチェック '%>
    if (!csSessionCheck_Ajax(text)) {return;}
    <%' 処理結果確認 '%>
    if (status === "success") {
        switch ($("#hidMeisaiSearchResult_CommentInfo").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            <%'ﾀﾌﾞﾚｯﾄ:回答者ﾚｲﾔ表示後、売上情報部を非表示にすることがあるため
            If Not cfEqDeviceType(G_CON_DEVICE_PC) Then%>
                $("#UriageInfoBlock").show();
                $("#CommentInfoLoadBlock").show();
            <%End If%>
            
            <%'明細Div・コマンドボタンを表示 '%>
            if(sourceid === "SET_KAKUNIN"){
            //確認
                $("#CommentInfoArea").show();
            }else if(sourceid === "CHANGE_SHIBORIKOMI"){
            //状態絞り込み（コメント情報部）
                $("#CommentInfoArea").show();
            }else if(sourceid === "COMMENT_ALLYOMIKOMI"){
            //状態絞り込み（コメント情報部）
                //登録されたコメント件数取得
                $("#CommentInfoLoadBlock").show();
                $("#hidintCommentInfoInsertCnt").val($("#hidKaitoshaSearchCnt").val());
            }
            $("#strCommentCheckDate").val($("#strCommentCreateDate").val());
            
            if($("#hidUriageInfoInputKengen").val()==1){
                $("img[name=imgCmdUpdate]").show();
                if($("#hidblnNipoInputFlg").val()=="1"){
                    $("img[name=imgCmdKaitoshaShitei]").show();
                }
            }

            <%'明細ParameterObjの初期化 '%>
            asConsoleLog("明細ParameterObjの初期化");
            asGetMeisaiParameter()
            asConsoleLog("明細ParameterObjの初期化完了");

            <%'ｺﾒﾝﾄ情報部件数セット%>
            $("#idlngNewCnt").text($("#hidCommentInfo_NewCnt").val());
            $("#idlngNotAnswerCnt").text($("#hidCommentInfo_NotAnswerCnt").val());
            $("#idlngKaitoumachiCnt").text($("#hidCommentInfo_KaitoumachiCnt").val());
            $("#idlngMikakuninCnt").text($("#hidCommentInfo_xMikakuninCnt").val());
            break;
        case <% cwStr(G_CON_RESULT_CODE_UPDATED_OTHER) %>:
            <%' 他ユーザチェック '%>
            alert("<% Response.Write P_CON_MSG_ERR052 %>");
            $("#strCommentCheckDate").val($("#strCommentCreateDate").val());
            
            <%'明細Div・コマンドボタンを表示 '%>
            if(sourceid === "SET_KAKUNIN"){
            //確認
                $("#CommentInfoArea").show();
            }
            
            if($("#hidUriageInfoInputKengen").val()==1){
                $("img[name=imgCmdUpdate]").show();
                if($("#hidblnNipoInputFlg").val()=="1"){
                    $("img[name=imgCmdKaitoshaShitei]").show();
                }
            }

            <%'明細ParameterObjの初期化 '%>
            asConsoleLog("明細ParameterObjの初期化");
            asGetMeisaiParameter();
            asConsoleLog("明細ParameterObjの初期化完了");

            <%'ｺﾒﾝﾄ情報部件数セット%>
            $("#idlngNewCnt").text($("#hidCommentInfo_NewCnt").val());
            $("#idlngNotAnswerCnt").text($("#hidCommentInfo_NotAnswerCnt").val());
            $("#idlngKaitoumachiCnt").text($("#hidCommentInfo_KaitoumachiCnt").val());
            $("#idlngMikakuninCnt").text($("#hidCommentInfo_xMikakuninCnt").val());
            
            break;
        default:
            <%' エラー '%>
            $("#divMeisai").html("");
            $("#divMeisai").hide();
            asShowMessage("<% Response.Write MSG_ERR001 %>");
            break;
        }
    } else {
        <%' ajaxエラー '%>
        asShowMessage("<% Response.Write MSG_ERR001 %>");
        <%If apblnConst_DebugMode Then%>
        <%'エラー内容を明細部に表示 '%>
        $("#divMeisai").html(text);
        $("#divMeisai").show();
        <%End If%>
        <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
        asConsoleLog(text, "asMeisaiSearch");
        if (text && text.length > 1024) {
            asConsoleLog(text.substr(text.length - 1024), "asMeisaiSearch");
        }
    }
    <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
    asToggleDivKensaku(false);
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asNewestJisekiHanei
'*  機能概要    : 最新実績内容に反映（売上情報部：売上明細・実績）(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
function asNewestJisekiHanei() {
    <%' コマンドボタンを非表示 '%>
    $("img[name=imgCmdUpdate]").hide();
    $("img[name=imgCmdKaitoshaShitei]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ追加%>
    asGetMeisaiParameter_UriageMeisai();
    <%'パラメータ取得 '%>
    var xDataMap = apMeisaiParameter.getDataMap();
	xDataMap["dateUriageDate"] = xDataMap["hiddateUriageDate"];
	xDataMap["intTenpo"] = xDataMap["hidintTenpoIndex"];
	xDataMap["strSourceId"]  = "CHANGE_NEWESTJISEKI";
	var xstrSourceId = "CHANGE_NEWESTJISEKI"

	asDebugShowMap(xDataMap, "asNewestJisekiHanei");
    <%' 明細Divをクリア '%>
    $("#divNewestJisekiHaneiArea").html("");
    <%' Ajax実行 '%>
    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    $("#divNewestJisekiHaneiArea").load
        (  "../tafb30/kensakuLoad_meisai_uriagemeisai_jiseki.asp"
          , xDataMap
          , function(text, status, sourceid) {asMasterHanei_CallBack(text, status, xstrSourceId);}
        );
}

<%'
'************************************************************************
'*  JS関数名    : asMasterHanei
'*  機能概要    : マスタ内容に反映（売上情報部：売上明細）(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
function asMasterHanei() {
    <%' コマンドボタンを非表示 '%>
    $("img[name=imgCmdUpdate]").hide();
    $("img[name=imgCmdKaitoshaShitei]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ追加%>
    asGetMeisaiParameter_UriageMeisai();
    <%'パラメータ取得 '%>
    var xDataMap = apMeisaiParameter.getDataMap();
	xDataMap["dateUriageDate"] = xDataMap["hiddateUriageDate"];
	xDataMap["intTenpo"] = xDataMap["hidintTenpoIndex"];
	xDataMap["strSourceId"]  = "CHANGE_MASTER";
	var xstrSourceId = "CHANGE_MASTER"

	asDebugShowMap(xDataMap, "asMasterHanei");
    <%' 明細Divをクリア '%>
    $("#divUriageInfo_UriageMeisaiArea").html("");
    <%' Ajax実行 '%>
    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    $("#divUriageInfo_UriageMeisaiArea").load
        (  "../tafb30/kensakuLoad_meisai_uriagemeisai.asp"
          , xDataMap
          , function(text, status, sourceid) {asMasterHanei_CallBack(text, status, xstrSourceId);}
        );
}

function asMasterHanei_CallBack(text, status, sourceid) {
    <%' セッション切れチェック '%>
    if (!csSessionCheck_Ajax(text)) {return;}
    <%' 処理結果確認 '%>
    if (status === "success") {
        switch ($("#hidMeisaiSearchResult").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            <%'明細Div・コマンドボタンを表示 '%>
            if (sourceid === "CHANGE_MASTER"){
            //マスタ内容に反映
                $("#divUriageInfo_UriageMeisaiArea").show();
            }else if(sourceid === "CHANGE_NEWESTJISEKI"){
            //最新実績反映
                $("#divNewestJisekiHaneiArea").show();
                if($("#intUriageMeisaiCnt").val() <= 0 && $("#intPressedMasterHaneiFlg").val() == "1"){
                    $("#idMessageBlock_UriageInfo_UriageMeisaiArea").html("<br><div class='forMessage'><% Response.Write P_CON_MSG_URIAGEMEISAI %></div><br>");
                }
            }

            <%'日報入力権限あり%>
            if($("#hidUriageInfoInputKengen").val()==1){
                $("img[name=imgCmdUpdate]").show();
                if($("#hidblnNipoInputFlg").val()=="1"&& $("#hidintCommentKengenNumCnt").val() > 0){
                    <%'既に日報が存在する%>
                    $("img[name=imgCmdKaitoshaShitei]").show();
                }
            }

            if($("#intUriageMeisaiDispCnt").val() == $("#intUriageMeisaiCnt").val()){
                //売上明細非表示
                $("#tr_UriageInfo_UriageMeisai_Hedder").hide();
            }
            
            <%'明細ParameterObjの初期化 '%>
            asConsoleLog("明細ParameterObjの初期化");
            asGetMeisaiParameter()
            asConsoleLog("明細ParameterObjの初期化完了");
            break;
        case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
            <%' データ無し '%>
            if (sourceid === "CHANGE_MASTER"){
            //マスタ内容に反映
                $("#idMessageBlock_UriageInfo_UriageMeisaiArea").html("<br><div class='forMessage'><% Response.Write P_CON_MSG_URIAGEMEISAI %></div><br>");
                $("#divUriageInfo_UriageMeisaiArea").show();
            }
            
            <%'日報入力権限あり%>
            if($("#hidUriageInfoInputKengen").val()==1){
                $("img[name=imgCmdUpdate]").show();
                if($("#hidblnNipoInputFlg").val()=="1"&& $("#hidintCommentKengenNumCnt").val() > 0){
                    <%'既に日報が存在する%>
                    $("img[name=imgCmdKaitoshaShitei]").show();
                }
            }
            
            <%'明細ParameterObjの初期化 '%>
            asConsoleLog("明細ParameterObjの初期化");
            asGetMeisaiParameter();
            asConsoleLog("明細ParameterObjの初期化完了");
            
            break;
        default:
            <%' エラー '%>
            $("#divMeisai").html("");
            $("#divMeisai").hide();
            asShowMessage("<% Response.Write MSG_ERR001 %>");
            break;
        }
    } else {
        <%' ajaxエラー '%>
        $("#divMeisai").html("");
        $("#divMeisai").hide();
        asShowMessage("<% Response.Write MSG_ERR001 %>");
        <%If apblnConst_DebugMode Then%>
        <%'エラー内容を明細部に表示 '%>
        if (sourceid === "CHANGE_MASTER"){
        //マスタ内容に反映
            $("#divUriageInfo_UriageMeisaiArea").html(text);
            $("#divUriageInfo_UriageMeisaiArea").show();
        }else if(sourceid === "CHANGE_NEWESTJISEKI"){
        //最新実績反映
            $("#divNewestJisekiHaneiArea").html(text);
            $("#divNewestJisekiHaneiArea").show();
        }

        <%End If%>
        <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
        asConsoleLog(text, "asMasterHanei");
        if (text && text.length > 1024) {
            asConsoleLog(text.substr(text.length - 1024), "asMasterHanei");
        }
    }
    <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
    asToggleDivKensaku(false);
    afAjaxWaitHide();
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput_MeisaiUpdate
'*  機能概要    : 入力検索条件を検証する[売上明細部]
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
function afValidateInput_MeisaiUpdate() {
    var xlngRecordCnt = $("#intUriageMeisaiCnt").val();
    var $xObj;
    for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
        <%'名称：禁則チェック、数値チェック(8,0) '%>
        $xObj = $("#lngUriageMeisaiSuryoText_" + xIdx);

        //カンマ削除
        cfValidateComma_jQueryObj($xObj);
        
        //数値チェック
        if (!cfValidateIsNumeric2_jQueryObj($xObj, 8, 0)) {
            return false;
        }
    }
    return true;
}

<%'
'************************************************************************
'*  JS関数名    : asUpdate_Meisai
'*  機能概要    : 明細更新処理（明細表示部）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
function asUpdate_Meisai() {
    <%'メッセージDivを非表示'%>
    $("div.messageBlock").hide();

    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    $("img[name=imgCmdKaitoshaShitei]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ追加%>
    apMeisaiParameter.addFormDefById("hidintUpdate_UriageComment_DayFlg");
    apMeisaiParameter.addFormDefById("hidintUpdate_UriageComment_WeekFlg");
    apMeisaiParameter.addFormDefById("hidintUpdate_UriageComment_MonthFlg");
    apMeisaiParameter.addFormDefById("hidintUpdate_UriageMeisaiFlg");
    asGetMeisaiParameter_UriageMeisai();

    <%' パラメータ取得 '%>
    var xDataMap = apMeisaiParameter.getDataMap();
    asDebugShowMap(xDataMap, "asUpdate_Meisai");

    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    $.ajax({
        url: "../tafb30/kensakuAjax_update.asp",
        data: xDataMap,
        success: function(text, textStatus) {
            asConsoleLog(text, "asUpdate_Meisai");
            try {
                var xResult = $.parseJSON(text);
                if (xResult.intResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                    <%'回答者指定レイヤ表示%>
                    asOpenPopupKaitoushaShiteiLayer("500")
                }
                <%'結果メッセージ表示'%>
                asShowMessage(xResult.strResultMessage);
                
                if (xResult.intResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                   <%' ajaxWait画像を表示 '%>
                    afAjaxWaitShow_Comment();
                }

            } catch (e) {
                asShowMessage("<% Response.Write MSG_ERR001 %>");
                <%If apblnConst_DebugMode Then%>
                <%'エラー内容を明細部に表示 '%>
                $("#divMeisai").html(text);
                <%End If%>
                asConsoleLog(e, "asUpdate_Meisai");
            }
        },
        error: function(xhr, textStatus, errorThrown) {
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write MSG_ERR001 %>");
            <%If apblnConst_DebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(xhr);
            <%End If%>
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            asConsoleLog(xhr);
            asConsoleLog(errorThrown);
        },
        complete: function(xhr, textStatus) {
            csSessionCheck_Ajax(xhr.responseText);
            <%' 検索条件入力部非表示化%>
            asToggleDivKensaku(false);
        }
    });
}


<%'
'************************************************************************
'*  JS関数名    : asPortalCommentUpdate
'*  機能概要    : ポータルコメント更新(ajax)
'*  引数        : vTaisho：0:本部、1:店舗
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'*              : Rev 19.1.9  No.18_057  Be BLOOM様開発案件(s-900) by 松尾み
'************************************************************************
%>
function asPortalCommentUpdate(vTaisho) {
    <%' ポータルコメントメッセージ部を非表示 '%>
    $("#idCommonMessageBlock_PortalComment").hide();

    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    apMeisaiParameter.addFormDefById("strPortalComment_Honbu");      //ポータルコメント(本部)
    apMeisaiParameter.addFormDefById("strPortalComment_Tenpo");      //ポータルコメント(店舗)

    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["intKigyoTenpoFlg"] = vTaisho;
    asDebugShowMap(xDataMap, "asPortalCommentUpdate");

    <%' Ajax実行 '%>
    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    $.ajax({
        url: "../tafb30/kensakuAjax_update_portalcomment.asp",
        data: xDataMap,
        success: function(text, textStatus) {
            asConsoleLog(text, "asPortalCommentUpdate");
            try {
                <%'結果メッセージ表示'%>
                var xResult = $.parseJSON(text);
                
                if (xResult.intResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                    asShowMessage_PortalComment(xResult.strResultMessage);
                    if(vTaisho == 0){
                        <%'本部%>
                        $("#strPortalCommentText_Honbu").val($("#strPortalComment_Honbu").val());
                         var $xDiv = $("#strPortalCommentText_Honbu")
                         $xDiv.empty();
                        $("#btnChange_PortalHonbuComment").show();

                        var xCommentDisp = xResult.strResultComment
                        for(var xIdx in xCommentDisp){
                             $xDiv.append($("<span>").text(xCommentDisp[xIdx]));

                             if(xIdx != xCommentDisp.length){
                                 $xDiv.append("<br>");
                             }
                        }
                        $xDiv.show();
                        $("#strPortalComment_Honbu").hide();
                        $("#btnPortalComment_Honbu").hide();
                    }else{
                        <%'店舗%>
                        var $xDiv = $("#strPortalCommentText_Tenpo")
                        $xDiv.empty();
                        $("#btnChange_PortalTenpoComment").show();

                        var xCommentDisp = xResult.strResultComment
                        for(var xIdx in xCommentDisp){
                             $xDiv.append($("<span>").text(xCommentDisp[xIdx]));

                             if(xIdx != xCommentDisp.length){
                                 $xDiv.append("<br>");
                             }
                        }
                        $xDiv.show();
                        $("#strPortalComment_Tenpo").hide();
                        $("#btnPortalComment_Tenpo").hide();
                    }
                }else{
                    $("#divMeisai").html("");
                    $("#divMeisai").hide();
                    asShowMessage(xResult.strResultMessage);
                }
            } catch (e) {
                asShowMessage_PortalComment("<% Response.Write MSG_ERR001 %>");
                <%If apblnConst_DebugMode Then%>
                <%'エラー内容を明細部に表示 '%>
                $("#divMeisai").html(text);
                <%End If%>
                asConsoleLog(e, "asUpdate_Meisai");
            }
        },
        error: function(xhr, textStatus, errorThrown) {
            <%' ajaxエラー '%>
            asShowMessage_PortalComment("<% Response.Write MSG_ERR001 %>");
            <%If apblnConst_DebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(xhr);
            <%End If%>
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            asConsoleLog(xhr);
            asConsoleLog(errorThrown);
        },
        complete: function(xhr, textStatus) {
            csSessionCheck_Ajax(xhr.responseText);
            <%'ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : asShowMessage_PortalComment
'*  機能概要    : ポータルコメント：指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
function asShowMessage_PortalComment(vMessage) {
    $("#spanJyokenMessage_PortalComment").html(vMessage);
    $("#idCommonMessageBlock_PortalComment").show();
    afAjaxWaitHide();
}


<%'
'************************************************************************
'*  JS関数名    : asGetMeisaiParameter
'*  機能概要    : 明細パラメータの初期化・取得
'*  引数        :
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
function asGetMeisaiParameter() {
    apMeisaiParameter.initialize();
    apMeisaiParameter.addFormDefById("strLogName");
    apMeisaiParameter.addFormDefById("strSourceId");
    apMeisaiParameter.addFormDefById("strWorkCreateDate");     //検索実行ボタン押下日時
    apMeisaiParameter.addFormDefById("idSelect_Common_Mode");
    apMeisaiParameter.addFormDefById("idSelect_Common_TenpoKubun");
    apMeisaiParameter.addFormDefById("idSelect_Common_KitenDay");
    apMeisaiParameter.addFormDefById("intGatsudoFlg");
    apMeisaiParameter.addFormDefById("intKessanDay");
    apMeisaiParameter.addFormDefById("hiddateUriageDate");
    apMeisaiParameter.addFormDefById("hidintTenpoCd");
    apMeisaiParameter.addFormDefById("hidintGyotaiCd");
    apMeisaiParameter.addFormDefById("hidlngKigyoCd");
    apMeisaiParameter.addFormDefById("hidUriageInfoInputKengen");    //売上情報部入力権限
    apMeisaiParameter.addFormDefById("hidCommentInfoInputKengen");   //コメント情報部売上入力権限
    apMeisaiParameter.addFormDefById("CommentInsertLayer_ColKbn");   //売上コメント列区分
    apMeisaiParameter.addFormDefById("CommentInsertLayer_RowKbn");   //売上コメント行区分
    apMeisaiParameter.addFormDefById("strUriageComment_LayeyText");  //売上コメント
    apMeisaiParameter.addFormDefById("hiddateStartDay_Week");        //週開始日
    apMeisaiParameter.addFormDefById("hiddateEndDay_Week");          //週終了日
    apMeisaiParameter.addFormDefById("hiddateStartDay_Month");       //月開始日
    apMeisaiParameter.addFormDefById("hiddateEndDay_Month");         //月終了日
    apMeisaiParameter.addFormDefById("hidstrLastUpdateDate");        //最終更新日時
    apMeisaiParameter.addFormDefById("hidintCommentInfoInsertCnt");  //コメント情報登録件数
    apMeisaiParameter.addFormDefById("hidblnNipoInputFlg");          //日報初期表示ﾌﾗｸﾞ
    apMeisaiParameter.addFormDefById("strCommentCheckDate");         //最新情報取得日時(他ユーザチェック用)
    apMeisaiParameter.addFormDefById("hidblnHeitenTenpoFlg");        //閉店店舗ﾌﾗｸﾞ
    
    //▼レイヤ用
    apMeisaiParameter.addFormDefById("hidKaitoshaKoumokuName");
    apMeisaiParameter.addFormDefById("hidKaitoshaYouKaitoNum");
    apMeisaiParameter.addFormDefById("hidKaitoshaYouKakuninNum");
    apMeisaiParameter.addFormDefById("hidKaitoshaKakuninHuyoNum");
    apMeisaiParameter.addFormDefById("hidKaitoshaYouKaitoName");
    apMeisaiParameter.addFormDefById("hidKaitoshaYouKakuninName");
    apMeisaiParameter.addFormDefById("hidKaitoshaKakuninHuyoName");

}

<%'
'************************************************************************
'*  JS関数名    : asGetMeisaiParameter_UriageMeisai
'*  機能概要    : 明細パラメータの追加(売上情報部：売上明細)
'*  引数        :
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
function asGetMeisaiParameter_UriageMeisai() {
    var xlngRecordCnt = $("#intUriageMeisaiCnt").val();
    if(xlngRecordCnt > 0 || $("#lnCategoryDataFlg").val()){
    <%'売上明細データあり OR マスタ内容反映ボタン表示%>
        apMeisaiParameter.addFormDefById("strUriageMeisaiDispCategoryName");
        apMeisaiParameter.addFormDefById("intUriageMeisaiCnt");
        apMeisaiParameter.addFormDefById("intPressedMasterHaneiFlg");
    }else if($("#intPressedMasterHaneiFlg").val() == "1"){
    <%'マスタ内容反映ボタン押下後%>
        apMeisaiParameter.addFormDefById("intPressedMasterHaneiFlg");
    }
    
    for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
        apMeisaiParameter.addFormDefById("intUriageMeisaiKoumokuId_" + xIdx);
        apMeisaiParameter.addFormDefById("intUriageMeisaiFreeSettingFlg_" + xIdx);
        apMeisaiParameter.addFormDefById("intUriageMeisaiMenuGroup_" + xIdx);
        apMeisaiParameter.addFormDefById("intUriageMeisaiMenuBumon_" + xIdx);
        apMeisaiParameter.addFormDefById("strUriageMeisaiMenuCd_" + xIdx);
        apMeisaiParameter.addFormDefById("strUriageMeisaiItemName_" + xIdx);
        apMeisaiParameter.addFormDefById("strUriageMeisaiTani_" + xIdx);
        apMeisaiParameter.addFormDefById("lngUriageMeisaiSuryoText_" + xIdx);
        apMeisaiParameter.addFormDefById("intUriageMeisaiHyojijun_" + xIdx);
    }
}


<%'
'************************************************************************
'*  JS関数名    : afShowDescription
'*  機能概要    : 項目説明レイヤ表示
'*  引数        : vKomokuName    : 項目名称
'*              : vKomokuSetumei : 項目説明
'*              : vSpanId        : ID名
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
function afShowDescription(vKomokuName,vKomokuSetumei, vSpanId) {
    
    $("#divKomokuSetumeiTitle").text(vKomokuName);
    $("#DescriptionHeader").text(vKomokuName + "について");
    $("#DescriptionField").html(vKomokuSetumei);
    
    <%'項目説明レイヤ表示%>
    asShowLayer_Scroll_None("divDescription", $("#" + vSpanId).position().top, $("#" + vSpanId).position().left);
}

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupUriageCommentInputLayer
'*  機能概要    : 売上コメント入力レイヤ表示
'*  引数        : vCommentCol:列区分(1:日、2:週、3:月)
'*              : vCommentRow:行区分
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
function asOpenPopupUriageCommentInputLayer(vCommentCol,vCommentRow) {
    <%'メッセージDivを非表示'%>
    $("div.messageBlock").hide();

    <%'コメント取得＆改行変換%>
    var xComment = $("#strUriageComment_" + vCommentCol + vCommentRow).val()
    
    $("#strUriageComment_LayeyText").val(xComment);      
    $("#CommentInsertLayer_ColName").text($("#UriageComment_ColName_" + vCommentCol).val());
    $("#CommentInsertLayer_RowName").text($("#UriageComment_RowName_" + vCommentRow).val());
    $("#CommentInsertLayer_ColKbn").val(vCommentCol);
    $("#CommentInsertLayer_RowKbn").val(vCommentRow);

    <%'レイヤコメント入力部表示'%>
    $("#divMain_UriageCommentLayer").show()
    <%'売上コメント表示%>
    asShowLayer_Scroll_None("divUriageCommentLayer", $("#btnChangeComment_" +vCommentCol+"_"+vCommentRow).position().top, $("#btnChangeComment_" +vCommentCol+"_"+vCommentRow).position().left);
}

/*
'************************************************************************
'*  JS関数名    : asShowLayer_Scroll_None
'*  機能概要    : レイヤーをクリックした場所の近くに表示する
'*  引数        : vLayerId      : レイヤーのID
'*              : vPosition_Top : クリックした場所(Top)
'*              : vPosition_Left: クリックした場所(Left)
'*  備考        : 
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
*/
function asShowLayer_Scroll_None(vLayerId, vPosition_Top,vPosition_Left) {
    var xTop
    var xLeft

   <%'ﾚｲﾔｰ出力位置調整
   If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
       xTop = $(document).scrollTop()+100
   <%Else%>
       if(vPosition_Top+300 > $("#divResult_MeisaiSearch").height()){
           xTop =  vPosition_Top-300
       }else if(vPosition_Top<100){
           xTop =vPosition_Top+100
       }else{
           xTop = vPosition_Top-100
       }
   <%End If%>

   if(vPosition_Left < 100){
       xLeft = 100
   }else if(vPosition_Left > 500){
       xLeft = vPosition_Left - 200
   }else{
       xLeft = vPosition_Left
   }
   
   cfOpenPopup(vLayerId, xTop, xLeft)
}

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupKaitoushaShiteiLayer
'*  機能概要    : 回答者指定レイヤ表示(ajax)
'*  引数        : vHeight : レイヤ表示高さ
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
var apResultInsertLayer;
function asOpenPopupKaitoushaShiteiLayer(vHeight) {
    <%'メッセージDivを非表示'%>
    $("div.messageBlock").hide();

    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divShiteiMain_KaitoushaShiteiLayer").hide();
    
    <%'全画像ボタンをdisabled化 '%>
    $("img.img_button").prop("disabled", true);
    
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow_Comment()

    <%'パラメータ取得 '%>
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["dateUriageDate"] = xDataMap["hiddateUriageDate"];
	xDataMap["intTenpo"] = xDataMap["hidintTenpoIndex"];
    asDebugShowMap(xDataMap, "asOpenPopupKaitoushaShiteiLayer")
    <%' 回答者レイヤ回答者指定部分をクリア '%>
    $("#divShiteiMain_KaitoushaShiteiLayer").html("");
    <%' Ajax実行 '%>
    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    $("#divShiteiMain_KaitoushaShiteiLayer").load
        (  "../tafb30/kensakuAjax_registLayer.asp"
          , xDataMap
          , function(text, status, height) {asOpenPopupKaitoushaShiteiLayer_CallBack(text, status, vHeight);}
        );
}
function asOpenPopupKaitoushaShiteiLayer_CallBack(text, status, height) {

    <%' セッション切れチェック '%>
    if (!csSessionCheck_Ajax(text)) {return;}
    <%' 処理結果確認 '%>
    if (status === "success") {
        switch ($("#hidKaitoshaSearchResult").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
        
            $("#divShiteiMain_KaitoushaShiteiLayer").show();
            asShowLayer_Scroll_None("divKaitoushaShiteiLayer", height, 100);
            $("#divMain_KaitoushaShiteiLayer").show()
            <%'PCの場合のみ、回答者指定レイヤ表示
            If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
                if($("#divKaitoshaShitei_Scroll").height() > 290){
                    $("#divKaitoshaShitei_Scroll").css("height", "290px")
                                                  .css("overflow-y", "auto")
                }
            <%End If%>
            $("#strKaitoushaShiteiLayey_CommentText").val("")
            
            <%'回答/確認設定の活性・非活性判断%>
            for(var xIdx = 0; xIdx < $("#hidKaitoshaCount").val() ; xIdx++) {
                afChangeAnswererCheck(xIdx)
            }
            
            
            <%'明細ParameterObjの初期化 '%>
            asConsoleLog("明細ParameterObjの初期化");
            asGetMeisaiParameter()
            asConsoleLog("明細ParameterObjの初期化完了");
            break;
        case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
            <%' データ無し '%>
            <%'明細ParameterObjの初期化 '%>
            asConsoleLog("明細ParameterObjの初期化");
            asGetMeisaiParameter()
            asConsoleLog("明細ParameterObjの初期化完了");
            break;
        default:
            <%' エラー '%>
            $("#divMeisai").html("");
            $("#divMeisai").hide();
            asShowMessage("<% Response.Write MSG_ERR001 %>");
            break;
        }
    } else {
        <%' ajaxエラー '%>
        asShowMessage("<% Response.Write MSG_ERR001 %>");
        <%If apblnConst_DebugMode Then%>
        <%'エラー内容を明細部に表示 '%>
        $("#divShiteiMain_KaitoushaShiteiLayer").html(text);
        $("#divShiteiMain_KaitoushaShiteiLayer").show();
        <%End If%>
        <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
        asConsoleLog(text, "asOpenPopupKaitoushaShiteiLayer");
        if (text && text.length > 1024) {
            asConsoleLog(text.substr(text.length - 1024), "asOpenPopupKaitoushaShiteiLayer");
        }
    }
    <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
    asToggleDivKensaku(false);
    afAjaxWaitHide();

    <%'全画像ボタンのDisabled解除 '%>
    $("img.img_button").prop("disabled", false);
}

<%
'************************************************************************
'*  JS関数名    : asOpenPopupCommentInfo_CommentInputLayer()
'*  機能概要    : コメント入力レイヤ表示[コメント情報部]
'*  引数        : vIdx：インデックス
'*              : vHeight : レイヤ表示高さ
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
function asOpenPopupCommentInfo_CommentInputLayer(vIdx, vHeight) {
    <%'メッセージDivを非表示'%>
    $("div.messageBlock").hide();

    $("#hidCommentKaitosha_KigyoCD").val($("#hidCommentInfo_KaitoKigyoCD_" + vIdx).val())
    $("#hidCommentKaitosha_UserId").val($("#hidCommentInfo_KaitoUserId_" + vIdx).val())
    
    if($("#hidCommentInfo_KaitoKigyoCD_" + vIdx).val() == $("#idSelect_Common_LogonKigyoCd").val() && $("#hidCommentInfo_KaitoUserId_" + vIdx).val() == $("#idSelect_Common_LogonUserId").val()){
    <%'回答者とﾛｸﾞｲﾝﾕｰｻﾞが同じ
      '  ⇒宛先：日報記入者%>
        $("#CommentInfo_CommentInsert_Address").text($("#hidCommentInfo_H_NipoName_" + vIdx).val());
        $("#hidCommentNipo_KigyoCD").val($("#hidCommentInfo_H_NipoKigyoCD_" + vIdx).val());
        $("#hidCommentNipo_UserId").val($("#hidCommentInfo_H_NipoUserId_" + vIdx).val());
        <%'コメント入力レイヤ権限項目設定明細区分取得%>
        asCheckCommentInput(1, $("#hidCommentNipo_KigyoCD").val(), $("#hidCommentNipo_UserId").val(), vHeight);
    }else{
    <%'回答者とﾛｸﾞｲﾝﾕｰｻﾞが異なる
      '  ⇒宛先：回答者'%>
        $("#CommentInfo_CommentInsert_Address").text($("#hidCommentInfo_KaitoName_" + vIdx).val());
        $("#hidCommentNipo_KigyoCD").val($("#idSelect_Common_AllLogonKigyoCd").val());
        $("#hidCommentNipo_UserId").val($("#idSelect_Common_LogonUserId").val());
        <%'コメント入力レイヤ権限項目設定明細区分取得%>
        asCheckCommentInput(2, $("#hidCommentKaitosha_KigyoCD").val(), $("#hidCommentKaitosha_UserId").val(), vHeight);
    }
}


<%'
'************************************************************************
'*  JS関数名    : asCheckCommentInput
'*  機能概要    : コメント入力レイヤ権限確認(ajax)
'*  引数        : vKengenSetKbn : 権限項目明細設定区分
'*              : vKigyoCD      : 企業CD(要求したい人)
'*              : vUserID       : ﾕｰｻﾞID(要求したい人)
'*              : vHeight       : レイヤ表示高さ
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
var apResultInsertLayer;

function asCheckCommentInput(vKengenSetKbn, vKigyoCD, vUserID, vHeight) {
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow_Comment()
    <%'パラメータ取得 '%>
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["dateUriageDate"]         = xDataMap["hiddateUriageDate"];
	xDataMap["intTenpo"]              = xDataMap["hidintTenpoIndex"];
	xDataMap["intSearchKengenSetKbn"] = vKengenSetKbn;
	xDataMap["lngSearchKigyoCD"]      = vKigyoCD;
	xDataMap["strSearchUserID"]       = vUserID;
	xDataMap["intCommentInsertUpdateFlg"] = $("#hidCommentInsertUpdateFlg").val()
    asDebugShowMap(xDataMap, "asCheckCommentInput")
    
    <%' Ajax実行 '%>
    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    $.ajax({
        url: "../tafb30/kensakuAjax_registLayer_Kengen.asp",
        data: xDataMap,
        success: function(text, textStatus) {
            asConsoleLog(text, "asCheckCommentInput");
            if($("#hidCommentInsertUpdateFlg").val() == "0"){
                try {
                    <%'結果メッセージ表示'%>
                    var xResult = $.parseJSON(text);
                    $("#intCommentInputKaitKakuninKbn_" + xResult.intKomokuSettingKbn).prop("checked", true);

                    <%'レイヤコメント入力部表示'%>
                    $("#divMain_CommentInfo_CommentInsertLayer").show();
                    <%'コメント入力表示%>
                    asShowLayer_Scroll_None("divCommentInfo_CommentInsertLayer", vHeight, 100);

                    <%'明細ParameterObjの初期化 '%>
                    asConsoleLog("明細ParameterObjの初期化");
                    asGetMeisaiParameter()
                    asConsoleLog("明細ParameterObjの初期化完了");
                    
                } catch (e) {
                    asShowMessage_UriageComment("<% Response.Write MSG_ERR001 %>");
                    <%If apblnConst_DebugMode Then%>
                    <%'エラー内容を明細部に表示 '%>
                    $("#divMain_UriageCommentLayer").html(text);
                    <%End If%>
                    asConsoleLog(e, "asUpdate_Meisai");
                }
            }else{
                <%'レイヤコメント入力部表示'%>
                $("#divMain_CommentInfo_CommentInsertLayer").show();
                <%'コメント入力表示%>
                asShowLayer_Scroll_None("divCommentInfo_CommentInsertLayer", vHeight, 100);
            }
        },
        error: function(xhr, textStatus, errorThrown) {
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write MSG_ERR001 %>");
            <%If apblnConst_DebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMain").html(xhr);
            <%End If%>
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            asConsoleLog(xhr);
            asConsoleLog(errorThrown);
        },
        complete: function(xhr, textStatus) {
            csSessionCheck_Ajax(xhr.responseText);
            <%'ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
    });
}


<%
'******
'*----- 売上コメントレイヤのJavascript関数
'******
%>
<%'
'************************************************************************
'*  JS関数名    : asUriageCommentUpdate
'*  機能概要    : 売上コメント更新(ajax)
'*  引数        :
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
function asUriageCommentUpdate() {
    <%'メッセージDivを非表示'%>
    $("div.messageBlock").hide();

    <%' ポータルコメントメッセージ部を非表示 '%>
    $("#idMessageBlock_UriageCommentLayer").hide();

    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apMeisaiParameter.getDataMap();
    asDebugShowMap(xDataMap, "asUriageCommentUpdate");

    <%' Ajax実行 '%>
    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    $.ajax({
        url: "../tafb30/kensakuAjax_update_uriagecomment.asp",
        data: xDataMap,
        success: function(text, textStatus) {
            asConsoleLog(text, "asUriageCommentUpdate");
            try {
                <%'PCの場合のみ、再度レイヤを開く(ﾒｯｾｰｼﾞを見えるようにするため)
                If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
                    asShowLayer_Scroll_None("divUriageCommentLayer", 0, $("#divUriageCommentLayer").position().left);
                <%End If%>
                
                <%'結果メッセージ表示'%>
                var xResult = $.parseJSON(text);
                asShowMessage_UriageComment(xResult.strResultMessage);

                <%'レイヤコメント入力部非表示'%>
                $("#divMain_UriageCommentLayer").hide()
                if (xResult.intResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                    <%'更新ﾌﾗｸﾞ変更%>
                    switch (xResult.intResultCommentCol) {
                        case <%= P_CON_COLKBN_DAY%>:
                            $("#hidintUpdate_UriageComment_DayFlg").val("1");
                            break;
                        case <%= P_CON_COLKBN_WEEK%>:
                            $("#hidintUpdate_UriageComment_WeekFlg").val("1");
                            break;
                        case <%= P_CON_COLKBN_MONTH%>:
                            $("#hidintUpdate_UriageComment_MonthFlg").val("1");
                            break;
                    }
                    
                    <%'変更内容を画面に反映&改行変換%>
                    var $xDiv = $("#strUriageCommentText_" + xResult.intResultCommentCol + xResult.intResultCommentRow);
                    $xDiv.empty();

                    var xComment = ""
                    var xCommentDisp = xResult.strResultChangeComment
                    for(var xIdx in xCommentDisp){
                         $xDiv.append($("<span>").text(xCommentDisp[xIdx]));
                         xComment += xCommentDisp[xIdx].substring(0);

                         if(xIdx != xCommentDisp.length){
                             $xDiv.append("<br>");
                             xComment += "\r\n"
                         }
                    }
                    $("#strUriageComment_" + xResult.intResultCommentCol + xResult.intResultCommentRow).val(xComment);
                }
            } catch (e) {
                asShowMessage_UriageComment("<% Response.Write MSG_ERR001 %>");
                <%If apblnConst_DebugMode Then%>
                <%'エラー内容を明細部に表示 '%>
                $("#divMain_UriageCommentLayer").html(text);
                <%End If%>
                asConsoleLog(e, "asUpdate_Meisai");
            }
        },
        error: function(xhr, textStatus, errorThrown) {
            <%' ajaxエラー '%>
            asShowMessage_UriageComment("<% Response.Write MSG_ERR001 %>");
            <%If apblnConst_DebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMain_UriageCommentLayer").html(xhr);
            <%End If%>
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            asConsoleLog(xhr);
            asConsoleLog(errorThrown);
        },
        complete: function(xhr, textStatus) {
            csSessionCheck_Ajax(xhr.responseText);
            <%'ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : asShowMessage_UriageComment
'*  機能概要    : 売上コメント：指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
function asShowMessage_UriageComment(vMessage) {
    $("#spanMessage_UriageCommentLayer").html(vMessage);
    $("#idMessageBlock_UriageCommentLayer").show();
    afAjaxWaitHide();
}

<%
'******
'*----- 回答者指定レイヤのJavascript関数
'******
%>
<%'
'************************************************************************
'*  JS関数名    : asInitialize_Insert
'*  機能概要    : 回答者レイヤの表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
function asInitialize_Insert(vResetFlg) {

    <%'表示制御'%>
    $("#divMain_KaitoushaShiteiLayer").show();
}
<%
'************************************************************************
'*  JS関数名    : afValidateInput_Comment
'*  機能概要    : 入力検索条件を検証する[コメントレイヤ関連]
'*  引数        : vCommentTextArea:コメント入力テキストエリア
'*              : vMaxLength:最大文字数
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
function afValidateInput_Comment(vCommentTextArea, vMaxLength) {
    var $xObj;
    
    <%'コメント：禁則チェック・全角文字数チェック(vMaxLength) '%>
    $xObj = $("#" + vCommentTextArea);
    cfValidateSQL_jQueryObj($xObj);
    if (!cfValidateZenkakuLength_jQueryObj($xObj, vMaxLength)) {
        return false;
    }
    return true;
}
<%'
'************************************************************************
'*  JS関数名    : afChangeAnswererCheck
'*  機能概要    : 回答者チェックボックス変更処理
'*  引数        : vIndx         : インデックス
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
function afChangeAnswererCheck(vIndx) {
    if($("#intKaitoshaFlg_"+vIndx).attr("checked")){
        $("input[name=intKaitoKakuninKbn_"+vIndx+"]").attr("disabled", false);
    }else{
        $("input[name=intKaitoKakuninKbn_"+vIndx+"]").attr("disabled", true);
    }
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput_KaitoShitei
'*  機能概要    : 入力検索条件を検証する[回答者指定レイヤ]
'*  引数        : 
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
function afValidateInput_KaitoShitei() {
    var $xObj;
    
    <%'コメント：禁則チェック・全角文字数チェック(200) '%>
    $xObj = $("#strKaitoushaShiteiLayey_CommentText");
    cfValidateSQL_jQueryObj($xObj);
    if (!cfValidateZenkakuLength_jQueryObj($xObj, 200)) {
        return false;
    }

    <%'回答者チェックボックス：少なくとも、1人は回答者かチェック '%>
    for (var xIdx = 0; xIdx <  $("#hidKaitoshaCount").val() - 0 ; xIdx++) {
        if($("#intKaitoshaFlg_" + xIdx).prop("checked")){
            return true;
        }
    }
    
    alert("<%= P_CON_MSG_KAITOSHA%>");
    return false;

}

<%'
'************************************************************************
'*  JS関数名    : asKaitoushaShitei_Insert
'*  機能概要    : 回答者指定レイヤ：登録処理
'*  引数        : vUpdateMode: 更新方法(0:マスタ内容更新、1:画面表示内容更新)
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
function asKaitoushaShitei_Insert(vUpdateMode) {
    <%' ajaxWait画像を表示 '%>
    asConsoleLog("ajaxWait画像を表示");
    afAjaxWaitShow_Comment()

    <%' パラメータ追加 '%>
    var xlngRecordCnt = $("#hidKaitoshaCount").val() - 0;
    var xYouKaitoNum    = $("#hidKaitoshaYouKaitoNum").val();
    var xYouKakuninNum  = $("#hidKaitoshaYouKakuninNum").val();
    var xKakuninHuyoNum = $("#hidKaitoshaKakuninHuyoNum").val();

    for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
        apMeisaiParameter.addFormDefById("hidKaitoshaShitei_KigyoCD_" + xIdx);
        apMeisaiParameter.addFormDefById("hidKaitoshaShitei_UserId_" + xIdx);
        apMeisaiParameter.addFormDefById("intKaitoKakuninKbn_" + xIdx + "_" + xYouKaitoNum);
        apMeisaiParameter.addFormDefById("intKaitoKakuninKbn_" + xIdx + "_" + xYouKakuninNum);
        apMeisaiParameter.addFormDefById("intKaitoKakuninKbn_" + xIdx + "_" + xKakuninHuyoNum);
        apMeisaiParameter.addFormDefById("intKaitoshaFlg_" + xIdx);
        apMeisaiParameter.addFormDefById("intMaster_KaitoKakuninKbn_" + xIdx);
        apMeisaiParameter.addFormDefById("intMaster_KaitoshaFlg_" + xIdx);
    }
    apMeisaiParameter.addFormDefById("strKaitoushaShiteiLayey_CommentText");
    apMeisaiParameter.addFormDefById("hidKaitoshaCount");
    <%' パラメータ取得 '%>
    asConsoleLog("パラメータ取得");
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["intUpdateMode"] = vUpdateMode;
    asConsoleLog("パラメータ取得完了");
    asDebugShowMap(xDataMap, "asKaitoushaShitei_Insert");
    asConsoleLog("Ajax実行");
    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    $.ajax({
        url: "../tafb30/kensakuAjax_insert_kaitoshashitei_comment.asp",
        data: xDataMap,
        success: function(text, textStatus) {
            asConsoleLog(text, "asUpdate_Meisai");
            try {
                <%'PCの場合のみ、再度レイヤを開く(ﾒｯｾｰｼﾞを見えるようにするため)
                If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
                    asShowLayer_Scroll_None("divKaitoushaShiteiLayer", 0, 100);
                <%End If%>
                <%'結果メッセージ表示'%>
                var xResult = $.parseJSON(text);
                asShowMessage_KaitoshaShitei(xResult.strResultMessage);
                
                <%'レイヤ内Divをクリア'%>
                $("#divMain_KaitoushaShiteiLayer").hide();

                if (xResult.intResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                
                <%'ﾀﾌﾞﾚｯﾄ：見える位置にコメントを表示するため
                If Not cfEqDeviceType(G_CON_DEVICE_PC) Then%>
                    if($("#divKaitoushaShiteiLayer").position().top < $("#UriageInfoBlock").position().top){
                        $("#UriageInfoBlock").hide();
                        $("#CommentInfoLoadBlock").hide();
                    }
                <%End If%>
                    <%'他ユーザチェック用日時を更新%>
                    $("#strCommentCreateDate").val(xResult.strUpdateTime);
                    $("#strCommentCheckDate").val(xResult.strUpdateTime);
                    
                    cfConfirmClosePopup = function() {return true};
                    if($("#divMeisai").css("display") == "block"){
                        <%'コメント情報部再読み込み%>
                        asChange_CommentInfoJotai();
                    }else{
                        <%'コメント情報部登録件数取得%>
                        $("#hidintCommentInfoInsertCnt").val(1);
                    }
                }
            } catch (e) {
                asShowMessage_KaitoshaShitei("<% Response.Write MSG_ERR001 %>");
                <%If apblnConst_DebugMode Then%>
                <%'エラー内容を明細部に表示 '%>
                $("#divMain_KaitoushaShiteiLayer").html(text);
                <%End If%>
                asConsoleLog(e, "asKaitoushaShitei_Insert");
            }
        },
        error: function(xhr, textStatus, errorThrown) {
            <%' ajaxエラー '%>
            asShowMessage_KaitoshaShitei("<% Response.Write MSG_ERR001 %>");
            <%If apblnConst_DebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMain_KaitoushaShiteiLayer").html(xhr);
            <%End If%>
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            asConsoleLog(xhr);
            asConsoleLog(errorThrown);
        },
        complete: function(xhr, textStatus) {
            csSessionCheck_Ajax(xhr.responseText);
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : asShowMessage_KaitoshaShitei
'*  機能概要    : 回答者指定：指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
function asShowMessage_KaitoshaShitei(vMessage) {
    $("#spanMessage_KaitoushaShiteiLayer").html(vMessage);
    $("#idMessageBlock_KaitoushaShiteiLayer").show();
    afAjaxWaitHide();
}

<%
'******
'*----- コメント入力レイヤのJavascript関数
'******
%>
<%'
'************************************************************************
'*  JS関数名    : asKaitoComment_Insert
'*  機能概要    : コメント入力レイヤ：登録処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
function asKaitoComment_Insert() {
    <%'メッセージDivを非表示'%>
    $("div.messageBlock").hide();

    <%' ajaxWait画像を表示 '%>
    asConsoleLog("ajaxWait画像を表示");
    afAjaxWaitShow()

    <%' パラメータ追加 '%>
    var xYouKaitoNum    = $("#hidKaitoshaYouKaitoNum").val();
    var xYouKakuninNum  = $("#hidKaitoshaYouKakuninNum").val();
    var xKakuninHuyoNum = $("#hidKaitoshaKakuninHuyoNum").val();

    apMeisaiParameter.addFormDefById("hidCommentKaitosha_KigyoCD");
    apMeisaiParameter.addFormDefById("hidCommentKaitosha_UserId");
    apMeisaiParameter.addFormDefById("hidCommentNipo_KigyoCD");
    apMeisaiParameter.addFormDefById("hidCommentNipo_UserId");
    apMeisaiParameter.addFormDefById("hidCommentInsertUpdateFlg");
    apMeisaiParameter.addFormDefById("intCommentInputKaitKakuninKbn_" + xYouKaitoNum);
    apMeisaiParameter.addFormDefById("intCommentInputKaitKakuninKbn_" + xYouKakuninNum);
    apMeisaiParameter.addFormDefById("intCommentInputKaitKakuninKbn_" + xKakuninHuyoNum);
    apMeisaiParameter.addFormDefById("strCommnetInfo_CommentLayeyText");

    <%' パラメータ取得 '%>
    asConsoleLog("パラメータ取得");
    var xDataMap = apMeisaiParameter.getDataMap();
    asConsoleLog("パラメータ取得完了");
    asDebugShowMap(xDataMap, "asKaitoComment_Insert");
    asConsoleLog("Ajax実行");
    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    $.ajax({
        url: "../tafb30/kensakuAjax_insert_comment.asp",
        data: xDataMap,
        success: function(text, textStatus) {
            asConsoleLog(text, "asUpdate_Meisai");
            try {
                <%'PCの場合のみ、再度レイヤを開く(ﾒｯｾｰｼﾞを見えるようにするため)
                If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
                    asShowLayer_Scroll_None("divCommentInfo_CommentInsertLayer", 0, 100);
                <%End If%>
                
                <%'結果メッセージ表示'%>
                var xResult = $.parseJSON(text);
                asShowMessage_CommentInput(xResult.strResultMessage);
                
                <%'レイヤ内Divをクリア'%>
                $("#divMain_CommentInfo_CommentInsertLayer").hide();
                
                if (xResult.intResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                   <%'他ユーザチェック用日時を更新%>
                   $("#strCommentCreateDate").val(xResult.strUpdateTime);
                   $("#strCommentCheckDate").val(xResult.strUpdateTime);
                    cfConfirmClosePopup = function() {return true};

                    <%'コメント情報部再読み込み%>
                    asChange_CommentInfoJotai();
                }
            } catch (e) {
                asShowMessage_CommentInput("<% Response.Write MSG_ERR001 %>");
                <%If apblnConst_DebugMode Then%>
                <%'エラー内容を明細部に表示 '%>
                $("#divMain_CommentInfo_CommentInsertLayer").html(text);
                <%End If%>
                asConsoleLog(e, "asKaitoComment_Insert");
            }
        },
        error: function(xhr, textStatus, errorThrown) {
            <%' ajaxエラー '%>
            asShowMessage_CommentInput("<% Response.Write MSG_ERR001 %>");
            <%If apblnConst_DebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMain_CommentInfo_CommentInsertLayer").html(xhr);
            <%End If%>
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            asConsoleLog(xhr);
            asConsoleLog(errorThrown);
        },
        complete: function(xhr, textStatus) {
            csSessionCheck_Ajax(xhr.responseText);
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : asShowMessage_CommentInput
'*  機能概要    : コメント入力：指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
function asShowMessage_CommentInput(vMessage) {
    $("#spanMessage_CommentInfo_CommentInsertLayer").html(vMessage);
    $("#idMessageBlock_CommentInfo_CommentInsertLayer").show();
    afAjaxWaitHide();
}

/*
'************************************************************************
'*  JS関数名    : afAjaxWaitShow_Comment
'*  機能概要    : ajaxWait画像の表示[回答者指定ｺﾒﾝﾄ用]
'*  引数        : 無し
'*  備考        : メッセージ表示部を非表示にしない
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
*/
function afAjaxWaitShow_Comment() {
    $("#imgAjaxWait").show();
    $("#idAjaxWaitBlock").height($(document).height())
                         .width($(document).width())
                         .show();
}

// -->
</script>
<%
End Sub
%>
