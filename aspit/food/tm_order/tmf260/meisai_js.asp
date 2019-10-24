<!-- meisai_js.asp -->

<%
Response.Charset = "Shift_JIS"

Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.9.11  新規作成 by 原田
'*              : Rev 14.8.25  店舗別食材取扱終了設定の追加 by 吉村
'*              : Rev 14.10.23 仕入先ログイン時の不具合対応 by 森川
'*              : Rev 16.2.22 No.15_015 食材ステータス管理 画面遷移制御追加 by 末永
'*              : Rev 16.11.24 No.16_062 オーダーブックマスタ画面での店舗別取扱終了食材の確認 by 力久
'************************************************************************

    '--------------------------------------------------
    ' 明細画面JS関数
    ' (必要な関数を追加・削除してください)
    '--------------------------------------------------
    
    '【セレクト・検索用インクルードの読込】
    '■ログインユーザが「仕入先」以外の場合
    If Not apstrComType = CON_SIIRE Then
        '■ログインユーザが「店舗」以外の場合
        If Not apstrComType = CON_TENPO Then
            Call csIncludeHacchuBunruiGyotaiSelectHeader_Param("idHacchuBunruiGyotaiSelector", apblnConst_DebugMode)    '発注分類セレクト（業態）
            Call csIncludeGyotaiSelectHeader_Param("idGyotaiSelector", apblnConst_DebugMode)                            '業態セレクト
            Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnConst_DebugMode)                              '店舗セレクト
            Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)                                          '店舗検索
        End If
        
        Call csIncludeHacchuBunruiTenpoSelectHeader_Param("idHacchuBunruiTenpoSelector", apblnConst_DebugMode)          '発注分類セレクト（店舗）
        Call csIncludeShokuzaiDaiBunruiSelectHeader_Param("idDaiBunruiSelector", apblnConst_DebugMode)                  '大分類セレクト
        Call csIncludeShokuzaiChuBunruiSelectHeader_Param("idChuBunruiSelector", apblnConst_DebugMode)                  '中分類セレクト
        Call csIncludeShiiresakiSelectHeader_Param("idShiiresakiSelector_Gyotai", apblnConst_DebugMode)                 '仕入先セレクト(業態)
        Call csIncludeShiiresakiSelectHeader_Param("idShiiresakiSelector_Tenpo", apblnConst_DebugMode)                  '仕入先セレクト(店舗)
        Call csIncludeShiiresakiSearchHeader_Param(False , apblnConst_DebugMode)                                        '仕入先検索
        
    '■ログインユーザが「仕入先」の場合
    Else 
        Call csIncludeKigyoSelectHeader_Shiiresaki("idKigyoSelector", apblnConst_DebugMode)                             '企業セレクト
        Call csIncludeKigyoSearchHeader_Shiiresaki(False, apblnConst_DebugMode)                                         '企業検索
        Call csIncludeHacchuBunruiGyotaiSelectHeader_Shiiresaki("idHacchuBunruiGyotaiSelector", apblnConst_DebugMode)   '発注分類セレクト（業態）
        Call csIncludeHacchuBunruiTenpoSelectHeader_Shiiresaki("idHacchuBunruiTenpoSelector", apblnConst_DebugMode)     '発注分類セレクト（店舗）
        Call csIncludeGyotaiSelectHeader_Shiiresaki("idGyotaiSelector", apblnConst_DebugMode)                           '業態セレクト
        Call csIncludeTenpoSelectHeader_Shiiresaki("idTenpoSelector", apblnConst_DebugMode)                             '店舗セレクト
        Call csIncludeTenpoSearchHeader_Shiiresaki(False, apblnConst_DebugMode)                                         '店舗検索
        Call csIncludeShokuzaiDaiBunruiSelectHeader_Shiiresaki("idDaiBunruiSelector", apblnConst_DebugMode)             '大分類セレクト
        Call csIncludeShokuzaiChuBunruiSelectHeader_Shiiresaki("idChuBunruiSelector", apblnConst_DebugMode)             '中分類セレクト
    End If
%>

<script type="text/javascript">
<!--
<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>

var apMeisaiDate;

$(function(){
    <%'DateObj取得 '%>
    apMeisaiDate = cfCreateDateObj("dateMeisaiDate", "取扱終了日");
    apMeisaiDate.minYear = "<% = P_CON_MIN_YEAR %>";
    apMeisaiDate.maxYear = "<% = P_CON_MAX_YEAR %>";
    apMeisaiDate.top = "120px";
    apMeisaiDate.left = "800px";
    apLayerEndDate = cfCreateDateObj("dateLayerEndDate", "取扱終了日");
    apLayerEndDate.minYear = "<% = P_CON_MIN_YEAR %>";
    apLayerEndDate.maxYear = "<% = P_CON_MAX_YEAR %>";
    apLayerEndDate.top = "10px";
    apLayerEndDate.left = "600px";
    
    //---------------------------------------------------
    // 画像ボタン押下イベントに処理をバインド
    //---------------------------------------------------
    $(".img_button").live("click", function(){
        
        // 全画像ボタンをdisabled化
        $(".img_button").attr("disabled", "true");
        
        // name属性からどの画像ボタンが押下されたかを判断
        var xName = $(this).attr("name");
        switch (xName) {                
            case "imgColorSet": //色設定登録ボタン
                if (confirm("選択中の表示色に設定します。よろしいですか？")){
                    asColorInsert();
                }
                break;
                
            case "imgFirstPage": // 先頭ページに戻る
                asMeisaiSearch('0',"<%=P_CON_WK_UPDATE%>",$('#hidSentaku_Flg').val(),"","2",'0');
                break;
                
            case "imgPrevPage": // 前ページに戻る
                asMeisaiSearch('2',"<%=P_CON_WK_UPDATE%>",$('#hidSentaku_Flg').val(),"","2",'0');
                break;
                
            case "imgNextPage": // 次ページに進む
                asMeisaiSearch('1',"<%=P_CON_WK_UPDATE%>",$('#hidSentaku_Flg').val(),"","2",'0');
                break;
                
            case "imgLastPage": // 最終ページに進む
                var xMaxPage = $("input[name=hidMaxpage]").val() - 1;
                var xHyojiKensu = $("input[name=hidHyojiKensu]").val();
                var xRcdNumber = xHyojiKensu * xMaxPage - xHyojiKensu
                $("input[name=hidRcdNumber]").val(xRcdNumber);
                asMeisaiSearch('1',"<%=P_CON_WK_UPDATE%>",$('#hidSentaku_Flg').val(),"","2",'0');
                break;
                
            case "imgCheakSelect": // 選択分表示
                //選択フラグを選択分に設定
                $("#hidSentaku_Flg").val("<%= P_CON_CHECK_ON %>");
                
                asMeisaiSearch('0',"<%=P_CON_WK_UPDATE%>",$('#hidSentaku_Flg').val(),"","2",'0');
                break;
                
            case "imgNoCheakSelect": // 未選択分表示
                //選択フラグを未選択に設定
                $("#hidSentaku_Flg").val("<%= P_CON_CHECK_OFF %>");
                
                asMeisaiSearch('0',"<%=P_CON_WK_UPDATE%>",$('#hidSentaku_Flg').val(),"","2",'0');
                break;
                
            case "imgAllSelect": // 全件表示
                //選択フラグを全件に設定
                $("#hidSentaku_Flg").val("<%= P_CON_CHECK_ALL %>");
                
                asMeisaiSearch('0',"<%=P_CON_WK_UPDATE%>",$('#hidSentaku_Flg').val(),"","2",'0');
                break;
                
            case "imgAllCheck": // 全選択
                asMeisaiAllCheck(true);
                break;
                
            case "imgNoAllCheck": // 全選択解除
                asMeisaiAllCheck(false);
                break;
                
            case "imgCmdUpdate": //更新
                if (confirm('更新しますか？\n優先順位、および色設定の反映は、選択した食材に対してのみ行われます。')==true){
                    asMeisaiSearch('0',"<%=P_CON_WK_UPDATE%>",$('#hidSentaku_Flg').val(),"","1",'0');
                }
                break; 
                
            case "imgCmdSearch":    // 『検索実行』（コマンド）
                // 一番上にScrollTopさせる
                $(window).scrollTop(0);
                
                // クッキー値保存
                asjSetCookie();
                
                // 入力検索条件をチェック
                if (afCheckInput() == false) {break;};
                
                //コメント表示フラグtrue
                $("#hidCommentFlg").val('true');
                
                if($("input[name=rdoStatus]:checked").val() == "<%=P_CON_STATUS_CONFIGURED %>"){
                    //登録状況が"設定済み"で検索する場合は選択フラグを選択分に設定
                    $("#hidSentaku_Flg").val("<%= P_CON_CHECK_ON %>");
                }else{
                    //選択フラグを全件に設定
                    $("#hidSentaku_Flg").val("<%= P_CON_CHECK_ALL %>");
                }
                
                // 検索実行
                $('#hidIntUpdate').val(0);
                $('#hidIntUpdate_M').val(0);
                asMeisaiSearch('0',"<%=P_CON_WK_SEARCH%>",$('#hidSentaku_Flg').val(),"","0",'0');
                
                break;
                
            case "imgCmdShokuzai":  //ｵｰﾀﾞｰﾌﾞｯｸ（食材指定）
                if($("#hidCommentFlg").val() == 'true'){
                    if (confirm('処理途中の場合、入力データは破棄されます。\nよろしいですか？')==false){ break; }
                }
                location.href="../../../food/tm_order/tmfa20/default.asp";
                break;
                
            case "imgCmdObDl":  //ｵｰﾀﾞｰﾌﾞｯｸDL
                if($("#hidCommentFlg").val() == 'true'){
                    if (confirm('処理途中の場合、入力データは破棄されます。\nよろしいですか？')==false){ break; }
                }
                location.href="../../../food/tm_order/tmf740/default.asp";
                break;
            case "imgCmdHacchu":  //発注分類マスタ
                if($("#hidCommentFlg").val() == 'true'){
                    if (confirm('処理途中の場合、入力データは破棄されます。\nよろしいですか？')==false){ break; }
                }    
                location.href="../../../food/tm_order/tmf410/default.asp";
                break;
            case "imgCmdEndDateMaster":  //食材使用可否・取扱終了設定
                if($("#hidCommentFlg").val() == 'true'){
                    if (confirm('処理途中の場合、入力データは破棄されます。\nよろしいですか？')==false){ break; }
                }    
                asPopupFunction("TMFK00");
                break;
            case "imgCmdObInsatu":  //オーダーブック印刷
                if($("#hidCommentFlg").val() == 'true'){
                    if (confirm('処理途中の場合、入力データは破棄されます。\nよろしいですか？')==false){ break; }
                }
                location.href="../../../food/tm_order/tmr270/default.asp";
                break;
            case "imgReset":    //リセット
                if (confirm(MSG_COMF016)) {
                    asReset();
                }
                break;
                
            case "imgCmdCopy":    //複写登録
                //asMeisaiSearch('0',"<%=P_CON_WK_UPDATE%>",$('#hidSentaku_Flg').val(),"","1","1");
                
                //複写登録画面への引継値作成
                $("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_COPY%>" );
                
                <% If apstrComType = CON_SIIRE Then %>
                    $("#hidCopyKigyo").val($("#idKigyoSelector" ).val());
                <% End IF %>
                
                $("#hidCopyUnit").val($("input[name=rdoUnit]:checked").val());
                
                if($("input[name=rdoUnit]:checked").val() == 1){
                    $("#hidCopyGyotaiTenpo").val($("#idGyotaiSelector" ).val());
                    $("#hidCopyHacchu").val($("#idHacchuBunruiGyotaiSelector" ).val());
                    
                }
                else{
                    $("#hidCopyGyotaiTenpo").val($("#idTenpoSelector" ).val());
                    $("#hidCopyHacchu").val($("#idHacchuBunruiTenpoSelector" ).val());
                }
                
                $("#hidShowFlg").val("<%= apblnGyomuShowFlg %>");
                //複写画面作成
                frmReload.submit();
                break;
            case "imgMeisaiDate_Calender":  <%' 『取扱終了日』（カレンダー） '%>
                apMeisaiDate.showCalendar();
                break;
            case "imgLayerEndDate_Calender":  <%' 『取扱終了日』（カレンダー） '%>
                apLayerEndDate.showCalendar();
                break;
            case "imgCmdConfirm":  // 『設定状況確認』
                location.href = "../../../food/tm_order/tmfk20/default.asp";
                break;
        }
        
        // 全画像ボタンのDisabled解除
        $(".img_button").removeAttr("disabled");
        
    })
    
    <%' 食材コードのラジオボタン変更時処理 %>
    $("input[name=rdoFoodRange]").click(asChangeFoodCodeShiteiMethod);
    
    // コマンドボタンの表示制御
    $("img[name=imgCmdSearch]").css("display", "block");
        //店舗ﾛｸﾞｲﾝ時、「複写登録」非表示
        <% If Not apstrComType = CON_TENPO Then %> 
            $("img[name=imgCmdCopy]").css("display", "block");
        <% End If %>
        
    //パソコンの場合
    <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
        $("img[name=imgCmdHacchu]").css("display", "block");
        $("img[name=imgCmdObDl]").css("display", "block");
        $("img[name=imgCmdObInsatu]").css("display", "block");
    <% End If %>
    $("img[name=imgCmdShokuzai]").css("display", "block");
    <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
        $("img[name=imgCmdEndDateMaster]").show();
    <% End If %>

	<% If aplngRequest_StartMode = P_CON_START_MODE_SENNI_TMFK20 Then %>
        $("img[name=imgCmdConfirm]").show();
    <% End If %>

    
    // コマンド部の横幅調整
    csSetCommandWidth();
    
    // divJyoken内要素の表示制御
    asReset();
    
    // 企業切替時のイベント
    $("#idKigyoSelector").live("change", function(){
        asChangeHacchuBunrui();
        asShowPeriod();
    });
    
    // 発注分類設定単位（業態/店舗）切替時のイベント
    $("#rdoUnit_<%=P_CON_UNIT_GYOTAI %>").live("change", function(){
        asChangeBunrui();
        asShowPeriod();
    });
    $("#rdoUnit_<%=P_CON_UNIT_TENPO %>").live("change", function(){
        asChangeBunrui();
        asShowPeriod();
    });
    
    // 業態名、店舗名切替時のイベント
    $("#idGyotaiSelector").live("change", function(){
        asChangeSelect();
    });
    $("#idTenpoSelector").live("change", function(){
        asChangeSelect();
    });
    
    // 発注分類切替時のイベント
    $("[name=selHacchuBunrui]").live("change", function(){
        asChangeHacchuBunrui()
        asShowPeriod();
    });
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

<%
'************************************************************************
'*  JS関数名    : asjSetCookie
'*  機能概要    : クッキー保存
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 13.9.11  新規作成 by 原田
'*              : Rev 14.10.2  表示順に「優先順位」を追加 by 森川
'************************************************************************
%>
function asjSetCookie() {
    csSetCookie("selList_Search", $("#idselList").val());                               //表示件数[sel]
    csSetCookie("rdoOrder_Search", $("input[name=rdoOrder]:checked").val());            //表示順[rdo]
    csSetCookie("chkOrder_Priority", $("input[name=chkOrder_Priority]:checked").val()); //優先順位順に表示する[chk]
    
    <% If apstrComType <> CON_TENPO Then %> 
        csSetCookie("rdoUnit_Search", $("input[name=rdoUnit]:checked").val());          //発注分類設定単位[rdo]
    <% End If %>    
    
    csSetCookie("rdoFood_Search", $("input[name=rdoFood]:checked").val());              //取扱食材[rdo]
    csSetCookie("rdoFoodRange_Search", $("input[name=rdoFoodRange]:checked").val());    //食材コード検索方法指定[rdo]
    csSetCookie("rdoStatus_Search", $("input[name=rdoStatus]:checked").val());          //登録状況[rdo]
    
    <% If apstrComType = CON_SIIRE Then %> 
        csSetCookie("rdoUnapproved_Search", $("input[name=rdoUnapproved]:checked").val());  //企業未承認[rdo]
    <% End If %>    
}

<%
'************************************************************************
'*  JS関数名    : asReset
'*  機能概要    : リセット処理（入力リセット・初期表示）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.9.11  新規作成 by 原田
'*              : Rev 14.8.25  既存バグ修正 by 吉村
'*              : Rev 14.10.2  表示順に「優先順位」を追加 by 森川
'************************************************************************
%>
function asReset() {
    
    frmJyoken.reset();
    
    //●Cookie値を設定
    var xValue;
    // 表示件数
    xValue = asGetCookieWithDefault("selList_Search", "<%= P_CON_MAX_COUNT_DEFAULT %>");
    $("#idselList").val(xValue);
    
    // 表示順
    xValue = asGetCookieWithDefault("rdoOrder_Search", "<% = P_CON_RAD_ORDER_DEFAULT %>");
    $("input[name=rdoOrder]").val([xValue]);
    
    //優先順位順に表示する
    if ( (csGetCookie("chkOrder_Priority")) =="1"){
        $("#chkOrder_Priority").attr('checked',true);
    }
    
    
    // 発注分類設定単位
    <% If apstrComType <> CON_TENPO Then %>
    xValue = asGetCookieWithDefault("rdoUnit_Search", "<% = P_CON_RAD_UNIT_DEFAULT %>");
    $("input[name=rdoUnit]").val([xValue]);
    <% End If %>
    
    // 取扱食材
    xValue = asGetCookieWithDefault("rdoFood_Search", "<% = P_CON_RAD_FOOD_DEFAULT %>");
    $("input[name=rdoFood]").val([xValue]);
    // 食材コード
    xValue = asGetCookieWithDefault("rdoFoodRange_Search", "<% = P_CON_RAD_FOODRANGE_DEFAULT %>");
    $("input[name=rdoFoodRange]").val([xValue]);
    asChangeFoodCodeShiteiMethod();
    // 登録状況
    xValue = asGetCookieWithDefault("rdoStatus_Search", "<% = P_CON_RAD_STATUS_DEFAULT %>");
    <% if Not apblnGyomuShowFlg Then %>
    if (xValue === "<%=P_CON_STATUS_ORDER_NO %>" || xValue === "<%=P_CON_STATUS_STOCK_NO %>") {
        xValue = "<% = P_CON_STATUS_NONE %>";
    }
    <% End If %>
    $("input[name=rdoStatus]").val([xValue]);
    
    // 企業未承認
    <% If apstrComType = CON_SIIRE Then %> 
    xValue = asGetCookieWithDefault("rdoUnapproved_Search", "<% = P_CON_RAD_UNAPPROVED_DEFAULT %>");
    $("input[name=rdoUnapproved]").val([xValue]);
    <% End If %>

    //●初期値を設定
    // 大分類、中分類 仕入先名
    $("#idDaiBunruiSelector").val(0);
    $("#idChuBunruiSelector").val(0);
    $("#idShiiresakiSelector_Gyotai").val(0);
    $("#idShiiresakiSelector_Tenpo").val(0);
    
    //--セレクトボックス変更
    asChangeBunrui();
    
    //発注分類使用期間
    asShowPeriod();
    
    //最終更新日・基準日の曜日設定
    afGetYoubi_U();
    afGetYoubi_R();
    
}
function asGetCookieWithDefault(vKey, vDefault) {
    var xValue = csGetCookie(vKey);
    
    return ((xValue == "" || xValue == "undefined") ? vDefault : xValue);
}

<%
'************************************************************************
'*  Javascript関数名: afGetYoubi_U
'*  機能概要        : 曜日名表示(最終更新日)
'*  引数            : なし
'*  備考            :
'*  更新履歴        : Rev 13.09.11 新規作成 by 原田
'************************************************************************
%>
function afGetYoubi_U() {
    cfSetWeekdayName_ById("idLastUpdateYear","idLastUpdateMonth","idLastUpdateDay","idLastUpdateYoubi");
    return true;
}

<%
'************************************************************************
'*  Javascript関数名: afGetYoubi_R
'*  機能概要        : 曜日名表示(基準日)
'*  引数            : なし
'*  備考            :
'*  更新履歴        : Rev 13.09.11 新規作成 by 原田
'************************************************************************
%>
function afGetYoubi_R() {
    cfSetWeekdayName_ById("idRecordYear","idRecordMonth","idRecordDay","idRecordYoubi");
    return true;
}

<%
'************************************************************************
'*  Javascript関数名: asClearLastUpdateDate
'*  機能概要        : 最終更新日クリア
'*  引数            : なし
'*  備考            :
'*  更新履歴        : Rev 13.09.11 新規作成 by 原田
'************************************************************************
%>
function asClearLastUpdateDate() {
    $("#idLastUpdateYear").val("0");
    $("#idLastUpdateMonth").val("0");
    $("#idLastUpdateDay").val("0");
    $("#idLastUpdateYoubi").text("　　");
    
    <% If apstrComType_sub = CON_ASPIT Then %>
        $("#idLastUpdateYear").val("");
    <% End If %>
}

<%
'************************************************************************
'*  JS関数名    : asChangeKensakuDisplay
'*  機能概要    : 検索条件入力部の表示切替
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'************************************************************************
%>
function asChangeKensakuDisplay() {
    if (document.getElementById('divKensaku').style.display == 'none'){
        //表示させる
        asSetKensakuDisplay(1);
    } else {
        //非表示にする
        asSetKensakuDisplay(0);
    }
}

<%
'************************************************************************
'*  JS関数名    : asChangeBunrui
'*  機能概要    : 発注分類の切替(ラジオボタン）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'*              : Rev 14.10.23 仕入先ログイン時の不具合対応 by 森川
'************************************************************************
%>
function asChangeBunrui() {
    //店舗ﾛｸﾞｲﾝ時以外
    <% If Not apstrComType = CON_TENPO Then %> 
        if ($("input[name=rdoUnit]:checked").val() == "<%=P_CON_UNIT_GYOTAI %>"){
            //業態名セレクトボックス表示
            $("#id_cell_Gyotai").show();
            $("#id_cell_Tenpo").hide();
            $("#idHacchuBunrui_Gyotai").show();
            $("#idHacchuBunrui_Tenpo").hide();
            $("#idSelectShiire_Gyotai").show();
            $("#idSelectShiire_Tenpo").hide();                      
            
        }else{
            //店舗名セレクトボックス表示
            $("#id_cell_Gyotai").hide();
            $("#id_cell_Tenpo").show();
            $("#idHacchuBunrui_Gyotai").hide();
            $("#idHacchuBunrui_Tenpo").show();
            $("#idSelectShiire_Gyotai").hide();
            $("#idSelectShiire_Tenpo").show();

        }
        
        <%'*業態セレクト・店舗セレクトのリセット' %>
        <% If apstrComType = CON_SIIRE Then %>
            <%'--親セレクト読み込み中の場合は親セレクトによって初期化されるので処理を行わない--%>
            if (!$("#idKigyoSelector").attr("disabled")){
                cfLoadSelect_idGyotaiSelector();
                cfLoadSelect_idTenpoSelector();
            }
        <%Else %>
            cfLoadSelect_idGyotaiSelector();
            cfLoadSelect_idTenpoSelector();
        <%End If %>
        
    <% Else %>
        $("#id_cell_Gyotai").hide();
        $("#id_cell_Tenpo").show();
        $("#idHacchuBunrui_Gyotai").hide();
        $("#idHacchuBunrui_Tenpo").show();
        $("#idSelectShiire_Gyotai").hide();
        $("#idSelectShiire_Tenpo").show();
        
        $('#idTenpoSelector option:eq(0)').attr('selected','selected')
        $("#idTenpoSelector").click();  
        $('#idHacchuBunruiTenpoSelector option:eq(0)').attr('selected','selected')
        $("#idHacchuBunruiTenpoSelector").click(); 
    <% End If %> 
    
    
}


<%
'************************************************************************
'*  JS関数名    : asChangeFoodCodeShiteiMethod
'*  機能概要    : 食材コード・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'************************************************************************
%>
function asChangeFoodCodeShiteiMethod() {
    var xMenuCodeShiteiMethod = $("input[name=rdoFoodRange]:checked").val();
    
    switch (xMenuCodeShiteiMethod) {
    
    //【値指定】【前方一致】
    case "<%= P_CON_FOODRANGE_VALUE %>":
    case "<%= P_CON_FOODRANGE_FRONTMATCH %>":

        $("#idFoodCode_To").attr("disabled", "disabled");
        $("#idFoodCode_To").addClass("txtDisabled");
        $("#idFoodCode_To").val('');
        $("#idFoodCode_Multi").val('');
    
        $("#idFoodCode_From").show();
        $("#idFoodCode_Multi").hide();
        break;
        
    //【範囲指定】
    case "<%= P_CON_FOODRANGE_FANGE %>": 

        $("#idFoodCode_To").removeAttr("disabled");
        $("#idFoodCode_To").removeClass("txtDisabled");
        $("#idFoodCode_To").val('');
        $("#idFoodCode_Multi").val('');
        
        $("#idFoodCode_From").show();
        $("#idFoodCode_Multi").hide();
        break;
        
    //【複数指定】
    case "<%= P_CON_FOODRANGE_MULTI %>": 

        $("#idFoodCode_To").attr("disabled", "disabled");
        $("#idFoodCode_To").addClass("txtDisabled");
        $("#idFoodCode_From").val('');
        $("#idFoodCode_To").val('');

        $("#idFoodCode_From").hide();
        $("#idFoodCode_Multi").show();      
        break;
    }
}

<%
'************************************************************************
'*  JS関数名    : asChangeSelect
'*  機能概要    : 業態or店舗変更時処理
'*  引数        : 無し
'*  備考        : 発注分類の選択値、および仕入先の選択値を隠し要素にセット
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'*              : Rev 14.11.20 業態変更後の初回仕入先先選択がキャンセルされるバグ修正 by 鈴木
'************************************************************************
%>
function asChangeSelect(){
    if ($("input[name=rdoUnit]:checked").val() == "<%=P_CON_UNIT_GYOTAI %>"){
        $("#idhidHacchuBunruiGyotai").val($("#idHacchuBunruiGyotaiSelector").val()); 
        
    }
    else{
        $("#idhidHacchuBunruiTenpo").val($("#idHacchuBunruiTenpoSelector").val());
        
    }
    <% If Not apstrComType = CON_SIIRE Then %>
        $("#idhidShiiresaki_Tenpo").val($("#idShiiresakiSelector_Tenpo").val());
    <% End If %>
}

<%
'************************************************************************
'*  JS関数名    : asChangeHacchuBunrui
'*  機能概要    : 発注分類変更時処理
'*  引数        : vType     1:業態　2:店舗
'*  備考        : 隠し項目と一致する店舗を選択
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'************************************************************************
%>
function asChangeHacchuBunrui(){
var vType = $("input[name=rdoUnit]:checked").val();

    if (vType == <%= P_CON_UNIT_GYOTAI %>){
        if ($("#idhidHacchuBunruiGyotai").val() != "") {
            $('#idHacchuBunruiGyotaiSelector').val($("#idhidHacchuBunruiGyotai").val());
            $("#idhidHacchuBunruiGyotai").val("");
        }
    }
    else{
        if ($("#idhidHacchuBunruiTenpo").val() != "") {
            $('#idHacchuBunruiTenpoSelector').val($("#idhidHacchuBunruiTenpo").val());
            $("#idhidHacchuBunruiTenpo").val("");
        }
    }  
}

<%
'************************************************************************
'*  JS関数名    : asChangeShiiresaki
'*  機能概要    : 仕入先変更時処理
'*  引数        : 無し
'*  備考        : 隠し項目と一致する仕入先を選択
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'*              : Rev 14.11.20 業態変更後の初回仕入先先選択がキャンセルされるバグ修正 by 鈴木
'************************************************************************
%>
function asChangeShiiresaki(){
    <% If Not apstrComType = CON_SIIRE Then %>
        if ($("#idhidShiiresaki_Tenpo").val() != "") {
            $('#idShiiresakiSelector_Tenpo').val($("#idhidShiiresaki_Tenpo").val());
            $("#idhidShiiresaki_Tenpo").val("");
        }
    <% End If %>
}

<%
'************************************************************************
'*  JS関数名    : asShowPeriod
'*  機能概要    : 発注分類変更時、期間表示(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'*  更新履歴    : Rev 14.01.28 ソース修正 by 原田
'************************************************************************
%>
function asShowPeriod() {  
    var xlngKigyoCd         // 企業CD
    var xGyotaiCd           // 業態CD
    var xTenpoCd            // 店舗CD  
    
    //■ 発注分類設定単位により分岐
    if($("input[name=rdoUnit]:checked").val() == "<%=P_CON_UNIT_GYOTAI %>"){
        //業態発注分類がNULLならば処理を抜ける
        if($("#idHacchuBunruiGyotaiSelector").val() == null){
            document.getElementById("idUseTime_Gyotai").style.visibility = "hidden";
            return;
        }
        //「業態」選択時        
        xGyotaiCd= $("#idGyotaiSelector" ).val()
        xTenpoCd = "" 
    }else{
        //店舗発注分類がNULLならば処理を抜ける
        if($("#idHacchuBunruiTenpoSelector").val() == null){
            document.getElementById("idUseTime_Tenpo").style.visibility = "hidden";
            return;
        }
        //「店舗」選択時        
        xGyotaiCd= ""
        xTenpoCd = $("#idTenpoSelector" ).val()         
    }
    
    //■「店舗」ﾛｸﾞｲﾝ時     
    <% If apstrComType = CON_TENPO Then %>
        xTenpoCd = "<% = aplngLogonTempoCd %>"   //ﾛｸﾞｲﾝ店舗CD
    <% End If %>
    
    //■「仕入先」ﾛｸﾞｲﾝ時  
    <% If apstrComType = CON_SIIRE Then %>
         xlngKigyoCd = $("#idKigyoSelector").val();
    <% Else %>
         xlngKigyoCd = "<%= aplngLogonKigyoCd %>"   //ﾛｸﾞｲﾝ企業CD
    <% End If %>
        
    // ajaxWait画像を表示
    // afAjaxWaitShow()      ←処理に時間がかからないので省略
            
    // Ajax実行
    $.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
    
    var xDataMap = {
              strLogName        : "<% = apstrLogName %>"                    // ログ名
            , lngKigyoCd        : xlngKigyoCd                               // 企業CD
            , lngGyotaiCd       : xGyotaiCd                                 // 業態CD
            , lngTenpoCd        : xTenpoCd                                  // 店舗CD
            , lngGyotaiHacchuCd : $("#idHacchuBunruiGyotaiSelector").val()  // 業態発注分類CD
            , lngTenpoHacchuCd  : $("#idHacchuBunruiTenpoSelector").val()   // 店舗発注分類CD
            , lngKitenDay       : $("#idSelect_Common_KitenDay").val()      // 基点日
            }

    asDebugShowMap(xDataMap)

    $("#divPeriod").load
        (  "Period_ajax.asp"
          , xDataMap
          , function(text, status) {asShowPeriod_CallBack(text, status);}
        );
}

function asShowPeriod_CallBack(text, status) {
    // セッション切れチェック
    if (!csSessionCheck_Ajax(text)) {return;}
    // 処理結果確認
    if (status == "success") {
        switch (text) {
        case 'err': // ★エラー
            afShowMessage("<%= MSG_ERR001%>");
            break;
        default:    // 正常終了
            break;
        }
    } else {
        // ajaxエラー
        afShowMessage("<%= MSG_ERR001%>");
        <%If apblnConst_DebugMode Then%>
        // エラー内容をHTML表示
        $("#divMeisai").html(text);
        $("#divMeisai").show();
        <%End If%>
    }
    
    // ajaxWait画面非表示化
    afAjaxWaitHide();
}

<%
'************************************************************************
'*  JS関数名    : afCheckInput
'*  機能概要    : 検索条件入力部の入力チェック
'*  引数        : 無し
'*  備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'************************************************************************
%>
function afCheckInput(){

    // 発注分類・必須チェック
    //■「業態」選択時
    if ($("input[name=rdoUnit]:checked").val() == <%= P_CON_UNIT_GYOTAI %>){
        if ($("#idHacchuBunruiGyotaiSelector").val() == null) {
            alert(cfReplaceMessage(MSG_ERR001, '発注分類'));
            $("#idHacchuBunruiGyotaiSelector").focus();
            return(false);
        }
    }
    //■「店舗」選択時
    else{
    if ($("#idHacchuBunruiTenpoSelector").val() == null) {
            alert(cfReplaceMessage(MSG_ERR001, '発注分類'));
            $("#idHacchuBunruiTenpoSelector").focus();
            return(false);
        }
    }
    
    //############################################################################################
    //---- ※マルチセレクトボックスのため、「cfValidateIsBlank_ById」は使わない --------------↓↓
    //############################################################################################
    
    //大分類
    if ($("#idDaiBunruiSelector").val() == null) {
        alert(cfReplaceMessage(MSG_ERR001, '大分類名'));
        $("#idDaiBunruiSelector").focus();
        return false;
    }
    
    //中分類
    if ($("#idChuBunruiSelector").val() == null) {
        alert(cfReplaceMessage(MSG_ERR001, '中分類名'));
        $("#idChuBunruiSelector").focus();
        return false;
    }
       
    //仕入先
    //■ログインユーザが「仕入先」以外の場合
    <% If Not apstrComType = CON_SIIRE Then %>
    if ($("input[name=rdoUnit]:checked").val() == <%= P_CON_UNIT_GYOTAI %>){
        if ($("#idShiiresakiSelector_Gyotai").val() == null) {
            alert(cfReplaceMessage(MSG_ERR001, '仕入先名'));
            $("#idShiiresakiSelector_Gyotai").focus();
            return false;
        }
    }else{
        if ($("#idShiiresakiSelector_Tenpo").val() == null) {
            alert(cfReplaceMessage(MSG_ERR001, '仕入先名'));
            $("#idShiiresakiSelector_Tenpo").focus();
            return false;
        }
    }
    <% End If %>
    
    //############################################################################################
    //----------------------------------------------------------------------------------------↑↑
    //############################################################################################
    
    //最終更新日・基準日チェック（管理者ﾛｸﾞｲﾝ時）
    <% If apstrComType_sub = CON_ASPIT Then %>
        // 最終更新日
        if (($("#idLastUpdateYear").val() == "" && $("#idLastUpdateMonth").val() == "0" && $("#idLastUpdateDay").val() == "0") == false) {
            //--NULLチェック
            if ($("#idLastUpdateYear").val() == "" || $("#idLastUpdateMonth").val() == "0" || $("#idLastUpdateDay").val() == "0"){
                alert('最終更新日の値が正しくありません。');                
                if($("#idLastUpdateYear").val() == ""){ $("#idLastUpdateYear").focus(); }
                else if($("#idLastUpdateMonth").val() == "0"){ $("#idLastUpdateMonth").focus(); }
                else if($("#idLastUpdateDay").val() == "0"){ $("#idLastUpdateDay").focus(); }
                return false;
            }
            
            //--全角⇒半角
            cfConvertToHankaku_ById('idLastUpdateYear');
            
            //--最終更新日数値
            if (!cfValidateIsNumeric_ById("idLastUpdateYear")){ 
                return false; 
            }
       
            //--最終更新日範囲
            if ($("#idLastUpdateYear").val() != ""){
                if (!cfValidateYearRange_ById("idLastUpdateYear")){ 
                    return false; 
                }
            }
            // --未来日チェック
            var xDate   = new Date($("#idLastUpdateYear").val(), $("#idLastUpdateMonth").val() -1, $("#idLastUpdateDay").val())
            var xNow    = new Date()
            if (xNow < xDate){
                alert(cfReplaceMessage(MSG_ERR009_1, "最終更新日"));
                $("#idLastUpdateYear").focus();
                return false;
            }
            
            //--妥当性チェック
            if (!cfValidateIsDate_ById("idLastUpdateYear", "idLastUpdateMonth", "idLastUpdateDay")) {
                return false;
            }
        }
        
        
        // 基準日・妥当性チェック
        if (($("#idRecordYear").val() == "" && $("#idRecordMonth").val() == "0" && $("#idRecordDay").val() == "0") == false) {
            //--NULLチェック
            if ($("#idRecordYear").val() == "" || $("#idRecordMonth").val() == "0" || $("#idRecordDay").val() == "0"){
                alert('基準日の値が正しくありません。');
                if($("#idRecordYear").val() == ""){ $("#idRecordYear").focus(); }
                else if($("#idRecordMonth").val() == "0"){ $("#idRecordMonth").focus(); }
                else if($("#idRecordDay").val() == "0"){ $("#idRecordDay").focus(); }
                return false;
            }
            
            //--全角⇒半角
            cfConvertToHankaku_ById('idRecordYear');
            
            //--基準日数値
            if (!cfValidateIsNumeric_ById("idRecordYear")){ 
                return false; 
            }
            
            //--基準日範囲
            if ($("#idRecordYear").val() != ""){
                if (!cfValidateYearRange_ById("idRecordYear")){ 
                    return false; 
                }
            }
            
            //--妥当性チェック
            if (!cfValidateIsDate_ById("idRecordYear", "idRecordMonth", "idRecordDay")) {
                return false;
            }   
         }    
    <% End If %>
    
    
    //最終更新日・基準日チェック（管理者以外ﾛｸﾞｲﾝ）
    <% If Not apstrComType_sub = CON_ASPIT Then %>
        // 最終更新日
        if (($("#idLastUpdateYear").val() == "0" && $("#idLastUpdateMonth").val() == "0" && $("#idLastUpdateDay").val() == "0") == false) {
            //--NULLチェック
            if ($("#idLastUpdateYear").val() == "0" || $("#idLastUpdateMonth").val() == "0" || $("#idLastUpdateDay").val() == "0"){
                alert('最終更新日の値が正しくありません。');
                if($("#idLastUpdateYear").val() == "0"){ $("#idLastUpdateYear").focus(); }
                else if($("#idLastUpdateMonth").val() == "0"){ $("#idLastUpdateMonth").focus(); }
                else if($("#idLastUpdateDay").val() == "0"){ $("#idLastUpdateDay").focus(); }
                return false;
            }
            
            //--妥当性チェック
            if (!cfValidateIsDate_ById("idLastUpdateYear", "idLastUpdateMonth", "idLastUpdateDay")) {
                return false;
            }
        }
        
        // --未来日チェック
        var xDate   = new Date($("#idLastUpdateYear").val(), $("#idLastUpdateMonth").val() -1, $("#idLastUpdateDay").val())
        var xNow    = new Date()
        if (xNow < xDate){
            alert(cfReplaceMessage(MSG_ERR009_1, "最終更新日"));
            $("#idLastUpdateYear").focus();
            return false;
        }
        
        // 基準日・妥当性チェック
        if (($("#idRecordYear").val() == "0" && $("#idRecordMonth").val() == "0" && $("#idRecordDay").val() == "0") == false) {
            //--NULLチェック
            if ($("#idRecordYear").val() == "0" || $("#idRecordMonth").val() == "0" || $("#idRecordDay").val() == "0"){
                alert('基準日の値が正しくありません。');
                if($("#idRecordYear").val() == "0"){ $("#idRecordYear").focus(); }
                else if($("#idRecordMonth").val() == "0"){ $("#idRecordMonth").focus(); }
                else if($("#idRecordDay").val() == "0"){ $("#idRecordDay").focus(); }
                return false;
            }
            
            //--妥当性チェック
            if (!cfValidateIsDate_ById("idRecordYear", "idRecordMonth", "idRecordDay")) {
                return false;
            }
         }  
    <% End If %>
    
    // 食材コード（複数指定）
    if ($("input[name=rdoFoodRange]:checked").val() == <%= P_CON_FOODRANGE_MULTI %>) {
        
        //SQL文字チェック
        cfValidateSQL_ById('idFoodCode_Multi');
        
        //--全角⇒半角
        cfConvertToHankaku_ById('idFoodCode_Multi');
                
        // 改行ごとに配列化して各要素に対してチェックを行う
        var xShokuzaiF =  $("#idFoodCode_Multi").val();
        xShokuzaiF = xShokuzaiF.replace(/\r\n/g, ",");
        xShokuzaiF = xShokuzaiF.replace(/\r/g, ",");
        xShokuzaiF = xShokuzaiF.replace(/\n/g, ",");
        xShokuzaiF = xShokuzaiF.replace(",,", ","); 
        
        var xTempArray = xShokuzaiF.split(",");

        for (var i in xTempArray) {
        
            if (xTempArray[i] != "") {
                $("#hidFoodCode_Multi").val( $.trim(xTempArray[i]) );
                
                //SQL文字チェック
                cfValidateSQL_ById('hidFoodCode_Multi');
                
                //--全角⇒半角
                cfConvertToHankaku_ById('hidFoodCode_Multi');
                
                // 桁数チェック
                if (!cfValidateLength_ById("hidFoodCode_Multi",13)) {
                    $("#idFoodCode_Multi").focus();
                    return false;
                }
                // 英数値チェック
                if (!cfValidateIsSyokuzaiCd_ById('hidFoodCode_Multi','食材コード',true)){
                    $("#idFoodCode_Multi").focus();
                    return false;
                }
            } else {
                xTempArray.splice(i, 1);
            }
        }
        if (xTempArray.length > <%= P_CON_MAX_JYOKEN_MULTI%>) {
            alert("<%= P_CON_MAX_JYOKEN_MULTI%>件まで指定可能です");
            $("#idFoodCode_Multi").focus();
            return false;
        }       
    } else {
    // 食材コード（複数指定以外）
        cfValidateSQL_ById('idFoodCode_From');
        //--全角⇒半角
        cfConvertToHankaku_ById('idFoodCode_From');
                
        if (!(cfValidateIsSyokuzaiCd_ById('idFoodCode_From','食材コードFrom',true))){
            return false;
        }
        // 桁数チェック
        if (!cfValidateLength_ById("idFoodCode_From",13)) {
            $("#idFoodCode_From").focus();
            return false;
        }
        
        //範囲指定の場合
        if ($("input[name=rdoFoodRange]:checked").val() == <%= P_CON_FOODRANGE_FANGE %>) {
            //SQL文字チェック
            cfValidateSQL_ById('idFoodCode_To');
            
            //--全角⇒半角
            cfConvertToHankaku_ById('idFoodCode_To');
        
            // 桁数チェック
            if (!cfValidateLength_ById("idFoodCode_To",13)) {
                $("#idFoodCode_To").focus();
                return false;
            }
            
            //大小比較
            if (!(cfValidateIsSyokuzaiCd_ById('idFoodCode_To','食材コードTo',true))){
                return false;
            }
            if (!(cfValidateNumCompare_ById('idFoodCode_From', 'idFoodCode_To'))) {
                return false;
            }   
        }
    }

    // 食材名称：SQLチェック、桁数チェック
    cfValidateSQL_ById('idFoodName');
    if (cfValidateZenkakuLength_ById('idFoodName', 50)==false){
        return false;
    }
    
    return　true;
}

<%
'************************************************************************
'*  JS関数名    : asSetKensakuDisplay
'*  機能概要    : 検索条件入力部の表示設定
'*  引数        : 0:非表示化、0以外:表示化
'*  備考        : 無し
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'************************************************************************
%>
function asSetKensakuDisplay(vFlg) {
    if (vFlg == 0){
        document.getElementById('divKensaku').style.display = 'none';
        //画像はOPENの画像に
        document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA%>'
        document.imgSearchLayer.alt = '検索条件を開く'
    }else{
        $("#idMainWrapper").css("display","");
        $("#idTenpoSelector").css("display","");
        $("#idKigyoSelector").css("display","");
        $("#divKensaku").toggle()
        document.getElementById('divKensaku').style.display = 'block';
        //画像はCLOSEの画像に
        document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>'
        document.imgSearchLayer.alt = '検索条件を閉じる'
    }
}

<%
'************************************************************************
'*  JS関数名    : afCheck_Table
'*  機能概要    : 明細のチェック処理＆登録用の変更フラグの設定
'*  引数        : vFlag 　True:検索時 False:ページ切替時
'*              : vUpdateFlag 　1:更新ボタン押下 0:更新ボタン以外
'*              : vCopyFlg    　1:複写ボタン押下 0:複写ボタン以外
'*  更新履歴    : Rev 13.9.11  新規作成 by 原田
'*              : Rev 14.8.25  店舗別食材取扱終了設定の追加 by 吉村
'************************************************************************
%>
function afCheck_Table(vFlag,vUpdateFlag,vCopyFlg){
    
    if ($('input[name=chkSelection]').length){
        var jMaxLen = $('input[name=chkSelection]').length;
        var jIdx;
        var jCheckChangeFlag = false;
        var jChangeText = '';   //変更フラグの値(カンマ編集)
        var jChangeVal  = '';   //変更フラグの値
        var jCheckSelectionText  = '';  //選択状況の値(カンマ編集)
        var jCheckPriorityText  = '';   //優先順位状況の値(カンマ編集)
        var jCheckColorText  = '';      //色設定状況の値(カンマ編集)
        var jCheckEndDateText  = '';    //店舗別取扱終了日の値(カンマ編集)
        
        $('#hidIntUpdate').val(0);
        $('#hidIntUpdate_M').val(0);
        
        for (jIdx=0; jIdx<jMaxLen; jIdx++){
            //登録用の値をセット
            jChangeVal = 0;     
            
            //画面のチェックに変更がある場合、変更フラグを立てる
            if   ( ($("#hidDispSelection_" + jIdx).val() != ($("#chkSelection_" + jIdx).attr("checked") ? 1 : 0) )
                || ($("#hidDispPriority_" + jIdx).val()  != $("#txtPriority_" + jIdx).val())
                || ($("#hidColor_" + jIdx).val()         != $("#hidDispColor_" + jIdx).val())
                || ($("#hidEndDate_" + jIdx).val()       != $("#hidDispEndDate_" + jIdx).val()) ) {
                
                jCheckChangeFlag = true;
                jChangeVal = 1;
            }
            
            //カンマ区切り
            if (jIdx > 0){
                jChangeText += ',';
                jCheckSelectionText  += ',';
                jCheckPriorityText  += ',';
                jCheckColorText  += ',';
                jCheckEndDateText  += ',';
            }
            
            //現在の値を取得
            jChangeText += jChangeVal;
            jCheckSelectionText  += (($('#chkSelection_' + jIdx).attr('checked')) ? 1: 0);
            if($('#txtPriority_' + jIdx).val() == "" ){
                jCheckPriorityText += null;
            }
            else{
                jCheckPriorityText   += ($('#txtPriority_' + jIdx).val());
            }
            
            jCheckColorText  += ($('#hidColor_' + jIdx).val());
            jCheckEndDateText  += ($('#hidEndDate_' + jIdx).val() == "" ? '9999/99/99' : $('#hidEndDate_' + jIdx).val());
            
        }
        
        switch (vUpdateFlag) {              
            case "0": //検索ボタン
                //現在の明細に変更がある　もしくは　ワークに変更がある状態　ならば
                if ((jCheckChangeFlag==true) || ($('#hidChange_Flg').val() == 1)){
                    if (confirm('更新後検索実行します、よろしいですか？\n優先順位、および色設定の反映は、選択した食材に対してのみ行われます。')==true){                     
                        //更新フラグ付ける
                        $('#hidIntUpdate').val(1);
                        $('#hidIntUpdate_M').val(1);
                    }
                    else{
                        //更新フラグ消す
                        $('#hidIntUpdate').val(0);
                        $('#hidIntUpdate_M').val(0);
                    }
                    //ワーク変更フラグ解除
                    $('#hidChange_Flg').val(0);
                }
                break;
            
            case "2": //ページ変更
                //現在の明細に変更がある場合
                if(jCheckChangeFlag==true){
                    //更新フラグ付ける
                    $('#hidIntUpdate').val(1);
                    $('#hidChange_Flg').val(1);
                }
                break;   
        }
        
        //複写ボタン押下時
        if(vCopyFlg == '1'){
            //現在の明細に変更がある　もしくは　ワークに変更がある状態　ならば
            if ((jCheckChangeFlag==true) || ($('#hidChange_Flg').val() == 1)){
                 if (confirm('更新後複写画面へ遷移します、よろしいですか？\n優先順位、および色設定の反映は、選択した食材に対してのみ行われます。')==true){
                    //更新フラグ付ける
                    $('#hidIntUpdate').val(1);
                    $('#hidIntUpdate_M').val(1);
                }
                else{
                    //更新フラグ消す
                    $('#hidIntUpdate').val(0);
                    $('#hidIntUpdate_M').val(0);
                }
                //ワーク変更フラグ解除
                $('#hidChange_Flg').val(0);
             }
        }
        
        $('#hidChangeKubun').val(jChangeText);
        $('#hidChkSelection').val(jCheckSelectionText);
        $('#hidTxtPriority').val(jCheckPriorityText);
        $('#hidIntColor').val(jCheckColorText);
        $('#hidEndDate').val(jCheckEndDateText);
    }
}

<%
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索or更新実行(ajax)
'*  引数        : vPageHoukou:ページ方向　初回(=0),次ページ処理(=1),前ページ処理(=2),ページ指定(=3)
'*  引数        : vProcessing:　1...検索/2...更新
'*  引数        : vMode:    1...全件/2...選択分/3...未選択分
'*  引数        : vPage:    ページ指定の場合のみ使用
'*  引数        : vUpdateFlg:    0...検索ボタン　1...更新ボタン　2...以外
'*  引数        : vCopyFlg:    0...複写以外　1...複写ボタン押下
'*  備考        : 無し
'*  更新履歴    : Rev 13.9.11  新規作成 by 原田
'*              : Rev 14.8.25  店舗別食材取扱終了設定の追加 by 吉村
'*              : Rev 14.10.2  表示順に「優先順位」を追加 by 森川
'*              : Rev 16.11.24 No.16_062 オーダーブックマスタ画面での店舗別取扱終了食材の確認 by 力久
'************************************************************************
%>
function asMeisaiSearch(vPageHoukou,vProcessing,vMode,vPage,vUpdateFlg,vCopyFlg) { 

    var jMaxLen = $('input[name=chkSelection]').length;
    var jIdx;
    var intList;
    var xintOrder;
    var xintOrder_Priority;
    var intPage;
    var xShokuzaiCd_From;
    var xShiireCd;
    var xShiireNm;
    var xTenpoCd;
    var xTenpoNm;
    var xintStatus;
    
    //onchangeイベント制御
    if($("#hidChangeEvent").val() == 1){
        $("#hidChangeEvent").val(0);
        return
    }
    
    //ページ直接変更時、ページを指定
    if(vPage != ""){
        intPage = vPage;
    }else{
        intPage = $("input[name=hidRcdNumber]").val();
    }
    
    switch (vProcessing) {
    case "<%=P_CON_WK_SEARCH%>":
        intList = $("#idselList").val();
        xintOrder = $("input[name=rdoOrder]:checked").val();
        xintOrder_Priority = $("input[name=chkOrder_Priority]:checked").val();
        xintStatus = $("input[name=rdoStatus]:checked").val();
        break;
    case "<%=P_CON_WK_UPDATE%>":
        intList = $("#selKensu").val();
        xintOrder = $("#hidOrder").val();
        xintOrder_Priority = $("#hidOrder_Priority").val();
        xintStatus = $("#hidStatus").val();
        break;
    }
    //入力チェック・優先順位・半角変換・数値チェック
    for (jIdx=0; jIdx<jMaxLen; jIdx++){
        if($("#txtPriority_" + jIdx).val()!=""){
            cfConvertToHankaku_ById("txtPriority_" + jIdx);
            if(!cfValidateIsNumeric_ById("txtPriority_" + jIdx)) {
                //ページセレクト、件数セレクトを変更前に戻す
                var jpage = parseInt($("#hidPageIndex").val());
                $("#selPage").val(jpage);
                var jkensu = parseInt($("input[name=hidHyojiKensu]").val());
                $("#selKensu").val(jkensu);
                $("#hidChangeEvent").val(1);
                return;
            }
        }
    }
    
    //明細の変更有無チェック(メンテ可の時のみ）
    switch (vProcessing) {
    case "<%=P_CON_WK_SEARCH%>": //■検索時
        afCheck_Table(true,vUpdateFlg,vCopyFlg);
        break;
    case "<%=P_CON_WK_UPDATE%>": //■ページ変更時
        afCheck_Table(false,vUpdateFlg,vCopyFlg);
        break;
    }
    
    //更新ボタン押下時は常にワーク・マスタ更新する
    if((vUpdateFlg == 1) && (vCopyFlg != 1)){
        $('#hidIntUpdate').val(1);
        $('#hidIntUpdate_M').val(1);
        $('#hidChange_Flg').val(0);
    }
     
    // 明細Divをクリア
    $("#divMeisai").hide();
    // ajaxWait画像を表示
    afAjaxWaitShow()
    // Ajax実行
    $.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
    
    //食材コード取得
    var xTempArray
    if($("input[name=rdoFoodRange]:checked").val() == <%= P_CON_FOODRANGE_MULTI %>){
        // 複数選択時
        xShokuzaiCd_From = $("#idFoodCode_Multi").val();
        xShokuzaiCd_From = xShokuzaiCd_From.replace(/\r\n/g, ",");
        xShokuzaiCd_From = xShokuzaiCd_From.replace(/\r/g, ",");
        xShokuzaiCd_From = xShokuzaiCd_From.replace(/\n/g, ",");
        xShokuzaiCd_From = xShokuzaiCd_From.replace(",,", ",");
        xTempArray = xShokuzaiCd_From.split(",");
        for (var i in xTempArray) {
            if (xTempArray[i] != "") {
            } else {
                xTempArray.splice(i, 1);
            }
        }
        xShokuzaiCd_From = xTempArray.join(",");
    }else{
        // 複数選択以外
        xShokuzaiCd_From = $("#idFoodCode_From" ).val()
    }
    
    //■ログインユーザが「仕入先」の場合
    if (<%= apstrComType %> == <%= CON_SIIRE %>){
        xShiireCd = 0;
        xShiireNm = '0';
    }
    else{
        if($("input[name=rdoUnit]:checked").val() == 1){
            xShiireCd = $("#idShiiresakiSelector_Gyotai").val().join();
            xShiireNm = afAjaxSearch_EscapeSJIS($("#idShiiresakiSelector_Gyotai option:selected:first").text());
        }
        else{
            xShiireCd = $("#idShiiresakiSelector_Tenpo").val().join();
            xShiireNm = afAjaxSearch_EscapeSJIS($("#idShiiresakiSelector_Tenpo option:selected:first").text());
        }
    }
    
    //■ログインユーザが「店舗」の場合
    if (<%= apstrComType %> == <%= CON_TENPO %>){
        xTenpoCd = "<% = aplngLogonTempoCd %>";
        xTenpoNm = '<%= Session("wk_BrcName") %>';
    }
    else{
        xTenpoCd = $("#idTenpoSelector option:selected").val();
        xTenpoNm = $("#idTenpoSelector option:selected").text();
    }

    //登録状況がM_在庫ｺﾝﾄﾛｰﾙなしOr仕入ログイン時の場合 かつ 「未設定」選択時は「発注未設定」扱いにする
    if("<%= apblnGyomuShowFlg %>" == "False" && xintStatus == "<%= P_CON_STATUS_NONE %>"){
        xintStatus = "<%= P_CON_STATUS_ORDER_NO %>";
    }

    //検索時の検索条件をページ移動、更新時に反映
    if (vUpdateFlg == 0){
        var xKigyo          = $("#idKigyoSelector option:selected" ).val()
        var xKigyoNm        = afAjaxSearch_EscapeSJIS($("#idKigyoSelector option:selected").text())
        var xUnit           = $("input[name=rdoUnit]:checked").val()
        var xGyotai         = $("#idGyotaiSelector option:selected" ).val()
        var xGyotaiNm       = afAjaxSearch_EscapeSJIS($("#idGyotaiSelector option:selected").text())
        var xTenpo          = xTenpoCd
        var xTenpoNm        = afAjaxSearch_EscapeSJIS(xTenpoNm)
        var xHacchuGyotai   = $("#idHacchuBunruiGyotaiSelector option:selected" ).val()
        var xHacchuGyotaiNm = afAjaxSearch_EscapeSJIS($("#idHacchuBunruiGyotaiSelector option:selected").text())
        var xHacchuTenpo    = $("#idHacchuBunruiTenpoSelector option:selected" ).val()
        var xHacchuTenpoNm  = afAjaxSearch_EscapeSJIS($("#idHacchuBunruiTenpoSelector option:selected").text())
    }else{
        var xKigyo          = $("#hidKigyo").val()
        var xKigyoNm        = afAjaxSearch_EscapeSJIS($("#hidKigyoNm").val())
        var xUnit           = $("#hidUnit").val()
        var xGyotai         = $("#hidintGyotai").val()
        var xGyotaiNm       = afAjaxSearch_EscapeSJIS($("#hidstrGyotaiNm").val())
        var xTenpo          = $("#hidintTenpo").val()
        var xTenpoNm        = afAjaxSearch_EscapeSJIS($("#hidstrTenpoNm").val())
        var xHacchuGyotai   = $("#hidintHacchuGyotai").val()
        var xHacchuGyotaiNm = afAjaxSearch_EscapeSJIS($("#hidstrHacchuGyotaiNm").val())
        var xHacchuTenpo    = $("#hidintHacchuTenpo").val()
        var xHacchuTenpoNm  = afAjaxSearch_EscapeSJIS($("#hidstrHacchuTenpoNm").val())
    }
    
    var xDataMap = {
        strLogName            : "<% = apstrLogName %>"
        , lngLogonKigyoCd       : "<% = aplngLogonKigyoCd %>"
        , intOrder              : xintOrder
        , intOrder_Priority     : xintOrder_Priority
        , lngKigyo              : xKigyo
        , strKigyoNm            : xKigyoNm
        , intUnit               : xUnit
        , intGyotai             : xGyotai
        , strGyotaiNm           : xGyotaiNm
        , intTenpo              : xTenpo
        , strTenpoNm            : xTenpoNm
        , intHacchuGyotai       : xHacchuGyotai
        , strHacchuGyotaiNm     : xHacchuGyotaiNm
        , intHacchuTenpo        : xHacchuTenpo
        , strHacchuTenpoNm      : xHacchuTenpoNm
        , intDaiBunrui          : $("#idDaiBunruiSelector" ).val().join()
        , strDaiBunruiNm        : afAjaxSearch_EscapeSJIS($("#idDaiBunruiSelector option:selected:first").text())
        , intChuBunrui          : $("#idChuBunruiSelector" ).val().join()
        , strChuBunruiNm        : afAjaxSearch_EscapeSJIS($("#idChuBunruiSelector option:selected:first").text())
        , intShiiresaki         : xShiireCd
        , strShiiresakiNm       : xShiireNm
        , intLastUpdateYear     : $("#idLastUpdateYear" ).val()
        , intLastUpdateMonth    : $("#idLastUpdateMonth" ).val()
        , intLastUpdateDay      : $("#idLastUpdateDay" ).val()
        , intRecordYear         : $("#idRecordYear" ).val()
        , intRecordMonth        : $("#idRecordMonth" ).val()
        , intRecordDay          : $("#idRecordDay" ).val()
        , intFood               : $("input[name=rdoFood]:checked").val()
        , intFoodCode_From      : xShokuzaiCd_From
        , intFoodCode_To        : $("#idFoodCode_To" ).val()
        , intFoodRange          : $("input[name=rdoFoodRange]:checked").val()
        , strFoodName           : afAjaxSearch_EscapeSJIS($("#idFoodName").val())
        , intStatus             : xintStatus
        , intUnapproved         : $("input[name=rdoUnapproved]:checked").val()
        , strPageHoukou         : vPageHoukou
        , intList               : intList
        , hidRcdNumber          : intPage
        , hidChkSelection       : $("#hidChkSelection").val()
        , hidTxtPriority        : $("#hidTxtPriority").val()
        , hidIntColor           : $("#hidIntColor").val()
        , hidEndDate            : $("#hidEndDate").val()
        , hidChangeKubun        : $("#hidChangeKubun").val()
        , hidCsvFoodCode        : $("#hidCsvFoodCode").val()
        , processing            : vProcessing
        , hidCreateDate         : $("#hidTime").val()
        , intMode               : vMode
        , hidIntUpdate          : $("#hidIntUpdate").val()
        , hidIntUpdate_M        : $("#hidIntUpdate_M").val()
        , blnShowFlg            : "<%= apblnGyomuShowFlg %>"    // 登録状況の項目表示ﾌﾗｸﾞ（全項目表示="True" それ以外="False")
        , hidUpdateFlg          : vUpdateFlg
    }

    asDebugShowMap(xDataMap)
    
    
    var xLoadaDivId;
    if (vUpdateFlg == "2") {
        //表示内容変更の場合⇒明細表示部のみロード
        xLoadaDivId = "#idDisplayMeisaiDiv";
    } else {
        //検索、更新の場合⇒検索条件部+明細表示部をロード
        xLoadaDivId = "#divMeisai";
    }
    
    var xSeniCode;
    if (xUnit == "1"){
        //旧共通を使用
        xSeniCode = "meisai_ajax_search_vbs_gyotai.asp";
    }else{
        //新共通を使用
        xSeniCode = "meisai_ajax_search_vbs_tenpo.asp";
    }
    $(xLoadaDivId).load
    (  xSeniCode
      , xDataMap
      , function(text, status) {asMeisaiSearch_CallBack(text, status,vMode,vUpdateFlg,vCopyFlg);}
    );
}
<%
'************************************************************************
'*  JS関数名    : asMeisaiSearch_CallBack
'*  機能概要    : コールバック(明細)
'*  引数        : text
'*              : status
'*              : mode
'*              : UpdateFlg
'*              : CopyFlg
'*  備考        : 無し
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'************************************************************************
%>
function asMeisaiSearch_CallBack(text, status,mode,UpdateFlg,CopyFlg) {

    // セッション切れチェック
    if (!csSessionCheck_Ajax(text)) {return;}
    // 処理結果確認
    if (status == "success") {
        switch (text) {
        case 'err': // エラー
            afShowMessage("<%= MSG_ERR001%>");
            break;
        case 'data_none':   // 検索データ無し
            afShowMessage("<%= MSG_INF007%>");
            $("img[name=imgCmdUpdate]").css("display", "none"); 
            break;
       
        default:    // 正常終了
            //更新ボタン押下時は明細を表示しない
            if(UpdateFlg != 1){
                // 明細Divを表示化
                $("#divMeisai").show();
                $("img[name=imgCmdUpdate]").css("display", "block");
                if ($("#divMeisaiDate")) {
                    <%'明細カレンダーの設定'%>
                    $("#divMeisaiDate").css("width", $("#tableDisplayMeisai").width());
                    $("#dateMeisaiDate_Y, #dateMeisaiDate_M, #dateMeisaiDate_D").change(apMeisaiDate.setWeekName);
                    apMeisaiDate.setWeekName();
                }
            }
            else{
                // 明細Divを非表示化
                $("#divMeisai").hide();
                
                afShowMessage("更新が終了しました。");
                
                $('#hidIntUpdate').val(0);
                $('#hidIntUpdate_M').val(0);
                
                $("img[name=imgCmdUpdate]").css("display", "none");
            }
            break;
        }
    } else {
        <%' ajaxエラー '%>
        afShowMessage("<%= MSG_ERR001%>");
        <%If apblnConst_DebugMode Then%>
        <%'エラー内容を明細部に表示 '%>
        $("#divMeisai").html(text);
        $("#divMeisai").show();
        <%End If%>
        <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
        if (window.console) {
            var xMax = Math.ceil(text.length / 500);
            for (var xIdx = 0; xIdx < xMax; xIdx++) {
                window.console.log(text.substring(xIdx * 500, xIdx * 500 + 499));
            }
        }
    }
    
    // 検索条件入力部非表示化
    asSetKensakuDisplay(0);
    
    //ボタンの表示切替
    if(mode == 2){
        $("#idNoCheakSelect").show();
        $("#idCheakSelect").hide();
    }
    else if(mode == 3){
        $("#idNoCheakSelect").hide();
        $("#idCheakSelect").show();
    }
    
    // ajaxWait画面非表示化
    afAjaxWaitHide();
}

// -->
</script>
<%  
End Sub
%>
