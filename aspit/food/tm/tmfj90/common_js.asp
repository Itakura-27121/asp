<!-- common_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : common_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************


Sub asCreateJavascriptHtml_Common()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Common() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------

    If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then
        '企業セレクトを使用
        Call csIncludeKigyoSelectHeader_Param("lngKigyo", apblnConst_DebugMode)
    End If
    If Not(apblnIsTenpo) Then
        '店舗セレクト・検索レイヤを使用
    End If
%>

<script type="text/javascript">

<%
'******
'*----- モジュールグローバル変数の宣言
    '文字数をカウント(全角は2文字)
    Call csFuncChkLength()
    'コードチェック(数字のみ許可)
    Call csFuncIsCode()
'******
%>

<%
'******
'*----- 画面ロード時の初期処理
'******
%>

$(function(){
    <%
    If apblnConst_DebugMode Then
        apstrLogName = SESSION("PROCID") & "_DebugMode"
    Else
        apstrLogName = SESSION("PROCID")
    End If
    %>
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
        case "imgCmdCategory":    <%'『見出し設定』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            <%'処理モード設定 '%>
            $("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_CATEGORY%>" );

            <%'SUBMIT '%>
            frmReload.submit();

            break;

        case "imgCmdComment":    <%'『売上コメント設定』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);

            <%'処理モード設定 '%>
            $("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_COMMENT%>" );
            
            <%'SUBMIT '%>
            frmReload.submit();

            break;

        case "imgCmdDescription":    <%'『売上明細設定』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);

            <%'処理モード設定 '%>
            $("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_DESCRIPTION%>" );

            <%'SUBMIT '%>
            frmReload.submit();

            break;

        case "imgCmdAchievements":    <%'『実績項目設定』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);

            <%'処理モード設定 '%>
            $("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_ACHIEVEMENTS%>" );

            <%'SUBMIT '%>
            frmReload.submit();

            break;

        case "imgCmdUpdate":    <%'『更新』（コマンド） '%>
            <%'更新ボタンは各画面で動きが違うので、各個jsでひもづけること %>
            break;
                
        case "imgBtnSearchLayer":    <%' 『検索条件開閉ボタン』（ボタン） '%>
            break;
        case "imgUpdateDateFrom_Calender":  <%' 『更新日付(From)』（カレンダー） '%>
            break;
        case "imgUpdateDateTo_Calender":    <%' 『更新日付(To)』（カレンダー） '%>
            break;
        case "imgRangeDateFrom_Calender":    <%' 『日付範囲(From)』（カレンダー） '%>
            break;
        case "imgReset":    <%' 『入力リセット』（ボタン） '%>
            break;
        case "imgInsert_Insert":    <%'『登録』（新規登録レイヤ・ボタン） '%>
            break;
        case "imgDelete_Insert": <%' 『削除』（新規登録レイヤ・ボタン） '%>
            break;
        }
        
        <%'全画像ボタンのDisabled解除 '%>
        $("img.img_button").prop("disabled", false);
        
    });
    

})


</script>
<%
End Sub
%>
