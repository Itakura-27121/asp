<!-- javascript.asp -->
<%
'************************************************************************
'*  ファイル名　　: javascript.asp
'*  機能概要　　　: 共通javascript関数
'*  備考　　　　　:
'*  更新履歴      : Rev 16.5.24   No.16_11 検索条件制御(売上一部機能) 新規作成 by 江崎
'************************************************************************
%>

<%
Sub asKensakuJavaScript()
'************************************************************************
'*  関数名　　　: Sub asKensakuJavaScript() 
'*  機能概要　　: 検索部のJavascript
'*  引数　　　　: 無し
'*  備考　　　　:
'*  更新履歴    : Rev 16.5.24   No.16_11 検索条件制御(売上一部機能) 新規作成 by 江崎
'************************************************************************
Const P_CON_SELECT_KIGYO  = "0"         '企業セレクトボックス
Const P_CON_SELECT_TENPO  = "3"         '店舗セレクトボックス
%>
<script Language="JavaScript">
<!--

/************************
  検索部JavaScript
************************/

    //読込処理  
    $(function(){

        // 企業CD変更時
        $("#idKigyoSelector").change(function(){
            asSanshoGet("<%=P_CON_SELECT_KIGYO%>", frmKensaku.selKigyoList.value);

	    })

        // SVR・店舗CD変更時
	    <% If Session("PROCID") = "GGR121" Or Session("PROCID") = "GGR122" Or Session("PROCID") = "GGR123" Then %>
	        $("#idTenpoSelector").change(function(){
	            if (($("#idKigyoSelector").val()  == undefined) || ($("#idKigyoSelector").val() == "0")) {
	                var xTenpoSelValue;
	                xTenpoSelValue = frmKensaku.selTenpo.value;
	                if (xTenpoSelValue == "NOSELECT") {
	                    xTenpoSelValue = 0;
	                } else {
	                    xTenpoSelValue = xTenpoSelValue.substr(0, 8);
	                }
	                asSanshoGet("<%=P_CON_SELECT_TENPO%>", xTenpoSelValue);
	            }
	        })
	    <% End If %>
	
    })

    //参照日付再計算(企業CD・店舗CD変更時)  
    function asSanshoGet(vintOutKbn, vlngselCdList){
        <%' 参照日付表示エリアをクリア '%>
        $("#idSanshoArea").html("");

        <%' Ajax実行 '%>
        $("#idSanshoArea").load
            ("../ggr120/sanshoAjax_disp.asp"
            , {
                 intOutKbn      : vintOutKbn		                        //企業/店舗
                ,lngselCdList   : vlngselCdList		                        //企業または店舗の選択値
                ,strKiten       : frmKensaku.hidKitenbi.value               //基点日
            }
              , function(text, status) {
                  asExecute_CallBack(text, status)
              })
    }

    //Ajax終了処理
    function asExecute_CallBack(text, status) {
        var xFromYear_Value;
        var xToYear_Value;

        //Ajax用ｾｯｼｮﾝﾁｪｯｸ関数
        if (!csSessionCheck_Ajax(text)) {
            return false;
        }

        // Wait画像非表示
        $("#Ajax_divWait").hide();

        if (status == "success") {
            // 通信成功
            var xResult = $.parseJSON(text);

            xFromYear_Value = $("#idTaisyoFrom_Year").val();
            xToYear_Value = $("#idTaisyoTo_Year").val();

            //参照メッセージ表示
            $("#idSanshoArea").html(xResult.strSanshoString);
            frmKensaku.hidSanshoDay.value = xResult.strSanshoDay;

            //日付のセレクト内容を設定・初期値を設定
            $("#idTaisyoFrom_Year").html = "";
            $("#idTaisyoFrom_Year").html(xResult.strOptionsHtml);
            $("#idTaisyoFrom_Year").val(xFromYear_Value);
            $("#idTaisyoTo_Year").html = "";
            $("#idTaisyoTo_Year").html(xResult.strOptionsHtml);
            $("#idTaisyoTo_Year").val(xToYear_Value);

            return true;
        } else if (status == "timeout") {
            // ﾀｲﾑｱｳﾄ
            asSetTimeOutHtml();
            return false;
        } else {
            // 通信失敗
            alert("非同期通信に失敗しました");
            return false;
        }
    }

-->
</script>
<%
End Sub
%>
