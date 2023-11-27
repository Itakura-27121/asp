<%
'************************************************************************
'*  ファイル名　  : kensaku_js.asp
'*  機能概要　　　: 検索画面JavaScript関数
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.6.6 新規作成 by 橋本
'*                : Rev 23.11.17 No.423 店舗単位の売上比率入力対応  by 鷺山
'************************************************************************

Sub asCreateKensakuJavascript()
'************************************************************************
'*  関数名　　: Sub asCreateKensakuJavascript()
'*  機能概要　: 検索画面のJavaScript関数文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.6 新規作成 by 橋本
'*            : Rev 23.11.17 No.423 店舗単位の売上比率入力対応  by 鷺山
'************************************************************************
%>
  
  <script Language="JavaScript">
  <!--

  <% Call csFuncIsBlank %>

  //検索ボタン押下時
  function asjOnclickSearch()
  {
    if($("input[name='hidInputChk']").val() == 0)
    {
      asjGetRadioText();
      asjGetSelGyotaiText();
      asjGetSelTenpoText();
      //asjSetCondition();
      $("input[name='hidPhase']").val("<%= P_CON_SEARCH %>");
      $("input[name='hidSearchDispFlg']").val("1");
      $("input[name='hidKensakuOn']").val("1");
      $("#frmSearch").submit();
      //ボタン非表示
      $("#imgSearch").toggle(false);
      $("#imgUpdate").toggle(false);
      $("#imgPageBack").toggle(false);
    }
  }
  
  //検索条件の保存(検索処理時)
  function asjSetCondition()
  {
    csSetCookie("SelectNendo",$("#idFromYear").val());
    csSetCookie("RdoJyoken",$("input[name='rdoJyoken']:checked").val());
    csSetCookie("RdoJyokenName",$("label[for='"+$("input:radio[name='rdoJyoken']:checked").attr("id")+"']").text());
    csSetCookie("SelectGyotai",$("input[name='hidSelGyotaiCd']").val());
    csSetCookie("SelectGyotaiName",$("input[name='hidSelGyotaiName']").val());
    asjGetTenpo();
    csSetCookie("SelTenpoList",$("#selTenpoList").val());
    csSetCookie("SelTenpoName",$("#hidSelTenpoName").val());
    csSetCookie("RdoTanni",$("input[name='rdoTanni']:checked").val());
    csSetCookie("SelectTenpo",$("input[name='hidSelTenpoCd']").val());
  }
  
  //検索条件の保存(月別予算リンク選択時)
  function asjSetConditionForNext()
  {
    var xArrCondition = new Array();
    
    xArrCondition['selNendo']      = csGetCookie("SelectNendo");
    xArrCondition['rdoJyoken']     = csGetCookie("RdoJyoken");
    xArrCondition['rdoTanni']     = csGetCookie("RdoTanni");
    xArrCondition['rdoJyokenName'] = csGetCookie("RdoJyokenName");
    // ★★★ TODO ★★★（分岐が必要なのか）
    if($("input[name='rdoTanni']:checked") = 1) {
        xArrCondition['selGyotaiList'] = csGetCookie("SelectGyotai");
        xArrCondition['selTenpo'] = 0;
    } else {
        xArrCondition['selGyotaiList'] = 0;
        xArrCondition['selTenpo'] = csGetCookie("SelectTenpo");
    }
    xArrCondition['selGyotaiName'] = csGetCookie("SelectGyotaiName");
    xArrCondition['selTenpoList'] = csGetCookie("SelTenpoList");
    xArrCondition['selTenpoName'] = csGetCookie("SelTenpoName");
        
    //ドリルダウン用項目
    xArrCondition['hidDispCount']    = $("input[name='hidDispCount']").val();
    xArrCondition['hidCookieCount']  = $("input[name='hidCookieCount']").val();
    xArrCondition['hidBackflg']      = $("input[name='hidBackflg']").val();
    xArrCondition['hidKensakuOn']    = $("input[name='hidKensakuOn']").val();
    xArrCondition['hidSeniMot']      = $("input[name='hidSeniMot']").val();
    xArrCondition['nextSearchExecuteFlg'] = "1";
    
    csSetCookieDdown(xArrCondition,$("input[name='hidBackflg']").val(),$("input[name='hidCookieCount']").val());
  }

  //店舗設定(画面遷移用)
  function asjGetTenpo()
  {
    var xIdx;
    var xVal;
    var xTmp;
    var xFlg;

    xFlg= 0;
    $.each($("input[name='hidTenpoWk']"),function(xIdx, xVal)
    {
      xTmp = xVal.value.split(":");
      
      if(($("input[name='hidSelGyotaiCd']").val().slice(-4) * 1) == xTmp[3])
      {
        $("#selTenpoList").val(xTmp[0]);
        $("#hidSelTenpoName").val(xTmp[2]);
        xFlg = 1;
        return false;
      }
    });
    if(xFlg == 0)
    {
      $("#selTenpoList").val("ダミー");
      $("#hidSelTenpoName").val("ダミー");
    }
  }
  
  //出力条件変更ボタンクリック処理
  function asjChangeKensakuDisplay()
  {
    if($("input[name='hidInputChk']").val() == 0)
    {
      if($("#divKensaku").css("display") == "none")
      {
        //表示
        $("#divKensaku").show();
        //CLOSEの画像
        $("#imgSearchLayer").attr("src","<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>");
        $("#imgSearchLayer").attr("alt","出力条件を非表示にします");
        $("*[name=hidKensakuDisp]").val(1);
      } else {
        //非表示
        $("#divKensaku").hide();
        //OPENの画像
        $("#imgSearchLayer").attr("src","<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA%>");
        $("#imgSearchLayer").attr("alt","出力条件を表示します");
        $("*[name=hidKensakuDisp]").val(0);
      }
    }
  }

  //リセット
  function asjSearchReset()
  {
      if($("input[name='hidInputChk']").val() == 0)
      {
          //年度
          $("#idFromYear").val($("#hidResetNendo").val());
          //検索条件
          $("#rdoJyoKen" + $("#hidResetRdoJyoken").val()).prop("checked", true);
          //検索単位
          $("input[name=rdoTanni]").val([$("#hidResetRdoTanni").val()]).prop("checked", true);
          //業態
          if($("#hidResetGyotaiCd").val() == "")
          {
              //先頭行を指定
              $("#idGyotaiSelector option:first-child").prop("selected", true);
          } else {
              //選択した業態を指定
              $("#idGyotaiSelector").val($("#hidResetGyotaiCd").val());
          }
      }
  }

  //ラジオボタン選択時
  function asjGetRadioText()
  {
      $("#hidRdoJyoKen").val($("label[for='"+$("input:radio[name='rdoJyoken']:checked").attr("id")+"']").text());
      // ★★★ TODO ★★★（要否確認）
      //$("#hidRdoTanni").val($("label[for='"+$("input:radio[name='rdoTanni']:checked").attr("id")+"']").text());
  }
  
  //業態選択時
  function asjGetSelGyotaiText()
  {
    $("input[name='hidSelGyotaiCd']").val($("#idGyotaiSelector option:selected").val());
    $("input[name='hidSelGyotaiName']").val($("#idGyotaiSelector option:selected").text());
    $("*[name=idFcTenpoSelect_GyotaiInitialValue]").val($("#idGyotaiSelector option:selected").val());
  }

  //店舗選択時
  function asjGetSelTenpoText()
  {
  	// ★★★ TODO ★★★（要否確認）
      $("input[name='hidSelTenpoCd']").val($("#idTenpoSelector option:selected").val());
      $("input[name='hidSelTenpoName']").val($("#idTenpoSelector option:selected").text());
      $("*[name=idFcTenpoSelect_TenpoInitialValue]").val($("#idTenpoSelector option:selected").val());
  }
  
  //対象年度(テキストボックスの場合)入力チェック
  function afjChkNendo()
  {
    //未入力チェック
    if(!csFuncIsBlank(frmSearch.selNendo,"対象年度"))
    {
      document.frmSearch.selNendo.focus();
      document.frmSearch.hidInputChk.value = 1;
      return false;
    }
    //桁数チェック
    if(frmSearch.selNendo.value.length != 4)
    {
      alert(MSG_ERR004);
      document.frmSearch.selNendo.focus();
      document.frmSearch.hidInputChk.value = 1;
      return false;
    }
    //数値チェック
    if(frmSearch.selNendo.value.match(/[^0-9]/g))
    {
      alert(MSG_ERR004);
      document.frmSearch.selNendo.focus();
      document.frmSearch.hidInputChk.value = 1;
      return false;
    }
    //1900～2999範囲チェック
    if(!csjCheckYear())
    {
      document.frmSearch.hidInputChk.value = 1;
      return false;
    }
    document.frmSearch.hidInputChk.value = 0;
    return true;
  }
      
  //検索条件ﾗｼﾞｵﾎﾞﾀﾝ切替時
  function asSetItem() {
      if (frmSearch.hidrdoKensaku.value == "" ){
        frmSearch.hidrdoKensaku.value = csGetCookie("RdoTanni");
      }
      switch (parseInt(frmSearch.hidrdoKensaku.value)) {
          
          //業態名・店舗名の表示切替
          case 1:
              $("#idSelTanniGyotai").show();
              $("#idSelTanniTenpo").hide();
              break;
          case 2:
              $("#idSelTanniGyotai").hide();
              $("#idSelTanniTenpo").show();
              break;
      }
  }
  -->
  </script>
<%
End Sub
%>