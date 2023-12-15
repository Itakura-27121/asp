<%
'************************************************************************
'*  ファイル名　  : kensaku_js.asp
'*  機能概要　　　: 検索画面JavaScript関数
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.6.13 新規作成 by 橋本
'*                : Rev 21.6.22  No.256 月別売上予算入力(help-6774) by 鈴木
'*                : Rev 23.11.17 V2A9-423 店舗単位の売上比率入力対応  by 鷺山
'************************************************************************

Sub asCreateKensakuJavascript()
'************************************************************************
'*  関数名　　: Sub asCreateKensakuJavascript()
'*  機能概要　: 検索画面のJavaScript関数文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.13 新規作成 by 橋本
'*            : Rev 23.11.17 V2A9-423 店舗単位の売上比率入力対応  by 鷺山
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
      asjGetSelTenpoText();
      //asjSetCondition();
      $("input[name='hidSearchDispFlg']").val("1");
      $("input[name='hidPhase']").val("<%= P_CON_SEARCH %>");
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
    csSetCookie("RdoJyokenCode",$("input[name='rdoJyoken']:checked").val());
    csSetCookie("RdoJyokenName",$("label[for='"+$("input:radio[name='rdoJyoken']:checked").attr("id")+"']").text());
    csSetCookie("SelectTenpo",$("#hidSelTenpoIdx").val());
    //本部の場合 
    <% If Session("Wk_ComType") = "3" Then %>
    csSetCookie("SelectTenpoList","<%= apStrSelTenpo %>");
    csSetCookie("SelectTenpoName","<%= apStrSelTenpoName %>");
    asjGetGyotai();
    <% End If %>
  }
  
  //業態設定(画面遷移用)
  function asjGetGyotai(){
    var xIdx;
    var xVal;
    var xTmp;
    $.each($("input[name='hidTenpoWk']"),function(xIdx, xVal)
    {
      xTmp = xVal.value.split(":");
      if(($("input[name='hidSelTenpoCd']").val() * 1) == xTmp[0])
      {
        $("#selGyotaiList").val(("0000" + "<%= apLngKigyoCd %>").slice(-8) + (("0000" + xTmp[3]).slice(-4)));
        return false;
      }
    });
  }
  
  //検索条件の保存(月別比率、月リンク選択時)
  function asjSetConditionForNext(xRow)
  {
    var xArrCondition = new Array();
    
    if(xRow <= 11)
    {
      csSetCookie("Year",frmMeisai.hidNengetudo[xRow].value.slice(0,4));
      csSetCookie("SelectMonth",frmMeisai.hidNengetudo[xRow].value.slice(5));
      xArrCondition['year']      = csGetCookie("Year");
      xArrCondition['selMonth']  = csGetCookie("SelectMonth");
      $("input[name='year']").val(frmMeisai.hidNengetudo[xRow].value.slice(0,4));
      $("input[name='selMonth']").val(frmMeisai.hidNengetudo[xRow].value.slice(5));
    }

    xArrCondition['selNendo']      = csGetCookie("SelectNendo");
    xArrCondition['rdoJyoken']     = csGetCookie("RdoJyokenCode");
    xArrCondition['rdoJyokenName'] = csGetCookie("RdoJyokenName");
    xArrCondition['selGyotaiList'] = $("#selGyotaiList").val();
    xArrCondition['selGyotaiName'] = "<%= apSTrGyotaiName %>";

    //本部ログインの場合
    <% If Session("Wk_ComType") = "3" Then %>
    xArrCondition['selTenpoList'] = csGetCookie("SelectTenpoList");
    xArrCondition['selTenpoName'] = csGetCookie("SelectTenpoName");
    <% End If %>
    
    //ドリルダウン用項目
    xArrCondition['hidDispCount']    = $("input[name='hidDispCount']").val();
    xArrCondition['hidCookieCount']  = $("input[name='hidCookieCount']").val();
    xArrCondition['hidBackflg']      = $("input[name='hidBackflg']").val();
    xArrCondition['hidKensakuOn']    = $("input[name='hidKensakuOn']").val();
    xArrCondition['hidSeniMot']      = $("input[name='hidSeniMot']").val();
    xArrCondition['nextSearchExecuteFlg'] = "1";
    
    //画面遷移用Cookie保存
    csSetCookieDdown(xArrCondition,$("input[name='hidBackflg']").val(),$("input[name='hidCookieCount']").val());
  }

  //出力条件変更ボタンクリック処理
  function asjChangeKensakuDisplay()
  {
    if($("input[name='hidInputChk']").val() == 0)
    {
      if($("#divKensaku").css("display") == "none"){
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
      $("#rdoJyoKen" + $("#hidResetRdoJyoken").val()).attr("checked", true);
      <% If Session("Wk_ComType") = "3" Then %>
      //店舗
      if($("#hidResetTenpoIdx").val() == "")
      {
        //先頭行を指定
        $("#idTenpoSelector option:first-child").attr("selected","selected");
      } else {
        //選択した業態を指定
        $("#idTenpoSelector").val($("#hidResetTenpoIdx").val());
      }
      <% End If %>
    }
  }

  //ラジオボタン選択時
  function asjGetRadioText()
  {
    $("#hidRdoJyoKen").val($("label[for='"+$("input:radio[name='rdoJyoken']:checked").attr("id")+"']").text());
  }

  //店舗選択時
  function asjGetSelTenpoText()
  {
    // 本部ログインの場合
    <% If Session("Wk_ComType") = "3" Then %>
      $("#hidSelTenpoCd").val($("#idTenpoSelector option:selected").val());
      $("#hidSelTenpoName").val($("#idTenpoSelector option:selected").text());
      $("*[name=idFcTenpoSelect_TenpoInitialValue]").val($("#idTenpoSelector option:selected").val());
    <% End If %>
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
  -->
</script>
<%
End Sub
%>