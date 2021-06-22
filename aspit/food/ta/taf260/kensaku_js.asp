<%
'************************************************************************
'*  ファイル名　  : kensaku_js.asp
'*  機能概要　　　: 検索画面JavaScript関数
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.6.24 新規作成 by 橋本
'*                : Rev 21.6.22  No.256 月別売上予算入力(help-6774) by 鈴木
'************************************************************************

Sub asCreateKensakuJavascript()
'************************************************************************
'*  関数名　　: Sub asCreateKensakuJavascript()
'*  機能概要　: 検索画面のJavaScript関数文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.24 新規作成 by 橋本
'************************************************************************
%>
  
  <script Language="JavaScript">
  <!--
  
  <% Call csFuncIsBlank %>

  //検索条件の保存(検索処理時)
  function asjSetCondition()
  {
  	csSetCookie("SelectNendo",$("#idFromYear").val());
  	csSetCookie("SelectMonth",$("#selMonth").val());
    csSetCookie("RdoJyoken",$("input[name='rdoJyoken']:checked").val());
    csSetCookie("RdoJyokenName",$("label[for='"+$("input:radio[name='rdoJyoken']:checked").attr("id")+"']").text());
  	//本部ログインの場合
    <% If Trim(Session("Wk_ComType")) = CON_HONBU Then %>
    csSetCookie("SelectTenpoList","<%= apStrSelTenpo %>");
    csSetCookie("SelectTenpoName","<%= apStrSelTenpoName %>");
  	<% End If %>
  }
  
  //検索条件の保存(月別予算リンク選択時)
  function asjSetConditionForNext()
  {
    var xArrCondition = new Array();
  	
  	xArrCondition['selNendo']      = "<%= apIntTaisyoNendo %>"
  	xArrCondition['year']          = csGetCookie("SelectNendo");
  	xArrCondition['selMonth']      = csGetCookie("SelectMonth");
    xArrCondition['rdoJyoken']     = csGetCookie("RdoJyoken");
    xArrCondition['rdoJyokenName'] = csGetCookie("RdoJyokenName");
  	//本部ログインの場合
    <% If Trim(Session("Wk_ComType")) = CON_HONBU Then %>
  	xArrCondition['selTenpoList']  = csGetCookie("SelectTenpoList");
  	xArrCondition['selTenpoName']  = csGetCookie("SelectTenpoName");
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
  	  if($("#divKensaku").css("display") == "none")
  	  {
  	  	//表示させる
  	  	$("#divKensaku").show();
  	  	//画像はCLOSEの画像に
  	  	$("#imgSearchLayer").attr("src","<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>");
  	  	$("#imgSearchLayer").attr("alt","出力条件を非表示にします");
  	  	$("*[name=hidKensakuDisp]").val(1);
  	  } else {
  	  	//非表示にする
  	  	$("#divKensaku").hide();
  	  	//画像はOPENの画像に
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
      //年
      $("#idFromYear").val($("#hidResetNendo").val());
      //月度
      $("#selMonth").val($("#hidResetMonth").val());
      //検索条件
      $("#rdoJyoKen" + $("#hidResetRdoJyoken").val()).attr("checked", true);
      <% If Session("PROCID") = "TAF260" And Trim(Session("Wk_ComType")) = CON_HONBU Then %>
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

  //企業(R)選択時
  function asjGetSelKigyoText()
  {
    $("#hidSelKigyoName").val($("#idKigyoSelector option:selected").text());
    $("*[name=idSelect_Kigyo_InitValue]").val($("#idKigyoSelector option:selected").val());
  }
  
  //店舗選択時
  function asjGetSelTenpoText()
  {
    // 本部ログインの場合
      <% If Trim(Session("Wk_ComType")) = CON_HONBU Then %>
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