<%
'************************************************************************
'*  ファイル名　  : kensaku_js.asp
'*  機能概要　　　: 検索画面JavaScript関数
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.7.27 新規作成 by 橋本
'************************************************************************

Sub asCreateKensakuJavascript()
'************************************************************************
'*  関数名　　: Sub asCreateKensakuJavascript()
'*  機能概要　: 検索画面のJavaScript関数文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.7.27 新規作成 by 橋本
'************************************************************************
Dim xIdx
Dim xIdy
Dim xTmpData
%>
  
  <script Language="JavaScript">
  <!--

  <% Call csFuncIsBlank %> 
  
  //ブラウザの戻るボタンを無効化
  history.forward();

  //検索ボタン押下時
  function asjOnclickSearch()
  {
  　<% If Trim(CStr(Session("ComType"))) = CON_ASPIT Then %>
    if(!afjChkYear())
    {
      return false;
    }
    <% End If %>
    if(!afjTaisyobiChk())
    {
      return false;
    }
    $("input[name='hidPhase']").val("<%= P_CON_SEARCH %>");
    //本部ログイン時
    <% If Session("Wk_ComType") = "3" Then %>
    asjGetSelTenpoText();
    <% End If %>
    asjSetCondition();
    $("input[name='hidSearchDispFlg']").val("1");
    $("input[name='hidKensakuOn']").val("1");
    $("input[name='nextSearchExecuteFlg']").val("0");
    $("#frmSearch").submit();
    //ボタン非表示
    $("#imgSearch").toggle(false);
    $("#imgUpdate").toggle(false);
    $("#imgPageBack").toggle(false);
  }
  
  //検索条件の保存(検索ボタン押下時)
  function asjSetCondition()
  {
    csSetCookie("SelectYear",$("#idFromYear").val());
    csSetCookie("SelectMonth",$("#selMonth").val());
    csSetCookie("SelectDate",$("#selDate").val());
    //本部ログイン時
    <% If Session("Wk_ComType") = "3" Then %>
    csSetCookie("SelectTenpo",$("#idTenpoSelector option:selected").val());
    <% End If %>
  }

  //出力条件変更ボタンクリック処理
  function asjChangeKensakuDisplay()
  {
    if ($("#divKensaku").css("display") == "none")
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

  //リセット
  function asjSearchReset()
  {
    //売上日
    $("#idFromYear").val($("#hidResetYear").val());
    $("#selMonth").val($("#hidResetMonth").val());
    $("#selDate").val($("#hidResetDay").val());
    afjGetYoubi();
    
    <% If Session("Wk_ComType") = "3" Then %>
    //店舗
    if($("#hidResetTenpoIdx").val() == "")
    {
      //先頭行を指定
      $("#idTenpoSelector option:first-child").attr("selected","selected");
    }else{
      //選択した店舗を指定
      $("#idTenpoSelector").val($("#hidResetTenpoIdx").val());
    }
    <% End If %>
  }
  
  //店舗選択時
  function asjGetSelTenpoText()
  {
    var xIdx;
    var xLen;
    var xCnt;
    
    $("#hidSelTenpoCd").val($("#idTenpoSelector option:selected").val());
    $("#hidSelTenpoName").val($("#idTenpoSelector option:selected").text());
    $("*[name=idSelect_Tenpo_InitValue]").val($("#idTenpoSelector option:selected").val());
  }

  //曜日名表示
  function afjGetYoubi()
  {
    <% csGetDayname "document.frmSearch.selYear","document.frmSearch.selMonth","document.frmSearch.selDate","selYoubi" %>
    return true;
  }
  
  //売上日チェック
  function afjTaisyobiChk()
  {
    //システム日付以降はエラー
    if(!afSysDateCompare(document.frmSearch.selYear,document.frmSearch.selMonth,document.frmSearch.selDate))
    {
      return false;
    }
    <% csChkDate "frmSearch.selYear","frmSearch.selMonth","frmSearch.selDate" %>   
    return true;
  }
  
  //システム日付大小比較チェック
  function afSysDateCompare(xYear,xMonth,xDay)
  {
    var xSysYear = $("#hidSysYear").val();
    var xSysMonth = $("#hidSysMonth").val();
    var xSysDay = $("#hidSysDay").val();
    var xGetDate;
    var xSysDate;
    var xTaisyoTo;
    
    //システム月のフォーマット
    xSysDate = xSysYear;
    if(xSysMonth.length == 1)
    {
      xSysDate = xSysDate + "0" + xSysMonth;
    }else{
      xSysDate = xSysDate + xSysMonth;
    }
    
    //システム日のフォーマット
    if(xSysDay.length == 1)
    {
      xSysDate = xSysDate + "0" + xSysDay;
    }else{
      xSysDate = xSysDate + xSysDay;
    }
    
    //対象月TOのフォーマット
    xTaisyo = xYear.value;
    if(xMonth.value.length == 1)
    {
      xTaisyo = xTaisyo + "0" + xMonth.value;
    } else {
      xTaisyo = xTaisyo + xMonth.value;
    }
    
    //対象日TOのフォーマット
    if(xDay.value.length == 1)
    {
      xTaisyo = xTaisyo + "0" + xDay.value;
    }else{
      xTaisyo = xTaisyo + xDay.value;
    }

    //大小比較
    if(eval(xTaisyo) > eval(xSysDate))
    {
      alert(MSG_ERR009);
      return false;
    }
    return true;
  }
  
  //対象年度(テキストボックスの場合)入力チェック
  function afjChkYear()
  {
    //未入力チェック
    if(!csFuncIsBlank(frmSearch.selYear,"対象年"))
    {
      $("#idFromYear").focus();
      return false;
    }
    //桁数チェック
    if($("#idFromYear").val().length != 4)
    {
      alert(MSG_ERR004);
      $("#idFromYear").focus();
      return false;
    }
    //数値チェック
    if($("#idFromYear").val().match(/[^0-9]/g))
    {
      alert(MSG_ERR004);
      $("#idFromYear").focus();
      return false;
    }
    //1900～2999範囲チェック
    if(!csjCheckYear())
    {
      return false;
    }
    return true;
  }
  
  -->
  </script>
<%
End Sub
%>