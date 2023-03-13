<%
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面JavaScript関数
'*  備考        :
'*  更新履歴    : Rev 11.7.5 新規作成 by 橋本
'*              : Rev 16.3.25  No.16_006 InputNumber追加対応 by 吉村
'*              : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'************************************************************************

Sub asCreateKensakuJavascript()
'************************************************************************
'*  関数名      : Sub asCreateKensakuJavascript()
'*  機能概要    : 検索画面のJavaScript関数文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 11.7.5   新規作成 by 橋本
'*              : Rev 16.3.25  No.16_006 InputNumber追加対応 by 吉村
'************************************************************************
Dim xIdx
Dim xIdy
Dim xTmpData
%>
  
  <script Language="JavaScript">
  <!--
var apInputNumber;

$(function () {
    if (!cfEqDeviceType(G_CON_DEVICE_PC)) {
        <%'数値入力用オブジェクト取得'%>
        apInputNumber = new InputNumber();
    }
});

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
    asjGetSelMenuBumonText();
    asjSetCondition();
    $("#hidYoubi").val($("#Youbi").val());
    $("input[name='hidSearchDispFlg']").val("1");
    $("input[name='hidKensakuOn']").val("1");
    $("input[name='nextSearchExecuteFlg']").val("1");
    $("#frmSearch").submit();
    
    //ボタン非表示
    $("#imgSearch").toggle(false);
    $("#imgUpdate").toggle(false);
    $("#imgPageBack").toggle(false);
  }
  
  //入力ボタン押下時
  function asjChangeInput()
  {
    $("#labelBaikagaku").css("display","none");
    $("#txtBaikagaku").css("display","");
    $("#hidNyuryokuFlg").val("1");
  }
  
  //検索条件の保存(検索ボタン押下時)
  function asjSetCondition()
  {
    csSetCookie("SelectKensu",$("#selKensu").val());
    csSetCookie("SelectYear",$("#idFromYear").val());
    csSetCookie("SelectMonth",$("#selMonth").val());
    csSetCookie("SelectDate",$("#selDate").val());
    csSetCookie("SelectMenuBumon",$("#idMenuBumonSelector option:selected").val());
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
    //表示件数
    $("#selKensu").val($("#hidSelKensu").val());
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
    afjLoadMenuBumonSelect();
    <% Else %>
      //先頭行を指定
      $("#idMenuBumonSelector option:first-child").attr("selected","selected");
    <% End If %>
  }
  
  //店舗選択時
  function asjGetSelTenpoText()
  {
    var xIdx;
    var xLen;
    var xCnt;

    $("#hidSelTenpoCd_KENSAKU").val($("#idTenpoSelector option:selected").val());
    asjGetTenpo();
    asjGetGyotai();
    $("#hidSelTenpoName_KENSAKU").val($("#idTenpoSelector option:selected").text());
    $("*[name=idSelect_Tenpo_InitValue]").val($("#idTenpoSelector option:selected").val());
  }
  
  //店舗取得(メニュー部門リスト用)
  function asjGetTenpo()
  {
    var xIdx;
    var xVal;
    var xTmp;
    
    $.each($("input[name='hidTenpoTbl']"),function(xIdx, xVal)
    {
      xTmp = xVal.value.split(":");
      if($("#hidSelTenpoCd_KENSAKU").val() == xTmp[0])
      {
        $("#hidTenpo_KENSAKU").val(xTmp[1]);
        return false;
      }
    });
  }
  
  //業態取得(メニュー部門リスト用)
  function asjGetGyotai()
  {
    var xIdx;
    var xVal;
    var xTmp;
    
    $.each($("input[name='hidGyotaiTbl']"),function(xIdx, xVal)
    {
      xTmp = xVal.value.split(":");
      if($("#hidTenpo_KENSAKU").val() == xTmp[0])
      {
        $("#hidGyotaiCd").val(xTmp[1]);
        return false;
      }
    });
  }
  
  //メニュー部門選択時
  function asjGetSelMenuBumonText()
  {
    $("#hidSelMenuBumonCd").val($("#idMenuBumonSelector option:selected").val());
    $("#hidSelMenuBumonName_KENSAKU").val($("#idMenuBumonSelector option:selected").text());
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
    if (!afSysDateCompare(document.frmSearch.selYear,document.frmSearch.selMonth,document.frmSearch.selDate))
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
    var xGetuY = $("#hidGatudoy").val();
    var xGetuM = $("#hidGatudoPm").val();
    var xGetuD = $("#hidGatudoPd").val();
    var xGetDate;
    var xSysDate;
    var xTaisyoTo;
    
    //システム月のフォーマット
    xSysDate = xSysYear;
    if (xSysMonth.length == 1)
    {
      xSysDate = xSysDate + "0" + xSysMonth;
    }else{
      xSysDate = xSysDate + xSysMonth;
    }
    
    //システム日のフォーマット
    if (xSysDay.length == 1)
    {
      xSysDate = xSysDate + "0" + xSysDay;
    }else{
      xSysDate = xSysDate + xSysDay;
    }
    
    //月のフォーマット
    xGetDate = xSysYear;
    if (xGetuM.length == 1)
    {
      xGetDate = xGetDate + "0" + xGetuM;
    }else{
      xGetDate = xGetDate + xGetuM;
    }
    
    //日のフォーマット
    if(xGetuD.length == 1)
    {
      xGetDate = xGetDate + "0" + xGetuD;
    }else{
      xGetDate = xGetDate + xGetuD;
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
  
  //対象年(テキストボックスの場合)入力チェック
  function afjChkYear()
  {
    //未入力チェック
    if(!csFuncIsBlank(frmSearch.selYear,"対象年"))
    {
      document.frmSearch.selYear.focus();
      return false;
    }
    //桁数チェック
    if(frmSearch.selYear.value.length != 4)
    {
      alert(MSG_ERR004);
      document.frmSearch.selYear.focus();
      return false;
    }
    //数値チェック
    if(frmSearch.selYear.value.match(/[^0-9]/g))
    {
      alert(MSG_ERR004);
      document.frmSearch.selYear.focus();
      return false;
    }
    //1900～2999範囲チェック
    if(!csjCheckYear())
    {
      return false;
    }
    return true;
  }

  // 前へ選択時
  function asjMovePrevPage()
  {
    $("#hidPageChangeFlg").val(1);
    var xRcdNumber = $("#hidRcdNumber").val();
    asjMovePage(2, xRcdNumber);
  }
  
  // 次へ選択時
  function asjMoveNextPage()
  {
      $("#hidPageChangeFlg").val(1);
      var xRcdNumber = $("#hidRcdNumber").val();
      asjMovePage(1, xRcdNumber);
  }
  
  // ページ指定時
  function asjMoveSelPage(xPage)
  {
      $("#hidPageChangeFlg").val(1);
      var xDispMaxCnt = $("#hidSelKensu").val();
      asjMovePage(1,  xDispMaxCnt * (xPage - 2));
  }
  
  // ページ遷移処理
  function asjMovePage(xHoukou,xRcdNumber)
  {
    //検索ボタン
    $("#imgSearch").hide();
    //更新ボタン
    <% If Not apBlnInputable Then %>
      $("#imgUpdate").hide();
    <% End If %>
    //戻るボタン
    $("#imgPageBack").hide();
    
    // Wait画像表示
    $("#Ajax_divWait").show();
    
    // Ajax処理実行  timeoutの設定は3分
    $.ajaxSetup({timeout:180000, type:"GET"});
    
    $("#divMeisai").load
      ("meisai.asp"
         , {
            selKensu      : $("#hidSelKensu").val()
           ,selYear       : "<%= apStrSelYear %>"
           ,selMonth      : "<%= apStrSelMonth %>"
           ,selDate       : "<%= apStrSelDate %>"
           ,selTenpoList  : $("#idTenpoSelector option:selected").val()
           ,selMenuBmnList: $("#selMenuBmnList").val()
           ,hidMeisaiCnt  : $("#hidMeisaiCnt").val()
           ,hidPhase      : "<%= P_CON_CHANGE %>"
           ,hidKensakuHoukou : xHoukou
           ,hidRcdNumber  : xRcdNumber
           ,hidSessionID  : $("#hidSessionID").val()
           ,hidSysDate    : $("#hidSysDate").val()
           ,hidDate           : $("#hidDate").val()
           ,hidHiSouriage : $("#hidHiSouriage").val()
           ,hidHiJnuriage : $("#hidHiJnuriage").val()
           ,hidHiKei      : $("#hidHiKei").val()
           ,hidKigyoCd    : $("#hidKigyoCd").val()
           ,hidTenpo      : $("#hidTenpo_MEISAI").val()
           ,hidSelTenpoCd : $("#hidSelTenpoCd_MEISAI").val()
           <% If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then %>
           ,hidSelTenpoName : EscapeSJIS($("#idTenpoSelector option:selected").text())
           ,hidSelMenuBumonName : EscapeSJIS($("#hidSelMenuBumonName_MEISAI").val())
           <% End If %>
           ,hidInputable  : $("#hidInputable").val()
           ,hidNyuryokuFlg: $("#hidNyuryokuFlg").val()
           ,hidMenuCnt    : $("#hidMenuCnt").val()
           ,hidDispCount  : $("input[name='hidDispCount']").val()
           ,hidCookieCount: $("input[name='hidCookieCount']").val()
           ,hidSeniMot    : $("input[name='hidSeniMot']").val()
           ,hidNextSearchExecuteFlg  : $("input[name='nextSearchExecuteFlg']").val()
           ,hidStartMode  : $("*[name='hidStartMode']").val()
           ,hidPageChangeFlg : $("#hidPageChangeFlg").val()
           ,hidResetTenpoIdx : $("#hidResetTenpoIdx").val()
           ,hidResetUriage   : $("#hidResetUriage").val()
           <% Dim xIntIdx
              For xIntIdx = 0 To apIntHyojiKensu %>
           ,hidGroupCd<%= xIntIdx %>  : $("input[name='hidGroupCd<%= xIntIdx %>']").val()
           ,hidBumonCd<%= xIntIdx %>  : $("input[name='hidBumonCd<%= xIntIdx %>']").val()
           ,hidMenuCd<%= xIntIdx %>   : $("input[name='hidMenuCd<%= xIntIdx %>']").val()
           ,hidSuryo<%= xIntIdx %>    : $("input[name='hidSuryo<%= xIntIdx %>']").val()
           ,hidBaika<%= xIntIdx %>    : $("input[name='hidBaika<%= xIntIdx %>']").val()
           ,hidGenka<%= xIntIdx %>    : $("input[name='hidGenka<%= xIntIdx %>']").val()
           ,hidBaikaKin<%= xIntIdx %> : $("input[name='hidBaikaKin<%= xIntIdx %>']").val()
           ,hidGenkaKin<%= xIntIdx %> : $("input[name='hidGenkaKin<%= xIntIdx %>']").val()
           <% Next %>
           ,Select_Common_KitenDay : $("#idSelect_Common_KitenDay").val()
         }
         , function(text, status) {asjExecute_CallBack(text, status);}
      );
  }

  function asjExecute_CallBack(text, status)
  {
    //セッションチェック
    if(!csSessionCheck_Ajax(text))
    {
     return;
    }
    
    // Wait画像非表示
    $("#Ajax_divWait").hide();
    
    if(status == "success")
    {
      // 通信成功
    } else if (status == "timeout") {
      // タイムアウト
      asjSetTimeOutHtml();
    } else {
      // 通信失敗
      alert(MSG_ERR010);
    }
  }

  //メニュー部門セレクト用 
  var agMenuBumonSelect_Mode         = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
  var agMenuBumonSelect_LogonKigyoCd = "";           // ﾛｸﾞｵﾝ企業CD
  var agMenuBumonSelect_LogonUserId  = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
  var agMenuBumonSelect_KitenDay     = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
  var agMenuBumonSelect_TenpoKbn     = "0";          // 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
  var agMenuBumonSelect_InitValue    = "0";          // 初期選択店舗ｲﾝﾃﾞｯｸｽ
  var agMenuBumonSelect_FlagNoSelect = "1";          // 選択無し表示ﾌﾗｸﾞ(0:表示しない 1:表示する)
  var agMenuBumonSelect_FormId       = "";           // フォーム名
  var agMenuBumonSelect_CoupledFlag  = false;         // 連動フラグ
  var agMenuBumonSelect_InitFlag     = true;         // 初期表示フラグ
  var agMenuBumonSelect_DisabledFlag = false;        // 不活性フラグ


  $(function(){

    // 指定値を取得
    if ($("#idMenuBumonSelector").size() != 0)
    {
        if($("#idSelect_Common_Mode").size()         != 0)
        {
          agMenuBumonSelect_Mode         = $("#idSelect_Common_Mode").val();
        }
        if($("#idSelect_Common_LogonKigyoCd").size() != 0)
        {
          agMenuBumonSelect_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();
        }
        if($("#idSelect_Common_LogonUserId").size()  != 0)
        {
          agMenuBumonSelect_LogonUserId  = $("#idSelect_Common_LogonUserId").val();
        }
        if($("#idSelect_Common_KitenDay").size()     != 0)
        {
          agMenuBumonSelect_KitenDay     = $("#idSelect_Common_KitenDay").val();
        }
        if($("#idSelect_Common_TenpoKubun").size()   != 0){
          agMenuBumonSelect_TenpoKbn     = $("#idSelect_Common_TenpoKubun").val();
        }
        if($("#idSelect_Common_FormId").size()       != 0){
          agMenuBumonSelect_FormId       = $("#idSelect_Common_FormId").val();
        }
        if($("#idSelect_MenuBumon_InitValue").size()     != 0)
        {
          agMenuBumonSelect_InitValue    = $("#idSelect_MenuBumon_InitValue").val();
        }
        if($("#idSelect_MenuBumon_FlagNoSelect").size()  != 0){
          agMenuBumonSelect_FlagNoSelect = $("#idSelect_MenuBumon_FlagNoSelect").val();
        }
    }
    
    <% If SESSION("Wk_ComType") = "3" Then %>
    // 親セレクトボックスとの連動を設定
    agMenuBumonSelect_CoupledFlag = true;
    $("#idTenpoSelector").change(function(){
       afjLoadMenuBumonSelect();
    })
    <% Else %>
      afjLoadMenuBumonSelect();
    <% End If %>
  })

  // メニューグループセレクトの再読込み
  function afjLoadMenuBumonSelect()
  {
    var xKigyoCd;
    var xTenpoCd;
    var xGyotaiCd;
    
    // メニュー部門セレクトが存在しない場合は処理を行わない
    if($("#idMenuBumonSelector").size() == 0)
    {
      return;
    }
    
    // SELECTタグではない場合は処理を行わない
    if($("#idMenuBumonSelector")[0].nodeName.toLowerCase() != "select")
    {
      return;
    }
    
    // メニュー部門セレクト無効化
    agMenuBumonSelect_DisabledFlag = $("#idMenuBumonSelector").attr("disabled");
    $("#idMenuBumonSelector").attr("disabled", "disabled");

    // 選択企業CD取得
    xSelKigyoCd = <%= apLngKigyoCd %>
        
    // 選択店舗表示順
    <%If Session("Wk_ComType") = "3" Then %>
    xTenpoCd = $("#idTenpoSelector option:selected").val();
    <% Else %>
    xTenpoCd = "<%= apIntSelTenpoCd %>";
    <% End If %>
    
    //業態取得
    xGyotaiCd = $("#hidGyotaiCd").val();
    
    // Ajax処理実施
    $.ajaxSetup({timeout:10000, type:"GET"});
    
    $("#idMenuBumonSelector").load
        ("MenuBumonSelect_ajax.asp"
         , {  hidMode             : agMenuBumonSelect_Mode
            , hidLogonKigyoCd : agMenuBumonSelect_LogonKigyoCd
            , hidLogonId      : agMenuBumonSelect_LogonUserId
            , hidKintnDay     : agMenuBumonSelect_KitenDay
            , hidTenpoKbn     : agMenuBumonSelect_TenpoKbn
            , hidInitSelected : agMenuBumonSelect_InitValue
            , hidFlagNoSelect : agMenuBumonSelect_FlagNoSelect
            , hidSelKigyoCd   : xSelKigyoCd
            , hidSelTenpoCd   : xTenpoCd
            , hidGyotaiCd     : xGyotaiCd
            , hidTenpo        : $("#hidTenpo_KENSAKU").val()
            }
           , function(text, status) {afjLoadMenuBumonSelect_CallBack(text, status);}
       );
  }

  // メニューグループセレクトの再読込み(コールバック)
  function afjLoadMenuBumonSelect_CallBack(text, status)
  {
    if(status == "success")
    {
      // メニューグループセレクト無効化解除
      if (agMenuBumonSelect_DisabledFlag == false)
      {
        $("#idMenuBumonSelector").removeAttr("disabled");
      }
      // メニュー部門セレクト変更イベント
      $("#idMenuBumonSelector").trigger("change");
      // 初期設定値をクリア
      agMenuBumonSelect_InitValue = "";
    }
  }
  
  -->
  </script>
<%
End Sub
%>