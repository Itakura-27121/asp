<%
'************************************************************************
'*  ファイル名　  : command_js.asp
'*  機能概要　　　: コマンド画面JavaScript関数
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.8.9 新規作成 by 橋本
'************************************************************************

Sub asCreateCommandJavascript()
'************************************************************************
'*  関数名　　: Sub asCreateCommandJavascript()
'*  機能概要　: コマンド画面のJavaScript関数文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.8.9 新規作成 by 橋本
'*	          : Rev 18.4.11 No.17_016 売上データアップロード(s-582) by 矢俣
'************************************************************************
%>
  
  <script Language="JavaScript">
  <!--
  var apWindowTAFC20;
  //売上アップロード遷移ボタン押下時
      function asjOnclickGotoTAFC20()
  {
    if($("input[name='hidInputChk']").val() == 0)
    {         
     <% Select Case Cstr(apStrStartMode) %>
     <% Case "0","" %>
         <% If apStrPhase <> "" AND apStrPhase <> P_CON_UPDATE Then %>
         //更新ボタンが表示されている場合
             if(confirm(MSG_COMF010))
             {
                 $("#frmGoToTAFC20").submit();
             } else {
                 return false;
             }
         <% Else %>
             $("#frmGoToTAFC20").submit();
         <% End If %>
         //ボタン非表示
         $("#imgSearch").toggle(false);
         $("#imgUpdate").toggle(false);
         $("#imgPageBack").toggle(false);
         $("#imgGotoTAFC20").toggle(false);
     <% Case Else %>
     //遷移元がポータルから時はポップアップ表示
     asPopupFunction();
     <% End Select %>
	}
   }
  
  
  //再検索ボタン押下時
  function asjOnclickSearchAgain()
  {
    document.frmChange.hidPhase.value = ""
    $("#frmChange").submit();
    //ボタン非表示
    $("#imgPageBack").toggle(false);
    $("#imgGotoTAFC20").toggle(false);
  }
  //検索ボタン押下時
  function asjOnclickSearch()
  {
    if($("input[name='hidInputChk']").val() == 0)
	{
	  $("#hidSelNendo").val($("#idFromYear").val());
  	  asjGetRadioText();
  	  //FCジー企業ログインの場合
  	  <% If Session("PROCID") = "TAF261" Then %>
  	  asjGetSelKigyoText();
  	  <% End If %>
  	  //本部ログインの場合
  	  <% If Trim(Session("Wk_ComType")) = CON_HONBU Then %>
  	  asjGetSelTenpoText();
  	  <% End If %>
  	  //asjSetCondition();
  	  $("input[name='hidPhase']").val("<%= P_CON_SEARCH %>");
  	  $("input[name='hidSearchDispFlg']").val("1");
  	  $("input[name='hidKensakuOn']").val("1");
  	  $("#frmSearch").submit();
  	  //ボタン非表示
      $("#imgSearch").toggle(false);
      $("#imgUpdate").toggle(false);
      $("#imgPageBack").toggle(false);
      $("#imgGotoTAFC20").toggle(false);
  	}
  }

<%'
  '************************************************************************
  '*  JS関数名    : asPopupFuntion
  '*  機能概要    : tafc20をポップアップ表示する
  '*  引数        : 
  '*  備考        : 
  '*	          : Rev 18.4.11 No.17_016 売上データアップロード(s-582) by 矢俣
  '************************************************************************
  %>
  function asPopupFunction(){     
      if (apWindowTAFC20 != null && !apWindowTAFC20.closed) {
          apWindowTAFC20.close();
      }
      apWindowtafc20
      = window.open("../../../food/common_t/vbs_null.asp"
					, "WindowTAFC20"
					, "toolbar=no,menubar=no,location=no,scrollbars=yes,status=yes,resizable=yes");
      document.formPopupTAFC20.submit();
  }
  
  -->
  </script>
<%
End Sub
%> 