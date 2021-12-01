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
'************************************************************************
%>
  
  <script Language="JavaScript">
  <!--
  
  //アップロードボタン押下時
  function asjOnclickUpLoad()
  {
    if($("input[name='hidInputChk']").val() == 0)
	{
	  //更新ボタンが表示されている場合
	  <% If apStrPhase <> "" AND apStrPhase <> P_CON_UPDATE And apStrPhase <> P_CON_UPLOAD Then %>
	  if(confirm(MSG_COMF010))
	  {
	    document.frmChange.hidPhase.value = "<%= P_CON_UPLOAD %>"
	    $("#frmChange").submit();
	  } else {
	    return false;
	  }
	  <% Else %>
	    document.frmChange.hidPhase.value = "<%= P_CON_UPLOAD %>"
	    $("#frmChange").submit();
	  <% End If %>
	  //ボタン非表示
      $("#imgSearch").toggle(false);
      $("#imgUpdate").toggle(false);
      $("#imgPageBack").toggle(false);
      $("#imgSearchAgain").toggle(false);
      $("#imgFileDL").toggle(false);
      $("#imgUpLoad").toggle(false);
	}
  }
  
  //ファイルレイアウトDLボタン押下時
  function asjOnclickDownLoad()
  {
  　document.frmChange.hidPhase.value = "<%= P_CON_DOWNLOAD %>"
    $("#frmChange").submit();
  }
  
  //再検索ボタン押下時
  function asjOnclickSearchAgain()
  {
    document.frmChange.hidPhase.value = ""
    $("#frmChange").submit();
    //ボタン非表示
    $("#imgPageBack").toggle(false);
    $("#imgSearchAgain").toggle(false);
    $("#imgFileDL").toggle(false);
    $("#imgUpLoad").toggle(false);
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
  	  <% If Session("Wk_ComType") = "3" Then %>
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
      $("#imgSearchAgain").toggle(false);
      $("#imgFileDL").toggle(false);
      $("#imgUpLoad").toggle(false);
  	}
  }
  
  -->
  </script>
<%
End Sub
%> 