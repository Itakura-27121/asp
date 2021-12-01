<%
'************************************************************************
'*  ファイル名　  : upload_js.asp
'*  機能概要　　　: アップロード画面JavaScript関数
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.8.9 新規作成 by 橋本
'************************************************************************

Sub asCreateUpLoadJavascript()
'************************************************************************
'*  関数名　　: Sub asCreateUpLoadJavascript()
'*  機能概要　: アップロード画面のJavaScript関数文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.8.9 新規作成 by 橋本
'************************************************************************
%>

  <script Language="JavaScript">
  <!--
  
  <% Call csFuncIsBlank %>
  
  //入力チェック
  function asjUpLoadCheck()
  {
    var xFileName;
    //未入力チェック
    if(!csFuncIsBlank(frmUpLoad.upLoadFile,"ファイル名"))
    {
      return false;
    }
    //ファイル名が「yosan.csv」であること
    xFileName = $("#upLoadFile").val().substring($("#upLoadFile").val().lastIndexOf("\\")+1, $("#upLoadFile").val().length);
    
    if(xFileName != "yosan.csv")
    {
      alert("ファイル名が<yosan.csv>ではありません");
      return false;
    }
    //チェックOK
    $("#frmUpLoad").submit();
    //ボタン非表示
    $("#imgPageBack").toggle(false);
    $("#imgSearchAgain").toggle(false);
    $("#imgFileDL").toggle(false);
    $("#imgUpLoad").toggle(false);
  }
  
  //リセットボタン押下時
  function asjUpLoadReset()
  {
    frmUpLoad.reset();
  }
  -->
  </script>
<%
End Sub
%>