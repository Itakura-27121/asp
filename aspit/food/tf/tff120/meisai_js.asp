<%
'************************************************************************
'*  ファイル名　  : meisai_js.asp
'*  機能概要　　　: 明細画面JavaScript関数
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.12.19 新規作成 by 井上
'*                : Rev 22.5.10 【保守対応】V2A9-373_小口現金伝票入力の挙動について(help-7636)  by 川上
'************************************************************************

Sub asCreateMeisaiJavascript()
'************************************************************************
'*  関数名　　: Sub asCreateMeisaiJavascript()
'*  機能概要　: 明細画面JavaScript関数の作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.12.19 新規作成 by 井上
'************************************************************************
  Call cfChgNumToStr
  Call cfFmtPoint      %>
  
  <script Language="JavaScript">
  <!--

  //一括入金変更時
  function csjHaneiChange(vElement)
  {
    //カンマ編集する
	vElement.value = cfNumericToCommaString(vElement.value);
	return true;
  }

  //反映ボタン押下時
  function asjOnclickHanei()
  {
	//今回入金額にセット
	$('input[name=txtKonkai]').each(function(i, elem){
	  var jNum = $("#idtxtIkkatsu").val();	  
	  elem.value = jNum;
	  asjSetKingaku(elem,i);
	})
  }

  //今回入金額入力チェック
  function csjNyukinCheck(vElement,vid)
  {
    //必須チェック
    if (vid==-1 && vElement.value==""){
	  alert("一括入金を入力してください");
	  vElement.focus();
	  return false;
    }
    
    var jBack = cfNumericToCommaString(vElement.value);
      
	//カンマをはずす
	if (cfValidateComma(vElement)==false){
	  vElement.value = jBack;
	  return false;
	}
	//数値チェック
	if (cfValidateIsNumeric2(vElement, 6, 0)==false){
	  vElement.value = "";
	  return false;
	}
	//マイナスチェック
	if (cfValidateMinus(vElement)==false){
	  vElement.value = "";
	  return false;
	}
	if (vid!=-1){
      $("#idhidNyukin_" + vid).val(vElement.value);
    }
    //カンマ編集する
	vElement.value = cfNumericToCommaString(vElement.value);
	return true;
  }

  //入金後残額再計算処理
  function asjSetKingaku(vElement,vid)
  {
    var jBack = cfNumericToCommaString(vElement.value);
    var jNum;
	//カンマをはずす
	if (cfValidateComma(vElement)==false){
	  vElement.value = jBack;
	  return;
	}
	if (isNaN(parseInt($("#idtxtKonkai_" + vid).val()))){
	  jNum = parseInt($("#idhidNyukinmae_" + vid).val());	
	}else{
	  jNum = parseInt($("#idhidNyukinmae_" + vid).val()) + parseInt($("#idtxtKonkai_" + vid).val());
	}
	$("#idlblNyukingo_" + vid).html(cfChgNumToStr(String(jNum),1));
	$("#idhidNyukingo_" + vid).val(cfChgNumToStr(String(jNum),1));
	//カンマ編集する
	vElement.value = cfNumericToCommaString(vElement.value);
  }

  //更新ボタン押下時
  function asjOnclickUpdate()
  {    
    //入力チェック
    if (csjChkUpdate()==false){
		return;
	}
	
    if(confirm(MSG_COMF002))
    {
      $("#idhidPhase").val("<%= P_CON_UPDATE %>");
      $("#imgSearch").toggle();
      $("#imgUpdate").toggle();
      
      frmMeisai.submit();
    }
  }
  
  //更新時入力チェック
  function csjChkUpdate()
  {
	var jFlag;
	jFlag = true;
	
    //今回入金額入力チェック
	$('input[name=txtKonkai]').each(function(i, elem){
	  if (csjNyukinCheck(elem,i)==false){
	    jFlag = false;
	    return false;
	  }
	})
	
	if (jFlag==false){return false;}
	
	//今回入金額最大値チェック
	$('input[name=hidNyukingo]').each(function(i, elem){
      var jBack = cfNumericToCommaString(elem.value);
	  //カンマをはずす
	  if (cfValidateComma(elem)==false){
	    elem.value = jBack;
	    jFlag = false;
	    return false;
	  }
	  if (parseInt(elem.value) > 99999999){
	    alert("入金後残高が99,999,999を越えています");
	    elem.value = jBack;
	    $("#idtxtKonkai_" + i).focus();
	    jFlag = false;
	    return false;
	  }
      //カンマ編集する
	  elem.value = cfNumericToCommaString(elem.value);
	})

	return jFlag;
  }
  -->
  </script>
<%
End Sub
%>