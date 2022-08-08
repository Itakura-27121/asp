<%
'************************************************************************
'*  ファイル名  : meisai_js.asp
'*  機能概要    : 明細画面JavaScript関数
'*  備考        :
'*  更新履歴    : Rev 11.6.10 新規作成 by 橋本
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No11&21&23 by 吉村
'*              : Rev 22.7.7  V2A9-301 iOS15・iPadOS15対応(s-1139) by 村山
'************************************************************************

Sub asCreateMeisaiJavascript()
'************************************************************************
'*  関数名      : Sub asCreateMeisaiJavascript()
'*  機能概要    : 明細画面JavaScript関数の作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 11.6.10 新規作成 by 橋本
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No11&21&23 by 吉村
'*              : Rev 22.7.7  V2A9-301 iOS15・iPadOS15対応(s-1139) by 村山
'************************************************************************
	Call cfChgStrToNum
  Call cfChgNumToStr
  Call cfFmtPoint
  Call cfFormatNumber %>
  
  <script Language="JavaScript">
  <!--

  <% Call csFuncToHankaku %>
  
  //Enterキーでフォーカス移動(PCのみ)
  $(document).bind("keydown",
  function (e)
  {
    if(cfEqDeviceType(G_CON_DEVICE_PC))
    {
      if(cfIsKeyPressEnter(event))
      {
        //当年平均売上金額でEnterが押された場合
        if((event.srcElement.id).indexOf("txtUriage_This") != -1)
        {
          var xIdx = (event.srcElement.id).slice(14);
          //最後の行かどうか？
          if(xIdx == 6)
          {
            //1行目へフォーカス移動
            document.getElementById("txtUriage_This0").focus();
          } else {
            document.getElementById("txtUriage_This" + (+xIdx+1)).focus();
          }
        }
      }
    }
  });
  
  // 更新ボタン押下時
  function asjOnclickUpdate()
  {
    if(document.frmSearch.hidInputChk.value == 0 && document.frmMeisai.hidInputChk.value == 0)
    {
  	  if (confirm(MSG_COMF003)){
  	    $("input[name='hidKensakuOn']").val("1");
  	  	$("#imgUpdate").toggle();
  	  	$("#frmMeisai").submit();
  	  	//ボタン非表示
        $("#imgSearch").toggle(false);
        $("#imgUpdate").toggle(false);
        $("#imgPageBack").toggle(false);
  	  }
  	}
  }
  
  //日別売上予算入力リンク選択時
  function asjLinkClick(xLinkURL)
  {
    if(document.frmSearch.hidInputChk.value == 0 && document.frmMeisai.hidInputChk.value == 0)
    {
      //asjGetTenpo();
      asjSetConditionForNext();
	  if(xLinkURL=='2') {		//日別遷移
      $("#frmSearch").attr("action","../taf260/default.asp");
	  }
      /* taf264は廃止機能に(2022/07/07)
	  if(xLinkURL=='3') {		//日別値引遷移
      $("#frmSearch").attr("action","../taf264/default.asp");
	  }
      */
      $("input[name='hidSearchDispFlg']").val("1");
      $("input[name='hidPhase']").val("TAF270");
      $("#frmSearch").submit();
    }
  }
  
  // 当年平均売上よりポインタを失った時の処理
  function afjUriage_ThisProc(xRow)
  {
    var xIdx;
    var xLen;
    var xStr;

  	//未入力の場合は0を設定
  	if(document.frmMeisai.txtUriage_This[xRow].value == "")
  	{
  		document.frmMeisai.txtUriage_This[xRow].value = 0;
  	}
  	
    //当年平均売上のチェック処理
    if(document.frmMeisai.txtUriage_This[xRow].value != 0)
    {
  	  frmMeisai.txtUriage_This[xRow].value = frmMeisai.txtUriage_This[xRow].value.split(",").join("");
  	  
  	  //半角全角スペースを削除
      while(frmMeisai.txtUriage_This[xRow].value.search("[ 　]") != -1)
      {
		    frmMeisai.txtUriage_This[xRow].value = frmMeisai.txtUriage_This[xRow].value.replace(" ", "").replace("　", "");
		  }
		  
  	  //文字チェック
  	  if(frmMeisai.txtUriage_This[xRow].value.split(",").join("").match(/[^0-9|^\-|^.]/g))
  	  {
  	    //入力チェックエラーフラグ設定
  	    document.frmSearch.hidInputChk.value = 1;
  	    document.frmMeisai.hidInputChk.value = 1;
  	    
  	    //0を設定
  	    frmMeisai.txtUriage_This[xRow].value = 0;
  	    //エラーメッセージ
  	    alert(MSG_ERR004);
  	    
  	    //Androidタブレット判定(無限ループ対策)
  	    <% If Not cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then %>
  	    document.frmMeisai.txtUriage_This[xRow].focus();
  	    <% Else %> 	    
  	    setTimeout(function(){document.frmMeisai.txtUriage_This[xRow].focus();}, 200);
  	    <% End If %>
  	    
  	    frmMeisai.txtUriage_This[xRow].select();
  	    return false;
  	  }
  	   
  	  //999999999以上が入力された場合 
  	  if(cfChgStrToNum(frmMeisai.txtUriage_This[xRow].value) > 999999999)
  	  {
  	    //入力チェックエラーフラグ設定
  	    document.frmSearch.hidInputChk.value = 1;
  	    document.frmMeisai.hidInputChk.value = 1;
  	    
  	    //0を設定
  	    frmMeisai.txtUriage_This[xRow].value = 0;
  	    //エラーメッセージ
  	    alert(cfReplaceMessage(MSG_ERR005,"9"));
  	    
  	    //Androidタブレット判定(無限ループ対策)
  	    <% If Not cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then %>
  	    document.frmMeisai.txtUriage_This[xRow].focus();
  	    <% Else %> 	    
  	    setTimeout(function(){document.frmMeisai.txtUriage_This[xRow].focus();}, 200);
  	    <% End If %>
  	    
  	    frmMeisai.txtUriage_This[xRow].select();
  	    return false;
  	  }
      
      //全角⇒半角へ変換
  	  if(!csFuncToHankaku(document.frmMeisai.txtUriage_This[xRow]))
  	  {
  	    //0を設定
  	    frmMeisai.txtUriage_This[xRow].value = 0;
  	    
  	    //入力チェックエラーフラグ設定
  	    document.frmSearch.hidInputChk.value = 1;
  	    document.frmMeisai.hidInputChk.value = 1;
  	    
        //Androidタブレット判定(無限ループ対策)
  	    <% If Not cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then %>
  	    document.frmMeisai.txtUriage_This[xRow].focus();
  	    <% Else %> 	    
  	    setTimeout(function(){document.frmMeisai.txtUriage_This[xRow].focus();}, 200);
  	    <% End If %>
  	    
  	    frmMeisai.txtUriage_This[xRow].select();
  	    return false;
  	  }
  	  
  	  //0未満が入力された場合
  	  if(cfChgStrToNum(document.frmMeisai.txtUriage_This[xRow].value) < 0)
  	  {
  	    //入力チェックエラーフラグ設定
  	    document.frmSearch.hidInputChk.value = 1;
  	    document.frmMeisai.hidInputChk.value = 1;
  	    
  	    //0を設定
  	    frmMeisai.txtUriage_This[xRow].value = 0;
  	    //エラーメッセージ
  	    alert(cfReplaceMessage(MSG_ERR006,"0"));
  	    
        //Androidタブレット判定(無限ループ対策)
  	    <% If Not cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then %>
  	    document.frmMeisai.txtUriage_This[xRow].focus();
  	    <% Else %> 	    
  	    setTimeout(function(){document.frmMeisai.txtUriage_This[xRow].focus();}, 200);
  	    <% End If %>
  	    
  	    frmMeisai.txtUriage_This[xRow].select();
  	    return false;
  	  }
  	  
  	  //その他チェック
  	  if(!afIsNumeric(document.frmMeisai.txtUriage_This[xRow].value,9,0))
  	  {
  	    //0を設定
  	    frmMeisai.txtUriage_This[xRow].value = 0;
  	    
  	    //入力チェックエラーフラグ設定
  	    document.frmSearch.hidInputChk.value = 1;
  	    document.frmMeisai.hidInputChk.value = 1;
  	    
  	    //Androidタブレット判定(無限ループ対策)
  	    <% If Not cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then %>
  	    document.frmMeisai.txtUriage_This[xRow].focus();
  	    <% Else %> 	    
  	    setTimeout(function(){document.frmMeisai.txtUriage_This[xRow].focus();}, 200);
  	    <% End If %>
  	    
  	    frmMeisai.txtUriage_This[xRow].select();
  	    return false;
  	  }
  	}
  	
  	document.frmSearch.hidInputChk.value = 0;
  	document.frmMeisai.hidInputChk.value = 0;
  	
  	//編集処理
  	afjHensyuProc();
  	
  	//当年平均売上の編集
  	cfFormatNumber(frmMeisai.txtUriage_This[xRow],9,0,1,false);

  }
  
  //入力チェック
  function afIsNumeric(xValue,xNumSeisu,xNumSyosu)
  {
    var xDotChk = 0;
	  var xSeisu = 0;
	  var xSyosu = 0;
	  var i = 0;
	  
    //半角全角スペースを削除
    while(xValue.search("[ 　]")!=-1)
    {
		  xValue=xValue.replace(" ", "").replace("　", "");
		}
		
		//先頭が"0"なら取り除く
	  while(xValue.charAt(i) == "0")
	  {
		  xValue = xValue.slice(1,99)
	  }
	  if(xValue=="" && txtBox.value!="")
	  {
		  xValue = "0";
	  }
	  
	  //先頭が"."なら0を先頭に加える
	  if(xValue.charAt(0) == ".")
	  {
		  xValue = "0" + xValue;
	  }
	  
	  //最後が"."なら"."を取り除く
	  if (xValue.charAt(xValue.length) == ".")
	  {
		  xValue = xValue.slice(1,eval(xValue.length) - 1);
	  }
    
    //チェック開始
    for (i=0; i<xValue.length; i++)
    {
		  if("0123456789.".indexOf(xValue.charAt(i),0) < 0)
		  {
			  alert("正しい数値を入力してください");
			  return false;
		  }
		  if(xValue.charAt(i) == ".")
		  {
			  xDotChk = xDotChk + 1;
		  }
		  if(xDotChk == 2)
		  {
			  alert("正しい数値を入力してください");
			  return false;
		  }
	  }
	  
	  xSeisu = Math.floor(xValue)
	  if(("" + xSeisu).length > xNumSeisu)
	  {
	  	alert("規定以上の数値を入力しています");
	  	return false;
	  }
	  xSyosu = eval(xValue.length) - eval(("" + xSeisu).length) - 1
	  if (xSyosu > xNumSyosu)
	  {
	  	if (xNumSyosu == 0)
	  	{
	  		alert("小数は入力できません");
	  	} else {
	  		alert("小数部分は" + xNumSyosu + "桁以内です");
	    }
	  	return false;
	  }
	  return true;
  }

  //当年平均売上の合計と前年予算比と構成比の算出・年間予算に反映
  function afjHensyuProc()
  {
  	var xSumUriage_This;
  	var xYosanhi;
  	var xNenYosan;
  	var xIdx;
    var xWkData;
    var xLen;
    var xStr;
  	
  	//合計当年平均売上の算出
  	xSumUriage_This = 0;
  	for(xIdx = 0; xIdx<=6; xIdx++)
  	{
  		xSumUriage_This = Number(xSumUriage_This) + Number(cfChgStrToNum(document.frmMeisai.txtUriage_This[xIdx].value));
  	}
  	
  	idSumUriage_This.innerText = cfChgNumToStr(Number(xSumUriage_This),1);
  	
  	//構成比の算出
  	for(xIdx = 0; xIdx<=6; xIdx++)
  	{
  		if(xSumUriage_This == 0)
  		{
  			xWkData = "0.00";
  		} else {
  			xWkData = Math.round(Number(cfChgStrToNum(document.frmMeisai.txtUriage_This[xIdx].value)) / Number(xSumUriage_This) * 100 * 100);
  			xWkData =  Number(xWkData) / 100;
  		}
  		
  		idKoseihi_This[xIdx].innerText = cfFmtPoint(String(xWkData),2) + "%";
  		document.frmMeisai.hidKoseihi_This[xIdx].value = cfFmtPoint(String(xWkData),2);
  	}
  }

  //前年情報コピー
  function afjCopy_LastData()
  {
    if(document.frmSearch.hidInputChk.value == 0 && document.frmMeisai.hidInputChk.value == 0)
    {
  	  var xflg;
  	  var i = 0;
  	  while(i < 7)
  	  {
  	  	if ((document.frmMeisai.txtUriage_This[i].value)==0){
  	  	}else{
  	  	  break;
  	  	}
  	  	i++; 
  	  }
  	  if(i==7){
  	  	if(!confirm(MSG_COMF005))
  	  	{
  	  	  return false;
  	  	}
  	  }else{
  	  	if(!confirm(MSG_COMF006))
  	  	{
  	  	  return false;
  	  	}
  	  }
  	  var xObject;
  	  i = 0;
  	  while(i < 7)
  	  {	
  	    //移送
  	  	afjCopy(i)
  	  	i++;				
  	  }
  	  //前年の売上合計を当年売上合計に移送
  	  idSumUriage_This.innerText = idSumUriage_Last.innerText;
  	  
  	  //祝祭日を移送
  	  document.frmMeisai.selToujitu.value  = document.frmMeisai.hidZenTou.value
  	  document.frmMeisai.selZenjitu.value = document.frmMeisai.hidZenZen.value
  	  
  	  return true;
  	}
  	return false;
  }
  
  //前年のデータを当年にコピー
  function afjCopy(xIdx)
  {
  	document.frmMeisai.txtUriage_This[xIdx].value = frmMeisai.hidUriage_Last[xIdx].value;	
  	idKoseihi_This[xIdx].innerText = frmMeisai.hidKoseihi_Last[xIdx].value + "%";
  	document.frmMeisai.hidKoseihi_This[xIdx].value = frmMeisai.hidKoseihi_Last[xIdx].value;
  }
  
  //カンマ編集
  function afCanma(xNum)
  {	
  	var xNumeric;
  	var v_point;
  	var v_result = "";
  	var v_offset = 0;
  	
  	if(xNum < 0)
  	{
  	  v_offset = 1;
  	}		
  	
  	xNumeric = String(xNum);
  	v_point = xNumeric.indexOf(".", 0);

  	if(v_point >=0){
  		v_result = xNumeric.substring(v_point, xNumeric.length);
  		v_point = v_point - 1;
  	} else {
  		v_point = xNumeric.length - 1;
  	}
  		
  	for(var i=v_point; i>=v_offset;)
  	{
  		for (var j=0; j<3; j++)
  		{
  			v_result = xNumeric.charAt(i--) + v_result;
  			if (i < v_offset)
  			{
  			  break;
  			}
  		}
  		if(j == 3)
  		{
  		  v_result = "," + v_result;
  		}
  	}
  	if(xNum >= 0)
  	{}else{
  		v_result = "-" + v_result
  	}
  	return(v_result);
  }

  -->
  </script>
<%
End Sub
%>