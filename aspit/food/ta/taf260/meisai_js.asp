<%
'************************************************************************
'*  ファイル名  : meisai_js.asp
'*  機能概要    : 明細画面JavaScript関数
'*  備考        :
'*  更新履歴    : Rev 11.6.24 新規作成 by 橋本
'*              : Rev 12.11.16 iOS6,Android4対応 by 高木
'*              : Rev 16.3.29  No.16_006 InputNumber追加対応 by 末永
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No11&21&23 by 吉村
'************************************************************************

Sub asCreateMeisaiJavascript()
'************************************************************************
'*  関数名      : Sub asCreateMeisaiJavascript()
'*  機能概要    : 明細画面JavaScript関数の作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 11.6.24 新規作成 by 橋本
'*              : Rev 12.11.16 iOS6,Android4対応(ﾊﾞｸﾞ修正) by 高木
'*              : Rev 16.3.29  No.16_006 InputNumber追加対応 by 末永
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No11&21&23 by 吉村
'************************************************************************
  Call cfChgStrToNum
  Call cfChgNumToStr
  Call cfFmtPoint
  Call cfFormatNumber %>
  
  <script Language="JavaScript">
  <!--

  <% Call csFuncToHankaku %>
  
<% 
'****** 
'*----- モジュールグローバル変数の宣言 
'****** 
%> 
var apInputNumber; 
<%
'******
'*----- 画面ロード時の初期処理
'******

%>

$(function () {

    if (!cfEqDeviceType(G_CON_DEVICE_PC)) {
        if (!(document.frmMeisai && document.frmMeisai.txtTouYosan)) {
            return;
        }

        <%'数値入力用オブジェクト取得'%> 
        apInputNumber = new InputNumber(); 
        apInputNumber.clearInput(); 

        var xMeisaiCnt = +$("input[name=hidMeisaiCnt]").val() ;
        var xNengetuhi;
        var xName;
        var xKey;
        var xTani;
        var xLength;
        if (document.frmMeisai.rdoJyoken.value == "1"){
            xTani = "金額";
            xLength = 9;
        } else {
            xTani = "客数";
            xLength = 6;
        }
        
        <%'月'%>
        for (var xIdx = 0; xIdx < xMeisaiCnt; xIdx++) {
            xNengetuhi = $("#hidDay" + xIdx).val();
            xKey = "TouYosan" + xIdx;
            xName = "当年予算" + xTani + "（" + xNengetuhi + "日）";
            <%'レイヤ垂直位置を日付毎に調整'%>
            if (xIdx < 10) {
                xTop = "350";
            } else if (xIdx >=10 && xIdx < 20) {
                xTop = "600";
            } else {
                xTop = "850";
            }

            apInputNumber.addInput("lbl" + xKey, {"fieldId":"txt" + xKey, "intlength":xLength, "formatComma":true, "name":xName, "validate":afFuncValidate("TouYosan", xIdx), "top":xTop});
            if ($("#lblNebikiYosan" + xIdx)) {
                xKey = "NebikiYosan" + xIdx;
                xName = "当年値引予算" + xTani + "（" + xNengetuhi + "日）";
                apInputNumber.addInput("lbl" + xKey, {"fieldId":"txt" + xKey, "intlength":xLength, "formatComma":true, "name":xName, "validate":afFuncValidate("NebikiYosan", xIdx), "top":xTop});
            }
        }
    }

})

<%'
'************************************************************************
'*  JS関数名    : afFuncValidate
'*  機能概要    : 数値入力レイヤの閉じる前に呼び出される関数の取得処理
'*  引数        : vKey : 識別用のキー文字列 
'*              : vIdx : 明細Index
'*  戻り値      : 数値入力レイヤの閉じる前に呼び出される関数
'*  備考        : 
'*  更新履歴    : Rev 16.3.29  No.16_006 InputNumber追加対応 by 末永
'************************************************************************
%>
function afFuncValidate(vKey, vIdx) {
    return function() {
        if ($("#lbl" + vKey + vIdx).text() == "") {$("#lbl" + vKey + vIdx).text("0");}
        switch (vKey) {
            case "TouYosan":
                afjTouYosanProc(vIdx);
                break;
            case "NebikiYosan":
                afjNebikiYosanProc(vIdx);
                break;
        }
        return true;
    }
}




  //Enterキーでフォーカス移動(PCのみ)
  $(document).bind("keydown",
  function (e)
  {
    if(cfEqDeviceType(G_CON_DEVICE_PC))
    {
      if(cfIsKeyPressEnter(event))
      {
        //当年予算金額でEnterが押された場合
        if((event.srcElement.id).indexOf("txtTouYosan") != -1)
        {
          var xIdx = (event.srcElement.id).slice(11);
          
          //値引予算がテキストボックスの場合
          if("<%= Session("PROCID") %>" == "TAF264" && "<%= Request("rdoJyoken") %>" == "1" )
          {
			//-- TAF264で「売上金額」の場合
            //当年値引予算金額へフォーカス移動
            document.getElementById("txtNebikiYosan" + xIdx).focus();
          } else {
            //最後の行かどうか？
            xIdx = Number(xIdx) + 1;
            if(document.getElementById("txtTouYosan" + xIdx) == undefined)
            {
              //1行目へフォーカス移動
              document.getElementById("txtTouYosan0").focus();
            } else {
              document.getElementById("txtTouYosan" + xIdx).focus();
            }
          }
        } else if((event.srcElement.id).indexOf("txtNebikiYosan") != -1) {
          //当年値引予算金額でEnterが押された場合
          var xIdx = (event.srcElement.id).slice(14);
          //最後の行かどうか？
          xIdx = Number(xIdx) + 1;
          if(document.getElementById("txtTouYosan" + xIdx) == undefined)
          {
          //1行目へフォーカス移動
              document.getElementById("txtTouYosan0").focus();
          } else {
            document.getElementById("txtTouYosan" + xIdx).focus();
          }
        }
      }
    }
  });
  
  //更新ボタン押下時
  function asjOnclickUpdate()
  {
    if(document.frmSearch.hidInputChk.value == 0 && document.frmMeisai.hidInputChk.value == 0)
    {
  	  //チェック処理
  	  if (!afjCheckProc()){
  	    return false;
      }
  	  //更新確認メッセージ表示
  	  <% If Session("PROCID") = "TAF264" And Request("rdoJyoken") = "1" Then%>
  	  if ((Number(cfChgStrToNum(idSumTouYosan.innerText)) == 0) && 
  	      (Number(cfChgStrToNum(idSumNebikiYosan.innerText)) == 0))
  	  <% Else %>
  	  if (Number(cfChgStrToNum(idSumTouYosan.innerText)) == 0)
  	  <% End If%>
  	  {
  	  	if(confirm(MSG_COMF007))
  	  	{
      	  $("input[name='hidKensakuOn']").val("1");
      	  $("#frmMeisai").submit();
  	  	} else {
  	  	  return false;
  	  	}
  	  }else{
  	  	if(confirm(MSG_COMF003))
  	  	{
      	  $("input[name='hidKensakuOn']").val("1");
      	  $("#frmMeisai").submit();
  	  	} else {
  	  	  return false;
  	  	}
  	  }
  	  //ボタン非表示
      $("#imgSearch").toggle(false);
      $("#imgUpdate").toggle(false);
      $("#imgPageBack").toggle(false);
      $("#imgSearchAgain").toggle(false);
      $("#imgFileDL").toggle(false);
      $("#imgUpLoad").toggle(false);
  	}
  }
  
  //月別売上予算入力リンク選択時
  function asjLinkClick()
  {
    if(document.frmSearch.hidInputChk.value == 0 && document.frmMeisai.hidInputChk.value == 0)
	{
      asjSetConditionForNext();
      $("input[name='hidSearchDispFlg']").val("1");
      if("<%= SESSION("PROCID") %>" == "TAF260")
      {
        $("#frmSearch").attr("action","../taf240/default.asp");
        $("input[name='hidPhase']").val("TAF260");
      } else {
        $("#frmSearch").attr("action","../taf244/default.asp");
        $("input[name='hidPhase']").val("TAF264");
      }
      $("input[name='hidSearchDispFlg']").val("1");
      $("#frmSearch").submit();
    }
  }

  <% If apIntDefault_ErrCd = 0 And apStrPhase <> P_CON_UPDATE And apStrSearchFlg <> "0" and apStrSearchFlg <> "" Then %>
  //当月予算のフォーカスロスト時処理
  function afjTouYosanProc(xRow)
  {
  	//未入力の場合は0を設定
  	if(frmMeisai.txtTouYosan[xRow].value == "")
  	{
  	  frmMeisai.txtTouYosan[xRow].value = 0;
  	}
  	
  	//当年予算のチェック処理
  	if(frmMeisai.txtTouYosan[xRow].value != 0)
  	{
  	  //全角⇒半角へ変換
  	  if(!csFuncToHankaku(document.frmMeisai.txtTouYosan[xRow]))
  	  {
  	    //0を設定
  	    frmMeisai.txtTouYosan[xRow].value = 0;
  	    
  	    //入力チェックエラーフラグ設定
  	    document.frmSearch.hidInputChk.value = 1;
  	    document.frmMeisai.hidInputChk.value = 1;
  	    
 	    //Androidタブレット判定(無限ループ対策)
  	    <% If Not cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then %>
  	    document.frmMeisai.txtTouYosan[xRow].focus();
  	    <% Else %> 	    
  	    setTimeout(function(){document.frmMeisai.txtTouYosan[xRow].focus();}, 200);
  	    <% End If %>
  	    
  	    frmMeisai.txtTouYosan[xRow].select();
  	    return false;
  	  }
  	  
  	  frmMeisai.txtTouYosan[xRow].value = frmMeisai.txtTouYosan[xRow].value.split(",").join("");
  	  
  	  //半角全角スペースを削除
      while(frmMeisai.txtTouYosan[xRow].value.search("[ 　]") != -1)
      {
		    frmMeisai.txtTouYosan[xRow].value = frmMeisai.txtTouYosan[xRow].value.replace(" ", "").replace("　", "");
		  }
		  
  	  //文字チェック
  	  if(frmMeisai.txtTouYosan[xRow].value.split(",").join("").match(/[^0-9|^\-|^.]/g))
  	  {
  	    //入力チェックエラーフラグ設定
  	    document.frmSearch.hidInputChk.value = 1;
  	    document.frmMeisai.hidInputChk.value = 1;
  	    
  	    //0を設定
  	    frmMeisai.txtTouYosan[xRow].value = 0;
  	    //エラーメッセージ
  	    alert(MSG_ERR004);
  	    
        //Androidタブレット判定(無限ループ対策)
  	    <% If Not cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then %>
  	    document.frmMeisai.txtTouYosan[xRow].focus();
  	    <% Else %> 	    
  	    setTimeout(function(){document.frmMeisai.txtTouYosan[xRow].focus();}, 200);
  	    <% End If %>
  	    
  	    frmMeisai.txtTouYosan[xRow].select();
  	    return false;
  	  }
  	  
  	  //999999999以上が入力された場合
  	  if(cfChgStrToNum(frmMeisai.txtTouYosan[xRow].value) > 999999999)
  	  {
  	    //入力チェックエラーフラグ設定
  	    document.frmSearch.hidInputChk.value = 1;
  	    document.frmMeisai.hidInputChk.value = 1;
  	    
  	    //0を設定
  	    frmMeisai.txtTouYosan[xRow].value = 0;
  	    //エラーメッセージ
  	    alert(cfReplaceMessage(MSG_ERR005,"9"));
  	    
        //Androidタブレット判定(無限ループ対策)
  	    <% If Not cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then %>
  	    document.frmMeisai.txtTouYosan[xRow].focus();
  	    <% Else %> 	    
  	    setTimeout(function(){document.frmMeisai.txtTouYosan[xRow].focus();}, 200);
  	    <% End If %>
  	    
  	    frmMeisai.txtTouYosan[xRow].select();
  	    return false;
  	  }
  	  
  	  //0未満が入力された場合
  	  if(cfChgStrToNum(frmMeisai.txtTouYosan[xRow].value) < 0)
  	  {
  	    //入力チェックエラーフラグ設定
  	    document.frmSearch.hidInputChk.value = 1;
  	    document.frmMeisai.hidInputChk.value = 1;
  	    
  	    //0を設定
  	    frmMeisai.txtTouYosan[xRow].value = 0;
  	    //エラーメッセージ
  	    alert(cfReplaceMessage(MSG_ERR006,"0"));
  	    
        //Androidタブレット判定(無限ループ対策)
  	    <% If Not cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then %>
  	    document.frmMeisai.txtTouYosan[xRow].focus();
  	    <% Else %> 	    
  	    setTimeout(function(){document.frmMeisai.txtTouYosan[xRow].focus();}, 200);
  	    <% End If %>
  	    
  	    frmMeisai.txtTouYosan[xRow].select();
  	    return false;
  	  }

      //既存共通関数csFuncIsNumeric2の代替
		/*
			検索条件の売上金額/客数でﾁｪｯｸ桁数を分岐
		*/
		var jLength = 9;
		if("<%= Request("rdoJyoken") %>" != "1") { 
			jLength = 6;
		}
  	  if(!afIsNumeric(document.frmMeisai.txtTouYosan[xRow].value,jLength,0))
  	  {
  	    //0を設定
  	    frmMeisai.txtTouYosan[xRow].value = 0;
  	    
  	    //入力チェックエラーフラグ設定
  	    document.frmSearch.hidInputChk.value = 1;
  	    document.frmMeisai.hidInputChk.value = 1;
  	    
 	    //Androidタブレット判定(無限ループ対策)
  	    <% If Not cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then %>
  	    document.frmMeisai.txtTouYosan[xRow].focus();
  	    <% Else %> 	    
  	    setTimeout(function(){document.frmMeisai.txtTouYosan[xRow].focus();}, 200);
  	    <% End If %>
  	    
  	    frmMeisai.txtTouYosan[xRow].select();
  	    return false;
  	  }
  	}
  	
  	document.frmSearch.hidInputChk.value = 0;
  	document.frmMeisai.hidInputChk.value = 0;
  	
  	//編集処理
  	afjHensyuProc();
  	
  	//当年予算の編集
  	cfFormatNumber(frmMeisai.txtTouYosan[xRow],9,0,1,false);
  }

  //当月値引予算よりポインタを失った時の処理
  function afjNebikiYosanProc(xRow)
  {
    var xWkData;
  	
  	//未入力の場合は0を設定
  	if(frmMeisai.txtNebikiYosan[xRow].value == "")
  	{
  	  frmMeisai.txtNebikiYosan[xRow].value = 0;
  	}
  	
  	//値引予算のチェック処理
  	if(frmMeisai.txtNebikiYosan[xRow].value != 0)
  	{
  	  xWkData = frmMeisai.txtNebikiYosan[xRow].value;
  	  
  	  //全角⇒半角へ変換
  	  if(!csFuncToHankaku(document.frmMeisai.txtNebikiYosan[xRow]))
  	  {
  	    //入力チェックエラーフラグ設定
  	    document.frmSearch.hidInputChk.value = 1;
  	    document.frmMeisai.hidInputChk.value = 1;
  	    
        //Androidタブレット判定(無限ループ対策)
  	    <% If Not cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then %>
  	    document.frmMeisai.txtNebikiYosan[xRow].focus();
  	    <% Else %>
  	    setTimeout(function(){document.frmMeisai.txtNebikiYosan[xRow].focus();}, 200);
  	    <% End If %>
  	    
  	    return false;
  	  }
  	  
  	  frmMeisai.txtNebikiYosan[xRow].value = frmMeisai.txtNebikiYosan[xRow].value.split(",").join("");
  	  
  	  //半角全角スペースを削除
      while(frmMeisai.txtNebikiYosan[xRow].value.search("[ 　]") != -1)
      {
		    frmMeisai.txtNebikiYosan[xRow].value = frmMeisai.txtNebikiYosan[xRow].value.replace(" ", "").replace("　", "");
		  }
		  
  	  //文字チェック
  	  if(frmMeisai.txtNebikiYosan[xRow].value.match(/[^0-9|^\-|^.]/g))
  	  {	
  	    //入力チェックエラーフラグ設定
  	    document.frmSearch.hidInputChk.value = 1;
  	    document.frmMeisai.hidInputChk.value = 1;
  	    
  	    //値を戻す
  	    frmMeisai.txtNebikiYosan[xRow].value = xWkData;
  	    //エラーメッセージ
  	    alert(MSG_ERR004);
  	    
        //Androidタブレット判定(無限ループ対策)
  	    <% If Not cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then %>
  	    document.frmMeisai.txtNebikiYosan[xRow].focus();
  	    <% Else %> 	    
  	    setTimeout(function(){document.frmMeisai.txtNebikiYosan[xRow].focus();}, 200);
  	    <% End If %>
  	    
  	    return false;
  	  }
  	  
  	  //999999999以上が入力された場合 
  	  if(frmMeisai.txtNebikiYosan[xRow].value > 999999999)
  	  {
  	    //入力チェックエラーフラグ設定
  	    document.frmSearch.hidInputChk.value = 1;
  	    document.frmMeisai.hidInputChk.value = 1;
  	    //エラーメッセージ
  	    alert(cfReplaceMessage(MSG_ERR005,"9"));
  	    
  	    //Androidタブレット判定(無限ループ対策)
  	    <% If Not cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then %>
  	    document.frmMeisai.txtNebikiYosan[xRow].focus();
  	    <% Else %>
  	    setTimeout(function(){document.frmMeisai.txtNebikiYosan[xRow].focus();}, 200);
  	    <% End If %>
  	    
  	    return false;
  	  }
  	  
  	  //0未満が入力された場合
  	  if(frmMeisai.txtNebikiYosan[xRow].value < 0)
  	  {
  	    //入力チェックエラーフラグ設定
  	    document.frmSearch.hidInputChk.value = 1;
  	    document.frmMeisai.hidInputChk.value = 1;
  	    //エラーメッセージ
  	    alert(cfReplaceMessage(MSG_ERR006,"0"));
  	    
  	    //Androidタブレット判定(無限ループ対策)
  	    <% If Not cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then %>
  	    document.frmMeisai.txtNebikiYosan[xRow].focus();
  	    <% Else %> 	    
  	    setTimeout(function(){document.frmMeisai.txtNebikiYosan[xRow].focus();}, 200);
  	    <% End If %>
  	    
  	    return false;
  	  }
  	  
  	  //その他チェック
		/*
			検索条件の売上金額/客数でﾁｪｯｸ桁数を分岐
		*/
		var jLength = 9;
		if("<%= Request("rdoJyoken") %>" != "1") { 
			jLength = 6;
		}
  	  if(!afIsNumeric(document.frmMeisai.txtNebikiYosan[xRow].value,9,0))
  	  {
  	    //入力チェックエラーフラグ設定
  	    document.frmSearch.hidInputChk.value = 1;
  	    document.frmMeisai.hidInputChk.value = 1;
  	    
  	    //Androidタブレット判定(無限ループ対策)
  	    <% If Not cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then %>
  	    document.frmMeisai.txtNebikiYosan[xRow].focus();
  	    <% Else %> 	    
  	    setTimeout(function(){document.frmMeisai.txtNebikiYosan[xRow].focus();}, 200);
  	    <% End If %>
  	    
  	    return false;
  	  }
  	}
    
  	//合計値引予算の算出
  	xSumNebikiYosan = 0;
  	for (xIdx = 0; xIdx<=Number(xMeisaiCnt) - 1; xIdx++){
  		xSumNebikiYosan = Number(xSumNebikiYosan) + Number(cfChgStrToNum(frmMeisai.txtNebikiYosan[xIdx].value));
  	}
  	idSumNebikiYosan.innerText = cfChgNumToStr(Number(xSumNebikiYosan),1);

  	//前年値引予算比の算出
    if (xArrMeisaiTbl[9][xRow] == 0)
    {
  		xWkData = "0.00";
  	}else{
  		xWkData = Math.round(Number(cfChgStrToNum(frmMeisai.txtNebikiYosan[xRow].value)) / Number(xArrMeisaiTbl[9][xRow]) * 100 * 100);
  		xWkData = Number(xWkData) / 100;
  	}
  	idZenNebikiYosanhi[xRow].innerText = cfFmtPoint(String(xWkData),2) + "%";

  	//合計前年値引予算比
  	if (Number(xArrMeisaiTbl[9][xMeisaiCnt]) == 0){
  		xWkData = "0.00";
  	}else{
  		xWkData = Math.round(Number(xSumNebikiYosan) / Number(xArrMeisaiTbl[9][xMeisaiCnt]) * 100 * 100);
  		xWkData =  Number(xWkData) / 100;
  	}
  	xWkData = cfFmtPoint(String(xWkData),2);
  	idSumZenNebikiYosanhi.innerText = xWkData + "%";

  	document.frmSearch.hidInputChk.value = 0;
  	document.frmMeisai.hidInputChk.value = 0;
  	
  	//値引予算の編集
  	cfFormatNumber(frmMeisai.txtNebikiYosan[xRow],9,0,1,false);
  	
  	return true;
  }

  //チェック処理
  function afjCheckProc()
  {
    if(document.frmSearch.hidInputChk.value == 0 &&document.frmMeisai.hidInputChk.value == 0)
    {
  	  //当年予算のチェック処理
  	  for (xIdx = 0; xIdx<=Number(xMeisaiCnt) - 1; xIdx++){
  	  	if (frmMeisai.txtTouYosan[xIdx].value == '')
  	  	{
  	  	  frmMeisai.txtTouYosan[xIdx].value = 0;
  	  	}
  	  	xWkData = frmMeisai.txtTouYosan[xIdx].value;
  	  	
  	  	//全角⇒半角へ変換
  	  	if(!csFuncToHankaku(document.frmMeisai.txtTouYosan[xIdx]))
  	  	{
  	  	  //入力チェックエラーフラグ設定
  	  	  document.frmSearch.hidInputChk.value = 1;
  	      document.frmMeisai.hidInputChk.value = 1;
  	  	  return false;
  	  	}
  	  	
  	  	frmMeisai.txtTouYosan[xIdx].value = frmMeisai.txtTouYosan[xIdx].value.split(",").join("");
  	  	
  	  	//半角全角スペースを削除
        while(frmMeisai.txtTouYosan[xIdx].value.search("[ 　]") != -1)
        {
		      frmMeisai.txtTouYosan[xIdx].value = frmMeisai.txtTouYosan[xIdx].value.replace(" ", "").replace("　", "");
		    }
		    
		    //文字チェック
  	  	if(frmMeisai.txtTouYosan[xIdx].value.split(",").join("").match(/[^0-9|^\-|^.]/g))
  	  	{
  	  	  //入力チェックエラーフラグ設定
  	  	  document.frmSearch.hidInputChk.value = 1;
  	      document.frmMeisai.hidInputChk.value = 1;
  	      
  	      //値を戻す
  	      frmMeisai.txtTouYosan[xIdx].value = xWkData;
  	      //エラーメッセージ
  	  	  alert(MSG_ERR004);
  	  	  
  	  	  frmMeisai.txtTouYosan[xIdx].focus();
  	  	  return false;
  	  	}
  	  	
  	  	//999999999以上が入力された場合
  	  	if(cfChgStrToNum(frmMeisai.txtTouYosan[xIdx].value) > 999999999)
  	  	{
  	  	  //入力チェックエラーフラグ設定
  	  	  document.frmSearch.hidInputChk.value = 1;
  	      document.frmMeisai.hidInputChk.value = 1;
  	      //エラーメッセージ
  	      alert(cfReplaceMessage(MSG_ERR005,"9"));
  	      
  	  	  frmMeisai.txtTouYosan[xIdx].focus();
  	  	  return false;
  	  	}
  	  	
  	  	//0未満が入力された場合
  	  	if(cfChgStrToNum(frmMeisai.txtTouYosan[xIdx].value) < 0)
  	  	{
  	  	  //入力チェックエラーフラグ設定
  	  	  document.frmSearch.hidInputChk.value = 1;
  	      document.frmMeisai.hidInputChk.value = 1;
  	      //エラーメッセージ
  	  	  alert(cfReplaceMessage(MSG_ERR006,"0"));
  	  	  
  	  	  frmMeisai.txtTouYosan[xIdx].focus();
  	  	  return false;
  	  	}
  	  	
  	  	//その他チェック
		/*
			検索条件の売上金額/客数でﾁｪｯｸ桁数を分岐
		*/
  	  	var jLength = 9;
  	  	<%	If Request("rdoJyoken") <> "1" Then %>
  	  		jLength = 6;
  	  	<%	End If %>
  	  	if(!afIsNumeric(document.frmMeisai.txtTouYosan[xIdx].value,jLength,0))
  	  	{
  	  	  //入力チェックエラーフラグ設定
  	  	  document.frmSearch.hidInputChk.value = 1;
  	      document.frmMeisai.hidInputChk.value = 1;
  	      
  	  	  return false;
  	  	}

  	
  	  	<% If Session("PROCID") = "TAF264" And Request("hidRdoJyoken") = "1" Then %>
  	  	if (!afNebikiYosanProc(xIdx))
  	  	{
  	  	  //入力チェックエラーフラグ設定
  	  	  document.frmSearch.hidInputChk.value = 1;
  	      document.frmMeisai.hidInputChk.value = 1;
  	      
  	  	  return false;
  	  	}
  	  	<% End If%>
  	  }
  	      
  	  //編集処理
  	  afjHensyuProc();
  	
  	  //当年予算の編集
  	  for (xIdx = 0; xIdx<Number(xMeisaiCnt); xIdx++)
  	  {
  	  	cfFormatNumber(frmMeisai.txtTouYosan[xIdx],9,0,1,false);
  	  }
  	  
  	  document.frmSearch.hidInputChk.value = 0;
  	  document.frmMeisai.hidInputChk.value = 0;
  	  return true;
  	}
  	return false;
  }
  
  //入力チェック
  function afIsNumeric(xChkVal,xNumSeisu,xNumSyosu)
  {
    var xValue = xChkVal;
    var xDotChk = 0;
	  var xSeisu = 0;
	  var xSyosu = 0;
	  var i = 0;
	  
    //半角全角スペースを削除
    while(xValue.search("[ 　]")!=-1)
    {
		  xValue = xValue.replace(" ", "").replace("　", "");
		}
		
		//先頭が"0"なら取り除く
	  while(xValue.charAt(i) == "0")
	  {
		  xValue = xValue.slice(1,99)
	  }
	  if(xValue == "" && xChkVal != "")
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
  
  //当年予算の合計と前年予算比と構成比の算出・年間予算に反映
  function afjHensyuProc(){
  	var xSumTouYosan;       //合計当月予算比格納領域
  	var xYosanhi;           //予算比格納領域
  	var xNenGetuYosan;      //年間予算
  	
  	//合計当年予算の算出
  	xSumTouYosan = 0;
  	for (xIdx = 0; xIdx<=Number(xMeisaiCnt) - 1; xIdx++)
  	{
  		xSumTouYosan = Number(xSumTouYosan) + Number(cfChgStrToNum(frmMeisai.txtTouYosan[xIdx].value));
  	}
  	idSumTouYosan.innerText = cfChgNumToStr(xSumTouYosan,1);
  	
  	//前年予算比・構成比の算出
  	for (xIdx = 0; xIdx<=Number(xMeisaiCnt) - 1; xIdx++)
  	{
  		if (xArrMeisaiTbl[3][xIdx] == 0)
  		{
  			xWkData = "0.00";
  		} else {
  			xWkData = Math.round(Number(cfChgStrToNum(frmMeisai.txtTouYosan[xIdx].value)) / Number(xArrMeisaiTbl[3][xIdx]) * 100 * 100);
  			xWkData =  Number(xWkData) / 100;
  		}
  		
  		idZenYosanhi[xIdx].innerText = cfFmtPoint(String(xWkData),2) + "%";
  		
  		if (xSumTouYosan == 0)
  		{
  			xWkData = "0.00";
  		} else {
  			xWkData = Math.round(Number(cfChgStrToNum(frmMeisai.txtTouYosan[xIdx].value)) / Number(xSumTouYosan) * 100 * 100);
  			xWkData =  Number(xWkData) / 100;
  		}
  		
  		idKoseihi[xIdx].innerText = cfFmtPoint(String(xWkData),2) + "%";
  	}
  	
  	//合計前年予算比
  	if (Number(xArrMeisaiTbl[3][xMeisaiCnt]) == 0)
  	{
  		xWkData = "0.00";
  	} else {
  		xWkData = Math.round(Number(xSumTouYosan) / Number(xArrMeisaiTbl[3][xMeisaiCnt]) * 100 * 100);
  		xWkData =  Number(xWkData) / 100;
  	}
  	
  	xWkData = cfFmtPoint(String(xWkData),2);
  	idSumZenYosanhi.innerText = xWkData + "%";
  	
  	//前年予算合計・当年予算合計・年間予算を反映
  	xNenGetuYosan = <%= apCurNengetuYosan %>;
  	xWkData = cfChgNumToStr(Number(xNenGetuYosan),1);
  	xLen = 15- Number(xWkData.length);
  	
  	for (xIdx = 1; xIdx <= xLen; xIdx++)
  	{
		  xWkData =  " " + xWkData;
	  }
	  
  	idNenGetuYosan.innerText = xWkData + " ";

  	xWkData = "";
  	xStr = cfChgNumToStr((Number(xSumTouYosan) - Number(xNenGetuYosan)),1);
  	xLen = 15- Number(xStr.length);
  	
  	for (xIdx = 1; xIdx<=xLen; xIdx++)
  	{
  		xWkData = xWkData + " ";
  	}
  	
  	xWkData = xWkData + cfChgNumToStr((Number(xSumTouYosan) - Number(xNenGetuYosan)),1);
  	idNenYosanhi.innerText = xWkData + " ";
  	
  	if (Number(xNenGetuYosan) == 0)
  	{
  		xWkData = "   0.0";
  	} else {
  		xWkData = ""
  		xStr = cfFmtPoint(String(Number(Math.round(Number(xSumTouYosan) / Number(xNenGetuYosan) * 100 * 10)) / 10),1)
  		xStr =  String(xStr);
  		xLen = 6 - Number(xStr.length);
  		
  		for (xIdx = 1; xIdx<=xLen; xIdx++)
  		{
  			xWkData = xWkData + " ";
  		}
  		
  		xWkData = xWkData + xStr;
  		
  		if(xWkData == 0)
  		{
  		  xWkData = "   0.0";
  		}
  	}
  	idNenYosanRitu.innerText = xWkData + " ";
  }

  //月予算振分処理
  function afjYosanFuriwake()
  {
    if(document.frmSearch.hidInputChk.value == 0 && document.frmMeisai.hidInputChk.value == 0)
    {
  	  var xSum;                         //合計
  	  var xMaxHiritu;                   //最大比率
  	  var xMaxHirituCnt;                                    //最大比率件数
  	  var xArrData = new Array(Number(xMeisaiCnt) - 1);	    //配分後のデータ
  	  var xNenGetuYosan;                    //月間予算
  	  var xDiff;						            //月間予算と当年予算との差
  	  var xBaseHiritu;				          //基準比率
  	  var xMaxValue;                        //上限値
  	  var xLength;                          //桁数
  	  if (document.frmMeisai.rdoJyoken.value == "1"){
  	      xMaxValue = 999999999;
  	      xLength = 9;
  	  } else {
  	      xMaxValue = 999999;
  	      xLength = 6;
  	  }
          	
  	  //月別予算取得
  	  xNenGetuYosan = <%=apCurNengetuYosan%>;
  	
  	  //①年予算振分処理確認メッセージ表示
  	  if (idSumTouYosan.innerText != 0)
  	  {
  	  	if (confirm(MSG_COMF008))
  	  	{}else{
  	  		return;
  	  	}
  	  }	
  	
  	  //②年間予算を売上比率に従って配分する
  	  xSum = 0;
  	  xMaxHiritu = 0.00;
  	  for (xIdx = 0; xIdx <= Number(xMeisaiCnt) - 1; xIdx++)
  	  {
  	  	//配分(四捨五入後)
  	  	if (Number(xArrHirituTbl[xMeisaiCnt])==0)
  	  	{
  	  		xArrData[xIdx] = 0;
  	  	} else {
  	  		xArrData[xIdx] = Math.round(Number(xNenGetuYosan) * Number(xArrHirituTbl[xIdx]) / Number(xArrHirituTbl[xMeisaiCnt]) * 100 / 100);
  	  	}
  	  	//合計(四捨五入後)
  	  	xSum = Number(xSum) + Number(xArrData[xIdx]);
  	  	//最大比率
  	  	if(Number(xMaxHiritu) < Number(xArrHirituTbl[xIdx]))
  	  	{
  	  		xMaxHiritu = xArrHirituTbl[xIdx];
  	  	}
  	  }
  	
  	  //合計と当年予算が一致した場合、当年予算にセットして終了
  	  if (xSum == xNenGetuYosan)
  	  {
  	  	for(xIdx = 0; xIdx <= Number(xMeisaiCnt) - 1; xIdx++)
  	  	{
  	  		xStr = String(xArrData[xIdx]);
  	  		if(xStr.length > xLength)
  	  		{
  	  		    frmMeisai.txtTouYosan[xIdx].value = xMaxValue;
  	  		} else {
  	  		    frmMeisai.txtTouYosan[xIdx].value = xArrData[xIdx];
  	  		}
  	  		cfFormatNumber(frmMeisai.txtTouYosan[xIdx],9,0,1,false);
  	  		<% If Not cfEqDeviceType(G_CON_DEVICE_PC) Then %>
            $("#lblTouYosan" + xIdx).text(frmMeisai.txtTouYosan[xIdx].value);
  	  		<% End If %>
  	  	}
  	  	return;
  	  }
  	
  	  //③年間予算との差が０になるまで、当年予算に１ずつ加算or減算
  	  xBaseHiritu = Number(xMaxHiritu);
  	  xDiff = Number(xNenGetuYosan) - Number(xSum);
  	  while (Number(xDiff) != 0)
  	  {
  	  	//基準比率の場合、１ずつ加算or減算
  	  	for (xIdx = 0; xIdx <= Number(xMeisaiCnt) - 1; xIdx++)
  	  	{
  	  		if (xBaseHiritu == xArrHirituTbl[xIdx] && (Number(xArrData[xIdx]) + (Number(xDiff) / Math.abs(Number(xDiff)))) >= 0)
  	  		{
  	  			xArrData[xIdx] = Number(xArrData[xIdx]) + (Number(xDiff) / Math.abs(Number(xDiff)));
  	  			xDiff = Number(xDiff) - (Number(xDiff) / Math.abs(Number(xDiff)));
  	  			if (Number(xDiff) == 0)
  	  			{
  	  				break;
  	  			}
  	  		}
  	  	}
  	  	//基準比率を求める
  	  	xBaseHiritu = 0.00;
  	  	for (xIdx = 0; xIdx <= Number(xMeisaiCnt) - 1; xIdx++)
  	  	{
  	  		if (Number(xMaxHiritu) > Number(xArrHirituTbl[xIdx]) && Number(xBaseHiritu) < Number(xArrHirituTbl[xIdx]))
  	  		{
  	  			xBaseHiritu = Number(xArrHirituTbl[xIdx]);
  	  		}
  	  	}
  	  	xMaxHiritu = Number(xBaseHiritu);
  	  }
  	
  	  //当年予算にセットして終了
  	  for (xIdx = 0; xIdx <= Number(xMeisaiCnt) - 1; xIdx++)
  	  {
  	  	xStr = String(xArrData[xIdx]);
  	  	if (xStr.length > xLength){
  	  	    frmMeisai.txtTouYosan[xIdx].value = xMaxValue;
  	  	}else{
  	  	    frmMeisai.txtTouYosan[xIdx].value = xArrData[xIdx];
  	  	}
  	  	cfFormatNumber(frmMeisai.txtTouYosan[xIdx],9,0,1,false);
  	  	<% If Not cfEqDeviceType(G_CON_DEVICE_PC) Then %>
        $("#lblTouYosan" + xIdx).text(frmMeisai.txtTouYosan[xIdx].value);
  	  	<% End If %>
  	  }
  	}
  	return;
  }
  <% End If %>
-->
</script>
<%
End Sub
%>