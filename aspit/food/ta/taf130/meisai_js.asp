<!-- meisai_js.asp -->
<%
'************************************************************************
'*  ファイル名  : meisai_js.asp
'*  機能概要    : 明細画面JavaScript関数
'*  備考        :
'*  更新履歴    : Rev 11.7.5   新規作成 by 橋本
'*              : Rev 16.3.25  No.16_006 InputNumber追加対応 by 吉村
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No11&21 by 吉村
'************************************************************************

Sub asCreateMeisaiJavascript()
'************************************************************************
'*  関数名      : Sub asCreateMeisaiJavascript()
'*  機能概要    : 明細画面JavaScript関数の作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 11.7.5   新規作成 by 橋本
'*              : Rev 16.3.25  No.16_006 InputNumber追加対応 by 吉村
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No11&21 by 吉村
'************************************************************************
  Call cfChgStrToNum
  Call cfChgNumToStr
  Call cfFmtPoint
  Call cfFormatNumber %>
  
  <script Language="JavaScript">
  <!--

    $(function () {
        if (!cfEqDeviceType(G_CON_DEVICE_PC)) {
            <%'数値入力用オブジェクトに表示ラベルdivを紐付'%>
            var xMaxIdx = $("#hidMeisaiCnt").val() - 0;
            apInputNumber.clearInput();
            for (var xIdx = 0; xIdx <= xMaxIdx; xIdx++) {

                <%'数量に紐づけ'%>
                var xFuncChangeSuryo = (function(vIdx) {
                    return function() {
                        if ($("#lblSuryo" + vIdx).text() == "") {$("#lblSuryo" + vIdx).text("0");}
                        afjChange(vIdx);
                        return true;
                    };
                })(xIdx);
                apInputNumber.addInput("lblSuryo" + xIdx, {"fieldId": "txtSuryo" + xIdx, "intlength":6, "formatComma":true, "name":"数量1", validate:xFuncChangeSuryo, "AllowNegative":"false"});
            
                <%'売価金額に紐づけ'%>
                var xFuncChangeBaika = (function(vIdx) {
                    return function() {
                        if ($("#lblBaikagaku" + vIdx).text() == "") {$("#lblBaikagaku" + vIdx).text("0");}
                        asjChgBaika(vIdx);
                        return true;
                    };
                })(xIdx);
                apInputNumber.addInput("lblBaikagaku" + xIdx, {"fieldId": "txtBaikagaku" + xIdx, "intlength":9, "formatComma":true, "name":"売価金額", validate:xFuncChangeBaika, "AllowNegative":"false"});
            }
        }
    });

  <% Call csFuncIsBlank %> 
  <% Call csFuncIsNumeric2 %>
  <% Call csFuncToHankaku %>
  
  //Enterキーでフォーカス移動(PCのみ)  
  $(document).bind("keydown",
  function (e)
  {
    if(cfEqDeviceType(G_CON_DEVICE_PC))
    {
      if(cfIsKeyPressEnter(event))
      {
        //数量でEnterが押された場合
        if((event.srcElement.name).indexOf("txtSuryo") != -1)
        {
          var xIdx = (event.srcElement.name).slice(8);
          
          //売価金額がテキストボックスの場合
          if($("#hidNyuryokuFlg").val() == "1")
          {
            //売価金額へフォーカス移動
            document.frmMeisai.elements['txtBaikagaku' + xIdx].focus();
          } else {
            xIdx = Number(xIdx) + 1;

            //最後の行かどうか？
            if(document.frmMeisai.elements['txtSuryo' + xIdx] == undefined)
            {
              //1行目の数量へフォーカス移動
              document.frmMeisai.elements['txtSuryo0'].focus();
            } else {
              document.frmMeisai.elements['txtSuryo' + xIdx].focus();
            }
          }
       } else if((event.srcElement.name).indexOf("txtBaikagaku") != -1) {
          //売価金額でEnterが押された場合
          var xIdx = (event.srcElement.name).slice(12);
          xIdx = Number(xIdx) + 1;
          //最後の行かどうか？
          if(document.frmMeisai.elements['txtSuryo' + xIdx] == undefined)
          {
            //1行目の数量へフォーカス移動
            document.frmMeisai.elements['txtSuryo0'].focus();
          } else {
            document.frmMeisai.elements['txtSuryo' + xIdx].focus();
          }
        }
      }
    }
  });

  //更新ボタン押下時
  function asjOnclickUpdate()
  {
    <% If Not apBlnInputable Then %>
    if(afjChkUpdate())
    {
    <% End If %>
      if(confirm(MSG_COMF003))
      {
        $("input[name='hidKensakuOn']").val("1");
        $("input[name='hidPhase']").val("<%= P_CON_UPDATE %>");
        $("input[name='nextSearchExecuteFlg']").val("1");
        $('#frmMeisai').removeAttr("onsubmit");
        $("#frmMeisai").submit();
        //ボタン非表示
        $("#imgSearch").toggle(false);
        $("#imgUpdate").toggle(false);
        $("#imgPageBack").toggle(false);
      } else {
        frmMeisai.txtSuryo0.focus();
        return false;
      }
    <% If Not apBlnInputable Then %>
    }
    <% End If %>
  }
  
  //入力ボタン押下時
  function asjChangeInput(xLen)
  {
    var xIdx;
    var xStr;
    
    if($("#labelBaikagaku0").css("display") == "block")
    {
      for(xIdx = 0; xIdx <= xLen; xIdx++)
      {
        $("#labelBaikagaku" + xIdx).hide();
        if (cfEqDeviceType(G_CON_DEVICE_PC)) {
            xStr = $("#labelBaikagaku" + xIdx).text();
        xStr = xStr.replace(/^\s+|\s+$/g,"");
        $("#txtBaikagaku" + xIdx).val(xStr);
            $("#txtBaikagaku" + xIdx).show();
        } else {
            $("#txtBaikagaku" + xIdx).text($("#labelBaikagaku" + xIdx).text().replace(",", "") - 0);
            $("#lblBaikagaku" + xIdx).text($("#labelBaikagaku" + xIdx).text());
            $("#lblBaikagaku" + xIdx).show();
        }
      }
      $("#hidNyuryokuFlg").val("1");
      $("#btnInput").hide();
    }
  }

  //入力チェック
  function afjChkUpdate()
  {
    var i = 0;
    var n = document.getElementById("hidMenuCnt").value;
    var xObject;
    var xObjId;
    while(i < n)
    {
      //////////////////////
      //数量チェック
      //////////////////////
      xObject = document.getElementById("txtSuryo" + i);
      //空白の場合、0を設定
      if (xObject.value == "")
      {
        xObject.value = 0;
      }
      xObject.value = xObject.value.split(",").join("");
      if(!csFuncIsBlank(xObject,"数量"))
      {
        return false;
      }
      if(!csFuncToHankaku(xObject))
      {
        return false;
      }
      if(!csFuncIsNumeric2(xObject,6,0))
      {
        xObject.value = cfChgNumToStr(xObject.value,1);
        return false;
      }
      if(xObject.value.length > 6)
      {
        alert("規定以上の数値を入力しています");
        xObject.value = cfChgNumToStr(xObject.value,1);
        xObject.focus();
        return false;
      }
      cfFormatNumber(xObject,6,0,1,false);
      
      //////////////////////
      //売価金額チェック
      //////////////////////
      if($("#hidNyuryokuFlg").val() == "1")
      {
        xObjId = "txtBaikagaku";
      } else {
        xObjId = "labelBaikagaku";
      }
      //入力ボタンが押されている場合
      if($("#hidNyuryokuFlg").val() == "1")
      {
        if (document.getElementById(xObjId + i).value != 0)
        {
          if(document.getElementById("txtSuryo" + i).value == 0)
          {
            alert("数量を入力して下さい");
            document.getElementById("txtSuryo" + i).focus();
            return false;
          }
        }
        if(!csFuncIsBlank(document.getElementById(xObjId + i), "売価金額"))
        {
          return false;
        }
        if(!csFuncToHankaku(document.getElementById(xObjId + i)))
        {
          return false;
        }
        //カンマ除去
        var xTemp = document.getElementById(xObjId + i).value;
        document.getElementById(xObjId + i).value = document.getElementById(xObjId + i).value.split(",").join("")
        
        if(!csFuncIsNumeric2(document.getElementById(xObjId + i),9,0))
        {
          document.getElementById(xObjId + i).value = xTemp;
          return false;
        }
        document.getElementById(xObjId + i).value = cfChgNumToStr(document.getElementById(xObjId + i).value,1);
        } else {
          if (document.getElementById(xObjId + i).innerText != 0)
          {
            if(document.getElementById(xObjId + i).innerText == 0)
            {
              alert("数量を入力して下さい");
              document.getElementById("txtSuryo" + i).focus();
              return false;
            }
          }
          //カンマ除去
          document.getElementById(xObjId + i).innerText = document.getElementById(xObjId + i).innerText.split(",").join("")
          //空白除去
          while(document.getElementById(xObjId + i).innerText.search("[ 　]") != -1)
          {
            document.getElementById(xObjId + i).innerText = document.getElementById(xObjId + i).innerText.replace(" ", "").replace("　", "");
          }
          if(document.getElementById(xObjId + i).innerText.length > 9)
          {
            document.getElementById(xObjId + i).innerText = afjCanma(document.getElementById(xObjId + i).innerText);
            alert("規定以上の数値を入力しています");
            document.getElementById("txtSuryo" + i).focus();
            return false;
          }
          document.getElementById(xObjId + i).innerText = afjCanma(document.getElementById(xObjId + i).innerText);
        }
      i++
    }
    return true;
  }
   
  //数量を入力時
  function afjChange(xNumber)
  {
    var xLngBaika;     //売価金額
    var xLngGenka;     //原価金額
    var xLngArari;     //粗利
    var xLngSuuSum;    //数量合計
    var xLngBaiSum     //売価金額合計
    var xLngAraSum     //粗利合計
    var xIntIdx;       //カウンタ
    var xIntRowCnt;    //行数
    var xLngTmp;
    var xLngSuryoSumVal; //表示ページ以外の数量合計
    var xLngBaikaSumVal; //表示ページ以外の売価金額合計
    var xLngArariSumVal; //表示ページ以外の粗利合計
    
    //明細行数の設定
    <% If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then %>
    xIntRowCnt = tblMeisai.rows.length - 2;
    <% Else %>
    xIntRowCnt = tblMeisai.rows.length - 1;
    <% End If %>
    
    //各合計の初期値設定
    xLngSuuSum = $("#hidSuryoG").val();
    xLngBaiSum = $("#hidBaikaG").val();
    xLngAraSum = $("#hidArariG").val();
    
    //入力値が空の場合、0を設定
    if($("#txtSuryo" + xNumber).val() == "")
    {
      $("#txtSuryo" + xNumber).val(0);
    }
    
    //全角→半角へ変換
    csFuncToHankaku(document.getElementById("txtSuryo" + xNumber));
    
    //いったん入力前の値を合計から引く
    xLngSuuSum = Math.round(parseFloat(xLngSuuSum) * 1000000 - parseFloat(cfChgStrToNum($("#hidSuryo" + xNumber).val().split(",").join(""))) * 1000000 ) / 1000000;
    xLngBaiSum  = Math.round(parseFloat(xLngBaiSum) * 1000000 - parseFloat(cfChgStrToNum($("#hidBaikaKin" + xNumber).val().split(",").join(""))) * 1000000 ) / 1000000;
    xLngAraSum  = Math.round(parseFloat(xLngAraSum) * 1000000 - parseFloat(cfChgStrToNum($("#hidArari" + xNumber).val().split(",").join(""))) * 1000000 ) / 1000000;
    
    //カンマ編集解除
    if(cfChgStrToNum($("#txtSuryo" + xNumber).val().split(",").join("")) == null)
    {
      //チェックNGのため、隠し項目へ0を設定
      $("#hidSuryo" + xNumber).val(0);
      //隠し項目へ設定
      $("#hidSuryoG").val(xLngSuuSum);
      
    } else {
      //売価金額を計算
      xLngBaika = Math.round(parseFloat($("#txtSuryo" + xNumber).val().split(",").join("")) * parseFloat($("#txtBaika" + xNumber).text().split(",").join("")) * 1000000) /1000000 ;
      //画面へ反映
      if($("#hidNyuryokuFlg").val() == "1")
      {
        $("#txtBaikagaku" + xNumber).val(cfChgNumToStr(xLngBaika,1));
        if (!cfEqDeviceType(G_CON_DEVICE_PC)) {
            $("#lblBaikagaku" + xNumber).text(cfChgNumToStr(xLngBaika,1));
        }
      } else {
        $("#labelBaikagaku" + xNumber).text(cfChgNumToStr(xLngBaika,1));
      }
      
      <% If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then %>
      //粗利を計算
      xLngArari = Math.round(parseFloat(xLngBaika) * 1000000 - parseFloat($("#txtGenka" + xNumber).text().split(",").join("")) * parseFloat($("#txtSuryo" + xNumber).val().split(",").join("")) * 1000000) / 1000000;
      //画面へ反映
      $("#txtArari" + xNumber).text(cfChgNumToStr(xLngArari,1));
      //原価金額を計算
      xLngGenka = Math.round(parseFloat($("#txtGenka" + xNumber).text().split(",").join("")) * parseFloat($("#txtSuryo" + xNumber).val().split(",").join("")) * 1000000) / 1000000;
      <% Else %>
      //粗利を計算
      xLngArari = Math.round(parseFloat(xLngBaika) * 1000000 - parseFloat($("#hidGenka" + xNumber).val().split(",").join("")) * parseFloat($("#txtSuryo" + xNumber).val().split(",").join("")) * 1000000) / 1000000;
      //原価金額を計算
      xLngGenka = Math.round(parseFloat($("#hidGenka" + xNumber).val().split(",").join("")) * parseFloat($("#txtSuryo" + xNumber).val().split(",").join("")) * 1000000) / 1000000;
      <% End If %>
      
      //数量合計
      xLngSuuSum = Math.round(parseFloat(xLngSuuSum) * 1000000 + parseFloat(cfChgStrToNum($("#txtSuryo" + xNumber).val().split(",").join(""))) * 1000000) / 1000000;
      
      //売価金額合計
      if($("#hidNyuryokuFlg").val() == "1")
      {
        xLngBaiSum = Math.round(parseFloat(xLngBaiSum) * 1000000 + parseFloat(cfChgStrToNum($("#txtBaikagaku" + xNumber).val().split(",").join(""))) * 1000000) / 1000000;
      } else {
        xLngBaiSum = Math.round(parseFloat(xLngBaiSum) * 1000000 + parseFloat(cfChgStrToNum($("#labelBaikagaku" + xNumber).text().split(",").join(""))) * 1000000) / 1000000;
      }
      <% If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then %>
      //粗利合計
      xLngAraSum = Math.round(parseFloat(xLngAraSum) * 1000000 + parseFloat(cfChgStrToNum($("#txtArari" + xNumber).text().split(",").join(""))) * 1000000) / 1000000;  
      <% End If %>
      //カンマ編集して、画面へ反映
      $("#txtSuryo" + xNumber).val(cfChgNumToStr($("#txtSuryo" + xNumber).val().split(",").join(""),1));

      
      //隠し項目へ設定
      $("#hidSuryo" + xNumber).val($("#txtSuryo" + xNumber).val().split(",").join(""));
      $("#hidBaikaKin" + xNumber).val(xLngBaika);
      $("#hidArari" + xNumber).val(xLngArari);
      $("#hidGenkaKin" + xNumber).val(xLngGenka);
      $("#hidSuryoG").val(xLngSuuSum);
      $("#hidBaikaG").val(xLngBaiSum);
      $("#hidArariG").val(xLngAraSum);
      
      //合計値を画面へ反映
      $("#midSuryo").text(cfChgNumToStr(xLngSuuSum,1));
      $("#midBaika").text(cfChgNumToStr(xLngBaiSum,1));
      $("#midArari").text(cfChgNumToStr(xLngAraSum,1));
    }
  }

  //売価金額を入力時
  function asjChgBaika(xNumber)
  {       
    var xLngBaika;     //売価金額
    var xLngGenka;     //原価金額
    var xLngArari;     //粗利
    var xLngSuuSum;    //数量合計
    var xLngBaiSum;    //売価金額合計
    var xLngAraSum;    //粗利合計
    var xIntIdx;       //カウンタ
    var xIntRowCnt;    //行数
    var xLngBaikaSumVal;
    var xLngArariSumVal;
    
    //明細行数の設定
    <% If Not cfEqDeviceType(G_CON_DEVICE_IPHONE) And Not cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then %>
    xIntRowCnt = tblMeisai.rows.length - 2;
    <% Else %>
    xIntRowCnt = tblMeisai.rows.length - 1;
    <% End If %>
    
    //各合計の初期値設定
    xLngSuuSum = $("#hidSuryoG").val();
    xLngBaiSum = $("#hidBaikaG").val();
    xLngAraSum = $("#hidArariG").val();
    
    //入力値が空の場合、0を設定
    if($("#txtBaikagaku" + xNumber).val() == "")
    {
      $("#txtBaikagaku" + xNumber).val(0);
    }
      
    //全角→半角へ変換
    csFuncToHankaku(document.getElementById("txtBaikagaku" + xNumber));
    
    //いったん入力前の値を合計から引く
    xLngSuuSum = Math.round(parseFloat(xLngSuuSum) * 1000000 - parseFloat(cfChgStrToNum($("#hidSuryo" + xNumber).val().split(",").join(""))) * 1000000 ) / 1000000;
    xLngBaiSum  = Math.round(parseFloat(xLngBaiSum) * 1000000 - parseFloat(cfChgStrToNum($("#hidBaikaKin" + xNumber).val().split(",").join(""))) * 1000000 ) / 1000000;
    xLngAraSum  = Math.round(parseFloat(xLngAraSum) * 1000000 - parseFloat(cfChgStrToNum($("#hidArari" + xNumber).val().split(",").join(""))) * 1000000 ) / 1000000;
     
    //カンマ編集解除
    if(cfChgStrToNum($("#txtBaikagaku" + xNumber).val().split(",").join("")) == null)
    {
      //チェックNGのため、隠し項目へ0を設定
      $("#hidBaikaKin" + xNumber).val(0);
      $("#hidArari" + xNumber).val(0);
      //隠し項目へ設定
      $("#hidBaikaG").val(xLngBaiSum);
      $("#hidArariG").val(xLngAraSum);
      
    } else {
      //チェックOKのため、隠し項目へ設定
      $("#hidBaikaKin" + xNumber).val($("#txtBaikagaku" + xNumber).val().split(",").join(""));
      
      //カンマ編集して、画面へ反映
      $("#txtBaikagaku" + xNumber).val(cfChgNumToStr($("#txtBaikagaku" + xNumber).val().split(",").join(""),1));
      
      //数量へ正しい値(数値)が入力されている場合
      if($("#hidSuryo" + xNumber).val() != "0")
      {
        <% If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then %>
        //粗利を計算
        xLngArari = Math.round(parseFloat($("#txtBaikagaku" + xNumber).val().split(",").join("")) * 1000000 - (parseFloat($("#txtGenka" + xNumber).text().split(",").join("")) * parseFloat($("#txtSuryo" + xNumber).val().split(",").join("")) * 1000000 )) / 1000000;
        //画面へ反映
        $("#txtArari" + xNumber).text(cfChgNumToStr(xLngArari,1));
        //隠し項目へ設定
        $("#hidArari" + xNumber).val(xLngArari);
        
        //粗利合計
        xLngAraSum = Math.round(parseFloat(xLngAraSum) * 1000000 + parseFloat(xLngArari) * 1000000) / 1000000;
        //合計値を画面へ反映
        $("#midArari").text(cfChgNumToStr(xLngAraSum,1));
      
        //原価金額を計算
        xLngGenka = Math.round(parseFloat($("#txtGenka" + xNumber).text().split(",").join("")) * parseFloat($("#txtSuryo" + xNumber).val().split(",").join("")) * 1000000) / 1000000;
        //隠し項目へ設定
        $("#hidGenkaKin" + xNumber).val(xLngGenka);
        <% Else %>
        
        //粗利を計算
        xLngArari = Math.round(parseFloat($("#txtBaikagaku" + xNumber).val().split(",").join("")) * 1000000 - (parseFloat($("#hidGenka" + xNumber).val().split(",").join("")) * parseFloat($("#txtSuryo" + xNumber).val().split(",").join("")) * 1000000 )) / 1000000;
        //隠し項目へ設定
        $("#hidArari" + xNumber).val(xLngArari);
        
        //原価金額を計算
        xLngGenka = Math.round(parseFloat($("#hidGenka" + xNumber).val().split(",").join("")) * parseFloat($("#txtSuryo" + xNumber).val().split(",").join("")) * 1000000) / 1000000;
        //隠し項目へ設定
        $("#hidGenkaKin" + xNumber).val(xLngGenka);
        
        <% End If %>
      
      }
      //売価金額合計
      xLngBaiSum = Math.round(parseFloat(xLngBaiSum) * 1000000 + parseFloat(cfChgStrToNum($("#hidBaikaKin" + xNumber).val())) * 1000000) / 1000000;

      //合計値を画面へ反映
      $("#midBaika").text(cfChgNumToStr(xLngBaiSum,1));
    
      //隠し項目へ設定
      $("#hidBaikaG").val(xLngBaiSum);
      $("#hidArariG").val(xLngAraSum);
    }
  }

  //入力チェック
  function afIsNumeric(xChkVal,xNumSeisu,xNumSyosu)
  {
    var xValue = xChkVal;
    var xDotChk = 0;
    var xSeisu = 0;
    var xSyosu = 0;
    var xIntIdx = 0;
    var xFugou;
          
    //半角全角スペースを削除
    while(xValue.search("[ 　]")!=-1)
    {
      xValue = xValue.replace(" ", "").replace("　", "");
    }
                
    //先頭が"0"なら取り除く
    while(xValue.charAt(xIntIdx) == "0")
    {
      xValue = xValue.slice(1,99)
    }
    if(xValue == "" && xChkVal != "")
    {
      xValue = "0";
    }
    
    //先頭に符号がある場合、一時退避させる
    if (xValue.charAt(0)=="+"||xValue.charAt(0)=="-")
    {
      xFugou = xValue.charAt(0);
      xValue = xValue.slice(1,99);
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
    //ドットチェック
    for (xIntIdx=0; xIntIdx<xValue.length; xIntIdx++)
    {
      if(xValue.charAt(xIntIdx) == ".")
      {
        xDotChk = xDotChk + 1;
      }
      //ドットが1つ以上の場合
      if(xDotChk > 1)
      {
        return false;
      }
    }
    
    //符号を戻す
    if (xFugou=="-")
    {
      xValue = xFugou + xValue;
    } else {
      xValue = xValue;
    }
    
    xSeisu = Math.floor(xValue)
    if(("" + xSeisu).length > xNumSeisu)
    {
      return false;
    }
    xSyosu = eval(xValue.length) - eval(("" + xSeisu).length) - 1
    //小数チェック
    if (xSyosu > xNumSyosu)
    {
      return false; 
    }
    return true;
  }
  
  // カンマ編集を行う
  function afjCanma(xNum)
  {
    var xNumeric;
    var v_point;
    var v_result = "";
    var v_offset = 0;
    
    if (xNum < 0)
    {
      v_offset = 1;
    }
    xNumeric = String(xNum);
    v_point = xNumeric.indexOf(".", 0);
    
    if (v_point >= 0)
    {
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
        if(i < v_offset)
        {
          break;
        }
      }
      if(j == 3)
      {
        v_result = "," + v_result;
      }
    }
    
    if(isNaN(xNum) || xNum >= 0)
    {} else {
      v_result = "-" + v_result
    }
    return(v_result);
  }
  
  //ページ遷移プルダウンの選択前状態を取得
  function asjGetPreData(xVal)
  {
    $("#hidSelPagePreData").val(xVal);
  }
  
  //ページ遷移プルダウンを選択前状態に戻す
  function asjSetPreData()
  {
    $("#selPage").val($("#hidSelPagePreData").val());
  }
  -->
  </script>
<%
End Sub
%>