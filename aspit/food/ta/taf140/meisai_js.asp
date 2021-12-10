<%
'************************************************************************
'*  ファイル名  : meisai_js.asp
'*  機能概要    : 明細画面JavaScript関数
'*  備考        :
'*  更新履歴    : Rev 11.7.5 新規作成 by 橋本
'*              : Rev 13.5.30 「金額」追加対応 by 佐藤
'*              : Rev 19.10.25 テーブルレイアウトが上部と下部でズレる現象の修正 by 小川
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No11&21 by 吉村
'************************************************************************

Sub asCreateMeisaiJavascript()
'************************************************************************
'*  関数名      : Sub asCreateMeisaiJavascript()
'*  機能概要    : 明細画面JavaScript関数の作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 11.7.5 新規作成 by 橋本
'*              : Rev 13.5.30 「金額」追加対応 by 佐藤
'*              : Rev 19.10.25 テーブルレイアウトが上部と下部でズレる現象の修正 by 小川
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No11&21 by 吉村
'************************************************************************
  Call cfChgStrToNum
  Call cfChgNumToStr
  Call cfFormatNumber %>
  
  <script Language="JavaScript">
  <!--
  
  <% Call csFuncIsBlank %>
  <% Call csFuncIsNumeric2 %>
  <% Call csFuncToHankaku %>
  
//Enterキーでフォーカス移動(PCのみ)
$(document).bind("keydown",
function (e)
{
	if(cfEqDeviceType(G_CON_DEVICE_PC)){
		//Enterが押された場合
		if(cfIsKeyPressEnter(event))	{
		
			//組数でEnterが押された場合
			if((event.srcElement.id).indexOf("txtKumisuu") != -1){
			  var xIdx = (event.srcElement.id).slice(10);
			  $("#txtKyakusuu" + xIdx).focus();
			}


			//客数でEnterが押された場合
			if((event.srcElement.id).indexOf("txtKyakusuu") != -1){
				var xIdx = (event.srcElement.id).slice(11);
				$("#txtKingaku" + xIdx).focus();
			}
			
			
			//2013/05/30 add
			//金額でEnterが押された場合
			if((event.srcElement.id).indexOf("txtKingaku") != -1){
				var xIdx = (event.srcElement.id).slice(10);
				xIdx = Number(xIdx) + 1;
						        
				//最後の行かどうか？
				if($("#txtKumisuu" + xIdx) .val() == undefined){
				  //1行目の数量へフォーカス移動
				  $("#txtKumisuu0").focus();
				} else {
				  //次の行の組数へフォーカス移動
				  $("#txtKumisuu" + xIdx).focus();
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
      $("#imgUpdate").toggle();
      $("#frmMeisai").submit();
      //ボタン非表示
      $("#imgSearch").toggle(false);
      $("#imgUpdate").toggle(false);
      $("#imgPageBack").toggle(false);
    } else {
      $("#txtKumisuu0").focus();
      return false;
    }
  <% If Not apBlnInputable Then %>
  }
  <% End If %>
  }
  
  //更新時入力チェック
  function afjChkUpdate()
  {
    var xIntRowCnt; //行数
    var xIntIdx;    //カウンタ
    var xWkData;    //データ退避用
    
    //明細行数の設定
    xIntRowCnt = $(".tr-meisai").length;
    
    //組数のチェック
    for(xIntIdx = 0; xIntIdx < xIntRowCnt; xIntIdx++)
    {
      //入力データ退避
      xWkData = $("#txtKumisuu" + xIntIdx).val();
      //カンマ除去後の値を設定
      $("#txtKumisuu" + xIntIdx).val($("#txtKumisuu" + xIntIdx).val().split(",").join(""));
      
      //空白の場合、0を設定
      if($("#txtKumisuu" + xIntIdx).val() == "")
      {
        $("#txtKumisuu" + xIntIdx).val(0);
      }
      
      //全角→半角へ変換
      csFuncToHankaku(document.getElementById("txtKumisuu" + xIntIdx));
      
      //カンマ編集解除
      if(cfChgStrToNum(document.getElementById("txtKumisuu" + xIntIdx).value) == null)
      {
        $("#txtKumisuu" + xIntIdx).val(xWkData);
        alert("正しい数値を入力してください");
        $("#txtKumisuu" + xIntIdx).focus();
        return false;
      }
      if(!csFuncIsNumeric2(document.getElementById("txtKumisuu" + xIntIdx),7,0))
      {
        $("#txtKumisuu" + xIntIdx).val(xWkData);
        return false;
      }
      if($("#txtKumisuu" + xIntIdx).val() < 0)
      {
        $("#txtKumisuu" + xIntIdx).val(xWkData);
        alert("0以上を入力して下さい");
        $("#txtKumisuu" + xIntIdx).focus();
        return false;
      }
      $("#hidKumisuu" + xIntIdx).val($("#txtKumisuu" + xIntIdx).val());
      $("#txtKumisuu" + xIntIdx).val(afjCanma($("#txtKumisuu" + xIntIdx).val()));
    }
    
    //客数のチェック
    for(xIntIdx = 0; xIntIdx < xIntRowCnt; xIntIdx++)
    {
      //入力データ退避
      xWkData = $("#txtKyakusuu" + xIntIdx).val();
      //カンマ除去後の値を設定
      $("#txtKyakusuu" + xIntIdx).val($("#txtKyakusuu" + xIntIdx).val().split(",").join(""));
      
      //空白の場合、0を設定
      if($("#txtKyakusuu" + xIntIdx).val() == "")
      {
        $("#txtKyakusuu" + xIntIdx).val(0);
      }
      
      //全角→半角へ変換
      csFuncToHankaku(document.getElementById("txtKyakusuu" + xIntIdx));
      
      //カンマ編集解除
      if(cfChgStrToNum(document.getElementById("txtKyakusuu" + xIntIdx).value) == null)
      {
        $("#txtKyakusuu" + xIntIdx).val(xWkData);
        alert("正しい数値を入力してください");
        $("#txtKyakusuu" + xIntIdx).focus();
        return false;
      }
      if(!csFuncIsNumeric2(document.getElementById("txtKyakusuu" + xIntIdx),8,0))
      {
        $("#txtKyakusuu" + xIntIdx).val(xWkData);
        return false;
      }
      if($("#txtKyakusuu" + xIntIdx).val() < 0)
      {
        $("#txtKyakusuu" + xIntIdx).val(xWkData);
        alert("0以上を入力して下さい");
        $("#txtKyakusuu" + xIntIdx).focus();
        return false;
      }
      $("#hidKyakusuu" + xIntIdx).val($("#txtKyakusuu" + xIntIdx).val());
      $("#txtKyakusuu" + xIntIdx).val(afjCanma($("#txtKyakusuu" + xIntIdx).val()));
    }
    
    // 2013/05/30 add 
    //金額のチェック
    for(xIntIdx = 0; xIntIdx < xIntRowCnt; xIntIdx++)
    {
      //入力データ退避
      xWkData = $("#txtKingaku" + xIntIdx).val();
      //カンマ除去後の値を設定
      $("#txtKingaku" + xIntIdx).val($("#txtKingaku" + xIntIdx).val().split(",").join(""));
      
      //空白の場合、0を設定
      if($("#txtKingaku" + xIntIdx).val() == "")
      {
        $("#txtKingaku" + xIntIdx).val(0);
      }
      
      //全角→半角へ変換
      csFuncToHankaku(document.getElementById("txtKingaku" + xIntIdx));
      
      //カンマ編集解除
      if(cfChgStrToNum(document.getElementById("txtKingaku" + xIntIdx).value) == null)
      {
        $("#txtKingaku" + xIntIdx).val(xWkData);
        alert("正しい数値を入力してください");
        $("#txtKingaku" + xIntIdx).focus();
        return false;
      }
      if(!csFuncIsNumeric2(document.getElementById("txtKingaku" + xIntIdx),9,0))
      {
        $("#txtKingaku" + xIntIdx).val(xWkData);
        return false;
      }
      if($("#txtKingaku" + xIntIdx).val() < 0)
      {
        $("#txtKingaku" + xIntIdx).val(xWkData);
        alert("0以上を入力して下さい");
        $("#txtKingaku" + xIntIdx).focus();
        return false;
      }
      $("#hidKingaku" + xIntIdx).val($("#txtKingaku" + xIntIdx).val());
      $("#txtKingaku" + xIntIdx).val(afjCanma($("#txtKingaku" + xIntIdx).val()));
    }
    
    return true;
  }
  
  //組数の合計計算
  function afjGoukeiOfKumi(xNumber)
  {
    var xIntRowCnt; //行数
    var xIntIdx;  //カウンタ
    var xLngSum; //合計値
    
    //明細行数の設定
    xIntRowCnt = $(".tr-meisai").length;
    
    //合計値の初期化
    xLngSum = 0;
    
    //全行チェック(数値以外NGとする)
    for(xIntIdx = 0; xIntIdx < xIntRowCnt; xIntIdx++)
    {
      //入力値が空の場合、0を設定
      if($("#txtKumisuu" + xIntIdx).val() == "")
      {
        $("#txtKumisuu" + xIntIdx).val(0);
      }
      
      //全角→半角へ変換
      csFuncToHankaku(document.getElementById("txtKumisuu" + xIntIdx));
      
      //カンマ編集解除
      if(cfChgStrToNum($("#txtKumisuu" + xIntIdx).val().split(",").join("")) == null)
      {
        //チェックNGのため、該当行は合計しない
      } else {
        //チェックOKのものは合計する
        xLngSum = Math.round(parseFloat(xLngSum) * 10000000 + parseFloat(cfChgStrToNum($("#txtKumisuu" + xIntIdx).val().split(",").join("")) * 10000000)) / 10000000;
        //カンマ編集
        $("#txtKumisuu" + xIntIdx).val(cfChgNumToStr($("#txtKumisuu" + xIntIdx).val().split(",").join(""),1));
      }
    }
    //合計値を画面へ反映
    $("#midGoukei").text(cfChgNumToStr(xLngSum,1));
  }
  
  //客数の合計計算
  function afjGoukeiOfKyaku(xNumber)
  {
    var xIntRowCnt; //行数
    var xIntIdx;    //カウンタ
    var xLngSum;    //合計値
    
    //明細行数の設定
    xIntRowCnt = $(".tr-meisai").length;
    
    //合計値の初期化
    xLngSum = 0;
    
    //全行チェック(数値以外NGとする)
    for(xIntIdx = 0; xIntIdx < xIntRowCnt; xIntIdx++)
    {
      //入力値が空の場合、0を設定
      if($("#txtKyakusuu" + xIntIdx).val() == "")
      {
        $("#txtKyakusuu" + xIntIdx).val(0);
      }
      
      //全角→半角へ変換
      csFuncToHankaku(document.getElementById("txtKyakusuu" + xIntIdx));
      
      //カンマ編集解除
      if(cfChgStrToNum($("#txtKyakusuu" + xIntIdx).val().split(",").join("")) == null)
      {
        //チェックNGのため、該当行は合計しない
      } else {
        //チェックOKのものは合計する
        xLngSum = Math.round(parseFloat(xLngSum) * 100000000 + parseFloat(cfChgStrToNum($("#txtKyakusuu" + xIntIdx).val().split(",").join(""))) * 100000000) / 100000000;
        //カンマ編集
        $("#txtKyakusuu" + xIntIdx).val(cfChgNumToStr($("#txtKyakusuu" + xIntIdx).val().split(",").join(""),1));
      }
    }
    //合計値を画面へ反映
    $("#midGoukei2").text(cfChgNumToStr(xLngSum,1));
  }

  // 2013/05/30 add 
  //金額の合計計算
  function afjGoukeiOfKingaku(xNumber)
  {
    var xIntRowCnt; //行数
    var xIntIdx;    //カウンタ
    var xLngSum;    //合計値
    
    //明細行数の設定
    xIntRowCnt = $(".tr-meisai").length;
    
    //合計値の初期化
    xLngSum = 0;
    
    //全行チェック(数値以外NGとする)
    for(xIntIdx = 0; xIntIdx < xIntRowCnt; xIntIdx++)
    {
      //入力値が空の場合、0を設定
      if($("#txtKingaku" + xIntIdx).val() == "")
      {
        $("#txtKingaku" + xIntIdx).val(0);
      }
      
      //全角→半角へ変換
      csFuncToHankaku(document.getElementById("txtKingaku" + xIntIdx));
      
      //カンマ編集解除
      if(cfChgStrToNum($("#txtKingaku" + xIntIdx).val().split(",").join("")) == null)
      {
        //チェックNGのため、該当行は合計しない
      } else {
        //チェックOKのものは合計する
        xLngSum = Math.round(parseFloat(xLngSum) * 100000000 + parseFloat(cfChgStrToNum($("#txtKingaku" + xIntIdx).val().split(",").join(""))) * 100000000) / 100000000;
        //カンマ編集
        $("#txtKingaku" + xIntIdx).val(cfChgNumToStr($("#txtKingaku" + xIntIdx).val().split(",").join(""),1));
      }
    }
    //合計値を画面へ反映
    $("#midGoukei3").text(cfChgNumToStr(xLngSum,1));
  }  
  //カンマ編集
  function afjCanma(xNum)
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

    if(v_point >=0)
    {
      v_result = xNumeric.substring(v_point, xNumeric.length);
      v_point = v_point - 1;
    } else {
      v_point = xNumeric.length - 1;
    }
     
    for(var i=v_point; i>=v_offset;)
    {
      for(var j=0; j<3; j++)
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
    if(xNum >= 0)
    {
    } else {
      v_result = "-" + v_result
    }
    return(v_result);
  }
  
  -->
  </script>
<%
End Sub
%>