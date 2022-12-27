<%
'************************************************************************
'*  ファイル名　  : kensaku_js.asp
'*  機能概要　　　: 検索画面JavaScript関数
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.12.19 新規作成 by 井上
'*              : Rev 22.12.22 V2A9-377 小口現金管理機能のFC対応 by 中間
'************************************************************************

Sub asCreateKensakuJavascript()
'************************************************************************
'*  関数名　　: Sub asCreateKensakuJavascript()
'*  機能概要　: 検索画面のJavaScript関数文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.12.19 新規作成 by 井上
'*           : Rev 22.12.22 V2A9-377 小口現金管理機能のFC対応 by 中間
'************************************************************************
%>
  
  <script Language="JavaScript">
  <!--

  //ブラウザの戻るボタンを無効化
  history.forward();

  //検索ボタン押下時
  function asjOnclickSearch()
  {
  
    var jTenpoCd;
  
    //入力チェック
    if(!csjNyuryokuChk())
    {
      return false;
    }
    
     //ボタン非表示
    $("#imgSearch").toggle(false);
    $("#imgUpdate").toggle(false);
    
    $("#idDivMsg").html('');
    
    //検索条件非表示
	$("#divKensaku").hide();
    asjChangeKensakuDisplay();
        
	//店舗CDをｾｯﾄ
	if($("[name=selTenpo]")[0]){
		jTenpoCd = $("[name=selTenpo]").val();
		jTenpoCd = String(jTenpoCd);
	}else{
		jTenpoCd = $("[name=selTenpoList]").val();
		jTenpoCd = String(jTenpoCd);
	}
	// Wait画像表示
	$("#Ajax_divWait").show();
	
	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({ timeout: 180000, type: "GET" });

	//Ajax処理
	$("#divMeisai").load("../tff120/meisai.asp"
	, {
	 selYear         : $("#idFromYear").val()
	,selMonth        : $("#selMonth").val()
	,selDay          : $("#selDate").val()
	,selKigyo		 : $("#idKigyoSelector").val()
	,sleTenpo        : jTenpoCd
	,hidShimeDay     : $("#idhidShimeDay").val()
	,hidGatsudoFlag  : $("#idhidGatsudoFlag").val()
	,hidStartMode    : document.frmSearch.hidStartMode.value
	}
	, function(text, status) {
	    if (csjExecute_CallBack(text, status)){
		}
	})
    
  }
  
  //Ajax終了処理
  function csjExecute_CallBack(text, status) {

	//Ajax用ｾｯｼｮﾝﾁｪｯｸ関数
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}

	// Wait画像非表示
	$("#Ajax_divWait").hide();

    //ボタン表示
    $("#imgSearch").toggle(true);
	$("#imgSearchLayer").show();
	if (text.indexOf("<% = MSG_INF007 %>") == -1
		&& text.indexOf("締処理済みのため入金入力は行えません。") == -1
		&& text.indexOf("<% = MSG_ERR001 %>") == -1){
		$("#imgUpdate").toggle(true);
	}

	//カンマ編集する
	if ($('input[name=txtKonkai]').size != 0){
    	$('input[name=txtKonkai]').each(function(i, elem){
			elem.value = cfNumericToCommaString(elem.value);
		})
	}

	if (status == "success") {
		// 通信成功
		return true;
	} else if (status == "timeout") {
		// ﾀｲﾑｱｳﾄ
		asjSetTimeOutHtml();
		return false;
	} else {
		// 通信失敗
		alert("非同期通信に失敗しました");
		return false;
	}
  }

  //Ajaxﾀｲﾑｱｳﾄ時のｴﾗｰﾒｯｾｰｼﾞ表示
  function asjSetTimeOutHtml(){
    var jHtml = '';
	jHtml = jHtml + '<div id="divError" style="width:100%; min-height:200px; height: auto !important; height:200px;">'
	jHtml = jHtml + '<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">'
	jHtml = jHtml + '	<tr valign="center">'
	jHtml = jHtml + '		<td nowrap align="center">'
	jHtml = jHtml + '			<font color="red"><strong>処理がタイムアウトになりました<br>時間をおいて再度実行してください</strong></font>'
	jHtml = jHtml + '		</td>'
	jHtml = jHtml + '	</tr>'
	jHtml = jHtml + '</table>'
	jHtml = jHtml + '</div>'
	$("#divMeisai").html(jHtml);
  }
  
  //出力条件変更ボタンクリック処理
  function asjChangeKensakuDisplay()
  {
	if ($("#divKensaku").is(':visible')){
      //CLOSEの画像
      $("#imgSearchLayer").attr("src","<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TF%>");
      $("#imgSearchLayer").attr("alt","出力条件を非表示にします");
    } else {
      //OPENの画像
      $("#imgSearchLayer").attr("src","<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TF%>");
      $("#imgSearchLayer").attr("alt","出力条件を表示します");
    }
  }
  
  //曜日名表示
  function asjGetYoubi()
  {
    <% csGetDayname "frmSearch.selYear","frmSearch.selMonth","frmSearch.selDate","selYoubi" %>
  }
  
  //入力チェック
  function csjNyuryokuChk()
  {
    //日付の妥当性チェック
    <% csChkDate "frmSearch.selYear","frmSearch.selMonth","frmSearch.selDate" %>
    
    //必須チェック
    if ($("#idTenpoSelector").is(':visible')){
		if ($("#idTenpoSelector").val() == null){
			alert("店舗名を選択してください");
			return false;
		}
	}    
    return true;
  }
  -->
  </script>
<%
End Sub
%>