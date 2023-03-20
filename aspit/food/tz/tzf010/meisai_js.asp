<%
'************************************************************************
'*  ファイル名　  : kensaku_js.asp
'*  機能概要　　　: 検索画面JavaScript関数
'*  備考　　　　　:
'*  更新履歴      : Rev 13.3.19 新規作成 by tamura
'*          　    : Rev 16.12.19 No.16_063 TECPOSでメニュー設定区分正常化対応 by 佐藤
'*          　    : Rev 17.6.8 No.17_006 売上日更新機能の完全削除対応(s-686) by ishikawa
'*                : Rev 23.3.9  V2A9-419 iOS16・Android12対応(s-1161) by 川上
'************************************************************************

Sub asCreateMeisaiJavascript()
'************************************************************************
'*  関数名　　: Sub asCreateKensakuJavascript()
'*  機能概要　: 検索画面のJavaScript関数文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 13.3.19 新規作成 by tamura
'*          　: Rev 16.12.19 No.16_063 TECPOSでメニュー設定区分正常化対応 by 佐藤
'*          　: Rev 17.6.8 No.17_006 売上日更新機能の完全削除対応(s-686) by ishikawa
'************************************************************************
Dim xIdx
%>
  
  <script Language="JavaScript">
  <!--
//新売上日カレンダー押下
$("#idUribiFromCal").click(function(){
    var left = $(document).width();  
    var top  = $(document).height();  
	
	csSetCalender('idSelYearFrom','idSelMonthFrom','idSelDayFrom','売上日From','',afGetYoubiFrom,'<%= Clng(Left(apStrSysDate,4)) - URIAGE_YEARRANGE_INPUT %>','<%= Clng(Left(apStrSysDate,4))%>',top,left);
});


  //確認ボタン押下時
  function asjOnclickConfirm()
  {
    if(afjChkUpdate())
    {
		if($("#hidChkCountTemp").val()==0){
			alert("1件以上更新データを設定してください");
			return false;
		}
		$("#hidChkCount").val($("#hidChkCountTemp").val());
	
        $("input[name='hidPhase']").val("<%= P_CON_COMFIRM %>");
        //ボタン非表示
        $("#imgSearch").toggle(false);
        $("#imgUpdate").toggle(false);
        
		// Wait画像表示
		$("#Ajax_divWait").show();
    
		// Ajax処理実行  timeoutの設定は3分
		$.ajaxSetup({timeout:180000, type:"GET"});
    
		$("#divMeisai").load
		  ("meisai.asp"
		     , {selKensu      : "<%= apintHyojiKensu %>"
			   ,hidMenuPhase  : <%=apMenuStrPhase%>
		       ,hidPhase      : $("#hidPhase").val()
		       ,hidSessionID  : "<%= apstrSessionId %>"
		       ,hidSelKigyoCd : "<%= aplngSelKigyoCd %>"
		       ,hidSelTenpoCd : "<%= apintSelTenpoCd %>"
		       ,selYearFrom   : "<%= apintSelYearFrom %>"
		       ,selMonthFrom  : "<%= apintSelMonthFrom %>"
		       ,selDayFrom    : "<%= apintSelDayFrom %>"
		       ,selYearTo     : "<%= apintSelYearTo %>"
		       ,selMonthTo    : "<%= apintSelMonthTo %>"
		       ,selDayTo      : "<%= apintSelDayTo %>"
		       ,rdoJyoken	  : $("#rdoJyoken").val()
		       ,hidKoushinCnt : $("#hidKoushinCnt").val()
		       <%for xIdx = 0 to (apintHyojiKensu -1)%>
		       ,selYY<%=xIdx%> : $("#idSelYY<%=xIdx%>").val()
		       ,selMM<%=xIdx%> : $("#idSelMM<%=xIdx%>").val()
		       ,selDD<%=xIdx%> : $("#idSelDD<%=xIdx%>").val()
		       ,chkMath<%=xIdx%> : $("#chkMath<%=xIdx%>").attr("checked")
		       ,chkDel<%=xIdx%> : $("#chkDel<%=xIdx%>").attr("checked")
               ,chkDelReimport<%=xIdx%> : $("#chkDelReimport<%=xIdx%>").attr("checked")
		       ,hidKigyoCd<%=xIdx%> : $("#hidKigyoCd<%=xIdx%>").val()
		       ,hidTenpoCd<%=xIdx%> : $("#hidTenpoCd<%=xIdx%>").val()
		       ,hidUriYmd<%=xIdx%> : $("#hidUriYmd<%=xIdx%>").val()
		       ,hidJyunUriage<%=xIdx%> : $("#hidJyunUriage<%=xIdx%>").val()
		       ,hidSouUriage<%=xIdx%> : $("#hidSouUriage<%=xIdx%>").val()
		       <%next%>
				<%if Clng(apMenuStrPhase) = 1 then%>
				,selUpdDateYearFrom   : $("#selUpdDateYearFrom").val()
				,selUpdDateMonthFrom  : $("#selUpdDateMonthFrom").val()
				,selUpdDateDayFrom    : $("#selUpdDateDayFrom").val()
				,selUpdDateYearTo     : $("#selUpdDateYearTo").val()
				,selUpdDateMonthTo    : $("#selUpdDateMonthTo").val()
				,selUpdDateDayTo      : $("#selUpdDateDayTo").val()
				<%end if%>
		       ,hidChkCount : $("#hidChkCount").val()
			   ,hidUpdCheckTime : "<%= apUpdCheckTime %>"
		     }
		     , function(text, status) {asjExecute_Confirm_CallBack(text, status);}
		  );
    }
  }

  function asjExecute_Confirm_CallBack(text, status)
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
		$("#imgConfirm").toggle(false);
		$("#imgRtn").toggle(true);  
		if($("#hidConfirmError").val() == "False"){
			$("#imgUpdate").toggle(true); 
		} 
    } else if (status == "timeout") {
      // タイムアウト
      asjSetTimeOutHtml();
    } else {
      // 通信失敗
      alert(MSG_ERR010);
    }
    $("#divMeisai").show();	
    //ボタン非表示
    $("#imgSearch").toggle(true);
    asjChangeKensakuDisplay(0);
  }
  //更新ボタン押下時
  function asjOnclickUpdate()
  {
    var xMeisai_KigyoCd = '';
    var xMeisai_TenpoCd = '';
    var xMeisai_Uriagebi = '';
    var xMeisai_ShoriKbn = '';
    var xMeisai_MenuKbn = '';


    if(confirm(MSG_COMF003))
    {    
		$("input[name='hidPhase']").val("<%= P_CON_UPDATE %>");
		//検索ボタン
		$("#imgSearch").hide();
		$("#imgConfirm").hide();
		$("#imgRtn").hide();    
    
		// Wait画像表示
		$("#Ajax_divWait").show();


        //明細の値をカンマ区切り
		for (var xIdx = 0; xIdx < $("#hidChkCount").val()  ; xIdx++) {
		    if (xIdx == 0) {
		        xMeisai_KigyoCd = $("#hidMeisai_KigyoCd" + xIdx).val()
		        xMeisai_TenpoCd = $("#hidMeisai_TenpoCd" + xIdx).val()
		        xMeisai_Uriagebi = $("#hidMeisai_Uriagebi" + xIdx).val()
		        xMeisai_ShoriKbn = $("#hidMeisai_ShoriKbn" + xIdx).val()
		        xMeisai_MenuKbn = $("#hidMeisai_MenuKbn" + xIdx).val()
		    }else{
		        xMeisai_KigyoCd = xMeisai_KigyoCd + "," + $("#hidMeisai_KigyoCd" + xIdx).val()
		        xMeisai_TenpoCd = xMeisai_TenpoCd + "," + $("#hidMeisai_TenpoCd" + xIdx).val()
		        xMeisai_Uriagebi = xMeisai_Uriagebi + "," + $("#hidMeisai_Uriagebi" + xIdx).val()
		        xMeisai_ShoriKbn = xMeisai_ShoriKbn + "," + $("#hidMeisai_ShoriKbn" + xIdx).val()
		        xMeisai_MenuKbn = xMeisai_MenuKbn + "," + $("#hidMeisai_MenuKbn" + xIdx).val()
		    }
        }

    
		// Ajax処理実行  timeoutの設定は3分
		$.ajaxSetup({timeout:180000, type:"GET"});
    
		$("#divMeisai").load
		  ("meisai.asp"
		     , {selKensu      : "<%= apintHyojiKensu %>"
			   ,hidMenuPhase  : <%=apMenuStrPhase%>
		       ,hidPhase      : $("#hidPhase").val()
		       ,hidSessionID  : "<%= apstrSessionId %>"           
		       ,hidSelKigyoCd : "<%= aplngSelKigyoCd %>"
			   ,hidSelTenpoCd : "<%= apintSelTenpoCd %>"
		       ,selYearFrom   : "<%= apintSelYearFrom %>"
		       ,selMonthFrom  : "<%= apintSelMonthFrom %>"
		       ,selDayFrom    : "<%= apintSelDayFrom %>"
		       ,selYearTo     : "<%= apintSelYearTo %>"
		       ,selMonthTo    : "<%= apintSelMonthTo %>"
		       ,selDayTo      : "<%= apintSelDayTo %>"
		       ,rdoJyoken	  : $("#rdoJyoken").val()
			   ,hidKoushinCnt : $("#hidKoushinCnt").val()
				<%if Clng(apMenuStrPhase) = 1 then%>
				    ,selUpdDateYearFrom   : $("#selUpdDateYearFrom").val()
				    ,selUpdDateMonthFrom  : $("#selUpdDateMonthFrom").val()
				    ,selUpdDateDayFrom    : $("#selUpdDateDayFrom").val()
				    ,selUpdDateYearTo     : $("#selUpdDateYearTo").val()
				    ,selUpdDateMonthTo    : $("#selUpdDateMonthTo").val()
				    ,selUpdDateDayTo      : $("#selUpdDateDayTo").val()
				<%end if%>
			   ,hidChkCount   : $("#hidChkCount").val()
			   ,hidUpdCheckTime : "<%= apUpdCheckTime %>"

			   ,hidMeisai_KigyoCd : xMeisai_KigyoCd
			   ,hidMeisai_TenpoCd : xMeisai_TenpoCd
			   ,hidMeisai_ShoriKbn : xMeisai_ShoriKbn
			   ,hidMeisai_MenuKbn : xMeisai_MenuKbn

		        }

		     , function(text, status) {asjExecute_asjUpdate_CallBack(text, status);}
		  );
    }
  }
  function asjExecute_asjUpdate_CallBack(text, status)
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
    $("#divMeisai").show();	
    $("#imgSearch").toggle(true);
    $("#imgUpdate").toggle(false); 
    asjChangeKensakuDisplay(0);
  }
  //入力チェック(+更新行カウント)
  function afjChkUpdate()
  {
  var xLoop
  var xMaxLoop
  var xDate
  var xYear
  var xMonth
  var xDay
  var chkMonth
  var chkMath
  
  var xUpdCnt = 0;  
  
  xMaxLoop = $("#hidKoushinCnt").val();
  for(xLoop = 0; xLoop <= xMaxLoop; xLoop++)
    {
		xYear = $("#idSelYY" + xLoop).val();
		xMonth = $("#idSelMM" + xLoop).val();
		xDay = $("#idSelDD" + xLoop).val();
		chkMath = $("#chkMath" + xLoop).val();
		
		//■■更新日付Fromチェック■■
		if($("#chkDel" + xLoop).attr('checked')==true){
		    //削除チェック時カウントアップ
		    xUpdCnt = xUpdCnt + 1;
		}else if ($("#chkDelReimport" + xLoop).attr('checked')==true){
		    //再取込可能削除チェック時カウントアップ
		    xUpdCnt = xUpdCnt + 1;
		}else{
			if ((xYear != "0") || (xMonth != "0") || (xDay != "0")){
				if (!cfValidateIsDate_ById("idSelYY" + xLoop, "idSelMM" + xLoop, "idSelDD" + xLoop)) {
					return false;
				}
				<%if apMenuStrPhase = P_CON_EIGYOUBI_PHASE then%>
				//新売上日未来日チェック
				if ((xYear + "/" + xMonth + "/" + xDay) > "<%=Format(now,"yyyy/mm/dd")%>"){
				    alert("新売上日に未来日は指定できません。");
				    csFocus($("#idSelYY" + xLoop));
					return false;
				}
				<%end if%>
				xUpdCnt = xUpdCnt + 1;
			}
		}
		//合算チェック時、新売上日設定確認
		if(($("#chkMath" + xLoop).attr('checked')==true) && (xYear==0 || xMonth==0 || xDay==0)){
			alert("日付を設定してください");
			$("#idSelYY" + xLoop).focus();
			return false;
		}
    }
    
	var xCnt
	xCnt = ($("#hidChkCount").val() - 0) + xUpdCnt - ($("#hidDefChkCount").val() - 0)
	$("#hidChkCountTemp").val(xCnt);
	
	return true;
  }
  
  // 前へ選択時
  function asjMovePrevPage()
  {
    $("input[name='hidPhase']").val("<%= P_CON_RE_SEARCH %>");
    var xRcdNumber = $("#hidRcdNumber").val();
	  $("#hidChkCount").val($("#hidChkCountTemp").val());
    asjMovePage(2, xRcdNumber);
  }
 // 次へ選択時
  function asjMoveNextPage()
  {
      $("input[name='hidPhase']").val("<%= P_CON_RE_SEARCH %>");
      var xRcdNumber = $("#hidRcdNumber").val();
	  $("#hidChkCount").val($("#hidChkCountTemp").val());
      asjMovePage(1, xRcdNumber);
  }
  // ページ指定時
  function asjMoveSelPage(xPage)
  {
      $("input[name='hidPhase']").val("<%= P_CON_RE_SEARCH %>");
      var xDispMaxCnt = $("#selKensu").val();
	  $("#hidChkCount").val($("#hidChkCountTemp").val());
      asjMovePage(1,  xDispMaxCnt * (xPage - 2));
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
  // ページ遷移処理
  function asjMovePage(xHoukou,xRcdNumber)
  {
    //検索ボタン
    $("#imgSearch").hide();
    $("#imgUpdate").hide();
    
    //戻るボタン
    $("#imgRtn").hide();
    		
    // Wait画像表示
    $("#Ajax_divWait").show();
    
    // Ajax処理実行  timeoutの設定は3分
    $.ajaxSetup({timeout:300000, type:"GET"});
    
    $("#divMeisai").load
      ("meisai.asp"
         , {selKensu      : "<%= apintHyojiKensu %>"
		   ,hidMenuPhase  : <%=apMenuStrPhase%>
           ,hidPhase      : $("#hidPhase").val()
           ,hidKensakuHoukou : xHoukou
           ,hidRcdNumber      : xRcdNumber   
           ,hidSessionID  : "<%= apstrSessionId %>"           
           ,hidSelKigyoCd : "<%= aplngSelKigyoCd %>"
		   ,hidSelTenpoCd : "<%= apintSelTenpoCd %>"
           ,selYearFrom   : "<%= apintSelYearFrom %>"
           ,selMonthFrom  : "<%= apintSelMonthFrom %>"
           ,selDayFrom    : "<%= apintSelDayFrom %>"
           ,selYearTo     : "<%= apintSelYearTo %>"
           ,selMonthTo    : "<%= apintSelMonthTo %>"
           ,selDayTo      : "<%= apintSelDayTo %>"
           ,rdoJyoken	  : $("#rdoJyoken").val()
		   ,hidKoushinCnt : $("#hidKoushinCnt").val()
		    <%for xIdx = 0 to (apintHyojiKensu -1)%>
		    ,selYY<%=xIdx%> : $("#idSelYY<%=xIdx%>").val()
		    ,selMM<%=xIdx%> : $("#idSelMM<%=xIdx%>").val()
		    ,selDD<%=xIdx%> : $("#idSelDD<%=xIdx%>").val()
		    ,chkMath<%=xIdx%> : $("#chkMath<%=xIdx%>").attr("checked")
		    ,chkDel<%=xIdx%> : $("#chkDel<%=xIdx%>").attr("checked")
            ,chkDelReimport<%=xIdx%> : $("#chkDelReimport<%=xIdx%>").attr("checked")
		    ,hidKigyoCd<%=xIdx%> : $("#hidKigyoCd<%=xIdx%>").val()
		    ,hidTenpoCd<%=xIdx%> : $("#hidTenpoCd<%=xIdx%>").val()
		    ,hidUriYmd<%=xIdx%> : $("#hidUriYmd<%=xIdx%>").val()
		    ,hidJyunUriage<%=xIdx%> : $("#hidJyunUriage<%=xIdx%>").val()
		    ,hidSouUriage<%=xIdx%> : $("#hidSouUriage<%=xIdx%>").val()
		    <%next%>
			<%if Clng(apMenuStrPhase) = 1 then%>
			,selUpdDateYearFrom   : $("#selUpdDateYearFrom").val()
			,selUpdDateMonthFrom  : $("#selUpdDateMonthFrom").val()
			,selUpdDateDayFrom    : $("#selUpdDateDayFrom").val()
			,selUpdDateYearTo     : $("#selUpdDateYearTo").val()
			,selUpdDateMonthTo    : $("#selUpdDateMonthTo").val()
			,selUpdDateDayTo      : $("#selUpdDateDayTo").val()
			<%end if%>
		   ,hidChkCount : $("#hidChkCount").val()
		   ,hidUpdCheckTime : "<%= apUpdCheckTime %>"
         }
         , function(text, status) {asjExecute_asjMovePage_CallBack(text, status);}
      );
  }

  function asjExecute_asjMovePage_CallBack(text, status)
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
		$("#imgConfirm").toggle(true);   
    } else if (status == "timeout") {
      // タイムアウト
      asjSetTimeOutHtml();
    } else {
      // 通信失敗
      alert(MSG_ERR010);
    }
    $("#divMeisai").show();	
    $("#imgSearch").toggle(true);
    asjChangeKensakuDisplay(0);
  }
//売上日リンク処理 
function ajDateSet(xSelYY,xSelMM,xSelDD,xDate,xIdx)
{
	$("#hidActCol").val(xIdx);
	var xYearLimitLower = <%=Year(now) -1%> -0;
	var xYearLimitUpper = <%=Year(now)%> -0;
	if(xYearLimitLower <= (xDate.substr(0,4) -0) && xYearLimitUpper >= (xDate.substr(0,4) -0)){
		xSelYY.value=xDate.substr(0,4);
	}
	xSelMM.value=xDate.substr(5,2);
	xSelDD.value=xDate.substr(8,2);
	afGetYoubi();
}
//新売上日変更処理
function afChgDate(xId){
	asSetActCol(xId);
	afGetYoubi();
}
//アクティブ行設定
function asSetActCol(xVal)
{
	$("#hidActCol").val(xVal);
}
//新売上日曜日出力処理
function afGetYoubi()
{
    var xIdx = $("#hidActCol").val() -0;
    cfSetWeekdayName_ById("idSelYY"+xIdx, "idSelMM"+xIdx, "idSelDD"+xIdx, "Youbi"+xIdx);
	return true;
}
  //合算チェックボックス押下処理
  function chkMathClick(xId)
  {
	if($("#chkDel" + xId).attr('disabled')==false){
		$("#chkDel" + xId).attr('disabled', 'disabled');
		
	}else{
		$("#chkDel" + xId).attr('disabled', '');
	}
	if($("#chkDelReimport" + xId).attr('disabled')==false){
	    $("#chkDelReimport" + xId).attr('disabled', 'disabled');
		
	}else{
	    $("#chkDelReimport" + xId).attr('disabled', '');
	}
  }
  //削除チェックボックス押下処理
  function chkDelClick(xId)
  {
	if($("#chkMath" + xId).attr('disabled')==false){
		$("#chkMath" + xId).attr('disabled', 'disabled');
	}else{
		$("#chkMath" + xId).attr('disabled', '');
	}
	if($("#chkDelReimport" + xId).attr('disabled')==false){
	    $("#chkDelReimport" + xId).attr('disabled', 'disabled');
		
	}else{
	    $("#chkDelReimport" + xId).attr('disabled', '');
	}
  }
  //削除(再取込可)チェックボックス押下処理
  function chkDelReimportClick(xId)
  {
      if($("#chkMath" + xId).attr('disabled')==false){
          $("#chkMath" + xId).attr('disabled', 'disabled');
      }else{
          $("#chkMath" + xId).attr('disabled', '');
      }
      if($("#chkDel" + xId).attr('disabled')==false){
          $("#chkDel" + xId).attr('disabled', 'disabled');
		
      }else{
          $("#chkDel" + xId).attr('disabled', '');
      }
  }
function asNewUribiCalClick(xId)
{
	asSetActCol(xId);
	var jTop	= $("#idNewUribi" + xId).position().top - 174;
	var jLeft	= $("#idNewUribi" + xId).position().left- 400;
	csSetCalender('idSelYY' + xId,'idSelMM' + xId,'idSelDD' + xId,'新売上日','',afGetYoubi,'<%= Clng(Left(apStrSysDate,4)) - URIAGE_YEARRANGE_INPUT %>','<%= Clng(Left(apStrSysDate,4))%>',jTop,jLeft);
}

//メニュー設定区分選択時処理
function asSetMenuCd(xIdx){

    $("#hidMeisai_MenuKbn" + xIdx).val($("#idMenuKbn" + xIdx + " input[name=lngMenuKbn" + xIdx + "]:checked").val());

}
  -->
</script>
<%
End Sub
%>