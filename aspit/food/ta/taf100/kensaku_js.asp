<!-- Rev 22.7.7 kensaku_js.asp -->

<%
'************************************************************************
'*  ファイル名　: kensaku_js.asp
'*  機能概要　　: 共通JavaScript関数
'*  備考　　　　:
'*  更新履歴　　: Rev 11.6.2 新規作成　by takaki
'************************************************************************
%>

<%
Sub asCreate_KensakuJavascript()
'************************************************************************
'*  ファイル名　: asCreate_KensakuJavascript.asp
'*  機能概要　　: 検索部JavaScript関数
'*  引数　　　	: 無し
'*  備考　　　　:
'*  更新履歴　　: Rev 11.6.2 新規作成 by takaki
'*  		    : Rev 15.2.17 売上入力改修 日報コメント入力機能追加 by 田中
'*  		    :             システム日付以降の検索制限を廃止し、
'*  		    :             前年度から翌年度までを検索対象に変更
'*  		    :             (カレンダーも同様)
'*  		    :             (バグ修正)検索押下時、検索条件開く/閉じる制御不具合
'*  		    :             を修正。
'*  		    : Rev 22.7.7  V2A9-301 iOS15・iPadOS15対応(s-1139) by中間
'************************************************************************
%>
<script Language="JavaScript">
<!--

var jJyoken;

//--- 検索実行
function afSearch()
{
	if (document.getElementById("divKensaku").style.display == 'none'){
	}else{
		//画像はOPENの画像に
		document.getElementById("imgSearchLayer").src = '<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA%>';
		document.getElementById("imgSearchLayer").alt = '出力条件を表示します';
		$("*[name=hidKensakuDisp]").val(0);
	}

  	//--- ボタン表示制御
  	$("#imgKensaku").toggle(false);			//--- 検索ボタン
  	$("#divKensaku").hide();
  	$("#divMeisai").hide();
  	$("#Ajax_divWait").show();

	asjSetCondition();
//	asjSetCookieKensakuData();	

	frmKensaku.hidShoriMode.value	= '1';
	frmKensaku.hidKensakuDisp.value = '0';	//--- 出力条件の表示制御
	frmKensaku.hidKensakuOn.value	= 1;	
	
	frmKensaku.action='default.asp';
	frmKensaku.submit();	
}
//--- 検索条件の保存
function asjSetCondition()
{
	var xTenpoKbn = frmKensaku.hidTenpoKbn.value;

	if (xTenpoKbn == 0){
 		csSetCookie("RdoJyoken",3);
 	}else{
		csSetCookie("RdoJyoken",$("input:radio[name=rdoJyoken]:checked").val());
	}
	
 	csSetCookie("SelectTenpo",$("#idTenpoSelector option:selected").val());
 	
}
//--- 処理なし
function asjSetCookieKensakuData(){ 

	//■検索条件全てを連想配列にして保存
    var kensakudata = new Array();
	var backflg;
	var count;
	
	backflg = frmKensaku.hidBackflg.value;
    count	= frmKensaku.hidCookieCount.value
    
    //--- 検索情報
    kensakudata['rdoJyoken'] = csGetCookie("RdoJyoken");			//--- 検索条件(売上日/店舗)
    kensakudata['selFromYear']	= frmKensaku.Taisyo_Year.value;		//--- 対象年(From)
    kensakudata['selFromMonth'] = frmKensaku.Taisyo_Month.value;	//--- 対象月(From)
    if(frmKensaku.Taisyo_Day){kensakudata['selFromDay']	= frmKensaku.Taisyo_Day.value;}	//--- 対象日(From)
        
    if(csGetCookie("RdoJyoken") == 2){	//--- 店舗ｾﾚｸﾄ番号
		//--- 検索条件：売上日
		kensakudata['TenpoCd']		  = 0;
		kensakudata['MeisaiselTenpo'] = 0;
	}else{
		//--- 検索条件：店舗
		kensakudata['TenpoCd']		  = frmKensaku.selTenpo.value;
		kensakudata['MeisaiselTenpo'] = frmKensaku.selTenpo.value;
 	}
 	
 	//--- その他情報
//    kensakudata['TenpoKbn'] = frmKensaku.hidTenpoKbn.value;	//--- 店舗区分
	kensakudata['nextSearchExecuteFlg'] = 1;				//--- 遷移先での検索実行ﾌﾗｸﾞ
 	
	//--- 帳票系に遷移する場合に必要な項目
	kensakudata['rdoDateJyoken'] = 3;		//--- 表示期間年度月度日ラジオ
	kensakudata['rdoDateKikan'] = 1;		//--- 表示期間単日範囲ラジオ
    kensakudata['selToYear']	 = jYear;		//--- 対象年(To)
    kensakudata['selToMonth']	 = jMonth;		//--- 対象月(To)
    kensakudata['selToDay']		 = jDay;		//--- 対象日(To)	

	//--- ﾄﾞﾘﾙﾀﾞｳﾝ用項目
	kensakudata['hidDispCount']	  = frmKensaku.hidDispCount.value;
    kensakudata['hidCookieCount'] = frmKensaku.hidCookieCount.value;
    kensakudata['hidBackflg']	  = frmKensaku.hidBackflg.value;
    kensakudata['hidKensakuOn']	  = frmKensaku.hidKensakuOn.value;
    kensakudata['hidSeniMot']	  = frmKensaku.hidSeniMot.value;
    kensakudata['hidSeniMot']	  = frmKensaku.hidSeniMot.value;

	
	// 検索条件のCookie保存
    csSetCookieDdown(kensakudata,backflg,count);
}
//リセット押下時
function asReset(xJyoken){
	document.frmKensaku.reset();
	if(frmKensaku.hidTenpoKbn.value != 0){
		xJyoken = afSetRdoJyokenWithCookie();
	}
	afInnerHTML(xJyoken);
	if (xJyoken == 3){
		afGetYoubi();
	}
}


//--- RdoJyokenの値をCookieから取得して設定する
function afSetRdoJyokenWithCookie(){
    var xJyoken;
    var xRdoJyokenValue = csLoadCookie("RdoJyoken", 2);
    $("input:radio[name=rdoJyoken]").val(xRdoJyokenValue);
    
    if (xRdoJyokenValue == 3){
        xJyoken = 2;
    }
    else {
        xJyoken = 3;
    }
    
    return xJyoken;
}


//--- 検索条件変更・入力リセット時
function afInnerHTML(apFlg)
{
//apFlg=3･･･売上日
//apFlg=2･･･店舗
var apstrHTML;
	//対象日
	if (<%= Trim(CStr(Session("ComType")))%> == 1){	
		apstrHTML = "<input type='text' name='Taisyo_Year' id='idFromYear' class='txtNum4' maxlength='4' value='<%= apstrYear%>'>";		
	}else{
		if (apFlg==3){
			apstrHTML = "<select size='1' name='Taisyo_Year' id='idFromYear' class='selNum5' onchange='afGetYoubi();'>";
		}else{
			apstrHTML = "<select size='1' name='Taisyo_Year' id='idFromYear' class='selNum5'>";
		}
		if (apFlg==1){
		}else{
		<%	for apintIdx = cint(left(apstrDateG_F,4)) - URIAGE_YEARRANGE_INPUT to cint(left(apstrDateG_T,4)) + URIAGE_YEARRANGE_INPUT
				if apintIdx = apstrYear then	%>
					apstrHTML = apstrHTML + "<option value='<%= apintIdx %>'><%= apintIdx %></option>";	
			<%	else	%>
					apstrHTML = apstrHTML + "<option value='<%= apintIdx %>'><%= apintIdx %></option>";
			<%	end if	
			next	%>
		}
	}
	if (apFlg!=1){
		apstrHTML = apstrHTML + "</select>&nbsp;年&nbsp;";
		if (apFlg==3){
			apstrHTML = apstrHTML + "<select name='Taisyo_Month' id='idFromMonth' size='1' class='selNum3' onchange='afGetYoubi();'>";
		}else{
			apstrHTML = apstrHTML + "<select name='Taisyo_Month' id='idFromMonth' size='1' class='selNum3'>";
		}
		<%	for apintIdx = 1 to 12	%>
			<%	if apintIdx = apstrMonth then	%>
					apstrHTML = apstrHTML + "<option value='<%= Right("00" & apintIdx, 2) %>'><%= apintIdx %></option>";
			<%	else	%>
					apstrHTML = apstrHTML + "<option value='<%= Right("00" & apintIdx, 2) %>'><%= apintIdx %></option>";
			<%	end if	%>
		<%	next	%>
			
		if (apFlg==3){
			apstrHTML = apstrHTML + "</select>&nbsp;月&nbsp;";
		}else{
			apstrHTML = apstrHTML + "</select>&nbsp;月度";
		}
	}
	if (apFlg==3){
		apstrHTML = apstrHTML + "<select name='Taisyo_Day' id='idFromDay' size='1' class='selNum3' onchange='afGetYoubi();'>";
	<%	for apintIdx = 1 to 31
			if apintIdx = apstrDay then	%>
				apstrHTML = apstrHTML + "<option value='<%= Right("00" & apintIdx, 2) %>'><%= apintIdx %></option>";
		<%	else	%>
				apstrHTML = apstrHTML + "<option value='<%= Right("00" & apintIdx, 2) %>'><%= apintIdx %></option>";
		<%	end if
		next	%>
		apstrHTML = apstrHTML + "</select>&nbsp;日&nbsp;<font id='Youbi'></font>&nbsp;&nbsp;&nbsp;";
		//ｶﾚﾝﾀﾞｰ画像
		apstrHTML= apstrHTML + "<img src='<%=G_CON_IMG_CALENDER%>' valign='middle' class='point imgCalender' alt='カレンダーを表示します'"
		apstrHTML= apstrHTML + " onclick=" + '"' + "csSetCalender('idFromYear','idFromMonth','idFromDay','売上日',null,afGetYoubi,'<%=Clng(cint(left(apstrDateG_F,4)) - URIAGE_YEARRANGE_INPUT)%>','<%=Clng(cint(left(apstrDateG_T,4)) + URIAGE_YEARRANGE_INPUT)%>',10,100);" + '"' + ">"

	}
	idTaisyo.innerHTML=apstrHTML;
	
	if (apFlg==1){
	}else{
		if (apFlg==2){
			frmKensaku.Taisyo_Year.value=<% = left(apstrGetudo,4) %>;
			frmKensaku.Taisyo_Month.value="<% = right(apstrGetudo,2) %>";
		}else{
			frmKensaku.Taisyo_Year.value=<% = left(apstrSysDate,4) %>;
			frmKensaku.Taisyo_Month.value="<% = mid(apstrSysDate,6,2) %>";
			frmKensaku.Taisyo_Day.value="<% = right(apstrSysDate,2) %>";
			 }
		 }
	if (<%=apintKBN%>==1){
	//■店舗リストの表示制御
	if (apFlg==2){
		document.getElementById('idTenpo').style.display = "";
	}else{
		document.getElementById('idTenpo').style.display = "none";
	}}
	
	if (apFlg==3){afGetYoubi();}
}

//対象日チェック
function afTaisyobiChk()
{
	var apstrChkDate;
	var apstrDay;
	var xTaisyoZennenDate;
	var xTaisyoYokunenDate;
	
	if (csjCheckYear()==false){return false};
	
	//日付妥当性ﾁｪｯｸ
	if (asChkDateYM()==false){return false};

	if(<%=apintKBN%>==1){
		if (frmKensaku.rdoJyoken[0].checked==true){
			<%csChkDate "frmKensaku.Taisyo_Year","frmKensaku.Taisyo_Month","frmKensaku.Taisyo_Day"%>	 
		}
	}
	return true;
}
//日付(年月）妥当性ﾁｪｯｸ
function asChkDateYM(){

	var xYear  = frmKensaku.Taisyo_Year.value;
	var xMonth = frmKensaku.Taisyo_Month.value;
	var xDay = 1;
	var xDate  = new Date(xYear,xMonth - 1,xDay);
	var chkMonth

	if (xYear==''){
		alert("日付の設定が誤っています");
		//--- ロックされていない場合のみセットフォーカス
		if(frmKensaku.Taisyo_Year.disabled == false){
			frmKensaku.Taisyo_Year.focus();
		}
		return false;
	}
	
	chkMonth = xDate.getMonth();
	if (xMonth - 1 != chkMonth){
		alert("日付の設定が誤っています");
		//--- ロックされていない場合のみセットフォーカス
		if(frmKensaku.Taisyo_Year.disabled == false){
			frmKensaku.Taisyo_Year.focus();
		}
		return false;
	}
}
	//曜日名表示
function afGetYoubi()
{
	<% csGetDayname "document.frmKensaku.Taisyo_Year", _
					"document.frmKensaku.Taisyo_Month", _
					"document.frmKensaku.Taisyo_Day","Youbi" %>
	return true;
}

//********************************************
//				for スマートフォン
//********************************************
//リセット押下時
function asReset_ForSmartPhone(xJyoken){
	document.frmKensaku.reset();
	if(frmKensaku.hidTenpoKbn.value != 0){
		xJyoken = afSetRdoJyokenWithCookie();
	}
	xJyoken = afSetRdoJyokenWithCookie();
	afInnerHTML_ForSmartPhone(xJyoken);
	if (xJyoken == 3){
		afGetYoubi();
	}
}

//--- 検索条件変更・入力リセット時
function afInnerHTML_ForSmartPhone(apFlg)
{
//apFlg=3･･･売上日
//apFlg=2･･･店舗
var apstrHTML;
	//対象日
	if (<%= Trim(CStr(Session("ComType")))%> == 1){	
		apstrHTML = "<input type='text' name='Taisyo_Year' id='idFromYear' class='txtNum4' maxlength='4' value='<%= apstrYear%>'>";		
	}else{
		if (apFlg==3){
			apstrHTML = "<select size='1' name='Taisyo_Year' id='idFromYear' class='selNum4' onchange='afGetYoubi();'>";
		}else{
			apstrHTML = "<select size='1' name='Taisyo_Year' id='idFromYear' class='selNum4'>";
		}
		if (apFlg==1){
		}else{
		<%	for apintIdx = cint(left(apstrDateG_F,4)) - URIAGE_YEARRANGE_INPUT to cint(left(apstrDateG_T,4)) + URIAGE_YEARRANGE_INPUT
				if apintIdx = apstrYear then	%>
					apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";	
			<%	else	%>
					apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
			<%	end if	
			next	%>
		}
	}
	if (apFlg!=1){
		apstrHTML = apstrHTML + "</select>&nbsp;年&nbsp;";
		if (apFlg==3){
			apstrHTML = apstrHTML + "<select name='Taisyo_Month' id='idFromMonth' size='1' class='selNum2' onchange='afGetYoubi();'>";
		}else{
			apstrHTML = apstrHTML + "<select name='Taisyo_Month' id='idFromMonth' size='1' class='selNum2'>";
		}
		<%	for apintIdx = 1 to 12	%>
			<%	if apintIdx = apstrMonth then	%>
					apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
			<%	else	%>
					apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
			<%	end if	%>
		<%	next	%>
			
		if (apFlg==3){
			apstrHTML = apstrHTML + "</select>&nbsp;月&nbsp;";
		}else{
			apstrHTML = apstrHTML + "</select>&nbsp;月度";
		}
	}
	if (apFlg==3){
		apstrHTML = apstrHTML + "<select name='Taisyo_Day' id='idFromDay' size='1' class='selNum2' onchange='afGetYoubi();'>";
	<%	for apintIdx = 1 to 31
			if apintIdx = apstrDay then	%>
				apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
		<%	else	%>
				apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
		<%	end if
		next	%>
		apstrHTML = apstrHTML + "</select>&nbsp;日&nbsp;<font id='Youbi'></font>　&nbsp;";
		//ｶﾚﾝﾀﾞｰ画像
		apstrHTML= apstrHTML + "<img src='<%=G_CON_IMG_CALENDER%>' valign='middle' class='point imgCalender' alt='カレンダーを表示します'"
		apstrHTML= apstrHTML + " onclick=" + '"' + "csSetCalender('idFromYear','idFromMonth','idFromDay','売上日',null,afGetYoubi,'<%=Clng(cint(left(apstrDateG_F,4)) - URIAGE_YEARRANGE_INPUT)%>','<%=Clng(cint(left(apstrDateG_T,4)) + URIAGE_YEARRANGE_INPUT)%>',0,0);" + '"' + ">"

	}
	idTaisyo.innerHTML=apstrHTML;
	
	if (apFlg==1){
	}else{
		if (apFlg==2){
			frmKensaku.Taisyo_Year.value=<% = left(apstrGetudo,4) %>;
			frmKensaku.Taisyo_Month.value="<% = right(apstrGetudo,2) %>";
		}else{
			frmKensaku.Taisyo_Year.value=<% = left(apstrSysDate,4) %>;
			frmKensaku.Taisyo_Month.value="<% = mid(apstrSysDate,6,2) %>";
			frmKensaku.Taisyo_Day.value="<% = right(apstrSysDate,2) %>";
			 }
		 }
	if (<%=apintKBN%>==1){
	//■店舗リストの表示制御
	if (apFlg==2){
		document.getElementById('idTenpo').style.display = "";
	}else{
		document.getElementById('idTenpo').style.display = "none";
	}}
	
	if (apFlg==3){afGetYoubi();}
}
//-->
</script>
<%
End Sub
%>