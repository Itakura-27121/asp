<!-- Rev 11.7.13 kensaku_js.asp -->

<%
'************************************************************************
'*  ファイル名　: kensaku_js.asp
'*  機能概要　　: 共通JavaScript関数
'*  備考　　　　:
'*  更新履歴　　: Rev 11.7.13 新規作成　by takaki
'************************************************************************
%>

<%
Sub asCreate_KensakuJavascript()
'************************************************************************
'*  ファイル名　: asCreate_KensakuJavascript.asp
'*  機能概要　　: 検索部JavaScript関数
'*  引数　　　	: 無し
'*  備考　　　　:
'*  更新履歴　　: Rev 11.7.13 新規作成 by takaki
'************************************************************************
%>
<script Language="JavaScript">
<!--

//--- 検索実行
function afSearch()
{

  	//--- 表示制御
  	$("#imgKensaku").toggle(false);		//--- 検索ボタン
	$("#imgUpdate").toggle(false);		//--- 更新ボタン

	asjSetCookie();
	
	frmKensaku.hidShoriMode.value	= '1';
	frmKensaku.hidKensakuDisp.value = '0';	//--- 出力条件の表示制御
	frmKensaku.hidKensakuOn.value	= 1;	
	
	frmKensaku.action='default.asp';
	frmKensaku.submit();	
}
//--- 検索条件の保存
function asjSetCookie()
{
	csSetCookie("RdoMst",$("input:radio[name=rdoMst]:checked").val());
	csSetCookie("RdoInputKbn",$("input:radio[name=rdoInputKbn]:checked").val());
}

//--- 検索条件の読み込み(ﾒﾆｭｰ遷移からの初期表示時)
function asjGetLoadCookie()
{
	var jRdoVal;
	var jSelVal;
	
	frmKensaku.selFromYear.value  = frmKensaku.hidLoadYear.value;	//--- 年
	frmKensaku.selFromMonth.value = frmKensaku.hidLoadMonth.value;	//--- 月
	frmKensaku.selFromDay.value   = frmKensaku.hidLoadDay.value;	//--- 日

	jRdoVal = frmKensaku.hidLoadMstSet.value;	 //--- ﾏｽﾀ設定
	if (jRdoVal == ''){jRdoVal=1}
	frmKensaku.rdoMst[jRdoVal-1].checked = true;

	//--- 本部ログイン時
<%	if apintLogonTenpoKbn = 1 then
%>		jSelVal = frmKensaku.hidLoadTenpo.value; //--- 選択店舗
		if(jSelVal==""){
			frmKensaku.selTenpo.value = 0;
		}else{
			if (jSelVal == 0){
				frmKensaku.selTenpo.options[0].selected = true;
			}else{
				frmKensaku.selTenpo.value = jSelVal;
			}
		}
<%	end if
%>	
	jRdoVal = frmKensaku.hidLoadInputKbn.value;	 //--- 入力区分
	if (jRdoVal == ''){jRdoVal=1}
	frmKensaku.rdoInputKbn[jRdoVal-1].checked = true;
}

//リセット押下時
function asReset(){
	asjGetLoadCookie();
	afGetYoubi();
}

//対象日チェック
function afTaisyobiChk()
{
	var apstrChkDate;
	var apstrDay;

	if (csjCheckYear()==false){return false};

	//日付妥当性ﾁｪｯｸ
	<% csChkDate "document.frmKensaku.selFromYear", _
					"document.frmKensaku.selFromMonth", _
					"document.frmKensaku.selFromDay"%>
	
	//システム日付以降はエラー
	if (afSysDateCompare(frmKensaku.selFromYear,frmKensaku.selFromMonth,frmKensaku.selFromDay)==false){return false};
	<%csChkDate "frmKensaku.selFromYear","frmKensaku.selFromMonth","frmKensaku.selFromDay"%>	 
	return true;
}

//システム日付大小比較チェック
function afSysDateCompare(xYear,xMonth,xDay)
{
	var xSysYear = document.frmKensaku.hidSysYear.value;
	var xSysMonth = document.frmKensaku.hidSysMonth.value;
	var xSysDay = document.frmKensaku.hidSysDay.value;
	var xGetuY = document.frmKensaku.hidGatudoy.value;
	var xGetuM = document.frmKensaku.hidGatudoPm.value;
	var xGetuD = document.frmKensaku.hidGatudoPd.value;
	var xGetDate
	var xSysDate;
	var xTaisyoTo;
	
	//システム月のフォーマット
	xSysDate = xSysYear;
	if (xSysMonth.length == 1){
		xSysDate = xSysDate + "0" + xSysMonth;
	}else{
		xSysDate = xSysDate + xSysMonth;
	}
	
	//システム日のフォーマット
	if (xSysDay.length == 1){
		xSysDate = xSysDate + "0" + xSysDay;
	}else{
		xSysDate = xSysDate + xSysDay;
	}
	
	//対象月TOのフォーマット
	xTaisyo = xYear.value;
	if (xMonth.value.length == 1){
		xTaisyo = xTaisyo + "0" + xMonth.value;
	}else{
		xTaisyo = xTaisyo + xMonth.value;
	}
	
	//対象日TOのフォーマット
	if (xDay.value.length == 1){
		xTaisyo = xTaisyo + "0" + xDay.value;
	}else{
		xTaisyo = xTaisyo + xDay.value;
	}
	//月のフォーマット
	xGetDate = xSysYear;
	if (xGetuM.length == 1){
		xGetDate = xGetDate + "0" + xGetuM;
	}else{
		xGetDate = xGetDate + xGetuM;
	}
	
	//日のフォーマット
	if (xGetuD.length == 1){
		xGetDate = xGetDate + "0" + xGetuD;
	}else{
		xGetDate = xGetDate + xGetuD;
	}
	//大小比較
	if (eval(xTaisyo) > eval(xSysDate)){
		if(frmKensaku.selFromYear.disabled == false){
			frmKensaku.selFromYear.focus();
		}
		alert("今日の日付以降は入力できません");
		return false;
	}
	//if (eval(xTaisyo) < eval(xGetDate)){
	//	alert("前々月以前は入力できません");
	//	return false;
	//}
	return true;
}
	//曜日名表示
function afGetYoubi()
{
	<% csGetDayname "document.frmKensaku.idFromYear", _
					"document.frmKensaku.idFromMonth", _
					"document.frmKensaku.idFromDay","Youbi" %>
	return true;
}

//-->
</script>
<%
End Sub
%>