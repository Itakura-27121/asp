<!-- js_common.asp Rev 11.6.16 -->

<%
'************************************************************************
'*  ファイル名　  : js_common.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 共通JavaScript関数
'*  備考　　　　　:
'*  更新履歴　　　: 2011/06/16 Ver 001 版数を001とする by T.Yamamura
'************************************************************************
%>

<%
Sub asCreateJavascriptMeisai()
'************************************************************************
'*  関数名　　: Sub asCreateJavascript_Command() 
'*  版数　　　: 001
'*  機能概要　: JavaScript関数
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/06/16 Ver 001 版数を001とする by T.Yamamura
'************************************************************************
%>
<script Language="JavaScript">
<!--
//hidden設定処理
function jsSetHiddenMeisai1() {
		document.frmKensaku.hidrdoHizuke.value = $("input[name=rdoDateJyoken]:checked").val();//表示順
		document.frmKensaku.hidrdoKikan.value = $("input[name=rdoDateKikan]:checked").val();//日付
		var  jselTenpo
		jselTenpo = asGetMultipleValueMeisai(document.frmKensaku.selTenpo);
		document.frmKensaku.hidTenpoCd.value = jselTenpo; //検索店舗ＩＤ
		
	    var index = document.frmMeisai.selMeisaiTenpo.selectedIndex;
	    var Tenpo = document.frmMeisai.elements["arrMeisaiTenpo[" + index + "]"].value;
	    //var Kigyo = document.frmMeisai.elements["arrMeisaiKigyo[" + index + "]"].value;
		document.frmKensaku.hidMeisaiselTenpo.value = Tenpo; //明細店舗CD
		//document.frmKensaku.hidMeisaiselKigyo.value = Kigyo; //明細企業CD			
 		document.frmKensaku.hidFromYear.value       = document.frmKensaku.selFromYear.value;       //期間(年FROM)
		document.frmKensaku.hidToYear.value         = document.frmKensaku.selToYear.value;         //期間(年TO)		
		document.frmKensaku.hidFromMonth.value      = document.frmKensaku.selFromMonth.value;      //期間(月FROM)
		document.frmKensaku.hidToMonth.value        = document.frmKensaku.selToMonth.value;        //期間(月TO)			
		document.frmKensaku.hidFromDay.value        = document.frmKensaku.selFromDay.value;        //期間(日FROM)
		document.frmKensaku.hidToDay.value          = document.frmKensaku.selToDay.value;          //期間(年TO)		
		document.frmKensaku.rdoMeisaijun.value      = $("input[name=rdoMeisaijun]:checked").val();  //出力内容
		document.frmKensaku.rdoShuturyoku.value     = $("input[name=rdoShuturyoku]:checked").val();//明細出力順
		
}

//multibox値設定関数
function asGetMultipleValueMeisai(vObject){
	var jLength = vObject.length;
	var jValueTxt = '';
	var jValueName ='';
	
	if (jLength > 0){

		if (vObject[0].selected == true){
		//選択無しが一つでもあれば、0を返す
			return 0;
		}
		for (var jIdx=0; jIdx < jLength; jIdx++){	
			if (vObject[jIdx].selected == true){
			//選択されている
				if (jValueTxt == ''){
					jValueTxt = jValueTxt + vObject[jIdx].value;
					jValueName = jValueName + vObject[jIdx].text;
				} else {
					jValueTxt = jValueTxt + ',' + vObject[jIdx].value;
					jValueName = jValueName + ',' + vObject[jIdx].text;
				}
			}
		}
	}else{
		jValueTxt = vObject.value;
	}
	return jValueTxt;
}

//multibox値設定関数
function asLinkSubmit(vUrl,vKbn){

    kensakudata = new Array();
    var  count
    
    count = frmKensaku.hidCookieCount.value;
    if (vKbn == 1) {
		kensakudata['rdoInputKbn'] = '1';
        csSetCookieDdown(kensakudata,0,count);
    } else if (vKbn == 2) {
        kensakudata['rdoInputKbn'] = '2';
        csSetCookieDdown(kensakudata,0,count);
    } else if (vKbn == 3) {
        kensakudata['chkTaishouTorikeshi'] = '1';
        csSetCookieDdown(kensakudata,0,count);
    } else if (vKbn == 4) {
        kensakudata['chkTaishouTorikeshi'] = '2';
        csSetCookieDdown(kensakudata,0,count);
    } else if (vKbn == 5) {
        kensakudata['chkTaishouTorikeshi'] = '3';
        csSetCookieDdown(kensakudata,0,count);
    } else if (vKbn == 6) {
        kensakudata['chkTaishouTorikeshi'] = '4';
        csSetCookieDdown(kensakudata,0,count);
    } else if (vKbn == 7) {
        kensakudata['chkTaishouTorikeshi'] = '5';
        csSetCookieDdown(kensakudata,0,count);
    } 
		
	document.frmKensaku.action = vUrl;
	document.frmKensaku.submit();
	
}

-->
</script>
<%
End Sub
%>