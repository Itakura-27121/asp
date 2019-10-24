<!-- Rev 11.6.28 meisai_js.asp -->
<%
'************************************************************************
'*  ファイル名　  : meisai_js.asp
'*  機能概要　　　: 明細画面用JavaScript
'*  備考　　　　　:
'*  更新履歴　　  : Rev 11.6.28 新規作成  by takaki
'*			　　  : Rev 12.11.9 新iOS対応（ﾊﾞｸﾞ修正） by 高木
'************************************************************************
%>

<%
Sub asCreateJavascriptForMeisai()
'************************************************************************
'*  関数名　　: Sub asCreateJavascriptForMeisai() 
'*  機能概要　: 明細画面用JavaScript関数
'*  備考　　　:
'*  更新履歴  : Rev 11.6.28 新規作成  by takaki
'*			　: Rev 12.11.9 新iOS対応（ﾊﾞｸﾞ修正） by 高木
'************************************************************************
%>
<script Language="JavaScript">
<!--

// ==========================================
// 機能概要: 画面遷移リンク押下
// ==========================================
function asjLinkOnClick(jURL,jKigyouCD,jTenpoCD,jSelTenpoIdx,jYear,jMonth,jDay,jJyoken,jInputKbn){
// 引数	: jURL			- 遷移先URL
//		: jKigyouCD		- ﾛｸﾞｵﾝ企業CD
//		: jTenpoCD		- 店舗CD
//		: jSelTenpoIdx	- 店舗ｾﾚｸﾄ番号
//		: jYear			- 日付（年）
//		: jMonth		- 日付（月）
//		: jDay			- 日付（日）
//		: jJyoken		- 検索条件
//		: jInputKbn		- 入力区分(0:未使用、1:値割引明細、2:支払内訳)
	
	//■
	frmMeisai.hidKensakuOn.value		 = 0;
	frmMeisai.nextSearchExecuteFlg.value = 1;
			  
	//■画面遷移用cookie保存
	asjSetCookieForLink(jKigyouCD,jTenpoCD,jSelTenpoIdx,jYear,jMonth,jDay,jJyoken,jInputKbn);
	
			
	frmMeisai.action = jURL;	//--- action先を指定
	frmMeisai.submit();			//--- formをsubmit
}

function asjSetCookieForLink(jKigyouCD,jTenpoCD,jSelTenpoIdx,jYear,jMonth,jDay,jJyoken,jInputKbn){ 
// 引数	: jKigyouCD		- ﾛｸﾞｵﾝ企業CD
//		: jTenpoCD		- 店舗CD
//		: jSelTenpoIdx	- 店舗ｾﾚｸﾄ番号
//		: jYear			- 日付（年）
//		: jMonth		- 日付（月）
//		: jDay			- 日付（日）
//		: jJyoken		- 検索条件
//		: jInputKbn		- 入力区分(0:未使用、1:値割引明細、2:支払内訳)

	//■検索条件全てを連想配列にして保存
    var kensakudata = new Array();
	var backflg;
	var count;
	var rdoJyoken = csGetCookie("RdoJyoken");
	
	backflg = frmMeisai.hidBackflg.value;
    count	= frmMeisai.hidCookieCount.value

    //--- 検索情報
    
    kensakudata['rdoJyoken'] = rdoJyoken; //--- 検索条件(売上日/店舗)
    kensakudata['selFromYear']	= jYear;				 //--- 対象年(From)
    kensakudata['selFromMonth'] = jMonth;				 //--- 対象月(From)
    kensakudata['selFromDay']	= jDay;					 //--- 対象日(From)
    if (rdoJyoken == 3) {								 //--- 月度
		kensakudata['selGastudoMonth'] = $("#idFromMonth").val();
    }
	kensakudata['TenpoCd']		  = jSelTenpoIdx;		 //--- 選択店舗Index
	kensakudata['MeisaiselTenpo'] = jTenpoCD;			 //--- 選択店舗CD
	
	if (jInputKbn != 0){
		kensakudata['rdoMstSet']   = 2;					 //--- マスタ設定(全て)
		kensakudata['rdoInputKbn'] = jInputKbn;			 //--- 入力区分
	}
 	
 	//--- その他情報
    kensakudata['TenpoKbn'] = frmKensaku.hidTenpoKbn.value;	//--- 店舗区分
	kensakudata['nextSearchExecuteFlg'] = 1;				//--- 遷移先での検索実行ﾌﾗｸﾞ
	
	//--- 帳票系に遷移する場合に必要な項目
	kensakudata['rdoDateJyoken'] = 3;			//--- 表示期間年度月度日ﾗｼﾞｵ
	kensakudata['rdoDateKikan']  = 1;			//--- 表示期間単日範囲ﾗｼﾞｵ
    kensakudata['selToYear']	 = jYear;		//--- 対象年(To)
    kensakudata['selToMonth']	 = jMonth;		//--- 対象月(To)
    kensakudata['selToDay']		 = jDay;		//--- 対象日(To)
    kensakudata['KigyoCd']		 = jKigyouCD;	//--- ﾛｸﾞｵﾝ企業CD
 	
	//--- ﾄﾞﾘﾙﾀﾞｳﾝ用項目
	kensakudata['hidDispCount']	  = frmKensaku.hidDispCount.value;
    kensakudata['hidCookieCount'] = frmKensaku.hidCookieCount.value;
    kensakudata['hidBackflg']	  = frmKensaku.hidBackflg.value;
    kensakudata['hidKensakuOn']	  = frmKensaku.hidKensakuOn.value;
    kensakudata['hidSeniMot']	  = frmKensaku.hidSeniMot.value;
	
	// 検索条件のCookie保存
    csSetCookieDdown(kensakudata,backflg,count);
}
-->
</script>
<%
End Sub
%>