<%
'************************************************************************
'*  ファイル名    : javascript.asp
'*  機能概要      : Javascript
'*  備考          :
'*  更新履歴      : 2009/11/4 Ver 001 新規作成  by Seike
'*                : 2010/07/12 Rev 10.7.12 食材情報を追加
'*                :						   全角→半角チェックの修正
'*                :						   PB/NB分類・非公開/公開項目追加　by 神田
'*                : 2014/07/02 Rev 14.7.02 食の安心２次対応　by 樋野
'*                : Rev 20.11.13 No.165 食の安心情報サービスへのアレルゲン一覧表の機能追加（s-1037） by 鈴木
'************************************************************************
%>

<script language="JavaScript">
<!--

//■全角文字を半角に直す■
function cfToHankaku(apData)
{
	var xValue = apData.value;
	var ZenByte = "あ".length;
	var zenkaku = "０１２３４５６７８９．－：ＡＢＣＤＥＦＧＨＩＪＫＬＭＮＯＰＱＲＳＴＵＶＷＸＹＺｂｃｄｆｇｈｊｋｌｍｎｐｑｒｓｔｖｗｘｙｚ";
	var hankaku = "0123456789.-:ABCDEFDHIJKLNMOPQRSTUVWXYZbcdfghjklmnpqrstvwxyz";
	
	for(cnt=0;cnt<=hankaku.length-1;cnt++){
	  chktarget = zenkaku.substring(cnt*ZenByte,cnt*ZenByte+ZenByte);
	  while(xValue.indexOf(chktarget) >= 0){
	    xValue = xValue.substring(0,xValue.indexOf(chktarget))
	             + hankaku.charAt(cnt)
	             + xValue.substring(xValue.indexOf(chktarget)
	             + ZenByte,xValue.length);
	  }
	}
	apData.value=xValue;
	return true;
}
//■全選択チェックボックス押下時処理■
function afAllSelectChk(){
	var apIdx = 1;
	var apFlg;
	var xNumber
	var xValue
	 //全選択
	if (document.frmGotoSelect.list_chk_all.checked==true) {
		apFlg=true;
		for (xNumber = 0; xNumber < 6; xNumber++) {
			document.frmGotoSelect.hidSentaku[xNumber].value=1
		}
	}
	//全解除
	else {
		apFlg=false;
		for (xNumber = 0; xNumber < 6; xNumber++) {
			document.frmGotoSelect.hidSentaku[xNumber].value=0
		}
	}
	while (apIdx <= document.frmGotoSelect.hidRecCnt.value){
		document.frmGotoSelect.elements["list_chk" + apIdx].checked = apFlg;
		apIdx++;
	}
	return true;
}
//▼メインカテゴリ押下時サブカテゴリ表示▼
//■商品情報■
function afchangeSubCtgry_Item(){
	if (document.getElementById('divItem').style.display=='inline'){
		document.getElementById('divItem').style.display='none';
		document.getElementById('ItemButtonOff').style.display='inline';
		document.getElementById('ItemButtonOn').style.display='none';
	}else{
		document.getElementById('divItem').style.display='inline';
		document.getElementById('ItemButtonOn').style.display='inline';
		document.getElementById('ItemButtonOff').style.display='none';
	}
}
//■ITF情報■
function afchangeSubCtgry_ITF(){
	if (document.getElementById('divITF').style.display=='inline'){
		document.getElementById('divITF').style.display='none';
		document.getElementById('ITFButtonOff').style.display='inline';
		document.getElementById('ITFButtonOn').style.display='none';
	}else{
		document.getElementById('divITF').style.display='inline';
		document.getElementById('ITFButtonOn').style.display='inline';
		document.getElementById('ITFButtonOff').style.display='none';
	}
}
//■内訳情報■
function afchangeSubCtgry_Naiyaku(){
	if (document.getElementById('divNaiyaku').style.display=='inline'){
		document.getElementById('divNaiyaku').style.display='none';
		document.getElementById('NaiyakuButtonOff').style.display='inline';
		document.getElementById('NaiyakuButtonOn').style.display='none';
	}else{
		document.getElementById('divNaiyaku').style.display='inline';
		document.getElementById('NaiyakuButtonOn').style.display='inline';
		document.getElementById('NaiyakuButtonOff').style.display='none';
	}
}
//■画像添付ファイル情報■
function afchangeSubCtgry_Imgfile(xint){
	if (document.getElementById('divImg').style.display=='inline'){
		document.getElementById('divImg').style.display='none';
		document.getElementById('ImgfileButtonOff').style.display='inline';
		document.getElementById('ImgfileButtonOn').style.display='none';
	}else{
		document.getElementById('divImg').style.display='inline';
		document.getElementById('ImgfileButtonOn').style.display='inline';
		document.getElementById('ImgfileButtonOff').style.display='none';
	}
}

//■食材マスタ情報■
function afchangeSubCtgry_FoodMst(xint){
	if (document.getElementById('divFood').style.display=='inline'){
		document.getElementById('divFood').style.display='none';
		document.getElementById('FoodMstButtonOff').style.display='inline';
		document.getElementById('FoodMstButtonOn').style.display='none';
	}else{
		document.getElementById('divFood').style.display='inline';
		document.getElementById('FoodMstButtonOn').style.display='inline';
		document.getElementById('FoodMstButtonOff').style.display='none';
	}
}


//■押されたボタンのカテゴリーCDの値を取得(商品情報)■
function afSetHyoziItem(xint,Cheked){
	var xTotal
	var xValue=document.frmGotoSelect.hidItem.value.split(",");	
	//■チェックされた時は単純に追加してボタン切替■
	if (Cheked==0){
		if(xValue==''){
			xValue=xint;
		}else{
			xValue=xValue + ',' + xint
		}
		xTotal=xValue
		//■表示、非表示■
		document.getElementById('SubItem'+ xint + 'off').style.display='inline'
		document.getElementById('SubItem'+ xint + 'on').style.display='none'
	//■チェックが外された時は検索して排除してボタン切替■
	}else{
		for (i = 0; i < xValue.length; i = i +1)
		{
			if (xValue[i]!=xint){
				if(xTotal == null){
					xTotal = xValue[i]
				}else{
					xTotal = xTotal + "," + xValue[i]
				}
			}
		}
		if(xTotal!=undefined){
			document.frmGotoSelect.hidItem.value=xTotal
		}else{
			xTotal=999
		}
		//■表示、非表示■
		document.getElementById('SubItem'+ xint + 'on').style.display='inline'
		document.getElementById('SubItem'+ xint + 'off').style.display='none'
	}
	//■値をセレクトアイテムに渡す■
	document.frmGotoSelect.hidItem.value=xTotal
	parent.fraselect_item.frmSelectReload.hidItem.value=xTotal
	
	//■選択チェックをセレクトアイテムに渡す■
	var xNumber
	var xValue
	for (xNumber = 0; xNumber < 6; xNumber++) {
		if (xNumber==0){
		xValue = document.frmGotoSelect.hidSentaku[xNumber].value
		}else{
		xValue = xValue + ',' + document.frmGotoSelect.hidSentaku[xNumber].value
		}
	}
	parent.fraselect_item.frmSelectReload.hidSentaku.value=xValue
}

//■押されたボタンのカテゴリーCDの値を取得(ITF情報)■
function afSetHyoziITF(xint,Cheked){
	var xTotal
	var xValue=document.frmGotoSelect.hidITF.value.split(",");
	//■チェックされた時は単純に追加してボタン切替■
	if (Cheked==0){
		if(xValue==''){
			xValue=xint;
		}else{
			xValue=xValue + ',' + xint
		}
		document.getElementById('SubITF'+ xint + 'on').style.display='none'
		document.getElementById('SubITF'+ xint + 'off').style.display='inline'
		xTotal=xValue
	//■チェックが外された時は検索して排除してボタン切替■
	}else{
		for (i = 0; i < xValue.length; i = i +1){
			if (xValue[i]!=xint){
				if(xTotal == null){
					xTotal = xValue[i]
				}else{
					xTotal = xTotal + "," + xValue[i]
				}
			}
		}
		if(xTotal!=undefined){
			document.frmGotoSelect.hidITF.value=xTotal
		}else{
			xTotal=999
		}
		document.getElementById('SubITF'+ xint + 'on').style.display='inline'
		document.getElementById('SubITF'+ xint + 'off').style.display='none'
	}
	//■値をセレクトアイテムに渡す■
	document.frmGotoSelect.hidITF.value=xTotal
	parent.fraselect_item.frmSelectReload.hidITF.value=xTotal
	//■選択チェックをセレクトアイテムに渡す■
	var xNumber
	var xValue
	for (xNumber = 0; xNumber < 6; xNumber++) {
		if (xNumber==0){
		xValue = document.frmGotoSelect.hidSentaku[xNumber].value
		}else{
		xValue = xValue + ',' + document.frmGotoSelect.hidSentaku[xNumber].value
		}
	}
	parent.fraselect_item.frmSelectReload.hidSentaku.value=xValue
}

//■押されたボタンのカテゴリーCDの値を取得(内訳情報)■
function afSetHyoziNaiyaku(xint){
	var xValue;
	//■チェックされた時は1にしてボタン切替■
	if (xint==0){
		xValue=1;
		document.getElementById('SubNaiyakuon').style.display='inline'
		document.getElementById('SubNaiyakuoff').style.display='none'
		xTotal=xValue
	//■チェックが外された時は0にしてボタン切替■
	}else{
		xValue=0;
		document.getElementById('SubNaiyakuon').style.display='none'
		document.getElementById('SubNaiyakuoff').style.display='inline'
	}
	//■値をセレクトアイテムに渡す■
	document.frmGotoSelect.hidNaiyaku.value=xValue
	parent.fraselect_item.frmSelectReload.hidNaiyaku.value=xValue
	//■選択チェックをセレクトアイテムに渡す■
	var xNumber
	var xValue
	for (xNumber = 0; xNumber < 6; xNumber++) {
		if (xNumber==0){
		xValue = document.frmGotoSelect.hidSentaku[xNumber].value
		}else{
		xValue = xValue + ',' + document.frmGotoSelect.hidSentaku[xNumber].value
		}
	}
	parent.fraselect_item.frmSelectReload.hidSentaku.value=xValue
}

//■押されたボタンのカテゴリーCDの値を取得(画像情報)■
function afSetHyoziImgfile(xint){
	var xValue;
	//■チェックされた時は1にしてボタン切替■
	if (xint==0){
		xValue=1;
		document.getElementById('SubImgfileon').style.display='inline'
		document.getElementById('SubImgfileoff').style.display='none'
		xTotal=xValue
		
	//■チェックが外された時は0にしてボタン切替■
	}else{
		xValue=0;
		document.getElementById('SubImgfileon').style.display='none'
		document.getElementById('SubImgfileoff').style.display='inline'
	}
	//■値をセレクトアイテムに渡す■
	document.frmGotoSelect.hidImgfile.value=xValue
	parent.fraselect_item.frmSelectReload.hidImgfile.value=xValue
	//■選択チェックをセレクトアイテムに渡す■
	var xNumber
	var xValue
	for (xNumber = 0; xNumber < 6; xNumber++) {
		if (xNumber==0){
		xValue = document.frmGotoSelect.hidSentaku[xNumber].value
		}else{
		xValue = xValue + ',' + document.frmGotoSelect.hidSentaku[xNumber].value
		}
	}
	parent.fraselect_item.frmSelectReload.hidSentaku.value=xValue
}


//■押されたボタンのカテゴリーCDの値を取得(食材マスタ情報)■
function afSetHyoziFoodMst(xint,Cheked){

	var xTotal
	var xValue=document.frmGotoSelect.hidFoodMst.value.split(",");
	//■チェックされた時は単純に追加してボタン切替■
	if (Cheked==0){
		if(xValue==''){
			xValue=xint;
		}else{
			xValue=xValue + ',' + xint
		}
		document.getElementById('SubFood'+ xint + 'on').style.display='none'
		document.getElementById('SubFood'+ xint + 'off').style.display='inline'
		xTotal=xValue
	//■チェックが外された時は検索して排除してボタン切替■
	}else{
		for (i = 0; i < xValue.length; i = i +1){
			if (xValue[i]!=xint){
				if(xTotal == null){
					xTotal = xValue[i]
				}else{
					xTotal = xTotal + "," + xValue[i]
				}
			}
		}
		if(xTotal!=undefined){
			document.frmGotoSelect.hidFoodMst.value=xTotal
		}else{
			xTotal=999
		}
		document.getElementById('SubFood'+ xint + 'on').style.display='inline'
		document.getElementById('SubFood'+ xint + 'off').style.display='none'
	}
	//■値をセレクトアイテムに渡す■
	document.frmGotoSelect.hidFoodMst.value=xTotal
	parent.fraselect_item.frmSelectReload.hidFoodMst.value=xTotal
	//■選択チェックをセレクトアイテムに渡す■
	var xNumber
	var xValue
	for (xNumber = 0; xNumber < 6; xNumber++) {
		if (xNumber==0){
		xValue = document.frmGotoSelect.hidSentaku[xNumber].value
		}else{
		xValue = xValue + ',' + document.frmGotoSelect.hidSentaku[xNumber].value
		}
	}
	parent.fraselect_item.frmSelectReload.hidSentaku.value=xValue
}


//■非公開対象の切替■
function afchangeHikoukaiTaisyo(intdata){
	//■同じradioをクリックした時は回避■
	if (intdata!=document.frmChangetbl.hidShoriTblflg.value)
		{
		//■値が変化していたら確認■
		if (document.frmChangetbl.hidChangeflg.value==1){
			//■処理するテーブルを変更して再読み込み■
			if (confirm('未登録の変更は破棄されます。よろしいですか?')==true){
				if (intdata=='1'){
					document.frmChangetbl.hidShoriTblflg.value=1
					document.frmChangetbl.submit()
				}else{
					document.frmChangetbl.hidShoriTblflg.value=0
					document.frmChangetbl.submit()
				}
			//■ボタンを元に戻す■
			}else{
				document.frmChangetbl.rdoHikoukaiSenatku[document.frmChangetbl.hidShoriTblflg.value].checked=true
			}
		//■値の変化がない場合は確認せず処理実行■
		}else{
			//■処理するテーブルを変更して再読み込み■
			if (intdata=='1'){
				document.frmChangetbl.hidShoriTblflg.value=1
				document.frmChangetbl.submit()
			}else{
				document.frmChangetbl.hidShoriTblflg.value=0
				document.frmChangetbl.submit()
			}
		}
	}
}

//■非公開項目/公開項目の切替■
function afchangeKoumokuSentaku(intdata){
	//■同じradioをクリックした時は回避■
	if (intdata!=document.frmChangetbl.hidKoumokuSentaku.value)
		{
		//■値が変化していたら確認■
		if (document.frmChangetbl.hidChangeflg.value==1){
			//■処理するテーブルを変更して再読み込み■
			if (confirm('未登録の変更は破棄されます。よろしいですか?')==true){
				if (intdata=='1'){
					document.frmChangetbl.hidKoumokuSentaku.value=1
					document.frmChangetbl.submit()
				}else{
					document.frmChangetbl.hidKoumokuSentaku.value=0
					document.frmChangetbl.submit()
				}
			//■ボタンを元に戻す■
			}else{
				document.frmChangetbl.rdoKoumokuSentaku[document.frmChangetbl.hidKoumokuSentaku.value].checked=true
			}
		//■値の変化がない場合は確認せず処理実行■
		}else{
			//■処理するテーブルを変更して再読み込み■
			if (intdata=='1'){
				document.frmChangetbl.hidKoumokuSentaku.value=1
				document.frmChangetbl.submit()
			}else{
				document.frmChangetbl.hidKoumokuSentaku.value=0
				document.frmChangetbl.submit()
			}
		}
	}
}

//■PB/NB分類ｺｰﾄﾞの切替■
function afchangeTaishoShohin(intdata){
	//■同じradioをクリックした時は回避■
	if (intdata!=document.frmChangetbl.hidTaishoShohin.value)
		{
		//■値が変化していたら確認■
		if (document.frmChangetbl.hidChangeflg.value==1){
			//■処理するテーブルを変更して再読み込み■
			if (confirm('未登録の変更は破棄されます。よろしいですか?')==true){
				switch (intdata){
				case 9:
					//全商品
					document.frmChangetbl.hidTaishoShohin.value=9
					document.frmChangetbl.submit()
					break;
				case 2:
					//PB商品
					document.frmChangetbl.hidTaishoShohin.value=2
					document.frmChangetbl.submit()
					break;
				case 1:
					//NB商品
					document.frmChangetbl.hidTaishoShohin.value=1
					document.frmChangetbl.submit()
					break;
				}
			//■ボタンを元に戻す■
			}else{
				switch (document.frmChangetbl.hidTaishoShohin.value){
				case '9':
					//全商品
					document.frmChangetbl.rdoTaishoShohin[0].checked=true
					break;
				case '2':
					//PB商品
					document.frmChangetbl.rdoTaishoShohin[1].checked=true
					break;
				case '1':
					//NB商品
					document.frmChangetbl.rdoTaishoShohin[2].checked=true
					break;
				}
			}
		//■値の変化がない場合は確認せず処理実行■
		}else{
			//■処理するテーブルを変更して再読み込み■
			switch (intdata){
			case 9:
				//全商品
				document.frmChangetbl.hidTaishoShohin.value=9
				break;
			case 2:
				//PB商品
				document.frmChangetbl.hidTaishoShohin.value=2
				break;
			case 1:
				//NB商品
				document.frmChangetbl.hidTaishoShohin.value=1
				break;
			}	
			document.frmChangetbl.submit()
		}	
	}
}

//■対象店舗の設定(非公開登録)■
function asSetTaishoShohin(intdata){
	if (parent.fraupdate_item.frmTouroku != undefined){
		//■非公開商品用■
		if(document.frmShouhinTouroku !=undefined){
			//■同じradioをクリックした時は回避■
			if (intdata!=document.frmShouhinTouroku.hidTishoTenpo.value){
				//■値が変化していたら確認■
				if (document.frmChangetbl.hidChangeflg.value==1){
					//■処理するテーブルを変更して再読み込み■
					if (confirm('未登録の変更は破棄されます。よろしいですか?')==true){
						document.frmShouhinTouroku.hidTishoTenpo.value=intdata;
						parent.fraupdate_item.frmTouroku.hidTishoTenpo.value=intdata;
						document.frmChangetbl.hidShoriTblflg.value=1;
						document.frmChangetbl.submit();
					//■ボタンを元に戻す■
					}else{
						//■全店舗のみ値が9なので配列としては2を選択■
						if(document.frmShouhinTouroku.hidTishoTenpo.value!=9){
							document.frmChangetbl.rdoTaisho[document.frmShouhinTouroku.hidTishoTenpo.value].checked=true
						}else{
							document.frmChangetbl.rdoTaisho[2].checked=true
						}
					}
				//■値の変化がない場合は確認せず処理実行■
				}else{
					//■処理するテーブルを変更して再読み込み■
					document.frmShouhinTouroku.hidTishoTenpo.value=intdata;
					parent.fraupdate_item.frmTouroku.hidTishoTenpo.value=intdata;
					document.frmChangetbl.hidShoriTblflg.value=1;
					document.frmChangetbl.submit();
				}
			}
		//■非公開項目■
		}else {
			//■同じradioをクリックした時は回避■
			if(intdata!=document.frmGotoSelect.hidTishoTenpo.value){
				//■値が変化していたら確認■
				if (document.frmChangetbl.hidChangeflg.value==1){
					//■処理するテーブルを変更して再読み込み■
					if (confirm('未登録の変更は破棄されます。よろしいですか?')==true){
						document.frmGotoSelect.hidTishoTenpo.value=intdata;
						parent.fraupdate_item.frmTouroku.hidTishoTenpo.value=intdata;
						document.frmChangetbl.hidShoriTblflg.value=0;
						document.frmChangetbl.submit();
					//■ボタンを元に戻す■
					}else{
						//■全店舗のみ値が9なので配列としては2を選択■
						if (document.frmGotoSelect.hidTishoTenpo.value!=9){
							document.frmChangetbl.rdoTaisho[document.frmGotoSelect.hidTishoTenpo.value].checked=true
						}else{
							document.frmChangetbl.rdoTaisho[2].checked=true
						}
					}
				//■値の変化がない場合は確認せず処理実行■
				}else{
					//■処理するテーブルを変更して再読み込み■
					document.frmGotoSelect.hidTishoTenpo.value=intdata;
					parent.fraupdate_item.frmTouroku.hidTishoTenpo.value=intdata;
					document.frmChangetbl.hidShoriTblflg.value=0;
					document.frmChangetbl.submit();
				}
			}
		}
	}else{
		alert('非公開商品一覧の画面が完全に表示されるまでお待ちください')
		//■ボタンを元に戻す■
		//■全店舗のみ値が9なので配列としては2を選択■
		if(document.frmShouhinTouroku.hidTishoTenpo.value!=9){
			document.frmChangetbl.rdoTaisho[document.frmShouhinTouroku.hidTishoTenpo.value].checked=true
		}else{
			document.frmChangetbl.rdoTaisho[2].checked=true
		}
	}
}
//■テーブルが変わった判断をする■
function ajSetDataChangeflg(){
	if (parent.frasearch_item.frmChangetbl != undefined){
		parent.frasearch_item.frmChangetbl.hidChangeflg.value = 1;
	}
}

//■SelectItem用表示フラグを立てる項目の値を選択■
function asSetSelectItemSentaku(xMastercd,xRenban){
	parent.fraupdate_item.frmUpdateReload.hidMastercd.value=xMastercd
	parent.fraupdate_item.frmUpdateReload.hidRenban.value=xRenban
}
//■UpdateItem用表示フラグを消す項目の値を選択■
function asSetUpdateItemSentaku(xMastercd,xRenban){
	parent.fraselect_item.frmSelectReload.hidMastercd.value=xMastercd
	parent.fraselect_item.frmSelectReload.hidRenban.value=xRenban
	parent.fraselect_item.frmSelectReload.hidPhase.value=0
	
}
//■Selectgoods用表示フラグを立てる項目の値を選択■
function asSetSelectGoodsSentaku(xKigyoTourokuflg,xItemName,xKigyoGyoushaCd,xMakerCd,xMakerprvCd,xCommonCd)
{
	parent.fraupdate_item.frmUpdateReloadGoods.hidKigyoTourokuflg.value		=	xKigyoTourokuflg
	parent.fraupdate_item.frmUpdateReloadGoods.hidItemName.value			=	xItemName
	parent.fraupdate_item.frmUpdateReloadGoods.hidKigyoGyoushaCd.value		=	xKigyoGyoushaCd
	parent.fraupdate_item.frmUpdateReloadGoods.hidMakerCd.value				=	xMakerCd
	parent.fraupdate_item.frmUpdateReloadGoods.hidMakerprvCd.value			=	xMakerprvCd
	parent.fraupdate_item.frmUpdateReloadGoods.hidCommonCd.value			=	xCommonCd
}
//■Updategoods用表示フラグを消す項目の値を選択■
function asSetUpdateGoodsSentaku(xKigyoTourokuflg,xItemName,xKigyoGyoushaCd,xMakerCd,xMakerprvCd,xCommonCd)
{	

	if (parent.fraselect_item.frmSelectGoodsNew != undefined){
	parent.fraselect_item.frmSelectGoodsNew.hidKigyoTourokuflg.value	=	xKigyoTourokuflg
	parent.fraselect_item.frmSelectGoodsNew.hidItemName.value			=	xItemName
	parent.fraselect_item.frmSelectGoodsNew.hidKigyoGyoushaCd.value		=	xKigyoGyoushaCd
	parent.fraselect_item.frmSelectGoodsNew.hidMakerCd.value			=	xMakerCd
	parent.fraselect_item.frmSelectGoodsNew.hidMakerprvCd.value			=	xMakerprvCd
	parent.fraselect_item.frmSelectGoodsNew.hidCommonCd.value			=	xCommonCd
	}
}
//■ボタンを押下付加にする(2度押し防止のため)■
function asBtndisabled(btn){
	btn.disabled=true;
}
//■ボタンを消す(2度押し防止と状態変化のため)■
function asBtnVisiblefalse(btn){
	btn.style.display='none';
}
//Pattern入力画面へ
var apPatSubWin;
function asPatWindowOpen(xCreateData,xShoriTblflg,xPatternID,xComType,xFoodCnt)
{
var url
var xPrm
var option
	ajPatWindowChk();
	xPrm ="hidCreateData=" + xCreateData + "&hidShoriTblflg=" + xShoriTblflg + "&hidPatternID=" + xPatternID + "&hidFoodCnt=" + xFoodCnt
	url = 'update_pattern.asp?' + xPrm
	if (xComType == 3){	
		option = 'top=0,left=0,width=610,height=670,'
	}else{	
		option = 'top=0,left=0,width=610,height=500,'
	}
	option = option + 'status=yes, toolbar=no, location=no, menubar=no, scrollbars=yes, resizable=yes'
	apPatSubWin = window.open(url,'PatWin',option)
}
//画面ｳｲﾝﾄﾞｳを閉じる
function ajPatWindowChk()
{	
	if (apPatSubWin==null){
		return true;	}
	if (apPatSubWin.closed){
		return true;
	}else{
		apPatSubWin.close();}
}
//画面ｳｲﾝﾄﾞｳを閉じる
function ajPatternWindowChk()
{
	if (apPatternSubWin==null){
		return true;	}
	if (apPatternSubWin.closed){
		return true;
	}else{
		apPatternSubWin.close();}
}

//▼項目説明画面▼
var apKoumokuInfoSubWin;
function asKoumokuInfoWindowOpen(xSelID,xRenban)
{
var url
var xPrm
var option
	ajKoumokuInfoWindowChk();
	xPrm ="SelID=" + xSelID + "&hidRenban=" + xRenban
	url = '../fmf110/pop.asp?' + xPrm
	option = 'top=0,left=0,width=600,height=400,' 
	option = option + 'status=yes, toolbar=no, location=no, menubar=no, scrollbars=yes, resizable=yes'
	apKoumokuInfoSubWin = window.open(url,'KoumokuInfoWin',option)
}
//画面ｳｲﾝﾄﾞｳを閉じる
function ajKoumokuInfoWindowChk()
{	
	if (apKoumokuInfoSubWin==null){
		return true;	}
	if (apKoumokuInfoSubWin.closed){
		return true;
	}else{
		apKoumokuInfoSubWin.close();}
}
//▲項目説明画面▲




//▼商品説明画面▼
var apShouhinInfoSubWin;
function asShouhinInfoWindowOpen(xOwnRegistFlg,xGyosyaCd,xMakerCd,xMakerPrvCd,xcmGoodsCd)
{
var url
var xPrm
var option
	ajShouhinInfoWindowChk();
	xPrm ="HyojiFlg=2" + "&OwnRegistFlg=" + xOwnRegistFlg + "&GyosyaCd=" + xGyosyaCd + "&MakerCd=" + xMakerCd + "&MakerPrvCd=" + xMakerPrvCd + "&cmGoodsCd=" + xcmGoodsCd
	url = '../fmf020/default.asp?' + xPrm
	option = 'top=0,left=0,width=1100,height=768,' 
	option = option + 'status=yes, toolbar=no, location=no, menubar=no, scrollbars=yes, resizable=yes'
	apShouhinInfoSubWin = window.open(url,'ShouhinInfoWin',option)
}
//画面ｳｲﾝﾄﾞｳを閉じる
function ajShouhinInfoWindowChk()
{	
	if (apShouhinInfoSubWin==null){
		return true;	}
	if (apShouhinInfoSubWin.closed){
		return true;
	}else{
		apShouhinInfoSubWin.close();}
}
//▲商品説明画面▲


//パターン内容の入力チェック
function afNyoryokuchk(pFoodCnt)
{	
	//▼パターン名▼
	<%call csIsBlank("document.frmPatternTouroku.txtPatternName","パターン名")%>
	<%call csChkLength("document.frmPatternTouroku.txtPatternName",50)%>
	//▼商品情報▼
	if (afChkfilename(document.frmPatternTouroku.txtItemfileName)==false){return false;}
	if (afFileNamechk(document.frmPatternTouroku.txtItemfileName.value,'商品情報ファイル名')==false){return false;}
	<%call csIsBlank("document.frmPatternTouroku.txtItemfileName","商品情報ファイル名")%>
	<%call csChkLength("document.frmPatternTouroku.txtItemfileName",46)%>	
	//▼ITF情報▼
	if  (afChkfilename(document.frmPatternTouroku.txtITFfileName)==false){return false;}
	if (afFileNamechk(document.frmPatternTouroku.txtITFfileName.value,'ITF情報ファイル名')==false){return false;}
	<%call csIsBlank("document.frmPatternTouroku.txtITFfileName","ITF情報ファイル名")%>
	<%call csChkLength("document.frmPatternTouroku.txtITFfileName",46)%>	
	//▼内訳情報▼
	if  (afChkfilename(document.frmPatternTouroku.txtNaiyakufileName)==false){return false;}
	if (afFileNamechk(document.frmPatternTouroku.txtNaiyakufileName.value,'内訳情報ファイル名')==false){return false;}
	<%call csIsBlank("document.frmPatternTouroku.txtNaiyakufileName","内訳情報ファイル名")%>
	<%call csChkLength("document.frmPatternTouroku.txtNaiyakufileName",46)%>
	//▼画像添付情報▼
	if (afChkfilename(document.frmPatternTouroku.txtImgTempfileName)==false){return false;}
	if (afFileNamechk(document.frmPatternTouroku.txtImgTempfileName.value,'画像添付情報ファイル名')==false){return false;}
	<%call csIsBlank("document.frmPatternTouroku.txtImgTempfileName","画像添付情報ファイル名")%>
	<%call csChkLength("document.frmPatternTouroku.txtImgTempfileName",46)%>
	//▼食材情報▼
	if (afChkfilename(document.frmPatternTouroku.txtShokuzaifilename)==false){return false;}
	if (afFileNamechk(document.frmPatternTouroku.txtShokuzaifilename.value,'食材情報ファイル名')==false){return false;}
	//asjDelSpace(document.frmPatternTouroku.txtShokuzaifilename);
	if (pFoodCnt == 0){	
		asjDelSpace(document.frmPatternTouroku.txtShokuzaifilename);
	}else{	
		<%call csIsBlank("document.frmPatternTouroku.txtShokuzaifilename","食材情報ファイル名")%>
	}
	<%call csChkLength("document.frmPatternTouroku.txtShokuzaifilename",46)%>
	
	//▼アレルギー情報出力パターン▼
	asjDelSpace(document.frmPatternTouroku.txtAllerPatterWord_Include);
	asjDelSpace(document.frmPatternTouroku.txtAllerPatterWord_NotInclude);
	asjDelSpace(document.frmPatternTouroku.txtAllerPatterWord_NotEntered);
	asjDelSpace(document.frmPatternTouroku.txtAllerPatterWord_RegistLater);
	<%call csChkLength("document.frmPatternTouroku.txtAllerPatterWord_Include",20)%>
	<%call csChkLength("document.frmPatternTouroku.txtAllerPatterWord_NotInclude",20)%>
	<%call csChkLength("document.frmPatternTouroku.txtAllerPatterWord_NotEntered",20)%>
	<%call csChkLength("document.frmPatternTouroku.txtAllerPatterWord_RegistLater",20)%>
	
	return true;
}
//■ファイル名の全角→半角チェック■
function afChkfilename(txtBox){
	var xValue=txtBox.value;
	var xlen=txtBox.value.length;
	var ZenByte = "あ".length;
	//var zenkaku = "０１２３４５６７８９．－＋＿＠＜＞／＃＄％＆（）＝＊：";
	var zenkaku = "０１２３４５６７８９！＃＄％＆’（）－＝＾～￥｜＠‘［｛；＋：＊］｝，＜．＞／？＿「」、。・" + '　”' ;
	zenkaku += "ＡＢＣＤＥＦＧＨＩＪＫＬＭＮＯＰＱＲＳＴＵＶＷＸＹＺ";
	zenkaku += "ａｂｃｄｅｆｇｈｉｊｋｌｍｎｏｐｑｒｓｔｕｖｗｘｙｚ";
	//var hankaku = "0123456789.-+_@<>/#$%&()=*:";
	var hankaku = "0123456789!#$%&'()-=^~\\|@`[{;+:*]},<.>/?_｢｣､｡･" + ' "';
	hankaku += "ABCDEFGHIJKLMNOPQRSTUVWXYZ";
	hankaku += "abcdefghijklmnopqrstuvwxyz";
	for(cnt=0;cnt<=hankaku.length-1;cnt++){
	  chktarget = zenkaku.substring(cnt*ZenByte,cnt*ZenByte+ZenByte);
	  while(xValue.indexOf(chktarget) >= 0){
	    xValue = xValue.substring(0,xValue.indexOf(chktarget))
	             + hankaku.charAt(cnt)
	             + xValue.substring(xValue.indexOf(chktarget)
	             + ZenByte,xValue.length);
	  }
	}
	for(cnt=0; cnt<xValue.length; cnt++){ 
		if(hankaku.indexOf(xValue.charAt(cnt),0) == -1){
			alert("ファイル名は半角英数字で入力してください");
			txtBox.focus();
			return false;
		}
	}
	txtBox.value=xValue;
}
//■ファイル名として使用不可の文字列のチェック■
function afFileNamechk(xValue,xName)
{
	var pat = /[\\\/:\*\?\"\<\>\|]/gi;
		if(xValue.match(pat)){
			alert("ファイル名には次の文字は使えません\n　　\　/　:　*　?" + '　"　' +　"<　>　|　"　);
			return false;
		}
}

//ｼﾝｸﾞﾙｸｫｰﾃｰｼｮﾝ・ﾀﾞﾌﾞﾙｸｫｰﾃｰｼｮﾝ・両側半角全角ｽﾍﾟｰｽを削除
function asjDelSpace(jTxtBox)
{
	var xValue=jTxtBox.value;
	//シングルクォーテーションを削除
	while(xValue.search("[']")!=-1){
		xValue=xValue.replace("'", "");
	}
	//ダブルクォーテーションを削除
	while(xValue.search('["]')!=-1){
		xValue=xValue.replace('"', '');
	}
	//両側半角全角スペースを削除
	while(xValue.charAt(0)==" "||xValue.charAt(0)=="　"){xValue = xValue.slice(1,99)}
	while(xValue.charAt(xValue.length-1)==" "||xValue.charAt(xValue.length-1)=="　"){xValue = xValue.slice(0,xValue.length-1)}
	jTxtBox.value = xValue;
}


//UpdateItemに値を渡す
function afItemValueSend(){

	parent.fraupdate_item.frmSelectReturn.hidItem.value				=	document.frmGotoSelect.hidItem.value
	parent.fraupdate_item.frmSelectReturn.hidITF.value				=	document.frmGotoSelect.hidITF.value	
	parent.fraupdate_item.frmSelectReturn.hidNaiyaku.value			=	document.frmGotoSelect.hidNaiyaku.value
	parent.fraupdate_item.frmSelectReturn.hidImgfile.value			=	document.frmGotoSelect.hidImgfile.value
	parent.fraupdate_item.frmSelectReturn.hidCreateData.value		=	document.frmGotoSelect.hidCreateData.value	
	parent.fraupdate_item.frmSelectReturn.hidShoriTblflg.value		=	document.frmGotoSelect.hidShoriTblflg.value
	parent.fraupdate_item.frmSelectReturn.hidHikoukaiShoriflg.value	=	document.frmGotoSelect.hidHikoukaiShoriflg.value
	parent.fraupdate_item.frmSelectReturn.hidShokaiflg.value		=	document.frmGotoSelect.hidShokaiflg.value
	parent.fraupdate_item.frmSelectReturn.hidPatternID.value		=	document.frmGotoSelect.hidPatternID.value
	parent.fraupdate_item.frmSelectReturn.hidPhase.value			=	document.frmGotoSelect.hidPhase.value
	parent.fraupdate_item.frmSelectReturn.hidSentaku.value			=	document.frmGotoSelect.hidSentaku[0].value + ', ' + document.frmGotoSelect.hidSentaku[1].value + ', ' + document.frmGotoSelect.hidSentaku[2].value + ', ' + document.frmGotoSelect.hidSentaku[3].value + ', ' + document.frmGotoSelect.hidSentaku[4].value + ', ' + document.frmGotoSelect.hidSentaku[5].value
}


//背景色を変える。
function asBgchange(xMaster,xCategory,xColor)
{
	document.getElementById('td'+xMaster+'and'+xCategory+'1').style.backgroundColor = xColor ;
	document.getElementById('td'+xMaster+'and'+xCategory+'2').style.backgroundColor = xColor ;
}
//ボタンを押された行を見えなくする。
function asTrVisiblefalse(xMaster,xCategory)
{
	document.getElementById('tr'+xMaster+'and'+xCategory).style.display = 'none';
}
//ボタンを押された行を見えなくする。(非公開商品設定用)
function asTrVisiblefalseGoods(xKigyoTourokuflg,xItemName,xKigyoGyoushaCd,xMakerCd,xMakerprvCd,xCommonCd)
{
	document.getElementById('tr'+xKigyoTourokuflg+'and'+xItemName+'and'+xKigyoGyoushaCd+'and'+xMakerCd+'and'+xMakerprvCd+'and'+xCommonCd).style.display = 'none';
}

//-->
</script>