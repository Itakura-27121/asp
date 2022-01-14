<%
'************************************************************************
'*  ファイル名  : javascript.asp
'*  機能概要    : Javascript
'*  備考        :
'*  更新履歴    : 2008/12/18 Ver 001 新規作成  by 土井
'*              : 2010/06/29 Rev 10.6.29 食の安心改善対応（一時保存、複写機能他） by M.Iiduka
'*              : 2010/08/23 Rev 10.8.23 食の安心改善対応（食材マスタ遷移機能追加他） by M.Iiduka
'*              : 2014/05/08 Rev 14.4.24 食の安心１次対応 (DB項目追加他) by 鶴田
'*              : 2014/06/26 Rev 14.6.19 食の安心２次対応  by 鶴田
'*              : Rev 16.3.2  全角チェックの不具合修正（"´¨±×÷°§¶"を2バイトとして数えるように修正） by 森川
'*              : Rev 19.12.3  No.19_036  食の安心改修(s-971) by 川浪
'*              : Rev 22.1.13  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'*              : Rev 22.1.14  No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>

<script language="JavaScript">
<!--

//ブランクチェック
function cfIsBlank(apData, apName, apObjName)
{
	if (apData.value == "") {
		alert(apName.value + "を入力してください");
		if(afIsEnabled(parent.fraMeisai.document.frmMeisai.elements[apObjName])){
			//parent.fraMeisai.document.frmMeisai.apObjName.focus();
			//parent.fraMeisai.document.frmMeisai.input4.focus();
			parent.fraMeisai.document.frmMeisai.elements[apObjName].focus();
		}
		return false;
	}
	return true;
}

//数値チェック
function cfChkNumber(apData, aplngKeta, apName, apObjName)
{
	if (apData.value!=null) {
		cfToHankaku(apData);											//全角⇒半角
		if (cfIsNumeric(apData, apName, apObjName)==false){return false};			//数値チェック
		//if (cfChkLength(apData,aplngKeta)==false){return false};		//桁数チェック
	}
	return true;
}

//文字チェック
function cfChkStrBlk(apData,aplngKeta)
{
//	if (apData.value!=null) {
//		cfToHankaku(apData);											//全角⇒半角
//		cfChkSQL(apData);												//SQL不正文字チェック
//		if (cfChkLength(apData,aplngKeta)==false){return false};		//桁数チェック
//	}
//	return true;
}

//日付妥当性チェック
function cfChkDate(apData, apName, apObjName)
{
	var xYear
	var xMonth
	var xDay
	var xDate = apData.value
	var chkMonth
	
	if (xDate=='') {

	}
	else {
		// 正規表現による書式チェック 
		if(!xDate.match(/^\d{4}\/\d{2}\/\d{2}$/)){ 
			alert(apName + ":日付の書式が誤っています（yyyy/mm/dd）")
			parent.fraMeisai.document.frmMeisai.elements[apObjName].focus();
			return false; 
		}
		var vYear = xDate.substr(0, 4) - 0; 
		var vMonth = xDate.substr(5, 2) - 1;
		var vDay = xDate.substr(8, 2) - 0; 
		// 月,日の妥当性チェック 
		if(vMonth>=0 && vMonth<=11 && vDay>=1 && vDay<=31){ 
			var vDt = new Date(vYear, vMonth, vDay); 
			if(isNaN(vDt)){ 
				alert(apName + ":日付の指定が誤っています")
				parent.fraMeisai.document.frmMeisai.elements[apObjName].focus();
				return false; 
			}else if(vDt.getFullYear()==vYear && vDt.getMonth()==vMonth && vDt.getDate()==vDay){ 
				return true; 
			}else{ 
				alert(apName + ":日付の指定が誤っています")
				parent.fraMeisai.document.frmMeisai.elements[apObjName].focus();
				return false;
			} 
		}else{
			if((xDate == '0000/00/00') || (xDate == '9999/99/99')) {
			} else {	
				alert(apName + ":日付の指定が誤っています")
				parent.fraMeisai.document.frmMeisai.elements[apObjName].focus();
				return false; 
			}
		}
	}
}

//半角チェック
function cfChkHankaku(apData, apName, apObjName)
{
	var txt;
	var xValue=apData.value;
	var i;
	
	txt = "ｱｲｳｴｵｶｷｸｹｺｻｼｽｾｿﾀﾁﾂﾃﾄﾅﾆﾇﾈﾉﾊﾋﾌﾍﾎﾏﾐﾑﾒﾓﾔﾕﾖﾗﾘﾙﾚﾛﾜｦﾝｧｨｩｪｫｯｬｭｮｰ､｡｢｣ﾞﾟ･";
	cnt = 0;
	for(i=0; i<xValue.length; i++){ 
	    if (escape(xValue.charAt(i)).length >= 4){
	        if(txt.indexOf(xValue.charAt(i),0) == -1){
	            alert(apName + "は、半角で入力してください");
	            parent.fraMeisai.document.frmMeisai.elements[apObjName].focus();
	            return false;
	        }
	    } else {
	        if ("´¨±×÷°§¶".indexOf(xValue.charAt(i)) > -1){
	            alert(apName + "は、半角で入力してください");
	            parent.fraMeisai.document.frmMeisai.elements[apObjName].focus();
	            return false;
	        }
	    }

		var c = xValue.charCodeAt(i)
		if (c==44) {
			alert(apName + "は、「,」は使用できません");
			parent.fraMeisai.document.frmMeisai.elements[apObjName].focus();
			return false;		
		}
		if (c==39) {
			alert(apName + "は、「'」は使用できません");
			parent.fraMeisai.document.frmMeisai.elements[apObjName].focus();
			return false;		
		}
	}
	return true;
}
function cfChkHankaku2(apData, apName, apObjName)
{
	var txt;
	var xValue=apData;
	var i;
	
	txt = "ｱｲｳｴｵｶｷｸｹｺｻｼｽｾｿﾀﾁﾂﾃﾄﾅﾆﾇﾈﾉﾊﾋﾌﾍﾎﾏﾐﾑﾒﾓﾔﾕﾖﾗﾘﾙﾚﾛﾜｦﾝｰ､｡｢｣ﾞﾟ･ABCDEFGHIJKLMNOPQRSTUVWXYZ";
	cnt = 0;
	for(i=0; i<xValue.length; i++){ 
		if (escape(xValue.charAt(i)).length >= 4){
			if(txt.indexOf(xValue.charAt(i),0) == -1){
				alert(apName + "は、小文字は使用できません");
				parent.fraMeisai.document.frmMeisai.elements[apObjName].focus();
				return false;
			}
		}
		var c = xValue.charCodeAt(i)
		if (c==44) {
			alert(apName + "は、「,」は使用できません");
			parent.fraMeisai.document.frmMeisai.elements[apObjName].focus();
			return false;		
		}
		if (c==39) {
			alert(apName + "は、「'」は使用できません");
			parent.fraMeisai.document.frmMeisai.elements[apObjName].focus();
			return false;		
		}
	}
	return true;
}

//全角チェック
function cfChkZenkaku(apData, apName, apObjName)
{
	var txt;
	var xValue=apData.value;
	var i;
	
	txt = "ｱｲｳｴｵｶｷｸｹｺｻｼｽｾｿﾀﾁﾂﾃﾄﾅﾆﾇﾈﾉﾊﾋﾌﾍﾎﾏﾐﾑﾒﾓﾔﾕﾖﾗﾘﾙﾚﾛﾜｦﾝｧｨｩｪｫｯｬｭｮｰ､｡｢｣ﾞﾟ･";
	cnt = 0;
	for(i=0; i<xValue.length; i++){
	    var c = xValue.charCodeAt(i)
	    var str = xValue.charAt(i)
		if (c < 256 || (c >= 0xff61 && c <= 0xff9f)) {
		    if ("´¨±×÷°§¶".indexOf(str) > -1){
		        //「´」「¨」「±」「×」「÷」「°」「§」「¶」は全角と判断する
			} else {
			    alert(apName + "は、全角で入力してください。")
			    parent.fraMeisai.document.frmMeisai.elements[apObjName].focus();
			    return false;
			}
		}
	}
	return true;
}

//全角→半角
function cfToHankaku(apData)
{
	var xValue = apData.value;
	var ZenByte = "あ".length;
	var zenkaku = "０１２３４５６７８９．－：";
	var hankaku = "0123456789.-:";
	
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
function cfToHankaku2(apData)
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
	//asSmallToLarge(xValue)
	return true;
}

//数値ﾁｪｯｸ（実処理）
function cfIsNumeric(apData, apName, apObjName)
{
	var xValue=apData.value;
	var xFugou="";
	var xDotChk=0;
	
	/*半角全角スペースを削除*/
	while(xValue.search("[ 　]")!=-1){
		xValue=xValue.replace(" ", "").replace("　", "");
	}
	/*先頭に符号があるなら一時退避させる*/
	if (xValue.charAt(0)=="+"||xValue.charAt(0)=="-"){
		xFugou = xValue.charAt(0);
		xValue = xValue.slice(1,99);
	}
//	/*先頭が"0"なら取り除く*/
//	i=0;
//	while (xValue.charAt(i)=="0"){
//		xValue = xValue.slice(1,99)
//	}
	if (xValue=="" && apData.value!=""){
		xValue = "0";
	}
	/*先頭が"."なら0を先頭に加える*/
	if (xValue.charAt(0)=="."){
		xValue = "0" + xValue;
	}
	/*最後が"."なら"."を取り除く*/
	if (xValue.charAt(xValue.length - 1)=="."){
		xValue = xValue.slice(0,eval(xValue.length) - 1);
	}
	
	for (i=0; i<xValue.length; i++){
		if ("0123456789.".indexOf(xValue.charAt(i),0) < 0){
			alert(apName + ":正しい数値を入力してください");
			/*ロックされていない場合のみセットフォーカス*/
			if(parent.fraMeisai.document.frmMeisai.elements[apObjName].disabled == false){
				parent.fraMeisai.document.frmMeisai.elements[apObjName].focus();
			}
			return false;
		}
		if (xValue.charAt(i)=="."){
			xDotChk = xDotChk + 1;
		}
		if (xDotChk==2){
			alert(apName + ":正しい数値を入力してください");
			/*ロックされていない場合のみセットフォーカス*/
			if(parent.fraMeisai.document.frmMeisai.elements[apObjName].disabled == false){
				parent.fraMeisai.document.frmMeisai.elements[apObjName].focus();
			}
			return false;
		}
	}
	if (xFugou=="-"){
		apData.value = xFugou + xValue;
	}else{
		apData.value = xValue;
	}
	return true;
}

//桁数ﾁｪｯｸ（実処理）
function cfChkLength(apData, maxLength, apName, apObjName)
{
	var txt;
	var xValue=apData.value;
	var i;
	var cnt;
	
	txt = "ｱｲｳｴｵｶｷｸｹｺｻｼｽｾｿﾀﾁﾂﾃﾄﾅﾆﾇﾈﾉﾊﾋﾌﾍﾎﾏﾐﾑﾒﾓﾔﾕﾖﾗﾘﾙﾚﾛﾜｦﾝｧｨｩｪｫｯｬｭｮｰ､｡｢｣ﾞﾟ･";
	cnt = 0;
	for(i=0; i<xValue.length; i++){ 
		if (escape(xValue.charAt(i)).length >= 4){
			if (txt.indexOf(xValue.charAt(i),0) == -1){
				cnt+=2; 
			}else{
				cnt++;}
		} else if ("×".indexOf(xValue.charAt(i),0) != -1) {
			cnt+=2;
		}else{ 
			cnt++;}
	}
	if (cnt > maxLength){
		alert(apName + "は、" + maxLength + "字数以内で入力してください(全角文字の文字数は２で数える)");
		if(parent.fraMeisai.document.frmMeisai.elements[apObjName].disabled == false){
			parent.fraMeisai.document.frmMeisai.elements[apObjName].focus();
		}
		return false;
	}
	return true;
}

//改行コードの削除処理
function DeleteLineFeed(myLen, strName, apObjName) { 
	var newLen = '';
	for(var i=0; i<myLen.length; i++){ 
		text = escape(myLen.substring(i, i+1)); 
		if(text != "%0D" && text != "%0A"){ 
		
		} else {
			alert(strName + "は、改行コードが含まれています")
			parent.fraMeisai.document.frmMeisai.elements[apObjName].focus();
			return false;
			//newLen += myLen.substring(i, i+1); 
		} 
	} 
	//return(newLen);
	return true; 
}

//メーカーコードの桁数ﾁｪｯｸ
//function asKetasuChkCD(intKubun, intData, strName, apObjName)
function asKetasuChkCD(intKubun, intData, strName, apObjName,hyojiFlg)
{
	if(hyojiFlg==0){
		if (intKubun==1) {
			if (intData.length==7) {
			} else {
				if(intData.disabled == undefined){
					alert(strName + "は、7桁の数字を入力してください。")
					parent.fraMeisai.document.frmMeisai.elements[apObjName].focus();
					return false;
				}
			}
			
		} else {
			if (intKubun==2) {
				if (intData.length==9) {
				} else {
					if(intData.disabled == undefined){
						alert(strName + "は、9桁の数字を入力してください。")
						parent.fraMeisai.document.frmMeisai.elements[apObjName].focus();
						return false;
					}
				}
			}
		}
	}
	return true;
}

//桁数ﾁｪｯｸ
function asKetasuChk(intKeta, intData, strName, apObjName)
{
	if (intData.length==intKeta || intData.length==0) {
	} else {
		alert(strName + "は、" + intKeta + "桁の数字を入力してください。")
			parent.fraMeisai.document.frmMeisai.elements[apObjName].focus();
		return false;
	}		
	return true;
}

//ITFコード桁数ﾁｪｯｸ
function asKetasuChkOtherITF(intData, strName, apObjName)
{
	if (intData.length==14 || intData.length==16) {
	} else {
		alert(strName + "は、14桁もしくは16桁の数字を入力してください。")
			parent.fraMeisai.document.frmMeisai.elements[apObjName].focus();
		return false;
	}		
	return true;
}

//その他桁数ﾁｪｯｸ
function asKetasuChkOther(intData, strName, apObjName)
{
	if (intData.length==0 || intData.length==8 || intData.length==12 || intData.length==13) {
	} else {
		alert(strName + "は、8桁もしくは12桁、13桁の数字を入力してください。")
		parent.fraMeisai.document.frmMeisai.elements[apObjName].focus();
		return false;
	}		
	return true;
}

//小文字→大文字変換
function asSmallToLarge(intData) {

	var xValue = intData;
	var straz = 'abcdefghijklmnopqrstuvwxyz'
	var strAZ = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'
	var newStr = ''

	for (var i=0;i<xValue.length;i++){
		if (straz.indexOf(xValue.charAt(i)) != -1) {
			newStr += strAZ.charAt(straz.indexOf(xValue.charAt(i)))
		} else {
			newStr += xValue.charAt(i)
		}
	}
	intData.value = newStr
}

//半角英数字記号ﾁｪｯｸ
function asKigoChk(intData, strName, apObjName) {
	
	//半角変換
	var xValue = intData.value;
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
	intData.value=xValue;

	//大文字変換
	var straz = 'abcdefghijklmnopqrstuvwxyz'
	var strAZ = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'
	var newStr = ''

	for (var i=0;i<xValue.length;i++){
		if (straz.indexOf(xValue.charAt(i)) != -1) {
			newStr += strAZ.charAt(straz.indexOf(xValue.charAt(i)))
		} else {
			newStr += xValue.charAt(i)
		}
	}
	intData.value = newStr

	//入力値ﾁｪｯｸ
	var okstr = '0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ-_';
    var err = 0;
    var xValue = intData.value
    
    for (var i=0;i<xValue.length;i++){
      if (okstr.indexOf(xValue.charAt(i)) == -1) err++;
    }
    if (err!=0) { 
		alert(strName + ':記号は「-」「_」しか使用できません。')
		parent.fraMeisai.document.frmMeisai.elements[apObjName].focus();
		return false
	}
	return true
}

//半角英数字ﾁｪｯｸ
function asEISUChk(intData, strName, apObjName) {

	var okstr = '0123456789abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ';
    var err = 0;
    
    for (i=0;i<intData.length;i++){
      if (okstr.indexOf(intData.charAt(i)) == -1) err++;
    }
    if (err!=0) { 
		alert(strName + ':記号は使用できません。')
		parent.fraMeisai.document.frmMeisai.elements[apObjName].focus();
		return false
	}
	return true
}

//温度入力値チェック
function asOndoChk(intMaxData, intMinData, strName, apObjName)
{
	if ((intMaxData-0) < (intMinData-0)) {
		alert(strName + ":最低温度が最高温度より高く入力されています。")
		parent.fraMeisai.document.frmMeisai.elements[apObjName].focus();
		return false
	}
	return true 
}

//条件付きブランクチェック
function asBlnkChk(intZenData, intData, strName, apObjName)
{
	if (intZenData!=0) { 
		if (intData == "") {
			alert(strName + "を選択してください。")
			parent.fraMeisai.document.frmMeisai.elements[apObjName].focus();
			return false
		}
	}
	return true
}

//条件付きブランクチェック2
function asBlnkChk2(intZenData,intZenData2,intZenData3, intData, strName, apObjName)
{
	if (intZenData!=0 || intZenData2!=0 || intZenData3!=0) { 
		if (intData == "") {
			alert(strName + "を選択してください。")
			parent.fraMeisai.document.frmMeisai.elements[apObjName].focus();
			return false
		}
	}
	return true
}

//0以上チェック
function asZeroChk(intData, strName, apObjName)
{
	if (intData <= 0) { 
		alert(strName + "は0より大きい数値を入力してください。")
		parent.fraMeisai.document.frmMeisai.elements[apObjName].focus();
		return false
	}
	return true
}

//符号ﾁｪｯｸ
function asFugoChk(intData, strName, apObjName)
{
	var fugo

	if (intData.length!=0) {
		fugo = parent.fraMeisai.document.frmMeisai.elements[apObjName].value.charAt(0)
		if (fugo=='+' || fugo=='-') {
		} else {
			alert(strName + "の先頭には、必ず＋か－の記号を入力してください。")
			parent.fraMeisai.document.frmMeisai.elements[apObjName].focus();
			return false
		}
	}
	return true
}

//全角半角$ﾁｪｯｸ
function asZenDollChk(intData, strName, apObjName)
{
	var txt;
	var xValue=intData;
	var i;
	
	txt = "ｱｲｳｴｵｶｷｸｹｺｻｼｽｾｿﾀﾁﾂﾃﾄﾅﾆﾇﾈﾉﾊﾋﾌﾍﾎﾏﾐﾑﾒﾓﾔﾕﾖﾗﾘﾙﾚﾛﾜｦﾝｧｨｩｪｫｯｬｭｮｰ､,｡｢｣ﾞﾟ･";
	cnt = 0;
	for(i=0; i<xValue.length; i++){
		var c = xValue.charCodeAt(i)
		if (strName == '使用資材') {
			if (c==44) {
				alert(strName + "は、リスト選択値もしくは半角$記号のみ入力できます。")
				parent.fraMeisai.document.frmMeisai.elements[apObjName].focus();
				return false;			
			}
			if (c==39) {
				alert(strName + "は、リスト選択値もしくは半角$記号のみ入力できます。")
				parent.fraMeisai.document.frmMeisai.elements[apObjName].focus();
				return false;			
			}
		} else {		
			if (c==36) {
			} else if (c < 256 || (c >= 0xff61 && c <= 0xff9f)) {
				alert(strName + "は、全角もしくは半角$記号のみ入力できます。")
				parent.fraMeisai.document.frmMeisai.elements[apObjName].focus();
				return false;
			}
		}
	}
	return true;
}

//半角英数字記号ﾁｪｯｸ
function asEisuKigoChk(intData, strName, apObjName) {
	
	//半角変換
	var xValue = intData.value;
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
	intData.value=xValue;

	//大文字変換
	var straz = 'abcdefghijklmnopqrstuvwxyzｧｨｩｪｫｯｬｭｮ'
	var strAZ = 'ABCDEFGHIJKLMNOPQRSTUVWXYZｱｲｳｴｵﾂﾔﾕﾖ'
	var newStr = ''

	for (var i=0;i<xValue.length;i++){
		if (straz.indexOf(xValue.charAt(i)) != -1) {
			newStr += strAZ.charAt(straz.indexOf(xValue.charAt(i)))
		} else {
			newStr += xValue.charAt(i)
		}
	}
	intData.value = newStr
	
	//入力値ﾁｪｯｸ
	var okstr = '0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZｦｰｱｲｳｴｵｶｷｸｹｺｻｼｽｾｿﾀﾁﾂﾃﾄﾅﾆﾇﾈﾉﾊﾋﾌﾍﾎﾏﾐﾑﾒﾓﾔﾕﾖﾗﾘﾙﾚﾛﾜﾝ"ﾞﾟ!#$%()<>[]{}-^\@*+?/_.･&=~:;,|｢｣ ';
    var err = 0;
    var xValue = intData.value
    
    for (var i=0;i<xValue.length;i++){
      if (okstr.indexOf(xValue.charAt(i)) == -1) err++;
    }
    if (err!=0) { 
		alert(strName + ':使用できない記号が入力されています。')
		parent.fraMeisai.document.frmMeisai.elements[apObjName].focus();
		return false
	}
	return true
}

//小数点以下切捨て
function asKirisute1(intData)
{
	var xValue=intData.value;
	var i;
	var kurai;
	var newStr = '';
		
	cnt = 0;
	kurai = 0;
	for(i=0; i<xValue.length; i++){
		var c = xValue.charAt(i)
		newStr += xValue.charAt(i)
		if (c=='.') {
			kurai=1
		}
		if (kurai>0) {
			intData.value = newStr
			return true
		}
		if (kurai>0) {
			kurai++;
		}
	}
	return true;
}

//小数点第2位切捨て
function asKirisute2(intData)
{
	var xValue=intData.value;
	var i;
	var kurai;
	var newStr = '';
		
	cnt = 0;
	kurai = 0;
	for(i=0; i<xValue.length; i++){
		var c = xValue.charAt(i)
		newStr += xValue.charAt(i)
		if (c=='.') {
			kurai=1
		}
		if (kurai>1) {
			intData.value = newStr
			return true
		}
		if (kurai>0) {
			kurai++;
		}
	}
	return true;
}

//小数点第3位切捨て
function asKirisute3(intData)
{
	var xValue=intData.value;
	var i;
	var kurai;
	var newStr = '';
	
	kurai = 0;
	for(i=0; i<xValue.length; i++){
		var c = xValue.charAt(i)
		newStr += xValue.charAt(i)
		if (c=='.') {
			kurai=1
		}
		if (kurai>2) {
			intData.value = newStr
			return true
		}
		if (kurai>0) {
			kurai++;
		}
	}
	return true;
}

//小数点第4位切捨て
function asKirisute4(intData)
{
	var xValue=intData.value;
	var i;
	var kurai;
	var newStr = '';
	
	kurai = 0;
	for(i=0; i<xValue.length; i++){
		var c = xValue.charAt(i)
		newStr += xValue.charAt(i)
		if (c=='.') {
			kurai=1
		}
		if (kurai>3) {
			intData.value = newStr
			return true
		}
		if (kurai>0) {
			kurai++;
		}
	}
	return true;
}

//画面ロード時にサブウィンドウが開いていたら閉じる
function asUnload()
{
    if(window.subWin)subWin.close();
}

//登録後の戻るボタン押下
function afSubmit()
{
	frmMeisai.hidCtgryId.value=0;
	frmMeisai.hidWkTime.value=0;
	frmMeisai.hidPhase.value=0;
	frmMeisai.hidWkTbl.value="";
	frmMeisai.submit();
	parent.fraList.document.frmList.hidSelectID.value = 0
	parent.fraList.document.frmList.submit();
}

//画像ﾃﾞｰﾀUpload処理
function asUpload(intKbn)
{
	frmUpload.frmFileUp.submit();
}

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//ｺﾏﾝﾄﾞﾎﾞﾀﾝ制御
function afShinkiimg2(Flg,xKanrenUser,xTblFlg)
{
	if (Flg=='0' || Flg=='1') {
		if (afIsEnabled(parent.fraCommand.document.shinkiimg)==false) {
			parent.fraCommand.document.shinkiimg.removeAttribute("disabled");
		}
		parent.fraCommand.document.shinkiimg.src="../images/touroku.gif";
	}
	afDeleteimg2(Flg)
	afFukusyaimg2(Flg)
	afSyokuzaiimg2(Flg,xKanrenUser,xTblFlg)
}
function afDeleteimg2(Flg)
{
	if (Flg=='1') {
		parent.fraCommand.document.deleteimg.removeAttribute("disabled");
		parent.fraCommand.document.deleteimg.src="../images/delete.gif";
	}
}
function afSyokuzaiimg2(Flg,xKanrenUser,xTblFlg)
{
	<%if cstr(SESSION("wk_ComType")) <> cstr(CON_TENPO) and _
		cstr(SESSION("wk_ComType")) <> cstr(CON_MAKERKBN) then%>
		if (parent.fraCommand.document.syokuzaiimg)
		{
			if (Flg!='0') {
				parent.fraCommand.document.syokuzaiimg.removeAttribute("disabled");
				parent.fraCommand.document.syokuzaiimg.src="../images/syokuzai_touroku.gif";
			}else{
				parent.fraCommand.document.syokuzaiimg.setAttribute("disabled", true);
				parent.fraCommand.document.syokuzaiimg.src="../images/syokuzai_touroku_disable.gif";
			}
		}
	<%end if%>
}
function afFukusyaimg2(Flg)
{
	if (Flg=='1') {
		parent.fraCommand.document.fukusyaimg.removeAttribute("disabled");
		parent.fraCommand.document.fukusyaimg.src="../images/fukusya.gif";
	}
}
function afShinkiimg3(Flg,xKanrenUser,xTblFlg)
{
	//新規ﾓｰﾄﾞ
	if (Flg=='0') {
		parent.fraCommand.document.shinkiimg.setAttribute("disabled", true);
		parent.fraCommand.document.shinkiimg.src="../images/touroku_disable.gif";
	//更新ﾓｰﾄﾞ
	 } else if (Flg=='1') {
		afDeleteimg3(Flg)
		afSyokuzaiimg3(Flg,xKanrenUser,xTblFlg)
		afFukusyaimg3(Flg)
		parent.fraCommand.document.shinkiimg.setAttribute("disabled", true);
		parent.fraCommand.document.shinkiimg.src="../images/touroku_disable.gif";
	}
}
function afDeleteimg3(Flg)
{
	if (Flg=='1') {
		parent.fraCommand.document.deleteimg.setAttribute("disabled", true);
		parent.fraCommand.document.deleteimg.src="../images/delete_disabled.gif";
	}
}
function afSyokuzaiimg3(Flg,xKanrenUser,xTblFlg)
{
	<%if cstr(SESSION("wk_ComType")) <> cstr(CON_TENPO) and _
		cstr(SESSION("wk_ComType")) <> cstr(CON_MAKERKBN) then%>
			if (parent.fraCommand.document.syokuzaiimg)
			{
				parent.fraCommand.document.syokuzaiimg.setAttribute("disabled", true);
				parent.fraCommand.document.syokuzaiimg.src="../images/syokuzai_touroku_disable.gif";
			}		
	<%end if%>
}
function afFukusyaimg3(Flg)
{
	if (Flg=='1') {
		parent.fraCommand.document.fukusyaimg.setAttribute("disabled", true);
		parent.fraCommand.document.fukusyaimg.src="../images/fukusya_disable.gif";
	}
}

function afModoruRecimgDisabled()
{
	parent.fraCommand.document.modoruRecimg.setAttribute("disabled", true);
	parent.fraCommand.document.modoruRecimg.src="../images/modoruRec_disable.gif";
}
function afModoruRecimgDisp(Flg)
{
	if (Flg != '2') {
		parent.fraCommand.document.modoruRecimg.removeAttribute("disabled");
		parent.fraCommand.document.modoruRecimg.src="../images/modoruRec.gif";
	}
}

var subWin;
//注釈ﾎﾟｯﾌﾟｱｯﾌﾟ
function asjSubWinOpenC(xRenban,xMastCtgryId)
{
	var url
	var option

	url = 'pop.asp?hidRenban=' + xRenban + '&hidSelectID=' + xMastCtgryId
	option = 'width=1000,height=700,top=0,left=0,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=no'

    if(window.subWin)subWin.close();
	subWin = window.open(url,'_blank',option);
}

//JICFSｺｰﾄﾞﾎﾟｯﾌﾟｱｯﾌﾟ
function asjSubWinOpen13(Idx)
{
	var url
	var option

	url = 'pop_no13.asp?hidPhase=0&hidIdx=' + Idx;
	option = 'width=500,height=700,top=240,left=320,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=no'

    if(window.subWin)subWin.close();
	subWin = window.open(url,'_blank',option);
}

//原材料ﾃｰﾌﾞﾙﾎﾟｯﾌﾟｱｯﾌﾟ
function asjSubWinOpenTbl(intHyojiFlg,Idx,intNum,intGyosyaCd,intWkMakerCd,intWkMakerPrvCd,intWkCmGoodsCd,KanrenUserID)
{
	var url
	var option
	var intFlg
	var data1 = ""
	var data2 = ""

	if (intHyojiFlg == 2) {
		intFlg = 0
	} else {
		intFlg = 1
		data1 = document.frmMeisai.input351.value
		data2 = document.frmMeisai.input352.value
	}

	url = 'genzairyo.asp?hidIdx=' + Idx + '&hidNum=' + intNum + '&hidFlg=' + intFlg + '&hidData1=' + data1 + '&hidData2=' + data2
	url = url + '&gyosyaCd=' + intGyosyaCd+ '&wkMakerCd=' + intWkMakerCd + '&wkMakerPrvCd=' + intWkMakerPrvCd + '&wkCmGoodsCd=' + intWkCmGoodsCd + '&kanrenUserID=' + KanrenUserID + '&HyojiFlg=' + intHyojiFlg
	option = 'width=600,height=400,top=240,left=320,'
	option = option + 'toolbar=no,menubar=no,scrollbars=yes,'
	option = option + 'status=no,location=no,resizable=yes'

    if(window.subWin)subWin.close();
	subWin = window.open(url,'_blank',option);
}
//産地表示ﾃｰﾌﾞﾙﾎﾟｯﾌﾟｱｯﾌﾟ
function asjSubWinOpenTbl2(intHyojiFlg,Idx,intNum,intGyosyaCd,intWkMakerCd,intWkMakerPrvCd,intWkCmGoodsCd,KanrenUserID)
{
	var url
	var option
	var intFlg
	var data1 = ""
	var data2 = ""
	var data3 = ""

	if (intHyojiFlg == 2) {
		intFlg = 0
	} else {
		intFlg = 1
		data1 = document.frmMeisai.input336.value
		data2 = document.frmMeisai.input337.value
		data3 = document.frmMeisai.input338.value
	}
	
	url = 'sanchihyoji.asp?hidIdx=' + Idx + '&hidNum=' + intNum + '&hidFlg=' + intFlg + '&hidData1=' + data1 + '&hidData2=' + data2 + '&hidData3=' + data3
	url = url + '&gyosyaCd=' + intGyosyaCd+ '&wkMakerCd=' + intWkMakerCd + '&wkMakerPrvCd=' + intWkMakerPrvCd + '&wkCmGoodsCd=' + intWkCmGoodsCd + '&kanrenUserID=' + KanrenUserID + '&HyojiFlg=' + intHyojiFlg
	option = 'width=600,height=400,top=240,left=320,'
	option = option + 'toolbar=no,menubar=no,scrollbars=yes,'
	option = option + 'status=no,location=no,resizable=yes'

    if(window.subWin)subWin.close();
	subWin = window.open(url,'_blank',option);
}
//使用資材ﾃｰﾌﾞﾙﾎﾟｯﾌﾟｱｯﾌﾟ
function asjSubWinOpenTbl3(intHyojiFlg,Idx,intNum,intGyosyaCd,intWkMakerCd,intWkMakerPrvCd,intWkCmGoodsCd,KanrenUserID)
{
	var url
	var option
	var intFlg
	var data1 = ""
	var data2 = ""

	if (intHyojiFlg == 2) {
		intFlg = 0
	} else {
		intFlg = 1
		data1 = document.frmMeisai.input309.value
		data2 = document.frmMeisai.input310.value
	}
	
	url = 'siyosizai.asp?hidIdx=' + Idx + '&hidNum=' + intNum + '&hidFlg=' + intFlg + '&hidData1=' + data1 + '&hidData2=' + data2
	url = url + '&gyosyaCd=' + intGyosyaCd+ '&wkMakerCd=' + intWkMakerCd + '&wkMakerPrvCd=' + intWkMakerPrvCd + '&wkCmGoodsCd=' + intWkCmGoodsCd + '&kanrenUserID=' + KanrenUserID + '&HyojiFlg=' + intHyojiFlg
	option = 'width=600,height=400,top=240,left=320,'
	option = option + 'toolbar=no,menubar=no,scrollbars=yes,'
	option = option + 'status=no,location=no,resizable=yes'

    if(window.subWin)subWin.close();
	subWin = window.open(url,'_blank',option);
}
//品質規格ﾃｰﾌﾞﾙﾎﾟｯﾌﾟｱｯﾌﾟ
function asjSubWinOpenTbl4(intHyojiFlg,Idx,intNum,intGyosyaCd,intWkMakerCd,intWkMakerPrvCd,intWkCmGoodsCd,KanrenUserID)
{
	var url
	var option
	var intFlg
	var data1 = ""
	var data2 = ""
	var data3 = ""

	if (intHyojiFlg == 2) {
		intFlg = 0
	} else {
		intFlg = 1
		data1 = document.frmMeisai.input366.value
		data2 = document.frmMeisai.input367.value
		data3 = document.frmMeisai.input368.value
	}
	
	url = 'hinshitsukikaku.asp?hidIdx=' + Idx + '&hidNum=' + intNum + '&hidFlg=' + intFlg + '&hidData1=' + data1 + '&hidData2=' + data2 + '&hidData3=' + data3
	url = url + '&gyosyaCd=' + intGyosyaCd+ '&wkMakerCd=' + intWkMakerCd + '&wkMakerPrvCd=' + intWkMakerPrvCd + '&wkCmGoodsCd=' + intWkCmGoodsCd + '&kanrenUserID=' + KanrenUserID + '&HyojiFlg=' + intHyojiFlg
	option = 'width=600,height=400,top=240,left=320,'
	option = option + 'toolbar=no,menubar=no,scrollbars=yes,'
	option = option + 'status=no,location=no,resizable=yes'

    if(window.subWin)subWin.close();
	subWin = window.open(url,'_blank',option);
}
//画像データﾎﾟｯﾌﾟｱｯﾌﾟ
function asGazoPopup(intKbn,HyojiFlg,GyosyaCd,MakerCd,MakerPrvCd,CmGoodsCd,KanrenUserID,WkTime,TblFlg)
{
	var url
	var option

	if(intKbn>10){
		url = 'gazo_output.asp?hidKUBUN=' + intKbn
	}
	else{
		url = 'gazo_output.asp?hidKUBUN=0' + intKbn
	}

	url = url + '&hidWkTime=' + WkTime + '&hyojiFlg=' + HyojiFlg + '&gyosyaCd=' + GyosyaCd + '&wkMakerCd=' + MakerCd + '&wkMakerPrvCd=' + MakerPrvCd + '&wkCmGoodsCd=' + CmGoodsCd + '&KanrenUserID=' + KanrenUserID + '&TblFlg=' + TblFlg
	option = 'width=700,height=700,top=240,left=320,'
	option = option + 'toolbar=no,menubar=no,scrollbars=yes,'
	option = option + 'status=no,location=no,resizable=yes'

    if(window.subWin)subWin.close();
	subWin = window.open(url,'_blank',option);
}

//原産国コード
function setGensankokuCD(Index, Name, Renban)
{
	if (Renban=='61') {
		frmMeisai.input61.value = Index
		document.frmMeisai.hidCtgryData[62].value = Index
	} else {
		frmMeisai.input313.value = Index
		frmMeisai.input314.value = Name
		document.frmMeisai.hidCtgryData[11].value = Index
		document.frmMeisai.hidCtgryData[12].value = Name
	}
}


//読込みボタン押下時（未完了）
function afReadWKData(Index)
{
	frmMeisai.hidHyojiFlg.value = 'read'
	frmMeisai.hidWKReadIndex.value = Index
	frmMeisai.hidPhase.value = 2
	parent.fraList.document.frmList.hidHyojiFlg.value = 'read'
	parent.fraMeisai.document.frmMeisai.submit();
}

//読込みボタン押下時（一時保存）
function afReadTmpData(Index)
{
	afDeleteimg2(1); //削除ボタン制御解除
	
	frmMeisai.hidHyojiFlg.value = 'readHozon'
	frmMeisai.hidWKReadIndex.value = Index
	frmMeisai.hidPhase.value = 2
	parent.fraList.document.frmList.hidHyojiFlg.value = 'readHozon'
	parent.fraMeisai.document.frmMeisai.submit();
}

//カテゴリーボタン押下時
function asCtgryBtnClk(xCtgryId,HyojiFlg){
	
	frmMeisai.hidCtgryId.value = xCtgryId
	if(HyojiFlg==2){
	frmMeisai.hidPhase.value = 0
	}
	else{
	frmMeisai.hidPhase.value = 1
	}
	
	asSentakuSet();
	
	parent.fraMeisai.document.frmMeisai.submit();	
}

//条件選択項目のセット
function asSentakuSet(){
	var apIndex
	
	apIndex = 0
	while (apIndex <= parent.fraList.document.frmList.hidRecCnt.value-1) {
		document.frmMeisai.hidSentaku[apIndex].value = parent.fraList.document.frmList.hidSentaku[apIndex].value
		apIndex++;
	}
}

//商品情報の修正へ戻るボタン押下時
function asEditBtnClk(){
	var apIndex
	
	frmMeisai.hidHyojiFlg.value = ''
	frmMeisai.hidPhase.value = 3
	apIndex = 0
	while (apIndex <= parent.fraList.document.frmList.hidRecCnt.value-1) {
		document.frmMeisai.hidSentaku[apIndex].value = parent.fraList.document.frmList.hidSentaku[apIndex].value
		apIndex++;
	}
	parent.fraMeisai.document.frmMeisai.action="meisai.asp";
	parent.fraMeisai.document.frmMeisai.submit();	
}

//新規登録ボタン押下時
function asNewBtnClick(){
	frmMeisai.hidPhase.value = 2
	frmMeisai.hidHyojiFlg.value = 'new'
	parent.fraList.document.frmList.hidHyojiFlg.value = 'new'
	parent.fraMeisai.document.frmMeisai.submit();	
}

//更新続行ボタン押下時
function asUpdBtnClick(){
	frmMeisai.hidPhase.value = 2
	frmMeisai.hidHyojiFlg.value = 'upd'
	parent.fraList.document.frmList.hidHyojiFlg.value = 'upd'
	parent.fraMeisai.document.frmMeisai.submit();	
}

//入力リセットボタン押下時
function asResetBtnClick(xCtgryId){
	frmMeisai.hidPhase.value = 2
	frmMeisai.hidCtgryId.value = xCtgryId
	parent.fraMeisai.document.frmMeisai.submit();	
}

//入力桁数ﾁｪｯｸ
function aflimitChars(target,maxlength)
{
	var txt;
	var xValue=target.value;
	var i;
	var cnt;

	txt = "ｱｲｳｴｵｶｷｸｹｺｻｼｽｾｿﾀﾁﾂﾃﾄﾅﾆﾇﾈﾉﾊﾋﾌﾍﾎﾏﾐﾑﾒﾓﾔﾕﾖﾗﾘﾙﾚﾛﾜｦﾝｧｨｩｪｫｯｬｭｮｰ､｡｢｣ﾞﾟ･";
	cnt = 0;
	for(i=0; i<xValue.length; i++){ 
		if (escape(xValue.charAt(i)).length >= 4){
			if(txt.indexOf(xValue.charAt(i),0) == -1){
				cnt+=2; 
			}else{
				cnt++;}
		}else{ 
			cnt++;}
	}
	if (cnt >= maxlength){
		alert(maxlength + "字数以内で入力してください(全角文字の文字数は２で数える)");
		if(parent.fraCommand.afIsEnabled(target)){
			target.focus();
		}
		return false;
	}
	return true;
}

//入力値をセット
function afSetData(xValue, xIndex)
{
	document.frmMeisai.hidCtgryData[xIndex].value = xValue
}


    
//消費税率
function setZeiritsu(vValue, vIndex)
{
    if (document.getElementsByName('input91')[0]  !== undefined ) {
        if ( document.getElementsByName('input90')[0].value == '2'){
            document.getElementsByName('input91')[0].value = 0 ;
        } else if ( document.getElementsByName('input90')[0].value ==  '3'){ 
            document.getElementsByName('input91')[0].value = document.getElementsByName('hidHyoujyunzeiritsu')[0].value;
        } else if ( document.getElementsByName('input90')[0].value ==  '5'){ 
            document.getElementsByName('input91')[0].value = document.getElementsByName('hidKeigenzeiritsu')[0].value ;  
        } else {
            document.getElementsByName('input91')[0].value = '' ;
        } 
    } 
   afSetData(vValue, vIndex) ;
}

//◆◆◆入力値データチェック◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
function afInputChk(HyojiFlg, Flg, Kubun)
{
	var apIdx
	var mathData
	var length
	
	if (HyojiFlg==2) {
		return true;
	}

	if (Flg=='upload') {
	} else {
		//if (Flg=='9') {
			if (parent.fraMeisai.document.frmMeisai.hidCtgryName[0].value=='ITFコード') {
				if (parent.fraMeisai.document.frmMeisai.hidCtgryData[0].value=='') {
					return true;
				}
			}
			if (parent.fraMeisai.document.frmMeisai.hidCtgryName[4].value=='内訳商品のメーカープライベートコード') {
				if (parent.fraMeisai.document.frmMeisai.hidCtgryData[4].value=='') {
					return true;
				}
			}
		//}
	}
		
	apIdx = 0
	while (apIdx <= document.frmMeisai.hidRecCnt.value-1){
		//必須ﾁｪｯｸ
		if (document.frmMeisai.hidHissu[apIdx].value=='1') {
			if (cfIsBlank(document.frmMeisai.hidCtgryData[apIdx], document.frmMeisai.hidCtgryName[apIdx], document.frmMeisai.hidCtgryInputName[apIdx].value)==false){return false;}
		}
		//数値ﾁｪｯｸ
		if (document.frmMeisai.hidSuuti[apIdx].value=='1') {
			if (cfChkNumber(document.frmMeisai.hidCtgryData[apIdx], document.frmMeisai.hidKetasu[apIdx].value, document.frmMeisai.hidCtgryName[apIdx].value, document.frmMeisai.hidCtgryInputName[apIdx].value)==false){return false;}
		}

		//日付妥当性ﾁｪｯｸ
		if (document.frmMeisai.hidHiduke[apIdx].value=='1') {
			if (cfChkDate(document.frmMeisai.hidCtgryData[apIdx],document.frmMeisai.hidCtgryName[apIdx].value,document.frmMeisai.hidCtgryInputName[apIdx].value)==false){return false;}
		}
		//半角ﾁｪｯｸ
		if (document.frmMeisai.hidHankaku[apIdx].value=='1') {
			if (cfChkHankaku(document.frmMeisai.hidCtgryData[apIdx],document.frmMeisai.hidCtgryName[apIdx].value,document.frmMeisai.hidCtgryInputName[apIdx].value)==false){return false;}
		}
		//全角ﾁｪｯｸ
		if (document.frmMeisai.hidZenkaku[apIdx].value=='1') {
			if (cfChkZenkaku(document.frmMeisai.hidCtgryData[apIdx],document.frmMeisai.hidCtgryName[apIdx].value,document.frmMeisai.hidCtgryInputName[apIdx].value)==false){return false;}
		}
		//小文字ﾁｪｯｸ
		if (document.frmMeisai.hidKomoji[apIdx].value=='1') {
			//document.frmMeisai.hidCtgryData[apIdx].value=document.frmMeisai.hidCtgryData[apIdx].value.toUpperCase
		}
		//指定文字ﾁｪｯｸ
		if (document.frmMeisai.hidSiteimoji[apIdx].value=='1') {
			if (asKigoChk(document.frmMeisai.hidCtgryData[apIdx],document.frmMeisai.hidCtgryName[apIdx].value,document.frmMeisai.hidCtgryInputName[apIdx].value)==false) {return false;}
		}
		//改行ｺｰﾄﾞﾁｪｯｸ
		if (document.frmMeisai.hidKaigyo[apIdx].value=='1') {
			if (DeleteLineFeed(document.frmMeisai.hidCtgryData[apIdx].value,document.frmMeisai.hidCtgryName[apIdx].value,document.frmMeisai.hidCtgryInputName[apIdx].value)==false){return false;}
		}
		//桁数ﾁｪｯｸ
		if (document.frmMeisai.hidKetasu[apIdx].value>=1) {
			if (cfChkLength(document.frmMeisai.hidCtgryData[apIdx],document.frmMeisai.hidKetasu[apIdx].value,document.frmMeisai.hidCtgryName[apIdx].value,document.frmMeisai.hidCtgryInputName[apIdx].value)==false){return false;}
		}
		//特殊ﾁｪｯｸ（Javascript指定）
		if (document.frmMeisai.hidJavascript[apIdx].value!='') {
			if (document.frmMeisai.hidCtgryName[apIdx].value=='メーカーコード') { 
				//if (asKetasuChkCD(document.frmMeisai.hidCtgryData[apIdx-1].value, document.frmMeisai.hidKetasu[apIdx].value, document.frmMeisai.hidCtgryName[apIdx].value,document.frmMeisai.hidCtgryInputName[apIdx].value)==false) {return false;}
				if (asKetasuChkCD(document.frmMeisai.hidCtgryData[apIdx-1].value, document.frmMeisai.hidCtgryData[apIdx].value, document.frmMeisai.hidCtgryName[apIdx].value,document.frmMeisai.hidCtgryInputName[apIdx].value,document.frmMeisai.hyojiFlg.value)==false) {return false;}
			}
			if (document.frmMeisai.hidJavascript[apIdx].value=='asKetasuChk') {
				if (asKetasuChk(document.frmMeisai.hidKetasu[apIdx].value, document.frmMeisai.hidCtgryData[apIdx].value,document.frmMeisai.hidCtgryName[apIdx].value,document.frmMeisai.hidCtgryInputName[apIdx].value)==false) {return false;}
			}
			if (document.frmMeisai.hidJavascript[apIdx].value=='asEISUChk') {
				if (asEISUChk(document.frmMeisai.hidCtgryData[apIdx].value,document.frmMeisai.hidCtgryName[apIdx].value,document.frmMeisai.hidCtgryInputName[apIdx].value)==false) {return false;}
			}
			if (document.frmMeisai.hidJavascript[apIdx].value=='asOndoChk') {
			// ---- del-sta (Rev 10.1.4) by y.ikematsu ----
			// DLL側でﾁｪｯｸするため、コメントアウト
				//if (asOndoChk(document.frmMeisai.hidCtgryData[apIdx-1].value,document.frmMeisai.hidCtgryData[apIdx].value,document.frmMeisai.hidCtgryName[apIdx].value,document.frmMeisai.hidCtgryInputName[apIdx].value)==false) {return false;}
			// ---- del-end (Rev 10.1.4) by y.ikematsu ----
			}
			if (document.frmMeisai.hidJavascript[apIdx].value=='asBlnkChk') {
			// ---- del-sta (Rev 10.1.4) by y.ikematsu ----
			// DLL側でﾁｪｯｸするため、コメントアウト
				//if (asBlnkChk(document.frmMeisai.hidCtgryData[apIdx-1].value,document.frmMeisai.hidCtgryData[apIdx].value,document.frmMeisai.hidCtgryName[apIdx].value,document.frmMeisai.hidCtgryInputName[apIdx].value)==false) {return false;}
			// ---- del-end (Rev 10.1.4) by y.ikematsu ----
			}
			if (document.frmMeisai.hidJavascript[apIdx].value=='asBlnkChk2') {
			// ---- del-sta (Rev 10.1.4) by y.ikematsu ----
			// DLL側でﾁｪｯｸするため、コメントアウト
				// if (asBlnkChk2(document.frmMeisai.hidCtgryData[apIdx-3].value,document.frmMeisai.hidCtgryData[apIdx-2].value,document.frmMeisai.hidCtgryData[apIdx-1].value,document.frmMeisai.hidCtgryData[apIdx].value,document.frmMeisai.hidCtgryName[apIdx].value,document.frmMeisai.hidCtgryInputName[apIdx].value)==false) {return false;}
			// ---- del-end (Rev 10.1.4) by y.ikematsu ----
			}
			if (document.frmMeisai.hidJavascript[apIdx].value=='asKetasuChkOther') {
				if (asKetasuChkOther(document.frmMeisai.hidCtgryData[apIdx].value,document.frmMeisai.hidCtgryName[apIdx].value,document.frmMeisai.hidCtgryInputName[apIdx].value)==false) {return false;}
			}
			if (document.frmMeisai.hidJavascript[apIdx].value=='asKetasuChkOtherITF') {
				if (asKetasuChkOtherITF(document.frmMeisai.hidCtgryData[apIdx].value,document.frmMeisai.hidCtgryName[apIdx].value,document.frmMeisai.hidCtgryInputName[apIdx].value)==false) {return false;}
			}
			if (document.frmMeisai.hidJavascript[apIdx].value=='asZeroChk') {
			// ---- del-sta (Rev 10.1.4) by y.ikematsu ----
			// DLL側でﾁｪｯｸするため、コメントアウト
				//if (asZeroChk(document.frmMeisai.hidCtgryData[apIdx].value,document.frmMeisai.hidCtgryName[apIdx].value,document.frmMeisai.hidCtgryInputName[apIdx].value)==false) {return false;}
			// ---- del-end (Rev 10.1.4) by y.ikematsu ----
			}
			if (document.frmMeisai.hidJavascript[apIdx].value=='asFugoChk') {
				if (asFugoChk(document.frmMeisai.hidCtgryData[apIdx].value,document.frmMeisai.hidCtgryName[apIdx].value,document.frmMeisai.hidCtgryInputName[apIdx].value)==false) {return false;}
			}
			if (document.frmMeisai.hidJavascript[apIdx].value=='asZenDollChk') {
				if (asZenDollChk(document.frmMeisai.hidCtgryData[apIdx].value,document.frmMeisai.hidCtgryName[apIdx].value,document.frmMeisai.hidCtgryInputName[apIdx].value)==false) {return false;}
			}
			if (document.frmMeisai.hidJavascript[apIdx].value=='cfChkHankaku2') {
			// ---- del-sta (Rev 10.1.4) by y.ikematsu ----
			// DLL側でﾁｪｯｸするため、コメントアウト
				//if (cfChkHankaku2(document.frmMeisai.hidCtgryData[apIdx].value,document.frmMeisai.hidCtgryName[apIdx].value,document.frmMeisai.hidCtgryInputName[apIdx].value)==false) {return false;}
			// ---- del-end (Rev 10.1.4) by y.ikematsu ----
			}
			if (document.frmMeisai.hidJavascript[apIdx].value=='asEisuKigoChk') {
			// ---- del-sta (Rev 10.1.4) by y.ikematsu ----
			// DLL側でﾁｪｯｸするため、コメントアウト
				//if (asEisuKigoChk(document.frmMeisai.hidCtgryData[apIdx],document.frmMeisai.hidCtgryName[apIdx].value,document.frmMeisai.hidCtgryInputName[apIdx].value)==false) {return false;}
			// ---- del-end (Rev 10.1.4) by y.ikematsu ----
			}
			
			if (document.frmMeisai.hidCtgryData[apIdx].value != ''){
				if (document.frmMeisai.hidJavascript[apIdx].value=='asKirisute') {
					// 該当がある場合、アラートメッセージを出力する
					// 小数点以下がある場合
					mathData = document.frmMeisai.hidCtgryData[apIdx].value;
					length= mathData.indexOf(".");

					if(length != -1 && mathData.substring(length).length > 0){
						alert(document.frmMeisai.hidCtgryName[apIdx].value + " : 小数点以下は切り捨てられます。");
					}					
					asKirisute1(document.frmMeisai.hidCtgryData[apIdx])
				}
				if (document.frmMeisai.hidJavascript[apIdx].value=='asKirisute2') {
			
					// 該当がある場合、アラートメッセージを出力する
					// 小数点以下がある場合
					mathData = document.frmMeisai.hidCtgryData[apIdx].value;
					length= mathData.indexOf(".");

					if(length != -1 && mathData.substring(length).length > 2){
						alert(document.frmMeisai.hidCtgryName[apIdx].value + " : 小数点第2位以下は切り捨てられます。");
					}
			
					asKirisute2(document.frmMeisai.hidCtgryData[apIdx])
				}
				if (document.frmMeisai.hidJavascript[apIdx].value=='asKirisute3') {
			
					// 該当がある場合、アラートメッセージを出力する
					// 小数点以下がある場合
					mathData = document.frmMeisai.hidCtgryData[apIdx].value;
					length= mathData.indexOf(".");

					if(length != -1 && mathData.substring(length).length > 3){
						alert(document.frmMeisai.hidCtgryName[apIdx].value + " : 小数点第3位以下は切り捨てられます。");
					}
			
					asKirisute3(document.frmMeisai.hidCtgryData[apIdx])
				}
				if (document.frmMeisai.hidJavascript[apIdx].value=='asKirisute4') {
					
					// 該当がある場合、アラートメッセージを出力する
					// 小数点以下がある場合
					mathData = document.frmMeisai.hidCtgryData[apIdx].value;
					length= mathData.indexOf(".");

					if(length != -1 && mathData.substring(length).length > 4){
						alert(document.frmMeisai.hidCtgryName[apIdx].value + " : 小数点第4位以下は切り捨てられます。");
					}
			
					asKirisute4(document.frmMeisai.hidCtgryData[apIdx])
				}
			}
			
		}
		apIdx++;
	}
	if (Flg=='upload') {
		//ﾌｧｲﾙ存在ﾁｪｯｸ
		var fs;
		var str;
		try {
			fs = new ActiveXObject("Scripting.FileSystemObject");
			if(fs.FileExists(parent.fraMeisai.document.frmUpload.frmFileUp.uploadfile.value)){
			}else{
				alert("入力されたファイルが見つかりません。");
				return false;
			}
		} catch(e) {
			str = parent.fraMeisai.document.frmUpload.frmFileUp.uploadfile.value
			for (var i=0; i<str.length; i++) {
				if (i==1) {
					//if (str.charAt(i)==':') {
					//} else {
					//	alert("参照ボタンからファイルを選択してください。")
					//	return false;
					//}
				}
			}
		}
		//画像ﾌｧｲﾙの拡張子ﾁｪｯｸ
		var intLength
		var str = parent.fraMeisai.document.frmUpload.frmFileUp.uploadfile.value
		var extend
		intLength = str.length
		if (intLength==0) {
			return true;
		}
		extend = str.substring(intLength-3,intLength)
		if (Kubun==9 || Kubun==10 || Kubun==99) {
			if (extend=='JPG' || extend=='PNG' || extend=='GIF' || extend=='EPS' || extend=='TXT' || extend=='DOC' || extend=='XLS' || extend=='PPT' || extend=='PDF' || extend=='LZH' || extend=='ZIP' || extend=='jpg' || extend=='png' || extend=='gif' || extend=='eps' || extend=='txt' || extend=='doc' || extend=='xls' || extend=='ppt' || extend=='pdf' || extend=='lzh' || extend=='zip') {
			} else {
				alert("ファイル形式が間違っています。(JPG/PNG/GIF/EPS/TXT/DOC/XLS/PPT/PDF/LZH/ZIP)")
				parent.fraMeisai.document.frmUpload.frmFileUp.uploadfile.focus();
				return false;
			}
		} else {
			if (extend=='JPG' || extend=='jpg') {
			} else {
				alert("アップロードするファイル形式は、JPGのみ可能です。")
				parent.fraMeisai.document.frmUpload.frmFileUp.uploadfile.focus();
				return false;
			}
		}
	}	
	return true;
}

//入力値データチェック(一時保存時)
function afInputChkHozon(HyojiFlg, Flg, Kubun)
{
	var apIdx
	var mathData
	var length
<% '2014/05/08 Add Start %>
	var alDataCnt
	var noDataCnt
<% '2014/05/08 Add End %>

	apIdx = 0
	while (apIdx <= document.frmMeisai.hidRecCnt.value-1){
		//数値ﾁｪｯｸ
		if (document.frmMeisai.hidSuuti[apIdx].value=='1') {
			if (cfChkNumber(document.frmMeisai.hidCtgryData[apIdx], document.frmMeisai.hidKetasu[apIdx].value, document.frmMeisai.hidCtgryName[apIdx].value, document.frmMeisai.hidCtgryInputName[apIdx].value)==false){return false;}
		}
		//日付妥当性ﾁｪｯｸ
		if (document.frmMeisai.hidHiduke[apIdx].value=='1') {
			if (cfChkDate(document.frmMeisai.hidCtgryData[apIdx],document.frmMeisai.hidCtgryName[apIdx].value,document.frmMeisai.hidCtgryInputName[apIdx].value)==false){return false;}
		}
		//半角ﾁｪｯｸ
		if (document.frmMeisai.hidHankaku[apIdx].value=='1') {
			if (cfChkHankaku(document.frmMeisai.hidCtgryData[apIdx],document.frmMeisai.hidCtgryName[apIdx].value,document.frmMeisai.hidCtgryInputName[apIdx].value)==false){return false;}
		}
		//全角ﾁｪｯｸ
		if (document.frmMeisai.hidZenkaku[apIdx].value=='1') {
			if (cfChkZenkaku(document.frmMeisai.hidCtgryData[apIdx],document.frmMeisai.hidCtgryName[apIdx].value,document.frmMeisai.hidCtgryInputName[apIdx].value)==false){return false;}
		}
		//指定文字ﾁｪｯｸ
		if (document.frmMeisai.hidSiteimoji[apIdx].value=='1') {
			if (asKigoChk(document.frmMeisai.hidCtgryData[apIdx],document.frmMeisai.hidCtgryName[apIdx].value,document.frmMeisai.hidCtgryInputName[apIdx].value)==false) {return false;}
		}
		//改行ｺｰﾄﾞﾁｪｯｸ
		if (document.frmMeisai.hidKaigyo[apIdx].value=='1') {
			if (DeleteLineFeed(document.frmMeisai.hidCtgryData[apIdx].value,document.frmMeisai.hidCtgryName[apIdx].value,document.frmMeisai.hidCtgryInputName[apIdx].value)==false){return false;}
		}
		//桁数ﾁｪｯｸ
		if (document.frmMeisai.hidKetasu[apIdx].value>=1) {
			if (cfChkLength(document.frmMeisai.hidCtgryData[apIdx],document.frmMeisai.hidKetasu[apIdx].value,document.frmMeisai.hidCtgryName[apIdx].value,document.frmMeisai.hidCtgryInputName[apIdx].value)==false){return false;}
		}
	    //小数点以下がある場合
		if (document.frmMeisai.hidJavascript[apIdx].value!='') {
		    if (document.frmMeisai.hidCtgryData[apIdx].value != ''){
		        if (document.frmMeisai.hidJavascript[apIdx].value=='asKirisute') {
		            mathData = document.frmMeisai.hidCtgryData[apIdx].value;
		            length= mathData.indexOf(".");

		            // 該当がある場合、アラートメッセージを出力する
		            // 小数点以下がある場合
		            if(length != -1 && mathData.substring(length).length > 0){
		                alert(document.frmMeisai.hidCtgryName[apIdx].value + " : 小数点以下は切り捨てられます。");
		            }					
		            asKirisute1(document.frmMeisai.hidCtgryData[apIdx])
		        }
		        if (document.frmMeisai.hidJavascript[apIdx].value=='asKirisute2') {
			
		            // 該当がある場合、アラートメッセージを出力する
		            // 小数点以下がある場合
		            mathData = document.frmMeisai.hidCtgryData[apIdx].value;
		            length= mathData.indexOf(".");

		            if(length != -1 && mathData.substring(length).length > 2){
		                alert(document.frmMeisai.hidCtgryName[apIdx].value + " : 小数点第2位以下は切り捨てられます。");
		            }
			
		            asKirisute2(document.frmMeisai.hidCtgryData[apIdx])
		        }
		        if (document.frmMeisai.hidJavascript[apIdx].value=='asKirisute3') {
			
		            // 該当がある場合、アラートメッセージを出力する
		            // 小数点以下がある場合
		            mathData = document.frmMeisai.hidCtgryData[apIdx].value;
		            length= mathData.indexOf(".");

		            if(length != -1 && mathData.substring(length).length > 3){
		                alert(document.frmMeisai.hidCtgryName[apIdx].value + " : 小数点第3位以下は切り捨てられます。");
		            }
			
		            asKirisute3(document.frmMeisai.hidCtgryData[apIdx])
		        }
		        if (document.frmMeisai.hidJavascript[apIdx].value=='asKirisute4') {
					
		            // 該当がある場合、アラートメッセージを出力する
		            // 小数点以下がある場合
		            mathData = document.frmMeisai.hidCtgryData[apIdx].value;
		            length= mathData.indexOf(".");

		            if(length != -1 && mathData.substring(length).length > 4){
		                alert(document.frmMeisai.hidCtgryName[apIdx].value + " : 小数点第4位以下は切り捨てられます。");
		            }
			
		            asKirisute4(document.frmMeisai.hidCtgryData[apIdx])
		        }
		    }
			
		}
		apIdx++;
	}
<% '2014/05/08 Add Start %>
	apIdx = 0
	alDataCnt = 0
	noDataCnt = 0
	while (apIdx <= document.frmMeisai.hidRecCnt.value-1){
	    object=document.getElementById(document.frmMeisai.hidCtgryInputName[apIdx].value)
	
        if (object && ((object.tagName.toLowerCase() == "input" && object.type == "text") || object.tagName.toLowerCase() == "textarea")) {
            if (document.frmMeisai.hidCtgryData[apIdx].value == '' ){
                noDataCnt ++;
            }
            alDataCnt++;
        }
		apIdx++;
	}
	if(noDataCnt == alDataCnt){
		document.frmMeisai.hidNoDataFlg.value = 1;
		if(document.frmMeisai.hidMenuMoveFlg.value == '1' ||
		   document.frmMeisai.hidMenuMoveFlg.value == '2' ){
			alert("全ての項目が未入力の為、一時保存は行われません。");
		}
	}else{
		document.frmMeisai.hidNoDataFlg.value = 0;
	}
<% '2014/05/08 Add End %>
	return true;
}

<% '2014/05/08 Add Start %>
//入力値データチェック(画像一時保存時)
function afInputChkHozonGazou()
{
	var apIdx
	var mathData
	var length
	var alDataCnt
	var noDataCnt

	apIdx = 1
	alDataCnt = 0
	noDataCnt = 0
	while (apIdx <= 13){

    	try {
	    	object=document.getElementById("btnGT" + ("0" + apIdx).slice(-2));
            if(object.value == "登録"){
	    	    noDataCnt ++;
            }
		}
		catch(e){
		}
	
		apIdx++;
	}
    try {
       	object=document.getElementById("btnGT99");
            if(object.value == "登録"){
	    	    noDataCnt ++;
            }
	}
	catch(e){
	}

	if(noDataCnt == 14){
		document.frmMeisai.hidNoDataFlg.value = 1;
		if(document.frmMeisai.hidMenuMoveFlg.value == '1' ||
		   document.frmMeisai.hidMenuMoveFlg.value == '2' ){
			alert("全ての項目が未入力の為、一時保存は行われません。");
		}
	}else{
		document.frmMeisai.hidNoDataFlg.value = 0;
	}
	return true;
}
<% '2014/05/08 Add End %>

//ITFコード新規追加ボタン押下時
function asITFAddBtnClk()
{
	var apIndex
	frmMeisai.hidPhase.value = 1
	frmMeisai.hidAddIUCode.value="ITF"
	apIndex = 0
	while (apIndex <= parent.fraList.document.frmList.hidRecCnt.value-1) {
		document.frmMeisai.hidSentaku[apIndex].value = parent.fraList.document.frmList.hidSentaku[apIndex].value
		apIndex++;
	}
	parent.fraMeisai.document.frmMeisai.hidLinkNo.value=''
	parent.fraMeisai.document.frmMeisai.submit();	
}
<% '2014/06/26 Add Start %>
//表示ITF削除ボタン押下時
function asITFDelBtnClk()
{
	var apIndex
	var object
	var colCnt
	parent.fraMeisai.document.frmMeisai.reset();	<%'削除時に画面をリセットする %>
	frmMeisai.hidPhase.value = 1
	frmMeisai.hidAddIUCode.value="ITF_DEL"

   	object=document.getElementsByName("hidCtgryData");
	colCnt = object.length;
	for(apIndex = 0 ;apIndex < colCnt ;apIndex++){
	   	object=document.getElementsByName(parent.fraMeisai.document.frmMeisai.hidCtgryInputName[apIndex].value);
		parent.fraMeisai.document.frmMeisai.hidCtgryData[apIndex].value = object[0].value
	}

	apIndex = 0
	while (apIndex <= parent.fraList.document.frmList.hidRecCnt.value-1) {
		document.frmMeisai.hidSentaku[apIndex].value = parent.fraList.document.frmList.hidSentaku[apIndex].value
		apIndex++;
	}
	parent.fraMeisai.document.frmMeisai.hidLinkNo.value=''
	parent.fraMeisai.document.frmMeisai.submit();	
}
<% '2014/06/26 Add End %>

//内訳情報新規追加ボタン押下時
function asUtiwakeAddBtnClk()
{
	var apIndex
	frmMeisai.hidPhase.value = 1
	frmMeisai.hidAddIUCode.value="UTIWAKE"
	apIndex = 0
	while (apIndex <= parent.fraList.document.frmList.hidRecCnt.value-1) {
		document.frmMeisai.hidSentaku[apIndex].value = parent.fraList.document.frmList.hidSentaku[apIndex].value
		apIndex++;
	}
	parent.fraMeisai.document.frmMeisai.hidLinkNo.value=''
	parent.fraMeisai.document.frmMeisai.submit();
}
<% '2014/06/26 Add Start %>
//表示内訳削除ボタン押下時
function asUtiwakeDelBtnClk()
{
	var apIndex
	var object
	var colCnt
	parent.fraMeisai.document.frmMeisai.reset();	<%'削除時に画面をリセットする %>
	frmMeisai.hidPhase.value = 1
	frmMeisai.hidAddIUCode.value="UTIWAKE_DEL"

   	object=document.getElementsByName("hidCtgryData");
	colCnt = object.length;
	for(apIndex = 0 ;apIndex < colCnt ;apIndex++){
	   	object=document.getElementsByName(parent.fraMeisai.document.frmMeisai.hidCtgryInputName[apIndex].value);
		parent.fraMeisai.document.frmMeisai.hidCtgryData[apIndex].value = object[0].value
	}

	apIndex = 0
	while (apIndex <= parent.fraList.document.frmList.hidRecCnt.value-1) {
		document.frmMeisai.hidSentaku[apIndex].value = parent.fraList.document.frmList.hidSentaku[apIndex].value
		apIndex++;
	}
	parent.fraMeisai.document.frmMeisai.hidLinkNo.value=''
	parent.fraMeisai.document.frmMeisai.submit();
}
function afAskDelRec()
{
	//プログラム終了確認
	return confirm("削除しますがよろしいですか？");
}
<% '2014/06/26 Add End %>

//ITF･内訳コードリンクボタン押下時
function asLinkBtnClk(linkNo)
{
	var apIndex
	if (parent.fraMeisai.document.frmMeisai.hidCtgryName[0].value.replace(/^\s+|\s+$/g, "")=='ITFコード') {
		if (parent.fraMeisai.document.frmMeisai.hidCtgryData[0].value=='') {
			frmMeisai.hidPhase.value = 2
		} else {
			frmMeisai.hidPhase.value = 1
		}
	}
	if (parent.fraMeisai.document.frmMeisai.hidCtgryName[4].value.replace(/^\s+|\s+$/g, "")=='内訳商品のメーカープライベートコード') {
		if (parent.fraMeisai.document.frmMeisai.hidCtgryData[4].value=='') {
			frmMeisai.hidPhase.value = 2
		} else {
			frmMeisai.hidPhase.value = 1
		}
	}
	apIndex = 0
	while (apIndex <= parent.fraList.document.frmList.hidRecCnt.value-1) {
		document.frmMeisai.hidSentaku[apIndex].value = parent.fraList.document.frmList.hidSentaku[apIndex].value
		apIndex++;
	}
	document.frmMeisai.hidLinkNo.value=linkNo
	parent.fraMeisai.document.frmMeisai.submit();
}

//登録実行ボタン押下
function asExecute(HyojiFlg,xKanrenUser,xTblFlg)
{
	//サブウィンドウを閉じる
	parent.fraTitle.asUnload();

	//各ｺﾏﾝﾄﾞﾎﾞﾀﾝ制御
	afShinkiimg3(HyojiFlg,xKanrenUser,xTblFlg);
	
	parent.fraList.document.frmList.selectID.value=0
	parent.fraList.document.frmList.hidSelectID.value=0
	parent.fraList.document.frmList.hidBeforeSelectID.value=0
	parent.fraList.document.frmList.hidHyojiFlg.value = 'new'
	parent.fraList.document.frmList.submit();
	
	frmMeisai.hidPhase.value = 0
	frmMeisai.hidMastCtgryId.value = 0
	frmMeisai.hidCtgryId.value = 0
	frmMeisai.hidHyojiFlg.value = 'execute'
	frmMeisai.hidLinkNo.value = ''
	frmMeisai.action = 'touroku.asp'
	parent.fraMeisai.document.frmMeisai.submit();	
}
//更新ボタン押下（業者使用設定）
function asExecute2(HyojiFlg,xKanrenUser,xTblFlg)
{
	//各ｺﾏﾝﾄﾞﾎﾞﾀﾝ制御
	afShinkiimg3(HyojiFlg,xKanrenUser,xTblFlg);

	parent.fraList.document.frmList.selectID.value=0
	parent.fraList.document.frmList.hidSelectID.value=0
	parent.fraList.document.frmList.hidBeforeSelectID.value=0
	parent.fraList.document.frmList.hidHyojiFlg.value = 'new'
	parent.fraList.document.frmList.submit();
	
	frmMeisai.hidPhase.value = 0
	frmMeisai.hidHyojiFlg.value = 'execute2'
	parent.fraMeisai.document.frmMeisai.submit();	
}

//一時保存ボタン押下
function asExecuteHozon(HyojiFlg,xKanrenUser,xTblFlg)
{
	//各ｺﾏﾝﾄﾞﾎﾞﾀﾝ制御
    afShinkiimg3(HyojiFlg,xKanrenUser,xTblFlg);
    afModoruRecimgDisabled();
	
	parent.fraList.document.frmList.selectID.value=0
	parent.fraList.document.frmList.hidSelectID.value=0
	parent.fraList.document.frmList.hidBeforeSelectID.value=0
	parent.fraList.document.frmList.hidHyojiFlg.value = 'new'
	parent.fraList.document.frmList.submit();
	
	frmMeisai.hidPhase.value = 1
	frmMeisai.hidHyojiFlg.value = 'hozon'
	frmMeisai.action = 'meisai.asp'
	parent.fraMeisai.document.frmMeisai.submit();	
}

//画像登録･編集ボタン押下
function asGazoToroku(intKubun)
{
	frmMeisai.hidPhase.value = 2
	frmMeisai.hidKubun.value = intKubun
	frmMeisai.hidBtnClick.value = "edit"
	parent.fraMeisai.document.frmMeisai.submit();	
}

//画像確認ボタン押下
function asGazoKakunin(intKubun)
{
	frmMeisai.hidPhase.value = 2
	frmMeisai.hidKubun.value = intKubun
	frmMeisai.hidBtnClick.value = "confirm"
	parent.fraMeisai.document.frmMeisai.submit();	
}

//画像削除ボタン押下
function asGazoDelete(intKubun)
{
	frmMeisai.hidPhase.value = 2
	frmMeisai.hidKubun.value = intKubun
	frmMeisai.hidBtnClick.value = "delete"
	parent.fraMeisai.document.frmMeisai.submit();	
}

//画像DLボタン押下
function asFileDL(intKubun)
{
	frmMeisai.hidPhase.value = 2
	frmMeisai.hidKubun.value = intKubun
	frmMeisai.hidBtnClick.value = "download"
	parent.fraMeisai.document.frmMeisai.submit();	
}

//画像戻るボタン押下
function asBack(intKubun)
{
	frmMeisai.hidKubun.value = intKubun
	if (intKubun==9 || intKubun==10 || intKubun==99) {
		frmMeisai.hidPhase.value = 2
	} else {
		frmMeisai.hidPhase.value = 1
	}
	frmMeisai.hidBtnClick.value = ""
	parent.fraMeisai.document.frmMeisai.submit();
}
function asSetMastCtgryId(intValue)
{
	frmMeisai.hidMastCtgryId.value = intValue;
}
function asSetFileKbn(intKbn)
{
	frmMeisai.fileKbn.value = intKbn;
}
function asSetKey(intValue,intMastCtgry)
{
	if(intValue!=2){
		if(intMastCtgry!=1){
			frmMeisai.makerCd.value = document.frmMeisai.input2.value
			frmMeisai.makerPrvCd.value = document.frmMeisai.input3.value
			frmMeisai.cmGoodsCd.value = document.frmMeisai.input4.value
			frmMeisai.wkMakerCdKbn.value = document.frmMeisai.input1.value
			frmMeisai.wkMakerCd.value = document.frmMeisai.input2.value
			frmMeisai.wkMakerPrvCd.value = document.frmMeisai.input3.value
			frmMeisai.wkCmGoodsCd.value = document.frmMeisai.input4.value
		}
		else{
			frmMeisai.makerCd.value = document.frmMeisai.input3.value
			frmMeisai.makerPrvCd.value = document.frmMeisai.input4.value
			frmMeisai.cmGoodsCd.value = document.frmMeisai.input5.value
			frmMeisai.wkMakerCdKbn.value = document.frmMeisai.input2.value
			frmMeisai.wkMakerCd.value = document.frmMeisai.input3.value
			frmMeisai.wkMakerPrvCd.value = document.frmMeisai.input4.value
			frmMeisai.wkCmGoodsCd.value = document.frmMeisai.input5.value
		}
	}
}

//親画面遷移処理
//xFlg 0:戻る 1:処理一覧
function asHozonNext(xFlg)
{
	var apIndex
	
	//【戻る】
	if(xFlg==0){
		//条件選択項目のセット
		frmMeisai.hidPhase.value = 2;
		frmMeisai.hidHyojiFlg.value = "hozonAfter";
<% '2014/05/08 Add Start %>
		if(frmMeisai.hidNoDataFlg.value == 1){
			frmMeisai.hidPhase.value = 2;
			frmMeisai.hidHyojiFlg.value = "new";
		}
<% '2014/05/08 Add End %>
	//【処理一覧】
	}else{
		frmMeisai.hidPhase.value = "";
		frmMeisai.hidHyojiFlg.value = "";
	}
	
	document.frmMeisai.submit();
	
}

//登録内容確認(閲覧モードへ)
function asResult(xFlg,xKanrenUser,xTblFlg)
{
	afSyokuzaiimg2(xFlg,xKanrenUser,xTblFlg);
	parent.fraList.frmList.hyojiFlg.value = 2;
	frmMeisai.hyojiFlg.value = 2;
	document.frmMeisai.submit();
}

//コマンド部リロード処理
function afCommandReload(xFlg)
{
	parent.fraCommand.frmCommand.makerCd.value = frmMeisai.makerCd.value;
	parent.fraCommand.frmCommand.makerPrvCd.value = frmMeisai.makerPrvCd.value;
	parent.fraCommand.frmCommand.cmGoodsCd.value = frmMeisai.cmGoodsCd.value;
	
	parent.fraCommand.frmCommand.hidnoOnloadFlg.value = 1;
	parent.fraCommand.frmCommand.hyojiFlg.value = xFlg;
	parent.fraCommand.frmCommand.action='command.asp';
	parent.fraCommand.frmCommand.target='fraCommand';
	parent.fraCommand.frmCommand.submit();
}

//ITFコード選択
function asSetData(intValue,MakerCDKbn,MakerCD,MakerPrvCD,CmGoodsCD)
{
	frmMeisai.hidCtgryData.value = intValue + "," + MakerCDKbn + "," + MakerCD + "," + MakerPrvCD+ "," + CmGoodsCD
	frmMeisai.hidITFSelect.value = document.frmMeisai.elements['master'].options[intValue].text;
}

//-->
</script>
