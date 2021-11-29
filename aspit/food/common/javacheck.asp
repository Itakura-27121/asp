<!-- Revision 21.11.29 javacheck -->
<%
'************************************************************************
'*  ファイル名  : JavaScript文記述2
'*  機能概要    : JavaScript関数をそのまま書き出します
'*  備考        : 
'*  更新履歴    : 2001/02/13 Ver 001 版数を001とする  by 志藤
'*              : 2006/12/28 Ver 6.12.28 MAILﾁｪｯｸ用Javascript追加 by 山村
'*              : 2012/01/23 Rev 12.1.23 csFuncChkDateにて1900年以前をNG by 吉村
'*              : Rev 13.8.6 全角半角判定で'´¨±×÷°§¶'を2バイトとして数えるように修正 by 吉村
'*              : Rev 15.3.26 csFuncChkSQL_Master 追加 by 藤本
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No10 by 吉村
'************************************************************************
%>

<% sub csFuncIsBlank()
'************************************************************************
'*  関数名      : sub csFuncIsBlank(txtBox,xName)
'*  機能概要    : ブランクチェック及びSQL文チェック(シングルクォーテーションは使用不可)
'*  引数        : txtBox テキストボックス名, xName エラーメッセージ用名称
'*  戻り値      : True 成功, False 失敗
'*  備考        :
'*  更新履歴    : 2001/02/13 Ver 001 版数を001とする  by 志藤
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No10 by 吉村
'************************************************************************
%>
function csFuncIsBlank(txtBox,xName)
{
	var xValue=txtBox.value;
	<%'シングルクォーテーションを削除%>
	while(xValue.search("[']")!=-1){
		xValue=xValue.replace("'", "");
	}
	<%'両側半角全角スペースを削除%>
	while(xValue.charAt(0)==" "||xValue.charAt(0)=="　"){xValue = xValue.slice(1,99)}
	while(xValue.charAt(xValue.length-1)==" "||xValue.charAt(xValue.length-1)=="　"){xValue = xValue.slice(0,xValue.length-1)}
	
    if (!(txtBox.tagName.toLowerCase() == "input" && txtBox.type.toLowerCase() == "file")) {
        <%'input type=file以外の場合に修正値をセット%>
        txtBox.value = xValue;
    }
	<%'ブランクチェック%>
	if (xValue == "") {	
		alert(xName + "を入力してください");
		<%'ロックされていない場合のみセットフォーカス%>
		if(txtBox.disabled == false){
			txtBox.focus();
		}
		return false;
	}
	return true;
}
<% end sub %>

<% sub csFuncChkSQL()
'************************************************************************
'*  関数名　　: sub csFuncChkSQL(txtBox)
'*  版数　　　: 001
'*  機能概要　: SQL文チェック(シングルクォーテーションは使用不可)
'*  引数　　　: txtBox テキストボックス名
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/02/13 Ver 001 版数を001とする  by 志藤
'*			 : 2001/03/21 Ver 002 ダブルクォーテーションの削除追加 by 山村
'************************************************************************
%>
function csFuncChkSQL(txtBox)
{
	var xValue=txtBox.value;
	<%'シングルクォーテーションを削除%>
	while(xValue.search("[']")!=-1){
		xValue=xValue.replace("'", "");
	}
	<%'ダブルクォーテーションを削除%>
	while(xValue.search('["]')!=-1){
		xValue=xValue.replace('"', '');
	}
	txtBox.value = xValue;
	return true;
}
<%
end sub

sub csFuncChkSQL_Master()
'************************************************************************
'*  関数名　　: sub csFuncChkSQL_Master(txtBox)
'*  機能概要　: SQL文チェック(右記6種の文字は使用不可  & , ' " < >  )
'*  引数　　　: txtBox テキストボックス名
'*  戻り値　　: 無し
'*  備考　　　: csFuncChkSQL()を流用して作成
'*  更新履歴　: 2015/04/14 新規作成 by 藤本
'************************************************************************
%>
function csFuncChkSQL_Master(txtBox)
{
	var xValue=txtBox.value;

	<%'アンパサンド/カンマ/不等号を削除%>
	xValue=xValue.replace(/["'&,<>]/g, '');
	
	txtBox.value = xValue;
}
<%
end sub


sub csFuncChkComma()
'************************************************************************
'*  関数名　　: sub csFuncChkComma(txtBox)
'*  版数　　　: 001
'*  機能概要　: カンマ有無チェック(カンマは使用不可)
'*  引数　　　: txtBox テキストボックス名
'*  戻り値　　: 常にTrue
'*  備考　　　:
'*  更新履歴　: Rev 11.11.22 新規作成 by 吉村
'************************************************************************
%>
function csFuncChkComma(txtBox)
{
	var xValue=txtBox.value;
	<%'カンマを削除%>
	while(xValue.search("[,]")!=-1){
		xValue=xValue.replace(",", "");
	}
	txtBox.value = xValue;
	return true;
}
<%
end sub

sub csFuncChkBracket()
'************************************************************************
'*  関数名　　: sub csFuncChkBracket(txtBox)
'*  版数　　　: 001
'*  機能概要　: 中括弧有無チェック(中括弧"{}"は使用不可)
'*  引数　　　: txtBox テキストボックス名
'*  戻り値　　: 常にTrue
'*  備考　　　:
'*  更新履歴　: Rev 11.11.28 新規作成 by 吉村
'************************************************************************
%>
function csFuncChkBracket(txtBox)
{
	var xValue=txtBox.value;
	<%'左中括弧を削除%>
	while(xValue.search("[{]")!=-1){
		xValue=xValue.replace("{", "");
	}
	<%'右中括弧を削除%>
	while(xValue.search('[}]')!=-1){
		xValue=xValue.replace('}', '');
	}
	txtBox.value = xValue;
	return true;
}
<%
end sub
%>
<% sub csFuncIsCode()
'************************************************************************
'*  関数名　　: sub csFuncIsCode()
'*  版数　　　: 002
'*  機能概要　: コードチェック(数字のみ許可)
'*  引数　　　: txtBox テキストボックス名
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/02/13 Ver 001 版数を001とする  by 志藤
'*  更新履歴　: 2001/04/23 Ver 002 引数xNum以上の数のみTrueに変更 By 志藤
'************************************************************************
%>
function csFuncIsCode(txtBox,xNum)
{
	var xValue=txtBox.value;
	var i=0;
	var xChkNum;
	
	if (typeof(xNum) == "undefined"){
		xChkNum = 1;
	}else{
		xChkNum = xNum;
	}
	<%'半角全角スペースを削除%>
	while(xValue.search("[ 　]")!=-1){
		xValue=xValue.replace(" ", "").replace("　", "");
	}
	<%'NULLはOK%>
	if (xValue == ""){
		txtBox.value = xValue;
	}else{
		<%'先頭が"0"なら取り除く%>
		while (xValue.charAt(i)=="0"){
			xValue = xValue.slice(1,99)
		}
		if (xValue=="" && txtBox.value!=""){
			xValue = "0";
		}
		for (i=0; i<xValue.length; i++)
		{
			if ("0123456789".indexOf(xValue.charAt(i),0) < 0){
				alert("正しい数値を入力してください");
				<%'ロックされていない場合のみセットフォーカス%>
				if(txtBox.disabled == false){
					txtBox.focus();
				}
				return false;
			}
		}
		txtBox.value = xValue;
		if (xValue < xChkNum){
			alert(xChkNum + "以上の数値を入力してください");
			<%'ロックされていない場合のみセットフォーカス%>
			if(txtBox.disabled == false){
				txtBox.focus();
			}
			return false;
		}
	}
	return true;
}
<% end sub %>

<% sub csFuncChkSyokuzaiCd()
'************************************************************************
'*  関数名　　: sub csChkSyokuzaiCd(txtBox,xName,xFlg)
'*  版数　　　: 001
'*  機能概要　: 食材コードチェック
'*  引数　　　: txtBox テキストボックス名, xName エラーメッセージ用名称, xFlg null許可
'*  戻り値　　: False 失敗
'*  備考　　　:
'*  更新履歴　: 2000/05/14 Ver 001 版数を001とする  by 志藤
'*  更新履歴　: 2000/05/15 Ver 001 NULLの許可を追加  by 山村
'************************************************************************
%>
function csFuncChkSyokuzaiCd(txtBox,xName,xFlg)
{
	var xValue=txtBox.value;
	var ZenByte = "あ".length;
	var zenkaku = "０１２３４５６７８９．－＋＿＠＜＞／＃＄％＆（）＝＊：";
	zenkaku += "ＡＢＣＤＥＦＧＨＩＪＫＬＭＮＯＰＱＲＳＴＵＶＷＸＹＺ";
	zenkaku += "ａｂｃｄｅｆｇｈｉｊｋｌｍｎｏｐｑｒｓｔｕｖｗｘｙｚ";
	var hankaku = "0123456789.-+_@<>/#$%&()=*:";
	hankaku += "ABCDEFGHIJKLMNOPQRSTUVWXYZ";
	hankaku += "abcdefghijklmnopqrstuvwxyz";
	<%'シングルクォーテーションを削除%>
	while(xValue.search("[']")!=-1){
		xValue=xValue.replace("'", "");
	}
	<%'ダブルクォーテーションを削除%>
	while(xValue.search('["]')!=-1){
		xValue=xValue.replace('"', '');
	}
	<%'両側半角全角スペースを削除%>
	while(xValue.charAt(0)==" "||xValue.charAt(0)=="　"){xValue = xValue.slice(1,99)}
	while(xValue.charAt(xValue.length-1)==" "||xValue.charAt(xValue.length-1)=="　"){xValue = xValue.slice(0,xValue.length-1)}
	<%'ブランクチェック%>
	if (xFlg == "" || xFlg == false || xFlg == null){
		if (xValue == "") {	
			alert(xName + "を入力してください");
			<%'ロックされていない場合のみセットフォーカス%>
			if(txtBox.disabled == false){
				txtBox.focus();
			}
			return false;
	}}
	for(cnt=0;cnt<=hankaku.length-1;cnt++){
	  chktarget = zenkaku.substring(cnt*ZenByte,cnt*ZenByte+ZenByte);
	  while(xValue.indexOf(chktarget) >= 0){
	    xValue = xValue.substring(0,xValue.indexOf(chktarget))
	             + hankaku.charAt(cnt)
	             + xValue.substring(xValue.indexOf(chktarget)
	             + ZenByte,xValue.length);
	  }
	}
	<%'不正文字チェック%>
	for(cnt=0; cnt<xValue.length; cnt++){ 
		if(hankaku.indexOf(xValue.charAt(cnt),0) == -1){
			alert("不正な文字が使用されています");
			<%'ロックされていない場合のみセットフォーカス%>
			if(txtBox.disabled == false){
				txtBox.focus();
			}
			return false;
		}
	}
	txtBox.value=xValue;
	return true;
	
}
<% end sub %>

<% sub csFuncIsNumeric()
'************************************************************************
'*  関数名　　: sub csFuncIsNumeric()
'*  版数　　　: 001
'*  機能概要　: 数値チェック
'*  引数　　　: txtBox テキストボックス名
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　: エラー時はtxtBoxにフォーカス
'*  更新履歴　: 2001/02/13 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
function csFuncIsNumeric(txtBox)
{
	var xValue=txtBox.value;
	var xFugou="";
	var xDotChk=0;
	
	<%'半角全角スペースを削除%>
	while(xValue.search("[ 　]")!=-1){
		xValue=xValue.replace(" ", "").replace("　", "");
	}
	<%'先頭に符号があるなら一時退避させる%>
	if (xValue.charAt(0)=="+"||xValue.charAt(0)=="-"){
		xFugou = xValue.charAt(0);
		xValue = xValue.slice(1,99);
	}
	<%'先頭が"0"なら取り除く%>
	i=0;
	while (xValue.charAt(i)=="0"){
		xValue = xValue.slice(1,99)
	}
	if (xValue=="" && txtBox.value!=""){
		xValue = "0";
	}
	<%'先頭が"."なら0を先頭に加える%>
	if (xValue.charAt(0)=="."){
		xValue = "0" + xValue;
	}
	<%'最後が"."なら"."を取り除く%>
	if (xValue.charAt(xValue.length - 1)=="."){
		xValue = xValue.slice(0,eval(xValue.length) - 1);
	}
	
	for (i=0; i<xValue.length; i++){
		if ("0123456789.".indexOf(xValue.charAt(i),0) < 0){
			alert("正しい数値を入力してください");
			<%'ロックされていない場合のみセットフォーカス%>
			if(txtBox.disabled == false){
				txtBox.focus();
			}
			return false;
		}
		if (xValue.charAt(i)=="."){
			xDotChk = xDotChk + 1;
		}
		if (xDotChk==2){
			alert("正しい数値を入力してください");
			<%'ロックされていない場合のみセットフォーカス%>
			if(txtBox.disabled == false){
				txtBox.focus();
			}
			return false;
		}
	}
	if (xFugou=="-"){
		txtBox.value = xFugou + xValue;
	}else{
		txtBox.value = xValue;
	}
	return true;
}
<% end sub %>

<% sub csFuncIsNumeric2()
'************************************************************************
'*  関数名　　: sub csFuncIsNumeric2()
'*  版数　　　: 001
'*  機能概要　: 整数桁指定,小数桁指定を含んだ数値チェック
'*  引数　　　: txtBox テキストボックス名, xNumSeisu 整数桁数, xNumSyosu 小数桁数
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　: エラー時はtxtBoxにフォーカス
'*  更新履歴　: 2001/02/13 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
function csFuncIsNumeric2(txtBox,xNumSeisu,xNumSyosu)
{
	var xValue=txtBox.value;
	var xFugou="";
	var xDotChk=0;
	var xSeisu=0;
	var xSyosu=0;
	
	<%'半角全角スペースを削除%>
	while(xValue.search("[ 　]")!=-1){
		xValue=xValue.replace(" ", "").replace("　", "");
	}
	<%'先頭に符号があるなら一時退避させる%>
	if (xValue.charAt(0)=="+"||xValue.charAt(0)=="-"){
		xFugou = xValue.charAt(0);
		xValue = xValue.slice(1,99);
	}
	<%'先頭が"0"なら取り除く%>
	i=0;
	while (xValue.charAt(i)=="0"){
		xValue = xValue.slice(1,99)
	}
	if (xValue=="" && txtBox.value!=""){
		xValue = "0";
	}
	<%'先頭が"."なら0を先頭に加える%>
	if (xValue.charAt(0)=="."){
		xValue = "0" + xValue;
	}
	<%'最後が"."なら"."を取り除く%>
	if (xValue.charAt(xValue.length)=="."){
		xValue = xValue.slice(1,eval(xValue.length) - 1);
	}
	
	for (i=0; i<xValue.length; i++){
		if ("0123456789.".indexOf(xValue.charAt(i),0) < 0){
			alert("正しい数値を入力してください");
			<%'ロックされていない場合のみセットフォーカス%>
			if(txtBox.disabled == false){
				txtBox.focus();
			}
			return false;
		}
		if (xValue.charAt(i)=="."){
			xDotChk = xDotChk + 1;
		}
		if (xDotChk==2){
			alert("正しい数値を入力してください");
			<%'ロックされていない場合のみセットフォーカス%>
			if(txtBox.disabled == false){
				txtBox.focus();
			}
			return false;
		}
	}
	if (xFugou=="-"){
		txtBox.value = xFugou + xValue;
	}else{
		txtBox.value = xValue;
	}
	
	xSeisu = Math.floor(xValue)
	if (("" + xSeisu).length>xNumSeisu){
		alert("規定以上の数値を入力しています");
		<%'ロックされていない場合のみセットフォーカス%>
		if(txtBox.disabled == false){
			txtBox.focus();
		}
		return false;
	}
	xSyosu = eval(xValue.length) - eval(("" + xSeisu).length) - 1
	if (xSyosu>xNumSyosu){
		if (xNumSyosu==0){
			alert("小数は入力できません");
		}else{
			alert("小数部分は" + xNumSyosu + "桁以内です");}
		<%'ロックされていない場合のみセットフォーカス%>
		if(txtBox.disabled == false){
			txtBox.focus();
		}
		return false;
	}
	return true;
}
<% end sub %>

<% sub csFuncToHankaku()
'************************************************************************
'*  関数名　　: sub csFuncToHankaku()
'*  版数　　　: 001
'*  機能概要　: 全角文字から半角文字へ変換
'*  引数　　　: txtBox テキストボックス名
'*  戻り値　　: txtBox.value 半角文字
'*  備考　　　:
'*  更新履歴　: 2001/02/13 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
function csFuncToHankaku(txtBox)
{
	var xValue = txtBox.value;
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
	txtBox.value=xValue;
	return true;
}
<% end sub %>

<% sub csFuncNumcompare()
'************************************************************************
'*  関数名　　: sub csFuncNumcompare()
'*  版数　　　: 001
'*  機能概要　: 数値大小比較チェック
'*  引数　　　: txtBox1 テキストボックス名1,  txtBox2 テキストボックス名2
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　: エラー時はtxtBox1にフォーカス
'*  更新履歴　: 2001/02/13 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
function csFuncNumcompare(txtBox1,txtBox2)
{
	var xValue1=txtBox1.value;
	var xValue2=txtBox2.value;
	if (xValue1!="" && xValue2!=""){
		if (parseInt(xValue1) > parseInt(xValue2)){
			alert("範囲指定が誤っています")
			if(txtBox1.disabled == false){
				txtBox1.focus();
			}
			return false;
		}
	}
	return true;
}
<% end sub %>

<% sub csFuncChkLength()
'************************************************************************
'*  関数名    : sub csFuncChkLength()
'*  版数      : 001
'*  機能概要  : 文字数をカウント(全角は2文字)。最大文字数以上でエラーメッセージ
'*  引数      : txtBox テキストボックス名, maxLength 最大文字数
'*  戻り値    : True 成功, False 失敗
'*  備考      :
'*  更新履歴  : 2001/02/13 Ver 001 版数を001とする  by 志藤
'*            : 2009/05/27 Ver 002 '×'を2バイトとして数えるように修正 by 鈴木
'*            : Rev 13.8.6 '´¨±×÷°§¶'を2バイトとして数えるように修正 by 吉村
'************************************************************************
%>
function csFuncChkLength(txtBox,maxLength)
{
	var xValue=txtBox.value;
	var cnt = 0;
	for(var i=0; i<xValue.length; i++){
		if (escape(xValue.charAt(i)).length >= 4) {
			cnt += ("ｱｲｳｴｵｶｷｸｹｺｻｼｽｾｿﾀﾁﾂﾃﾄﾅﾆﾇﾈﾉﾊﾋﾌﾍﾎﾏﾐﾑﾒﾓﾔﾕﾖﾗﾘﾙﾚﾛﾜｦﾝｧｨｩｪｫｯｬｭｮｰ､｡｢｣ﾞﾟ･".indexOf(xValue.charAt(i)) == -1) ? 2 : 1;
		} else {
			cnt += ("´¨±×÷°§¶".indexOf(xValue.charAt(i)) == -1) ? 1 : 2;
		}
	}
	if (cnt > maxLength){
		alert(maxLength + "字数以内で入力してください(全角文字の文字数は２で数える)");
		<%'ロックされていない場合のみセットフォーカス%>
		if(txtBox.disabled == false){
			txtBox.focus();
		}
		return false;
	}
	return true;
}
<% end sub %>

<% sub csFuncChkDate()
'************************************************************************
'*  関数名　　: sub csFuncChkDate()
'*  版数　　　: 001
'*  機能概要　: 日付の妥当チェック
'*  引数　　　: xYear 年(yyyy), xMonth 月(m), xDay 日(d), 
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　: 
'*  更新履歴　: 2001/02/13 Ver 001 版数を001とする  by 志藤
'*  　　　　　: 2012/01/23 Rev 12.1.23 1900年以前をNG by 吉村
'************************************************************************
%>
function csFuncChkDate(xYear,xMonth,xDay)
{
	var xYear=xYear.value;
	var xMonth=xMonth.value;
	var xDay=xDay.value;
	var xDate = new Date(xYear,xMonth - 1,xDay);
	var chkMonth
	
	if (xYear=='' || (xYear - 0) < 1900){
		alert("日付の設定が誤っています");
		if(xYear.disabled == false){
			xYear.focus();
		}
		return false;
	}

	chkMonth = xDate.getMonth();
	if (xMonth - 1 != chkMonth){
		alert("日付の設定が誤っています");
		if(xYear.disabled == false){
			xYear.focus();
		}
		return false;
	}
	return true;
}
<% end sub %>

<% sub csFuncGetDayname()
'************************************************************************
'*  関数名　　: sub csFuncGetDayname()
'*  版数　　　: 001
'*  機能概要　: 曜日名取得
'*  引数　　　: xYear 年(yyyy), xMonth 月(m), xDay 日(d), 
'*    　　　　: idName 曜日を表示するタグのID名
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　: 
'*  更新履歴　: 2001/02/13 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
function csFuncGetDayname(xInputYear,xInputMonth,xInputDay,idName)
{
	xYear= xInputYear.value;
	xMonth=xInputMonth.value;
	xDay=xInputDay.value;
	
	if(xYear=='' || xYear=='0' || xYear=='9999'){idName.innerText="　　";return false;}
	if(xMonth=='' || xMonth=='0' || xMonth=='99'){idName.innerText="　　";return false;}
	if(xDay=='' || xDay=='0' || xDay=='99'){idName.innerText="　　";return false;}
	
	var chkDate = new Date(xYear,xMonth - 1,xDay);
	var chkMonth
	var daynum
	
	chkMonth = chkDate.getMonth();
	if (xMonth - 1 != chkMonth){
		idName.innerText="　　";
		return false;
	}
	daynum = chkDate.getDay();
	if (daynum == 0){
		idName.innerText="(日)";
		return true;
	}
	if (daynum == 1){
		idName.innerText="(月)";
		return true;
	}
	if (daynum == 2){
		idName.innerText="(火)";
		return true;
	}
	if (daynum == 3){
		idName.innerText="(水)";
		return true;
	}
	if (daynum == 4){
		idName.innerText="(木)";
		return true;
	}
	if (daynum == 5){
		idName.innerText="(金)";
		return true;
	}
	if (daynum == 6){
		idName.innerText="(土)";
		return true;
	}
}
<% end sub %>

<% sub csFuncDatecompare()
'*************************************************************************************
'*  関数名　　: sub csFuncDatecompare()
'*  版数　　　: 001
'*  機能概要　: 日付比較
'*  引数　　　: xFromYear 年(From), xFromMonth 月(From), xFromDay 日(From)
'*      　　　: xToYear 年(To), xToMonth 月(To), xToDay 日(To)
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　: 
'*  更新履歴　: 2001/02/13 Ver 001 版数を001とする  by 志藤
'*************************************************************************************
%>
function csFuncDatecompare(xFromYear,xFromMonth,xFromDay,xToYear,xToMonth,xToDay)
{
	var FromYear=xFromYear.value;
	var FromMonth=xFromMonth.value;
	var FromDay=xFromDay.value;
	var FromDate;
	var ToYear=xToYear.value;
	var ToMonth=xToMonth.value;
	var ToDay=xToDay.value;
	var ToDate;
	var chkstr;
	var i;
	FromDate = FromYear;
	//From月のフォーマット
	if (FromMonth.length == 1){
		FromDate = FromDate + "0" + FromMonth;
	}else{
		FromDate = "" + FromDate + FromMonth;
	}
	//From日のフォーマット
	if (FromDay.length == 1){
		FromDate = FromDate + "0" + FromDay;
	}else{
		FromDate = "" + FromDate + FromDay;
	}
	ToDate = ToYear;
	//To月のフォーマット
	if (ToMonth.length == 1){
		ToDate = ToDate + "0" + ToMonth;
	}else{
		ToDate = "" + ToDate + ToMonth;
	}
	//To日のフォーマット
	if (ToDay.length == 1){
		ToDate = ToDate + "0" + ToDay;
	}else{
		ToDate = "" + ToDate + ToDay;
	}
	if (eval(FromDate) > eval(ToDate)){
		alert("日付の範囲指定が誤っています");
		return false;
	}
	return true;
}
<% end sub %>

<% sub csFuncChkZenkaku()
'************************************************************************
'*  関数名    : csFuncChkZenkaku()
'*  版数      : 001
'*  機能概要  : 全角のチェックを行う
'*  引数      : txtBox テキストボックス名
'*  戻り値    : True 全角なし, False 全角あり
'*  備考      :
'*  更新履歴  : 2001/03/06 Ver 001 版数を001とする  by 山村
'*            : 2010/10/22 Rev 10.10.22 "Ｘ"を不可とする  by 土井
'*            : Rev 13.8.6 '´¨±×÷°§¶'を2バイトとして数えるように修正 by 吉村
'************************************************************************
%>
function csFuncChkZenkaku(txtBox)
{
	var xValue=txtBox.value;
	for(var i=0; i<xValue.length; i++){ 
		if (escape(xValue.charAt(i)).length >= 4) {
			if ("ｱｲｳｴｵｶｷｸｹｺｻｼｽｾｿﾀﾁﾂﾃﾄﾅﾆﾇﾈﾉﾊﾋﾌﾍﾎﾏﾐﾑﾒﾓﾔﾕﾖﾗﾘﾙﾚﾛﾜｦﾝｧｨｩｪｫｯｬｭｮｰ､｡｢｣ﾞﾟ･".indexOf(xValue.charAt(i)) == -1) {
				alert("半角で入力してください");
				txtBox.focus(); 
				return false;
			}
		} else {
			if ("´¨±×÷°§¶".indexOf(xValue.charAt(i)) > -1) {
				alert("半角で入力してください");
				txtBox.focus(); 
				return false;
			}
		}
	}
	return true;
}
<% end sub %>

<% sub csMailAddChk()
'************************************************************************
'*  関数名　　: sub csFuncIsBlank(txtBox,xName)
'*  版数　　　: 001
'*  機能概要　: ﾒｰﾙｱﾄﾞﾚｽﾁｪｯｸ
'*  引数　　　: txtBox テキストボックス名, xName エラーメッセージ用名称
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2006/12/28 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
function csMailAddChk(txtBox,xName)
{
var jMail = txtBox.value;	
	if(!jMail.match(/.*@.*\..*/i)){  	
		alert(xName + "が不正です。もう一度確認して下さい。");
		return false;
	}
	return true;
}
<% end sub %>
