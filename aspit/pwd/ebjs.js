//　関数名　　：EBJSright
//
//　機能　　　：右側表示
//
//　返り値　　：先頭空白埋めした文字列
//
//　引き数　　：文字列
//
//　機能説明　：文字列の先頭に空白を設定し右側表示する
//
//　備考　　　：
//

function EBJSright(str,sizelen) {
	str = new String(str)
	len = str.length
	spacelen = sizelen - len
	value = ""

	while ( spacelen > 0 ) {
		value = value + " "
		spacelen--
	}
	value = value + str
	return (value)
}


//　関数名　　：EBJSaddkanma
//
//　機能　　　：カンマ挿入
//
//　返り値　　：カンマ付きの文字列
//
//　引き数　　：文字列
//
//　機能説明　：文字列にカンマを挿入する
//
//　備考　　　：
//

function EBJSaddkanma(arg) {
	idx = 0
	arg = new String(arg)
	len = arg.length
	kanmatuki = ""

	if ( len > 3 ) {
		while ( len > 0 ) {
			kanmatuki = kanmatuki + arg.charAt(idx)
			if ( ( (len % 3) == 1 ) && ( len > 3 ) ) {
				kanmatuki = kanmatuki + ","
			}
			idx++
			len--
		}
		return (kanmatuki)
	}
	else {
		return (arg)
	}
}


//　関数名　　：EBJSmailcheck
//
//　機能　　　：Eﾒｰﾙｱﾄﾞﾚｽﾁｪｯｸ
//
//　返り値　　：正常：true 異常：false
//
//　引き数　　：入力ﾌｨｰﾙﾄﾞ
//
//　機能説明　：入力ﾌｨｰﾙﾄﾞの値がEﾒｰﾙｱﾄﾞﾚｽに不適切な場合はﾒｯｾｰｼﾞを表示する
//
//　備考　　　：
//

function EBJSmailcheck(thisform) {

	moto = thisform.value
	moto = new String(moto)
	len = moto.length

	if ( len > 0 ) {

		result = moto.search(/[^0-9a-zA-Z\.~\-_@]/)

		if (result >= 0){
			alert("Eﾒｰﾙｱﾄﾞﾚｽの入力はすべて半角にしてください。")
			thisform.value = ""
			thisform.focus()
			return (false)
		}

		result = moto.search(/([0-9a-zA-Z]|\.|~|-|_)+@([0-9a-zA-Z]|~|-|_)+\.([0-9a-zA-Z]|\.|~|-|_)+/)
		if (result == 0) {
			return (true)
		} else {
			alert("Eﾒｰﾙｱﾄﾞﾚｽが不正です。\n正しいEﾒｰﾙｱﾄﾞﾚｽを入力してください。")
			thisform.value = ""
			thisform.focus()
			return (false)
		}
	}
}


//　関数名　　：EBJSTrim
//
//　機能　　　：空白削除
//
//　返り値　　：空白なしの文字列
//
//　引き数　　：文字列
//
//　機能説明　：文字列から空白を削除する
//
//　備考　　　：
//

function EBJSTrim(str) {

    temp = str

    if (temp.charAt(0) == " ") {
        temp = temp.substring(1,temp.length)
        temp = EBJSTrim(temp)
    }
    if (temp.charAt(0) == "　") {
        temp = temp.substring(1,temp.length)
        temp = EBJSTrim(temp)
    }
    if (temp.charAt(temp.length-1) == " ") {
        temp = temp.substring(0,temp.length-1)
        temp = EBJSTrim(temp)
    }
        if (temp.charAt(temp.length-1) == "　") {
        temp = temp.substring(0,temp.length-1)
        temp = EBJSTrim(temp)
    }
    return temp
}


//　関数名　　：EBJSNancheck
//
//　機能　　　：数値ﾁｪｯｸ
//
//　返り値　　：正常：true 異常：false
//
//　引き数　　：入力ﾌｨｰﾙﾄﾞ
//
//　機能説明　：入力ﾌｨｰﾙﾄﾞの値が数値でない場合はﾒｯｾｰｼﾞを表示する
//
//　備考　　　：
//

function EBJSNancheck(thisform) {

	str = thisform.value
	str = new String(str)
	if (isNaN(str) == false) {
		return (true)
	} else {
		alert("正しい数値を入力してください。")
		thisform.value = ""
		thisform.focus()
		return (false)
	}
}


//　関数名　　：EBJSTelcheck
//
//　機能　　　：電話番号・FAX番号ﾁｪｯｸ
//
//　返り値　　：正常：true 異常：false
//
//　引き数　　：入力ﾌｨｰﾙﾄﾞ
//
//　機能説明　：入力ﾌｨｰﾙﾄﾞの値が電話番号またはFAX番号に不適切な場合はﾒｯｾｰｼﾞを表示する
//
//　備考　　　：
//

function EBJSTelcheck(thisform) {

	sTemp = thisform.value
	sTemp = new String(sTemp)
    
    // 括弧を検索
    if ((sTemp.indexOf("(",0) >= 0) && (sTemp.indexOf(")",0) >= 0)) {
		sTemp = sTemp.replace(/\(/,"")
		sTemp = sTemp.replace(/\)/,"")
	} 
	
	if (sTemp.indexOf("-",0) >= 0) {
		sTemp = sTemp.replace(/-/,"")
	}   

	if (sTemp.indexOf("-",0) >= 0) {
		sTemp = sTemp.replace(/-/,"")
	}   

	if (isNaN(sTemp) == false) {
		return (true)
	} else {
		alert("電話番号が不正です。\n正しい電話番号を入力してください。")
		thisform.value = ""
		thisform.focus()
		return (false)
	}
}