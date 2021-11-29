<!-- Revision 21.11.29 javascript-->
<%
'************************************************************************
'*  ファイル名  : JavaScript文記述
'*  機能概要    : 
'*  備考        :
'*  更新履歴    : 2000/11/16 Ver 001 版数を001とする  by 志藤
'*              : 2004/01/28 Rev 4.1.28 関数追加 by 井上
'*              : 2006/06/13 Revision 6.6.13  by 山村 FC版等、共通でASPを使用しているプログラムに対応したActiveX Viewer作成 
'*              : 2006/08/04 Revision 6.8.4 by T.Yoshimura csMakeConfigActiveXNewについて、ポップアップ型に対応
'*              : 2006/09/21 Ver 6.9.21 SQL書き換え版csOpenKigyoSubWin2追加 by T.Yoshimura
'*              : 2008/07/14 Ver 8.7.14  csOpenTenpoSubWinS/csOpenSyainSubWinS 新規作成 by M.Iiduka
'*              : 2008/08/22 Ver 8.8.22  csOpenTenpoSubWinSFC 新規作成 by M.Iiduka
'*              : 2008/11/05 Ver 8.11.5  csOpenTenpoOnlySubWinS 新規作成 by kita
'*              : 2008/11/07 Ver 8.12.15 csOpenKigyoSubWin3     新規作成 by kita
'*              : 2008/12/02 Ver 8.12.15 csOpenMakerSubWin      新規作成 by kita
'*              : 2009/03/02 Ver 9.3.2 csOpenTenpoSubWinS_multi,csOpenTenpoSubWinSFC_multi  新規作成 by 大庭
'*              : 2009/04/21 Ver 9.4.21 csOpenMakerSubWin  ﾒｰｶｰ機能追加による引数の追加 by tamura
'*              : 2009/06/04 Ver 9.6.4 by 田中　csOpenTenpoSubWinS_multiChk  PF2次フェーズ
'*              : 2009/11/25 Ver 9.11.25 csOpenGyoSyokuSubWin3() 新規作成 by 池松
'*              : 2010/08/18 Rev 10.8.18 csOpenKigyoSubWin4    新規作成 by 土井
'*              : 2010/10/21 Rev 10.10.21 csOpenKigyoSubWin5   新規作成 by 土井
'*              : 2010/11/22 Rev 10.11.22 csOpenSyainSubWinFCg 新規作成 by 土井
'*              : 2010/12/01 Rev 10.12.01 csOpenSyainSubWinFC 新規作成 by M.Iiduka
'*              : 2011/06/15 Ver 11.6.15 csOpenKigyoSubWin5廃止→csOpenKigyoZaikoSubWin 新規作成 by 神田
'*              : 2011/06/15 Ver 11.6.15 csOpenSiireZaikoSubWin 新規作成 by 神田
'*              : Rev 11.6.20 csOpenKigyoSubWin2に引数として営業所CD追加 by 神田
'*              : Rev 11.12.7 cfTextChgNumToStr,cfTextFormatNumber新規作成[iOS5の対応]
'*              :             ※OS判断は直書きしています by 神田
'*              : 2012/01/23 Rev 12.1.23 csChkDateにて1900年以前をNG by 吉村
'*              : 2012/04/19 Rev 12.4.19 csChkMenuCd 新規作成 by tamura
'*              : Rev 12.11.7 新iOS対応 by 高木
'*              : Rev 13.1.18 csOpenSiireSubWin_multiChk()追加 by 神田
'*              : Rev 13.5.14 csOpenKigyoSyokuzaiOrderbookSubWin()追加 by 佐藤
'*              : Rev 13.7.18 csIsBlankSecond()追加 by 森川
'*              : Rev 13.8.6 '´¨±×÷°§¶'を2バイトとして数えるように修正 by 吉村
'*              : Rev 13.9.26 cfTextChgNumToStrにiOSの判断が無かったので追加 by 田坂
'*              : Rev 15.3.26 csFixKeyCookie 追加 by 八太
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No10 by 吉村
'************************************************************************
%>
<% sub csIsBlank(txtBox,xName)
'************************************************************************
'*  関数名      : sub csIsBlank(txtBox,xName)
'*  機能概要    : ブランクチェック及びSQL文チェック(シングルクォーテーションは使用不可)
'*  引数        : txtBox テキストボックス名, xName エラーメッセージ用名称
'*  戻り値      : False 失敗
'*  備考        :
'*  更新履歴    : 2000/11/16 Ver 001 版数を001とする  by 志藤
'*              : 2001/03/21 Ver 002 ダブルクォーテーションの削除追加 by 山村
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No10 by 吉村
'************************************************************************
%>
	var xValue=<%=txtBox%>.value;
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
	
    if (!(<%=txtBox%>.tagName.toLowerCase() == "input" && <%=txtBox%>.type.toLowerCase() == "file")) {
        <%'input type=file以外の場合に修正値をセット%>
        <%=txtBox%>.value = xValue;
    }
	<%'ブランクチェック%>
	if (xValue == "") {	
		alert("<%=xName%>を入力してください");
		<%'ロックされていない場合のみセットフォーカス%>
		if(<%=txtBox%>.disabled == false){
			<%=txtBox%>.focus();
		}
		return false;
	}
<% end sub %>


<% sub csIsBlankSecond(txtBox,xName)
'************************************************************************
'*  関数名　　: sub csIsBlankSecond(txtBox,xName)
'*  版数　　　: 001
'*  機能概要　: ブランクチェック及びSQL文チェック(「'」,「"」,「\」は使用不可)
'*  引数　　　: txtBox テキストボックス名, xName エラーメッセージ用名称
'*  戻り値　　: False 失敗
'*  備考　　　: csIsBlankを流用して作成
'*  更新履歴  : Rev 13.7.18 新規作成 by 森川
'************************************************************************
%>
	var xValue=<%=txtBox%>.value;
	<%'シングルクォーテーションを削除%>
	while(xValue.search("[']")!=-1){
		xValue=xValue.replace("'", "");
	}
	<%'ダブルクォーテーションを削除%>
	while(xValue.search('["]')!=-1){
		xValue=xValue.replace('"', '');
	}
	<%'￥マークを削除%>
	xValue=xValue.replace(/\\/g, '');
	
	<%'両側半角全角スペースを削除%>
	while(xValue.charAt(0)==" "||xValue.charAt(0)=="　"){xValue = xValue.slice(1,99)}
	while(xValue.charAt(xValue.length-1)==" "||xValue.charAt(xValue.length-1)=="　"){xValue = xValue.slice(0,xValue.length-1)}
	
	<%=txtBox%>.value = xValue;
	<%'ブランクチェック%>
	if (xValue == "") {	
		alert("<%=xName%>を入力してください");
		<%'ロックされていない場合のみセットフォーカス%>
		if(<%=txtBox%>.disabled == false){
			<%=txtBox%>.focus();
		}
		return false;
	}
<% end sub %>



<% sub csChkSQL(txtBox)
'************************************************************************
'*  関数名　　: sub csChkSQL(txtBox)
'*  版数　　　: 001
'*  機能概要　: SQL文チェック(シングルクォーテーションは使用不可)
'*  引数　　　: txtBox テキストボックス名
'*  戻り値　　: False 失敗
'*  備考　　　:
'*  更新履歴　: 2000/11/16 Ver 001 版数を001とする  by 志藤
'*			 : 2001/03/21 Ver 002 ダブルクォーテーションの削除追加 by 山村
'************************************************************************
%>
	var xValue=<%=txtBox%>.value;
	<%'シングルクォーテーションを削除%>
	while(xValue.search("[']")!=-1){
		xValue=xValue.replace("'", "");
	}
	<%'ダブルクォーテーションを削除%>
	while(xValue.search('["]')!=-1){
		xValue=xValue.replace('"', '');
	}
	<%=txtBox%>.value = xValue;
<% end sub %>

<% sub csAskEnd(exeName)
'************************************************************************
'*  関数名　　: sub csAskAdd()
'*  版数　　　: 001
'*  機能概要　: プログラム終了確認
'*  引数　　　: exeName プログラム名称
'*  戻り値　　: False キャンセル
'*  備考　　　:
'*  更新履歴　: 2000/11/20 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
	if (confirm("<%=exeName%>を終了してよろしいですか？")==false){
		return false;
	}
<% end sub %>

<% sub csAskAdd(ctlName)
'************************************************************************
'*  関数名　　: sub csAskAdd()
'*  版数　　　: 001
'*  機能概要　: 登録確認
'*  引数　　　: ctlName キャンセル時戻りフォーカス位置
'*  戻り値　　: False キャンセル
'*  備考　　　:
'*  更新履歴　: 2000/11/16 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
	if (confirm("登録しますか？")==false){
		<%'ロックされていない場合のみセットフォーカス%>
		if(<%=ctlName%>.disabled == false){
			<%=ctlName%>.focus();
		}
		return false;
	}
<% end sub %>

<% sub csAskEdit(ctlName)
'************************************************************************
'*  関数名　　: sub csAskEdit()
'*  版数　　　: 001
'*  機能概要　: 更新確認
'*  引数　　　: ctlName キャンセル時戻りフォーカス位置
'*  戻り値　　: False キャンセル
'*  備考　　　:
'*  更新履歴　: 2000/11/16 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
	if (confirm("更新しますか？")==false){
		<%'ロックされていない場合のみセットフォーカス%>
		if(<%=ctlName%>.disabled == false){
			<%=ctlName%>.focus();
		}
		return false;
	}
<% end sub %>

<% sub csAskDel(ctlName)
'************************************************************************
'*  関数名　　: sub csAskDel()
'*  版数　　　: 001
'*  機能概要　: 削除確認
'*  引数　　　: ctlName キャンセル時戻りフォーカス位置
'*  戻り値　　: False キャンセル
'*  備考　　　:
'*  更新履歴　: 2000/11/16 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
	if (confirm("削除しますか？")==false){
		<%'ロックされていない場合のみセットフォーカス%>
		if(<%=ctlName%>.disabled == false){
			<%=ctlName%>.focus();
		}
		return false;
	}
<% end sub %>

<% sub csIsCode(txtBox)
'************************************************************************
'*  関数名　　: sub csIsCode()
'*  版数　　　: 002
'*  機能概要　: コードチェック(数字のみ許可)
'*  引数　　　: txtBox テキストボックス名
'*  戻り値　　: False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/02/07 Ver 001 版数を001とする  by 志藤
'*  更新履歴　: 2001/04/25 Ver 002 ZEROを入力不可とする By 志藤
'************************************************************************
%>
	var xValue=<%=txtBox%>.value;
	
	<%'半角全角スペースを削除%>
	while(xValue.search("[ 　]")!=-1){
		xValue=xValue.replace(" ", "").replace("　", "");
	}
	<%'NULLはOK%>
	if (xValue == ""){
		<%=txtBox%>.value = xValue;
	}else{
		<%'先頭が"0"なら取り除く%>
		i=0;
		while (xValue.charAt(i)=="0"){
			xValue = xValue.slice(1,99)
		}
		if (xValue=="" && <%=txtBox%>.value!=""){
			xValue = "0";
		}
	
		for (i=0; i<xValue.length; i++)
		{
			if ("0123456789".indexOf(xValue.charAt(i),0) < 0){
				alert("正しい数値を入力してください");
				<%'ロックされていない場合のみセットフォーカス%>
				if(<%=txtBox%>.disabled == false){
					<%=txtBox%>.focus();
				}
				return false;
			}
		}
		<%=txtBox%>.value = xValue;
		if (xValue < 1){
			alert("1以上の数値を入力してください");
			<%'ロックされていない場合のみセットフォーカス%>
			if(<%=txtBox%>.disabled == false){
				<%=txtBox%>.focus();
			}
			return false;
		}
	}
<% end sub %>

<% sub csIsNumeric(txtBox)
'************************************************************************
'*  関数名　　: sub csIsNumeric()
'*  版数　　　: 001
'*  機能概要　: 数値チェック
'*  引数　　　: txtBox テキストボックス名
'*  戻り値　　: False 失敗
'*  備考　　　: エラー時はtxtBoxにフォーカス
'*  更新履歴　: 2000/11/16 Ver 001 版数を001とする  by 志藤
'*  更新履歴　: 2001/01/29 Ver 001 版数を002とする(符号対応)  by 志藤
'************************************************************************
%>
	var xValue=<%=txtBox%>.value;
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
	if (xValue=="" && <%=txtBox%>.value!=""){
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
			if(<%=txtBox%>.disabled == false){
				<%=txtBox%>.focus();
			}
			return false;
		}
		if (xValue.charAt(i)=="."){
			xDotChk = xDotChk + 1;
		}
		if (xDotChk==2){
			alert("正しい数値を入力してください");
			<%'ロックされていない場合のみセットフォーカス%>
			if(<%=txtBox%>.disabled == false){
				<%=txtBox%>.focus();
			}
			return false;
		}
	}
	if (xFugou=="-"){
		<%=txtBox%>.value = xFugou + xValue;
	}else{
		<%=txtBox%>.value = xValue;
	}
<% end sub %>

<% sub csIsNumeric2(txtBox,Num1,Num2)
'************************************************************************
'*  関数名　　: sub csIsNumeric2()
'*  版数　　　: 001
'*  機能概要　: 整数桁指定,小数桁指定を含んだ数値チェック
'*  引数　　　: txtBox テキストボックス名, Num1 整数桁数, Num2 小数桁数
'*  戻り値　　: False 失敗
'*  備考　　　: エラー時はtxtBoxにフォーカス
'*  更新履歴　: 2001/01/25 Ver 001 版数を001とする  by 志藤
'************************************************************************
	'数値チェック
	call csIsNumeric(txtBox) 
%>
	var xNumSeisu=<%=Num1%>;
	var xNumSyosu=<%=Num2%>;
	var xSeisu=0;
	var xSyosu=0;
	
	xSeisu = Math.floor(xValue)
	if (("" + xSeisu).length>xNumSeisu){
		alert("規定以上の数値を入力しています");
		<%'ロックされていない場合のみセットフォーカス%>
		if(<%=txtBox%>.disabled == false){
			<%=txtBox%>.focus();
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
		if(<%=txtBox%>.disabled == false){
			<%=txtBox%>.focus();
		}
		return false;
	}
<% end sub %>

<% sub csToHankaku(txtBox)
'************************************************************************
'*  関数名　　: sub csToHankaku()
'*  版数　　　: 001
'*  機能概要　: 全角文字から半角文字へ変換
'*  引数　　　: txtBox テキストボックス名
'*  戻り値　　: txtBox.value 半角文字
'*  備考　　　:
'*  更新履歴　: 2000/11/16 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
	var xValue=<%=txtBox%>.value;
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
	<%=txtBox%>.value=xValue;
<% end sub %>

<% sub csChkSyokuzaiCd(txtBox,xName)
'************************************************************************
'*  関数名　　: sub csChkSyokuzaiCd(txtBox,xName)
'*  版数　　　: 001
'*  機能概要　: 食材コードチェック
'*  引数　　　: txtBox テキストボックス名, xName エラーメッセージ用名称
'*  戻り値　　: False 失敗
'*  備考　　　:
'*  更新履歴　: 2000/05/14 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
	var xValue=<%=txtBox%>.value;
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
	if (xValue == "") {	
		alert("<%=xName%>を入力してください");
		<%'ロックされていない場合のみセットフォーカス%>
		if(<%=txtBox%>.disabled == false){
			<%=txtBox%>.focus();
		}
		return false;
	}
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
			if(<%=txtBox%>.disabled == false){
				<%=txtBox%>.focus();
			}
			return false;
		}
	}
	<%=txtBox%>.value=xValue;
<% end sub %>

<% sub csNumcompare(txtBox1,txtBox2)
'************************************************************************
'*  関数名　　: sub csNumcompare()
'*  版数　　　: 001
'*  機能概要　: 数値大小比較チェック
'*  引数　　　: txtBox1 テキストボックス名1,  txtBox2 テキストボックス名2
'*  戻り値　　: False 失敗
'*  備考　　　: エラー時はtxtBox1にフォーカス
'*  更新履歴　: 2000/12/08 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
	var xValue1=<%=txtBox1%>.value;
	var xValue2=<%=txtBox2%>.value;
	if (xValue1!="" && xValue2!=""){
		if (parseInt(xValue1) > parseInt(xValue2)){
			alert("範囲指定が誤っています");
			if(<%=txtBox1%>.disabled == false){
				<%=txtBox1%>.focus();
			}
			return false;
		}
	}
<% end sub %>

<% sub csChkLength(txtBox,maxLength)
'************************************************************************
'*  関数名    : sub csChkLength()
'*  版数      : 001
'*  機能概要  : 文字数をカウント(全角は2文字)。最大文字数以上でエラーメッセージ
'*  引数      : txtBox テキストボックス名, maxLength 最大文字数
'*  戻り値    : False 失敗
'*  備考      :
'*  更新履歴  : 2000/12/05 Ver 001 版数を001とする  by 志藤
'*            : 2009/05/27 Ver 002 '×'を2バイトとして数えるように修正 by 鈴木
'*            : Rev 13.8.6 '´¨±×÷°§¶'を2バイトとして数えるように修正 by 吉村
'************************************************************************
%>
	var xValue=<%=txtBox%>.value;
	var cnt = 0;
	for(var i=0; i<xValue.length; i++){
		if (escape(xValue.charAt(i)).length >= 4) {
			cnt += ("ｱｲｳｴｵｶｷｸｹｺｻｼｽｾｿﾀﾁﾂﾃﾄﾅﾆﾇﾈﾉﾊﾋﾌﾍﾎﾏﾐﾑﾒﾓﾔﾕﾖﾗﾘﾙﾚﾛﾜｦﾝｧｨｩｪｫｯｬｭｮｰ､｡｢｣ﾞﾟ･".indexOf(xValue.charAt(i)) == -1) ? 2 : 1;
		} else {
			cnt += ("´¨±×÷°§¶".indexOf(xValue.charAt(i)) == -1) ? 1 : 2;
		}
	}
	if (cnt > <% = maxLength %>){
		alert("<% = maxLength %>字数以内で入力してください(全角文字の文字数は２で数える)");
		<%'ロックされていない場合のみセットフォーカス%>
		if(<%=txtBox%>.disabled == false){
			<%=txtBox%>.focus();
		}
		return false;
	}
<% end sub %>

<% sub csChkDate(xYear,xMonth,xDay)
'************************************************************************
'*  関数名　　: sub csChkDate()
'*  版数　　　: 001
'*  機能概要　: 日付の妥当チェック
'*  引数　　　: xYear 年(yyyy), xMonth 月(m), xDay 日(d), 
'*  戻り値　　: False 失敗
'*  備考　　　: 
'*  更新履歴　: 2000/12/21 Ver 001 版数を001とする  by 志藤
'*  　　　　　: 2012/01/23 Rev 12.1.23 1900年以前をNG by 吉村
'************************************************************************
%>
var xYear=<% = xYear %>.value;
var xMonth=<% = xMonth %>.value;
var xDay=<% = xDay %>.value;
var xDate = new Date(xYear,xMonth - 1,xDay);
var chkMonth
	
	if (xYear=='' || (xYear - 0) < 1900){
		alert("日付の設定が誤っています");
		<%'ロックされていない場合のみセットフォーカス%>
		if(<%=xYear%>.disabled == false){
			<%=xYear%>.focus();
		}
		return false;
	}
	
	chkMonth = xDate.getMonth();
	if (xMonth - 1 != chkMonth){
		alert("日付の設定が誤っています");
		<%'ロックされていない場合のみセットフォーカス%>
		if(<%=xYear%>.disabled == false){
			<%=xYear%>.focus();
		}
		return false;
	}
<% end sub %>

<% sub csGetDayname(xYear,xMonth,xDay,idName)
'************************************************************************
'*  関数名　　: sub csGetDayname()
'*  版数　　　: 001
'*  機能概要　: 曜日名取得
'*  引数　　　: xYear 年(yyyy), xMonth 月(m), xDay 日(d), 
'*    　　　　: idName 曜日を表示するタグのID名
'*  戻り値　　: False 失敗
'*  備考　　　: 
'*  更新履歴　: 2000/12/21 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
	var xYear=<% = xYear %>.value;
	var xMonth=<% = xMonth %>.value;
	var xDay=<% = xDay %>.value;
	
	if(xYear=='' || xYear=='0' || xYear=='9999'){<% = idName %>.innerText="　　";return false;}
	if(xMonth=='' || xMonth=='0' || xMonth=='99'){<% = idName %>.innerText="　　";return false;}
	if(xDay=='' || xDay=='0' || xDay=='99'){<% = idName %>.innerText="　　";return false;}
	
	var chkDate = new Date(xYear,xMonth - 1,xDay);
	var chkMonth
	var daynum
	
	chkMonth = chkDate.getMonth();
	if (xMonth - 1 != chkMonth){
		<% = idName %>.innerText="　　";
		return false;
	}
	daynum = chkDate.getDay();
	if (daynum == 0){
		<% = idName %>.innerText="(日)";
		return true;
	}
	if (daynum == 1){
		<% = idName %>.innerText="(月)";
		return true;
	}
	if (daynum == 2){
		<% = idName %>.innerText="(火)";
		return true;
	}
	if (daynum == 3){
		<% = idName %>.innerText="(水)";
		return true;
	}
	if (daynum == 4){
		<% = idName %>.innerText="(木)";
		return true;
	}
	if (daynum == 5){
		<% = idName %>.innerText="(金)";
		return true;
	}
	if (daynum == 6){
		<% = idName %>.innerText="(土)";
		return true;
	}
<% end sub %>

<% sub csChkSend()
'************************************************************************
'*  関数名　　: sub csChkSend()
'*  版数　　　: 001
'*  機能概要　: 重複送信のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 重複なし,False 重複
'*  備考　　　: function内では使用しないこと(呼び出しfunction名はcsChkSend)
'*  更新履歴　: 2000/12/07 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
var sent;
sent = 0;

function csChkSend()
{
	if(sent==0){
		sent=1;
		return true;
	}else{
		return false;
	}
}
<% end sub %>

<% sub csListboxToTextbox(listbox,txtbox)
'*************************************************************************************
'*  関数名　　: sub csListboxToTextbox()
'*  版数　　　: 001
'*  機能概要　: リストボックスで選択した値をテキストボックスに反映
'*  引数　　　: listbox リストボックス
'*      　　　: txtbox  テキストボックス
'*  戻り値　　: Trueのみ
'*  備考　　　: テキストボックスonBlurイベントで使用
'*      　　　: function内では使用しないこと(呼び出しfunction名はcsListboxToTextbox)
'*  更新履歴　: 2000/12/28 Ver 001 版数を001とする  by 志藤
'*************************************************************************************
%>
function csListboxToTextbox()
{
	<%=txtBox%>.value=<%=listbox%>.value;
	return true;
}
<% end sub %>

<% sub csTextboxToListbox(listbox,txtbox)
'*************************************************************************************
'*  関数名　　: sub csTextboxToListbox()
'*  版数　　　: 001
'*  機能概要　: テキストボックスで選択した値をリストボックスに反映
'*  引数　　　: listbox リストボックス
'*      　　　: txtbox  テキストボックス
'*  戻り値　　: Trueのみ
'*  備考　　　: リストボックス先頭OPTIONにはNullを入れること
'*      　　　: テキストボックスonChangeイベントとonBlurイベントで使用
'*      　　　: function内では使用しないこと(呼び出しfunction名はcsTextboxToListbox)
'*  更新履歴　: 2000/12/28 Ver 001 版数を001とする  by 志藤
'*************************************************************************************
%>
function csTextboxToListbox()
{
	var xIdx;
	var xMaxIdx;
	
	xMaxIdx = <%=listbox%>.length;

	for(xIdx=0; xIdx<xMaxIdx; xIdx++){
		if (<%=listbox%>.options[xIdx].value == <%=txtBox%>.value){
			<%=listbox%>.selectedIndex = xIdx;
			break;
		}	
	}
	if (xIdx==xMaxIdx){
	//リストボックスに値がない時は空白表示
		<%=listbox%>.selectedIndex = 0;
	}
	return true;
}
<% end sub %>

<% sub csOpenKigyoSubWin()
'************************************************************************
'*  関数名      : sub csOpenKigyoSubWin()
'*  機能概要    : 企業検索SUB WINDOW を OPEN する。
'*  引数        : ByVal apstrTenpo 企業名称格納リストボックスコントロール名(フォーム名付) form名.selTenpo
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/01/17 Ver 001 版数を001とする  by 山本
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<script language="JavaScript">
function csOpenKigyoSubWin(apstrKigyo){
	var url	
	var option
	url = '../../subwin/kigyo/kigyo_serch.asp?selKigyo=' + apstrKigyo;

	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}
</script>
<%
end sub 
%>
<% sub csOpenKigyoSubWin2()
'************************************************************************
'*  関数名      : sub csOpenKigyoSubWin2()
'*  機能概要    : 企業検索SUB WINDOW を OPEN する。
'*  引数        : ByVal apstrTenpo 企業名称格納リストボックスコントロール名(フォーム名付) form名.selTenpo
'*  備考        : JavaScript関数名が同一のため、sub csOpenKigyoSubWin()と同居不可。
'*              : sub csOpenKigyoSubWin()と置き換えて使用。
'*  更新履歴    : 2006/09/21 Ver 6.9.21 SQL書き換え版 by T.Yoshimura
'*              : Rev 11.6.20 引数に営業所CDを追加 by 神田
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<script language="JavaScript">
function csOpenKigyoSubWin(apstrKigyo,aplngEigyoCd){
	var url	
	var option
	url = '../../subwin/kigyo2/kigyo_search.asp?selKigyo=' + apstrKigyo;
	url = url + '&hidEigyoCd=' + aplngEigyoCd;

	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}
</script>
<%
end sub 
%>

<% sub csOpenKigyoSubWin3()
'************************************************************************
'*  関数名      : sub csOpenKigyoSubWin3()
'*  機能概要    : 企業検索SUB WINDOW を OPEN する。
'*  引数        : ByVal apstrTenpo 企業名称格納リストボックスコントロール名(フォーム名付) form名.selTenpo
'*  戻り値      : 無し
'*  備考        : fdb用
'*  更新履歴    : 2008/11/07 Ver 8.12.15 新規作成 by kita
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<script language="JavaScript">
function csOpenKigyoSubWin(apstrKigyo){
	var url	
	var option
	url = '../../subwin/kigyo/kigyo_search.asp?selKigyo=' + apstrKigyo;

	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}

</script>
<%
end sub 
%>

<% sub csOpenKigyoSubWin4()
'************************************************************************
'*  関数名      : sub csOpenKigyoSubWin4()
'*  機能概要    : 企業検索SUB WINDOW を OPEN する。
'*  引数        : ByVal apstrKigyo 企業名称格納リストボックスコントロール名(フォーム名付) form名.selKigyo
'*  備考        :
'*  更新履歴    : 2010/08/18 Ver 001 版数を001とする  by 土井
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<script language="JavaScript">
function csOpenKigyoSubWin4(apstrKigyo){
	var url	
	var option
	url = '../../subwin/kigyo3/kigyo_serch.asp?selKigyo=' + apstrKigyo;

	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}
</script>
<%
end sub 
%>

<% sub csOpenKigyoSubWin5()
'************************************************************************
'*  関数名　　: sub csOpenKigyoSubWin5()
'*  版数　　　: 002
'*  機能概要　: 企業検索SUB WINDOW を OPEN する。(卸在庫管理使用企業を表示)
'*  引数　　　: ByVal apstrKigyo 企業名称格納リストボックスコントロール名(フォーム名付) form名.selKigyo
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/10/21 Ver 001 版数を001とする  by 土井
'*  更新履歴　: 2011/06/15 Ver 11.6.15 使用廃止→csOpenKigyoZaikoSubWin()を用いるように！ by 神田
'************************************************************************
%>
<script language="JavaScript">
function csOpenKigyoSubWin5(apstrKigyo){
	var url	
	var option
	url = '../../subwin/kigyo4/kigyo_serch.asp?selKigyo=' + apstrKigyo;

	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}
</script>
<%
end sub 
%>

<% sub csOpenKigyoZaikoSubWin()
'************************************************************************
'*  関数名      : sub csOpenKigyoZaikoSubWin()
'*  機能概要    : 企業検索SUB WINDOW を OPEN する。(卸在庫管理使用企業を表示)
'*  引数        : selKigyo    : 企業名称格納ﾘｽﾄﾎﾞｯｸｽｺﾝﾄﾛｰﾙ名(ﾌｫｰﾑ名付) form.selKigyo
'*              : apstrShiire : ﾛｸﾞｲﾝ仕入先CD
'*              : apstrFunc   : 処理終了時呼出関数
'*  備考        :
'*  更新履歴    : 2011/06/15 Ver 11.6.15 版数を001とする by 神田
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<script language="JavaScript">
function csOpenKigyoZaikoSubWin(selKigyo,apstrShiire,apstrFunc){
	var url	
	var option
	url = '../../subwin/kigyo_zaiko/kigyo_zaiko.asp?selKigyo=' + selKigyo ;
	url = url + '&apstrShiire=' + apstrShiire ;
	url = url + '&apstrFunc=' + apstrFunc ;

	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}
</script>
<%
end sub 
%>

<% sub csOpenTenpoSubWin()
'************************************************************************
'*  関数名      : sub csOpenTenpoSubWin()
'*  機能概要    : 店舗検索SUB WINDOW を OPEN する。
'*  引数        : ByVal apstrTenpo 店舗名称格納リストボックスコントロール名(フォーム名付) form.selTenpo
'*  備考        :
'*  更新履歴    : 2001/01/17 Ver 001 版数を001とする  by 山口
'*              : 2001/01/23 Ver 002 VBScriptより引数を削除。Javascriptにて引数を使用する By Yama。
'*              : 2001/02/12 Ver 003 企業コードを引数に追加 Yama。
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<script language="JavaScript">
function csOpenTenpoSubWin(apstrTenpo,apstrKigyo){
	var url
	var option
	url = '../../subwin/tenpo/tenpo_serch.asp?selTenpo=' + apstrTenpo + '&apstrKigyo=' + apstrKigyo;

	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}
</script>
<%
'************************************************************************
'*  関数名      : function csOpenTenpoSubWinS()
'*  機能概要    : 店舗検索SUB WINDOW を OPEN する。※閉店店舗考慮版
'*  引数        : apstrTenpo 店舗名称格納リストボックスコントロール名(フォーム名付) form.selTenpo
'*              : apstrKigyo 企業CD
'*              : apstrBaseDate 基点日:対象日付
'*              : apstrFunc 処理終了時呼出関数(※省略可)
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2008/07/14 Ver 001 新規作成 by M.Iiduka
'*              : 2008/08/25 Ver 002 引数追加(apstrFunc) by M.Iiduka
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<script language="JavaScript">
function csOpenTenpoSubWinS(apstrTenpo,apstrKigyo,apstrBaseDate,apstrFunc){
	var url
	var option

	url = '../../subwin/tenpo_heiten/tenpo_serch.asp?selTenpo=' + apstrTenpo + '&apstrKigyo=' + apstrKigyo + '&apstrBaseDate=' + apstrBaseDate + '&apstrFunc=' + apstrFunc;

	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}
</script>

<%
'************************************************************************
'*  関数名      : function csOpenTenpoOnlySubWinS()
'*  機能概要    : 店舗検索SUB WINDOW を OPEN する。※閉店店舗考慮版
'*  引数        : apstrTenpo 店舗名称格納リストボックスコントロール名(フォーム名付) form.selTenpo
'*              : apstrKigyo 企業CD
'*              : apstrBaseDate 基点日:対象日付
'*              : apstrFunc 処理終了時呼出関数(※省略時 undefined を渡す)
'*              : apstrTenpoFlg 対象ﾃﾞｰﾀﾌﾗｸﾞ 
'*              : 0:店舗 1:店舗・本部 2:店舗・配送 3:本部・配送 引数無：全て 
'*  備考        :
'*  更新履歴    : 2008/11/05 Ver 001 新規作成 by kita
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<script language="JavaScript">
function csOpenTenpoOnlySubWinS(apstrTenpo,apstrKigyo,apstrBaseDate,apstrFunc,apstrTenpoFlg){
	var url
	var option

	url = '../../subwin/tenpo_heiten/tenpo_serch.asp?selTenpo=' + apstrTenpo + '&apstrKigyo=' + apstrKigyo + '&apstrBaseDate=' + apstrBaseDate + '&apstrFunc=' + apstrFunc + '&apstrTenpoFlg=' + apstrTenpoFlg ;

	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}
</script>

<%
'************************************************************************
'*  関数名      : function csOpenTenpoSubWinSFC()
'*  機能概要    : 店舗検索SUB WINDOW を OPEN する。※閉店店舗考慮版
'*  引数        : apstrTenpo 店舗名称格納リストボックスコントロール名(フォーム名付) form.selTenpo
'*              : apstrKigyo ログイン企業CD
'*              : apstrBaseDate 基点日:対象日付
'*              : apstrFcKigyo [FCジー版]選択FCザー企業CD、[FCザー版]選択FCジー企業CD
'*              : apstrFlg 1:FCジー版 2:FCザー版 3:SVR版
'*              : apstrTenpoKbn 9:店舗区分指定なしでの検索 9以外:店舗区分(店舗区分指定あり時)
'*              : apstrFunc 処理終了時呼出関数(※省略可)
'*  備考        :
'*  更新履歴    : 2008/08/22 Ver 001 新規作成 by M.Iiduka
'*              : 2010/03/04 Ver 002 SVR機能追加 by 鈴木
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<script language="JavaScript">
function csOpenTenpoSubWinSFC(apstrTenpo,apstrKigyo,apstrBaseDate,apstrFcKigyo,apstrFlg,apstrTenpoKbn,apstrFunc){
	var url
	var option
	
	url = '../../subwin/tenpo_heitenFC/tenpo_serch.asp?selTenpo=' + apstrTenpo + '&apstrKigyo=' + apstrKigyo+ '&apstrBaseDate=' + apstrBaseDate;
	url = url + '&apstrFcKigyo=' + apstrFcKigyo + '&apstrFlg=' + apstrFlg + '&apstrTenpoKbn=' + apstrTenpoKbn + '&apstrFunc=' + apstrFunc;
	
	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}
</script>
<%
end sub 
%>

<% sub csOpenTenpoSubWin_select()
'************************************************************************
'*  関数名      : sub csOpenTenpoSubWin_select()
'*  機能概要    : 店舗検索SUB WINDOW を OPEN する。
'*  引数        : ByVal apstrTenpo 店舗名称格納リストボックスコントロール名(フォーム名付) form.selTenpo
'*              : apstrKigyo ログイン企業CD
'*              : apstrBaseDate 基点日:対象日付
'*              : apstrTenpoFlg 対象ﾃﾞｰﾀﾌﾗｸﾞ 
'*              : apstrFcKbn FC区分 0 or Null or 省略:通常企業 1:FCｼﾞｰ 2:FCｻﾞｰ 3:ｽｰﾊﾟｰﾊﾞｲｻﾞｰ
'*              : apstrFcKigyo 選択企業コード　[FCジー版]選択FCザー企業CD、[FCザー版]選択FCジー企業CD(※省略時''を渡す)
'*              : apstrFunc 処理終了時呼出関数(※省略時 undefined を渡す)
'*              : apstrDataFmt データフォーマット　4：店舗コードのみ、12：企業コード＆店舗コード（省略時 4）
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2010/02/08 Ver 001 版数を001とする  by M.Iiduka
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<script language="JavaScript">
function csOpenTenpoSubWin_select(apstrTenpo,apstrKigyo,apstrBaseDate,apstrTenpoFlg,apstrFcKbn,apstrFcKigyo,apstrFunc,apstrDataFmt){
	var url
	var option
	if (apstrFcKbn == 2 && apstrFcKigyo == 0 && apstrFcKigyo != ''){
		apstrFcKigyo=apstrKigyo;
	}
	url = '../../subwin/tenpo_heiten2/tenpo_serch.asp?selTenpo=' + apstrTenpo + '&apstrKigyo=' + apstrKigyo + '&apstrBaseDate=' + apstrBaseDate;
	url = url + '&apstrTenpoFlg=' + apstrTenpoFlg + '&apstrFcKbn=' + apstrFcKbn + '&apstrFcKigyo=' + apstrFcKigyo + '&apstrFunc=' + apstrFunc + '&apstrDataFmt=' + apstrDataFmt;
	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}
</script>
<%
end sub 
%>

<% sub csOpenTenpoSubWinFC()
'************************************************************************
'*  関数名　　: sub csOpenTenpoSubWinFC()
'*  版数　　　: 001
'*  機能概要　: 店舗検索SUB WINDOW を OPEN する。(FCザー対応版)
'*  引数　　　: ByVal apstrTenpo 店舗名称格納リストボックスコントロール名(フォーム名付) form.selTenpo
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/01/17 Ver 7.1.17 版数を001とする  by 香山
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<script language="JavaScript">
function csOpenTenpoSubWinFC(apstrTenpo,apstrKigyo){
	var url
	var option
	url = '../../subwin/tenpo_search/tenpo_serch.asp?hidKigyoCd=' + apstrKigyo + '&ctlTenpoCd=' + apstrTenpo;

	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}
</script>
<%
end sub 
%>

<% sub csOpenTenpoOnlySubWin()
'************************************************************************
'*  関数名　　: sub csOpenTenpoOnlySubWin()
'*  版数　　　: 003
'*  機能概要　: 店舗検索SUB WINDOW を OPEN する。
'*  引数　　　: ByVal apstrTenpo 店舗名称格納リストボックスコントロール名(フォーム名付) form.selTenpo
'*  戻り値　　: 無し
'*  備考　　　: 店舗区分=0の店舗のみ検索
'*  更新履歴　: 2001/12/27 Ver 001 版数を001とする  by 山村
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<script language="JavaScript">
function csOpenTenpoOnlySubWin(apstrTenpo,apstrKigyo){
	var url
	var option
	url = '../../subwin/tenpoOnly/tenpo_serch.asp?selTenpo=' + apstrTenpo + '&apstrKigyo=' + apstrKigyo;

	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}
</script>
<%
end sub 
%>

<% sub csOpenTenpoSubWinS_multi()
'************************************************************************
'*  関数名　　: function csOpenTenpoSubWinS_multi()
'*  版数　　　: 001
'*  機能概要　: 店舗検索SUB WINDOW を OPEN する。※閉店店舗考慮版
'*  引数　　　: apstrTenpo 店舗名称格納リストボックスコントロール名(フォーム名付) form.selTenpo
'*      　　　: apstrKigyo 企業CD
'*      　　　: apstrBaseDate 基点日:対象日付
'*      　　　: apstrFunc 処理終了時呼出関数(※省略時 undefined を渡す)
'*      　　　: apstrTenpoFlg 対象ﾃﾞｰﾀﾌﾗｸﾞ 
'*      　　　: 0:店舗 1:店舗・本部 2:店舗・配送 3:本部・配送 引数無：全て 
'*      　　　: apstrMultiFlg 0:通常ﾀｲﾌﾟｾﾚｸﾄﾎﾞｯｸｽ　1:ﾏﾙﾁﾀｲﾌﾟｾﾚｸﾄﾎﾞｯｸｽ
'*      　　　: apstrNoselectValue 「選択なし」のVALUE値（apstrMultiFlg=1の場合のみ有効 選択なしの選択が解除される）
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/03/02 Ver 9.3.2 新規作成 by 大庭
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<script language="JavaScript">
function csOpenTenpoSubWinS_multi(apstrTenpo,apstrKigyo,apstrBaseDate,apstrFunc,apstrTenpoFlg,apstrMultiFlg,apstrNoselectValue){
	var url
	var option

	url = '../../subwin/tenpo_heiten/tenpo_serch.asp?selTenpo=' + apstrTenpo + '&apstrKigyo=' + apstrKigyo + '&apstrBaseDate=' + apstrBaseDate + '&apstrFunc=' + apstrFunc + '&apstrTenpoFlg=' + apstrTenpoFlg + '&apstrMultiFlg=' + apstrMultiFlg + '&apstrNoselectValue=' + apstrNoselectValue ;

	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}
</script>
<%
end sub 
%>

<% sub csOpenTenpoSubWinSFC_multi()
'************************************************************************
'*  関数名　　: function csOpenTenpoSubWinSFC_multi()
'*  版数　　　: 001
'*  機能概要　: 店舗検索SUB WINDOW を OPEN する。※閉店店舗考慮版
'*  引数　　　: apstrTenpo 店舗名称格納リストボックスコントロール名(フォーム名付) form.selTenpo
'*      　　　: apstrKigyo ログイン企業CD
'*      　　　: apstrBaseDate 基点日:対象日付
'*      　　　: apstrFcKigyo [FCジー版]選択FCザー企業CD、[FCザー版]選択FCジー企業CD
'*      　　　: apstrFlg 1:FCジー版 2:FCザー版
'*      　　　: apstrTenpoKbn 9:店舗区分指定なしでの検索 9以外:店舗区分(店舗区分指定あり時)
'*      　　　: apstrMultiFlg 0:通常ﾀｲﾌﾟｾﾚｸﾄﾎﾞｯｸｽ　1:ﾏﾙﾁﾀｲﾌﾟｾﾚｸﾄﾎﾞｯｸｽ
'*      　　　: apstrNoselectValue 「選択なし」のVALUE値（apstrMultiFlg=1の場合のみ有効 選択なしの選択が解除される）
'*      　　　: apstrFunc 処理終了時呼出関数(※省略時 undefined を渡す)
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/03/02 Ver 9.3.2 新規作成 by 大庭
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<script language="JavaScript">
function csOpenTenpoSubWinSFC_multi(apstrTenpo,apstrKigyo,apstrBaseDate,apstrFcKigyo,apstrFlg,apstrTenpoKbn,apstrFunc,apstrMultiFlg,apstrNoselectValue){
	var url
	var option
	
	url = '../../subwin/tenpo_heitenFC/tenpo_serch.asp?selTenpo=' + apstrTenpo + '&apstrKigyo=' + apstrKigyo+ '&apstrBaseDate=' + apstrBaseDate;
	url = url + '&apstrFcKigyo=' + apstrFcKigyo + '&apstrFlg=' + apstrFlg + '&apstrTenpoKbn=' + apstrTenpoKbn + '&apstrFunc=' + apstrFunc + '&apstrMultiFlg=' + apstrMultiFlg + '&apstrNoselectValue=' + apstrNoselectValue ;
	
	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}
</script>
<%
end sub 
%>

<% sub csOpenTenpoSubWinS_multiChk()
'************************************************************************
'*  関数名　　: sub csOpenTenpoSubWinS_multiChk()
'*  版数　　　: 003
'*  機能概要　: 店舗検索SUB WINDOW を OPEN する。
'*  引数　　　: ByVal apstrTenpo 店舗名称格納リストボックスコントロール名(フォーム名付) form.selTenpo
'*      　　　: apstrKigyo ログイン企業CD
'*      　　　: apstrBaseDate 基点日:対象日付
'*      　　　: apstrTenpoFlg 対象ﾃﾞｰﾀﾌﾗｸﾞ 
'*      　　　: apstrFcKbn FC区分 0 or Null or 省略:通常企業 1:FCｼﾞｰ 2:FCｻﾞｰ 3:ｽｰﾊﾟｰﾊﾞｲｻﾞｰ
'*      　　　: apstrFcKigyo 選択企業コード　[FCジー版]選択FCザー企業CD、[FCザー版]選択FCジー企業CD(※省略時''を渡す)
'*      　　　: apstrFunc 処理終了時呼出関数(※省略時 undefined を渡す)
'*      　　　: apstrDataFmt データフォーマット　4：店舗コードのみ、12：企業コード＆店舗コード（省略時 4）
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/06/04 Ver 001 版数を001とする  by 田中
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<script language="JavaScript">
function csOpenTenpoSubWinS_multiChk(apstrTenpo,apstrKigyo,apstrBaseDate,apstrTenpoFlg,apstrFcKbn,apstrFcKigyo,apstrFunc,apstrDataFmt){
	var url
	var option

	if (apstrFcKbn == 2 && apstrFcKigyo == 0 && apstrFcKigyo != ''){
		apstrFcKigyo=apstrKigyo;
	}
	url = '../../subwin/tenpo_multichk/tenpo_serch.asp?selTenpo=' + apstrTenpo + '&apstrKigyo=' + apstrKigyo + '&apstrBaseDate=' + apstrBaseDate;
	url = url + '&apstrTenpoFlg=' + apstrTenpoFlg + '&apstrFcKbn=' + apstrFcKbn + '&apstrFcKigyo=' + apstrFcKigyo + '&apstrFunc=' + apstrFunc + '&apstrDataFmt=' + apstrDataFmt;
	option = 'width=520,height=670,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}
</script>
<%
end sub 
%>

<% sub csOpenSiireSubWin()
'************************************************************************
'*  関数名　　: sub csOpenSiireSubWin()
'*  版数　　　: 002
'*  機能概要　: 仕入先検索SUB WINDOW を OPEN する。
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 山口
'*  更新履歴　: 2001/01/23 Ver 002 VBScriptより引数を削除。Javascriptにて引数を使用する By Yama。
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<script language="JavaScript">
function csOpenSiireSubWin(apstrSiire,apstrTenpoCd){
	var url
	var option
	
	url = '../../subwin/siire/siire_serch.asp?selSiire=' + apstrSiire + '&cgintTenpoCd=' + apstrTenpoCd;

	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}
</script>
<%
end sub
%>

<% sub csOpenSiireSubWin_multiChk()
'************************************************************************
'*  関数名　　: Sub csOpenSiireSubWin_multiChk()
'*  機能概要　: 仕入先検索SUB WINDOW (マルチチェックボックス) を OPEN する。
'*  引数　　　: 
'*  備考　　　: 
'*  更新履歴　: Rev 13.1.18 新規作成 by 神田
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<script language="JavaScript">
function csOpenSiireSubWin_multiChk(apstrSiire,apstrTenpoCd){
	var url
	var option

	url = '../../subwin/siire_multichk/siire_serch.asp?selSiire=' + apstrSiire + '&cgintTenpoCd=' + apstrTenpoCd;

	option = 'width=520,height=670'
	option = option + ',toolbar=no,menubar=no,scrollbar=no'
	option = option + ',status=no,location=no,resizable=yes'
	option = option + ',top=0'

	subWin = window.open(url,'subWindow',option)
}
</script>
<%
end sub
%>

<% sub csOpenSiireSubWinFC()
'************************************************************************
'*  関数名　　: sub csOpenSiireSubWinFC()
'*  版数　　　: 001
'*  機能概要　: 仕入先検索SUB WINDOW を OPEN する。(FCザー対応)
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/01/17 Ver 7.1.17 版数を001とする  by 香山
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<script language="JavaScript">
function csOpenSiireSubWinFC(apstrSiire,apstrTenpoCd,apstrKigyoCd){
	var url
	var option
	
	url = '../../subwin/shiire_search/siire_serch.asp?hidKigyoCd=' + apstrKigyoCd + '&hidTenpoCd=' + apstrTenpoCd + '&ctlShiiresaki=' + apstrSiire ;

	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}
</script>
<%
end sub 
%>

<% sub csOpenSiireZaikoSubWin()
'************************************************************************
'*  関数名　　: sub csOpenSiireZaikoSubWin()
'*  版数　　　: 001
'*  機能概要　: 仕入先検索SUB WINDOW を OPEN する。(卸在庫管理使用企業を表示)
'*  引数　　　: selShiire  : 仕入先名称格納ﾘｽﾄﾎﾞｯｸｽｺﾝﾄﾛｰﾙ名(ﾌｫｰﾑ名付) form.selShiire
'*  　　　　　: apstrKigyo : ﾛｸﾞｲﾝ企業CD
'*  　　　　　: apstrTenpo : 店舗CD[ '' Or null Or NOSELECT の時は本部で検索 ]
'*  　　　　　: apstrFunc 処理終了時呼出関数
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/06/15 Ver 11.6.15 版数を001とする by 神田
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<script language="JavaScript">
function csOpenSiireZaikoSubWin(selShiire,apstrKigyo,apstrTenpo,apstrFunc){
	var url
	var option
	
	url = '../../subwin/shiire_zaiko/shiire_zaiko.asp?selShiire=' + selShiire ;
	url = url + '&apstrKigyo=' + apstrKigyo ;
	url = url + '&apstrTenpo=' + apstrTenpo ;
	url = url + '&apstrFunc=' + apstrFunc ;

	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}
</script>
<%
end sub 
%>

<% sub csOpenSyokuzaiSubWin()
'************************************************************************
'*  関数名　　: sub csOpenSyokuzaiSubWin()
'*  版数　　　: 001
'*  機能概要　: 企業食材検索SUB WINDOW を OPEN する。
'*  JAVA引数　: apintShiireCd	IN 仕入先CD
'*  　　　　　: apstrNohinbi_Y	IN 納品日（年）
'*  　　　　　: apstrNohinbi_M	IN 納品日（月）
'*  　　　　　: apstrNohinbi_D	IN 納品日（日）
'*  　　　　　: apstrProc		IN 関数名(省略可) parent.opner.ProcAAA()など
'*  　　　　　: apintFlg		IN ﾌﾗｸﾞ		0:発注入力	1：振替入力
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001	版数を001とする  by 山口
'*  更新履歴　: 2001/01/23 Ver 002	VBScriptより引数を削除。Javascriptにて引数を使用する By Yama。
'*  更新履歴　: 2001/03/28 Ver 003	本部発注入力での使用対応のため引数の変更			 by Otani
'*  更新履歴　: 2001/04/11 Ver 003	本部振替入力での使用対応のため引数(apintFlg)の追加	 by Otani
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<script language="JavaScript">
<!--
function csOpenSyokuzaiSubWin(apintSiireCd,apstrNohinbi_Y,apstrNohinbi_M,apstrNohinbi_D,apstrProc,apintFlg){
	var url	
	var option
	
	url = '../../subwin/syokuzai/syokuzai_serch.asp?cgintSiireCd='
	+ apintSiireCd + '&cgstrNohinbiY=' + apstrNohinbi_Y + '&cgstrNohinbiM='
	+ apstrNohinbi_M + '&cgstrNohinbiD=' + apstrNohinbi_D + '&cgstrProc=' + apstrProc + '&cgintFlg=' + apintFlg;

	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}
//-->
</script>
<%
end sub 
%>

<% sub csOpenKigyoSyokuzaiSubWin()
'************************************************************************
'*  関数名　　: sub csOpenKigyoSyokuzaiSubWin()
'*  版数　　　: 001
'*  機能概要　: 企業食材検索SUB WINDOW を OPEN する。
'*  JAVA引数　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/01/23 Ver 001	版数を001とする  by 井上
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<script language="JavaScript">
<!--
function csOpenKigyoSyokuzaiSubWin(apstrProc){
	var url	
	var option
	
	url = '../../subwin/kigyo_syokuzai/syokuzai_serch.asp?cgstrProc='
	+ apstrProc;
	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}
//-->
</script>
<%
end sub 
%>
<% sub csOpenKigyoSyokuzaiOrderbookSubWin()
'************************************************************************
'*  関数名　　: sub csOpenKigyoSyokuzaiOrderbookSubWin()
'*  版数　　　: 001
'*  機能概要　: 企業食材検索SUB WINDOW(オーダブック(食材指定):GMFA20用) を OPEN する。
'*  JAVA引数　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2013/05/14 Ver 001	版数を001とする  by 佐藤
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<script language="JavaScript">
<!--
function csOpenKigyoSyokuzaiOrderbookSubWin(apstrProc){
	var url	
	var option
	
	url = '../../subwin/kigyo_syokuzai_orderbook/syokuzai_serch.asp?cgstrProc='
	+ apstrProc;
	option = 'width=520,height=615,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}
//-->
</script>
<%
end sub 
%>
<%
Sub csOpenGyoSyokuSubWin()
'************************************************************************
'*  関数名　　: sub csOpenGyoSyokuSubWin()
'*  版数　　　: 001
'*  機能概要　: 業者食材検索SUB WINDOW を OPEN する。
'*  引数　　　: 無し
'*  JAVA引数　: apintSiireCd	IN 仕入先CD
'*  　　　　　: apbolNew		IN 新・旧フラグ TRUE=新 FALSE=旧
'*  　　　　　: apstrProc		IN 関数名(省略可) parent.opner.ProcAAA()など
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/08 Ver 001 版数を001とする  by 山口
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<script language=JavaScript>
<!--
function csOpenGyoSyokuSubWin(apintSiireCd,apbolNew,apstrProc){
	var url
	var option
	
	url = '../../subwin/gyosya_syokuzai/syokuzai_serch.asp?cgintSiireCd=' 
	+ apintSiireCd + '&cgbolNew=' + apbolNew + '&cgstrProc=' + apstrProc;
	
	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'
			
	subWin = window.open(url,'subWindow',option)
}
//-->
</script>
<%
End Sub
%>

<%
Sub csOpenGyoSyokuSubWin3()
'************************************************************************
'*  関数名　　: sub csOpenGyoSyokuSubWin3()
'*  版数　　　: 001
'*  機能概要　: 業者食材検索SUB WINDOW を OPEN する。(仕入先ログイン時)
'*  引数　　　: 無し
'*  JAVA引数　: apintSiireCd	IN 仕入先CD
'*  　　　　　: apstrProc		IN 関数名(省略可) parent.opner.ProcAAA()など
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/25 Rev9.11.25 新規作成 　by 池松
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<script language="JavaScript">
<!--
function csOpenGyoSyokuSubWin3(apintSiireCd,apstrProc){
	var url	
	var option

	url = '../../subwin/gyosya_syokuzai3/syokuzai_serch.asp?cgintSiireCd=' + apintSiireCd
	+ '&cgstrProc='	+ apstrProc;
	option = 'width=520,height=645,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}
//-->
</script>
<%
end sub 
%>

<% sub csOpenMakerSubWin()
'************************************************************************
'*  関数名      : sub csOpenMakerSubWin()
'*  版数        : 001
'*  機能概要    : メーカー検索SUB WINDOW を OPEN する。
'*  引数        : hidGyosyaCd 引継ぎ業者CD
'*              : ByVal apstrTenpo 企業名称格納テキストボックスコントロール名(フォーム名付) form名.txtMakerNm
'*  戻り値      : 無し
'*  備考        : fdb用
'*  更新履歴    : 2008/12/02 Ver 8.12.15 新規作成 by kita
'*              : 2009/04/21 Ver 9.4.21  ﾒｰｶｰ機能追加による引継ぎ業者CD引数の追加 by tamura
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<script language="JavaScript">
function csOpenMakerSubWin(hidGyosyaCd,txtMakerNm){
	var url	
	var option
	url = '../../subwin/maker/maker_search.asp?hidGyosyaCd=' + hidGyosyaCd + '&txtMakerNm=' + txtMakerNm;

	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}

</script>
<%
end sub 
%>

<% sub csDatecompare(xFromYear,xFromMonth,xFromDay,xToYear,xToMonth,xToDay)
'*************************************************************************************
'*  関数名　　: sub csDatecompare()
'*  版数　　　: 001
'*  機能概要　: 日付比較
'*  引数　　　: xFromYear 年(From), xFromMonth 月(From), xFromDay 日(From)
'*      　　　: xToYear 年(To), xToMonth 月(To), xToDay 日(To)
'*  戻り値　　: False 失敗
'*  備考　　　: 
'*  更新履歴　: 2001/01/19 Ver 001 版数を001とする  by 志藤
'*************************************************************************************
%>
	var FromYear=<% = xFromYear %>.value;
	var FromMonth=<% = xFromMonth %>.value;
	var FromDay=<% = xFromDay %>.value;
	var FromDate;
	var ToYear=<% = xToYear %>.value;
	var ToMonth=<% = xToMonth %>.value;
	var ToDay=<% = xToDay %>.value;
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
<% end sub %>

<% sub csChkChgVal(ByVal apstrChkConNm)
'************************************************************************
'*  関数名　　: sub csChkChgVal()
'*  版数　　　: 001
'*  機能概要　: チェックボックス「全選択」「選択解除」を制御する。
'*  引数　　　: ByVal apstrChkConNm			対象チェックボックスコントロール名(フォーム名付)
'*  　　　　　:								別のフレームを制御する時はフレーム名を付加する
'*  戻り値　　: 無し
'*  備考　　　: チェックボックスの名称は全て同一とする。 
'*  更新履歴　: 2001/01/25 Ver 001 版数を001とする  by 山口
'*            : チェックボックスが一つのときの処理追加 by 山本
'*            : 2014/04/10 チェックボックスが一つのとき非活性の判定追加 by 内田
'************************************************************************
%>
<script language="JavaScript">
function csChkChgVal(apbolChkFlg) {
	var apintIdx;
	
	if(<%= apstrChkConNm %>.length == null){
	    if (!<%= apstrChkConNm %>.disabled) {
		    <%= apstrChkConNm %>.checked = apbolChkFlg;
		}
	}else{
		for (apintIdx = 0; apintIdx < <%= apstrChkConNm %>.length; apintIdx++) {
			if (!<%= apstrChkConNm %>[apintIdx].disabled) {
				<%= apstrChkConNm %>[apintIdx].checked = apbolChkFlg;
			}
		 }
	}
}
</script>
<%
end sub 
%>

<% sub csMinusChk(txtBox)
'************************************************************************
'*  関数名　　: sub csMinusChk(txtBox)
'*  版数　　　: 001
'*  機能概要　: 数値のマイナスチェック
'*  引数　　　: txtBox テキストボックス名
'*  戻り値　　: False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/01/30 Ver 001 版数を001とする  by 大谷
'************************************************************************
%>
	if (<%=txtBox%>.value.charAt(0)=="-") {
		alert("正しい数値を入力してください");

		<%'ロックされていない場合のみセットフォーカス%>
		if(<%=txtBox%>.disabled == false){
			<%=txtBox%>.focus();
		}
		return false;
	}

<%
end sub 
%>


<% sub csRoundNumber()
'************************************************************************
'*  関数名　　: function cfRoundNumber(apcurNumber,apintPtn)
'*  版数　　　: 001
'*  機能概要　: 数値を丸める
'*  引数　　　: apcurNumber(in) 変換対象数値
'*  　　　　　: apintPtn(in)	変換パターン　0:切捨て	1:四捨五入	2:切上げ
'*  　　　　　: apintKeta(in) 変換桁数	 1:1の桁　	2:10の桁		3:100の桁		
'*  戻り値　　: 変換後文字列
'*  備考　　　:
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2001/11/16 Ver 001 正常に丸められないのを修正  by 山村
'*  更新履歴　: 2011/07/28 Ver 001 正常に丸められないのを修正  by 神田
'************************************************************************
%>
<script language="JavaScript">
<!--
function csRoundNumber(apcurNumber,apintPtn,apintKeta){

	var aplngRate	//桁数
	var apResult	//変換後数値

	//桁判定
	switch (Number(apintKeta)) {
		case 2 :
			aplngRate=10;
			break;
		case 3 :
			aplngRate=100;
			break;
		default :
			aplngRate=1;
			}
//	apcurNumber=Math.round(Number(apcurNumber*1000));
<%'	apcurNumber=Math.floor(Number(apcurNumber*10));%>
//	apcurNumber=Number(apcurNumber/1000)/Number(aplngRate);

	//JavaScriptにおける、丸め誤差の掛け算の補正(とりあえず10000000で掛けてroundして10000000で割る)
	apcurNumber = Math.round(Number(apcurNumber*10000000));
	apcurNumber=Number(apcurNumber/10000000)/Number(aplngRate);

	//数値丸め	
	switch (Number(apintPtn)) {
		case 1 :	//四捨五入
			apcurNumber=Math.round(Number(apcurNumber));
			break;
		case 2 :	//切上げ
			apcurNumber=Math.ceil(Number(apcurNumber));
			break;
		default :	//切捨て
			apcurNumber=Math.floor(Number(apcurNumber));
			}

	//数値設定
	apResult=Number(apcurNumber)*Number(aplngRate);
	return(apResult)
}
//-->
</script>
<% end sub %>

<% function cfChgNumToStr()%>
<script language="JavaScript">
<!--
function cfChgNumToStr(apcurNumber,apintPtn){
<%
'************************************************************************
'*  関数名　　: function cfChgNumToStr(apcurNumber,apintPtn)
'*  版数　　　: 001
'*  機能概要　: 数値をカンマ編集する。
'*  引数　　　: apcurNumber(in) 変換対象数値
'*  　　　　　: apintPtn(in)	変換パターン(省略可能)　1:-9,999.99
'*  　　　　　:	　　　　　　　　　　　　　　　			2:9,999.99-
'*  　　　　　:	　　　　　　　　　　　　　　　			3:\-9,999.99
'*  　　　　　:	　　　　　　　　　　　　　　　			4:\9,999.99- 
'*  戻り値　　: 変換後文字列
'*  備考　　　:
'*  更新履歴　: 2001/02/05 Ver 001 版数を001とする  by 山口
'*			　: Rev 12.11.7 新iOS対応（iOS 4 以外ｶﾝﾏ編集しない） by 高木
'************************************************************************
%>
	var v_result = "";
	var v_offset = 0;	
	var v_point;

	//ﾕｰｻﾞｰｴｰｼﾞｪﾝﾄの判断
	var xUserAgent = navigator.userAgent;
	if (xUserAgent.indexOf("iPhone") >= 0 || xUserAgent.indexOf("iPad") >= 0) {
		//iOSの場合
		if (xUserAgent.indexOf("OS 4") < 0){
			//iOS 4 以外の場合
			xCommaFlg = false;
		}
	}
	
	if (apcurNumber < 0){v_offset = 1;}		
	apcurNumber = String(apcurNumber);
	v_point = apcurNumber.indexOf(".", 0);

	
	if (v_point >=0){
		v_result = apcurNumber.substring(v_point, apcurNumber.length);
		v_point = v_point - 1;
	} else {
		v_point = apcurNumber.length - 1;
	}
	
	/* カンマ編集を行う */
	for (var i=v_point; i>=v_offset;){
		for (var j=0; j<3; j++){
			v_result = apcurNumber.charAt(i--) + v_result;
			if (i < v_offset){break;}
		}
		if (j == 3){v_result = "," + v_result;}
	}

	/* 変換パターンが2,3,4以外はパターン1扱いとする */

	if (apintPtn == 2){				// 123,456-
		if (v_offset == 1){v_result = v_result + "-";}
		return(v_result);
	}
	if (apintPtn == 3){				// \-123,456
		if (v_offset == 1){v_result = "-" + v_result;}
		v_result = "\\" + v_result;
		return(v_result);
	}
	if (apintPtn == 4){				// \123,456-
		if (v_offset == 1){v_result = v_result + "-";}
		v_result = "\\" + v_result;
		return(v_result);
	}

	if (v_offset == 1){v_result = "-" + v_result;}
	return(v_result);

}
//-->
</script>
<% end function %>

<%Function cfTextChgNumToStr()
	Call cfChgNumToStr	'カンマ変換関数%>
<script language="JavaScript">
<!--
function cfTextChgNumToStr(apcurNumber,apintPtn){
<%
'************************************************************************
'*  関数名　　: function cfTextChgNumToStr(apcurNumber,apintPtn)
'*  機能概要　: 数値をカンマ編集する。
'*  引数　　　: apcurNumber(in) 変換対象数値
'*  　　　　　: apintPtn(in)	変換パターン(省略可能)　1:-9,999.99
'*  　　　　　:	　　　　　　　　　　　　　　　			2:9,999.99-
'*  　　　　　:	　　　　　　　　　　　　　　　			3:\-9,999.99
'*  　　　　　:	　　　　　　　　　　　　　　　			4:\9,999.99- 
'*  戻り値　　: 変換後文字列
'*  備考　　　: iOS 4 以外の場合はカンマ編集しない
'*  更新履歴　: Rev 11.12.7 新規作成 by 神田
'*  更新履歴　: Rev 13.9.26 iOSの判断が無かったので追加 by 田坂
'************************************************************************
%>
var xCommaFlg;	//ｶﾝﾏ編集使用ﾌﾗｸﾞ
	xCommaFlg = true;

	//ﾕｰｻﾞｰｴｰｼﾞｪﾝﾄの判断
	var xUserAgent = navigator.userAgent;
	if (xUserAgent.indexOf("iPhone") >= 0 || xUserAgent.indexOf("iPad") >= 0) {
		//iOSの場合
		if (xUserAgent.indexOf("OS 4") < 0){
			//iOS 4 以外の場合
			xCommaFlg = false;
		}
	}

	//ｶﾝﾏ編集
	if (xCommaFlg == true){
		//有り
		return cfChgNumToStr(apcurNumber,apintPtn);
	}else{
		//無し
		return apcurNumber;
	}
}
//-->
</script>
<%End Function%>

<% function cfChgStrToNum() %>
<script language="JavaScript">
<!--
function cfChgStrToNum(apstrNumber){
<%
'************************************************************************
'*  関数名　　: function cfChgStrToNum()
'*  版数　　　: 001
'*  機能概要　: カンマ編集の数値からカンマを外す
'*  引数　　　: apstrNumber(in) 変換対象数値
'*  戻り値　　: 変換後数値,変換不可能文字列が引き渡された時はnullを返す
'*  備考　　　:
'*  更新履歴　: 2001/02/05 Ver 001 版数を001とする  by 山口
'************************************************************************
%>
	var apstrResult = "";					//変換後数値
	var apintOffset = apstrNumber.length;	
	var apintPoint;
	var apintIdx1
	var apintIdx2
		
	apstrNumber = String(apstrNumber);
/* \マークを外す */
	if (apstrNumber.charAt(0) == "\\"){apstrNumber = apstrNumber.substring(1, apstrNumber.length);}	
/* マイナスが後ろにある場合-を除いた文字数 */
	if (apstrNumber.charAt(apstrNumber.length - 1) == "-"){apintOffset = apstrNumber.length - 1;}

/* 整数部の桁数取得(カンマ含む),小数点が無い時は-1を返す */
	apintPoint = apstrNumber.lastIndexOf(".", apintOffset);

	if (apintPoint > 0){
		apstrResult = "." + apstrNumber.substring(apintPoint + 1, apintOffset);
		apintPoint = apintPoint - 1;
	} else {
		apintPoint = apintOffset - 1;
	}

/* 整数部よりカンマを外す */
	for (var apintIdx1=apintPoint; apintIdx1>=0;){
		for (var apintIdx2=0; apintIdx2<3; apintIdx2++){
			apstrResult = apstrNumber.charAt(apintIdx1--) + apstrResult;
			if (apintIdx1 < 0){break;}
		}
		if ((apintIdx2 == 3) && (apstrNumber.charAt(apintIdx1) == ",")){apintIdx1 = apintIdx1 - 1;}
	}

/* マイナス対応 */
	if (apintOffset == apstrNumber.length - 1){
		if (apstrResult.charAt(0) != "-"){
			apstrResult = "-" + apstrResult;
		}
	}

	if(isNaN(apstrResult)){
		return null;
	}else{
		/*
		if(isNaN(parseFloat(apstrResult))){
			return null;
		}else{
			return(parseFloat(apstrResult));
		}
		*/
		return(parseFloat(apstrResult));
	}
}
//-->
</script>
<% end function %>

<% 
function cfFormatNumber()
	call cfChgNumToStr	'カンマ変換関数
	call cfChgStrToNum	'数値変換関数
	call cfFmtPoint		'小数部フォーマット関数
%>
<script language="JavaScript">
<!--
var agintReturn;
function cfFormatNumber(aptxtName,apintSeisu,apintPoint,apintFmtPtn,apblnFlg){
<%
'************************************************************************
'*  関数名　　: function cfFormatNumber()
'*  版数　　　: 002
'*  機能概要　: 指定コントロールの数値チェックを行いかつ指定フォーマットに
'*  　　　　　: 変換する。
'*  引数　　　: aptxtName(in)	処理対象コントロール名
'*  　　　　　: apintSeisu(in)	入力可能整数部桁数
'*  　　　　　: apintPoint(in)	小数部桁数(省略可能)		
'*  　　　　　: apintPtn(in)	変換パターン(省略可能)　	1:-9,999.99
'*  　　　　　:	　　　　　　　　　　　　　　　				2:9,999.99-
'*  　　　　　:	　　　　　　　　　　　　　　　				3:\-9,999.99
'*  　　　　　:	　　　　　　　　　　　　　　　				4:\9,999.99-
'*			 : apblnFlg(in)		ﾒｯｾｰｼﾞ表示ﾌﾗｸﾞ(省略可) 
'*  戻り値　　: 変換後文字列,変換不可能文字列が引き渡された時はFalseを返す
'*  備考　　　:
'*  更新履歴　: 2001/02/05 Ver 001 版数を001とする  by 山口
'*  　　　　　: 2001/02/08 Ver 002 桁数チェック機能を追加  by 山口
'*			 : 2001/04/12 Ver 003 ﾒｯｾｰｼﾞ表示の判定追加,グローバル変数の追加
'************************************************************************
%>
	
	var apstrNumber = cfChgStrToNum(aptxtName.value);	//カンマ編集値を数値タイプに変換
	var apintLength;	//入力可能桁数(整数部 + . + 小数部の長さ)

	if(apstrNumber == null){
		<%'ﾒｯｾｰｼﾞ表示判定追加 by 山村%>
		if (apblnFlg="" || apblnFlg==true){
			alert("正しい数値を入力してください");
			aptxtName.focus();}
		agintReturn=1;		<%'追加 by 山村%>
		return false;
	}

	if(apintPoint == 0 || isNaN(apintPoint)){
		apintLength = apintSeisu;											//小数部が無い時は整数部のみが入力可能桁数となる
	}else{
		apintLength = parseInt(apintSeisu) + 1 + parseInt(apintPoint);		//小数部指定がある場合は整数部 + 小数点 + 小数部の長さが入力可能桁数となる
		apstrNumber = cfFmtPoint(String(apstrNumber),apintPoint);			//小数部フォーマット処理
	}
	
	if(String(apstrNumber).length > apintLength){
		<%'ﾒｯｾｰｼﾞ表示判定追加 by 山村%>
		if (apblnFlg="" || apblnFlg==true){
			alert("入力可能桁数を超えています");
			aptxtName.focus();}
		agintReturn=2;		<%'追加 by 山村%>
		return false;
	}

	aptxtName.value = cfChgNumToStr(apstrNumber,apintFmtPtn)
	return true;
	
}
//-->
</script>
<% end function %>

<%Function cfTextFormatNumber()
	Call cfChgNumToStr	'カンマ変換関数
	Call cfChgStrToNum	'数値変換関数
	Call cfFmtPoint		'小数部フォーマット関数%>
<script language="JavaScript">
<!--
var agintReturn;
function cfTextFormatNumber(aptxtName,apintSeisu,apintPoint,apintFmtPtn,apblnFlg){
<%
'************************************************************************
'*  関数名　　: function cfFormatNumber()
'*  版数　　　: 002
'*  機能概要　: 指定コントロールの数値チェックを行いかつ指定フォーマットに
'*  　　　　　: 変換する。
'*  引数　　　: aptxtName(in)	処理対象コントロール名
'*  　　　　　: apintSeisu(in)	入力可能整数部桁数
'*  　　　　　: apintPoint(in)	小数部桁数(省略可能)		
'*  　　　　　: apintPtn(in)	変換パターン(省略可能)　	1:-9,999.99
'*  　　　　　:	　　　　　　　　　　　　　　　				2:9,999.99-
'*  　　　　　:	　　　　　　　　　　　　　　　				3:\-9,999.99
'*  　　　　　:	　　　　　　　　　　　　　　　				4:\9,999.99-
'*	　　　　　: apblnFlg(in)		ﾒｯｾｰｼﾞ表示ﾌﾗｸﾞ(省略可) 
'*  戻り値　　: 変換後文字列,変換不可能文字列が引き渡された時はFalseを返す
'*  備考　　　: iOS 4 以外の場合は数値ﾁｪｯｸのみ
'*  　　　　　: 数値ﾁｪｯｸ処理に関しては、cfFormatNumberの処理を複写
'*  更新履歴　: Rev 11.12.7 新規作成 by 神田
'*			　: Rev 12.11.7 新iOS対応（iOS 4 以外ｶﾝﾏ編集しない） by 高木
'************************************************************************
%>
	//●数値ﾁｪｯｸ処理●
	var apstrNumber = cfChgStrToNum(aptxtName.value);	//カンマ編集値を数値タイプに変換
	var apintLength;	//入力可能桁数(整数部 + . + 小数部の長さ)

	if(apstrNumber == null){
		<%'ﾒｯｾｰｼﾞ表示判定追加 by 山村%>
		if (apblnFlg="" || apblnFlg==true){
			alert("正しい数値を入力してください");
			aptxtName.focus();}
		agintReturn=1;		<%'追加 by 山村%>
		return false;
	}

	if(apintPoint == 0 || isNaN(apintPoint)){
		apintLength = apintSeisu;											//小数部が無い時は整数部のみが入力可能桁数となる
	}else{
		apintLength = parseInt(apintSeisu) + 1 + parseInt(apintPoint);		//小数部指定がある場合は整数部 + 小数点 + 小数部の長さが入力可能桁数となる
		apstrNumber = cfFmtPoint(String(apstrNumber),apintPoint);			//小数部フォーマット処理
	}
	
	if(String(apstrNumber).length > apintLength){
		<%'ﾒｯｾｰｼﾞ表示判定追加 by 山村%>
		if (apblnFlg="" || apblnFlg==true){
			alert("入力可能桁数を超えています");
			aptxtName.focus();}
		agintReturn=2;		<%'追加 by 山村%>
		return false;
	}

	//●戻り値判定処理●
var xCommaFlg;	//ｶﾝﾏ編集使用ﾌﾗｸﾞ
	xCommaFlg = true;

	//ﾕｰｻﾞｰｴｰｼﾞｪﾝﾄの判断
	var xUserAgent = navigator.userAgent;
	if (xUserAgent.indexOf("iPhone") >= 0 || xUserAgent.indexOf("iPad") >= 0) {
		//iOSの場合
		if (xUserAgent.indexOf("OS 4") < 0){
			//iOS 4 以外の場合
			xCommaFlg = false;
		}
	}

	//ｶﾝﾏ編集
	if (xCommaFlg == true){
		//ｶﾝﾏ編集有り
		aptxtName.value = cfChgNumToStr(apstrNumber,apintFmtPtn);
	}else{
		//ｶﾝﾏ編集無し
		aptxtName.value = apstrNumber;
	}
	return true;
}
//-->
</script>
<%End Function%>

<% function cfFmtPoint()%>
<script language="JavaScript">
<!--
function cfFmtPoint(apdblNumber,apintPoint){
<%
'************************************************************************
'*  関数名　　: function cfFmtPoint()
'*  版数　　　: 001
'*  機能概要　: 指定小数桁数に従い数値をフォーマットする。
'*  引数　　　: apdblNumber(in)	処理対象数値
'*  　　　　　: apintPoint(in)	小数桁数
'*  戻り値　　: 変換後文字列
'*  備考　　　:
'*  更新履歴　: 2001/02/05 Ver 001 版数を001とする  by 山口
'************************************************************************
%>

	if(apdblNumber == "" || apdblNumber==null || apdblNumber=="NaN"){
		return "";
	}

	var apintSeiKeta = apdblNumber.indexOf(".", 0);	//整数桁数(小数部が無い時は-1を返す)
	var apintSeisu;					//整数部
	var apstrNumber = "";			//処理結果格納変数
	var apintIdx;					//繰返し処理用添え字

	//小数部有り
	if (apintSeiKeta >=0){

		//小数部の格納
		apstrNumber = apdblNumber.substring(apintSeiKeta, apdblNumber.length);

	} else {

		//小数部が無い時引数の文字列長を整数桁数とする
		apintSeiKeta = apdblNumber.length;

		
		if(apintPoint != 0){
			apstrNumber = ".";		//小数桁指定があるときは小数点を付加する
		}else{
			apintPoint = -1;
		}
	}

	//整数部の取得(引数数値の1文字目から整数桁分取得)
	apintSeisu = apdblNumber.substring(0, apintSeiKeta);

	//小数部の編集(指定小数桁数を超えてるものは切り捨てる)
	apstrNumber = apstrNumber.substring(0, apintPoint + 1);
	
	
	//小数部の桁数を指定桁数にする
	for(apintIdx=apstrNumber.length ;apintIdx < apintPoint + 1;apintIdx++){
		apstrNumber = apstrNumber + "0";
	}
		
	return apintSeisu + apstrNumber;
}
//-->
</script>
<%
end function
%>


<% sub csSetCookie()
'************************************************************************
'*  関数名　　: sub csSetCookie()
'*  版数　　　: 001
'*  機能概要　: クッキーを作成する
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　: csMakeReportより分離
'*  更新履歴　: 2001/02/11 Ver 001 版数を001とする  by 山口
'************************************************************************
%>
<script language="JavaScript">
function csSetCookie(key,val){
         tmp = key+"="+escape(val)+ ";";
         tmp+= "expires=Fri, 31-Dec-2030 23:59:59;" ;
         document.cookie=tmp;
}
</script>
<%
end sub 
%>
<% sub csGetCookie()
'************************************************************************
'*  関数名　　: sub csGetCookie()
'*  版数　　　: 001
'*  機能概要　: クッキーを取得する
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　: csMakeReportより分離
'*  更新履歴　: 2001/02/11 Ver 001 版数を001とする  by 山口
'************************************************************************
%>
<script language="JavaScript">
function csGetCookie(key){
         tmp=document.cookie+";";
         tmp1=tmp.indexOf(key,0);
         if(tmp1 != -1){
            tmp = tmp.substring(tmp1,tmp.length);
            start=tmp.indexOf("=",0) + 1;
            end  =tmp.indexOf(";",start);
            return(unescape(tmp.substring(start,end)));
          }
          return("");
}
</script>
<%
end sub 
%>

<% sub csMakeConfig()
'************************************************************************
'*  関数名　　: sub csMakeConfig()
'*  版数　　　: 001
'*  機能概要　: 帳票設定画面を表示するスクリプトを作成する
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　: csMakeReportより分離
'*  更新履歴　: 2001/02/11 Ver 001 版数を001とする  by 山口
'************************************************************************
%>
<script language="JavaScript">
<!--
function makeConfig(){
	var makeHtml

	makeHtml = "<form name=frmRpt>"
	makeHtml = makeHtml +"<table width=70% border=0 >"
	makeHtml = makeHtml +" <tr>"
	makeHtml = makeHtml +"  <td width=100%  rowspan=3>" 
	makeHtml = makeHtml +"	 <table width=100% border=1>"
	makeHtml = makeHtml +"    <tr>" 
	makeHtml = makeHtml +"     <td nowrap>ページ番号</td>"
	makeHtml = makeHtml +"     <td>" 
	makeHtml = makeHtml +"      <table width=100% border=0>"
	makeHtml = makeHtml +"       <tr>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoPage onclick='frmRpt.hidPage.value=0'>無し</td>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoPage onclick='frmRpt.hidPage.value=1'>n</td>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoPage onclick='frmRpt.hidPage.value=2'>n/m</td>"
	makeHtml = makeHtml +"        <td width=20% nowrap>　</td>"
	makeHtml = makeHtml +"        <td width=20% nowrap>　</td>"
	makeHtml = makeHtml +"       </tr>"
	makeHtml = makeHtml +"      </table>"
	makeHtml = makeHtml +"     </td>"
	makeHtml = makeHtml +"    </tr>"
	makeHtml = makeHtml +"    <tr>"
	makeHtml = makeHtml +"     <td nowrap>出力日付</td>"
	makeHtml = makeHtml +"     <td>"
	makeHtml = makeHtml +"      <table width=100% border=0>"
	makeHtml = makeHtml +"       <tr>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoDate onclick='frmRpt.hidDate.value=0'>無し</td>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoDate onclick='frmRpt.hidDate.value=1'>yyyy/mm/dd</td>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoDate onclick='frmRpt.hidDate.value=2'>yy/mm/dd</td>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoDate onclick='frmRpt.hidDate.value=3'>yyyy年mm月dd日</td>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoDate onclick='frmRpt.hidDate.value=4'>yy年mm月dd日</td>"
	makeHtml = makeHtml +"       </tr>"
	makeHtml = makeHtml +"      </table>"
	makeHtml = makeHtml +"     </td>"
	makeHtml = makeHtml +"    </tr>"
	makeHtml = makeHtml +"    <tr>" 
	makeHtml = makeHtml +"     <td nowrap>出力時間</td>"
	makeHtml = makeHtml +"     <td nowrap>"
	makeHtml = makeHtml +"      <table width=100% border=0>"
	makeHtml = makeHtml +"       <tr>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoTime onclick='frmRpt.hidTime.value=0'>無し</td>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoTime onclick='frmRpt.hidTime.value=1'>hh24:mm</td>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoTime onclick='frmRpt.hidTime.value=2'>AM/PM hh:mm</td>"
	makeHtml = makeHtml +"        <td width=20% nowrap>　</td>"
	makeHtml = makeHtml +"        <td width=20% nowrap>　</td>"
	makeHtml = makeHtml +"       </tr>"
	makeHtml = makeHtml +"      </table>"
	makeHtml = makeHtml +"     </td>"
	makeHtml = makeHtml +"    </tr>"
	makeHtml = makeHtml +"   </table>"
	makeHtml = makeHtml +"  </td>"
	makeHtml = makeHtml +"    <td width=1% nowrap><a href='javascript:setConfig();clrConfig();Page_Initialize();'>確　認</td>"
	makeHtml = makeHtml +" </tr>"
	makeHtml = makeHtml +"  <tr>" 
	makeHtml = makeHtml +"    <td width=1% nowrap><a href='javascript:initSyori()'>クリア</td>"
	makeHtml = makeHtml +"  </tr>"
	makeHtml = makeHtml +"  <tr> "
	makeHtml = makeHtml +"    <td width=1% nowrap><a href='javascript:clrConfig()'>閉じる</td>"
	makeHtml = makeHtml +"  </tr>"
	makeHtml = makeHtml +"</table>"
	makeHtml = makeHtml +"<INPUT type=hidden name=hidPage  value=''>"	
	makeHtml = makeHtml +"<INPUT type=hidden name=hidDate  value=''>"	
	makeHtml = makeHtml +"<INPUT type=hidden name=hidTime  value=''>"
	makeHtml = makeHtml +"</FORM>"

	divconf.innerHTML = makeHtml
}

function clrConfig(){
	divconf.innerHTML = "<a href='javascript:makeConfig();initSyori();'>設　定</a>"
}

function initSyori()
{
	var hidPage = csGetCookie("hidPage");
	var hidDate = csGetCookie("hidDate");
	var hidTime = csGetCookie("hidTime");
	
	frmRpt.hidPage.value = hidPage;
	frmRpt.hidDate.value = hidDate;
	frmRpt.hidTime.value = hidTime;

	/* ページ表示パターン */
	switch (hidPage){
	case '1':
		frmRpt.rdoPage[1].checked=true;
		break;	
	case '2':
		frmRpt.rdoPage[2].checked=true;		
		break;	
	default :
		frmRpt.rdoPage[0].checked=true;		
	}
	
	/* 日付表示パターン */
	switch (hidDate){
	case '1':
		frmRpt.rdoDate[1].checked=true;
		break;	
	case '2':
		frmRpt.rdoDate[2].checked=true;		
		break;	
	case '3':
		frmRpt.rdoDate[3].checked=true;		
		break;	
	default :
		frmRpt.rdoDate[0].checked=true;		
	}

	/* 時間表示パターン */
	switch (hidTime){
	case '1':
		frmRpt.rdoTime[1].checked=true;
		break;	
	case '2':
		frmRpt.rdoTime[2].checked=true;		
		break;	
	default :
		frmRpt.rdoTime[0].checked=true;		
	}

}

function setConfig(){
	
	csSetCookie('hidPage',frmRpt.hidPage.value);
	csSetCookie('hidDate',frmRpt.hidDate.value);
	csSetCookie('hidTime',frmRpt.hidTime.value);
}
//-->
</script>
<%
end sub 
%>



<%
sub csGetZei() 
'************************************************************************
'*  関数名　　: csGetZei
'*  版数　　　: 001
'*  機能概要　: 消費税率の取得
'*  引数　　　: apstrDate:日付 (yyyy/mm/dd), apctlNm:ｺﾝﾄﾛｰﾙ名
'*  戻り値　　: 消費税率
'*  備考　　　:
'*  更新履歴　: 2001/02/19 Ver 001 版数を001とする  by 山村
'************************************************************************
	on error resume next
	
	'データベース接続
	call cfConnectDatabase

    xStr = "SELECT 新消費税開始日,新消費税率,旧消費税率 FROM M_ｺﾝﾄﾛｰﾙ WHERE ID=1"
    
 	objRS.Open xStr,objConn  

%>
<script language="JavaScript">
<!--

function csGetZei(apstrDate,apctlNm){
<% 	
 	if objRS.EOF then
		'データベース接続解除
		call cfCloseDatabase
		%> apctlNm.value=0 
<%
	else
%>
		if (apstrDate < "<%=objRS("新消費税開始日")%>"){	
			apctlNm.value=<%=objRS("旧消費税率")%>
			}
		else{
			apctlNm.value=<%=objRS("新消費税率")%>
			}	
<%
		'データベース接続解除
		call cfCloseDatabase

		if err<>0 then
			%> apctlNm.value=0 
<%
		end if
	end if
%>
}
//-->
</script>
<%
end sub
%>


<% sub csMakeConfigActiveX(apProc)
'************************************************************************
'*  関数名　　: sub csMakeConfigActiveX()
'*  版数　　　: 001
'*  機能概要　: 帳票設定画面を表示するスクリプトを作成する(ActiveX用)
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　: csMakeReportより分離
'*  更新履歴　: 2001/02/11 Ver 001 版数を001とする  by 山口
'*  更新履歴　: 2006/06/06 Ver 002 ユーザでログインした際のバグ修正  by 山村
'************************************************************************
%>
<script language="JavaScript">
<!--
function makeConfig(){
	var makeHtml

	makeHtml = "<form name=frmRpt>"
	makeHtml = makeHtml +"<table width=70% border=0 >"
	makeHtml = makeHtml +" <tr>"
	makeHtml = makeHtml +"  <td width=100%  rowspan=3>" 
	makeHtml = makeHtml +"	 <table width=100% border=1 bgcolor='#000000' bordercolor='#3333FF'>"
	makeHtml = makeHtml +"    <tr>" 
	makeHtml = makeHtml +"     <td nowrap bgcolor='#999999' bordercolor='#9999FF'><font color='#FFFFFF'>ページ番号</font></td>"
	makeHtml = makeHtml +"     <td bgcolor='#CCCCCC' bordercolor='#9999FF'>" 
	makeHtml = makeHtml +"      <table width=100% border=0 bgcolor='#CCCCCC'>"
	makeHtml = makeHtml +"       <tr>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoPage onclick='frmRpt.hidPage.value=0'><font color='#330099'>無し</font></td>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoPage onclick='frmRpt.hidPage.value=1'><font color='#330099'>n</font></td>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoPage onclick='frmRpt.hidPage.value=2'><font color='#330099'>n/m</font></td>"
	makeHtml = makeHtml +"        <td width=20% nowrap>　</td>"
	makeHtml = makeHtml +"        <td width=20% nowrap>　</td>"
	makeHtml = makeHtml +"       </tr>"
	makeHtml = makeHtml +"      </table>"
	makeHtml = makeHtml +"     </td>"
	makeHtml = makeHtml +"    </tr>"
	makeHtml = makeHtml +"    <tr>"
	makeHtml = makeHtml +"     <td nowrap bgcolor='#999999' bordercolor='#9999FF'><font color='#FFFFFF'>出力日付</font></td>"
	makeHtml = makeHtml +"     <td bgcolor='#CCCCCC' bordercolor='#9999FF'>"
	makeHtml = makeHtml +"      <table width=100% border=0 bgcolor='#CCCCCC'>"
	makeHtml = makeHtml +"       <tr>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoDate onclick='frmRpt.hidDate.value=0'><font color='#330099'>無し</font></td>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoDate onclick='frmRpt.hidDate.value=1'><font color='#330099'>yyyy/mm/dd</font></td>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoDate onclick='frmRpt.hidDate.value=2'><font color='#330099'>yy/mm/dd</font></td>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoDate onclick='frmRpt.hidDate.value=3'><font color='#330099'>yyyy年mm月dd日</font></td>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoDate onclick='frmRpt.hidDate.value=4'><font color='#330099'>yy年mm月dd日</font></td>"
	makeHtml = makeHtml +"       </tr>"
	makeHtml = makeHtml +"      </table>"
	makeHtml = makeHtml +"     </td>"
	makeHtml = makeHtml +"    </tr>"
	makeHtml = makeHtml +"    <tr>" 
	makeHtml = makeHtml +"     <td nowrap bgcolor='#999999' bordercolor='#9999FF'><font color='#FFFFFF'>出力時間</font></td>"
	makeHtml = makeHtml +"     <td nowrap bgcolor='#CCCCCC' bordercolor='#9999FF'>"
	makeHtml = makeHtml +"      <table width=100% border=0 bgcolor='#CCCCCC'>"
	makeHtml = makeHtml +"       <tr>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoTime onclick='frmRpt.hidTime.value=0'><font color='#330099'>無し</td>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoTime onclick='frmRpt.hidTime.value=1'><font color='#330099'>hh24:mm</td>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoTime onclick='frmRpt.hidTime.value=2'><font color='#330099'>AM/PM hh:mm</td>"
	makeHtml = makeHtml +"        <td width=20% nowrap>　</td>"
	makeHtml = makeHtml +"        <td width=20% nowrap>　</td>"
	makeHtml = makeHtml +"       </tr>"
	makeHtml = makeHtml +"      </table>"
	makeHtml = makeHtml +"     </td>"
	makeHtml = makeHtml +"    </tr>"
<% If cstr(Session("ComType")) = CON_ASPIT Then %>
//	makeHtml = makeHtml +"    <tr>" 
//	makeHtml = makeHtml +"     <td nowrap bgcolor='#999999' bordercolor='#9999FF'><font color='#FFFFFF'>Revision</font></td>"
//	makeHtml = makeHtml +"     <td nowrap bgcolor='#CCCCCC' bordercolor='#9999FF'>"
//	makeHtml = makeHtml +"      <table width=100% border=0 bgcolor='#CCCCCC'>"
//	makeHtml = makeHtml +"       <tr>"
//	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoRev onclick='frmRpt.hidRev.value=0'><font color='#330099'>無し</td>"
//	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoRev onclick='frmRpt.hidRev.value=1'><font color='#330099'>有り</td>"
//	makeHtml = makeHtml +"        <td width=20% nowrap>　</td>"
//	makeHtml = makeHtml +"        <td width=20% nowrap>　</td>"
//	makeHtml = makeHtml +"        <td width=20% nowrap>　</td>"
//	makeHtml = makeHtml +"       </tr>"
//	makeHtml = makeHtml +"      </table>"
//	makeHtml = makeHtml +"     </td>"
//	makeHtml = makeHtml +"    </tr>"	
<% End If %>
	makeHtml = makeHtml +"   </table>"
	makeHtml = makeHtml +"  </td>"
	makeHtml = makeHtml +"    <td width=1% nowrap><a href='javascript:setConfig();clrConfig();<%= apProc %>'>確　認</td>"
	makeHtml = makeHtml +" </tr>"
	makeHtml = makeHtml +"  <tr>" 
	makeHtml = makeHtml +"    <td width=1% nowrap><a href='javascript:initSyori()'>クリア</td>"
	makeHtml = makeHtml +"  </tr>"
	makeHtml = makeHtml +"  <tr> "
	makeHtml = makeHtml +"    <td width=1% nowrap><a href='javascript:clrConfig()'>閉じる</td>"
	makeHtml = makeHtml +"  </tr>"
	makeHtml = makeHtml +"</table>"
	makeHtml = makeHtml +"<INPUT type=hidden name=hidPage  value=''>"	
	makeHtml = makeHtml +"<INPUT type=hidden name=hidDate  value=''>"	
	makeHtml = makeHtml +"<INPUT type=hidden name=hidTime  value=''>"
	makeHtml = makeHtml +"<INPUT type=hidden name=hidRev   value=''>"
	makeHtml = makeHtml +"</FORM>"

	divconf.innerHTML = makeHtml

}


function clrConfig(){
	divconf.innerHTML = "<a href='javascript:makeConfig();initSyori();'>設　定</a>"
}

function initSyori()
{
	var hidPage = csGetCookie("hidPage");
	var hidDate = csGetCookie("hidDate");
	var hidTime = csGetCookie("hidTime");
//	var hidRev = csGetCookie("hidRev");
	
	frmRpt.hidPage.value = hidPage;
	frmRpt.hidDate.value = hidDate;
	frmRpt.hidTime.value = hidTime;
//	frmRpt.hidRev.value = hidRev;

	/* ページ表示パターン */
	switch (hidPage){
	case '0':
		frmRpt.rdoPage[0].checked=true;
		break;	
	case '1':
		frmRpt.rdoPage[1].checked=true;
		break;	
	default :
		frmRpt.rdoPage[2].checked=true;		
	}
	
	/* 日付表示パターン */
	switch (hidDate){
	case '0':
		frmRpt.rdoDate[0].checked=true;
		break;	
	case '1':
		frmRpt.rdoDate[1].checked=true;
		break;	
	case '2':
		frmRpt.rdoDate[2].checked=true;		
		break;	
	case '4':
		frmRpt.rdoDate[4].checked=true;		
		break;	
	default :
		frmRpt.rdoDate[3].checked=true;		
	}

	/* 時間表示パターン */
	switch (hidTime){
	case '0':
		frmRpt.rdoTime[0].checked=true;
		break;	
	case '2':
		frmRpt.rdoTime[2].checked=true;		
		break;	
	default :
		frmRpt.rdoTime[1].checked=true;		
	}

	/* 時間表示パターン */
//	switch (hidRev){
//	case '1':
//		frmRpt.rdoRev[1].checked=true;
//		break;	
//	default :
//		frmRpt.rdoRev[0].checked=true;		
//	}
}

function setConfig(){
	
	csSetCookie('hidPage',frmRpt.hidPage.value);
	csSetCookie('hidDate',frmRpt.hidDate.value);
	csSetCookie('hidTime',frmRpt.hidTime.value);
//	csSetCookie('hidRev',frmRpt.hidRev.value);
}
//-->
</script>
<%
end sub 
%>

<% sub csMakeConfigActiveXNew(apSubwin,apProc)
'************************************************************************
'*  関数名　　: sub csMakeConfigActiveXNew()
'*  版数　　　: 001
'*  機能概要　: 帳票設定画面を表示するスクリプトを作成する(ActiveX用)
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　: csMakeConfigActiveXの共通crw.asp用 fracommandにcsGetCookie,csSetCookieを記述
'*  更新履歴　: 2006/06/13 Ver 001 crw.aspを共有しているプログラムに使用(通常版も可)  by 山村
'*  更新履歴　: 2006/08/04 Ver 6.8.4 ポップアップ型に対応 by T.Yoshimura
'************************************************************************
Dim xstrFraCommand
	xstrFraCommand = "parent.fraCommand."
	if apSubwin then
		xstrFraCommand = "opener.parent.fraCommand."
	end if
%>
<script language="JavaScript">
<!--
function makeConfig(){
	var makeHtml

	makeHtml = "<form name=frmRpt>"
	makeHtml = makeHtml +"<table width=70% border=0 >"
	makeHtml = makeHtml +" <tr>"
	makeHtml = makeHtml +"  <td width=100%  rowspan=3>" 
	makeHtml = makeHtml +"	 <table width=100% border=1 bgcolor='#000000' bordercolor='#3333FF'>"
	makeHtml = makeHtml +"    <tr>" 
	makeHtml = makeHtml +"     <td nowrap bgcolor='#999999' bordercolor='#9999FF'><font color='#FFFFFF'>ページ番号</font></td>"
	makeHtml = makeHtml +"     <td bgcolor='#CCCCCC' bordercolor='#9999FF'>" 
	makeHtml = makeHtml +"      <table width=100% border=0 bgcolor='#CCCCCC'>"
	makeHtml = makeHtml +"       <tr>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoPage onclick='frmRpt.hidPage.value=0'><font color='#330099'>無し</font></td>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoPage onclick='frmRpt.hidPage.value=1'><font color='#330099'>n</font></td>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoPage onclick='frmRpt.hidPage.value=2'><font color='#330099'>n/m</font></td>"
	makeHtml = makeHtml +"        <td width=20% nowrap>　</td>"
	makeHtml = makeHtml +"        <td width=20% nowrap>　</td>"
	makeHtml = makeHtml +"       </tr>"
	makeHtml = makeHtml +"      </table>"
	makeHtml = makeHtml +"     </td>"
	makeHtml = makeHtml +"    </tr>"
	makeHtml = makeHtml +"    <tr>"
	makeHtml = makeHtml +"     <td nowrap bgcolor='#999999' bordercolor='#9999FF'><font color='#FFFFFF'>出力日付</font></td>"
	makeHtml = makeHtml +"     <td bgcolor='#CCCCCC' bordercolor='#9999FF'>"
	makeHtml = makeHtml +"      <table width=100% border=0 bgcolor='#CCCCCC'>"
	makeHtml = makeHtml +"       <tr>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoDate onclick='frmRpt.hidDate.value=0'><font color='#330099'>無し</font></td>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoDate onclick='frmRpt.hidDate.value=1'><font color='#330099'>yyyy/mm/dd</font></td>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoDate onclick='frmRpt.hidDate.value=2'><font color='#330099'>yy/mm/dd</font></td>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoDate onclick='frmRpt.hidDate.value=3'><font color='#330099'>yyyy年mm月dd日</font></td>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoDate onclick='frmRpt.hidDate.value=4'><font color='#330099'>yy年mm月dd日</font></td>"
	makeHtml = makeHtml +"       </tr>"
	makeHtml = makeHtml +"      </table>"
	makeHtml = makeHtml +"     </td>"
	makeHtml = makeHtml +"    </tr>"
	makeHtml = makeHtml +"    <tr>" 
	makeHtml = makeHtml +"     <td nowrap bgcolor='#999999' bordercolor='#9999FF'><font color='#FFFFFF'>出力時間</font></td>"
	makeHtml = makeHtml +"     <td nowrap bgcolor='#CCCCCC' bordercolor='#9999FF'>"
	makeHtml = makeHtml +"      <table width=100% border=0 bgcolor='#CCCCCC'>"
	makeHtml = makeHtml +"       <tr>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoTime onclick='frmRpt.hidTime.value=0'><font color='#330099'>無し</td>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoTime onclick='frmRpt.hidTime.value=1'><font color='#330099'>hh24:mm</td>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoTime onclick='frmRpt.hidTime.value=2'><font color='#330099'>AM/PM hh:mm</td>"
	makeHtml = makeHtml +"        <td width=20% nowrap>　</td>"
	makeHtml = makeHtml +"        <td width=20% nowrap>　</td>"
	makeHtml = makeHtml +"       </tr>"
	makeHtml = makeHtml +"      </table>"
	makeHtml = makeHtml +"     </td>"
	makeHtml = makeHtml +"    </tr>"
	makeHtml = makeHtml +"   </table>"
	makeHtml = makeHtml +"  </td>"
	makeHtml = makeHtml +"    <td width=1% nowrap><a href='javascript:setConfig();clrConfig();<%= apProc %>'>確　認</td>"
	makeHtml = makeHtml +" </tr>"
	makeHtml = makeHtml +"  <tr>" 
	makeHtml = makeHtml +"    <td width=1% nowrap><a href='javascript:initSyori()'>クリア</td>"
	makeHtml = makeHtml +"  </tr>"
	makeHtml = makeHtml +"  <tr> "
	makeHtml = makeHtml +"    <td width=1% nowrap><a href='javascript:clrConfig()'>閉じる</td>"
	makeHtml = makeHtml +"  </tr>"
	makeHtml = makeHtml +"</table>"
	makeHtml = makeHtml +"<INPUT type=hidden name=hidPage  value=''>"	
	makeHtml = makeHtml +"<INPUT type=hidden name=hidDate  value=''>"	
	makeHtml = makeHtml +"<INPUT type=hidden name=hidTime  value=''>"
	makeHtml = makeHtml +"<INPUT type=hidden name=hidRev   value=''>"
	makeHtml = makeHtml +"</FORM>"

	divconf.innerHTML = makeHtml

}

function clrConfig(){
	divconf.innerHTML = "<a href='javascript:makeConfig();initSyori();'>設　定</a>"
}

function initSyori()
{
	var hidPage = <% =xstrFraCommand %>csGetCookie("hidPage");
	var hidDate = <% =xstrFraCommand %>csGetCookie("hidDate");
	var hidTime = <% =xstrFraCommand %>csGetCookie("hidTime");
	frmRpt.hidPage.value = hidPage;
	frmRpt.hidDate.value = hidDate;
	frmRpt.hidTime.value = hidTime;

	/* ページ表示パターン */
	switch (hidPage){
	case '0':
		frmRpt.rdoPage[0].checked=true;
		break;	
	case '1':
		frmRpt.rdoPage[1].checked=true;
		break;	
	default :
		frmRpt.rdoPage[2].checked=true;		
	}
	
	/* 日付表示パターン */
	switch (hidDate){
	case '0':
		frmRpt.rdoDate[0].checked=true;
		break;	
	case '1':
		frmRpt.rdoDate[1].checked=true;
		break;	
	case '2':
		frmRpt.rdoDate[2].checked=true;		
		break;	
	case '4':
		frmRpt.rdoDate[4].checked=true;		
		break;	
	default :
		frmRpt.rdoDate[3].checked=true;		
	}

	/* 時間表示パターン */
	switch (hidTime){
	case '0':
		frmRpt.rdoTime[0].checked=true;
		break;	
	case '2':
		frmRpt.rdoTime[2].checked=true;		
		break;	
	default :
		frmRpt.rdoTime[1].checked=true;		
	}

}

function setConfig(){
	
	<% =xstrFraCommand %>csSetCookie('hidPage',frmRpt.hidPage.value);
	<% =xstrFraCommand %>csSetCookie('hidDate',frmRpt.hidDate.value);
	<% =xstrFraCommand %>csSetCookie('hidTime',frmRpt.hidTime.value);
}
//-->
</script>
<%
end sub 
%>

<% sub csOpenSyainSubWin()
'************************************************************************
'*  関数名      : sub csOpenSyainSubWin()
'*  機能概要    : 社員検索SUB WINDOW を OPEN する。
'*  引数        : apstrId 社員名称格納id名 
'*              : apctlCd 社員CD格納コントロール名(フォーム名付) 
'*              : aplngKigyo 企業CD
'*              : aplngTenpo 店舗CD
'*              : apKbn 店舗区分
'*              : apstrDate 日付(yyyy/mm/dd or yyyy/mm)
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/08/10 Ver 001 版数を001とする  by 山村
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<script language="JavaScript">
function csOpenSyainSubWin(apstrId,apctlCd,aplngKigyo,aplngTenpo,apstrDate,apKbn){
	var url
	var option
	url = '../../subwin/syain/syain_serch.asp?selTenpo=' + aplngTenpo + '&aplngKigyo=' + aplngKigyo + '&apKbn=' + apKbn + '&hidDate=' + apstrDate + '&apstrId=' + apstrId + '&apstrCd=' + apctlCd;

	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}
</script>
<%
'************************************************************************
'*  関数名　　: sub csOpenSyainSubWinS()
'*  版数　　　: 003
'*  機能概要　: 社員検索SUB WINDOW を OPEN する。
'*  引数　　　: apstrId 社員名称格納id名 
'*        　　: apctlCd 社員CD格納コントロール名(フォーム名付) 
'*        　　: aplngKigyo 企業CD
'*        　　: aplngTenpo 店舗CD
'*        　　: apKbn 店舗区分
'*        　　: apstrDate 日付(yyyy/mm/dd or yyyy/mm)
'*      　　　: apstrBaseDate 基点日:対象日付
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/07/17 Ver 001 版数を001とする  by 山村
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<script language="JavaScript">
function csOpenSyainSubWinS(apstrId,apctlCd,aplngKigyo,aplngTenpo,apstrDate,apKbn,apstrBaseDate){
	var url
	var option
	url = '../../subwin/syain_heiten/syain_serch.asp?selTenpo=' + aplngTenpo + '&aplngKigyo=' + aplngKigyo + '&apKbn=' + apKbn + '&hidDate=' + apstrDate + '&apstrId=' + apstrId + '&apstrCd=' + apctlCd + '&apstrBaseDate=' + apstrBaseDate;

	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}
</script>
<%
end sub 
%>

<%
sub csOpenSyainSubWinFCg()
'************************************************************************
'*  関数名　　: sub csOpenSyainSubWinFCg()
'*  版数　　　: 001
'*  機能概要　: FCｼﾞｰ社員検索SUB WINDOW を OPEN する。
'*  引数　　　: apstrId 社員名称格納id名 
'*        　　: apctlCd 社員CD格納コントロール名(フォーム名付) 
'*        　　: aplngKigyo 企業CD
'*        　　: aplngTenpo 店舗CD
'*        　　: apKbn 店舗区分
'*        　　: apstrDate 日付(yyyy/mm/dd or yyyy/mm)
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/11/22 Ver 001 版数を001とする  by 土井
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<script language="JavaScript">
function csOpenSyainSubWinFCg(apstrId,apctlCd,aplngKigyo,aplngTenpo,apstrDate,apKbn){
	var url
	var option
	url = '../../subwin/syainFCg/syain_serch.asp?selTenpo=' + aplngTenpo + '&aplngKigyo=' + aplngKigyo + '&apKbn=' + apKbn + '&hidDate=' + apstrDate + '&apstrId=' + apstrId + '&apstrCd=' + apctlCd;

	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}
</script>
<%
end sub 
%>

<%
sub csOpenSyainSubWinFC()
'************************************************************************
'*  関数名　　: sub csOpenSyainSubWinFC()
'*  版数　　　: 001
'*  機能概要　: FCｼﾞｰ社員検索SUB WINDOW を OPEN する。
'*            : ※親画面にて企業/店舗が"選択なし"でもOK版
'*  引数　　　: apstrId 社員名称格納id名 
'*        　　: apctlCd 社員CD格納コントロール名(フォーム名付) 
'*        　　: apstrKigyo ログイン企業CD
'*        　　: apstrFcKigyo [FCジー版]選択FCザー企業CD、[FCザー版]選択FCジー企業CD
'*      　　　: apstrFlg 1:FCジー版 2:FCザー版 3:SVR版
'*        　　: apstrTenpo 店舗CD
'*        　　: apstrTenpoKbn 0:店舗 1:店舗・本部 2:店舗・配送 3:本部・配送 4:配送 引数無：全て 
'*        　　: apstrDate 日付(yyyy/mm/dd or yyyy/mm)
'*      　　　: apstrBaseDate 基点日:対象日付
'*      　　　: apstrFunc 処理終了時呼出関数(※省略可)
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/12/01 新規作成 by M.Iiduka
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<script language="JavaScript">
function csOpenSyainSubWinFC(apstrId,apctlCd,apstrKigyo,apstrFcKigyo,apstrFlg,apstrTenpo,apstrTenpoKbn,apstrDate,apstrBaseDate,apstrFunc){
	var url
	var option
	url = '../../subwin/syainFC/syain_serch.asp?selTenpo=' + apstrTenpo + '&apstrKigyo=' + apstrKigyo + '&apstrId=' + apstrId + '&apstrCd=' + apctlCd;
	url = url + '&apstrFcKigyo=' + apstrFcKigyo + '&apstrFlg=' + apstrFlg + '&apstrTenpoKbn=' + apstrTenpoKbn + '&apstrDate=' + apstrDate + '&apstrBaseDate=' + apstrBaseDate + '&apstrFunc=' + apstrFunc;

	option = 'width=520,height=590,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}
</script>
<%
end sub 
%>

<%
Sub csChartColorChange()
'************************************************************************
'*  関数名　　: Sub csChartColorChange() 
'*  版数　　　: 001
'*  機能概要　: グラフの色の切替ボタン
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/03 Ver 001 版数を001とする  by 大谷
'************************************************************************
%>

<script language="javascript">
<!--
var csintColorFlg;
function csChartColorChange(apintDataCntF,apintDataCntT)
{
var i;
	if (csintColorFlg==1){
	//★ → ☆
	
		Chart1.cylsides=32;
		Chart1.Scheme =0;
	
		for (i=apintDataCntF; i<apintDataCntT+1; i++)
		{
			Chart1.series(i).border=false;
		}
			
		csintColorFlg = 0;
		viewbtn.value='モノクロ';
	}else{
	//☆ → ★
	
		Chart1.cylsides=0;
//		Chart1.Scheme =3;
		Chart1.Scheme=1;
			
		for (i=apintDataCntF; i<apintDataCntT+1; i++)
		{
			Chart1.series(i).border=true;
		}

		csintColorFlg = 1;
		viewbtn.value='カラー';
	}
}

//-->
</script>

<%
end sub
%>
<% sub csOpenJyusyoSubWin()
'************************************************************************
'*  関数名　　: sub csOpenJyusyoSubWin()
'*  版数　　　: 001
'*  機能概要　: 住所検索SUB WINDOW を OPEN する。
'*  引数　　　: apstrId 住所格納id名 
'*        　　: apctlCd 郵便番号格納コントロール名(フォーム名付) 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/23 Ver 001 版数を001とする  by 宮城
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<script language="JavaScript">
function csOpenJyusyoSubWin(apstrId,apctlCd,apYubinCD){
	var url
	var option
	url = '../../subwin/jyusyo/jyusyo_serch.asp?hidJyusyo=' + apstrId + '&hidYubin=' + apctlCd + '&hidYubinCD=' + apYubinCD;

	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}
</script>
<%
end sub 
%>
<% sub csOpenTenpoMenuSubWin()
'************************************************************************
'*  関数名　　: sub csOpenTenpoMenuSubWin()
'*  版数　　　: 001
'*  機能概要　: 店舗メニュー検索SUB WINDOW を OPEN する。
'*  引数　　　: apctlCd メニューCD格納id名 
'*        　　: apTenpoCD 選択店舗CD 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 宮城
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<script language="JavaScript">
function csOpenTenpoMenuSubWin(apctlCd,apKigyoCD,apTenpoCD){
	var url
	var option
	url = '../../subwin/tenpo_menu/tenpomenu_serch.asp?hidKigyoCD=' + apKigyoCD + '&hidTenpoCD=' + apTenpoCD + '&hidCtrl=' + apctlCd;

	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}
</script>
<%
end sub 
%>

<% sub csClrRPTSTATUS()
'************************************************************************
'*  関数名　　: sub csClrRPTSTATUS()
'*  版数　　　: 002
'*  機能概要　: 帳票作成処理開始ﾒｯｾｰｼﾞを非表示にする
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/04/24 Ver 001 版数を001とする  by 中本
'************************************************************************
%>

	<script language="javascript">
	<!--
		function csClrRPTSTATUS(){
			if (RPT_STATUS.length==null){
				RPT_STATUS.innerHTML=''
				return
			}

			for (i=0; i<RPT_STATUS.length; i++){
				RPT_STATUS[i].innerHTML=''
			}
		}

	-->
	</script>

<%
end sub 
%>
<% sub csChkMenuCd(txtBox,xName)
'************************************************************************
'*  関数名　　: sub csChkMenuCd(txtBox,xName)
'*  版数　　　: 001
'*  機能概要　: メニューコードチェック
'*  引数　　　: txtBox テキストボックス名, xName エラーメッセージ用名称
'*  戻り値　　: False 失敗
'*  備考　　　:
'*  更新履歴　: 2012/04/19 Rev 12.4.19 新規作成    by tamura
'************************************************************************
%>
	var xValue=<%=txtBox%>.value;
	var ZenByte = "あ".length;
	var zenkaku = "０１２３４５６７８９．－＋＿＠＜＞／＃＄＆（）＝＊：";
	zenkaku += "ＡＢＣＤＥＦＧＨＩＪＫＬＭＮＯＰＱＲＳＴＵＶＷＸＹＺ";
	zenkaku += "ａｂｃｄｅｆｇｈｉｊｋｌｍｎｏｐｑｒｓｔｕｖｗｘｙｚ";
	var hankaku = "0123456789.-+_@<>/#$&()=*:";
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
	if (xValue == "") {	
		alert("<%=xName%>を入力してください");
		<%'ロックされていない場合のみセットフォーカス%>
		if(<%=txtBox%>.disabled == false){
			<%=txtBox%>.focus();
		}
		return false;
	}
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
			if(<%=txtBox%>.disabled == false){
				<%=txtBox%>.focus();
			}
			return false;
		}
	}
	<%=txtBox%>.value=xValue;
<% end sub %>
<% sub csStrcompare(txtBox1,txtBox2)
'************************************************************************
'*  関数名　　: sub csStrcompare()
'*  版数　　　: 001
'*  機能概要　: 文字列大小比較チェック
'*  引数　　　: txtBox1 テキストボックス名1,  txtBox2 テキストボックス名2
'*  戻り値　　: False 失敗
'*  備考　　　: エラー時はtxtBox1にフォーカス
'*  更新履歴　: Rev 12.5.31 新規作成    by tamura
'************************************************************************
%>
	var xValue1=<%=txtBox1%>.value;
	var xValue2=<%=txtBox2%>.value;
	
	if (xValue1!="" && xValue2!=""){
		if ((xValue1) > (xValue2)){
			alert("範囲指定が誤っています");
			if(<%=txtBox1%>.disabled == false){
				<%=txtBox1%>.focus();
			}
			return false;
		}
	}
<% end sub %>


<% sub csFixKeyCookie()
'************************************************************************
'*  関数名　　: sub csSetCookie()
'*  版数　　　: 001
'*  機能概要　: １サイトごとに１keyにまとめてクッキーを作成する
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 15.3.26 新規作成 by 八太
'************************************************************************
%>
<script language="JavaScript">
function csSetCookie(key,val){

    var G_CON_COOKIE_SEPARATOR_KEY = "::"
    var G_CON_COOKIE_SEPARATOR_VAL = ",,"
    var G_CON_COOKIE_FIX_KEY = "fixKey";

    <%'サイトごとのクッキー値すべて（キーは固定で「fixKey」）'%>
    var xCookieValSite = csGetDirectCookie(G_CON_COOKIE_FIX_KEY);

    <%'SPLITして、画面が期待する各要素に分割'%>
    var xKeyAndValue = xCookieValSite.split(G_CON_COOKIE_SEPARATOR_VAL);
    var i;
    var xAllCookies = "";
    for (i = 0; i < xKeyAndValue.length; i++) {
        <%'個別キーとValueに分割'%>
        var xtmp = xKeyAndValue[i].split(G_CON_COOKIE_SEPARATOR_KEY);
        <%'個別キーが不一致分のみを抽出し、再設定'%>
        if (xtmp[0] != key && xtmp[0] != "expires" && xtmp[0] != "undefined" && xtmp[0] != ""){
            xAllCookies += xtmp[0] + G_CON_COOKIE_SEPARATOR_KEY + xtmp[1] + G_CON_COOKIE_SEPARATOR_VAL;
        }
    }
    <%'個別キーが一致のものは、画面からもらった値を設定'%>
    xAllCookies += key + G_CON_COOKIE_SEPARATOR_KEY + escape(val) + G_CON_COOKIE_SEPARATOR_VAL;
    
    xAllCookies = G_CON_COOKIE_FIX_KEY + "=" + xAllCookies;

    <%'有効期限設定'%>
    xAllCookies += ";expires=Fri, 31-Dec-2030 23:59:59;" ;
    document.cookie=xAllCookies;

}

<% 
'************************************************************************
'*  関数名　　: sub csGetCookie()
'*  版数　　　: 001
'*  機能概要　: １サイトごとに１keyにまとめたクッキーをばらして取得する
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 15.3.26 新規作成 by 八太
'************************************************************************
%>
function csGetCookie(key){

    var G_CON_COOKIE_SEPARATOR_KEY = "::"
    var G_CON_COOKIE_SEPARATOR_VAL = ",,"
    var G_CON_COOKIE_FIX_KEY = "fixKey";

    var xCookieValSite = csGetDirectCookie(G_CON_COOKIE_FIX_KEY);

    var xKeyAndValue = xCookieValSite.split(G_CON_COOKIE_SEPARATOR_VAL);
    var i;
    var xReturnValue = "";
    for (i = 0; i < xKeyAndValue.length; i++) {
        var xtmp = xKeyAndValue[i].split(G_CON_COOKIE_SEPARATOR_KEY);
        if (xtmp[0] == key){
            xReturnValue += unescape(xtmp[1]);
        }
    }

    return(xReturnValue);
}

<%
'************************************************************************
'*  関数名　　: sub csSetDirectCookie()
'*  版数　　　: 001
'*  機能概要　: クッキーを作成する
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　: 旧「csDSetCookie」と同一内容
'*  更新履歴　: Rev 15.3.26 新規作成 by 八太
'************************************************************************
%>
function csSetDirectCookie(key,val){
         tmp = key+"="+escape(val)+ ";";
         tmp+= "expires=Fri, 31-Dec-2030 23:59:59;" ;
         document.cookie=tmp;
}

<%
'************************************************************************
'*  関数名　　: sub csGetDirectCookie()
'*  版数　　　: 001
'*  機能概要　: クッキーを取得する
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　: 旧「csDGetCookie」と同一内容
'*  更新履歴　: Rev 15.3.26 新規作成 by 八太
'************************************************************************
%>
function csGetDirectCookie(key){
         tmp=document.cookie+";";
         tmp1=tmp.indexOf(key,0);
         if(tmp1 != -1){
            tmp = tmp.substring(tmp1,tmp.length);
            start=tmp.indexOf("=",0) + 1;
            end  =tmp.indexOf(";",start);
            return(unescape(tmp.substring(start,end)));
          }
          return("");
}

</script>
<%
end sub 
%>