<%
'★★★変数宣言★★★
Dim cgstrFirstTbl()			'第１情報格納配列名
Dim cgstrSecondTbl()		'第２情報格納配列名
Dim cgstrThirdTbl()			'第３情報格納配列名

Dim cgstrSecondValueNm		'第２リストボックスVALUE JAVA格納配列名
Dim cgstrSecondTextNm		'第２リストボックスTEXT JAVA格納配列名
Dim cgstrSecondCountNm		'第２リスト第１毎カウント JAVA格納配列名

Dim cgstrThirdValueNm		'第３リストボックスVALUE JAVA格納配列名
Dim cgstrThirdTextNm		'第３リストボックスTEXT JAVA格納配列名
Dim cgstrThirdCountNm		'第３リスト第１毎カウント JAVA格納配列名

'★★★定数宣言★★★
'csMoveArray引数用定数
Const cgintFirst = 1		'第１マスタ用
Const cgintSecond = 2		'第２マスタ用
Const cgintThird = 3		'第３マスタ用
'コンボボックス「選択なし」用定数
Const cgstrNoselectValue = "NOSELECT"
Const cgstrNoselectText = "選択なし"

%>

<%
Sub csMakeJavaHed()
	response.write "<SCRIPT LANGUAGE='JavaScript'>" & chr(13)
	response.write "<!--" & Chr(13)
End Sub
%>

<%
Sub csMoveArray(ByVal asstrTblNm(),ByVal asintSedai)
'*******************************************************************************************************************
'*  関数名　　: Sub csMoveArray()
'*  版数　　　: 001
'*  機能概要　: マスタ取得情報をGLOBAL配列に格納する
'*  VB引数　　: ByVal asstrTblNm()	IN	マスタ取得情報格納配列名
'*  　　　　  : ByVal asintSedai	IN	マスタ世代(cgintFirst or cgintSecond or cgintThird)
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2001/03/08 Ver 001 版数を001とする  by 山口
'*******************************************************************************************************************

	Dim	apintIdx1		'繰返し処理用添え字
	Dim	apintIdx2		'繰返し処理用添え字

	Dim	apintFirst		'1次元繰返し処理用添え字
	Dim	apintSecond		'2次元繰返し処理用添え字
	
on error resume next

	apintFirst = UBOUND(asstrTblNm,1)
	apintSecond = UBOUND(asstrTblNm,2)

	If ERR.NUMBER = 9 Then
		cgstrFirstTbl(0,0) = null
		cgstrSecondTbl(0,0) = null
		cgstrThirdTbl(0,0) = null
		exit sub
	End If

	SELECT CASE asintSedai
	CASE cgintFirst	
		Redim cgstrFirstTbl(apintFirst,apintSecond)
		
		For apintIdx1 = 0 to apintFirst
			For apintIdx2 = 0 to apintSecond
				cgstrFirstTbl(apintIdx1,apintIdx2) = asstrTblNm(apintIdx1,apintIdx2)
			Next
		Next

	CASE cgintSecond
		Redim cgstrSecondTbl(apintFirst,apintSecond)
		
		For apintIdx1 = 0 to apintFirst
			For apintIdx2 = 0 to apintSecond
				cgstrSecondTbl(apintIdx1,apintIdx2) = asstrTblNm(apintIdx1,apintIdx2)
			Next
		Next
	CASE cgintThird
		Redim cgstrThirdTbl(apintFirst,apintSecond)
		
		For apintIdx1 = 0 to apintFirst
			For apintIdx2 = 0 to apintSecond
				cgstrThirdTbl(apintIdx1,apintIdx2) = asstrTblNm(apintIdx1,apintIdx2)
			Next
		Next
	END SELECT

End Sub
%>

<%
Sub csMakeArray(ByVal apintORecCnt)
%>
		var idx			//各繰り返し処理用添え字

		<%= cgstrSecondValueNm %> = new Array			//子コード配列			
		<%= cgstrSecondTextNm %> = new Array				//子名称配列
		<%= cgstrSecondCountNm %> = new Array			//子件数親毎配列
	
		<% '親マスタの件数分繰り返す %>

		for (idx=0;idx < <%= apintORecCnt %>;idx++) {
			<%= cgstrSecondValueNm %>[idx] = new Array	//子コード配列
			<%= cgstrSecondTextNm %>[idx] = new Array	//子名称配列
		}

<%
End Sub
%>

<%
Sub csMakeDummyArray(ByVal apintORecCnt)
%>
		var idx			//各繰り返し処理用添え字

		<%= cgstrThirdValueNm %> = new Array			//孫コード配列			
		<%= cgstrThirdTextNm %> = new Array				//孫名称配列
		<%= cgstrThirdCountNm %> = new Array			//孫件数親毎配列
	
		<% '親マスタの件数分繰り返す %>

		for (idx=0;idx < <%= apintORecCnt %>;idx++) {
			<%= cgstrThirdCountNm %>[idx] = new Array			//孫件数親毎配列
			<%= cgstrThirdValueNm %>[idx] = new Array	//孫コード配列
			<%= cgstrThirdTextNm %>[idx] = new Array	//孫名称配列
	  		<%= cgstrThirdCountNm %>[0][0] = null
		}
<%
End Sub
%>


<%
Sub csMakeErrDisp(ByVal asintSedai)
'*******************************************************************************************************************
'*  関数名　　: Sub csMoveArray()
'*  版数　　　: 001
'*  機能概要　: マスタ取得エラー時用スクリプト生成
'*  VB引数　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2001/03/08 Ver 001 版数を001とする  by 山口
'*******************************************************************************************************************
	Response.Write "<SCRIPT LANGUAGE='JavaScript'>" & chr(13)
	Response.Write "<!--" & chr(13)

	If asintSedai = cgintSecond then
		Response.Write "function csChgSecondListValue() {void(0)}" & chr(13)
	Else
		Response.Write "function csChgThirdListValue() {void(0)}" & chr(13)
	End If

	Response.Write "//-->" & chr(13)
	Response.Write "</script>" & chr(13)
End Sub

%>

<% 
Sub csChgSecondListValue()
'*******************************************************************************************************************
'*  関数名　　: Sub csChgSecondListValue()
'*  版数　　　: 001
'*  機能概要　: 動的コンボボックス用JavaScriptを作成する。
'*  　　　　　: 第１コンボの選択値により第２コンボのリスト内容を変更する
'*  VB引数　　: 無し
'*  JAVA引数  : apstrSecondSelNm	第２コンボボックスコントロール名
'*      　　　: apintFirstIndex		第１コンボボックス選択行
'*      　　　: apstrSelectValue	第２コンボボックスデフォルト選択行VALUE値(NULLの場合先頭行)
'*      　　　: apbolFirstNoSelect	第１コンボボックスの「選択なし」行の有無 TRUE=有り,FALSE=無し
'*      　　　: apbolSecondNoSelect	第２コンボボックスの「選択なし」行の有無 TRUE=有り,FALSE=無し
'*      　　　: apstrValueTbl		第２リストVALUE値格納配列名
'*      　　　: apstrTextTbl		第２リスト名称格納配列名
'*      　　　: apstrCountTbl		第２リスト(第１毎)の件数格納配列名
'*			  :	apintSelectLine		第２コンボボックスの選択行指定(1～)・・未入力時,空白時は無視される
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2001/03/08 Ver 001 版数を001とする  by 山口
'*				2001/03/09 apintSelectLine部分追加 by 山本
'*******************************************************************************************************************

Call cfChkDupArray
%>
<SCRIPT LANGUAGE="JavaScript">
<!--
globalValueTbl = new Array
globalTextTbl = new Array

function csChgSecondListValue(apstrSecondSelNm,apintFirstIndex,apstrSelectValue,
								apbolFirstNoSelect,apbolSecondNoSelect,
								apstrValueTbl,apstrTextTbl,apstrCountTbl,apintSelectLine,apbolUnionFlg){
	var wkValue = ''
	var wkText = ''
	var wkIdx = 0

	//第１コンボボックスに「選択なし」があるとき、配列の添え字を-1ずらす
	if(apbolFirstNoSelect == true){apintFirstIndex=apintFirstIndex -1}

	if(apbolSecondNoSelect){wkValue='<%=cgstrNoselectValue%>';wkText='<%=cgstrNoselectText%>';}

	//第１コンボボックスにて「選択なし」が選択された時、第２リストも「選択なし」にする
	//または、apbolUnionFlg=TRUEの時は全リスト出力する
	if(apbolFirstNoSelect == true && apintFirstIndex == -1){
		if(apbolUnionFlg){
			apstrSecondSelNm.length = 0

			if(apbolSecondNoSelect){globalValueTbl[0] = wkValue;globalTextTbl[0] = wkText;}

			for(var i=0;i<apstrValueTbl.length;i++){
				for(var j=0;j<apstrValueTbl[i].length;j++){
					if(cfChkDupArray(globalValueTbl,apstrValueTbl[i][j])){
						globalValueTbl[globalValueTbl.length] = apstrValueTbl[i][j]
						globalTextTbl[globalTextTbl.length] = apstrTextTbl[i][j]
					}
				}
			}
			
			for(i=0;i<globalValueTbl.length;i++){
				apstrSecondSelNm.length = apstrSecondSelNm.length + 1
				apstrSecondSelNm[apstrSecondSelNm.length-1].value = globalValueTbl[i]
				apstrSecondSelNm[apstrSecondSelNm.length-1].text = globalTextTbl[i]
			}

			if(apstrSecondSelNm.length==0){apstrSecondSelNm.length = 1}
						
		}else{
			apstrSecondSelNm.length = 1;
			apstrSecondSelNm[0].value = '<%=cgstrNoselectValue%>'
			apstrSecondSelNm[0].text = '<%=cgstrNoselectText%>'
			apstrSecondSelNm[0].selected = true
		}
		return;
	}

	if (apstrCountTbl[apintFirstIndex] == null){
		apstrSecondSelNm.length = 1 			
		apstrSecondSelNm[0].value = wkValue		
		apstrSecondSelNm[0].text = wkText			
	}else{
		apstrSecondSelNm.length = apstrCountTbl[apintFirstIndex]
		
		if(apbolSecondNoSelect){
			apstrSecondSelNm.length = apstrCountTbl[apintFirstIndex] + 1
			apstrSecondSelNm[0].value = wkValue
			apstrSecondSelNm[0].text = wkText
			wkIdx = 1
		}else{
			apstrSecondSelNm.length = apstrCountTbl[apintFirstIndex]
			wkIdx = 0
		}		
		
		apstrSecondSelNm[0].selected = true

		for (idx=0; idx<apstrCountTbl[apintFirstIndex] ;idx++){
			apstrSecondSelNm[idx + wkIdx].value = apstrValueTbl[apintFirstIndex][idx]
			apstrSecondSelNm[idx + wkIdx].text = apstrTextTbl[apintFirstIndex][idx]
								
			//行指定が未入力もしくは空白入力のときはapstrSelectValueでの制御のみ始動
			//それ以外は指定行-1が配列の添え字とマッチしたものをSELECTED
			if((apintSelectLine== "")||(apintSelectLine== null)){
				if (apstrSelectValue == apstrValueTbl[apintFirstIndex][idx]) {
					apstrSecondSelNm[idx + wkIdx].selected = true
					}
				}
			else{
				if (apintSelectLine - 1 == idx + wkIdx){
						apstrSecondSelNm[idx + wkIdx].selected = true
					}
				}
		}
	}
}
//-->
</SCRIPT>

<% end Sub %>


<% 
Sub csChgThirdListValue()
'*******************************************************************************************************************
'*  関数名　　: Sub csChgThirdListValue()
'*  版数　　　: 001
'*  機能概要　: 動的コンボボックス用JavaScriptを作成する。
'*  　　　　　: 第２コンボの選択値により第３コンボのリスト内容を変更する
'*  VB引数　　: 無し
'*  JAVA引数  : apstrThirdSelNm		第３コンボボックスコントロール名
'*      　　　: apintFirstIndex		第１コンボボックス選択行
'*      　　　: apintSecondIndex	第２コンボボックス選択行
'*      　　　: apstrSelectValue	第３コンボボックスデフォルト選択行VALUE値(NULLの場合先頭行)
'*      　　　: apbolFirstNoSelect	第１コンボボックスの「選択なし」行の有無 TRUE=有り,FALSE=無し
'*      　　　: apbolSecondNoSelect	第２コンボボックスの「選択なし」行の有無 TRUE=有り,FALSE=無し
'*      　　　: apbolThirdNoSelect	第３コンボボックスの「選択なし」行の有無 TRUE=有り,FALSE=無し
'*      　　　: apstrValueTbl		第３リストVALUE値格納配列名
'*      　　　: apstrTextTbl		第３リスト名称格納配列名
'*      　　　: apstrCountTbl		第３リスト(第２毎)の件数格納配列名
'*			  :	apintSelectLine		第３コンボボックスの選択行指定(1～)・・未入力時,空白時は無視される
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2001/03/08 Ver 001 版数を001とする  by 山口
'*				2001/03/09 apintSelectLine部分追加 by 山本
'*******************************************************************************************************************
%>
<SCRIPT LANGUAGE=JavaScript>
<!--

function csChgThirdListValue(apstrThirdSelNm,apintFirstIndex,apintSecondIndex,apstrSelectValue,
							apbolFirstNoSelect,apbolSecondNoSelect,apbolThirdNoSelect,
							apstrValueTbl,apstrTextTbl,apstrCountTbl,apintSelectLine){

	var wkValue = ''
	var wkText = ''
	var wkIdx = 0

	//第１コンボボックスに「選択なし」があるとき、配列の添え字を-1ずらす
	if(apbolFirstNoSelect == true){apintFirstIndex=apintFirstIndex -1}

	//第２コンボボックスに「選択なし」があるとき、配列の添え字を-1ずらす
	if(apbolSecondNoSelect == true){apintSecondIndex=apintSecondIndex -1}
	
	if(apbolThirdNoSelect){wkValue='<%=cgstrNoselectValue%>';wkText='<%=cgstrNoselectText%>';}

	//第２コンボボックスにて「選択なし」が選択された時、第３リストも「選択なし」にする
	if(apbolSecondNoSelect == true && apintSecondIndex == -1){
		apstrThirdSelNm.length = 1;
		apstrThirdSelNm[0].value = '<%=cgstrNoselectValue%>'
		apstrThirdSelNm[0].text = '<%=cgstrNoselectText%>'
		apstrThirdSelNm[0].selected = true
		return;
	}

	//出力リストが無い 
	if (apstrCountTbl[apintFirstIndex][apintSecondIndex] == null){
		apstrThirdSelNm.length = 1
		apstrThirdSelNm[0].value = wkValue		
		apstrThirdSelNm[0].text = wkText			

	}else{
		if(apbolThirdNoSelect){
			apstrThirdSelNm.length = apstrCountTbl[apintFirstIndex][apintSecondIndex] + 1
			apstrThirdSelNm[0].value = wkValue
			apstrThirdSelNm[0].text = wkText
			wkIdx = 1
		}else{
			apstrThirdSelNm.length = apstrCountTbl[apintFirstIndex][apintSecondIndex]
			wkIdx = 0
		}

		apstrThirdSelNm[0].selected = true

		for (idx=0; idx<apstrCountTbl[apintFirstIndex][apintSecondIndex] ;idx++){
			apstrThirdSelNm[idx + wkIdx].value = apstrValueTbl[apintFirstIndex][apintSecondIndex][idx]
			apstrThirdSelNm[idx + wkIdx].text = apstrTextTbl[apintFirstIndex][apintSecondIndex][idx]
								
			//行指定が未入力もしくは空白入力のときはapstrSelectValueでの制御のみ始動
			if ((apintSelectLine == "")||(apintSelectLine == null)){
				//選択VALUE値が引数である場合その行を選択状態とする。
				if (apstrSelectValue == apstrValueTbl[apintFirstIndex][apintSecondIndex][idx]) {
					apstrThirdSelNm[idx + wkIdx].selected = true
					}
				}
			else{
				if (apintSelectLine-1 == idx + wkIdx){
					apstrThirdSelNm[idx + wkIdx].selected = true
				}
			}
		}
	}
}
//-->
</SCRIPT>

<% end Sub %>
<% Sub csMakeSecondArray( _
					ByVal apintResultFlg,ByVal apintFirstRecCnt,_
					ByVal apintFirst1KeyIdx, _
					ByVal apintSecond1KeyIdx,ByVal apintSecond2KeyIdx,ByVal apintSecondNameIdx)
'*******************************************************************************************************************
'*  関数名　　: function csMakeSecondArray()
'*  版数　　　: 001
'*  機能概要　: 動的コンボボックス用JavaScriptを作成する。
'*  　　　　　: Ａコンボボックスにて選択した内容に基づきＢコンボボックスの値を変える配列を作成する
'*  引数　　　: ByVal apintResultFlg		第２マスタ情報取得結果戻り値(IN)
'*      　　　: ByVal apintFirstRecCnt		第１マスタ取得レコード件数
'*      　　　: ByVal apintFirst1KeyIdx		第１マスタ取得情報格納配列に格納している親コードの添え字番号
'*      　　　: ByVal apintSecond1KeyIdx	第２マスタ取得情報格納配列に格納している親コードの添え字番号
'*      　　　: ByVal apintSecond2KeyIdx	第２マスタ取得情報格納配列に格納している子コードの添え字番号
'*      　　　: ByVal apintSecondNameIdx	第２マスタ取得情報格納配列に格納している子名称の添え字番号
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2001/03/08 Ver 001 版数を001とする  by 山口
'*******************************************************************************************************************
	If apintResultFlg <> SQL_SUCCESS Then
'		Call csMakeErrDisp(cgintSecond)
		Call csMakeJavaHed		'JavaScriptタグ生成
		call csMakeArray(0)
	Response.Write "//-->" & chr(13)
	Response.Write "</script>" & chr(13)
		Exit Sub
	End If

'★★★★★★★★★★★★★★★★★★★★
'★★★★★　変数宣言エリア　　★★★★★
'★★★★★★★★★★★★★★★★★★★★

'添え字コントロール用
	Dim vbIdxOne			'配列の一次元コントロール添え字
	Dim vbIdxTwo			'配列の二次元コントロール添え字
	Dim vbIdxThree			'配列の三次元コントロール添え字
	
	Dim vbFirstRead			'配列の一次元コントロール添え字
	Dim vbSecondRead		'配列の二次元コントロール添え字
	Dim vbThirdRead			'配列の三次元コントロール添え字
	
'キーブレーク用変数
	Dim vbFirstKey			'第１キー保存変数(第一キーブレーク用)
	Dim vbSecondKey			'第２キー保存変数(第二キーブレーク用)

'ワーク用
	Dim vbSecondCnt			'第１毎第２レコード件数格納変数
	Dim vbMuchFlg			'第１、第２マッチフラグ

	Call csMakeJavaHed		'JavaScriptタグ生成
	'JAVA配列宣言処理
	Call csMakeArray(apintFirstRecCnt)
	
'各変数初期化

	vbIdxOne = 0			'配列の一次元コントロール添え字
	vbIdxTwo = 0			'配列の二次元コントロール添え字
	vbMuchFlg = false		'第１、２マッチフラグ

	vbFirstRead = 0			'配列の一次元コントロール添え字
	vbSecondRead = 0		'配列の二次元コントロール添え字

	vbSecondCnt = 0

'■□■ メイン処理(キーブレークしながらJAVA配列作成) □■□	

'★★★★★ 第１レコード読み込み ★★★★★
	Do until vbFirstRead > ubound(cgstrFirstTbl,2)

		vbFirstKey = cgstrFirstTbl(apintFirst1KeyIdx,vbFirstRead)		'第一キー

'★★★★★ 第２レコード読み込み ★★★★★
		Do Until vbSecondRead > Ubound(cgstrSecondTbl,2)
						
			Do Until Ccur(vbFirstKey) <= Ccur(cgstrSecondTbl(apintSecond1KeyIdx,vbSecondRead))
				vbSecondRead = vbSecondRead + 1
				If vbSecondRead > Ubound(cgstrSecondTbl,2) Then
					Exit Do
				End If
			Loop

			If vbSecondRead > Ubound(cgstrSecondTbl,2) Then
				Exit Do
			End If

			If Ccur(vbFirstKey) <> Ccur(cgstrSecondTbl(apintSecond1KeyIdx,vbSecondRead)) Then
				If vbMuchFlg Then
%>
					<%= cgstrSecondCountNm %>[<%=vbIdxOne %>] =<%=vbSecondCnt%><%=Chr(13)%>
<%
				End If

				vbSecondCnt = 0
				vbMuchFlg = False
				vbIdxTwo = 0
				Exit Do
			End If

			vbMuchFlg = True
%>
			<%= cgstrSecondValueNm %>[<%=vbIdxOne %>][<%= vbIdxTwo %>] ="<%=Rtrim(cgstrSecondTbl(apintSecond2KeyIdx,vbSecondRead)) %>"<%=Chr(13)%>
			<%= cgstrSecondTextNm %>[<%=vbIdxOne %>][<%= vbIdxTwo %>] ="<%=Rtrim(cgstrSecondTbl(apintSecondNameIdx,vbSecondRead)) %>"<%=Chr(13)%>
<%
			vbSecondCnt = vbSecondCnt + 1
			vbIdxTwo = vbIdxTwo + 1
			vbSecondRead = vbSecondRead + 1
		Loop

		If vbMuchFlg AND  vbSecondRead > Ubound(cgstrSecondTbl,2) Then
	%>
			<%= cgstrSecondCountNm %>[<%=vbIdxOne%>] =<%=vbSecondCnt%><%=Chr(13)%>
	<%
			vbMuchFlg = false
		End If
		vbIdxOne = vbIdxOne + 1
		vbFirstRead = vbFirstRead + 1
	Loop
	If vbMuchFlg Then
%>
		<%= cgstrSecondCountNm %>[<%=vbIdxOne-1 %>] =<%=vbSecondCnt%><%=Chr(13)%>
<%
	End If
%>
	//-->
	</SCRIPT>
<%
end Sub 
%>
<%
Sub csMakeThirdArray(_
					ByVal apintResultFlg,ByVal apintFirstRecCnt,_
					ByVal apintFirst1KeyIdx, _
					ByVal apintSecond1KeyIdx,ByVal apintSecond2KeyIdx, _
					ByVal apintThird1KeyIdx,ByVal apintThird2KeyIdx,ByVal apintThird3KeyIdx,ByVal apintThirdNameIdx)
'*******************************************************************************************************************
'*  関数名　　: Sub csMakeThirdArray()
'*  版数　　　: 001
'*  機能概要　: 動的コンボボックス用JavaScriptを作成する。
'*  　　　　　: 第２コンボボックスにて選択した内容に基づき第３コンボボックスの値を変える配列を作成する
'*  引数　　　: ByVal apintResultFlg		第３情報取得結果戻り値(IN)
'*      　　　: ByVal apintFirstRecCnt		第１取得レコード件数
'*      　　　: ByVal apintFirst1KeyIdx		第１マスタ取得情報格納配列に格納している第１キーの添え字番号
'*      　　　: ByVal apintSecond1KeyIdx	第２マスタ取得情報格納配列に格納している第１キーの添え字番号
'*      　　　: ByVal apintSecond2KeyIdx	第２マスタ取得情報格納配列に格納している第２キーの添え字番号
'*      　　　: ByVal apintThird1KeyIdx		第３マスタ取得情報格納配列に格納している第１キーの添え字番号
'*      　　　: ByVal apintThird2KeyIdx		第３マスタ取得情報格納配列に格納している第２キーの添え字番号
'*      　　　: ByVal apintThird3KeyIdx		第３マスタ取得情報格納配列に格納している第３キーの添え字番号
'*      　　　: ByVal apintThirdNameIdx		第３マスタ取得情報格納配列に格納している名称の添え字番号
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2001/03/08 Ver 001 版数を001とする  by 山口
'*******************************************************************************************************************
	If apintResultFlg <> SQL_SUCCESS Then
'		Call csMakeErrDisp(cgintSecond)
		Call csMakeJavaHed		'JavaScriptタグ生成
		call csMakeDummyArray(apintFirstRecCnt)
	Response.Write "//-->" & chr(13)
	Response.Write "</script>" & chr(13)
		Exit Sub
	End If

'★★★★★★★★★★★★★★★★★★★★
'★★★★★　変数宣言エリア　　★★★★★
'★★★★★★★★★★★★★★★★★★★★

'添え字コントロール用
	Dim vbIdxOne			'配列の一次元コントロール添え字
	Dim vbIdxTwo			'配列の二次元コントロール添え字
	Dim vbIdxThree			'配列の三次元コントロール添え字
	
	Dim vbFirstRead			'配列の一次元コントロール添え字
	Dim vbSecondRead		'配列の二次元コントロール添え字
	Dim vbThirdRead			'配列の三次元コントロール添え字
	
'キーブレーク用変数
	Dim vbFirstKey			'第１キー保存変数(第一キーブレーク用)
	Dim vbSecondKey			'第２キー保存変数(第二キーブレーク用)

'ワーク用
	Dim vbThirdCnt			'親分類毎子分類レコード件数格納変数
	Dim vbMuchFlg			'親分類子分類マッチフラグ

	Call csMakeJavaHed	'JavaScriptタグ生成
%>
<% 'Java用配列宣言  %>
	<%= cgstrThirdValueNm %> = new Array						//第３コード配列<%=Chr(13)%>
	<%= cgstrThirdTextNm %> = new Array							//第３名称配列<%=Chr(13)%>
	<%= cgstrThirdCountNm %> = new Array						//第２毎第３件数配列<%=Chr(13)%>
<% '第１マスタのレコード件数分繰り返す %>
	for (idx=0;idx < <%=apintFirstRecCnt%>;idx++) {
		<%= cgstrThirdValueNm %>[idx] = new Array				//第３コード配列
		<%= cgstrThirdTextNm %>[idx] = new Array				//第３名称配列
<% '第２リストの第１リスト毎の件数分繰り返す %>
		for (var idx2=0;idx2 <= <%=cgstrSecondValueNm%>[idx].length;idx2++) {
			<%= cgstrThirdValueNm %>[idx][idx2] = new Array		//第３コード配列
			<%= cgstrThirdTextNm %>[idx][idx2] = new Array		//第３名称配列
		}
		<%= cgstrThirdCountNm %>[idx] = new Array				//第２毎第３件数配列
	}
	
<% '各変数初期化 %>
<%
	vbIdxOne = 0		'配列の一次元コントロール添え字
	vbIdxTwo = 0		'配列の二次元コントロール添え字
	vbIdxThree = 0		'配列の三次元コントロール添え字
	vbMuchFlg = false	'第１、２マッチフラグ

	vbFirstRead = 0		'配列の一次元コントロール添え字
	vbSecondRead = 0	'配列の二次元コントロール添え字
	vbThirdRead	= 0		'配列の三次元コントロール添え字

	vbThirdCnt = 0

'■□■ メイン処理(キーブレークしながらJAVA配列作成) □■□	

'★★★★★ 第１レコード読み込み ★★★★★
	Do until vbFirstRead > ubound(cgstrFirstTbl,2)

		vbFirstKey = cgstrFirstTbl(apintFirst1KeyIdx,vbFirstRead)		'第一キー

'★★★★★ 第２レコード読み込み ★★★★★
		Do Until vbSecondRead > Ubound(cgstrSecondTbl,2)
						
			Do Until Ccur(vbFirstKey) <=Ccur(cgstrSecondTbl(apintSecond1KeyIdx,vbSecondRead))
				vbSecondRead = vbSecondRead + 1
				If vbSecondRead > Ubound(cgstrSecondTbl,2) Then
					Exit Do
				End If
			Loop
			If vbSecondRead > Ubound(cgstrSecondTbl,2) Then
				Exit Do
			End If

			If Ccur(vbFirstKey) <> Ccur(cgstrSecondTbl(apintSecond1KeyIdx,vbSecondRead)) Then
				vbIdxTwo = 0
				vbIdxThree = 0
				Exit Do
			End If

			vbSecondKey = cgstrSecondTbl(apintSecond2KeyIdx,vbSecondRead)	'第二キー

'★★★★★ 第３レコード読み込み ★★★★★
			Do Until vbThirdRead > Ubound(cgstrThirdTbl,2)

				Do Until Ccur(vbFirstKey) <= Ccur(cgstrThirdTbl(apintThird1KeyIdx,vbThirdRead)) or _
						 Ccur(vbSecondKey) <= Ccur(cgstrThirdTbl(apintThird2KeyIdx,vbThirdRead))
					vbThirdRead = vbThirdRead + 1
					If vbThirdRead > Ubound(cgstrThirdTbl,2) Then
						Exit Do
					End If
				Loop
				If vbThirdRead > Ubound(cgstrThirdTbl,2) Then
					Exit Do
				End If

				If Ccur(vbFirstKey) <> Ccur(cgstrThirdTbl(apintThird1KeyIdx,vbThirdRead)) Then
					If vbMuchFlg Then
%>
						<%= cgstrThirdCountNm %>[<%=vbIdxOne %>][<%= vbIdxTwo %>] =<%=vbThirdCnt%><%=Chr(13)%>
<%
					End If
					vbThirdCnt = 0
					vbIdxTwo = 0
					vbIdxThree = 0
					vbMuchFlg = False
					Exit Do
				End If

				If Ccur(vbSecondKey) <> Ccur(cgstrThirdTbl(apintThird2KeyIdx,vbThirdRead)) Then
					If vbMuchFlg Then
%>
						<%= cgstrThirdCountNm %>[<%=vbIdxOne %>][<%= vbIdxTwo %>] =<%=vbThirdCnt%><%=Chr(13)%>
<%
					End If
					vbMuchFlg = False
					vbThirdCnt = 0
					vbIdxThree = 0
					Exit Do
				End If

				vbMuchFlg = True
%>
				<%= cgstrThirdValueNm %>[<%=vbIdxOne %>][<%= vbIdxTwo %>][<%=vbIdxThree%>] ="<%=Rtrim(cgstrThirdTbl(apintThird3KeyIdx,vbThirdRead)) %>"<%=Chr(13)%>
				<%= cgstrThirdTextNm %>[<%=vbIdxOne %>][<%= vbIdxTwo %>][<%=vbIdxThree%>] ="<%=Rtrim(cgstrThirdTbl(apintThirdNameIdx,vbThirdRead)) %>"<%=Chr(13)%>
<%
				vbIdxThree = vbIdxThree + 1
				vbThirdRead = vbThirdRead + 1
				vbThirdCnt = vbThirdCnt + 1
			Loop
			If vbMuchFlg AND  vbThirdRead > Ubound(cgstrThirdTbl,2) Then
		%>
				<%= cgstrThirdCountNm %>[<%=vbIdxOne%>][<%= vbIdxTwo %>]  =<%=vbThirdCnt%><%=Chr(13)%>
		<%
				vbMuchFlg = false
			End If
			
			vbIdxTwo = vbIdxTwo + 1
			vbSecondRead = vbSecondRead + 1
		Loop
		vbIdxOne = vbIdxOne + 1
		vbFirstRead = vbFirstRead + 1
	Loop
	If vbMuchFlg Then
%>
		<%= cgstrThirdCountNm %>[<%=vbIdxOne-1 %>][<%=vbIdxTwo-1 %>] =<%=vbThirdCnt%><%=Chr(13)%>
<%
	End If
%>
	//-->
	</SCRIPT>
<%
End Sub
%>


<% sub csResetSel()
'*************************************************************************************
'*  関数名　　: sub csResetSel()
'*  版数　　　: 001
'*  機能概要　: 動的リストボックスにて作成されたリストボックスの選択行をリセットボタンが
'*  　　　　　: 押下された時、指定行(指定のVALUE値を持つ行)を選択行にする
'*  引数　　　: apstrSelNm(in)  対象リストボックスコントロール名
'*      　　　: apstrValue(in)	指定VALUE値
'*  戻り値　　: なし
'*  備考　　　: 
'*  更新履歴　: 2001/02/13 Ver 001 版数を001とする  by 山口
'*************************************************************************************
%>
<script language="JavaScript">
function csResetSel(apstrSelNm,apstrValue){
	var apintIdx;
	for(apintIdx = 0;apintIdx <= apstrSelNm.length-1;apintIdx++){
		if (apstrSelNm[apintIdx].value == apstrValue){
			apstrSelNm[apintIdx].selected = true;
			return;
		}
	}
}
</script>
<% end sub %>

<% sub cfChkDupArray() 
'*******************************************************************************************************************
'*  関数名　　: sub cfChkDupArray()
'*  版数　　　: 001
'*  機能概要　: 第１リストボックスにて「選択なし」が選択された時、第２リストの値を集約し、配列に格納するために
'*  　　　　　: 比較対象値が既に配列に存在するかチェックする
'*  VB引数　　: 無し
'*  JAVA引数  : apstrTblNm			集約情報格納配列名
'*      　　　: apstrChkValue		比較対照文字列
'*  戻り値　　: TRUE=配列に未存在,FALSE=既に配列に存在
'*  備考　　　: 
'*  更新履歴　: 2001/02/20 Ver 001 版数を001とする  by 山口
'*******************************************************************************************************************
%>
<SCRIPT LANGUAGE="JavaScript">
<!--
function cfChkDupArray(apstrTblNm,apstrChkValue) {
	for(var i = 0;i <= apstrTblNm.length;i++){
		if(apstrTblNm[i] == apstrChkValue){return false}
	}
	return true;
}
//-->
</SCRIPT>
<% end sub %>