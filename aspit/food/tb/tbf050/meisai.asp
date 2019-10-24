<!-- meisai.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tbf050/meisai_sql.asp"-->
<!--#INCLUDE FILE="../tbf050/update.asp"-->
<!--#INCLUDE FILE="../../tb/common/include.asp"-->
<!--#INCLUDE FILE="../tbf050/message.asp"-->
<%
'************************************************************************
'*  ファイル名　　: meisai.asp
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　  : Rev 11.12.7 新規作成 by 西野
'*          　　  : Rev 12.11.15 iOS6,Android4対応 by 西野
'*          　　  : Rev 15.6.8  応援交通費対応 by 田中
'*	              : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*	              : Rev 15.9.1 【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'*                : Rev 16.4.5  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*	              : Rev 16.5.11  検索条件が「従業員」の場合、「出勤人数」⇒「出勤日数」に変更 by 江崎
'*                : Rev 16.7.29  明細部の「氏名」の折り返しが不自然になることがあるのでHTMLを調整 by 末永
'*	            : Rev 18.6.25   No.18_036  勤怠入力検索条件に従業員区分追加(s-861) by 石川
'************************************************************************
Dim apKintaiKihonM()   '勤怠基本ﾏｽﾀ:選択企業
Dim apKintaiKihonMFc() '勤怠基本ﾏｽﾀ:FC
Dim apKinmuKbnM()      '勤務区分:選択企業
Dim apKinmuKbnMFc()    '勤務区分:FC
Dim apFcTenpoFlg       '1:FC企業の設定参照必要有
Dim apKintaiData()     '勤怠ﾃﾞｰﾀ
Dim apKintaiDataCnt    '勤怠ﾃﾞｰﾀ数
Dim apCountNm(2)       'ｶｳﾝﾄ名称
Dim apSessionId        'ｾｯｼｮﾝID
Dim apCreateDate       '作成日時

%>

<%
Sub asMeisaiMain()
'************************************************************************
'*  関数名　　　  : Sub afMeisaiMain()
'*  機能概要　　  : 明細部ﾃﾞｰﾀ取得処理
'*  引数　　　　  : 無し
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 11.12.7 新規作成 by 西野
'*                : Rev 16.4.5  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************
    
    '明細画面表示処理
	If apintPhase = 1 Then
	    Call csCollectOperationLog("検索実行")

        'データ取得時アクセスログの出力
        Call csWriteAccessLog("勤怠入力")

		If Not afDispMain() Then
			Call asMessageHtml(apintMsgCd)
		End If
	
        If apintMsgCd = 0 Then
            'データ取得成功時アクセスログの出力
            Call csWriteAccessLogSuccess("勤怠入力")
        End If
	
	'更新処理
	Elseif apintPhase > 1 Then

		Call afUpdMain()
		Call asMessageHtml(apintMsgCd)
		
	End If
	
End Sub

Function afDispMain()
'************************************************************************
'*  関数名      : Sub afMeisaiMain()
'*  機能概要    : 明細部ﾃﾞｰﾀ取得処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 11.12.7 新規作成 by 西野
'*              : Rev 15.6.8  応援交通費対応 by 田中
'*              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'*              : Rev 17.4.24  No.17_011 【タイムアウト・内部エラー改善②】エラー改善を実施 by 吉村
'************************************************************************
Dim xTankaStartDay '単価時間設定開始日
Dim xTankaEndDay   '単価時間設定終了日

	afDispMain = False

	'DB接続
	If Not cfConnectDatabase() Then
		apintMsgCd = 99
		Exit Function
	End If

	'選択店舗CDの取得
	If Not afGetTenpoCd() Then
		Exit Function
	End If
	
	'勤怠基本ﾏｽﾀ取得
	If Not afGetKintaiKihon() Then
		Exit Function
	End If
		
	'ﾜｰｸ登録ｷｰを取得
	apSessionId  = Session.SessionID
	apCreateDate = cfSetDatetime()  
    
    'ワークテーブル内のデータ事前削除
    If Not afDeleteWork_BeforeInsert(apCreateDate) Then
        Exit Function
    End If
    
	'検索条件別の処理を実行
	Select Case apintrdoKensaku
		'********年月日検索*********
		Case 0 
			
			If Not afInsertSyainData() Then
				Exit Function
			End If
	
			'制御情報を更新
			If Not afUpdateFCInfo() Then
				Exit Function
			End If

		'********従業員検索*********
		Case 1 
			If Not afInsertDateData() Then
				Exit Function
			End If
		
		'********日跨検索***********
		Case 2 
			If Not afErrorData() Then
				Exit Function
			End If
		
		'********ｴﾗｰﾃﾞｰﾀ検索********
		Case 3 '
			If Not afErrorData() Then
				Exit Function
			End If
		'********応援先部署不明ｴﾗｰﾃﾞｰﾀ検索********
		Case 4 '
			If Not afErrorData() Then
				Exit Function
			End If
			
	End Select
	
	'検索ﾃﾞｰﾀ情報を取得更新
	If Not afUpdateSearchInfo() Then
		Exit Function
	End If

	'勤務区分ﾏｽﾀの取得
	If Not afGetKinmuKbn() Then
		Exit Function
	End If
	
	'ｶｳﾝﾄ名称の取得
	If Not afGetCountNm() Then
		Exit Function
	End If
	
	'応援ﾃﾞｰﾀの登録
	If Not afInsertOuenData() Then
		Exit Function
	End If
	
	'開始日/終了日のMin・Max値を取得
	If Not afGetYMD(xTankaStartDay,xTankaEndDay) Then
		Exit Function
	End If	
	
	'単価時間設定の登録
	If Not cfKintaiCommon_RegistTankaSettingWork(apSessionId,apCreateDate,aplngKigyoCd,"",xTankaStartDay,xTankaEndDay,False) Then
		apintMsgCd = 99
		Exit Function
	End If
	
	'表示ﾃﾞｰﾀ取得処理
	If Not afGetData() Then
		Exit Function
	End If
	
	Call asMakeHtml_Header()
		
	'DB接続解除
	Call cfCloseDatabase
	
	afDispMain = True

End Function

Sub asMakeHtml_Header()
'************************************************************************
'*  関数名        : Sub asMakeHtml_Kensaku() 
'*  機能概要      : 検索データ表示HTML文作成
'*  引数          : 無し
'*  備考          :
'*  更新履歴      : Rev 11.12.7  新規作成         by 西野
'*                : Rev 12.11.22 時間四捨五入表示 by 西野
'*                : Rev 15.6.8  応援交通費対応 by 田中
'*                : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*                : Rev 15.9.1 【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'*                : Rev 16.5.11  検索条件が「従業員」の場合、「出勤人数」⇒「出勤日数」に変更 by 江崎
'*                : Rev 16.7.29  明細部の「氏名」の折り返しが不自然になることがあるのでHTMLを調整 by 末永
'************************************************************************
Dim xIdx
Dim xWidth
Dim xKensu_Title        '検索条件「年月日」または「従業員」で変更するタイトル

Call asMeisaiJavaScript() 
    
If CLng(apintrdoKensaku) = 0 Then
    xKensu_Title = "人数"
Else
    xKensu_Title = "日数"
End If  
%>	

<form name="frmUpdate" method="post" id="idFrmUpdate" action="default.asp" target="_self">

<table width="100%">
<tr><td>
<!-- 検索条件 -->
<%If CLng(apintrdoKensaku) = 0 Or CLng(apintrdoKensaku) = 1 Then%>
	<table style="margin-top:10px" width="270px;">
			<tr>
				<% If apintrdoKensaku = "0" Then %>
					<td nowrap class="cell_header cell_center" width="70px">年月日</td>
					<td nowrap class="cell_field cell_center"><%=apstrKensakuYMD %>(<%=Left(WeekdayName(Weekday(apstrKensakuYMD)),1)%>)</td>
				<% Else%>
					<td nowrap class="cell_header cell_center" width="70px">従業員</td>
					<td nowrap class="cell_field cell_left">(<%=apKintaiData(7,xIdx)%>)<%=apKintaiData(8,xIdx)%></td>
					<td nowrap class="cell_field cell_left"><%=apKintaiData(9,xIdx)%></td>
					<td nowrap class="cell_field cell_left"><%=apKintaiData(62,xIdx)%></td>
				<% End If%>
				<td></td>
				<% If CLng(apKintaiData(49,0)) = 1 And CLng(apKintaiData(50,0)) = 1 Then %>
				<td class="cell_left" nowrap id="Shiftbar">
					<img src="<% = G_CON_IMG_BTN_REFLECTION_BY_SHIFT %>"     alt="シフト反映"     class="img_button" onclick="afShiftHanei();" />
					<img src="<% = G_CON_IMG_BTN_ALL_REFLECTION_BY_SHIFT %>" alt="シフト上書反映" class="img_button" onclick="afShiftUwagakiHanei();" />
				</td>
				<% End If%>
			</tr>
	</table>
	<table style="margin-top: 5px" width="1010px;" class="tbl_radius">
		<tr>
			<td width="15px" class="cell_error"></td><td width="90px">エラーデータ</td>
			<td width="15px" class="cell_dakokusai"></td><td width="70px">打刻差異</td>
			<td width="15px" class="cell_ouen"></td><td width="70px">応援者</td>
            <% If Not(apblnOnlyKigyoBusho) Then %>
			    <td width="15px" class="cell_bushoerr"></td><td>応援先部署不明エラーデータ(※)</td>
            <% Else %>
			    <td width="15px"></td><td>&nbsp;</td>
            <% End If %>
		</tr>
		<tr height="5px">
			<td></td>
		</tr>
		<tr>
			<td colspan="6" class="cell_bar" id="Hedderbar">
				<img src="<%=G_CON_IMG_BTN_MINIMIZE_TB%>" id="imgHedder" name="imgHedder" alt="ヘッダを非表示にします" class="img_button img_right" onclick="asChangeHedderDisplay();">
			</td>
		</tr>
	</table>

	<table class="tbl_radius tbl_shadow tbl_border" width="1010px;" id="idHedder">
			<tbody>
			<tr>
				<td width="50px" class="cell_header cell_center" rowspan="2">
					<img src="<% = G_CON_IMG_BTN_RECALCULATION %>" name="imgGetHedder" alt="再計算" class="img_button" onclick="afGetHedder(1,hidLine.value);"/>
				</td>
				<td width="60px" class="cell_header cell_center">出勤<%=xKensu_Title%></td>
				<td width="50px" class="cell_field  cell_right" id="idSu"><%=apKintaiData(52,0)%></td>
				<td width="60px" class="cell_header cell_center">ｴﾗｰ件数</td>
				<td width="50px" class="cell_field  cell_right" id="idErr"><%=apKintaiData(53,0)%></td>
				<td width="75px" class="cell_header cell_center">応援入<%=xKensu_Title%></td>
				<td width="50px" class="cell_field  cell_right" id="idOuenIn"></td>
				<td width="75px" class="cell_header cell_center">応援出<%=xKensu_Title%></td>
				<td width="50px" class="cell_field  cell_right" id="idOuenOut"></td>
				<td width="70px" class="cell_header cell_center"><%=apCountNm(0)%></td>
				<td width="50px" class="cell_field  cell_right" id="idCnt1"><%=apKintaiData(54,0)%></td>
				<td width="70px" class="cell_header cell_center"><%=apCountNm(1)%></td>
				<td width="50px"class="cell_field  cell_right" id="idCnt2"><%=apKintaiData(55,0)%></td>
				<td width="70px"class="cell_header cell_center"><%=apCountNm(2)%></td>
				<td width="50px"class="cell_field  cell_right" id="idCnt3" ><%=apKintaiData(56,0)%></td>
			</tr>
			<tr>
				<td class="cell_header cell_center">単価1</td>
				<td class="cell_field  cell_right" id="idTan1">
                    <%= afDecimalOrSexagesimal(apKintaiData(57,0), apKintaiData(67,0)) %>
				</td>
				<td class="cell_header cell_center">単価2</td>
				<td class="cell_field  cell_right" id="idTan2">
                    <%= afDecimalOrSexagesimal(apKintaiData(58,0), apKintaiData(67,0)) %>
				</td>
				<td class="cell_header cell_center">単価3</td>
				<td class="cell_field  cell_right" id="idTan3">
                    <%= afDecimalOrSexagesimal(apKintaiData(59,0), apKintaiData(67,0)) %>
				</td>
				<td class="cell_header cell_center">単価4</td>
				<td class="cell_field  cell_right" id="idTan4">
                    <%= afDecimalOrSexagesimal(apKintaiData(60,0), apKintaiData(67,0)) %>
				</td>
				<td class="cell_header cell_center">実働時間</td>
				<td class="cell_field  cell_right" id="idWork">
                    <%= afDecimalOrSexagesimal(apKintaiData(61,0), apKintaiData(67,0)) %>
				</td>
				<td class="cell_field" colspan="5"></td>
			</tr>
			<input type="hidden" id="hidSyukkinnCnt" name="hidSyukkinnCnt" value="<%=apKintaiData(52,0)%>">
			<input type="hidden" id="hidErrorCnt"    name="hidErrorCnt"     value="<%=apKintaiData(53,0)%>">
			<input type="hidden" id="hidCnt1Total"   name="hidCnt1Total"    value="<%=apKintaiData(54,0)%>">
			<input type="hidden" id="hidCnt2Total"   name="hidCnt2Total"    value="<%=apKintaiData(55,0)%>">
			<input type="hidden" id="hidCnt3Total"   name="hidCnt3Total"    value="<%=apKintaiData(56,0)%>">
			<input type="hidden" id="hidTan1Total"   name="hidTan1Total"    value="<%=apKintaiData(57,0)%>">
			<input type="hidden" id="hidTan2Total"   name="hidTan2Total"    value="<%=apKintaiData(58,0)%>">
			<input type="hidden" id="hidTan3Total"   name="hidTan3Total"    value="<%=apKintaiData(59,0)%>">
			<input type="hidden" id="hidTan4Total"   name="hidTan4Total"    value="<%=apKintaiData(60,0)%>">
		</tbody>
	</table>

<%Else%>
		<table style="margin-top: 10px; width:100%">
		    <input type="hidden" id="imgGetHedder"  name="imgGetHedder" >
			<p style="display:none;" id="idOuenIn"/>
			<p style="display:none;" id="idOuenOut"/>
			<table width="1070px;">
				<tr>
					<td width="15px" class="cell_error"></td><td width="90px">エラーデータ</td>
					<td width="15px" class="cell_dakokusai"></td><td width="70px">打刻差異</td>
					<td width="15px" class="cell_ouen"></td><td width="70px">応援者</td>
                    <% If Not(apblnOnlyKigyoBusho) Then %>
			            <td width="15px" class="cell_bushoerr"></td><td>応援先部署不明エラーデータ(※)</td>
                    <% Else %>
			            <td width="15px"></td><td>&nbsp;</td>
                    <% End If %>
				</tr>
			</table>
		</table>
<%End If%>
    
	<%
	  If apintrdoKensaku = 0 Then 
			xWidth = 1210
	  Elseif apintrdoKensaku = 1 Then
		    xWidth = 1075
	  Else
			xWidth = 1305
	  End If
	  
	  If Clng(apKintaiData(51,0)) > 0 Then
		   xWidth = xWidth + 20
	  End If
	%>
	<table id="tblMeisai" class="tbl_radius tbl_shadow tbl_border tableMeisai" width="<%=xWidth%>" >

	<% 
      '明細ﾍｯﾀﾞ画面の表示
      Call asMakeHtml_MeisaiTitle()
      '明細画面の表示
	  Call asMakeHtml_KintaiData()
	    %>
	</table>
</td></tr>
<tr><td>

</table>

</form>
<%
	

End Sub
%>

<%
Sub asMakeHtml_MeisaiTitle()
'************************************************************************
'*  関数名        : Sub asMakeHtml_Title() 
'*  機能概要      : 検索データ表示HTML文作成
'*  引数          : 無し
'*  備考          :
'*  更新履歴      : Rev 11.12.7 新規作成       by 西野
'*                : Rev 12.9.3  列：詳細を追加 by 西野
'*                : Rev 15.9.1 【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'*                : Rev 16.7.29  明細部の「氏名」の折り返しが不自然になることがあるのでHTMLを調整 by 末永
'************************************************************************
%>	
<!-- ﾍｯﾀﾞｰ -->
	<tr>
		<td width="30px" class="cell_header cell_center" rowspan="2">詳<br>細</td>
	    <% If Clng(apKintaiData(51,0)) > 0 Then%>
	    <td width="20px" class="cell_header cell_center" rowspan="2">確<br>認</td>
	    <% End If%>
	    <% If apintrdoKensaku = "2" Or apintrdoKensaku = "3" Or apintrdoKensaku = "4" Then %>
	    <td width="80px" class="cell_header cell_center" rowspan="2">年月日</td>
		<td width="15px" class="cell_header cell_center" rowspan="2">曜<br>日</td>
	    <% End If%>
        <% If apintrdoKensaku <> "1" Then %>
		<td width="45px" class="cell_header cell_center" rowspan="2">従業員<br>ｺｰﾄﾞ</td>
		<td width="135px" class="cell_header cell_center" rowspan="2">氏名</td>
		<td width="15px" class="cell_header cell_center" rowspan="2">従<br>区</td>
		<% Elseif apintrdoKensaku = "1" Then%>
		<td width="20px" class="cell_header cell_center" rowspan="2">日<br>付</td>
		<td width="20px" class="cell_header cell_center" rowspan="2">曜<br>日</td>
		<% End If%>
		<td width="*" class="cell_header cell_center" rowspan="2">勤務区分</td>
		<td width="45px" class="cell_header cell_center" rowspan="2" >出勤</td>
		<td width="45px" class="cell_header cell_center" rowspan="2">退勤</td>
		<td class="cell_header cell_center" colspan="2">休憩1</td>
		<td class="cell_header cell_center" colspan="2">休憩2</td>
		<td class="cell_header cell_center" colspan="2">休憩3</td>
		<td class="cell_header cell_center" colspan="4">単価時間</td>
		<td width="45px" class="cell_header cell_center" rowspan="2" >実労<br>時間</td>
		<td width="45px" class="cell_header cell_center" rowspan="2"><%=apCountNm(0)%></td>
		<td width="45px" class="cell_header cell_center" rowspan="2"><%=apCountNm(1)%></td>
		<td width="45px" class="cell_header cell_center" rowspan="2"><%=apCountNm(2)%></td>
		<td width="30px" class="cell_header cell_center" rowspan="2">応<br>援</td>
	</tr>
	<tr>
		<td width="45px" class="cell_header cell_center">開始</td>
		<td width="45px" class="cell_header cell_center">終了</td>
		<td width="45px" class="cell_header cell_center">開始</td>
		<td width="45px" class="cell_header cell_center">終了</td>
		<td width="45px" class="cell_header cell_center">開始</td>
		<td width="45px" class="cell_header cell_center">終了</td>
		<td width="45px" class="cell_header cell_center">①</td>
		<td width="45px" class="cell_header cell_center">②</td>
		<td width="45px" class="cell_header cell_center">③</td>
		<td width="45px" class="cell_header cell_center">④</td>
	</tr>

<%
End Sub
%>

<%
Sub asMakeHtml_MeisaiSubTitle(xIdx,xBackColor)
'************************************************************************
'*  関数名　　    : Sub asMakeHtml_Title() 
'*  機能概要　    : 明細のｻﾌﾞﾍｯﾀﾞｰHTML
'*  引数　　　    : xIdx：ｲﾝﾃﾞｯｸｽ xBackColor：背景色
'*  備考　　　    :
'*  更新履歴　　  : Rev 12.9.3   新規作成 by 西野
'*          　　  : Rev 12.11.15 iOS6,Android4対応(ﾚｲｱｳﾄ微調整) by 西野
'*	              : Rev 15.9.1 【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'************************************************************************
Dim xColSpan
	
	Select Case apintrdoKensaku
	Case "0" '年月日検索
		xColSpan = 5
	Case "1" '従業員検索
		xColSpan = 4
	Case "2" '日跨検索
		xColSpan = 7
	Case "3" 'ｴﾗｰﾃﾞｰﾀ検索
		xColSpan = 7
	Case "4" '応援先部署不明ﾃﾞｰﾀ検索
		xColSpan = 7
	End Select
	
	'確認項目表示の場合は + 1
	If Clng(apKintaiData(51,0)) > 0 Then
		xColSpan = xColSpan +1
	End If
%>	
<!-- ｻﾌﾞﾍｯﾀﾞｰ -->
	<tr id="divSubTitle1_<%=xIdx%>" style="display:none">
	    <td class="<%=xBackColor%> cell_left"   rowspan="1" colspan="<%=xColSpan%>">所属店舗名：<%=apKintaiData(62,xIdx)%><br>所属部署名：<%=apKintaiData(63,xIdx)%></td>
		<td class="cell_header3 cell_center" rowspan="1" >出勤</td>
		<td class="cell_header3 cell_center" rowspan="1">退勤</td>
		<td class="cell_header3 cell_center" colspan="2">休憩1<br>開始&emsp;&emsp;終了</td>
		<td class="cell_header3 cell_center" colspan="2">休憩2<br>開始&emsp;&emsp;終了</td>
		<td class="cell_header3 cell_center" colspan="2">休憩3<br>開始&emsp;&emsp;終了</td>
		<td class="cell_header3 cell_center" colspan="4">単価時間<br>①&emsp;&emsp;&ensp;②&emsp;&emsp;&ensp;③&emsp;&emsp;&ensp;④</td>
		<td class="cell_header3 cell_center" rowspan="1" >実労<br>時間</td>
		<td class="cell_header3 cell_center" rowspan="1"><%=apCountNm(0)%></td>
		<td class="cell_header3 cell_center" rowspan="1"><%=apCountNm(1)%></td>
		<td class="cell_header3 cell_center" rowspan="1"><%=apCountNm(2)%></td>
		<td class="cell_header3 cell_center" rowspan="1">応<br>援</td>
	</tr>

<%
End Sub
%>

<%
Sub asMakeHtml_KintaiData()
'************************************************************************
'*  関数名　　    : Sub asMakeHtml_Kensaku() 
'*  機能概要　    : 検索データ表示HTML文作成
'*  引数　　　    : 無し
'*  備考　　　    :
'*  更新履歴　　  : Rev 11.12.7 新規作成 by 西野
'*          　　  : Rev 12.9.3  所属店舗名の表示対応 by 西野
'*                : Rev 14. 7.16 勤怠データ（退勤時間）の端数処理機能追加 by 安田
'*                : Rev 15. 6.8 応援交通費対応 by 田中
'*	              : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*	              : Rev 15.9.1 【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'************************************************************************
Const KIRIAGE = 0
Const KIRISUTE = 1
Dim xIdx
Dim xKinmuKbnIdx
Dim xBackColor
Dim xFontColor
Dim xControl1
Dim xControl2
Dim xControl3
Dim xControlStyle
Dim xDispFlg
Dim apintCntIdx			'ｶｳﾝﾄ表示用ｶｳﾝﾀ
Dim apintTankaIdx_min	'単価時間の最小idx
Dim apTankaTime(4)		'単価時間
Dim apTankaTimeIdx(4)	'単価時間ｲﾝﾃﾞｯｸｽ
Dim apintIdx2			'ﾙｰﾌﾟｶｳﾝﾀ2
Dim apintIdx3			'ﾙｰﾌﾟｶｳﾝﾀ3 
%>	
<!-- 検索条件 -->

	<tbody id="divList">
		<%For xIdx= 0 To Ubound(apKintaiData,2)

		    '==ｴﾗｰﾃﾞｰﾀ============================
		    If CLng(apKintaiData(47,xIdx)) = 1 Then
				xBackColor = "cell_error"
				xDispFlg   = 1
			'==応援先部署不明エラー===============
			ElseIf CLng(apKintaiData(66,xIdx)) = 1 Then
				xBackColor = "cell_bushoerr"
				xDispFlg   = 2
			'==打刻差異===========================
			ElseIf CLng(apKintaiData(46,xIdx)) = 1 Then
				xBackColor = "cell_dakokusai"
				xDispFlg   = 3
			'==応援者=============================
			ElseIf CLng(apKintaiData(48,xIdx)) = 1 Then
				xBackColor = "cell_ouen"
				xDispFlg   = 4
			'==その他=============================
			Else
				xBackColor = "cell_field"
				xDispFlg   = 0
			End If
			
			'入力制御
			If CLng(apKintaiData(45,xIdx)) = 1 Then
				xControl1 = "hidden"
				xControl2 = "hidden"
				xControl3 = "disabled"
				xControlStyle= ""
			Else
				xControl1 = "text"
				xControl2 = "checkbox"
				xControl3 = ""
				xControlStyle="display:none"
			End If
		    %>
			<tr id="tr_<%=xIdx%>">
			<!-- 詳細ﾎﾞﾀﾝ -->
				<td class="cell_center <%=xBackColor%>" id="idBackColor<%=xIdx%>">
					<button class="detailBtn" onclick="asDisabledSwitch(<%=xIdx%>);return false;" id="btnYajirushi_<%=xIdx%>" name="btnYajirushi_<%=xIdx%>" style="cursor:pointer;">
						<span id="fontYajirushi_<%=xIdx%>" class="rotation90">▼</span>
					</button>
				</td>
			    <%'確認ﾁｪｯｸが必要な場合のみ表示%>
			    <% If Clng(apKintaiData(51,0)) > 0 Then%>
			<!-- 確認ﾁｪｯｸ -->
				    <td class="cell_center <%=xBackColor%>" id="idBackColor<%=xIdx%>">
				    <%If CLng(apKintaiData(2,xIdx)) = 1 Then %>
					    <div   style="<%=xControlStyle%>"></div>
					    <input type="<%=xControl2%>" id="idKakunin<%=xIdx%>" name="idKakunin" onclick="afChangeKakunin(<%=xIdx%>);" <%If CLng(apKintaiData(3,xIdx))=1 Then%> checked <%End If%>>
				    <%End If%>
				    </td>
			    <%End If%>
			    <input type="hidden" id="hidKakunin<%=xIdx%>" name="hidKakunin" value="<%=apKintaiData(3,xIdx)%>">
			    <%'検索条件：日跨・ｴﾗｰ・応援先不明ﾃﾞｰﾀ %>
			    <% If apintrdoKensaku = "2" Or apintrdoKensaku = "3" Or apintrdoKensaku = "4" Then %>
			    <!-- 年月日-->
				    <td class="cell_center <%=xBackColor%>"><%=apKintaiData(10,xIdx)%></td>
			<!-- 曜日-->
				    <td class="cell_center <%=xBackColor%>"><span class="<%=apKintaiData(12,xIdx)%>"><%=apKintaiData(11,xIdx)%></span></td>
				<% End If %>
				<% '検索条件：年月日・日跨・ｴﾗｰ %>
                <% If apintrdoKensaku <> "1" Then %>
			<!-- 従業員CD -->
				    <td class="cell_right <%=xBackColor%>">
					<%=apKintaiData(7,xIdx)%>
				    </td>
			<!-- 氏名 -->
				    <td class="cell_left <%=xBackColor%>">
				    <%If apintrdoKensaku = "0" Then %>
					    <span class="forLinkText" onclick="asLinkClick(0,<%=xIdx%>)"><%=apKintaiData(8,xIdx)%></span>
				    <%Else%>
					    <%=apKintaiData(8,xIdx)%>
				    <%End If%>
				    </td>
				<!-- 社員区分 -->
				    <td class="cell_center <%=xBackColor%>">
					<input type="hidden" id="hidSyainKbn<%=xIdx%>" name="hidSyainKbn" value="<%=apKintaiData(9,xIdx)%>"><%=apKintaiData(9,xIdx)%>
				    </td>
				<% End If
				'検索条件：従業員
				   If apintrdoKensaku = "1" Then%>
			<!-- 年月日-->
				<td class="cell_right <%=xBackColor%>">
					<span class="forLinkText" onclick="asLinkClick(1,<%=xIdx%>)"><%=CLng(Right(apKintaiData(10,xIdx),2))%></span>
				</td>
			<!-- 曜日-->
				<td class="cell_center <%=xBackColor%>">
					<span class="<%=apKintaiData(12,xIdx)%>"><%=apKintaiData(11,xIdx)%></span>
				</td>
				<% End If%>
	
			<!-- 勤務区分 -->
				<td class="cell_center <%=xBackColor%>">
					<select id="idKinmuKbn<%=xIdx%>" name="selKinmuKbn" style="width:80px" onchange="afSaikeisan(<%=xIdx%>);" <%=xControl3%>>
					    <%'FC企業の参照必要無 または FC企業の参照必要有でFC企業が存在しない場合%>
					    <%If CLng(apKintaiData(6,xIdx)) = 0 Then%>
							<%For xKinmuKbnIdx = 0 To Ubound(apKinmuKbnM,2)%>
							<option value="<%=apKinmuKbnM(1,xKinmuKbnIdx)%><%=apKinmuKbnM(3,xKinmuKbnIdx)%>" <%If CLng(apKinmuKbnM(1,xKinmuKbnIdx))=CLng(apKintaiData(15,xIdx)) Then Response.Write("selected") End If%>><%=apKinmuKbnM(1,xKinmuKbnIdx)%>:<%=apKinmuKbnM(2,xKinmuKbnIdx)%></option>
							<%Next%>
						<%Else%>
							<%For xKinmuKbnIdx = 0 To Ubound(apKinmuKbnMFc,2)%>
								<%If CLng(apKinmuKbnMFc(0,xKinmuKbnIdx)) = 0 Or CLng(apKinmuKbnMFc(0,xKinmuKbnIdx)) = CLng(apKintaiData(5,xIdx)) Then%>
								<option  value="<%=apKinmuKbnMFc(1,xKinmuKbnIdx)%><%=apKinmuKbnMFc(3,xKinmuKbnIdx)%>" <%If CLng(apKinmuKbnMFc(1,xKinmuKbnIdx))=CLng(apKintaiData(15,xIdx)) Then Response.Write("selected") End If%>><%=apKinmuKbnMFc(1,xKinmuKbnIdx)%>:<%=apKinmuKbnMFc(2,xKinmuKbnIdx)%></option>
								<%End If%>
							<%Next%>
						<%End If%>
					</select>
					<input type="hidden" id="hidselKinmuKbn<%=xIdx%>" name="hidselKinmuKbn">
					<input type="hidden" id="hidSyubetu<%=xIdx%>"     name="hidSyubetu" value=<%=CLng(apKintaiData(16,xIdx))%>>
				</td>
			<!-- 出勤 -->
				<td class="cell_center <%=xBackColor%>" cellpadding="0px">
					<div   style="<%=xControlStyle%>"><%=Trim(apKintaiData(17,xIdx))%></div>
					<input type="<%=xControl1%>" id="txtSyukkin<%=xIdx%>" name="txtSyukkin" class="txtNum5 txt_left" maxlength="5"
					       onfocus="this.focus();if(hidLine.value!=<%=xIdx%>){afSaikeisan(hidLine.value);}"
					       onblur="if(cfValidateIsTime2(this,<%=apKintaiData(40,xIdx)%>,<%=KIRIAGE%>)){afKbnSet(<%=xIdx%>);afSaikeisan(<%=xIdx%>);hidLine.value=<%=xIdx%>}"
					       value="<%=Trim(apKintaiData(17,xIdx))%>">
				</td>
			<!-- 退勤 -->
				<td class="cell_center <%=xBackColor%>">
					<div style="<%=xControlStyle%>"><%=Trim(apKintaiData(18,xIdx))%></div>
					<input type="<%=xControl1%>" id="txtTaikin<%=xIdx%>" name="txtTaikin" class="txtNum5 txt_left" maxlength="5"
					       onfocus="this.focus();if(hidLine.value!=<%=xIdx%>){afSaikeisan(hidLine.value);}"
					       onblur="if(cfValidateIsTime2(this,<%=apKintaiData(64,xIdx)%>,<%=KIRISUTE%>)){afKbnSet(<%=xIdx%>);afSaikeisan(<%=xIdx%>);hidLine.value=<%=xIdx%>}" 
					       value="<%=apKintaiData(18,xIdx)%>">
				</td>
			<!-- 休憩1開始 -->
				<td class="cell_center <%=xBackColor%>">
				    <div   style="<%=xControlStyle%>"><%=Trim(apKintaiData(19,xIdx))%></div>
					<input type="<%=xControl1%>" id="txtRest1S_<%=xIdx%>" name="txtRest1S" class="txtNum5 txt_left"  maxlength="5"
						   onfocus="this.focus();if(hidLine.value!=<%=xIdx%>){afSaikeisan(hidLine.value);}"
					       onblur="if(cfValidateIsTime2(this,<%=apKintaiData(41,xIdx)%>,<%=KIRISUTE%>)){hidLine.value=<%=xIdx%>;}"
					       value="<%=apKintaiData(19,xIdx)%>">			
				</td>
			<!-- 休憩1終了 -->
				<td class="cell_center <%=xBackColor%>">
					<div   style="<%=xControlStyle%>"><%=Trim(apKintaiData(20,xIdx))%></div>
					<input type="<%=xControl1%>" id="txtRest1E_<%=xIdx%>" name="txtRest1E" class="txtNum5 txt_left" maxlength="5"
					       onfocus="this.focus();if(hidLine.value!=<%=xIdx%>){afSaikeisan(hidLine.value);}"
					       onblur="if(cfValidateIsTime2(this,<%=apKintaiData(41,xIdx)%>,<%=KIRIAGE%>)){hidLine.value=<%=xIdx%>;}" 
					       value="<%=apKintaiData(20,xIdx)%>">
				</td>
			<!-- 休憩2開始 -->
				<td class="cell_center <%=xBackColor%>">
				    <div   style="<%=xControlStyle%>"><%=Trim(apKintaiData(21,xIdx))%></div>
					<input type="<%=xControl1%>" id="txtRest2S_<%=xIdx%>" name="txtRest2S" class="txtNum5 txt_left" maxlength="5"
					       onfocus="this.focus();if(hidLine.value!=<%=xIdx%>){afSaikeisan(hidLine.value);}"
					       onblur="if(cfValidateIsTime2(this,<%=apKintaiData(41,xIdx)%>,<%=KIRISUTE%>)){hidLine.value=<%=xIdx%>;}"
					       value ="<%=apKintaiData(21,xIdx)%>">
				</td>
			<!-- 休憩2終了 -->
				<td class="cell_center <%=xBackColor%>" >
				    <div   style="<%=xControlStyle%>"><%=Trim(apKintaiData(22,xIdx))%></div>
					<input type="<%=xControl1%>" id="txtRest2E_<%=xIdx%>" name="txtRest2E" class="txtNum5 txt_left" maxlength="5" 
					       onfocus="this.focus();if(hidLine.value!=<%=xIdx%>){afSaikeisan(hidLine.value);}"
					       onblur="if(cfValidateIsTime2(this,<%=apKintaiData(41,xIdx)%>,<%=KIRIAGE%>)){hidLine.value=<%=xIdx%>;}" 
					       value="<%=apKintaiData(22,xIdx)%>">
				</td>
			<!-- 休憩3開始 -->
				<td class="cell_center <%=xBackColor%>">
				    <div   style="<%=xControlStyle%>"><%=Trim(apKintaiData(23,xIdx))%></div>
					<input type="<%=xControl1%>" id="txtRest3S_<%=xIdx%>" name="txtRest3S" class="txtNum5 txt_left" maxlength="5" 
					       onfocus="this.focus();if(hidLine.value!=<%=xIdx%>){afSaikeisan(hidLine.value);}"
					       onblur="if(cfValidateIsTime2(this,<%=apKintaiData(41,xIdx)%>,<%=KIRISUTE%>)){hidLine.value=<%=xIdx%>;}"
					       value="<%=apKintaiData(23,xIdx)%>">
				</td>
			<!-- 休憩3終了 -->
				<td class="cell_center <%=xBackColor%>">
				    <div   style="<%=xControlStyle%>"><%=Trim(apKintaiData(24,xIdx))%></div>
					<input type="<%=xControl1%>" id="txtRest3E_<%=xIdx%>" name="txtRest3E" class="txtNum5 txt_left" maxlength="5" 
					       onfocus="this.focus();if(hidLine.value!=<%=xIdx%>){afSaikeisan(hidLine.value);}"
					       onblur="if(cfValidateIsTime2(this,<%=apKintaiData(41,xIdx)%>,<%=KIRIAGE%>)){hidLine.value=<%=xIdx%>;}" 
					       value="<%=apKintaiData(24,xIdx)%>">
				</td>
				
			<!-- 単価時間1 -->
				<td class="cell_right <%=xBackColor%>" id="idTanka1<%=xIdx%>">
				<%If apKintaiData(26,xIdx) =0 Then%>	
					&nbsp;
				<%Else%>
                    <%= afDecimalOrSexagesimal(apKintaiData(26,xIdx), apKintaiData(65,xIdx)) %>
				<%End If%>
				</td>
			<!-- 単価時間2 -->	
				<td class="cell_right <%=xBackColor%>" id="idTanka2<%=xIdx%>">
				<%If apKintaiData(27,xIdx) =0 Then%>	
					&nbsp;
				<%Else%>
                    <%= afDecimalOrSexagesimal(apKintaiData(27,xIdx), apKintaiData(65,xIdx)) %>
				<%End If%>
				</td>
			<!-- 単価時間3 -->
				<td class="cell_right <%=xBackColor%>" id="idTanka3<%=xIdx%>">
				<%If apKintaiData(28,xIdx) =0 Then%>	
					&nbsp;
				<%Else%>
                    <%= afDecimalOrSexagesimal(apKintaiData(28,xIdx), apKintaiData(65,xIdx)) %>
				<%End If%>
				</td>
			<!-- 単価時間4 -->	
				<td class="cell_right <%=xBackColor%>" id="idTanka4<%=xIdx%>">
				<%If apKintaiData(29,xIdx) =0 Then%>	
					&nbsp;
				<%Else%>
                    <%= afDecimalOrSexagesimal(apKintaiData(29,xIdx), apKintaiData(65,xIdx)) %>
				<%End If%>
				</td>
			<!-- 実労働時間 -->
				<td class="cell_right <%=xBackColor%>" id="idJitudo<%=xIdx%>">
				<%If apKintaiData(25,xIdx) =0 Then%>
					&nbsp;
				<%Else%>
                    <%= afDecimalOrSexagesimal(apKintaiData(25,xIdx), apKintaiData(65,xIdx)) %>
				<%End If%>
				</td>
			<!-- カウント単価 -->		
				<%Dim xCntIdx %>
				<%For xCntIdx = 1 To 3%>
					<td class="cell_center <%=xBackColor%>">
					    <div   style="<%=xControlStyle%>"><%If apKintaiData(29 + xCntIdx,xIdx)="0" then%>&nbsp;<%Else%><%=apKintaiData(29 + xCntIdx,xIdx)%><%End If%></div>
						<input type="<%=xControl1%>" id="txtCnt<%=xCntIdx%>_<%=xIdx%>" name="txtCnt<%=xCntIdx%>" class="txtNum2" 
						value=<%If apKintaiData(29 + xCntIdx,xIdx)="0" then%>""<%Else%>"<%=apKintaiData(29 + xCntIdx,xIdx)%>"<%End If%>
						maxlength="2" onfocus="this.focus();" onblur = "afChkCnt(this,<%=xCntIdx%>,<%=xIdx%>);" onchange=";">
						<input type="hidden" name="hidCnt<%=xCntIdx%>" 
						value=<%If apKintaiData(29 + xCntIdx,xIdx)="0" then%>"0"<%Else%>"<%=apKintaiData(29 + xCntIdx,xIdx)%>"<%End If%>>
						<input type="hidden" id="hidCntB<%=xCntIdx%>_<%=xIdx%>" name="hidCntB<%=xCntIdx%>_<%=xIdx%>" value="<%=Clng(apKintaiData(29 + xCntIdx,xIdx))%>">	
					</td>
				<%Next%>
			<!-- 応援 -->
				<td class="cell_center <%=xBackColor%>" id = "back<%=xIdx%>">
				<%If CLng(apKintaiData(43,xIdx))= 0 Or (CLng(apKintaiData(43,xIdx)) = 1 And CLng(apKintaiData(45,xIdx)) = 1) Then %>		
					&nbsp;
				<%ElseIf CLng(apKintaiData(43,xIdx))= 1 Then %>
					<label id="imgOuen_<%=xIdx%>" onclick="asjOpenOuenNyuryoku(<%=xIdx %>)" class="forLinkOune font_blue"><img src="<%=G_CON_IMG_BTN_ARROW_DOUBLE%>"/></label>
				<%Else%>
					<label id="imgOuen_<%=xIdx%>" onclick="asjOpenOuenNyuryoku(<%=xIdx %>)" class="forLinkOune font_blue">有</label>
				<%End If%>
                <% If CLng(apKintaiData(66,xIdx)) = 1 Then %>
                    ※
				<%End If%>
				</td>
			<!-- 隠し項目 -->
			    <input type="hidden" id="hidFcKigyoCD<%=xIdx%>"           name="hidFcKigyoCD"        value="<%=apKintaiData(5,xIdx)%>">
				<input type="hidden" id="hidFcFlg<%=xIdx%>"               name="hidFcFlg"            value="<%=apKintaiData(6,xIdx)%>">
			    <input type="hidden" id="hidSyainCd<%=xIdx%>"             name="hidSyainCd"          value="<%=apKintaiData(7,xIdx)%>">
				<input type="hidden" id="hidSyainKbn<%=xIdx%>"            name="hidSyainKbn"         value="<%=apKintaiData(9,xIdx)%>">
				<input type="hidden" id="hidYMD<%=xIdx%>"                 name="hidYMD"              value="<%=apKintaiData(10,xIdx)%>">
				<input type="hidden" id="hidShainTenpo<%=xIdx%>"          name="hidShainTenpo"       value="<%=apKintaiData(13,xIdx)%>">
				<input type="hidden" id="hidShainBusyo<%=xIdx%>"          name="hidShainBusyo"       value="<%=apKintaiData(14,xIdx)%>">
				<input type="hidden" id="hidJikanHyojiHouhou<%=xIdx%>"    name="hidJikanHyojiHouhou" value="<%=apKintaiData(65,xIdx)%>">
			<!-- B_勤怠F.単価1～単価4時間/休憩1～休憩3時間 -->
				<input type="hidden" id="hidWork<%=xIdx%>"  name="hidWork"  value="<%=apKintaiData(25,xIdx)%>">
				<input type="hidden" id="hidTan1<%=xIdx%>"  name="hidTan1"  value="<%=apKintaiData(26,xIdx)%>">
				<input type="hidden" id="hidTan2<%=xIdx%>"  name="hidTan2"  value="<%=apKintaiData(27,xIdx)%>">
				<input type="hidden" id="hidTan3<%=xIdx%>"  name="hidTan3"  value="<%=apKintaiData(28,xIdx)%>">
				<input type="hidden" id="hidTan4<%=xIdx%>"  name="hidTan4"  value="<%=apKintaiData(29,xIdx)%>">
		        <input type="hidden" id="hidRest1<%=xIdx%>" name="hidRest1" value="<%=apKintaiData(33,xIdx)%>">
				<input type="hidden" id="hidRest2<%=xIdx%>" name="hidRest2" value="<%=apKintaiData(34,xIdx)%>">
				<input type="hidden" id="hidRest3<%=xIdx%>" name="hidRest3" value="<%=apKintaiData(35,xIdx)%>">
			<!-- B_勤怠F.単価1～単価4時間/休憩1～休憩3時間 少数点4桁 -->
				<input type="hidden" id="hidTanFull1<%=xIdx%>"  name="hidTanFull1"  value="<%=apKintaiData(26,xIdx)%>">
				<input type="hidden" id="hidTanFull2<%=xIdx%>"  name="hidTanFull2"  value="<%=apKintaiData(27,xIdx)%>">
				<input type="hidden" id="hidTanFull3<%=xIdx%>"  name="hidTanFull3"  value="<%=apKintaiData(28,xIdx)%>">
				<input type="hidden" id="hidTanFull4<%=xIdx%>"  name="hidTanFull4"  value="<%=apKintaiData(29,xIdx)%>">
				<input type="hidden" id="hidRestFull1<%=xIdx%>" name="hidRestFull1" value="<%=apKintaiData(33,xIdx)%>">
				<input type="hidden" id="hidRestFull2<%=xIdx%>" name="hidRestFull2" value="<%=apKintaiData(34,xIdx)%>">
				<input type="hidden" id="hidRestFull3<%=xIdx%>" name="hidRestFull3" value="<%=apKintaiData(35,xIdx)%>">
				
				<input type="hidden" id="hidRndSyukkin<%=xIdx%>"  name="hidRndSyukkin"  value="<%=apKintaiData(40,xIdx)%>">
				<input type="hidden" id="hidRndRest<%=xIdx%>"     name="hidRndRest"     value="<%=apKintaiData(41,xIdx)%>">
				<input type="hidden" id="hidKirikaeTime<%=xIdx%>" name="hidKirikaeTime" value="<%=apKintaiData(42,xIdx)%>">
				<input type="hidden" id="hidShift<%=xIdx%>"       name="hidShift"       value="<%=apKintaiData(44,xIdx)%>">
				<input type="hidden" id="hidControl<%=xIdx%>"     name="hidControl"     value="<%=apKintaiData(45,xIdx)%>">
				<input type="hidden" id="hidDakokusai<%=xIdx%>"   name="hidDakokusai"   value="<%=apKintaiData(46,xIdx)%>">
				<input type="hidden" id="hidError<%=xIdx%>"       name="hidError"       value="<%=apKintaiData(47,xIdx)%>">
				<input type="hidden" id="hidOuensya<%=xIdx%>"     name="hidOuensya"     value="<%=apKintaiData(48,xIdx)%>">
				<input type="hidden" id="hidRndTaikin<%=xIdx%>"   name="hidRndTaikin"   value="<%=apKintaiData(64,xIdx)%>">
				<input type="hidden" id="hidDispFlg<%=xIdx%>"     name="hidDispFlg"     value="<%=xDispFlg%>">
				
				<% '単価時間１～４の最小時間が設定されたｲﾝﾃﾞｯｸｽを取得
				apintTankaIdx_min = 1
				For apintCntIdx = 1 To 3
					If apKintaiData(35 + apintCntIdx + 1,xIdx) <> "" And apKintaiData(35 + apintCntIdx,xIdx) > apKintaiData(35 + apintCntIdx + 1,xIdx) Then
						apintTankaIdx_min = apintCntIdx + 1
						Exit for
					End if
				Next 
				apintCntIdx = apintTankaIdx_min
	
				'変数の初期化
				For apintIdx2 = 1 To 4
					apTankaTimeIdx(apintIdx2) = "0"
					apTankaTime(apintIdx2) = ""
				Next 
	
				'単価時間1～4を昇順に並び替える
				apintIdx3 = 0
				For apintIdx2 = 1 To 4
					'単価時間が設定されている時
					If apKintaiData( 35 + apintCntIdx,xIdx) <> "" Then
						'ｶｳﾝﾄUp
						apintIdx3 = apintIdx3 + 1				
						apTankaTimeIdx(apintIdx3) = apintCntIdx
						apTankaTime(apintIdx3) = apKintaiData(35 + apintCntIdx,xIdx)
					End if 
					If apintCntIdx = 4 Then
						apintCntIdx = 1
					Else
						apintCntIdx = apintCntIdx + 1
					End if
				Next
	
				For apintCntIdx = 1 To 4 
				%>
					<!-- 単価1～単価4時間時間設定 -->  
					<input type="hidden" id="hidTime<%=apintCntIdx%><%=xIdx%>"    name="hidTime<%=apintCntIdx%>"    value="<%=apTankaTime(apintCntIdx)%>">			
					<input type="hidden" id="hidTimeIdx<%=apintCntIdx%><%=xIdx%>" name="hidTimeIdx<%=apintCntIdx%>" value="<%=apTankaTimeIdx(apintCntIdx)%>">
				<% 
				Next %>
				</tr>
				<%
				Call asMakeHtml_MeisaiSubTitle(xIdx,xBackColor)
				%>
		<%Next%>
				
		<input type="hidden" id="hidSessionId"  name="hidSessionId"  value = "<%=apSessionId%>">
		<input type="hidden" id="hidCreateDate" name="hidCreateDate" value = "<%=apCreateDate%>">
		<input type="hidden" id="hidDataCnt"    name="hidDataCnt"    value = "<%=apKintaiDataCnt%>">
		<input type="hidden" name="hidPhase">
		<input type="hidden" id="hidLine"       name="hidLine">		
	
	<!-- 画面遷移ﾘﾝｸ押下用 -->		
		<input type="hidden"                      name="hidLink">
		<input type="hidden" id="hidLinkYMD"      name="hidLinkYMD">
		<input type="hidden" id="hidLinkKigyoCD"  name="hidLinkKigyoCD">
		<input type="hidden" id="hidLinkSyainKbn" name="hidLinkSyainKbn">
		
	<!-- 検索条件 -->
		<input type="hidden" name="hidrdoKensaku"      value = "<%=apintrdoKensaku%>">
		<input type="hidden" name="hidrdoKintai"       value = "<%=apintrdoKintai%>">
		<input type="hidden" name="hidrdoOuen"         value = "<%=apintrdoOuen%>">
		<input type="hidden" name="hidKensakuYMD"      value = "<%=apstrKensakuYMD%>">
		<input type="hidden" name="hidKensakuYMD_To"   value = "<%=apstrKensakuYMD_To%>">
		<input type="hidden" id="selKigyo"        name="selKigyo"      value = "<%=aplngKigyoCd%>">
		<input type="hidden" id="selTenpo"        name="selTenpo"      value = "<%=aplngTenpoIndex%>">
		<input type="hidden" id="hidTenpo"        name="hidTenpo"      value = "<%=aplngTenpoCd%>">
		<input type="hidden" id="selBusho"        name="selBusho"      value = "<%=aplngBusyoCd%>">
		<input type="hidden" id="hidSyainCd"      name="txtSyainCd"    value = "<%=aplngSyainCd%>">
	    <input type="hidden" name="hidrdoShainKbn"                     value = "<%=apintShainKbn%>">

	<!-- 画面遷移用 -->		
		<input type="hidden" name="hidBackUrl"    value = "<%= apstrBackUrl %>">
		<input type="hidden" name="hidBackInfo"   value = "<%= Request("hidBackInfo") %>">
		<input type="hidden" name="hidBackPhase"  value = "1">
	</tbody>
	<!-- 応援入力画面 -->
	<div id="divOuenNyuryoku" class="PopupWrapper divOuenNyuryoku" style="top:40px;"></div>
	<!-- ﾍｯﾀﾞｰ用応援人数取得 -->  
	<div id="divWorkOuenCnt"></div>
	<!-- ｼﾌﾄ用ｼﾌﾄﾃﾞｰﾀ取得 --> 
	<div id="divWorkShift"></div>
 
<%
	'ｾｯｼｮﾝﾁｪｯｸ用hidden項目
	Call csSessionCheck_hiddenHtml()

End Sub
%>
<%
Function afDecimalOrSexagesimal(ByVal vDecimalTime, ByVal vTimeDisplayMethod)
'************************************************************************
'*  関数名　　    : Function afGetConvertDatal() 
'*  機能概要　    : 10進数または60進数に変換した値を取得
'*  引数　　　    : vData:変換する値
'*  引数　　　    : vTimeDisp:時間表示単位(IN)
'*  戻り値　　    : 10進数または60進数で変換された値
'*  備考　　　    :
'*  更新履歴　　  : Rev 15.9.1 【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'************************************************************************
Dim xValue

    If CLng(vTimeDisplayMethod) = P_CON_JIKAN_HYOUKI_60 Then
        afDecimalOrSexagesimal = cfConvertDecimalToSexagesimal(vDecimalTime)
    Else
        afDecimalOrSexagesimal = FormatNumber(vDecimalTime,2,-1,0,-1)
    End If

End Function
%>
