<!-- Revision 12.8.10 errmsg_mobile -->
<%
'************************************************************************
'*	モジュール名	: errmsg_mobile.asp
'*	機能概要		: 携帯用メッセージ表示
'*	備考			:
'*	更新履歴		: 2009/02/04 Rev 9.2.4 新規作成  by 大庭
'*					: Rev 12.2.27 エラー画面からログオン画面へ遷移できない不具合を修正 by 田坂
'*					: Rev 12.2.28 金額チェックの桁数を10桁→8桁に修正 by 田坂
'*					: Rev 12.6.25 【案件No.369】メッセージ227追加 by 吉村
'*					: Rev 12.7.25 メッセージ305追加 by 神田
'*					: Rev 12.8.10 メッセージ401～403追加 by 佐藤
'*					: Rev 12.8.24 メッセージ404～405追加 by 江崎
'************************************************************************

'ｴﾗｰﾒｯｾｰｼﾞ取得
function cfGetErrMessage(intMsgCD)
'************************************************************************
'*	関数名		: function cfErrHTML()
'*	機能概要	: メッセージ取得
'*	引数		: intMsgCD     ：メッセージCD
'*	戻り値		: メッセージ文字列
'*	備考		: 
'*	更新履歴	: 2009/02/04 Rev 9.2.4 新規作成  by 大庭
'*				: Rev 11.7.15 ﾏｽﾀ存在のﾒｯｾｰｼﾞ追加  by 神田 
'*				: Rev 12.2.28 金額チェックの桁数を10桁→8桁に修正 by 田坂
'*				: Rev 12.6.25 【案件No.369】メッセージ227追加 by 吉村
'*				: Rev 12.8.10 メッセージ401～403追加 by 佐藤
'************************************************************************
	select case intMsgCD
	case 0
		cfGetErrMessage=""
	'1～20：ﾛｸﾞｵﾝ処理系のｴﾗｰ	
	case 1
		cfGetErrMessage="企業ｺｰﾄﾞを入力してください"	
	case 2
		cfGetErrMessage="会員ｺｰﾄﾞを入力してください"
	case 3
		cfGetErrMessage="ﾊﾟｽﾜｰﾄﾞを入力してください"
	case 4
		cfGetErrMessage="ﾛｸﾞｲﾝ処理に失敗しました"
	case 5
		cfGetErrMessage="入力された企業ｺｰﾄﾞまたは会員ｺｰﾄﾞに誤りがあります"	
	case 6
		cfGetErrMessage="ﾊﾟｽﾜｰﾄﾞが違います"
	case 7
		cfGetErrMessage="入力された企業ｺｰﾄﾞ･会員ｺｰﾄﾞではﾛｸﾞｵﾝできません"	
	case 8
		cfGetErrMessage="ﾛｸﾞｵﾝ処理が行われていません"	
	case 9
		cfGetErrMessage="ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ（管理者に問い合わせてください）"	
	case 10
		cfGetErrMessage=""
	case 11
		cfGetErrMessage="URL不正のため、ページを表示できません"	
		
	'21～30：ﾒﾆｭｰ系のｴﾗｰ
	case 21
		cfGetErrMessage="表示できるﾒﾆｭｰがありません（管理者に問い合わせてください）"
	case 22
		cfGetErrMessage="携帯発注ｺﾝﾄﾛｰﾙﾏｽﾀが設定されていません（管理者に問い合わせてください）"		
	case 98
		cfGetErrMessage="ｾｯｼｮﾝがﾀｲﾑｱｳﾄになりました（再度ﾛｸﾞｵﾝしてください）"	
	case 99
		cfGetErrMessage="ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ（管理者に問い合わせてください）"	
	'101～110：お知らせ系のｴﾗｰ
	case 101
		cfGetErrMessage="お知らせﾀｲﾄﾙが選択されていません。"	
	case 102
		cfGetErrMessage="表示できるお知らせが存在しません。"
	'201～299：発注系のｴﾗｰ
	case 201
		cfGetErrMessage="納品日が正しくありません"
	case 202
		cfGetErrMessage="過去日付は指定できません"
	case 203
		cfGetErrMessage="納品日が店休日指定されています"
	case 204
		cfGetErrMessage="部門を指定してください"
	case 205
		cfGetErrMessage="指定の部門では使用できない発注分類です"
	case 206
		cfGetErrMessage="指定の仕入先では使用できない発注分類です"		
	case 207
		cfGetErrMessage="!!当納品日では発注できない食材が存在します"	
	case 208
		cfGetErrMessage="食材ｺｰﾄﾞを1つ以上入力してください"
	case 209
		cfGetErrMessage="食材ｺｰﾄﾞは半角英数字で入力してください"
	case 210
		cfGetErrMessage="食材ｺｰﾄﾞは13桁以内で入力してください"	
	case 211
		cfGetErrMessage="発注ﾃﾞｰﾀを確かに更新しました"	
	case 212
		cfGetErrMessage="更新するﾃﾞｰﾀがありませんでした"	
	case 213
		cfGetErrMessage="発注更新処理に失敗しました"											
	case 214
		cfGetErrMessage="他ﾕｰｻﾞからの更新がありました<br>条件指定からやり直してください"	
	case 215
		cfGetErrMessage="締時間をまたいで入力されたので更新できませんでした"	
	case 216
		cfGetErrMessage="食材は既に締められています<br>条件指定からやり直してください"	
	case 217
		cfGetErrMessage="検索ﾃﾞｰﾀはありませんでした<br>条件指定からやり直してください"	
	case 218
		cfGetErrMessage="件以上ﾋｯﾄしました 検索条件を変更してください"		
	case 219
		cfGetErrMessage="の数量は数値で入力してください"
	case 220
		cfGetErrMessage="の数量は整数6桁小数1桁以内で入力してください"	
	case 221
		cfGetErrMessage="の数量にﾏｲﾅｽは入力できません"					
	case 222
		cfGetErrMessage="の金額が8桁を超えています"
	case 223
		cfGetErrMessage="更新が終了しました<br>締時間をまたいで入力したので以下の仕入先は更新できませんでした"
	case 224
		cfGetErrMessage="検索ﾃﾞｰﾀはありませんでした"
	case 225
		cfGetErrMessage="ﾍﾟｰｼﾞ数は数値で入力してください"
	case 226
		cfGetErrMessage="指定したﾍﾟｰｼﾞは存在しません"			
	case 227
		cfGetErrMessage="表示内容が数量の場合、選択された出力順を出力することは出来ません"
	case 299
		cfGetErrMessage="更新処理に失敗しました"		
			
	'301～399：ﾏｽﾀ系のｴﾗｰ
	case 301
		cfGetErrMessage="お知らせﾀｲﾄﾙが選択されていません"	
	case 302
		cfGetErrMessage="企業マスタに必要なデータが存在しませんでした"
	case 303
		cfGetErrMessage="店舗マスタに必要なデータが存在しませんでした"
	case 304
		cfGetErrMessage="売上基本マスタに必要なデータが存在しませんでした"
	case 305
		cfGetErrMessage="勤怠基本マスタに必要なデータが存在しませんでした"

	case 310
		cfGetErrMessage="今日の日付以降は入力できません"
	case 311
		cfGetErrMessage="日付の設定が誤っています"
	case 312
		cfGetErrMessage="削除しました"
	case 319
		cfGetErrMessage="入力内容は､正常に更新されました"
	case 320
		cfGetErrMessage="該当ﾃﾞｰﾀがありませんでした"

	case 321
		cfGetErrMessage="桁以内で入力してください"
				
	'401～499：ｼﾌﾄ系のｴﾗｰ
	case 401
		cfGetErrMessage="従業員CDは数値を入力してください"
	case 402
		cfGetErrMessage="従業員CDを入力してください"
	case 403
		cfGetErrMessage="店舗部署絞込ボタンを押して、正しい企業と店舗を選択して下さい"
	case 404
		cfGetErrMessage="従業員CDにﾏｲﾅｽは入力できません"
	case 405
		cfGetErrMessage="従業員CDに小数は入力できません"
	
					
	case 999
		cfGetErrMessage="ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ（管理者に問い合わせてください）"	
	end select
end function
%>

<%
'ｴﾗｰﾍﾟｰｼﾞを表示
function cfErrHTML(intMsgCD,intFlg)
'************************************************************************
'*  関数名    : function cfErrHTML()
'*  機能概要  : エラーHTML
'*  引数      : intMsgCD     ：メッセージCD
'*            : intFlg       ：遷移元階層判定用（0:ﾛｸﾞｲﾝ  1:ﾒﾆｭｰ  2:その他画面）
'*  戻り値    : なし
'*  備考      : 
'*  更新履歴  : 2009/02/04 Rev 9.2.4 新規作成  by 大庭
'*            : Rev 12.2.27 エラー画面からログオン画面へ遷移できない不具合を修正 by 田坂
'************************************************************************
Dim xPrmMenu
Dim xValue
%>
<br><center><h1><font color=red><%=cfGetErrMessage(intMsgCD)%></font></h1></center><br><br>

<% if intMsgCD < 100 then 'ﾛｸﾞｵﾝ画面へ%>
	<% select case cstr(intFlg) %>
	<% case "0" %>
	<FORM action="login.asp" name="frmErr" method=GET>
	<% case "1" %>
	<FORM action="../../portal_mobile/login.asp" name="frmErr" method=GET>
	<% case else %>
	<FORM action="../../../portal_mobile/login.asp" name="frmErr" method=GET>
	<% end select %>
	<center><input type=submit value=" ﾛｸﾞｵﾝ画面へ "></center>
	</FORM>
<% else %>
	<% select case cstr(intFlg) 'メニュー画面へ%>
	<% case "0" %>
	<FORM action="login.asp" name="frmErr" method=GET>	
	<% case "1" %>
	<FORM action="../../portal_mobile/login.asp" name="frmErr" method=GET>
	<% case else %>
	<FORM action="../../../portal_mobile/login.asp" name="frmErr" method=GET>
	<% end select %>
	<center><input type=submit value=" ﾒﾆｭｰ画面へ "></center>
	<input type=hidden name=hidPhase value="2">
	<input type=hidden name=hidSessionID value="<%=request("hidSessionID")%>">
	<input type=hidden name=hidWkTime value="<%=request("hidWkTime")%>">
	</FORM>
<% end if %>
</BODY>
</HTML>
<%
end function
%>

