/**
 * knowledgeData.gs
 * ナレッジベースの初期データ投入関数
 * 一度実行してデータを投入した後は、スプレッドシート上で直接編集・追加可能
 */

/**
 * ナレッジベース全体のデータを投入する（メニューから呼び出し可能）
 */
function populateKnowledgeData() {
  var ui = SpreadsheetApp.getUi();
  var confirm = ui.alert(
    'ナレッジデータ投入',
    'ナレッジベースの4シートに初期データを投入します。\n'
    + '既存データがある場合は上書きされます。\n\n'
    + '続行しますか？',
    ui.ButtonSet.YES_NO
  );
  if (confirm !== ui.Button.YES) return;

  var ss = SpreadsheetApp.getActiveSpreadsheet();

  populateFAQ(ss);
  populateStudentSite(ss);
  populateSLS(ss);
  populateOps(ss);

  // キャッシュをクリア
  clearKnowledgeCache();

  ui.alert(
    'ナレッジデータの投入が完了しました。\n\n'
    + '各シートの内容を確認し、必要に応じて編集してください。\n'
    + '編集後は「ナレッジベースを再読み込み」を実行してください。'
  );
}

// ===================================================================
// FAQ データ投入
// ===================================================================

function populateFAQ(ss) {
  var sheet = ss.getSheetByName(SHEET_NAMES.KB_FAQ);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAMES.KB_FAQ);
  }
  sheet.clear();

  var header = ['ID', 'カテゴリ', '質問', '回答', '関連コース名', '関連リンク'];

  // [ID, カテゴリ, 質問, 回答, 関連コース名, 関連リンク]
  var data = [
    // === 学習・PC環境 ===
    ['KB-01', '学習・PC環境', 'パソコンはMacとWindowsどちらが推奨ですか？',
     'ビジネスに必要なスペックがあればどちらでも構いませんが、Macを推奨しています。アドネス社でも95%がMacを使用しています。MacBookであれば基本的に何でも大丈夫で、動画編集以外はMacBook Airの最低スペックでも問題ありません。',
     '', ''],
    ['KB-02', '学習・PC環境', 'スマートフォンだけでコースを進められますか？',
     'スマートフォンでも学習可能ですが、PC受講を推奨しています。PCがない場合は、クラウドワークス等で2-3万円程度稼いだ後、中古PCを購入することを推奨します。スマホ学習の場合は「Instagram運用代行」コースが適しています。',
     'Instagram運用代行', ''],
    ['KB-03', '学習・PC環境', 'パソコンを購入する費用がない場合はどうすべき？',
     '当面はiPad・スマホを併用しながら学習を進め、クラウドワークスで2-3万円程度稼いだ時点でPC購入を推奨します。メルカリ等での不用品販売や自己アフィリエイトで購入資金を作る方法もあります。',
     '', ''],
    ['KB-04', '学習・PC環境', 'スマートフォンで動画視聴時に固まる場合の対処法は？',
     '別端末での視聴、ブラウザのcookieやキャッシュ削除、端末のデータ整理、Wi-Fi環境の改善をお試しください。改善しない場合はサポートLINEにご相談ください。',
     '', ''],
    ['KB-05', '学習・PC環境', 'Chromeでキャッシュとcookieを削除する際の注意点は？',
     'ログイン情報が消失する可能性があります。Chromeにパスワード保存していれば再ログインは容易ですが、保存されていない場合は事前にメモしておいてください。',
     '', ''],
    ['KB-06', '学習・PC環境', 'マインドマイスターは有料版にすべきですか？',
     '有料版への移行は推奨していません。講義で使用するプロンプトは直接AIに貼り付けて使用でき、メモやGoogleドキュメントで代用できます。他のAIツールへの投資の方が効果的です。',
     '', ''],

    // === 受講生サイト ===
    ['KB-07', '受講生サイト', '受講生サイトにログインできない場合は？',
     'ログイン画面の「お忘れですか？」または「パスワードを忘れた方はこちら」から再設定をお試しください。それでもログインできない場合はサポートLINEにお問い合わせください。',
     '', 'https://school.addness.co.jp/members/BQys60HDeOWP/home'],
    ['KB-08', '受講生サイト', '受講生サイトで419エラーが出る場合は？',
     'すべての受講生サイトページを閉じた後、指定のログインURLから再度アクセスしてください。問題が続く場合はサポートLINEにご連絡ください。',
     '', 'https://school.addness.co.jp/members/BQys60HDeOWP/home'],
    ['KB-09', '受講生サイト', 'パソコンから受講生サイトにアクセスする方法は？',
     'サポートLINEで「pc」と入力するとリッチメニューが表示されます。そこからサクセスラーニングにアクセスできます。もしくは、ウェブブラウザで「スキルプラス受講生サイト」と検索してアクセスも可能です。',
     '', ''],
    ['KB-10', '受講生サイト', 'セミナーアーカイブはいつアップロードされますか？',
     '内容により異なりますが、編集作業がある場合は1週間程度かかることがあります。リアルタイム参加もご検討ください。',
     '', ''],
    ['KB-11', '受講生サイト', 'グルコンのアーカイブは公開されますか？',
     'はい、公開されます。受講生サイトの「学習教材」の下の方にありますので、そちらからご視聴ください。',
     'スキルプラス活用マスター講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/1Dfjy8LqMDLZ'],
    ['KB-12', '受講生サイト', 'コース選択をしたい',
     'コース名をサポートLINEにお伝えいただければ、コースの追加をご案内いたします。コース選びに悩んでいる場合は、ゴール設定1on1にお越しください。',
     '', ''],

    // === サクセスラーニング ===
    ['KB-13', 'サクセスラーニング', 'サクセスラーニングにパソコンからアクセスする方法は？',
     'サポートLINEで「pc」と入力するとリッチメニューが表示されます。そこからアクセスできます。もしくは、ログインURL（https://student.success-learning.ai/login）にIDとパスワードを入力してください。',
     '', 'https://student.success-learning.ai/login'],
    ['KB-14', 'サクセスラーニング', 'サクセスラーニングでネクストアクションに進めません',
     '再読み込み、異なるブラウザの使用、またはアクションレベルスイッチ操作を試してください。それでも解決しない場合はサポートLINEへご相談ください。',
     '', ''],
    ['KB-15', 'サクセスラーニング', 'パスワードを忘れてログインできません',
     '「パスワードを忘れた場合」リンクから再設定手続きを行ってください。それでもうまくいかない場合はサポートLINEにお問い合わせください。',
     '', ''],
    ['KB-16', 'サクセスラーニング', 'アクションを完了すると元に戻せませんか？',
     'リセットする方法があります。右上にあるブラシ（掃除）のマークを押すとリセットできます。',
     '', ''],
    ['KB-17', 'サクセスラーニング', 'システムエラーが起きた場合の対処法は？',
     'まずはブラウザを切り替える、ページを再読み込みする をお試しください。それでも直らない場合は「システムエラーが起きました」とサポートLINEにご連絡ください。',
     '', ''],
    ['KB-18', 'サクセスラーニング', 'ロックがかかって次のアクションに進めない',
     '基本的にロックがかかっている状態はコースが追加されていない状態です。コースの追加が必要ですので、追加したいコース名をサポートLINEにお伝えください。',
     '', ''],
    ['KB-19', 'サクセスラーニング', 'どのようなコースが学習できますか？',
     '0→1達成コース、動画編集コース、Instagramコース、AIビジネスコース、AIエージェントコース、法人営業コース、広告運用コースなど多彩なコースが学べます。サクセスラーニングで全コースを確認できます。',
     '', ''],
    ['KB-20', 'サクセスラーニング', '「講師に質問する」機能はどこにありますか？',
     'サクセスラーニングの画面右下にある「質問する」ボタンからご利用いただけます。',
     '', ''],
    ['KB-21', 'サクセスラーニング', '講師への質問の回答にはどのくらいかかりますか？',
     '通常1〜2日以内に回答します。みかみが対応する場合は2〜3日かかることがあります。恐れ入りますが回答までお待ちいただけますと幸いです。',
     '', ''],

    // === グルコン・イベント ===
    ['KB-22', 'グルコン・イベント', 'グルコンのルールを教えてください',
     'ビデオオン推奨です。質問があれば対応しますので、お気軽にご参加ください。',
     '', ''],
    ['KB-23', 'グルコン・イベント', 'グルコンに参加する方法は？',
     'サポートLINEで届くイベント情報から、リンクをタップしてZoomに参加できます。予約不要です。また、毎日作業会からも参加できます。グルコンについてわからないことがあれば、毎日作業会のスタッフにお気軽にお声がけください。',
     '', ''],
    ['KB-24', 'グルコン・イベント', 'グルコンはどのような形式ですか？',
     'Zoomで講師1人と受講生複数人で行う質問対応会です。予約不要で、リアルタイムで質問できます。',
     '', ''],
    ['KB-25', 'グルコン・イベント', '座談会やオフ会の参加は必須ですか？',
     '必須ではありません。現在は「スキルプラス合宿」として開催しており、動画編集やAIなどのテーマで実施しています。リッチメニューの「イベント一覧」から予約可能です。',
     '', ''],
    ['KB-26', 'グルコン・イベント', 'イベントの予約方法は？',
     'リッチメニューの「イベント情報」から予約できます。',
     '', ''],
    ['KB-27', 'グルコン・イベント', 'イベントのキャンセル方法は？',
     'サポートLINEにご連絡ください。合宿についてのキャンセルは、合宿で予約したLINEにお問い合わせください。',
     '', ''],

    // === ゴール設定・1on1 ===
    ['KB-28', 'ゴール設定・1on1', 'ゴール設定1on1とは何ですか？',
     'スキルプラスの学習を効果的に進めるためのマンツーマン面談（Zoom・30分程度）です。参加必須ではありませんが、希望があればサポートLINEにご連絡ください。',
     '', ''],
    ['KB-29', 'ゴール設定・1on1', '1on1の予約をキャンセル・変更したい場合は？',
     'サポートLINEにキャンセル希望をご連絡ください。再予約リンクをお送りします。',
     '', ''],
    ['KB-30', 'ゴール設定・1on1', '自分が次に何をすればよいかわかりません',
     'まずは「ゴール設定1on1」への参加をおすすめします！スタッフと一緒に今後の進め方を整理できます。面談の予約はサポートLINEまでご連絡ください。また、サクセスラーニングで全てのコースが見れますので、興味のあるコースを選んで進めるのもOKです。',
     '', ''],

    // === 学習全般 ===
    ['KB-31', '学習全般', 'スキルアップのための効果的な学習方法は？',
     'まずはスモールスタートで、アウトプット重視で進めましょう。わからないことが出てきたら、講師質問などを活用してください。',
     '', ''],
    ['KB-32', '学習全般', 'タスクリストはどのように作成すればよいですか？',
     'SMARTの法則に基づき目標を設定し、プロセス分解・ボトルネック特定を経て、学習と実践のToDoリストを作成します。タスク管理には「Addness」がおすすめです。\n\n▼Addness: https://hp.addness.com/\n▼使い方動画: https://www.loom.com/share/8939c528755f4e4fbb7f751b0196b7ac',
     '', 'https://hp.addness.com/'],
    ['KB-33', '学習全般', '最初の月から実践は可能ですか？',
     '実践自体は可能ですが、いきなり案件に応募するのはスキルがないと厳しいです。まずは講義を視聴してスキルを身につけてから挑戦しましょう。まずはゴール設定1on1で相談していただくのがおすすめです。',
     '', ''],
    ['KB-34', '学習全般', 'なぜクラウドワークスから始めているのですか？',
     '案件数が多く、0→1達成がしやすいためです。ただし手数料が高いので、まずはクラウドワークスで0→1を達成し、その後は直接取引なども目指していきましょう。',
     'クラウドワークス講座', ''],
    ['KB-35', '学習全般', '日報とは何ですか？',
     '毎日スキルプラスに取り組む習慣を作るためのもので、進捗をスタッフに共有し、自分の振り返りにも活用できます。日報はリッチメニューから提出できます。',
     '', ''],

    // === LINE・コミュニティ ===
    ['KB-36', 'LINE・コミュニティ', 'LINEのグループやオープンチャットにはどのようなものがありますか？',
     'LINEグループはありませんが、AIエージェントと動画編集のオープンチャットコミュニティがあります。また、Discordで案件獲得コミュニティも運営していますので、ぜひご参加ください。',
     '', ''],

    // === 毎日作業会 ===
    ['KB-37', '毎日作業会', '毎日作業会とは何ですか？',
     '毎日開催しているオンライン自習室のような場です。受講生同士が一緒に作業することで、毎日の学習習慣をつけ、モチベーションを保てます。',
     '', ''],
    ['KB-38', '毎日作業会', '毎日作業会の参加方法は？',
     'リッチメニューの「毎日作業会」から参加できます。わからないことがあればサポートLINEにご連絡ください。',
     '', ''],
    ['KB-39', '毎日作業会', '毎日作業会の開催時間は？',
     '毎日11時〜22時で開催しています。',
     '', ''],

    // === クラウドワークス ===
    ['CW-01', 'クラウドワークス', 'クラウドワークスのプロフィール作成編の目的は？',
     '講座を視聴しながらプロフィールを作成し、完成したプロフィールを講師に共有いただくことで、具体的な添削指導を受けることができます。',
     'クラウドワークス講座 プロフィール作成', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/ZXWQ1vDbubLK'],
    ['CW-02', 'クラウドワークス', 'クラウドワークスの提案文の効果的な書き方は？',
     '0→1達成コースのクラウドワークス講座を視聴し、プロフィールを真似て作成してみてください。添削を受けたい場合は、サポートLINEやリッチメニューから講師添削をご利用いただけます。',
     'クラウドワークス講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/rk3fCCMRmCIE'],
    ['CW-03', 'クラウドワークス', '初心者向け案件を取るためにはどうすればいい？',
     'まずはスキルをしっかり身につけてから案件に挑戦しましょう。以下のスキルは比較的早く0→1達成しやすいです。\n・動画編集（1ヶ月程度、1日2〜3時間の学習で可能）\n・Instagram運用代行（1ヶ月程度）\n・AIチャットボット開発（2ヶ月程度、営業力も必要）',
     '', ''],
    ['CW-04', 'クラウドワークス', 'アンケートやモニター案件に取り組むべきですか？',
     '基本的にはおすすめしません。スクール勧誘などの案件も混ざっていることがあるので注意が必要です。スキルを身につけて、しっかりした案件に挑戦することをおすすめします。',
     '', ''],
    ['CW-05', 'クラウドワークス', 'アンケート案件からLINEでの副業紹介があった場合は？',
     '受けない方がいいです。スキルプラスでほとんどのスキルは学べますので、これ以上他の副業スクールにお金を払う必要はありません。',
     '', ''],
    ['CW-06', 'クラウドワークス', 'クラウドワークスでスクールへの勧誘を受けた場合は？',
     'きっぱり断りましょう。特にテスト案件などではよくあるため、評価だけもらって次の案件に進むことをおすすめします。',
     '', ''],
    ['CW-07', 'クラウドワークス', '求人詐欺に遭遇してやる気を失った場合は？',
     '大変でしたね。まずはサポートLINEにご相談ください。失敗も成長の糧と捉え、改善点を見出し、行動し続けることが成長に繋がります。一緒に次のステップを考えていきましょう。',
     '', ''],
    ['CW-08', 'クラウドワークス', 'クラウドワークスのプロフィール欄の書き方は？',
     'クラウドワークス講座を視聴し、講師のデモアカウントを徹底的にパクることで、効果的なプロフィールを作成できます。困ったらサポートLINEにご連絡ください。',
     'クラウドワークス講座 プロフィール作成', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/ZXWQ1vDbubLK'],
    ['CW-09', 'クラウドワークス', '強みやアピールになるものがない場合は？',
     'まずはスキルプラスでスキルを学びましょう。クラウドワークス講座も参考にして、実績がない場合の書き方を学び、1ヶ月ごとに実績や強みを更新していきましょう。',
     '', ''],
    ['CW-10', 'クラウドワークス', '案件獲得が思うように進まない場合は？',
     'まずはサポートLINEにご相談ください。スキルが不足している可能性もありますので、面談などで一緒に判断していきましょう。大体10件〜20件応募して1件獲得できるくらいの確率ですので、まずは応募数を増やすことが大切です。',
     '', ''],
    ['CW-11', 'クラウドワークス', '提案文での制作物サンプルはどの程度必要？',
     'テスト案件が来たら受けてみてください。冒頭500〜1000文字の記事や、冒頭1〜3分の動画編集などのテスト案件であれば挑戦してみるのが良いでしょう。いきなりフル編集などは負担が大きいのでおすすめしません。',
     '', ''],
    ['CW-12', 'クラウドワークス', 'クラウドワークスで仮払い前に作業開始を促された場合は？',
     '仮払い前に作業を始めることは推奨しません。丁寧に辞退のご連絡をしましょう。',
     '', ''],
    ['CW-13', 'クラウドワークス', '相場より低い報酬の案件に応募すべきですか？',
     '最初は気にせず応募し、実践を通じて相場感を掴みましょう。ただし「初心者歓迎」の案件にはスクール勧誘が含まれている場合もあるので気をつけてください。',
     '', ''],
    ['CW-14', 'クラウドワークス', '単価交渉のタイミングと方法は？',
     '仕事ぶりを評価された後に、丁寧に単価交渉の相談を行いましょう。継続案件の交渉もしてみるといいかもしれません。',
     '', ''],
    ['CW-15', 'クラウドワークス', 'スマホアプリでも案件を受注できますか？',
     '可能ですが、スマホの場合はInstagram運用代行などがおすすめです。PCであれば何でも対応できます。',
     'Instagram運用代行', ''],
    ['CW-16', 'クラウドワークス', '応募しても返信がない場合は？',
     '返信がないのは普通です。どんどん次の案件に応募していきましょう。',
     '', ''],
    ['CW-17', 'クラウドワークス', '実績作りのために10円程度の案件も受けるべき？',
     '10円程度の案件はスクール勧誘の可能性があるのでおすすめしません。実績がなくても案件を取ることは可能ですので、まずはスキルを身につけて挑戦してみてください。',
     '', ''],
    ['CW-18', 'クラウドワークス', '納品物の品質チェックはどうすればいい？',
     'クライアントからもらったマニュアルをしっかり確認しましょう。セルフチェックリストを作成して提出前に確認するのも有効です。AIに聞いてみたり、サポートLINEで相談するのもおすすめです。',
     '', ''],
    ['CW-19', 'クラウドワークス', '初めての納品が不安です',
     'クライアントに確認しつつ進めましょう。心配しすぎることはありません。納品しても何も悪いことは起きませんので、安心してください。',
     '', ''],
    ['CW-20', 'クラウドワークス', 'クライアントからの修正依頼が多い場合は？',
     '最初は修正が多いのは仕方ありません。修正内容を正確に把握し、再発防止策を考えながら対応しましょう。',
     '', ''],
    ['CW-21', 'クラウドワークス', '本名を公開する必要はありますか？',
     'ニックネームでも活動可能ですが、本名の方が信頼感が高くなります。',
     '', ''],

    // === AI・ツール ===
    ['AI-01', 'AI・ツール', 'ChatGPTとClaudeの違いは？',
     'どちらも優秀なAIですが、得意分野が異なります。用途に応じて使い分けましょう。まずはChatGPTかClaudeから始めて、慣れてきたら他のツールも試してみましょう。',
     'ChatGPT講座 / Claude講座', ''],
    ['AI-02', 'AI・ツール', 'AIツールは有料版を使った方がいいですか？',
     '無料版でも十分学習できますが、本格的に使うなら有料版がおすすめです。',
     '', ''],
    ['AI-03', 'AI・ツール', 'プロンプトの書き方がわかりません',
     'プロンプトエンジニアリング講座を視聴し、基礎から学びましょう。テンプレートも講座内で学べます。',
     'プロンプトエンジニアリング講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/iqXHuK82OEau'],
    ['AI-04', 'AI・ツール', 'AIで画像生成をしたい。おすすめのツールは？',
     'GoogleのGeminiがおすすめです。他にもMidjourney、DALL-E、Stable Diffusionなどがあります。画像生成AI入門講座で学べます。',
     '画像生成AI入門講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/j29NaFzN54zv'],
    ['AI-05', 'AI・ツール', 'AIチャットボットを作りたい',
     'Dify講座やAIエージェントコースをご覧ください。ノーコードでAIアプリやチャットボットを作成できます。',
     'Dify講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/EOnJ7H4HYYpz'],
    ['AI-06', 'AI・ツール', 'AIを使って副業を始めたい。何から始めれば？',
     'AIエージェント構築代行がおすすめです。収益的にも良く、時間も少なくて済み、スキルも積み上がっていきます。地道に進めたい方はSEOなどをAIで行うのも良いです。',
     'AIエージェント構築代行コース', ''],
    ['AI-07', 'AI・ツール', 'AIで作成したコンテンツをそのまま納品してOK？',
     'AIで作成しても大丈夫ですが、必ず確認・修正してから納品しましょう。AIの出力には不正確な部分が含まれることもあるので、最終チェックは忘れずに。',
     '', ''],
    ['AI-08', 'AI・ツール', 'Difyとは何ですか？',
     'ノーコードでAIアプリやチャットボットを作成できるツールです。AIエージェントコースで学べます。',
     'Dify講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/EOnJ7H4HYYpz'],
    ['AI-09', 'AI・ツール', 'AIエージェントとは何ですか？',
     'AIが自律的にタスクを実行するシステムのことです。AIエージェントコースで学べます。',
     '', ''],
    ['AI-10', 'AI・ツール', 'Cursorとは何ですか？',
     'AIを活用したコードエディタです。Cursor講座で学べます。今後も講義追加予定です。',
     'Cursor講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/ODHDfybQJBlV'],
    ['AI-11', 'AI・ツール', 'AIでブログ記事を作成する方法は？',
     'ChatGPTやClaudeを使って記事作成ができます。特にClaudeは文章に強いのでおすすめです。ブログ記事作成講座で学べます。',
     'ブログ記事作成講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/Rf6VIXbg22QF'],
    ['AI-12', 'AI・ツール', 'DifyとLINEを連携する方法は？',
     'Dify×公式LINE講座で詳しく学べます。',
     'Dify×公式LINEでAIチャットボットを制作する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/TqJcp66xP6F9'],
    ['AI-13', 'AI・ツール', 'AIでYouTubeの台本を作成できますか？',
     'はい、ChatGPTやClaudeで台本作成ができます。YouTube台本コースで学べます。',
     '', ''],
    ['AI-14', 'AI・ツール', 'AIコンサルとは何ですか？',
     '企業にAI導入の提案やサポートを行う仕事です。AIコンサルコースで学べます。',
     'AIコンサル講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/5GlM8AQJ5qJ4'],
    ['AI-15', 'AI・ツール', 'AIでコードを書くことはできますか？',
     'はい、特にCursorがおすすめです。Cursor講座で学べます。',
     'Cursor講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/ODHDfybQJBlV'],
    ['AI-16', 'AI・ツール', 'GASとAIを組み合わせて何ができますか？',
     '業務自動化やデータ処理などができます。業務効率化コースで学べます。',
     'Google Apps Scriptで業務自動化する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/4ZFiysK3llqA'],
    ['AI-17', 'AI・ツール', 'AIでLP作成はできますか？',
     'はい、AIを活用してLP作成ができます。サクセスラーニングのLP作成講座で学べます。',
     '', ''],

    // === SNS・運用代行 ===
    ['SNS-01', 'SNS・運用代行', 'Instagramの運用代行とは何ですか？',
     '企業や個人のInstagramアカウントを代わりに運用する仕事です。Instagram運用代行コースで学べます。',
     'Instagram運用代行講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/0RwIBle4D5Gu'],
    ['SNS-02', 'SNS・運用代行', 'Instagram運用代行の案件はどこで取れますか？',
     'クラウドワークスやココナラで案件を探せます。特にココナラの方が多いかもしれません。',
     'Instagram運用代行講座', ''],
    ['SNS-03', 'SNS・運用代行', 'Instagramのフォロワーを増やすコツは？',
     '投稿の質を上げて継続することが大切です。Instagramマスター講座で学べます。',
     'Instagramマスター講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/pHXgMjbReHzO'],
    ['SNS-04', 'SNS・運用代行', 'TikTokの運用方法を学びたい',
     'TikTokマスター講座で学べます。今後も講義を順次追加予定です。',
     'TikTokマスター講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/LyOOzET3RxmE'],
    ['SNS-05', 'SNS・運用代行', 'X（Twitter）の運用方法を学びたい',
     'Xマスター講座で学べます。今後も講義を順次追加予定です。',
     'X（Twitter）マスター講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/UISeJM4Ayywe'],
    ['SNS-06', 'SNS・運用代行', '公式LINEの構築方法を学びたい',
     '公式LINEマスター講座で学べます。Lステップ講座もありますので、そちらも検討してみてください。',
     '公式LINEマスター講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/2xYYb08UOZnq'],
    ['SNS-07', 'SNS・運用代行', 'SNSマーケティングの基礎を学びたい',
     '販売導線構築コースで学べます。',
     '', ''],
    ['SNS-08', 'SNS・運用代行', 'Canvaの使い方を学びたい',
     'デザインコースで学べます。',
     'Canva講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/u0wPphcIoKWx'],
    ['SNS-09', 'SNS・運用代行', 'ショート動画の作り方を学びたい',
     'ショート動画編集コースのCapCut講座をご覧ください。今後新しいコースも公開予定です。',
     'CapCut講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/8kCr0LJgVPW3'],
    ['SNS-10', 'SNS・運用代行', 'SNS運用代行の相場はどのくらい？',
     '月額3万円〜10万円程度が相場です。スキルや実績、動画の投稿本数によって変わります。',
     '', ''],
    ['SNS-11', 'SNS・運用代行', 'UTAGEとは何ですか？',
     'マーケティングツールです。UTAGE講座で学べます。',
     'UTAGE講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/tGFK5oPJgmdp'],

    // === 料金・支払い ===
    ['SP-01', '料金・支払い', '支払い方法について教えてください',
     '何のお支払いについてお知りになりたいですか？（受講料、ツール利用料など）具体的に教えていただければ詳しくご案内いたします。',
     '', ''],
    ['SP-02', '料金・支払い', '分割払いはできますか？',
     'はい、分割払いに対応しています。クレジットカードの分割はクレジットカード会社にお問い合わせください。詳しくはサポートLINEにご連絡ください。',
     '', ''],
    ['SP-03', '料金・支払い', 'クレジットカードを変更したい場合は？',
     'どのお支払いの変更かを明記の上、サポートLINEにご連絡ください。変更手続きをご案内いたします。',
     '', ''],
    ['SP-04', '料金・支払い', '領収書は発行できますか？',
     'はい、発行可能です。サポートLINEにご連絡ください。',
     '', ''],
    ['SP-05', '料金・支払い', 'スキルプラスの料金プランを教えてください',
     '公式サイトに詳しく載っておりますので、そちらをご覧ください。',
     '', ''],

    // === 退会・保証 ===
    ['SP-06', '退会・保証', '返金保証はありますか？',
     '返金保証についてはサポートLINEにお問い合わせください。',
     '', ''],
    ['SP-07', '退会・保証', '退会方法を教えてください',
     'サポートLINEにご連絡いただければ、退会手続きをご案内いたします。',
     '', ''],
    ['SP-08', '退会・保証', '退会後もコンテンツは見れますか？',
     '退会後はコンテンツの閲覧ができなくなります。',
     '', ''],

    // === コワーキング ===
    ['SP-09', 'コワーキング', 'コワーキングスペースは利用できますか？',
     'はい、利用可能です。「作業専用スペース」となっており、講師やスタッフが常駐しているわけではございません。学習相談は「毎日作業会」や「講師に質問する」機能をご活用ください。\n\n📍住所：〒160-0004 東京都新宿区四谷4丁目10-12 四谷SfidaBase1F\n📍営業時間：全日10:00〜20:00',
     '', ''],

    // === スキルプラス全般 ===
    ['SP-10', 'スキルプラス全般', 'サポートLINEの対応時間は何時ですか？',
     '10時〜20時で対応しています。',
     '', ''],
    ['SP-11', 'スキルプラス全般', '受講期間はどのくらいですか？',
     '受講期間に制限はありません。自分のペースで学習できます。期日を決めて取り組むとより効果的に進められます。',
     '', ''],
    ['SP-12', 'スキルプラス全般', '海外からでも受講できますか？',
     'はい、インターネット環境があれば海外からでも受講可能です。',
     '', ''],
    ['SP-13', 'スキルプラス全般', '副業禁止の会社でも受講できますか？',
     '受講自体は問題ありません。副業については会社の規定をご確認ください。',
     '', ''],
    ['SP-14', 'スキルプラス全般', '確定申告について教えてください',
     '年間副収入20万円超で確定申告が必要です。副業入門コースも参考にしてください。詳しくは税理士にご相談ください。',
     '', ''],
    ['SP-15', 'スキルプラス全般', '紹介制度はありますか？',
     'はい、紹介制度があります。詳細はサポートLINEにお問い合わせください。',
     '', ''],
    ['SP-16', 'スキルプラス全般', 'スキルプラスの運営会社はどこですか？',
     'アドネス株式会社が運営しています。',
     '', ''],
    ['SP-17', 'スキルプラス全般', 'スキルプラスに入会するには？',
     '公式サイトからお申し込みいただけます。個別相談会からも入会できますので、お気軽にご参加ください。',
     '', '']
  ];

  // ヘッダー + データを書き込み
  var allData = [header].concat(data);
  sheet.getRange(1, 1, allData.length, header.length).setValues(allData);

  // ヘッダー書式
  var headerRange = sheet.getRange(1, 1, 1, header.length);
  headerRange.setFontWeight('bold');
  headerRange.setBackground('#4a86c8');
  headerRange.setFontColor('#ffffff');
  sheet.setFrozenRows(1);
  sheet.setTabColor('#9c27b0');

  // 列幅調整
  sheet.setColumnWidth(1, 60);   // ID
  sheet.setColumnWidth(2, 120);  // カテゴリ
  sheet.setColumnWidth(3, 300);  // 質問
  sheet.setColumnWidth(4, 500);  // 回答
  sheet.setColumnWidth(5, 200);  // 関連コース名
  sheet.setColumnWidth(6, 300);  // 関連リンク

  Logger.log('FAQ データ投入完了: ' + data.length + '件');
}

// ===================================================================
// 受講生サイト講座データ投入
// ===================================================================

function populateStudentSite(ss) {
  var sheet = ss.getSheetByName(SHEET_NAMES.KB_STUDENT_SITE);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAMES.KB_STUDENT_SITE);
  }
  sheet.clear();

  var header = ['講座名', 'リンク', 'カテゴリ'];

  // [講座名, リンク, カテゴリ]
  // ※受講生サイト（school.addness.co.jp）から自動取得（2026/04/02）
  var data = [
// === プライム限定 ===
    ['講座生成ツール 使用マニュアル', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/9cc2NZYZVTap', 'プライム限定'],
    ['プライムランチ会', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/0CvK5BufuWMI', 'プライム限定'],

    // === 入門 ===
    ['スキルプラス活用マスター講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/1Dfjy8LqMDLZ', '入門'],
    ['スキルプラス実績者対談', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/bO42cObZeMw4', '入門'],
    ['【スキルプラス生限定】厳選ツールをお得に紹介', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/cFqtnAAINtI2', '入門'],
    ['「0→1達成」コース', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/A8aKxXWPxDhc', '入門'],
    ['「AI副業」コース', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/D4W9krKg1mTJ', '入門'],
    ['「AIコンサル」コース', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/7XDF1GQtAMDc', '入門'],
    ['「Instagram運用代行」コース', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/0vSOF97ErlFR', '入門'],
    ['「個人向けコンサル」コース', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/smXFhKvP86vj', '入門'],
    ['「法人営業代行」コース', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/Vh0LWMikWsHS', '入門'],
    ['「事業構築」コース', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/QXFuVreiYPBE', '入門'],

    // === ビジネス基礎 ===
    ['ビジネスを始めるための環境を整える', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/Ev1KmzrLDHqW', 'ビジネス基礎'],
    ['ビジネス基礎力を身に付ける', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/xBZEux51aUMB', 'ビジネス基礎'],
    ['ビジネスに必要なツールの使用方法を身につける', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/AhQ3J4ErRsTe', 'ビジネス基礎'],
    ['ビジネス基礎力を活かして0→1を達成する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/jIv3LQjpy8ic', 'ビジネス基礎'],
    ['生成AI入門講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/dtKUd5Ph5Dl0', 'ビジネス基礎'],
    ['生成AI入門 × ビジネス活用事例講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/6nZ4Y3ozRni5', 'ビジネス基礎'],
    ['テキスト生成AI入門講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/wbr0Lvxx2gHl', 'ビジネス基礎'],
    ['画像生成AI入門講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/j29NaFzN54zv', 'ビジネス基礎'],
    ['クライアントワーク入門講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/OEGv8n966MVD', 'ビジネス基礎'],
    ['【旧】副業入門コース STEP1：副業の基本', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/QlHbR6E4bibH', 'ビジネス基礎'],
    ['【旧】副業入門コース STEP2：基本マインドセットを理解する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/aX0rDxtoStjh', 'ビジネス基礎'],
    ['【旧】副業入門コース STEP3：クライアントワークの流れをざっくり理解する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/9oI0XJMnEIGR', 'ビジネス基礎'],
    ['【旧】副業入門コース STEP4：最低限の業務ツールの基本操作を身につける', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/L7gTGb40Y49N', 'ビジネス基礎'],
    ['【旧】副業入門コース STEP5：副業収入・税金の基本知識を理解する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/8PlJDtbmdcsF', 'ビジネス基礎'],
    ['起業入門コースSTEP1：起業の基本的な考え方', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/JySRA53fb4YZ', 'ビジネス基礎'],
    ['起業入門コースSTEP2：段階的な事業成長の重要性を理解する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/1XPAbNy7T77C', 'ビジネス基礎'],
    ['起業入門コースSTEP3：PMFの基本概念を理解する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/MW2UKLKFKnUc', 'ビジネス基礎'],
    ['起業入門コースSTEP4：UEの基本概念を理解する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/KFpcwQgx5Q9m', 'ビジネス基礎'],
    ['起業入門コースSTEP5：自分の起業アイデアをPMF・UE視点で検討する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/yzHbDbnFnooN', 'ビジネス基礎'],

    // === ツール活用 ===
    ['生成AI入門 ChatGPT 講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/dnnXU0gzsjIq', 'ツール活用'],
    ['生成AI入門 Claude 講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/VadiYyWlI9et', 'ツール活用'],
    ['生成AI入門 Gemini 講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/ijPIbP4LtF9z', 'ツール活用'],
    ['生成AI入門 Midjourney 講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/O2SXp9TosjPf', 'ツール活用'],
    ['Dify 講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/EOnJ7H4HYYpz', 'ツール活用'],
    ['Cursor 講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/ODHDfybQJBlV', 'ツール活用'],
    ['Canva 講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/u0wPphcIoKWx', 'ツール活用'],
    ['CapCut 講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/8kCr0LJgVPW3', 'ツール活用'],
    ['Lステップ 講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/EYM38Y7wtiTx', 'ツール活用'],
    ['UTAGE 講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/tGFK5oPJgmdp', 'ツール活用'],

    // === スキル習得 ===
    ['プロンプトエンジニアリング講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/iqXHuK82OEau', 'スキル習得'],
    ['【ハイレベル】アドネス式プロンプト作成マスター講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/ekeCfmFv8TPQ', 'スキル習得'],
    ['文書作成AI開発講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/dtQrDsSFnSer', 'スキル習得'],
    ['カスタマーサポートAI開発講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/t92km3orYT4I', 'スキル習得'],
    ['AIコンサル 講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/5GlM8AQJ5qJ4', 'スキル習得'],
    ['ブログ記事作成 講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/Rf6VIXbg22QF', 'スキル習得'],
    ['YouTubeゆっくり台本作成 講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/STe1QLjq5E4C', 'スキル習得'],
    ['【CanvaでInstagramコース】Canvaを利用したInstagram投稿案件で稼ごう', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/0RwIBle4D5Gu', 'スキル習得'],
    ['フィード投稿 ライティング講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/oEIv2nfIBZjG', 'スキル習得'],
    ['フィード投稿 デザイン講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/Hwh9XmQEwXxS', 'スキル習得'],
    ['【ショート動画コース】動画編集スキルで稼ごう', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/E3wupor0N2pV', 'スキル習得'],
    ['ショート動画 台本作成 講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/T3iYh9vJcoSn', 'スキル習得'],
    ['【デザイン】基礎編', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/N5vKPldo8sUG', 'スキル習得'],
    ['Dify × 公式LINE でAIチャットボットを制作する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/TqJcp66xP6F9', 'スキル習得'],
    ['Googleスプレッドシートで業務効率化', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/uWWwKCfJOxW4', 'スキル習得'],
    ['Googleスプレッドシート × 生成AI で 業務効率化', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/boMRuosSZUbX', 'スキル習得'],
    ['Dify × Slack × Zapier でAIチャットを作成する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/knqwhRdKjP7T', 'スキル習得'],
    ['Google Apps Scriptで業務自動化する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/4ZFiysK3llqA', 'スキル習得'],
    ['GASでX自動投稿ツールを制作する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/BWaee2pba0tL', 'スキル習得'],
    ['GAS × Gmail で定期レポートを自動化する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/Gj1XF84NoVSQ', 'スキル習得'],
    ['GAS × HTML/CSS でWebアプリを開発する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/rFXPkc26aB5d', 'スキル習得'],
    ['React でWebアプリを制作する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/SPasX02LCSpJ', 'スキル習得'],
    ['Reactでコンポーネントを作る', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/MtKr5HdjNqGH', 'スキル習得'],
    ['React Hooksを使いこなす', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/8J4ahBvc18HM', 'スキル習得'],
    ['React Routerと状態管理を導入する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/spuH8qZaa1oB', 'スキル習得'],
    ['ToDo管理アプリを開発する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/0jKfwLNeTKRj', 'スキル習得'],
    ['HTML,CSS,JavaScript の基礎を習得する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/M7dPXmWZzRyI', 'スキル習得'],
    ['HTMLでWebページの構成を作成する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/cIcjOGCzZcaZ', 'スキル習得'],
    ['CSSでデザインを整える', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/2ly32iOXFzqW', 'スキル習得'],
    ['JavaScriptで動きをつける', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/DSuRVxRbD9uR', 'スキル習得'],
    ['モダンJavascript(ES6+)を習得する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/JH1HtA0rHr2M', 'スキル習得'],
    ['GitとGitHubでコード管理を始める', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/ie7w8xI7qme0', 'スキル習得'],
    ['AIコンサルコース STEP1：本コースの進め方を学ぶ', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/lqXk6q4ydJ94', 'スキル習得'],
    ['AIコンサルコース STEP2：AIコンサルの基礎を習得する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/6uxaz5cEE9lK', 'スキル習得'],
    ['AIコンサルコース STEP3：ヒアリングスキルを習得する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/62qNvSzNJGUy', 'スキル習得'],
    ['AIコンサルコース STEP4：提案スキルを習得する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/Hil06ZoVpmpl', 'スキル習得'],
    ['AIコンサルコース STEP5：AI導入サポートスキルを習得する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/J6P2p8Rrmy2J', 'スキル習得'],
    ['AIコンサルコース STEP6：運用支援スキルを習得する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/GySVeHKwvlHY', 'スキル習得'],
    ['AIコンサルコース STEP7：実案件を獲得し実践する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/Tab75jJziHq7', 'スキル習得'],
    ['AIコンサルコース STEP8：本コースのまとめと次のステップへ', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/tcoQM2espVB3', 'スキル習得'],
    ['SEOライティングコース　STEP1：本コースの進め方を学ぶ', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/BRYSEONebF4o', 'スキル習得'],
    ['SEOライティングコース　STEP2：SEOライティングの基礎知識を習得する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/vniC9pM19hQ6', 'スキル習得'],
    ['SEOライティングコース　STEP3：キーワード選定を実践する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/9lJ1UyKwgacN', 'スキル習得'],
    ['SEOライティングコース　STEP4：記事テーマとタイトルを決定する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/VCoR201xnRoc', 'スキル習得'],
    ['SEOライティングコース　STEP5：記事構成案を作成する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/z6Pz8dkQTCnR', 'スキル習得'],
    ['SEOライティングコース　STEP6：記事本文のドラフトを作成する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/YC1ockKRGh2g', 'スキル習得'],
    ['SEOライティングコース　STEP7：記事を推敲・校正して仕上げる', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/pIJs6YHqyyC7', 'スキル習得'],
    ['SEOライティングコース　STEP8：案件応募用のポートフォリオを作成する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/Z3OPvwIN1JsE', 'スキル習得'],
    ['SEOライティングコース　STEP9：SEOライティング案件獲得を実践する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/IWtCN6U5wSTx', 'スキル習得'],
    ['SEOライティングコース　STEP10：本コースのまとめと次のステップへ', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/X7plTThKJuK1', 'スキル習得'],
    ['ChatGPT×Canva 漫画制作コース', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/BIYUCm3Fjyl6', 'スキル習得'],

    // === 案件獲得 ===
    ['AI系マネタイズ事例集', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/QSmB9fIBzsoL', '案件獲得'],
    ['1.クラウドワークス講座 - マインドセット -', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/rk3fCCMRmCIE', '案件獲得'],
    ['2.クラウドワークス講座 - プロフィール作成 -', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/ZXWQ1vDbubLK', '案件獲得'],
    ['3.クラウドワークス講座 -ポートフォリオ作成-', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/nbR1xEt5CpmC', '案件獲得'],
    ['4.クラウドワークス講座 -案件獲得から納品-', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/9mndAKSlIwhM', '案件獲得'],
    ['5.クラウドワークス講座 -収入アップのコツ-', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/OPiL03ytpWpS', '案件獲得'],
    ['法人営業案件獲得講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/DTZUal3tL85s', '案件獲得'],
    ['法人営業スタートアップ講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/GMBQokfhTgLb', '案件獲得'],
    ['コンサルティングセールス基礎講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/tQdy0ONnyEaU', '案件獲得'],
    ['法人営業 入門講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/0VlybLrYMKmQ', '案件獲得'],
    ['法人営業講座「販売商品を決める」', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/eFggmDpwuXct', '案件獲得'],
    ['法人営業講座「資料作成」', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/5ErZ88vaMNMO', '案件獲得'],
    ['法人営業講座「リスト作成」', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/yA5w00Zq2f7S', '案件獲得'],
    ['法人営業講座「アポイント取得」', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/WT6T898fzAkC', '案件獲得'],
    ['法人営業講座「商談」', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/lS7XCMapjKHj', '案件獲得'],
    ['法人営業講座「受注後の流れ」', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/ktiqpIwwa1WD', '案件獲得'],

    // === 事業構築 ===
    ['【本質のSNSマーケ_実行6ステップ】ビジネス基礎', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/ln9lP2s3F5Y7', '事業構築'],
    ['SNSマーケ 4ステップループ - 集客 -', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/T1HjaLa7LBON', '事業構築'],
    ['SNSマーケ 4ステップループ - ファン化 -', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/9Og852xpD0rz', '事業構築'],
    ['SNSマーケ 4ステップループ - 教育 -', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/OytGqUbfqtbm', '事業構築'],
    ['SNSマーケ 4ステップループ - 販売 -', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/CIUkfkWt2TGC', '事業構築'],
    ['SNSマーケ 実行6ステップ  - 市場リサーチ -', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/J83DUoLN3PL4', '事業構築'],
    ['SNSマーケ 実行6ステップ - ポジションメイク -', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/urYU5pNFaosO', '事業構築'],
    ['SNSマーケ 実行6ステップ - コンセプトメイク -', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/Psmr6KQPD0GO', '事業構築'],
    ['SNSマーケ 実行6ステップ - 商品設計 -', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/7mgxdLazcxsF', '事業構築'],
    ['SNSマーケ 実行6ステップ - 仕組み化 -', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/fpQR7RiGPCh1', '事業構築'],
    ['SNSマーケ 実行6ステップ -集客 -', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/zUtnNBlBUAu5', '事業構築'],
    ['集客 入門講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/OKJpIvznE8H0', '事業構築'],
    ['販売導線 入門講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/i1EYpCdSYSWg', '事業構築'],
    ['SNSマーケ -ブランディングマスター講座 -', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/20tMz2tOJFPj', '事業構築'],
    ['X（Twitter）マスター講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/UISeJM4Ayywe', '事業構築'],
    ['Instagramマスター講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/pHXgMjbReHzO', '事業構築'],
    ['TikTokマスター講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/LyOOzET3RxmE', '事業構築'],
    ['公式LINEマスター講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/2xYYb08UOZnq', '事業構築'],
    ['起業コース〜①PMF〜STEP1：PMF・PMF達成条件を明確に設定する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/NGiVj9zZvLU6', '事業構築'],
    ['起業コース〜①PMF〜 STEP2：ターゲット顧客と具体的な課題を明確する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/XdP7oKt4BPpx', '事業構築'],
    ['起業コース〜①PMF〜STEP3：競合調査・市場リサーチを徹底的に行う', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/AZBFviPJeE0Q', '事業構築'],
    ['起業コース〜①PMF〜STEP4：MVPを作成する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/ydBFdI6gSzZo', '事業構築'],
    ['起業コース〜①PMF〜STEP5：実際に顧客へ販売しフィードバックを収集する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/uCNKoCLr6cBO', '事業構築'],
    ['起業コース〜①PMF〜STEP6：PMF達成状況を客観的に評価する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/fAlGK7NoyRGV', '事業構築'],
    ['起業コース〜①PMF〜STEP7：PMF達成後のアクションを決定する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/kZCorLK5JDMw', '事業構築'],
    ['起業コース〜②ユニットエコノミクス最適化〜STEP1：UEの数値を洗い出す', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/xv2o2vMP1Yz5', '事業構築'],
    ['起業コース〜②ユニットエコノミクス最適化〜STEP2：商品単価の最適化', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/Dt5z6zEuiPGx', '事業構築'],
    ['起業コース〜②ユニットエコノミクス最適化〜STEP3：販売動線を整える', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/PoTJkaZDWVxZ', '事業構築'],
    ['起業コース〜②ユニットエコノミクス最適化〜STEP4：セールスでの成約率を最適化する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/tYSdg0PXn3km', '事業構築'],
    ['起業コース〜②ユニットエコノミクス最適化〜STEP5：面談申し込み数を最適化する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/ukhVlJdmfnCq', '事業構築'],
    ['起業コース〜②ユニットエコノミクス最適化〜STEP6：リスト獲得数を最適化する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/sQRGMWFA158Y', '事業構築'],
    ['起業コース〜②ユニットエコノミクス最適化〜STEP7：集客数を最適化する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/2yPzt2Fbd94Q', '事業構築'],
    ['起業コース〜②ユニットエコノミクス最適化〜STEP8：ユニットエコノミクス再評価', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/nb7laVcb374S', '事業構築'],
    ['起業コース〜③スケーラビリティの担保〜STEP1：サービス提供プロセスを明確に整理する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/Op2XBLfVcsZJ', '事業構築'],
    ['起業コース〜③スケーラビリティの担保〜STEP2：サービス提供プロセスのボトルネックを解消する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/kds28MTrhtIr', '事業構築'],
    ['起業コース〜③ スケーラビリティの担保〜STEP3：サービス品質の安定化を担保する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/OmF8UpvFwiHC', '事業構築'],
    ['起業コース〜③ スケーラビリティの担保〜STEP4：販売プロセスを明確に整理する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/rVM7LZDyixw8', '事業構築'],
    ['起業コース〜③ スケーラビリティの担保〜STEP5：販売プロセスのボトルネックを解消する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/xxnr7WhsksFd', '事業構築'],
    ['起業コース〜③ スケーラビリティの担保〜STEP6：販売動線の自動化・仕組み化を推進する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/Wc8FfXoLsYcV', '事業構築'],
    ['起業コース〜③ スケーラビリティの担保〜STEP7：スケーラビリティの最終確認', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/1spi2GoYU7Bd', '事業構築'],
    ['起業コース〜③ スケーラビリティの担保〜STEP8：スケールさせる準備を整える', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/kn0msMAc9bow', '事業構築'],
    ['起業コース - STEP④ スケール　STEP1：集客数を短期間で集中的に増やす', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/2ZLphGoqMBSB', '事業構築'],
    ['起業コース - STEP④ スケール　STEP2：増加した集客によるボトルネックを検出する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/CCEslqHxJDsR', '事業構築'],
    ['起業コース - STEP④ スケール　STEP3：ボトルネックを迅速に解消する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/9SlPZbo1nHFr', '事業構築'],
    ['起業コース - STEP④ スケール　STEP4：解消後のボトルネック解決状況を評価する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/LftUpb3M6ekg', '事業構築'],
    ['起業コース - STEP④ スケール STEP5：集客数増加でスケールさせる', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/sn7fVQs7cgAn', '事業構築'],

    // === キャリアチェンジ ===
    ['総務・一般事務転職コース STEP1：総務・一般事務の基本業務を理解する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/Nk4R88HJxoB7', 'キャリアチェンジ'],
    ['総務・一般事務転職コース STEP2：総務・事務職の必須ビジネスマナーを身につける', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/DrYkQ03tcgfF', 'キャリアチェンジ'],
    ['総務・一般事務転職コース STEP3：事務業務に必須のPCスキルを習得する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/rbqHjYwMx4uV', 'キャリアチェンジ'],
    ['総務・一般事務転職コース STEP4：実務的な事務処理能力を養う', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/fZTIh3HjdDAI', 'キャリアチェンジ'],
    ['総務・一般事務転職コース STEP5：転職活動向けの成果物を作成する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/QSUbkFa1gJqJ', 'キャリアチェンジ'],
    ['経理・財務事務転職コース STEP1：経理・財務の基本業務を理解する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/LN3qQ1I1U6P8', 'キャリアチェンジ'],
    ['経理・財務事務転職コース STEP2：簿記の基本を習得する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/bcPUtLdF9w3D', 'キャリアチェンジ'],
    ['経理・財務事務転職コース STEP3：財務諸表を理解し、読み書きできるようになる', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/7soLvQjYi6q7', 'キャリアチェンジ'],
    ['経理・財務事務転職コース STEP4：経理・財務関連ソフトの基本操作をマスターする', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/tePTzmmjjkRk', 'キャリアチェンジ'],
    ['経理・財務事務転職コース STEP5：給与計算・社会保険・税務の基礎を理解する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/ZaI1UuTZp08M', 'キャリアチェンジ'],
    ['経理・財務事務転職コース STEP6：転職活動向けの成果物を作成する（転職用アピール材料）', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/905L4yin7kSH', 'キャリアチェンジ'],
    ['インサイドセールス転職コース STEP1：インサイドセールス職を', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/QrbvXT9IMOPl', 'キャリアチェンジ'],
    ['インサイドセールス転職コース STEP2：強烈な成果志向のマインドセットを磨く', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/iG6c8TWTrk5z', 'キャリアチェンジ'],
    ['インサイドセールス転職コース STEP3：コミュニケーションスキルを磨く', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/7LDxw9D9ROrh', 'キャリアチェンジ'],
    ['インサイドセールス転職コースSTEP4：転職活動向けの成果物（アピール材料）を準備する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/6brKmAWRA9ek', 'キャリアチェンジ'],
    ['カスタマーサクセス転職コース STEP1：カスタマーサクセスの役割と業務を理解する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/Oho1nXGtNhvI', 'キャリアチェンジ'],
    ['カスタマーサクセス転職コース STEP2：顧客対応・コミュニケーションスキルを身につける', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/BvocG8pEjXr2', 'キャリアチェンジ'],
    ['カスタマーサクセス転職コース STEP3：顧客分析とデータ管理スキルを習得する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/xLeZyIx2Xvta', 'キャリアチェンジ'],
    ['カスタマーサクセス転職コース STEP4：顧客支援施策の実務を学ぶ', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/VxFsjf9IAF7Q', 'キャリアチェンジ'],
    ['カスタマーサクセス転職コース STEP5：セルフトレーニングでスキルを定着させる', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/PMVRSA80N5bL', 'キャリアチェンジ'],
    ['カスタマーサクセス転職コース STEP6：転職活動向けの成果物を作成する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/MP3eKxHHKY6A', 'キャリアチェンジ'],
    ['人事労務事務転職コース STEP1：人事労務事務の基本業務を理解する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/w8v8bFsvcdow', 'キャリアチェンジ'],
    ['人事労務事務転職コース STEP2：勤怠管理・給与計算の実務スキルを習得する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/9WxmWZ91FZII', 'キャリアチェンジ'],
    ['人事労務事務転職コース STEP3：社会保険・労務手続きの基本スキルを習得する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/JtnloRqfLJeL', 'キャリアチェンジ'],
    ['人事労務事務転職コース STEP4：労働法規・労務トラブル対応の基礎を習得する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/WvxdBygH2LYr', 'キャリアチェンジ'],
    ['人事労務事務転職コースSTEP5：人事労務業務で必要なマインドセットを身につける', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/pEiPObkRLufJ', 'キャリアチェンジ'],
    ['人事労務事務転職コース STEP6：転職活動向け成果物を作成する', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/TRu3THN1bOpK', 'キャリアチェンジ'],

    // === 広告 ===
    ['サクセスラーニングシステムの使い方', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/klMkaDIpWsZB', '広告'],
    ['【広告運用コース】広告アイテム一覧', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/x4HoQcBxwY0c', '広告'],
    ['【広告運用コース】ビジネス・広告基礎', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/qQnwalENdesY', '広告'],
    ['【広告運用コース】CR制作マスター講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/ciynHX9uXgii', '広告'],
    ['【広告運用コース】Google広告マスター講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/m37Xv4kfPSS2', '広告'],
    ['【広告運用コース】YouTube広告運用マスター講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/yoHM59VQDSdm', '広告'],
    ['【広告運用コース】Meta広告運用マスター講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/8WVMR9ZXneib', '広告'],
    ['【広告運用コース】TikTok広告運用マスター講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/t9SuCwCiPGkR', '広告'],
    ['【広告運用コース】𝕏広告運用マスター講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/R44ilXXGiBJG', '広告'],
    ['【広告運用コース】LPマスター講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/YYyuuaKSvVXz', '広告'],
    ['【広告運用コース】販売導線マスター講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/PxJtJm7M5DWh', '広告'],
    ['【広告運用コース】ビジネスモデル設計講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/RfgVBagLlDHS', '広告'],
    ['【広告運用コース】案件獲得マスター講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/kX35ilBbdevk', '広告'],
    ['【広告運用コース】広告デザイン講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/QROgnw2iin26', '広告'],
    ['【広告運用コース】過去のグルコンまとめ', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/yVEVbnJTzuRi', '広告'],
    ['【広告運用コース】甲原海人のプチ講座', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/Wvg4lmEATKMs', '広告'],

    // === アーカイブ ===
    ['マインドセットセミナー', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/lNnAgsDsJDCf', 'アーカイブ'],
    ['名刺作成会', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/CKwxzBS7sLL7', 'アーカイブ'],
    ['スライド作成会', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/3QN41MtAVboz', 'アーカイブ'],
    ['事業構築グルコン', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/Zf3X4tdNDDQi', 'アーカイブ'],
    ['事業構築グルコン -初級-　2024年~2025年', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/NjDJMjc2djiX', 'アーカイブ'],
    ['事業構築グルコン -中級-　2024年~2026年1月', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/aKvCeZz500aw', 'アーカイブ'],
    ['販売導線・LINE構築グルコン', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/Mp60Qcz0AgmQ', 'アーカイブ'],
    ['【事業構築】特別講義', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/FM2QGLaDfIci', 'アーカイブ'],
    ['クライアントワーク勉強会', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/6xl7VyjTx01K', 'アーカイブ'],
    ['AI初心者相談部屋', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/rlrYbgG3jiIh', 'アーカイブ'],
    ['AIビジネスコース_グルコン', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/zH80fZQ1nLpL', 'アーカイブ'],
    ['AI副業 全体グルコン', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/MrebenggHnZ2', 'アーカイブ'],
    ['AIエージェント構築コースグルコン', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/r7jXjWcTAINd', 'アーカイブ'],
    ['AIコンサルコースグルコン', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/U250smE1yyGX', 'アーカイブ'],
    ['生成AI入門コースグルコン', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/kW8DYeQenQpn', 'アーカイブ'],
    ['SEOライティングコースグルコン', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/jLF3M2LjgH1j', 'アーカイブ'],
    ['法人営業コース（オンライン編）', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/hm2EmMNPoDK2', 'アーカイブ'],
    ['0→1達成コースグルコン', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/Tl0ZzZM6h9Ct', 'アーカイブ'],
    ['サクセスラーニング勉強会', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/I088tdVHixN8', 'アーカイブ'],
    ['ショート動画コースグルコン', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/gZNM6dLcZBT8', 'アーカイブ'],
    ['動画編集コースグルコン', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/h3wjh9fs7VD3', 'アーカイブ'],
    ['動画編集セミナー', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/MHKGefzYnogW', 'アーカイブ'],
    ['AIセミナー', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/wRpeX0wDzeKK', 'アーカイブ'],
    ['事業構築セミナー', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/6NDK0oqrVyWj', 'アーカイブ'],
    ['スキルプラス入門セミナー', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/saJLvVViNvHy', 'アーカイブ'],
    ['パソコンセミナー', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/UyGhW4Atxg28', 'アーカイブ'],
    ['ゴール設定セミナー', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/HaecSM5hSwsh', 'アーカイブ'],
    ['成果者報告会', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/kkPCc50YlugX', 'アーカイブ'],
    ['マインド強化グルコン', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/dZR2KeQJb8Q7', 'アーカイブ'],
    ['プロンプト作成道場', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/rYFnL27MIyMG', 'アーカイブ'],
    ['【スキルプラススタートダッシュ】月報フィードバックグルコン', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/WaIreWHJptHN', 'アーカイブ'],
    ['【スキルプラス スタンダード】月報フィードバックグルコン', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/ZG4REvMFHfpT', 'アーカイブ'],
    ['エリート/プライム会員限定みかみグルコン', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/WqkBJPQLXtO4', 'アーカイブ'],
    ['【セミナー】コンテンツ販売0→１  30万の商品の作り方徹底解説セミナー', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/mmGiCPHDlivf', 'アーカイブ'],
    ['【セミナー】「売れる」商品の作り方セミナー', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/Gj8liiJngPOM', 'アーカイブ'],
    ['【セミナー】セールスの原理原則セミナー', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/dXK0EqI7bhyk', 'アーカイブ'],
    ['【セミナー】Notionのビジネス活用術＆情報整理の勉強会', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/TGKbRv9Tk4m9', 'アーカイブ'],
    ['「あなただから」で選ばれるブランディングの本質', 'https://school.addness.co.jp/members/BQys60HDeOWP/course/LdPk2VMQK8Mw', 'アーカイブ'],
  ];

  var allData = [header].concat(data);
  sheet.getRange(1, 1, allData.length, header.length).setValues(allData);

  // ヘッダー書式
  var headerRange = sheet.getRange(1, 1, 1, header.length);
  headerRange.setFontWeight('bold');
  headerRange.setBackground('#4a86c8');
  headerRange.setFontColor('#ffffff');
  sheet.setFrozenRows(1);
  sheet.setTabColor('#e91e63');

  // 列幅調整
  sheet.setColumnWidth(1, 400);  // 講座名
  sheet.setColumnWidth(2, 500);  // リンク
  sheet.setColumnWidth(3, 120);  // カテゴリ

  Logger.log('受講生サイト講座データ投入完了: ' + data.length + '件');
}

// ===================================================================
// サクセスラーニング アクションマップデータ投入
// ===================================================================

function populateSLS(ss) {
  var sheet = ss.getSheetByName(SHEET_NAMES.KB_SLS);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAMES.KB_SLS);
  }
  sheet.clear();

  var header = ['コース名', 'アクションマップ名', '登録リンク'];

  // ※SLS API から取得した公開中アクションマップ（2026/04/02）
  var data = [
    // === Instagram運用代行コース ===
    ['Instagram運用代行コース', '【☆1】Instagramの基本を理解しよう！', 'https://student.success-learning.ai/maps/81dcff69-5ef5-4141-8c3e-fbd35b908423'],
    ['Instagram運用代行コース', '【☆4】Instagramの運用代行ができる様になろう！', 'https://student.success-learning.ai/maps/40763b70-9f7e-41a4-a249-fa6b9c5c33ac'],

    // === SEO入門コース ===
    ['SEO入門コース', '【☆3】SEO記事をつくってみよう！', 'https://student.success-learning.ai/maps/e43f92a1-8b60-45eb-bdc0-e62a675a1e5c'],

    // === SNSマーケターコース ===
    ['SNSマーケターコース', '【☆7】市場リサーチをしよう！', 'https://student.success-learning.ai/maps/a63e44b4-af00-4964-8734-f0970672a28f'],
    ['SNSマーケターコース', '【☆7】コンセプトメイクをしよう！', 'https://student.success-learning.ai/maps/39cd9d6a-45b6-4df2-9635-ab5f6fd6b6ae'],

    // === SNS入門コース ===
    ['SNS入門コース', 'スマホでリール動画を編集しよう', 'https://student.success-learning.ai/maps/45e04910-f0f9-49be-ad6e-132aba24b010'],

    // === ゴール設定コース ===
    ['ゴール設定コース', '【☆1】ゴール設定コース', 'https://student.success-learning.ai/maps/b9c332e6-59cd-44fa-9bf4-5ae144ed125e'],

    // === スキルプラス入門コース ===
    ['スキルプラス入門コース', '【☆1】スキルプラス入門コース', 'https://student.success-learning.ai/maps/3c16ac5d-5bd2-46a5-aaa1-45de657b4d7b'],

    // === デザイナーコース ===
    ['デザイナーコース', '【☆2】デザインの基礎を身につけよう', 'https://student.success-learning.ai/maps/1cd40a2d-1901-45ed-969e-ad08a5c8280d'],

    // === ビジネス入門コース ===
    ['ビジネス入門コース', '【☆1】ビジネスチャットツールを使えるようにしよう！', 'https://student.success-learning.ai/maps/dadd24b5-1263-441b-8bc4-d039a24bed83'],

    // === マインドセットコース ===
    ['マインドセットコース', '【☆1】生成AI時代を生き抜くGiverマインドを習得しよう！', 'https://student.success-learning.ai/maps/8f4870cc-4015-4e63-8782-21a53acaf118'],

    // === 動画編集入門コース ===
    ['動画編集入門コース', '【☆2】CapCutを使ってショート動画を作成する', 'https://student.success-learning.ai/maps/600a3532-4cd7-4c14-902c-27b024dd6af0'],
    ['動画編集入門コース', '【☆4】ビジネス系動画を完成しよう', 'https://student.success-learning.ai/maps/cadb1004-059d-4cc5-b218-7e8760193739'],

    // === 営業代行コース ===
    ['営業代行コース', '【☆4】コンサルティングセールス基礎を理解しよう', 'https://student.success-learning.ai/maps/323cccf9-d00d-4e40-bfad-aa15ba69dd12'],

    // === 導線構築コース ===
    ['導線構築コース', '【☆6】公式LINEを活用したリストマーケを始めよう', 'https://student.success-learning.ai/maps/64614d41-ce77-4450-9528-8530056e72ee'],

    // === 広告マーケターコース ===
    ['広告マーケターコース', '【☆4】STEP1：広告で勝てるビジネスモデルを設計しよう！', 'https://student.success-learning.ai/maps/7b1a958d-d349-46db-b3db-91e8b7496faf'],
    ['広告マーケターコース', '【☆5】STEP2：売れる販売導線を最小構成で構築しよう！', 'https://student.success-learning.ai/maps/4fa846e6-be18-4052-997f-008e242db5e5'],

    // === 広告入門コース ===
    ['広告入門コース', '【☆1】STEP0：アドプロ入会後のセットアップを完了させよう！', 'https://student.success-learning.ai/maps/f2344470-e849-42bd-b626-512c445ca2cb'],

    // === 広告運用代行コース ===
    ['広告運用代行コース', '【☆2】STEP1：初めてのクリエイティブを完成させよう！', 'https://student.success-learning.ai/maps/1a167125-7925-4a21-bc4a-4087ec18b1ec'],
    ['広告運用代行コース', '【☆3】STEP2：特別単価アフィリエイトで0→1達成しよう！', 'https://student.success-learning.ai/maps/f969efb9-ff71-4070-b9c6-334a68f6090a'],

    // === 案件獲得コース ===
    ['案件獲得コース', '【☆1】クラウドワークスにアカウント登録しよう', 'https://student.success-learning.ai/maps/3ce02a46-50b3-43b8-8355-825fd5eadd42'],
    ['案件獲得コース', '【☆5】法人営業できるようになろう', 'https://student.success-learning.ai/maps/f8df1726-c5d4-4cfc-906b-9cf51c8e670d'],
    ['案件獲得コース', '【☆5】動画編集で案件を1件納品しよう', 'https://student.success-learning.ai/maps/5ae0e48c-270d-4c43-9bfb-cee68555f943'],

    // === 業務効率化コース ===
    ['業務効率化コース', '【☆2】Googleスプレッドシートで業務効率化', 'https://student.success-learning.ai/maps/f947c8ac-bd83-41ae-9ccd-f095c3cb93c1'],
    ['業務効率化コース', '【☆4】Google Apps Scriptで業務自動化する', 'https://student.success-learning.ai/maps/caac8172-550f-48fa-b0fb-61906540de44'],
    ['業務効率化コース', '【☆4】自分の業務をCursorで完全自動化できるようになろう', 'https://student.success-learning.ai/maps/83603cf5-35f6-4b09-a7f8-169f92a12859'],

    // === 生成AIコース ===
    ['生成AIコース', '【☆3】プロンプト設計を身につけて思い通りの出力をしよう！', 'https://student.success-learning.ai/maps/931fc457-433d-4737-a7c6-e9c354b5c6bc'],
    ['生成AIコース', '【☆4】アドネス式のプロンプト設計を身につけよう', 'https://student.success-learning.ai/maps/27caa85d-54e5-41b3-8237-f717f88ac07d'],
    ['生成AIコース', '【☆4】チャットボットを構築しよう！', 'https://student.success-learning.ai/maps/3a5f5cc7-dc9d-4f4c-9aa8-8939f7c335e6'],
    ['生成AIコース', '【☆4】Claude Codeでチャットボット付きHPを作れるようになる', 'https://student.success-learning.ai/maps/93dc883e-0cc7-4ea2-8603-e2c56ba55250'],
    ['生成AIコース', '【☆4】生成AIでWebサイトをつくろう！', 'https://student.success-learning.ai/maps/9e67b6f3-be48-4436-a55a-cf02ff90d24d'],
    ['生成AIコース', '【☆5】"案件が取れる"提案資料を作れるようになろう', 'https://student.success-learning.ai/maps/c06b6560-d722-4c5b-b272-0dfaa6abac9b'],
    ['生成AIコース', '【☆5】AIエージェントでスライドを自動生成できるようになる', 'https://student.success-learning.ai/maps/ed9297ec-c66f-404e-b60f-98c2c84c273c'],
    ['生成AIコース', '【☆6】【Remotion × Cursor】AIで完全自動で動画を制作する', 'https://student.success-learning.ai/maps/50c9143d-354c-42d4-8d2a-c7b538ca00b4'],
    ['生成AIコース', '【☆6】AIエージェントで電話営業を自動化できるようになる', 'https://student.success-learning.ai/maps/0dc45ab1-8900-428d-b627-c32f3b2f2500'],
    ['生成AIコース', '【☆6】AIエージェントでクライアント対応を半自動化できるようになる', 'https://student.success-learning.ai/maps/a1a5d416-efd3-41c9-ad52-fda9e3ac513f'],
    ['生成AIコース', '【☆6】AIエージェントで図解デザインできるようになる', 'https://student.success-learning.ai/maps/112cd1a4-79ab-4cc5-8c11-6f825063fed0'],

    // === 生成AI入門コース ===
    ['生成AI入門コース', '【☆2】生成AIに触れてみよう', 'https://student.success-learning.ai/maps/952c9e08-0243-422b-b5ed-d793f1a36f27'],
    ['生成AI入門コース', '【☆2】生成AIで、SNSに投稿できるショート動画を作ってみよう！', 'https://student.success-learning.ai/maps/b4573580-6270-4ef1-aef8-3825153faa87'],
    ['生成AI入門コース', '【☆2】ChatGPTとCanvaで漫画を作れるようになろう！', 'https://student.success-learning.ai/maps/45112039-5457-42e9-a011-c275a6352215'],
    ['生成AI入門コース', '【☆2】X（旧Twitter）の半自動投稿システムを作ってみよう！', 'https://student.success-learning.ai/maps/ec670b02-9d89-4b6f-9538-7d131b412179'],

    // === 起業コース ===
    ['起業コース', '【☆5】PMFを達成しよう', 'https://student.success-learning.ai/maps/4eb65259-7f15-433b-babb-f7c80a670f9c'],

    // === 起業入門コース ===
    ['起業入門コース', '【☆4】STEP1：起業の基本的な考え方を理解する', 'https://student.success-learning.ai/maps/40e02a89-78b0-4620-94ec-63020874119f'],

    // === 𝕏運用コース ===
    ['𝕏運用（旧Twitter）コース', '【☆3】X（Twitter）の基本を理解して運用を開始しよう', 'https://student.success-learning.ai/maps/7bddf015-4c6f-4b9d-8d23-e8602c1e5f9b']
  ];

  var allData = [header].concat(data);
  sheet.getRange(1, 1, allData.length, header.length).setValues(allData);

  // ヘッダー書式
  var headerRange = sheet.getRange(1, 1, 1, header.length);
  headerRange.setFontWeight('bold');
  headerRange.setBackground('#2e7d32');
  headerRange.setFontColor('#ffffff');
  sheet.setFrozenRows(1);
  sheet.setTabColor('#4caf50');

  // 列幅調整
  sheet.setColumnWidth(1, 200);  // コース名
  sheet.setColumnWidth(2, 400);  // アクションマップ名
  sheet.setColumnWidth(3, 500);  // 登録リンク

  Logger.log('サクセスラーニングデータ投入完了: ' + data.length + '件');
}

// ===================================================================
// 運用データ投入
// ===================================================================

function populateOps(ss) {
  var sheet = ss.getSheetByName(SHEET_NAMES.KB_OPS);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAMES.KB_OPS);
  }
  sheet.clear();

  var header = ['項目名', '対象プラン', '内容/リンク', 'メモ'];

  // [項目名, 対象プラン, 内容/リンク, メモ]
  var data = [
    // === 毎日作業会 予約リンク ===
    // ※サポートLINE予約リンクと同一URLのため統合
    ['毎日作業会予約リンク', 'SPS',
     'https://liff.line.me/2003656933-EYB9YZXY?liff_id=2003656933-EYB9YZXY&is=hNrtsfhHb5&option_key=dIRQXb9NJ6',
     'スタートダッシュプラン用'],
    ['毎日作業会予約リンク', 'STD',
     'https://liff.line.me/2004742833-AV57pLzn?liff_id=2004742833-AV57pLzn&is=6XjqD2e2s7&option_key=zXSiswW84P',
     'スタンダードプラン用'],
    ['毎日作業会予約リンク', 'ELT',
     'https://liff.line.me/2005958135-7M1BOgGN?liff_id=2005958135-7M1BOgGN&is=Qqz9YJAw0S&option_key=TrQ9r2AZM8',
     'エリートプラン用'],
    ['毎日作業会予約リンク', 'PRM',
     'https://liff.line.me/2005958160-JXbWpz8p?liff_id=2005958160-JXbWpz8p&is=Q4qaUHj0kE&option_key=TB9U3Lg3oR',
     'プライムプラン用'],

    // === Zoom情報 ===
    ['毎日作業会 Zoomリンク', '全プラン',
     'URL: https://us06web.zoom.us/j/4368162313?pwd=Cabzya0ByNZFAqcRwHiTKKgfaK6vTg.1\nID: 436 816 2313\nパス: WzYXQ9',
     '毎日作業会・グルコン共通'],

    // === コワーキングスペース ===
    ['コワーキングスペース', '全プラン',
     '〒160-0004 東京都新宿区四谷4丁目10-12 四谷SfidaBase1F\n営業時間: 全日10:00〜20:00',
     '作業専用スペース。講師・スタッフ常駐なし。'],

    // === サポートLINE対応時間 ===
    ['サポートLINE対応時間', '全プラン',
     '10時〜20時',
     ''],

    // === 毎日作業会 開催時間 ===
    ['毎日作業会開催時間', '全プラン',
     '毎日11時〜22時',
     ''],

    // === サクセスラーニング ログインURL ===
    ['サクセスラーニング ログインURL', '全プラン',
     'https://student.success-learning.ai/login',
     'IDとパスワードでログイン'],

    // === ゴール設定1on1 予約リンク ===
    ['ゴール設定1on1 予約リンク', 'STD',
     'https://liff.line.me/2004742833-AV57pLzn?liff_id=2004742833-AV57pLzn&is=sgLhdmzrT6&option_key=P63qorTEvf',
     'ゴール設定1on1の予約用（スタンダード生）'],
    ['ゴール設定1on1 予約リンク', 'PRM',
     'https://liff.line.me/2005958160-JXbWpz8p?liff_id=2005958160-JXbWpz8p&is=eOzckgIrbH&option_key=T1IXrXEvog',
     'ゴール設定1on1の予約用（プライム生）'],

    // === オリエンテーション予約リンク ===
    ['オリエンテーション予約リンク', 'STD',
     'https://liff.line.me/2004742833-AV57pLzn?liff_id=2004742833-AV57pLzn&is=sgLhdmzrT6&option_key=0ytLRUhuTe',
     'オリエンテーション予約用（スタンダード生）'],
    ['オリエンテーション予約リンク', 'PRM',
     'https://liff.line.me/2005958160-JXbWpz8p?liff_id=2005958160-JXbWpz8p&is=eOzckgIrbH&option_key=XPJaeY0lkd',
     'オリエンテーション予約用（プライム生）'],

    // === Addness（タスク管理ツール） ===
    ['Addness（タスク管理ツール）', '全プラン',
     'https://hp.addness.com/\n使い方動画: https://www.loom.com/share/8939c528755f4e4fbb7f751b0196b7ac',
     'タスク管理におすすめ'],

    // === 参考資料 ===
    ['ガチで使えるプロンプトカタログ400選', '全プラン',
     'https://www.notion.so/addness/Midjourney-400-9014d6070e124f1da8e67d823be11d1d',
     'Notion'],
    ['DALL-E 3活用ガイド（プロンプト50選）', '全プラン',
     'https://www.notion.so/addness/DALL-E-3-50-41d898f445a04fd680cb0e553862fe31',
     'Notion'],
    ['AI副業スキルガイド（副業スキル30選）', '全プラン',
     'https://www.notion.so/addness/AI-30-9e0bd9e8ea344383b715f7054e93e6bd',
     'Notion'],
    ['生産性向上ガイド（拡張機能TOP20）', '全プラン',
     'https://www.notion.so/addness/TOP20-1f60aa17d23d417ea03b7fcf74789943',
     'Notion'],
    ['AI系マネタイズ事例集', '全プラン',
     'https://school.addness.co.jp/members/BQys60HDeOWP/course/QSmB9fIBzsoL',
     '受講生サイト'],

    // === 採用情報 ===
    ['アドネス株式会社 採用情報', '全プラン',
     'https://school.addness.co.jp/members/BQys60HDeOWP/course/2SJS7uaN6C3y',
     '受講生サイト内']
  ];

  var allData = [header].concat(data);
  sheet.getRange(1, 1, allData.length, header.length).setValues(allData);

  // ヘッダー書式
  var headerRange = sheet.getRange(1, 1, 1, header.length);
  headerRange.setFontWeight('bold');
  headerRange.setBackground('#4a86c8');
  headerRange.setFontColor('#ffffff');
  sheet.setFrozenRows(1);
  sheet.setTabColor('#ff9800');

  // 列幅調整
  sheet.setColumnWidth(1, 250);  // 項目名
  sheet.setColumnWidth(2, 80);   // 対象プラン
  sheet.setColumnWidth(3, 500);  // 内容/リンク
  sheet.setColumnWidth(4, 200);  // メモ

  Logger.log('運用データ投入完了: ' + data.length + '件');
}
