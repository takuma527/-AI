import './App.css';

const CTA_TEXT = '無料相談を予約する';

const worries = [
  'ChatGPTを登録したけれど、質問の仕方がわからない',
  '画像生成AIや動画生成AIに興味はあるが、使い方が不安',
  'CanvaとAIを組み合わせて投稿画像を作ってみたい',
  'SNS発信を効率化したいが、何から整えればいいかわからない',
  '仕事の資料作成や文章作成をAIで効率化したい',
  '副業にAIを活かしたいが、自分に合う使い方がわからない',
  '無料動画や本だけでは続かない',
  'まわりに質問できる人がいない',
];

const supportCards = [
  {
    title: '3ヶ月間の個別サポート',
    text: '短期間で詰め込むのではなく、実際に使いながら少しずつ慣れていくための期間を確保します。',
  },
  {
    title: '月2回のオンラインミーティング',
    text: '進捗確認、疑問解消、次に取り組む内容の整理を行います。画面共有を使いながら操作も確認できます。',
  },
  {
    title: '24時間以内返信のチャットサポート',
    text: '学習中に出てきた質問をチャットで相談できます。一人で止まってしまう時間を減らします。',
  },
  {
    title: '目的別の個別カリキュラム',
    text: '仕事、SNS、副業、制作、学習など、目的に合わせて必要なAI活用を組み合わせます。',
  },
];

const topics = [
  ['ChatGPT活用', '質問の作り方、文章作成、アイデア出し、要約、資料作成、業務効率化などを学びます。'],
  ['Canva活用', 'SNS投稿画像、資料、バナー、チラシなどをAI機能も使いながら効率よく作成します。'],
  ['画像生成AI', 'イメージに近い画像を作るための指示文の考え方や制作への活用方法を学びます。'],
  ['動画生成AI', '短い動画やSNS向け素材の作成など、初心者でも試しやすい範囲から扱います。'],
  ['SNS発信', '投稿アイデア、文章作成、画像作成、投稿計画など、発信を続けやすくするAI活用を学びます。'],
  ['仕事効率化', 'メール文、議事録、資料構成、リサーチ整理、タスク管理などにAIを取り入れます。'],
  ['副業活用', '経験や得意分野を整理し、AIを使って発信・制作・提案準備を進める方法を学びます。'],
];

const reasons = [
  ['目的に合わせて内容を設計', '最初に「何にAIを使いたいか」を整理し、今のレベルや生活スタイルに合わせて学習内容を組み立てます。'],
  ['月2回の面談で迷いを整理', '情報が多すぎて次に何をすればよいかわからない状態を避けるため、進捗や疑問を一緒に確認します。'],
  ['チャットで質問できる安心感', '操作中の疑問や、作った文章・画像への相談などをチャットで質問できます。返信は24時間以内を目安に行います。'],
];

const flow = [
  ['無料相談', '現在の状況、AIでやってみたいこと、不安に感じていることをお聞きします。'],
  ['目的整理・個別カリキュラム設計', '仕事、SNS、副業、制作などの目的に合わせて、3ヶ月で取り組む内容を設計します。'],
  ['オンラインミーティング', '月2回の面談で、操作方法の確認、課題の整理、作成物へのフィードバックを行います。'],
  ['チャットサポート', '面談以外の時間も、疑問点や相談事項をチャットで確認できます。'],
  ['実践・振り返り', '学んだことを仕事、SNS、制作、副業準備などに取り入れながら、自分に合う使い方を見つけます。'],
];

const recommended = [
  'AIに興味はあるが、何から始めればよいかわからない方',
  'ChatGPTを登録したけれど、活用方法がわからない方',
  '仕事の文章作成や資料作成を効率化したい方',
  'CanvaやAIを使ってSNS投稿画像を作りたい方',
  '画像生成AIや動画生成AIを試してみたい方',
  'SNS発信を継続しやすくしたい方',
  '副業の準備にAIを取り入れてみたい方',
  '本や動画だけでは続かず、相談できる相手がほしい方',
];

const faq = [
  ['AIをまったく使ったことがなくても大丈夫ですか？', 'はい、大丈夫です。AI塾は初心者向けの個別サポートです。アカウント登録後の基本操作や、ChatGPTへの質問の仕方など、基礎から確認しながら進めます。'],
  ['ChatGPTを登録しただけで、ほとんど使えていません。それでも参加できますか？', 'はい、参加できます。登録したものの使い方がわからない方に向けて、目的に合わせてよく使う場面から少しずつ練習します。'],
  ['決まったカリキュラムはありますか？', '全員共通で一方的に進めるカリキュラムではありません。無料相談や初回ヒアリングで目的を確認し、必要なテーマを組み合わせて個別に設計します。'],
  ['仕事で使いたいのですが、具体的な相談もできますか？', 'はい、可能です。メール文、資料構成、議事録、リサーチ整理、文章作成など、業務に取り入れやすいAI活用を一緒に考えます。'],
  ['SNS発信や画像制作にAIを使いたいです。対応していますか？', 'はい、対応しています。投稿アイデア、文章作成、Canvaでの画像制作、画像生成AIの使い方など、目的に合わせてサポートします。'],
  ['どのくらい時間を取る必要がありますか？', '月2回のオンラインミーティングに加えて、学んだ内容を試す時間を少しずつ確保していただくと進めやすくなります。'],
  ['受講すれば同じ結果になりますか？', '成果や習得度には個人差があります。AI塾では、目的に合わせた学習設計と個別サポートを通じて、AIを実践しやすい環境づくりを行います。'],
  ['料金はどこで確認できますか？', '料金や詳細条件は、無料相談時にご案内します。目的やサポート内容が合うかを確認したうえでご検討いただけます。'],
  ['無料相談だけでも大丈夫ですか？', 'はい、大丈夫です。無料相談は、AI塾がご自身の目的や状況に合っているかを確認するための時間です。無理な勧誘は行いません。'],
];

function CtaButton({ variant = 'primary' }: { variant?: 'primary' | 'light' }) {
  return (
    <a className={`cta-button cta-button--${variant}`} href="#consultation">
      {CTA_TEXT}
    </a>
  );
}

function SectionLabel({ children }: { children: React.ReactNode }) {
  return <p className="section-label">{children}</p>;
}

function App() {
  return (
    <div className="lp-page">
      <header className="site-header">
        <a className="brand" href="#top" aria-label="AI塾 トップへ">
          <span className="brand-mark">AI</span>
          <span>AI塾</span>
        </a>
        <nav className="header-nav" aria-label="主要ナビゲーション">
          <a href="#service">サービス</a>
          <a href="#faq">FAQ</a>
          <CtaButton variant="primary" />
        </nav>
      </header>

      <main id="top">
        <section className="hero section">
          <div className="hero-copy">
            <SectionLabel>Beginner AI Support</SectionLabel>
            <h1>AIを、あなたの目的に合わせて一緒に学ぶ3ヶ月。</h1>
            <p className="lead">
              ChatGPT・Canva・画像生成AI・動画生成AI・SNS発信・仕事効率化まで、初心者の方にもわかりやすく個別サポートします。
            </p>
            <p>
              AIに興味はあるけれど、何から始めればいいかわからない。ChatGPTを登録したものの、思うように使いこなせていない。そんな方に向けて、AI塾では一人ひとりの目的やペースに合わせた3ヶ月の個別サポートを行います。
            </p>
            <div className="hero-actions">
              <CtaButton />
              <span>初心者歓迎・オンライン対応</span>
            </div>
          </div>
          <div className="hero-panel" aria-label="AI塾のサポート概要">
            <div className="chat-card chat-card--left">ChatGPTの質問づくりを一緒に整理</div>
            <div className="chat-card chat-card--right">Canva・画像・動画生成も目的別に</div>
            <div className="support-summary">
              <strong>3ヶ月個別サポート</strong>
              <ul>
                <li>月2回オンライン面談</li>
                <li>24時間以内返信のチャット</li>
                <li>目的別カリキュラム</li>
              </ul>
            </div>
          </div>
        </section>

        <section className="section problem-section">
          <SectionLabel>Problem</SectionLabel>
          <h2>AIを始めたいのに、こんなことで止まっていませんか？</h2>
          <p className="section-intro">
            ツールの種類が多く、情報もどんどん増えるため、初心者ほど「自分には何が必要なのか」が見えにくくなりがちです。
          </p>
          <div className="check-grid">
            {worries.map((worry) => (
              <div className="check-card" key={worry}>{worry}</div>
            ))}
          </div>
          <div className="soft-message">一人で悩まず、目的に合わせて一つずつ整理しながら進められます。</div>
          <CtaButton />
        </section>

        <section className="section service-section" id="service">
          <SectionLabel>Service</SectionLabel>
          <h2>AI塾とは</h2>
          <p className="section-intro">
            AI初心者のための、3ヶ月個別サポート型AIスクールです。全員が同じ内容を同じ順番で学ぶのではなく、最初に目的や現在の状況をヒアリングし、必要な内容を組み合わせて学習プランを設計します。
          </p>
          <div className="card-grid card-grid--four">
            {supportCards.map((card) => (
              <article className="feature-card" key={card.title}>
                <div className="icon-bubble">✓</div>
                <h3>{card.title}</h3>
                <p>{card.text}</p>
              </article>
            ))}
          </div>
        </section>

        <section className="section topics-section">
          <SectionLabel>Topics</SectionLabel>
          <h2>あなたの目的に合わせて、必要なAI活用を学べます</h2>
          <p className="section-intro">
            すべての方に同じ内容を詰め込むのではなく、今の課題や今後やってみたいことに合わせて学習内容を選びます。
          </p>
          <div className="card-grid topics-grid">
            {topics.map(([title, text]) => (
              <article className="topic-card" key={title}>
                <span className="topic-icon">◆</span>
                <h3>{title}</h3>
                <p>{text}</p>
              </article>
            ))}
          </div>
          <CtaButton />
        </section>

        <section className="section reasons-section">
          <SectionLabel>Why AI Juku</SectionLabel>
          <h2>初心者でも続けやすい、3つの理由</h2>
          <div className="reason-grid">
            {reasons.map(([title, text], index) => (
              <article className="reason-card" key={title}>
                <span>{String(index + 1).padStart(2, '0')}</span>
                <h3>{title}</h3>
                <p>{text}</p>
              </article>
            ))}
          </div>
          <CtaButton variant="light" />
        </section>

        <section className="section flow-section">
          <SectionLabel>Flow</SectionLabel>
          <h2>3ヶ月の流れ</h2>
          <p className="section-intro">
            最初に目的を整理し、必要なテーマを決めたうえでサポートを進めます。学びっぱなしではなく、実際に手を動かしながら取り入れやすい形を一緒に探します。
          </p>
          <div className="timeline">
            {flow.map(([title, text], index) => (
              <article className="timeline-item" key={title}>
                <span className="timeline-number">{index + 1}</span>
                <div>
                  <h3>{title}</h3>
                  <p>{text}</p>
                </div>
              </article>
            ))}
          </div>
        </section>

        <section className="section recommend-section">
          <SectionLabel>Recommended</SectionLabel>
          <h2>AI塾は、こんな方に向いています</h2>
          <div className="recommend-card">
            {recommended.map((item) => (
              <div className="check-card" key={item}>{item}</div>
            ))}
          </div>
          <p className="note-box">
            すぐに大きな変化を約束するものを求めている方や、学習や実践の時間をまったく取れない方には合わない場合があります。無料相談で、現在の状況や目的に合わせて確認できます。
          </p>
        </section>

        <section className="section future-section">
          <SectionLabel>Goal</SectionLabel>
          <h2>3ヶ月後に目指すのは、AIを自分で使い続けられる状態です</h2>
          <div className="before-after">
            <div>
              <span>Before</span>
              <h3>何から始めればいいかわからない</h3>
              <p>ツールや情報が多く、自分に必要な使い方が見えにくい状態。</p>
            </div>
            <div>
              <span>After</span>
              <h3>目的に合わせてAIを試せる</h3>
              <p>質問し、試し、改善する流れを身につけ、自分の仕事や発信に取り入れやすくします。</p>
            </div>
          </div>
          <p className="small-note">習得度や活用範囲には個人差があります。一人ひとりの目的やペースに合わせて、無理のない実践をサポートします。</p>
        </section>

        <section className="section consultation-section" id="consultation">
          <div className="consultation-card">
            <SectionLabel>Free Consultation</SectionLabel>
            <h2>まずは無料相談で、あなたに合うAIの学び方を整理しませんか？</h2>
            <p>
              現在のAI経験、やってみたいこと、仕事やSNSで困っていることをお聞きします。そのうえで、AI塾でどのようなサポートができるかをお伝えします。
            </p>
            <CtaButton variant="light" />
            <p className="small-note">無理な勧誘は行いません。目的がまだ曖昧でも大丈夫です。</p>
          </div>
        </section>

        <section className="section faq-section" id="faq">
          <SectionLabel>FAQ</SectionLabel>
          <h2>よくある質問</h2>
          <div className="faq-list">
            {faq.map(([question, answer]) => (
              <details className="faq-item" key={question}>
                <summary>{question}</summary>
                <p>{answer}</p>
              </details>
            ))}
          </div>
        </section>

        <section className="section final-cta-section">
          <SectionLabel>Start</SectionLabel>
          <h2>AIを一人で悩まず、あなたの目的に合わせて始めましょう</h2>
          <p>
            AIの学び方は一つではありません。仕事に使いたい方、SNS発信に使いたい方、副業の準備に使いたい方、まずはChatGPTに慣れたい方。それぞれに合う進め方があります。
          </p>
          <CtaButton />
          <div className="trust-row">
            <span>初心者歓迎</span>
            <span>目的に合わせて個別設計</span>
            <span>オンライン対応</span>
          </div>
        </section>
      </main>

      <footer className="footer">
        <div>
          <strong>AI塾</strong>
          <p>初心者向け3ヶ月個別AIサポート</p>
        </div>
        <div className="footer-links">
          <a href="#consultation">{CTA_TEXT}</a>
          <a href="#top">トップへ戻る</a>
        </div>
      </footer>

      <div className="mobile-sticky-cta">
        <CtaButton />
      </div>
    </div>
  );
}

export default App;
