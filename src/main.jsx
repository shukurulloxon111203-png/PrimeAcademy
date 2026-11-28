import React from 'react'
import { createRoot } from 'react-dom/client'
import './style.css'

const courses = [
  { icon: '💻', title: 'IT va dasturlash', text: 'Web dasturlash, Python va raqamli texnologiyalar.', tag: 'Texnologiya' },
  { icon: '📊', title: 'Biznes va iqtisod', text: 'Biznes fikrlash, moliya va boshqaruv asoslari.', tag: 'Biznes' },
  { icon: '🌐', title: 'Tillar', text: 'Ingliz tili va xalqaro muloqot ko‘nikmalari.', tag: 'Til' },
]
function App() {
  return <>
    <header className="header">
      <a className="brand" href="#home"><span className="brand-mark">P</span><span>Prime<span className="accent">Academy</span></span></a>
      <nav><a href="#courses">Kurslar</a><a href="#about">Biz haqimizda</a><a href="#contact">Aloqa</a></nav>
      <a className="nav-cta" href="#courses">Kurslarni ko‘rish ↗</a>
    </header>
    <main>
      <section className="hero" id="home">
        <div className="hero-copy">
          <div className="eyebrow"><span className="dot"></span> O‘RGANISH • RIVOJLANISH • NATIJA</div>
          <h1>Bilim bilan<br/><span>kelajagingizni</span> yarating.</h1>
          <p>PrimeAcademy — yangi ko‘nikmalarni egallash, maqsadlaringizga erishish va o‘z imkoniyatlaringizni kengaytirish uchun ta’lim platformasi.</p>
          <div className="hero-actions"><a className="primary" href="#courses">Kurslarni boshlash <span>↗</span></a><a className="secondary" href="#about">Batafsil ma’lumot</a></div>
          <div className="hero-note"><span>✦</span> O‘zingizga investitsiya qiling — bugundan boshlang.</div>
        </div>
        <div className="hero-art"><div className="orb"></div><div className="floating-card card-top"><span className="card-icon">✦</span><div><b>O‘sish va rivojlanish</b><small>Har kuni yangi bilim</small></div></div><div className="book-stack"><div className="book book-1">LEARN</div><div className="book book-2">GROW</div><div className="book book-3">CREATE</div></div><div className="floating-card card-bottom"><span className="mini-chart">↗</span><div><b>Yangi imkoniyatlar</b><small>Bilim — kuch</small></div></div><div className="spark spark-a">✦</div><div className="spark spark-b">✧</div></div>
      </section>
      <section className="stats"><div><strong>01</strong><span>O‘rganishni boshlash</span></div><div><strong>∞</strong><span>Rivojlanish imkoniyati</span></div><div><strong>100%</strong><span>Maqsadga yo‘naltirilgan</span></div></section>
      <section className="courses-section" id="courses"><div className="section-head"><div><div className="eyebrow">TA’LIM YO‘NALISHLARI</div><h2>O‘zingizga mos yo‘nalishni tanlang</h2></div><p>Qiziqishingiz va maqsadingizga mos bilimlarni kashf eting.</p></div><div className="course-grid">{courses.map((c,i)=><article className="course" key={c.title}><div className="course-top"><span className="course-icon">{c.icon}</span><span className="course-tag">{c.tag}</span></div><h3>{c.title}</h3><p>{c.text}</p><a href="#contact">Batafsil <span>↗</span></a></article>)}</div></section>
      <section className="about" id="about"><div className="about-badge">PA</div><div><div className="eyebrow">PRIMEACADEMY</div><h2>Ta’lim — eng yaxshi investitsiya.</h2><p>Platforma hozir boshlang‘ich versiyada. Kurslar, ro‘yxatdan o‘tish, shaxsiy kabinet va administrator paneli keyingi bosqichlarda qo‘shilishi mumkin.</p></div></section>
      <section className="contact" id="contact"><div><div className="eyebrow">BIRINCHI QADAM</div><h2>O‘rganishni bugun boshlang.</h2><p>PrimeAcademy rivojlanish yo‘lingizda sizga hamroh bo‘lish uchun.</p></div><a className="primary" href="mailto:hello@primeacademy.uz">Bog‘lanish ↗</a></section>
    </main>
    <footer><a className="brand" href="#home"><span className="brand-mark">P</span><span>Prime<span className="accent">Academy</span></span></a><span>© {new Date().getFullYear()} PrimeAcademy. Barcha huquqlar himoyalangan.</span></footer>
  </>
}

createRoot(document.getElementById('root')).render(<App />)
