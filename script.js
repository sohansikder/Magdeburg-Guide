// ===== Scroll Reveal Animation =====
const revealElements = document.querySelectorAll('.reveal');

const revealObserver = new IntersectionObserver((entries) => {
  entries.forEach(entry => {
    if (entry.isIntersecting) {
      entry.target.classList.add('visible');
    }
  });
}, { threshold: 0.1, rootMargin: '0px 0px -40px 0px' });

revealElements.forEach(el => revealObserver.observe(el));


// ===== Navbar Scroll Effect =====
const navbar = document.getElementById('navbar');
const backToTop = document.getElementById('backToTop');
const progressBar = document.getElementById('progressBar');

window.addEventListener('scroll', () => {
  const scrollY = window.scrollY;
  const docHeight = document.documentElement.scrollHeight - window.innerHeight;
  const progress = (scrollY / docHeight) * 100;

  // Navbar
  navbar.classList.toggle('scrolled', scrollY > 50);

  // Progress bar
  progressBar.style.width = progress + '%';

  // Back to top
  backToTop.classList.toggle('visible', scrollY > 400);
});


// ===== Back to Top =====
backToTop.addEventListener('click', () => {
  window.scrollTo({ top: 0, behavior: 'smooth' });
});


// ===== Mobile Navigation =====
const navToggle = document.getElementById('navToggle');
const navLinks = document.getElementById('navLinks');

navToggle.addEventListener('click', () => {
  navToggle.classList.toggle('open');
  navLinks.classList.toggle('open');
});

// Close mobile nav on link click
navLinks.querySelectorAll('a').forEach(link => {
  link.addEventListener('click', () => {
    navToggle.classList.remove('open');
    navLinks.classList.remove('open');
  });
});


// ===== Active Nav Link on Scroll =====
const sections = document.querySelectorAll('section[id]');
const navLinksList = document.querySelectorAll('.nav-link');

const sectionObserver = new IntersectionObserver((entries) => {
  entries.forEach(entry => {
    if (entry.isIntersecting) {
      const id = entry.target.id;
      navLinksList.forEach(link => {
        link.classList.toggle('active', link.getAttribute('href') === `#${id}`);
      });
    }
  });
}, { threshold: 0.3, rootMargin: '-80px 0px -50% 0px' });

sections.forEach(s => sectionObserver.observe(s));


// ===== Accordion / FAQ =====
document.querySelectorAll('.accordion-header').forEach(header => {
  header.addEventListener('click', () => {
    const item = header.parentElement;
    const body = header.nextElementSibling;
    const isOpen = item.classList.contains('open');

    // Close all others
    document.querySelectorAll('.accordion-item').forEach(ai => {
      ai.classList.remove('open');
      ai.querySelector('.accordion-body').style.maxHeight = null;
    });

    // Toggle current
    if (!isOpen) {
      item.classList.add('open');
      body.style.maxHeight = body.scrollHeight + 'px';
    }
  });
});


// ===== Checklist =====
const CHECKLIST_KEY = 'magdeburg-guide-checklist';

function loadChecklist() {
  try {
    return JSON.parse(localStorage.getItem(CHECKLIST_KEY)) || {};
  } catch {
    return {};
  }
}

function saveChecklist(state) {
  localStorage.setItem(CHECKLIST_KEY, JSON.stringify(state));
}

function updateChecklistProgress() {
  const items = document.querySelectorAll('.checklist-item');
  const checked = document.querySelectorAll('.checklist-item.checked');
  const progressEl = document.getElementById('checklistProgress');
  const totalEl = document.getElementById('checklistTotal');
  const bar = document.getElementById('checklistBar');

  if (progressEl) progressEl.textContent = checked.length;
  if (totalEl) totalEl.textContent = items.length;
  if (bar) bar.style.width = (items.length > 0 ? (checked.length / items.length) * 100 : 0) + '%';
}

function initChecklist() {
  const state = loadChecklist();
  const items = document.querySelectorAll('.checklist-item');

  items.forEach(item => {
    const id = item.dataset.id;
    if (state[id]) {
      item.classList.add('checked');
    }

    item.addEventListener('click', () => {
      item.classList.toggle('checked');
      const currentState = loadChecklist();
      if (item.classList.contains('checked')) {
        currentState[id] = true;
      } else {
        delete currentState[id];
      }
      saveChecklist(currentState);
      updateChecklistProgress();
    });
  });

  updateChecklistProgress();
}

initChecklist();


// ===== Hero Particles =====
function createParticles() {
  const container = document.getElementById('particles');
  if (!container) return;

  const colors = ['#f59e0b', '#3b82f6', '#10b981', '#a78bfa', '#ec4899'];

  for (let i = 0; i < 30; i++) {
    const particle = document.createElement('div');
    particle.classList.add('particle');
    particle.style.left = Math.random() * 100 + '%';
    particle.style.animationDuration = (8 + Math.random() * 12) + 's';
    particle.style.animationDelay = Math.random() * 10 + 's';
    particle.style.width = (2 + Math.random() * 4) + 'px';
    particle.style.height = particle.style.width;
    particle.style.background = colors[Math.floor(Math.random() * colors.length)];
    container.appendChild(particle);
  }
}

createParticles();
