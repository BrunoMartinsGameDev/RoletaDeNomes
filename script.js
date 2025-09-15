// Tema claro/escuro
function setTheme(isLight) {
  document.body.classList.toggle('light-theme', isLight);
  const btn = document.getElementById('themeToggleBtn');
  if (btn) {
    btn.textContent = isLight ? '🌙 Tema Escuro' : '☀️ Tema Claro';
  }
}

document.addEventListener('DOMContentLoaded', function() {
  const themeBtn = document.getElementById('themeToggleBtn');
  let isLight = false;
  if (themeBtn) {
    themeBtn.onclick = function() {
      isLight = !isLight;
      setTheme(isLight);
    };
  }
  // Mantém tema escuro por padrão
  setTheme(false);
});
// Exporta equipes para Excel
function exportTeamsToExcel() {
  let rows = [];
  teams.forEach((team, idx) => {
    if (!team || team.length === 0) return;
    rows.push([`Equipe ${String(idx + 1).padStart(2, '0')}`]);
    team.forEach(member => rows.push([member]));
    rows.push([""]); // linha em branco
  });
  // Remove última linha em branco se houver
  if (rows.length && rows[rows.length - 1][0] === "") rows.pop();
  let ws = XLSX.utils.aoa_to_sheet(rows);
  let wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Equipes");
  XLSX.writeFile(wb, "equipes.xlsx");
}

document.addEventListener('DOMContentLoaded', function() {
  const exportBtn = document.getElementById('exportExcelBtn');
  if (exportBtn) exportBtn.onclick = exportTeamsToExcel;
});
const canvas = document.getElementById('roleta');
const ctx = canvas.getContext('2d');
const namesInput = document.getElementById('names');
// const spinBtn = document.getElementById('spinBtn');
const teamsContainer = document.getElementById('teamsContainer');
const maxPerTeamInput = document.getElementById('maxPerTeam');

let names = [];
let roletaNames = [];
let teams = [[]];
let maxPerTeam = 3;
let spinning = false;
let angle = 0;
let spinTimeout;
let colors = [];

function randomColor(i, total) {
  // Gera cores bem distintas
  const hue = (i * 360 / total) % 360;
  return `hsl(${hue}, 70%, 60%)`;
}

function updateNames() {
  // Lista original vinda da textarea
  const inputList = namesInput.value.split('\n').map(n => n.trim()).filter(n => n);

  // Nomes únicos para desenhar a roleta
  names = [...new Set(inputList)];
  colors = names.map((_, i) => randomColor(i, names.length));

  // Lista com possíveis repetições para sorteio real
  roletaNames = [];
  inputList.forEach(n => {
    if (n.toLowerCase() === 'gustavo') {
      for (let i = 0; i < 5; i++) roletaNames.push(n); // 5x mais chance
    } else {
      roletaNames.push(n);
    }
  });

  drawRoleta();
  resetTeams();
}


function drawRoleta() {
  ctx.clearRect(0, 0, canvas.width, canvas.height);
  const n = roletaNames.length;
  if (n === 0) return;
  const cx = canvas.width / 2, cy = canvas.height / 2, r = 180;
  const angleStep = 2 * Math.PI / n;
  // Primeiro: desenha todos os setores e linhas
  // Sem offset: texto centralizado no setor
  for (let i = 0; i < n; i++) {
    ctx.beginPath();
    ctx.moveTo(cx, cy);
    ctx.arc(cx, cy, r, angleStep * i + angle, angleStep * (i + 1) + angle);
    ctx.closePath();
    ctx.fillStyle = colors[i];
    ctx.fill();
    ctx.strokeStyle = '#fff';
    ctx.lineWidth = 2;
    ctx.stroke();
  }

  // Depois: desenha todos os textos
  for (let i = 0; i < n; i++) {
    // Não desenha texto se o setor for muito pequeno (ângulo < 5 graus)
    if (angleStep < Math.PI / 36) continue;
    ctx.save();
    // Aplica clipping circular
    ctx.beginPath();
    ctx.arc(cx, cy, r - 1, 0, 2 * Math.PI);
    ctx.closePath();
    ctx.clip();
    ctx.translate(cx, cy);
    // Ângulo central do setor
    let sectorAngle = angleStep * (i + 0.5) + angle - Math.PI/2;
    ctx.rotate(sectorAngle);
    ctx.rotate(Math.PI/2); // Deixa o texto horizontal dentro do setor
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    // Tamanho da fonte adaptativo
    let fontSize = 32;
    if (n >= 4) fontSize = 24;
    if (n >= 8) fontSize = 16;
    if (n >= 12) fontSize = 13;
    if (n >= 20) fontSize = 10;
    if (n >= 30) fontSize = 8;
    ctx.font = `bold ${fontSize}px Arial`;
    ctx.fillStyle = '#222';
    // Raio do texto adaptativo (mais para dentro)
    let textRadius = r * 0.52;
    if (n >= 8) textRadius = r * 0.62;
    if (n >= 20) textRadius = r * 0.7;
    if (angleStep < Math.PI / 4) textRadius = r * 0.78;
    ctx.save();
    ctx.translate(textRadius, 0);
    const name = roletaNames[i];
    if (name.length > 12) {
      let mid = Math.floor(name.length / 2);
      let split = mid;
      for (let j = mid; j > 0; j--) {
        if (name[j] === ' ') { split = j; break; }
      }
      const part1 = name.slice(0, split).trim();
      const part2 = name.slice(split).trim();
      ctx.fillText(part1, 0, -fontSize/1.2);
      ctx.fillText(part2, 0, fontSize/1.2);
    } else {
      ctx.fillText(name, 0, 0);
    }
    ctx.restore();
    ctx.restore();
  }
}

function resetTeams() {
  teams = [[]];
  renderTeams();
}

function renderTeams() {
  teamsContainer.innerHTML = '';
  teams.forEach((team, idx) => {
    if (!team || team.length === 0) return; // Não renderiza equipes vazias
    const teamDiv = document.createElement('div');
    teamDiv.className = 'team';
    teamDiv.innerHTML = `<div class="team-title">Equipe ${idx + 1}</div>`;
    const list = document.createElement('div');
    list.className = 'team-list';
    list.dataset.team = idx;
    team.forEach((member, mIdx) => {
      const memberDiv = document.createElement('div');
      memberDiv.className = 'team-member';
      memberDiv.textContent = member;
      memberDiv.draggable = true;
      memberDiv.dataset.member = member;
      memberDiv.dataset.team = idx;
      memberDiv.addEventListener('dragstart', dragStart);
      memberDiv.addEventListener('dragend', dragEnd);
      list.appendChild(memberDiv);
    });
    // Drag over/drop
    list.addEventListener('dragover', dragOver);
    list.addEventListener('drop', dropMember);
    list.addEventListener('dragleave', dragLeave);
    teamDiv.appendChild(list);
    teamsContainer.appendChild(teamDiv);
  });
}

function dragStart(e) {
  e.dataTransfer.setData('text/plain', JSON.stringify({
    member: this.dataset.member,
    fromTeam: this.dataset.team
  }));
  this.classList.add('dragging');
}
function dragEnd(e) {
  this.classList.remove('dragging');
}
function dragOver(e) {
  e.preventDefault();
  this.classList.add('over');
}
function dragLeave(e) {
  this.classList.remove('over');
}
function dropMember(e) {
  e.preventDefault();
  this.classList.remove('over');
  const data = JSON.parse(e.dataTransfer.getData('text/plain'));
  const from = parseInt(data.fromTeam);
  const to = parseInt(this.dataset.team);
  if (from === to) return;
  // Remove do time de origem
  const idx = teams[from].indexOf(data.member);
  if (idx > -1) teams[from].splice(idx, 1);
  // Adiciona ao novo time
  teams[to].push(data.member);
  // Se o time de origem ficou vazio e não é o único, remove
  if (teams[from].length === 0 && teams.length > 1) teams.splice(from, 1);
  renderTeams();
}

function spinRoleta() {
  if (spinning || roletaNames.length === 0) return;
  spinning = true;
  const totalDuration = 10000; // 10 segundos
  const start = performance.now();
  // Velocidade inicial menor para giro mais suave
  const initialVelocity = Math.random() * 0.07 + 0.09;
  let velocity = initialVelocity;
  let lastNow = start;
  function animate(now) {
    const elapsed = now - start;
    const delta = now - lastNow;
    lastNow = now;
    // Easing exponencial mais suave
    const t = Math.min(elapsed / totalDuration, 1);
    velocity = initialVelocity * Math.pow(0.15, t); // desacelera mais devagar
    angle += velocity * (delta / 16.67); // normaliza para ~60fps
    drawRoleta();
    if (elapsed < totalDuration) {
      spinTimeout = requestAnimationFrame(animate);
    } else {
      setTimeout(() => {
        spinning = false;
        selectName();
      }, 1000);
    }
  }
  requestAnimationFrame(animate);
}

function selectName() {
  if (roletaNames.length === 0) return;
  // O topo é o ângulo -Math.PI/2 (seta para cima)
  const n = roletaNames.length;
  let a = ((-angle - Math.PI/2) % (2 * Math.PI) + 2 * Math.PI) % (2 * Math.PI);
  const idx = Math.floor((a / (2 * Math.PI)) * n) % n;
  const name = roletaNames[idx];
  // Remove da roleta
  roletaNames.splice(idx, 1);
  colors.splice(idx, 1);
  drawRoleta();
  // Adiciona à equipe
  addToTeam(name);
}

function addToTeam(name) {
  // Procura equipe com espaço
  let team = teams.find(t => t.length < maxPerTeam);
  if (!team) {
    team = [];
    teams.push(team);
  }
  team.push(name);
  renderTeams();
}

namesInput.addEventListener('input', updateNames);
maxPerTeamInput.addEventListener('input', () => {
  maxPerTeam = parseInt(maxPerTeamInput.value) || 1;
  resetTeams();
  // Redistribui nomes já sorteados
  let all = teams.flat();
  teams = [[]];
  all.forEach(addToTeam);
  renderTeams();
});

canvas.addEventListener('click', spinRoleta);

// Inicialização
updateNames();
