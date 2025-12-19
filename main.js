/* main.js - Lógica del juego */
(function(){
  const TILE_SIZE = 64; // cada casilla ahora 64x64
  const MOVE_SPEED = 10 * 60; // velocidad base: 10 px/frame @60fps -> 600 px/s (ajustable)
  const GRAVITY = 3000; // px/s^2
  const JUMP_V = -1000; // impulso inicial de salto (px/s)

  const canvas = document.getElementById('game');
  const ctx = canvas.getContext('2d');

  let map = {rows:0,cols:0,cells:[]};
  let brickImg = null;
  let spikeImg = null;
  let brick0Img = null;

  const keys = {left:false,right:false,up:false};

  // Player
  const player = {
    x:0,y:0,w:TILE_SIZE,h:TILE_SIZE, vx:0,vy:0, dir:1, onGround:false, alive:true,
    idleSeq:null, walkSeq:null, jumpSeq:null, jumpReverseSeq:null, currentSeq:null,
    visible:true, controlsDisabled:false
  };

  let particles = [];
  let goalFrames = null;
  let platforms = [];
  let _platformDebugFrames = 0;
  let waypointPoints = {}; // letter -> [{col,row}]
  let startOverlayActive = false;
  let currentLevelPath = '/Levels/Level.xlsx';
  let deathCount = 0;
  let goalsEnsured = false;
  let deadSnd = null;
  let jumpSnd = null;
  let stepSnd = null;
  let levelpassSnd = null;
  let _debugBuffer = '';
  let debugOverlayActive = false;
  let levelList = [];

  // fade overlay when loading a level
  let fadeAlpha = 0;
  let fadeElapsed = 0;
  let fadeDuration = 0.6; // segundos
  let fading = false;

  function spawnDeathParticles(cx,cy){
    particles = [];
    const count = 60;
    for(let i=0;i<count;i++){
      const angle = i * 0.3; // spiral
      const speed = 100 + Math.random()*200;
      particles.push({
        x: cx,
        y: cy,
        vx: Math.cos(angle) * speed * (0.5 + Math.random()*0.8),
        vy: Math.sin(angle) * speed * (0.5 + Math.random()*0.8),
        life: 2 + Math.random(),
        size: 2 + Math.random()*3,
        age: 0,
        color: 'red'
      });
    }
  }

  function updateParticles(dt){
    const g = 1500;
    for(let p of particles){
      p.vy += g * dt;
      p.x += p.vx * dt;
      p.y += p.vy * dt;
      p.vx *= 0.995;
      p.vy *= 0.995;
      p.age += dt;
    }
    particles = particles.filter(p=>p.age < p.life);
  }

  function drawParticles(){
    for(let p of particles){
      ctx.fillStyle = p.color;
      ctx.beginPath();
      ctx.arc(p.x, p.y, p.size, 0, Math.PI*2);
      ctx.fill();
    }
  }

  function setCanvasSize(cols,rows){
    canvas.width = cols * TILE_SIZE;
    canvas.height = rows * TILE_SIZE;
  }

  function tileAtColRow(col,row){
    if(row<0 || col<0 || row>=map.rows || col>=map.cols) return '0';
    return map.cells[row][col] || '0';
  }

  function worldToTile(x){ return Math.floor(x / TILE_SIZE); }

  function isSpikeTile(cell){
    if(cell === null || cell === undefined) return false;
    const s = String(cell).trim().toUpperCase();
    return s === '2' || s === 'B' || s === 'C' || s === 'D' || s === 'F';
  }

  // Comprueba si hay un tile sólido justo debajo de los pies del jugador
  function checkOnGround(){
    const leftX = player.x + 1;
    const rightX = player.x + player.w - 1;
    const leftCol = worldToTile(leftX);
    const rightCol = worldToTile(rightX);
    const footRow = worldToTile(player.y + player.h + 1);
    for(let c = leftCol; c <= rightCol; c++){
      if(tileAtColRow(c, footRow) === '1') return true;
    }
    return false;
  }

  // Simple AABB collision with tiles
  function resolveCollisions(dx,dy){
    // horizontal
    if(dx !== 0){
      const newX = player.x + dx;
      const left = worldToTile(newX);
      const right = worldToTile(newX + player.w - 1);
      const top = worldToTile(player.y);
      const bottom = worldToTile(player.y + player.h - 1);
      for(let r=top;r<=bottom;r++){
        for(let c=(dx>0?right:left); c<= (dx>0?right:left); c++){
          if(tileAtColRow(c,r) === '1'){
            if(dx>0) player.x = c * TILE_SIZE - player.w; else player.x = (c+1)*TILE_SIZE;
            player.vx = 0;
            dx = 0;
          }
        }
      }
      if(dx!==0) player.x += dx;
    }
    // vertical
    if(dy !== 0){
      const newY = player.y + dy;
      const left = worldToTile(player.x);
      const right = worldToTile(player.x + player.w -1);
      const top = worldToTile(newY);
      const bottom = worldToTile(newY + player.h -1);
      for(let c=left;c<=right;c++){
        for(let r=(dy>0?bottom:top); r<= (dy>0?bottom:top); r++){
          if(tileAtColRow(c,r) === '1'){
            if(dy>0){ player.y = r * TILE_SIZE - player.h; player.vy = 0; player.onGround = true; }
            else { player.y = (r+1)*TILE_SIZE; player.vy = 0; }
            dy = 0;
          }
        }
      }
      if(dy!==0){ player.y += dy; player.onGround = false; }
    }
  }

  function loadLevel(){
    const defaultPath = '/Levels/Level.xlsx';
    const path = arguments[0] || defaultPath;
    currentLevelPath = path;
    // start fade-in white
    fading = true; fadeAlpha = 1; fadeElapsed = 0;
    return fetch(path).then(r=>r.arrayBuffer()).then(data=>{
      const wb = XLSX.read(data, {type:'array'});
      const first = wb.SheetNames[0];
      const sheet = wb.Sheets[first];
      const rows = XLSX.utils.sheet_to_json(sheet, {header:1, raw:false});
      // Normalize rows into strings
      map.rows = rows.length;
      map.cols = rows.reduce((m,r)=>Math.max(m, r.length||0), 0);
      map.cells = [];
      map.bgTiles = [];
      map.bgImages = [];
      map.playables = [];
      map.music = null;
      map.musicRequiresStart = false;
      map.goals = [];
      map.permaDeath = false;
      // reset platform definitions/waypoints so subsequent loadLevel calls don't accumulate
      map._platformDefs = [];
      map._platformRouteMap = {};
      waypointPoints = {};
      for(let r=0;r<map.rows;r++){
        map.cells[r] = [];
        for(let c=0;c<map.cols;c++){
          const cell = (rows[r] && rows[r][c] !== undefined) ? String(rows[r][c]).trim() : '0';
          map.cells[r][c] = cell || '0';
          // waypoint marker like (A)
          const wp = /^\(([A-Z])\)$/.exec(map.cells[r][c]);
          if(wp){
            const letter = wp[1];
            if(!waypointPoints[letter]) waypointPoints[letter] = [];
            waypointPoints[letter].push({col:c,row:r});
            map.cells[r][c] = '0';
            continue;
          }
          // background pipe '|' -> Brick0 (non-collidable background)
          if(map.cells[r][c] === '|'){
            if(!map.bgTiles[r]) map.bgTiles[r] = [];
            map.bgTiles[r][c] = 'Brick0';
            if(!map.bgImages[r]) map.bgImages[r] = [];
            map.bgImages[r][c] = 'Brick0';
            map.cells[r][c] = '0';
            continue;
          }

          // quoted resource "Name.ext" -> try image in /PlayUsable and attempt to load PlayUsable/Name/game.js
          const quoted = /^"(.+)"$/.exec(map.cells[r][c]);
          if(quoted){
            const filename = quoted[1];
            // if quoted resource is audio, treat as level music that requires user start
            if(/\.(mp3|wav)$/i.test(filename)){
              map.music = '/PlayUsable/' + filename;
              map.musicRequiresStart = true;
              map.cells[r][c] = '0';
              continue;
            }
            if(!map.bgTiles[r]) map.bgTiles[r] = [];
            map.bgTiles[r][c] = filename; // draw from /PlayUsable/filename
            if(!map.bgImages[r]) map.bgImages[r] = [];
            const img = new Image();
            img.crossOrigin = 'anonymous';
            img.onload = ()=>{ /* image loaded, keep it */ };
            img.onerror = ()=>{ map.bgImages[r][c] = null; };
            img.src = '/PlayUsable/' + filename;
            map.bgImages[r][c] = img;
            // attempt to locate a playable module under PlayUsable/<basename>/game.js
            const base = filename.replace(/\.[^.]+$/, '');
            (async ()=>{
              try{
                // check if module exists via fetch before import to avoid uncaught import errors
                const modPath = `/PlayUsable/${base}/game.js`;
                const res = await fetch(modPath, {method:'GET'});
                if(!res.ok) return;
                const code = await res.text();
                const blob = new Blob([code], {type:'text/javascript'});
                const url = URL.createObjectURL(blob);
                const mod = await import(url);
                URL.revokeObjectURL(url);
                if(mod && typeof mod.init === 'function'){
                  const inst = {module:mod, col:c, row:r};
                  try{ mod.init(); }catch(e){}
                  map.playables.push(inst);
                }
              }catch(e){ /* ignore if not present */ }
            })();
            map.cells[r][c] = '0';
            continue;
          }

          // audio filename directly (mp3/wav) -> set as level music
          if(/\.(mp3|wav)$/i.test(map.cells[r][c])){
            map.music = '/PlayUsable/' + map.cells[r][c];
            map.cells[r][c] = '0';
            continue;
          }

          // detect platform/route pair like '1(AA)' or '2(AB)'
          const platPair = /^([12])\(([A-Z]{2})(?::(\d+))?\)$/i.exec(map.cells[r][c]);
          if(platPair){
            const tileT = platPair[1];
            const letters = platPair[2].toUpperCase();
            const a = letters.charAt(0);
            const b = letters.charAt(1);
            const speedOverride = platPair[3] ? parseInt(platPair[3], 10) : null;
            // Use a composite key combining tile number and letter so different numbered
            // platforms don't collide when they share the same letter.
            const key = tileT + '_' + a;
            if(a === b){
              // this cell defines the initial platform (id = key)
              if(!map._platformDefs) map._platformDefs = [];
              map._platformDefs.push({tile:tileT, id:key, col:c, row:r, speed: speedOverride});
            } else {
              // this cell is a waypoint for platform id 'key' labeled 'b'
              if(!map._platformRouteMap) map._platformRouteMap = {};
              if(!map._platformRouteMap[key]) map._platformRouteMap[key] = [];
              map._platformRouteMap[key].push({label:b, col:c, row:r});
            }
            map.cells[r][c] = '0';
            continue;
          }

          // detect goal tag A[...] pattern
          const m = /^A\[(.*)\]$/i.exec(map.cells[r][c]);
          if(m){
            const inner = (m[1]||'').trim();
            let target = null;
            if(!inner) target = 'Level.xlsx';
            else if(/^\d+$/.test(inner)) target = `Level${inner}.xlsx`;
            else target = `Level${inner}.xlsx`;
            map.goals.push({col:c,row:r,target:target,obj:null});
            console.log('Found goal at', c, r, 'target=', target);
            map.cells[r][c] = '0';
            continue;
          }
          // bare 'A' means default Level.xlsx
          if(map.cells[r][c].toUpperCase() === 'A'){
            const target = 'Level.xlsx';
            map.goals.push({col:c,row:r,target:target,obj:null});
            console.log('Found goal (bare A) at', c, r, 'target=', target);
            map.cells[r][c] = '0';
            continue;
          }
          if(/perma/i.test(map.cells[r][c])){
            map.permaDeath = true;
            map.cells[r][c] = '0';
          }
          if(map.cells[r][c].toUpperCase() === 'P'){
            // spawn player centered horizontally in tile, feet aligned to bottom of tile
            player.x = c * TILE_SIZE + Math.floor((TILE_SIZE - player.w) / 2);
            player.y = r * TILE_SIZE + TILE_SIZE - player.h;
            map.cells[r][c] = '0';
          }
        }
      }
      setCanvasSize(map.cols, map.rows);
      // create goal objects if frames are loaded
      if(map.goals && goalFrames){
        ensureGoals();
        goalsEnsured = true;
      } else {
        goalsEnsured = false;
      }
      // create platforms from defs and link waypoints
      platforms = [];
      if(map._platformDefs){
        for(const def of map._platformDefs){
          const startX = def.col * TILE_SIZE;
          const startY = def.row * TILE_SIZE;
          const id = def.id;
          // collect waypoints (sorted by label)
          let pts = [];
          if(map._platformRouteMap && map._platformRouteMap[id]){
            const list = map._platformRouteMap[id].slice().sort((a,b)=> a.label.localeCompare(b.label));
            for(const p of list) pts.push({col:p.col, row:p.row});
          }
          // remove any waypoint that is exactly at the start tile (would cause zero-distance)
          pts = pts.filter(pp => !(pp.col === def.col && pp.row === def.row));
          // Build route so platform moves from start -> waypoints...
          // Note: we DO NOT append the start at the end; when the platform reaches
          // the last waypoint it will instantly teleport back to its start (A).
          let route = pts.map(p=>({x: p.col * TILE_SIZE, y: p.row * TILE_SIZE}));
          // remove any route points equal to the start position (A)
          route = route.filter(pt => !(pt.x === startX && pt.y === startY));
          // remove consecutive duplicate points
          route = route.filter((pt, idx, arr) => {
            if(idx === 0) return true;
            return !(pt.x === arr[idx-1].x && pt.y === arr[idx-1].y);
          });
          // append the start position so the platform moves back to A instead of teleporting
          if(route.length > 0){
            const last = route[route.length - 1];
            if(!(last.x === startX && last.y === startY)){
              route.push({x: startX, y: startY});
            }
          }
          const img = (def.tile === '1') ? brickImg : spikeImg;
          const defaultTilesPerSecond = 7;
          const tilesPerSecond = (def.speed && Number.isFinite(def.speed)) ? def.speed : defaultTilesPerSecond;
          const speedPx = tilesPerSecond * TILE_SIZE;
          const platObj = {id:id || ('P'+platforms.length), tile:def.tile, x:startX, y:startY, startX:startX, startY:startY, w:TILE_SIZE, h:TILE_SIZE, route:route, routeIndex:0, speed: speedPx, vx:0, vy:0, img:img, deadly:(def.tile==='2')};
          // if route is empty after filtering, warn (platform will stay still)
          if(!platObj.route || platObj.route.length === 0){
            console.warn('Platform', platObj.id, 'has no valid waypoints and will not move');
          }
          platforms.push(platObj);
        }
      }
      // diagnostic log: inspect created platforms and route map
      console.log('platformDefs:', map._platformDefs);
      console.log('platformRouteMap:', map._platformRouteMap);
      console.log('platforms:', platforms);
      console.log('map.goals:', map.goals);
      console.log('music:', map.music, 'requiresStart:', map.musicRequiresStart);
      // reset player state and particles
      player.alive = true; particles = [];
      player.visible = true;
      player.controlsDisabled = false;
      // clear held keys to avoid sticky input across level loads
      keys.left = false; keys.right = false; keys.up = false;
      player.vx = 0; player.vy = 0;
      // handle level music: if map.music set and different from currently playing, update
      if(map.music){
        if(window.levelMusicPath !== map.music){
          try{
            if(!window.levelAudio) window.levelAudio = new Audio();
            window.levelAudio.src = map.music;
            window.levelAudio.loop = true;
            // If the level requires user-start, do not auto-play; show overlay instead
            if(!map.musicRequiresStart){
              window.levelAudio.play().catch(()=>{});
            } else {
              // mark overlay active so user must click to start
              startOverlayActive = true;
            }
            window.levelMusicPath = map.music;
          }catch(e){ console.error('No se pudo reproducir musica',e); }
        }
      } else {
        // if no music declared on this level, keep existing music playing
      }
      // verify music resource is reachable (useful for debugging missing files)
      if(map.music){
        (async ()=>{
          try{
            const res = await fetch(map.music, {method:'HEAD'});
            if(!res.ok) console.warn('Level music not reachable:', map.music, res.status);
            else console.log('Level music reachable:', map.music);
          }catch(e){ console.warn('Error fetching level music:', e); }
        })();
      }
      if(player.idleSeq){ player.currentSeq = player.idleSeq; player.currentSeq.play(); }
    });
  }

  function loadAssets(){
    return Promise.all([
      PlayerSpriteSequence.loadImage('/Textures/BrickA.png').then(img=>{ brickImg = img }),
      PlayerSpriteSequence.loadImage('/Textures/BrickB.png').then(img=>{ spikeImg = img }),
      PlayerSpriteSequence.loadImage('/Textures/Brick0.png').then(img=>{ brick0Img = img }),
      PlayerSpriteSequence.loadImage('/Player-Assets/Idle/Idle.png').then(img=>{ player.idleSeq = new PlayerSpriteSequence.SequencePlayer([img],1,true); }),
      PlayerSpriteSequence.loadSequence('/Player-Assets/Walking','Walking',1,13,4).then(frames=>{ player.walkSeq = new PlayerSpriteSequence.SequencePlayer(frames,30,true); }),
      PlayerSpriteSequence.loadSequence('/Player-Assets/Jump','Jump',1,6,4).then(frames=>{ player.jumpSeq = new PlayerSpriteSequence.SequencePlayer(frames,30,false); player.jumpReverseSeq = new PlayerSpriteSequence.SequencePlayer(frames.slice().reverse(),30,false); }),
      // load goal frames and attach Goal objects
      GoalSpriteSequence.loadFrames('/Goal-Assets','Goal',1,7,4).then(frames=>{
        goalFrames = frames;
        console.log('goalFrames count:', frames.length);
        // create any missing goal objects (loadLevel may have run earlier)
        if(map.goals){
          for(let idx=0; idx<map.goals.length; idx++){
            const g = map.goals[idx];
            if(!g.obj){
              try{ g.obj = new GoalSpriteSequence.Goal(g.col, g.row, g.target, frames); console.log('Created Goal obj for', g.col, g.row, 'index', idx); }
              catch(e){ console.warn('Could not create Goal object for', g, e); g.obj = null; }
            }
          }
        }
        console.log('goalFrames loaded, created', (map.goals||[]).length, 'goal objects');
      }).catch(err => { console.error('Error loading goal frames', err); })
    ]);
  }

  function ensureGoals(){
    if(!map.goals || !goalFrames) return;
    for(let i=0;i<map.goals.length;i++){
      const g = map.goals[i];
      if(!g.obj){
        try{ g.obj = new GoalSpriteSequence.Goal(g.col, g.row, g.target, goalFrames); console.log('ensureGoals created for', g.col, g.row); }
        catch(e){ console.warn('ensureGoals failed for', g, e); g.obj = null; }
      }
    }
  }

  async function buildLevelList(){
    const candidates = [];
    candidates.push('Level.xlsx');
    for(let i=1;i<=20;i++) candidates.push(`Level${i}.xlsx`);
    candidates.push('LevelSpecial.xlsx');
    const found = [];
    for(const name of candidates){
      try{
        const url = '/Levels/' + name;
        const res = await fetch(url, {method:'HEAD'});
        if(res.ok) found.push(name);
      }catch(e){}
    }
    levelList = found;
    console.log('DEBUG levelList:', levelList);
    return levelList;
  }

  function showDebugOverlay(){
    if(debugOverlayActive) return;
    debugOverlayActive = true;
    let el = document.getElementById('debugOverlay');
    if(!el){
      el = document.createElement('div'); el.id = 'debugOverlay'; el.style.display = 'flex';
      const panel = document.createElement('div'); panel.className = 'panel';
      const h = document.createElement('h3'); h.textContent = 'Levels'; panel.appendChild(h);
      const ul = document.createElement('ul'); ul.id = 'debugLevelList'; panel.appendChild(ul);
      el.appendChild(panel); document.body.appendChild(el);
    }
    const ul = document.getElementById('debugLevelList'); ul.innerHTML = '';
    if(levelList.length === 0){ const li = document.createElement('li'); li.textContent = '(no levels found)'; ul.appendChild(li); }
    for(const name of levelList){
      const li = document.createElement('li'); li.textContent = name; li.addEventListener('click', ()=>{ hideDebugOverlay(); loadLevel('/Levels/' + name); }); ul.appendChild(li);
    }
    window.addEventListener('keydown', _debugEscapeHandler);
  }

  function hideDebugOverlay(){
    debugOverlayActive = false;
    const el = document.getElementById('debugOverlay'); if(el) el.remove();
    window.removeEventListener('keydown', _debugEscapeHandler);
  }

  function _debugEscapeHandler(e){ if(e.key === 'Escape'){ hideDebugOverlay(); e.preventDefault(); } }

  function updateSequence(dt){
    // If we're currently playing the landing-reverse sequence, let it finish and then go to idle
    if(player.currentSeq === player.jumpReverseSeq){
      if(player.currentSeq) player.currentSeq.update(dt);
      if(!player.currentSeq.playing){ // finished reverse
        player.currentSeq = player.idleSeq; if(player.currentSeq) player.currentSeq.play();
      }
      return;
    }

    // choose sequence for other states
    if(!player.onGround){
      if(player.currentSeq !== player.jumpSeq){ player.currentSeq = player.jumpSeq; player.currentSeq.play(); }
    } else if(player.onGround && Math.abs(player.vx) > 1){
      if(player.currentSeq !== player.walkSeq){ player.currentSeq = player.walkSeq; player.currentSeq.play(); }
    } else {
      if(player.currentSeq !== player.idleSeq){ player.currentSeq = player.idleSeq; player.currentSeq.play(); }
    }
    if(player.currentSeq) player.currentSeq.update(dt);
  }

  function draw(){
    ctx.clearRect(0,0,canvas.width,canvas.height);
    // draw background tiles (Brick0) and PlayUsable images first
    if(map.bgTiles){
      for(let r=0;r<map.rows;r++){
        for(let c=0;c<map.cols;c++){
          const b = map.bgTiles[r] && map.bgTiles[r][c];
          if(!b) continue;
          if(b === 'Brick0' && brick0Img){
            ctx.drawImage(brick0Img, c*TILE_SIZE, r*TILE_SIZE, TILE_SIZE, TILE_SIZE);
          } else {
            const img = (map.bgImages[r] && map.bgImages[r][c]) || null;
            if(img && img.complete && img.naturalWidth > 0){ 
              const iw = img.naturalWidth || TILE_SIZE;
              const ih = img.naturalHeight || TILE_SIZE;
              ctx.drawImage(img, c*TILE_SIZE, r*TILE_SIZE, iw, ih);
            }
          }
        }
      }
    }
    // map (solid tiles)
    for(let r=0;r<map.rows;r++){
      for(let c=0;c<map.cols;c++){
        const cell = map.cells[r][c];
        if(cell === '1' && brickImg){
          ctx.drawImage(brickImg, c*TILE_SIZE, r*TILE_SIZE, TILE_SIZE, TILE_SIZE);
        }
        if(isSpikeTile(cell) && spikeImg){
          ctx.drawImage(spikeImg, c*TILE_SIZE, r*TILE_SIZE, TILE_SIZE, TILE_SIZE);
        }
      }
    }
    // draw goals
    if(map.goals){
      for(let g of map.goals){
        if(!g.obj){
          // show a placeholder if obj missing
          ctx.fillStyle = 'rgba(255,0,255,0.4)';
          ctx.fillRect(g.col * TILE_SIZE, g.row * TILE_SIZE, TILE_SIZE, TILE_SIZE);
          console.warn('Goal object missing at', g.col, g.row);
          continue;
        }
        const frame = g.obj.getFrame();
        if(!frame){
          // still render placeholder if frame not ready
          ctx.fillStyle = 'rgba(0,255,255,0.2)';
          ctx.fillRect(g.col * TILE_SIZE, g.row * TILE_SIZE, TILE_SIZE, TILE_SIZE);
          console.warn('Goal frame missing for goal at', g.col, g.row);
        } else {
          ctx.drawImage(frame, g.col * TILE_SIZE, g.row * TILE_SIZE, TILE_SIZE, TILE_SIZE);
        }
      }
    }
      // draw moving platforms
      for(const plat of platforms){
        if(plat.img){
          try{
            ctx.drawImage(plat.img, plat.x, plat.y, plat.w, plat.h);
          }catch(e){
            ctx.fillStyle = plat.deadly ? '#800' : '#444';
            ctx.fillRect(plat.x, plat.y, plat.w, plat.h);
          }
        } else {
          ctx.fillStyle = plat.deadly ? '#800' : '#444';
          ctx.fillRect(plat.x, plat.y, plat.w, plat.h);
        }
      }
    // player
    if(player.alive && player.currentSeq && player.visible){
      const frame = player.currentSeq.getFrame();
      if(frame){
        ctx.save();
        if(player.dir < 0){
          ctx.translate(player.x + player.w, player.y);
          ctx.scale(-1,1);
          ctx.drawImage(frame, 0, 0, player.w, player.h);
        } else {
          ctx.drawImage(frame, player.x, player.y, player.w, player.h);
        }
        ctx.restore();
      }
    }

    // particles
    drawParticles();
    // UI overlays: deaths (top-right), level (top-left), discord (bottom-right), permadeath (bottom-left)
    // Update HUD DOM elements (outside canvas)
    try{
      const fname = (currentLevelPath || '').split('/').pop() || '';
      const base = fname.replace(/\.xlsx$/i, '') || 'Level';
      let suffix = base.replace(/^Level/i, ''); if(!suffix) suffix = '0';
      const levelEl = document.getElementById('levelLabel');
      const deathsEl = document.getElementById('deathCounter');
      const permaEl = document.getElementById('permaLabel');
      if(levelEl) levelEl.textContent = 'Level [' + suffix + ']';
      if(deathsEl) deathsEl.textContent = 'Deaths: ' + deathCount;
      if(permaEl) permaEl.textContent = 'Permadeath: ' + (map.permaDeath ? 'True' : 'False');
    }catch(e){}
    // start overlay (freeze prompt) drawn here if active
    if(startOverlayActive){
      ctx.save();
      ctx.fillStyle = 'rgba(0,0,0,0.7)';
      ctx.fillRect(0,0,canvas.width,canvas.height);
      ctx.fillStyle = '#fff';
      ctx.font = '28px sans-serif';
      ctx.textAlign = 'center';
      ctx.fillText('Presione para iniciar', canvas.width/2, canvas.height/2);
      ctx.restore();
    }
  }

  let last = performance.now();
  function loop(now){
    const dt = Math.min((now - last)/1000, 0.05); last = now;
    // if start overlay active, pause updates and just render overlay until user starts
    if(startOverlayActive){
      draw();
      requestAnimationFrame(loop);
      return;
    }

    if(debugOverlayActive){ draw(); requestAnimationFrame(loop); return; }

    // if goal frames are loaded but ensureGoals hasn't run for this level, run it once
    if(goalFrames && !goalsEnsured){ ensureGoals(); goalsEnsured = true; }
    // input
    // horizontal input allowed in air
    if(keys.left){ player.vx = -MOVE_SPEED; player.dir = -1; }
    else if(keys.right){ player.vx = MOVE_SPEED; player.dir = 1; }
    else { player.vx = 0; }
    // walking SFX: play loop while on ground and moving
    try{
      const walking = player.onGround && (keys.left || keys.right) && player.alive && !player.controlsDisabled;
      if(walking){ if(stepSnd && stepSnd.paused) stepSnd.play().catch(()=>{}); }
      else { if(stepSnd && !stepSnd.paused) { stepSnd.pause(); stepSnd.currentTime = 0; } }
    }catch(e){}
    // gravity
    player.vy += GRAVITY * dt;
    // attempt movement
    const dx = player.vx * dt;
    const dy = player.vy * dt;
    const wasOnGround = player.onGround;
    resolveCollisions(dx,0);
    resolveCollisions(0,dy);
    // use robust check under feet to decide si estamos en el suelo
    const nowOnGround = checkOnGround();
    player.onGround = nowOnGround;
    if(nowOnGround){ player.vy = 0; }
    // if we landed this frame (was in air, now on ground) then play reverse landing animation
    if(!wasOnGround && nowOnGround){
      if(player.jumpReverseSeq){
        player.currentSeq = player.jumpReverseSeq; player.currentSeq.stop(); player.currentSeq.play();
      } else if(player.idleSeq){
        player.currentSeq = player.idleSeq; player.currentSeq.play();
      }
    }

    // update animation and particles
    if(player.alive) updateSequence(dt);
    updateParticles(dt);

    // update goals animations
    if(map.goals){
      for(let g of map.goals){
        if(g.obj) g.obj.update(dt);
      }
    }

    // update platforms movement
    _platformDebugFrames = Math.min(_platformDebugFrames + 1, 120);
    for(let plat of platforms){
      if(!plat.route || plat.route.length === 0) continue;
      const target = plat.route[plat.routeIndex];
      const dx = target.x - plat.x;
      const dy = target.y - plat.y;
      const dist = Math.hypot(dx,dy);
      // lightweight debug for first frames to spot zero-distance issues
      if(_platformDebugFrames < 60){
        console.log(`PLAT_DEBUG id=${plat.id} start=(${plat.startX},${plat.startY}) target=(${target.x},${target.y}) pos=(${Math.round(plat.x)},${Math.round(plat.y)}) dist=${dist.toFixed(2)} idx=${plat.routeIndex} speed=${plat.speed}`);
      }
      if(dist < 2){
        // reached target -> advance to next (wrap around)
        plat.vx = 0; plat.vy = 0;
        plat.routeIndex = (plat.routeIndex + 1) % plat.route.length;
      } else {
        const nx = dx / dist;
        const ny = dy / dist;
        plat.vx = nx * plat.speed;
        plat.vy = ny * plat.speed;
        plat.x += plat.vx * dt;
        plat.y += plat.vy * dt;
      }
    }

    draw();

    // draw white fade overlay if active (fade-in -> from white to game)
    if(fading){
      fadeElapsed += dt;
      const t = Math.min(fadeElapsed / fadeDuration, 1);
      fadeAlpha = 1 - t;
      if(fadeAlpha <= 0) { fading = false; fadeAlpha = 0; }
      ctx.save();
      ctx.globalAlpha = Math.max(0, Math.min(1, fadeAlpha));
      ctx.fillStyle = '#fff';
      ctx.fillRect(0,0,canvas.width,canvas.height);
      ctx.restore();
    }

    // check spike collision when alive
    if(player.alive){
      const leftCol = worldToTile(player.x + 1);
      const rightCol = worldToTile(player.x + player.w - 1);
      const topRow = worldToTile(player.y + 1);
      const bottomRow = worldToTile(player.y + player.h - 1);
      let hitSpike = false;
      for(let r=topRow;r<=bottomRow && !hitSpike;r++){
        for(let c=leftCol;c<=rightCol;c++){
          if(isSpikeTile(tileAtColRow(c,r))){
            hitSpike = true; break;
          }
        }
      }
      if(hitSpike){
        // kill player
        player.alive = false;
        deathCount++;
        try{ if(deadSnd){ deadSnd.currentTime = 0; deadSnd.play().catch(()=>{}); } }catch(e){}
        const cx = player.x + player.w/2;
        const cy = player.y + player.h/2;
        spawnDeathParticles(cx,cy);
        // after 2s restart: reload level in-memory (no full page reload)
        setTimeout(()=>{
          if(map.permaDeath){
            // permaDeath: load Level.xlsx in-game
            loadLevel('/Levels/Level.xlsx').catch(err=>{ console.error('Error recargando Level.xlsx',err); });
          } else {
            // reload current level in-game
            // restart but keep music playing if same file
            const keepMusic = currentLevelPath;
            loadLevel(currentLevelPath).then(()=>{
              // if map.music matches previously playing track, do nothing; otherwise load handled in loadLevel
            }).catch(err=>{ console.error('Error reiniciando nivel',err); });
          }
        }, 2000);
      }
    }

    // resolve collisions with moving platforms (after static collisions)
    // simple AABB resolution
    for(let plat of platforms){
      const px = plat.x, py = plat.y, pw = plat.w, ph = plat.h;
      const overlapX = Math.max(0, Math.min(player.x + player.w, px + pw) - Math.max(player.x, px));
      const overlapY = Math.max(0, Math.min(player.y + player.h, py + ph) - Math.max(player.y, py));
      if(overlapX > 0 && overlapY > 0){
        if(plat.deadly){
          if(player.alive){
            player.alive = false;
            deathCount++;
            spawnDeathParticles(player.x + player.w/2, player.y + player.h/2);
            setTimeout(()=>{ loadLevel(currentLevelPath); }, 2000);
          }
        } else {
          const prevBottom = (player.y - player.vy*dt) + player.h;
          if(prevBottom <= py + 2){
            player.y = py - player.h;
            player.onGround = true;
            player.vy = 0;
            player.x += plat.vx * dt;
          } else {
            if(player.x < px){ player.x = px - player.w; }
            else { player.x = px + pw; }
            player.vx = 0;
          }
        }
      }
    }

      // check goals collision
      if(map.goals){
        for(let g of map.goals){
          if(!g.obj || g.obj.activated) continue;
          const gx = g.col * TILE_SIZE;
          const gy = g.row * TILE_SIZE;
          const gw = TILE_SIZE;
          const gh = TILE_SIZE;
          // AABB overlap
          if(player.alive && player.visible && player.x < gx + gw && player.x + player.w > gx && player.y < gy + gh && player.y + player.h > gy){
            // enter goal: activate this goal's animation, hide player and disable controls
            player.vx = 0; player.vy = 0;
            player.visible = false;
            player.controlsDisabled = true;
            // force idle sequence and stop other animations so player remains idle/invisible
            try{
              if(player.walkSeq) player.walkSeq.stop();
              if(player.jumpSeq) player.jumpSeq.stop();
              if(player.jumpReverseSeq) player.jumpReverseSeq.stop();
              if(player.idleSeq){ player.currentSeq = player.idleSeq; player.currentSeq.play(); }
            }catch(e){}
            try{ g.obj.play(); }catch(e){}
          }
        }
      }

      // monitor goal finish -> navigate
      if(map.goals){
        for(let g of map.goals){
          if(!g.obj) continue;
          if(g.obj.finished && !g._navigated){
            g._navigated = true;
            // load target level inside the game (no external navigation)
            const tgt = g.target || 'Level.xlsx';
            const url = '/Levels/' + tgt;
            loadLevel(url).catch(err=>{ console.error('Error cargando nivel:', err); });
          }
        }
      }

    requestAnimationFrame(loop);
  }

  function setupInput(){
    window.addEventListener('keydown',(e)=>{
      if(e.key && e.key.length === 1){
        _debugBuffer = (_debugBuffer + e.key.toUpperCase()).slice(-8);
        if(_debugBuffer.endsWith('DEBUG')){
          buildLevelList().then(()=>{ showDebugOverlay(); });
          _debugBuffer = '';
          e.preventDefault();
          return;
        }
      }
        if(startOverlayActive || player.controlsDisabled) return;
      if(e.key === 'ArrowLeft'){ keys.left = true; e.preventDefault(); }
      if(e.key === 'ArrowRight'){ keys.right = true; e.preventDefault(); }
      if(e.key === 'ArrowUp' || e.key === ' '){
        if(player.onGround){ player.vy = JUMP_V; player.onGround = false; if(player.jumpSeq){ player.jumpSeq.stop(); player.jumpSeq.play(); } try{ if(jumpSnd){ jumpSnd.currentTime = 0; jumpSnd.play().catch(()=>{}); } }catch(e){} }
        keys.up = true; e.preventDefault();
      }
    });
    window.addEventListener('keyup',(e)=>{
      if(startOverlayActive || player.controlsDisabled) return;
      if(e.key === 'ArrowLeft'){ keys.left = false; e.preventDefault(); }
      if(e.key === 'ArrowRight'){ keys.right = false; e.preventDefault(); }
      if(e.key === 'ArrowUp' || e.key === ' '){ keys.up = false; e.preventDefault(); }
    });
  }

  // Init
  (async function init(){
    try{
      await loadLevel();
      await loadAssets();
      // preload sfx
      try{
        deadSnd = new Audio('/dead.wav');
        jumpSnd = new Audio('/jump.wav');
        stepSnd = new Audio('/step.wav'); stepSnd.loop = true;
        levelpassSnd = new Audio('/levelpass.wav');
      }catch(e){ console.warn('No se pudieron cargar SFX', e); }
      // default to idle
      player.currentSeq = player.idleSeq; player.currentSeq.play();
      setupInput();
      // If level requested a user-starting audio, activate the overlay
      if(map.musicRequiresStart){
        startOverlayActive = true;
      }
      // start loop
      last = performance.now();
      requestAnimationFrame(loop);
      // click/tap to start audio when overlay active
      window.addEventListener('pointerdown', function onStart(){
        if(!startOverlayActive) return;
        startOverlayActive = false;
        player.controlsDisabled = false;
        try{ if(window.levelAudio){ window.levelAudio.play().catch(()=>{}); } }catch(e){}
        // remove this handler once used
        window.removeEventListener('pointerdown', onStart);
      });
    }catch(err){
      console.error('Error iniciando juego:',err);
      alert('Error iniciando juego: ' + err.message);
    }
  })();

})();
