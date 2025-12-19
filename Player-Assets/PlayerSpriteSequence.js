/* PlayerSpriteSequence.js
   Provee utilidades para cargar secuencias de sprites y reproducirlas a un FPS dado.
   Usar desde otros scripts: window.PlayerSpriteSequence.loadSequence(...)
*/
(function(global){
  function loadImage(url){
    return new Promise(function(resolve,reject){
      const img = new Image(); img.src = url;
      img.onload = ()=>resolve(img);
      img.onerror = ()=>reject(new Error('No pudo cargarse '+url));
    });
  }

  function zeroPad(n, width){
    const s = n.toString();
    return s.padStart(width,'0');
  }

  async function loadSequence(folder, baseName, start, end, padWidth){
    const frames = [];
    for(let i=start;i<=end;i++){
      const name = baseName + zeroPad(i,padWidth) + '.png';
      const url = folder.replace(/\/+$/,'') + '/' + name;
      frames.push(await loadImage(url));
    }
    return frames;
  }

  class SequencePlayer{
    constructor(frames, fps=30, loop=true){
      this.frames = frames || [];
      this.fps = fps;
      this.loop = loop;
      this.time = 0;
      this.playing = false;
      this.current = 0;
    }
    play(){ this.playing = true; }
    stop(){ this.playing = false; this.time = 0; this.current = 0; }
    update(dt){
      if(!this.playing || !this.frames.length) return;
      this.time += dt;
      const frameDuration = 1/this.fps;
      while(this.time >= frameDuration){
        this.time -= frameDuration;
        this.current++;
        if(this.current >= this.frames.length){
          if(this.loop) this.current = 0; else { this.current = this.frames.length - 1; this.playing = false; }
        }
      }
    }
    getFrame(){ return this.frames[this.current]; }
  }

  global.PlayerSpriteSequence = {
    loadImage,
    loadSequence,
    SequencePlayer
  };
})(window);
