/* GoalSpriteSequence.js
   Gestiona la carga y reproducción de la animación de goals (puerta/portal).
   Exposición global: `GoalSpriteSequence.loadFrames` y `GoalSpriteSequence.Goal`.
*/
(function(global){
  async function loadFrames(folder, baseName, start, end, padWidth){
    if(!global.PlayerSpriteSequence) throw new Error('PlayerSpriteSequence requerido');
    return await global.PlayerSpriteSequence.loadSequence(folder, baseName, start, end, padWidth);
  }

  class Goal{
    constructor(col, row, target, frames){
      this.col = col; this.row = row; this.target = target || null;
      this.frames = frames || [];
      this.player = new global.PlayerSpriteSequence.SequencePlayer(this.frames, 30, false);
      this.activated = false; // started playing
      this.finished = false;
    }
    play(){ if(this.activated) return; this.activated = true; this.player.stop(); this.player.play(); }
    update(dt){ if(this.activated && !this.finished){ this.player.update(dt); if(!this.player.playing) this.finished = true; }}
    getFrame(){ return this.player.getFrame(); }
    isPlaying(){ return this.activated && this.player.playing; }
  }

  global.GoalSpriteSequence = { loadFrames, Goal };
})(window);
