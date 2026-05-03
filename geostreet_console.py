# geostreet_console.py
import argparse
import json
import sys
import threading
import webview

HTML_TEMPLATE = """<!doctype html>
<html>
<head>
  <meta charset="utf-8">
  <title>Where am I?</title>
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <meta name="color-scheme" content="dark light">
  <style>
  html,body{height:100%;margin:0;background:#0f172a}
  body{opacity:0;transition:opacity .18s ease}
  :root{
    --bg:#0f172a; --fg:#e5e7eb; --muted:#93c5fd; --gold:#facc15;
    --btn1:#3B82F6; --btn2:#2563EB; --btnText:#ffffff; --shadow:rgba(0,0,0,.35);
    --pill:#f59e0b; --panel:#000000; --panoScale: __SCALE__;
    --green:#10B981; --red:#EF4444;
  }
  *{box-sizing:border-box}
  body{background:var(--bg);color:var(--fg);font:16px/1.4 "Segoe UI",Roboto,Helvetica,Arial,sans-serif;}
  .page{min-height:100%;display:grid;grid-template-rows:auto 1fr auto;}
  .topbar{display:flex;flex-direction:column;align-items:center;justify-content:center;padding:38px 16px 0;gap:12px;}
  .pill{display:flex;align-items:center;justify-content:center;height:clamp(40px,4.3vh,54px);padding:0 22px;border-radius:18px;font-weight:800;font-size:clamp(14px,1.25vw,22px);background:var(--pill);color:#fff;box-shadow:0 10px 24px var(--shadow),inset 0 0 0 1px rgba(255,255,255,.08);user-select:none;}
  .stage{display:grid;place-items:center;padding:10px 18px 80px;}
  .pano-wrap{display:grid;place-items:center;width:min(1050px,96vw);}
  .pano-frame{width:100%;height:520px;background:var(--panel);border:6px solid var(--gold);border-radius:18px;overflow:hidden;box-shadow:0 10px 30px var(--shadow);position:relative;}
  .pano-crop{position:absolute;inset:0;overflow:hidden;display:grid;place-items:center;}
  .pano-scale{position:absolute;inset:0;transform:scale(var(--panoScale));transform-origin:50% 50%;}
  #pano{position:absolute;inset:0;width:100%;height:100%;}

  .answers-outer{width:min(1350px,96vw);margin:16px auto 8px;}
  .answers{display:grid;grid-template-columns:repeat(4,1fr);gap:14px;}
  .btn{
    appearance:none;border:0;cursor:pointer;user-select:none;height:72px;padding:0 14px;text-align:center;
    color:var(--btnText);font-weight:800;line-height:1.2;font-size:clamp(13px,1.05vw,18px);border-radius:20px;
    background:linear-gradient(180deg,var(--btn1),var(--btn2));
    box-shadow:inset 0 0 0 1px rgba(255,255,255,.08),0 10px 22px var(--shadow);
    white-space:nowrap;overflow:hidden;text-overflow:ellipsis;
    transition:transform .08s ease,filter .12s ease, background-color .12s ease;
  }
  .btn:hover{filter:brightness(1.05);}
  .btn:active{transform:translateY(1px) scale(.995);}
  /* tap / minimal motion effect */
  @keyframes press { 0%{transform:scale(1)} 50%{transform:scale(.985)} 100%{transform:scale(1)} }
  .btn.tap{animation:press .18s ease;}
  /* correctness colors */
  .btn.correct{ background:var(--green) !important; }
  .btn.wrong{ background:var(--red) !important; }

  @media (max-width:1100px){.answers{grid-template-columns:repeat(2,1fr);}}
  @media (max-width:560px){.answers{grid-template-columns:1fr}.btn{height:64px}}

  .credit-fixed{position:fixed;left:50%;bottom:18px;transform:translateX(-50%);z-index:9999;display:flex;align-items:center;justify-content:center;padding:0 28px;height:64px;border:0;border-radius:22px;font-weight:800;letter-spacing:.2px;font-size:clamp(14px,1.2vw,22px);color:#fff;background:linear-gradient(180deg,#1f2937,#334155);box-shadow:inset 0 0 0 1px rgba(255,255,255,.06),0 8px 18px var(--shadow);user-select:none;}
  .footer{height:6px;}
  </style>

  <script>
    // Two-frame + settle delay helper
    function _afterFirstPaint(cb){ requestAnimationFrame(()=>requestAnimationFrame(()=>setTimeout(cb,250))); }

    // Consider Street View ready when links exist and we see a canvas/img
    function _whenPanoReady(pano, cb){
      const declareReady = () => _afterFirstPaint(() => {
        const host = document.getElementById('pano');
        let tries = 0;
        (function poll(){
          const ok = !!(host && (host.querySelector('canvas') || host.querySelector('img')));
          if (ok || tries++ > 10) cb(); else setTimeout(poll,120);
        })();
      });
      google.maps.event.addListenerOnce(pano, 'links_changed', declareReady);
    }
  </script>

  <script>
    let POS = { lat: __LAT__, lng: __LNG__ };
    let OPTIONS = __OPTIONS__;
    let TOTAL_TIME = __SECONDS__;
    let POV = { heading: __HEADING__, pitch: __PITCH__, zoom: __ZOOM__ };
    let ROUND_NUM = __ROUND__;
    let ROUND_TOTAL = __TOTAL_ROUNDS__;
    let CORRECT_INDEX = __CORRECT_INDEX__;
    let countdown, ANSWER_LOCKED = false;

    let currentLeft = TOTAL_TIME;
    function _setCredit(txt){ const b = document.getElementById('creditbtn'); if(b) b.textContent = txt; }
    function _setRound(n,t){ ROUND_NUM=Number(n)||1; ROUND_TOTAL=Number(t)||4; setRoundPill(currentLeft); }

    function setRoundPill(timeLeft){
      currentLeft = timeLeft;
      const pill = document.getElementById('hdrpill');
      pill.textContent = "Time left: " + timeLeft + "s | Round " + ROUND_NUM + "/" + ROUND_TOTAL;
    }

    function markTimeout(){
      const nodes = [...document.querySelectorAll('.btn')];
      nodes.forEach((b, j) => { if (j === CORRECT_INDEX) b.classList.add('correct'); });
    }

    function handleAnswer(i){
      if (ANSWER_LOCKED) return;
      ANSWER_LOCKED = true;
      const nodes = [...document.querySelectorAll('.btn')];
      // minimal motion on the pressed button
      if (nodes[i]) nodes[i].classList.add('tap');

      // color feedback
      nodes.forEach((b, j) => {
        if (j === CORRECT_INDEX) b.classList.add('correct');
        else if (j === i) b.classList.add('wrong');
      });

      // show feedback briefly, then report to Python
      setTimeout(() => {
        try { window.pywebview.api.choose(i); } catch(e){}
      }, 700);
    }

    function startTimer(){
      let left = TOTAL_TIME;
      setRoundPill(left);
      countdown = setInterval(() => {
        left -= 1;
        if (left < 0){
          clearInterval(countdown);
          ANSWER_LOCKED = true;
          markTimeout();
          // brief delay to show correct answer, then signal timeout
          setTimeout(() => { try{ window.pywebview.api.timeout(); }catch(e){} }, 700);
          return;
        }
        setRoundPill(left);
      }, 1000);
    }

    function reveal(){ document.body.style.opacity = '1'; }
    function hide(){ document.body.style.opacity = '0'; }

    function buildAnswers(){
      const grid = document.getElementById('answers');
      grid.innerHTML = '';
      OPTIONS.forEach((opt, i) => {
        const b = document.createElement('button');
        b.className = 'btn'; b.title = opt; b.textContent = opt;
        b.onclick = () => handleAnswer(i);
        grid.appendChild(b);
      });
    }

    function init(){
      window.__mapsMounted = true;
      buildAnswers();

      // Optional base map
      new google.maps.Map(document.getElementById('pano'), {
        center: POS, zoom: 12, disableDefaultUI: true, gestureHandling: 'greedy'
      });

      const svService = new google.maps.StreetViewService();
      svService.getPanorama({ location: POS, radius: 50 }, (data, status) => {
        if (status !== 'OK' || !data){
          new google.maps.Map(document.getElementById('pano'), {
            center: POS, zoom: 16, disableDefaultUI: true, gestureHandling: 'greedy'
          });
          setTimeout(() => { reveal(); try{ window.pywebview.api.ready(); }catch(e){} startTimer(); }, 800);
          return;
        }

        const pano = new google.maps.StreetViewPanorama(
          document.getElementById('pano'),
          {
            pano: data.location.pano,
            pov: { heading: POV.heading, pitch: POV.pitch },
            zoom: POV.zoom,
            zoomControl: false,
            addressControl: false,
            fullscreenControl: false,
            linksControl: true,
            motionTracking: false,
            motionTrackingControl: false
          }
        );

        _whenPanoReady(pano, () => {
          setTimeout(() => {
            reveal();
            try{ window.pywebview.api.ready(); }catch(e){}
            startTimer();
          }, 800);
        });
      });
    }

    // Hot-reload for next rounds
    function _loadRound(cfg){
      hide();
      POS = { lat: cfg.lat, lng: cfg.lng };
      POV = { heading: cfg.heading||0, pitch: cfg.pitch||0, zoom: cfg.zoom||1 };
      OPTIONS = cfg.options || OPTIONS;
      TOTAL_TIME = cfg.seconds || TOTAL_TIME;
      CORRECT_INDEX = (typeof cfg.correct_index === 'number') ? cfg.correct_index : CORRECT_INDEX;
      ANSWER_LOCKED = false;

      buildAnswers();

      clearInterval(countdown);

      const svService = new google.maps.StreetViewService();
      svService.getPanorama({ location: POS, radius: 50 }, (data, status) => {
        if (status !== 'OK' || !data){
          new google.maps.Map(document.getElementById('pano'), {
            center: POS, zoom: 16, disableDefaultUI: true, gestureHandling: 'greedy'
          });
          setTimeout(() => { reveal(); startTimer(); }, 800);
          return;
        }
        const pano = new google.maps.StreetViewPanorama(
          document.getElementById('pano'),
          {
            pano: data.location.pano,
            pov: { heading: POV.heading, pitch: POV.pitch },
            zoom: POV.zoom,
            zoomControl: false,
            addressControl: false,
            fullscreenControl: false,
            linksControl: true,
            motionTracking: false,
            motionTrackingControl: false
          }
        );
        _whenPanoReady(pano, () => {
          setTimeout(() => {
            reveal();
            clearInterval(countdown);
            startTimer();
          }, 800);
        });
      });
    }
  </script>

  <!-- Watchdog if Maps fails to load -->
  <script>
    setTimeout(() => {
      if (!window.__mapsMounted){
        const warn = document.createElement('div');
        warn.textContent = 'Maps API failed to load. Check API key / internet.';
        warn.style.cssText = 'position:fixed;left:50%;top:12px;transform:translateX(-50%);' +
                             'background:#b91c1c;color:#fff;padding:10px 16px;border-radius:10px;' +
                             'font-weight:800;z-index:999999';
        document.body.appendChild(warn);
        setTimeout(reveal, 400);
      }
    }, 4000);
  </script>

  <script async src="https://maps.googleapis.com/maps/api/js?key=__KEY__&callback=init"></script>
</head>
<body>
  <div class="page">
    <div class="topbar">
      <div id="hdrpill" class="pill">Time left: … | Round __ROUND__/__TOTAL_ROUNDS__</div>
    </div>

    <div class="stage">
      <div class="pano-wrap">
        <div class="pano-frame">
          <div class="pano-crop">
            <div class="pano-scale"><div id="pano"></div></div>
          </div>
        </div>
      </div>

      <div class="answers-outer">
        <div id="answers" class="answers"></div>
      </div>
    </div>

    <div class="footer"></div>
  </div>

  <button id="creditbtn" class="credit-fixed">Current Credit</button>
</body>
</html>"""

class Api:
    def __init__(self, correct_index:int, win=None):
        self.correct_index = int(correct_index)
        self._win = win

    def choose(self, idx:int):
        # exit after JS animation delay (handled in JS); we only return the status code
        import os; os._exit(0 if int(idx) == self.correct_index else 1)

    def timeout(self):
        import os; os._exit(2)

    def ready(self):
        print("READY", flush=True)

def _stdin_listener(win):
    for line in sys.stdin:
        line = line.strip()
        if not line:
            continue
        try:
            msg = json.loads(line)
        except Exception:
            continue
        if "credit" in msg:
            txt = json.dumps(msg["credit"])
            win.evaluate_js(f"_setCredit({txt});")
        if "round" in msg or "total" in msg:
            n = int(msg.get("round", 1))
            t = int(msg.get("total", 4))
            win.evaluate_js(f"_setRound({n}, {t});")
        if "next_round" in msg:
            # can include "correct_index" if you reshuffle in the parent
            payload = json.dumps(msg["next_round"])
            win.evaluate_js(f"_loadRound({payload});")

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--lat", type=float, required=True)
    ap.add_argument("--lng", type=float, required=True)
    ap.add_argument("--key", type=str, required=True)
    ap.add_argument("--heading", type=float, default=0)
    ap.add_argument("--pitch", type=float, default=0)
    ap.add_argument("--zoom", type=float, default=1.6)
    ap.add_argument("--time", type=int, default=10)
    ap.add_argument("--correct-index", type=int, default=0)
    ap.add_argument("--options", action="append", default=[])
    ap.add_argument("--round", type=int, default=1)
    ap.add_argument("--total-rounds", type=int, default=4)
    ap.add_argument("--crop", type=float, default=12.0)

    args = ap.parse_args()
    if not args.options:
        args.options = ["Option A", "Option B", "Option C", "Option D"]

    crop = max(0.0, min(60.0, float(args.crop)))
    scale = 100.0 / (100.0 - crop) if crop < 100 else 1.0

    html = (HTML_TEMPLATE
        .replace("__KEY__", args.key)
        .replace("__LAT__", str(args.lat))
        .replace("__LNG__", str(args.lng))
        .replace("__HEADING__", str(args.heading))
        .replace("__PITCH__", str(args.pitch))
        .replace("__ZOOM__", str(args.zoom))
        .replace("__SECONDS__", str(args.time))
        .replace("__OPTIONS__", json.dumps(args.options))
        .replace("__ROUND__", str(args.round))
        .replace("__TOTAL_ROUNDS__", str(args.total_rounds))
        .replace("__SCALE__", f"{scale:.6f}")
        .replace("__CORRECT_INDEX__", str(int(args.correct_index)))
    )

    api = Api(args.correct_index)
    win = webview.create_window(
        "Where am I?",
        html=html,
        fullscreen=True,
        resizable=True,
        confirm_close=False,
        text_select=False,
        background_color="#0f172a",
        hidden=False,
        js_api=api,
    )

    threading.Thread(target=_stdin_listener, args=(win,), daemon=True).start()
    webview.start()

if __name__ == "__main__":
    main()
