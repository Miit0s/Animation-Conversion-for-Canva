const $ = (id) => document.getElementById(id);
$("ver").textContent = "v" + chrome.runtime.getManifest().version;
const describe = (html) => { const { ir } = CanvaPptx.extractFromHtml(html); return { summary: CanvaPptx.summarize(ir), breakdown: CanvaPptx.breakdown(ir) }; };
const status = (html, cls) => { $("status").className = "status " + (cls || ""); $("status").innerHTML = html; };

async function refreshSaved() {
  const { saved } = await chrome.storage.local.get("saved");
  if (saved) { try { const d = describe(saved.html); $("open").disabled = false; status(`Last read: <b>${d.summary.slides}</b> slides · <b>${d.summary.animations}</b> animations · ${d.summary.clickSteps} on click${d.summary.videos ? ` · <b>${d.summary.videos}</b> video${d.summary.videos > 1 ? "s" : ""}` : ""}`, "ok"); } catch (_) { /* old/invalid data */ } }
}

$("read").onclick = async () => {
  status("Reading your design");
  const [tab] = await chrome.tabs.query({ active: true, currentWindow: true });
  if (!tab || !/^https:\/\/www\.canva\.com\/design\//.test(tab.url || "")) {
    status("Open a Canva design in the editor first, then click this again.", "err"); return;
  }
  chrome.tabs.sendMessage(tab.id, { type: "canva-read" }, async (r) => {
    if (chrome.runtime.lastError || !r) { status("Couldn't reach the page. Reload the Canva tab and try again.", "err"); return; }
    if (!r.ok) { status(r.error, "err"); return; }
    let d;
    try { d = describe(r.html); } catch (e) { status(e.message, "err"); return; }
    await chrome.storage.local.set({ saved: { html: r.html, url: r.url, at: Date.now() } });
    $("open").disabled = false;
    // Nothing to convert only if there are neither animations nor videos
    const none = d.summary.animations === 0 && d.summary.videos === 0;
    const manual = d.summary.videosManual;
    const muted = d.summary.videosMuted;
    const mutedInfo = muted ? `<br><b>${muted}</b> muted video${muted > 1 ? "s" : ""}: will be muted in PowerPoint too.` : "";
    const manualInfo = manual ? `<br><b>${manual}</b> video${manual > 1 ? "s" : ""} without autoplay: left as is (play on click).` : "";
    const per = d.breakdown.map((b) => `Slide ${b.slide}: ${b.auto} auto · ${b.clickSteps} click${b.videos ? ` · ${b.videos} video${b.videos > 1 ? "s" : ""}` : ""}`).join("<br>");
    const v = d.summary.videos, l = d.summary.videoLoops;
    const videoInfo = v ? `<br><b>${v}</b> video${v > 1 ? "s" : ""} detected: will start automatically when the slide appears${l ? ` (${l} on loop)` : ""}.` : "";
    status(none ? (manual ? `This design has no animations, and its ${manual} video${manual > 1 ? "s don't" : " doesn't"} start automatically, so there is nothing to convert.` : "This design has no animations or videos. Add some in Canva (Animate), wait for it to save, and read again.")
      : `Found <b>${d.summary.animations}</b> animations on <b>${d.summary.slides}</b> slides (<b>${d.summary.clickSteps} on click</b>).${videoInfo}${manualInfo}${mutedInfo}<br><small>${per}</small><br>Now download the PPTX from Canva, then open the converter.`, none ? "err" : "ok");
  });
};
$("open").onclick = () => chrome.tabs.create({ url: chrome.runtime.getURL("converter.html") });
refreshSaved();
