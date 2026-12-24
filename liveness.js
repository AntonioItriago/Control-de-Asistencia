import { FaceLandmarker, FilesetResolver } from "https://cdn.jsdelivr.net/npm/@mediapipe/tasks-vision@0.10.14/vision_bundle.mjs";

export const LIVENESS_CONFIG = {
    minFaceWidthRatio: 0.24,
    minFaceHeightRatio: 0.28,
    maxCenterOffset: 0.16,
    stableMsRequired: 900,
    maxJitterPx: 18,
    blinkClosedThreshold: 0.34,
    blinkOpenThreshold: 0.45
};

let faceLandmarker = null;
let faceLandmarkerLoading = null;

function setCheckUI(id, ok, textoOk, textoFail) {
    const el = document.getElementById(id);
    if (!el) return;
    el.className = ok ? 'ok' : 'fail';
    el.innerText = (ok ? '✅ ' : '❌ ') + (ok ? textoOk : textoFail);
}

export function resetLivenessChecklist(mensaje = '⏳ Validando rostro...') {
    setCheckUI('chk-rostro', false, '1 solo rostro', '1 solo rostro');
    setCheckUI('chk-tamano', false, 'Encuadre OK', 'Tamaño encuadre');
    setCheckUI('chk-centrado', false, 'Centrado y estable', 'Centrado y estable');
    setCheckUI('chk-parpadeo', false, 'Parpadeo OK', 'Parpadeo en vivo');

    const estadoEl = document.getElementById('liveness-estado');
    if (estadoEl) estadoEl.innerText = mensaje;

    const btnCap = document.getElementById('btn-capturar');
    if (btnCap) btnCap.disabled = true;

    const btnConf = document.getElementById('btn-confirmar-foto');
    if (btnConf) btnConf.disabled = true;

    const msgCam = document.getElementById('msg-camara');
    if (msgCam) msgCam.innerText = '';

    const overlay = document.getElementById('overlay-facial');
    if (overlay) {
        const ctx = overlay.getContext('2d');
        ctx.clearRect(0, 0, overlay.width, overlay.height);
    }
}

async function asegurarFaceLandmarker() {
    if (faceLandmarker) return faceLandmarker;
    if (!faceLandmarkerLoading) {
        faceLandmarkerLoading = (async () => {
            const vision = await FilesetResolver.forVisionTasks(
                "https://cdn.jsdelivr.net/npm/@mediapipe/tasks-vision@0.10.14/wasm"
            );
            faceLandmarker = await FaceLandmarker.createFromOptions(vision, {
                baseOptions: {
                    modelAssetPath: "https://storage.googleapis.com/mediapipe-models/face_landmarker/face_landmarker/float16/1/face_landmarker.task",
                    delegate: "GPU"
                },
                runningMode: "VIDEO",
                numFaces: 3,
                outputFaceBlendshapes: true
            });
            return faceLandmarker;
        })().catch(err => {
            faceLandmarkerLoading = null;
            throw err;
        });
    }
    return faceLandmarkerLoading;
}

function evaluarLandmarksRostro(landmarks, blendshapes, width, height, estado) {
    let minX = 1, maxX = 0, minY = 1, maxY = 0;
    for (let i = 0; i < landmarks.length; i++) {
        const p = landmarks[i];
        if (p.x < minX) minX = p.x;
        if (p.x > maxX) maxX = p.x;
        if (p.y < minY) minY = p.y;
        if (p.y > maxY) maxY = p.y;
    }

    const boxW = maxX - minX;
    const boxH = maxY - minY;
    const cx = (minX + maxX) / 2;
    const cy = (minY + maxY) / 2;

    const tamanoOk = boxW >= LIVENESS_CONFIG.minFaceWidthRatio && boxH >= LIVENESS_CONFIG.minFaceHeightRatio;
    const centradoAhora = Math.abs(cx - 0.5) <= LIVENESS_CONFIG.maxCenterOffset &&
                          Math.abs(cy - 0.48) <= LIVENESS_CONFIG.maxCenterOffset;

    const nose = landmarks[1];
    const leftCheek = landmarks[234];
    const rightCheek = landmarks[454];
    let mirandoFrente = false;
    if (nose && leftCheek && rightCheek) {
        const distLeft = Math.abs(nose.x - leftCheek.x);
        const distRight = Math.abs(nose.x - rightCheek.x);
        const ratio = Math.min(distLeft, distRight) / Math.max(distLeft, distRight || 0.0001);
        mirandoFrente = ratio >= 0.52;
    }

    const pxCentro = { x: cx * width, y: cy * height };
    let estableFrame = false;
    if (estado.ultimoCentro) {
        const dist = Math.hypot(pxCentro.x - estado.ultimoCentro.x, pxCentro.y - estado.ultimoCentro.y);
        estableFrame = dist <= LIVENESS_CONFIG.maxJitterPx;
    }
    estado.ultimoCentro = pxCentro;

    const now = performance.now();
    if (tamanoOk && centradoAhora && mirandoFrente && estableFrame) {
        if (!estado.estableDesde) estado.estableDesde = now;
    } else {
        estado.estableDesde = null;
    }
    estado.centradoEstable = Boolean(
        estado.estableDesde && (now - estado.estableDesde >= LIVENESS_CONFIG.stableMsRequired)
    );

    let blinkL = 0, blinkR = 0;
    if (blendshapes && blendshapes.length > 0 && blendshapes[0].categories) {
        for (const c of blendshapes[0].categories) {
            if (c.categoryName === 'eyeBlinkLeft') blinkL = c.score;
            if (c.categoryName === 'eyeBlinkRight') blinkR = c.score;
        }
    }
    const blinkScore = Math.max(blinkL, blinkR);
    if (blinkScore >= LIVENESS_CONFIG.blinkClosedThreshold) {
        estado.ojoCerradoVisto = true;
    } else if (estado.ojoCerradoVisto && blinkScore <= LIVENESS_CONFIG.blinkOpenThreshold) {
        estado.parpadeoDetectado = true;
    }

    return { minX, maxX, minY, maxY, tamanoOk, centradoAhora, mirandoFrente };
}

function dibujarGuiaFacial(overlay, box, okTodo) {
    const ctx = overlay.getContext('2d');
    ctx.clearRect(0, 0, overlay.width, overlay.height);
    if (!box) return;
    ctx.strokeStyle = okTodo ? '#28a745' : '#ffc107';
    ctx.lineWidth = 3;
    ctx.strokeRect(
        box.minX * overlay.width,
        box.minY * overlay.height,
        (box.maxX - box.minX) * overlay.width,
        (box.maxY - box.minY) * overlay.height
    );
}

export function startLivenessLoop({ video, overlay, isActive, onVerified }) {
    let rafId = null;
    let lastVideoTime = -1;
    let verifiedEmitted = false;

    const estado = {
        unSoloRostro: false,
        tamanoOk: false,
        centradoEstable: false,
        parpadeoDetectado: false,
        ojoCerradoVisto: false,
        estableDesde: null,
        ultimoCentro: null,
        mirandoAlFrente: false
    };

    const estadoEl = document.getElementById('liveness-estado');
    const btnCap = document.getElementById('btn-capturar');
    if (btnCap) btnCap.disabled = true;

    resetLivenessChecklist('⏳ Cargando detector facial...');

    const stop = () => {
        if (rafId) {
            cancelAnimationFrame(rafId);
            rafId = null;
        }
        lastVideoTime = -1;
    };

    asegurarFaceLandmarker().then(detector => {
        const loop = () => {
            if (!isActive || !isActive()) {
                stop();
                return;
            }
            if (video.readyState >= 2 && video.currentTime !== lastVideoTime) {
                lastVideoTime = video.currentTime;
                if (overlay.width !== video.videoWidth || overlay.height !== video.videoHeight) {
                    overlay.width = video.videoWidth || 640;
                    overlay.height = video.videoHeight || 480;
                }

                const res = detector.detectForVideo(video, performance.now());
                const faces = res.faceLandmarks || [];
                estado.unSoloRostro = faces.length === 1;

                if (faces.length === 0) {
                    estado.estableDesde = null;
                    estado.centradoEstable = false;
                    dibujarGuiaFacial(overlay, null, false);
                    setCheckUI('chk-rostro', false, '1 solo rostro', 'Sin rostro');
                    setCheckUI('chk-tamano', false, 'Encuadre OK', 'Tamaño encuadre');
                    setCheckUI('chk-centrado', false, 'Centrado y estable', 'Centrado y estable');
                    if (estadoEl) estadoEl.innerText = '⚠️ Coloca tu rostro frente a la cámara.';
                    if (btnCap) btnCap.disabled = true;
                } else if (faces.length > 1) {
                    estado.estableDesde = null;
                    estado.centradoEstable = false;
                    dibujarGuiaFacial(overlay, null, false);
                    setCheckUI('chk-rostro', false, '1 solo rostro', '2+ rostros');
                    if (estadoEl) estadoEl.innerText = '❌ Se detectaron varias personas. Solo debe haber 1 rostro.';
                    if (btnCap) btnCap.disabled = true;
                } else {
                    const evalRes = evaluarLandmarksRostro(faces[0], res.faceBlendshapes, overlay.width, overlay.height, estado);
                    setCheckUI('chk-rostro', true, '1 solo rostro', '1 solo rostro');
                    setCheckUI('chk-tamano', evalRes.tamanoOk, 'Encuadre OK', 'Acércate más');
                    setCheckUI('chk-centrado', estado.centradoEstable && evalRes.mirandoFrente, 'Centrado y estable', 'Mira al centro');
                    setCheckUI('chk-parpadeo', estado.parpadeoDetectado, 'Parpadeo OK', 'Parpadea');

                    const listo = evalRes.tamanoOk && evalRes.centradoAhora && evalRes.mirandoFrente &&
                                  estado.centradoEstable && estado.parpadeoDetectado;
                    dibujarGuiaFacial(overlay, evalRes, listo);

                    if (listo) {
                        if (estadoEl) estadoEl.innerText = '✅ Validación completada. Ya puedes capturar.';
                        if (btnCap) btnCap.disabled = false;
                        if (!verifiedEmitted && typeof onVerified === 'function') {
                            verifiedEmitted = true;
                            onVerified(true);
                        }
                    } else {
                        if (btnCap) btnCap.disabled = true;
                        if (!evalRes.tamanoOk) {
                            if (estadoEl) estadoEl.innerText = '📏 Acércate un poco más a la cámara.';
                        } else if (!evalRes.mirandoFrente || !evalRes.centradoAhora) {
                            if (estadoEl) estadoEl.innerText = '🎯 Mira directo al centro de la cámara.';
                        } else if (!estado.centradoEstable) {
                            if (estadoEl) estadoEl.innerText = '🛑 Mantén el rostro quieto un momento...';
                        } else {
                            if (estadoEl) estadoEl.innerText = '👁️ Parpadea una vez para confirmar que estás en vivo.';
                        }
                    }
                }
            }
            rafId = requestAnimationFrame(loop);
        };
        rafId = requestAnimationFrame(loop);
    }).catch(err => {
        console.error('Error MediaPipe:', err);
        if (btnCap) btnCap.disabled = true;
        if (estadoEl) estadoEl.innerText = '❌ No se pudo cargar la validación facial. Revisa tu conexión.';
        if (typeof onVerified === 'function') onVerified(false);
    });

    return stop;
}

export function captureCompressedPhoto({ video, canvas, previewImg, maxWidth = 640, quality = 0.7 }) {
    const srcW = video.videoWidth || 640;
    const srcH = video.videoHeight || 480;
    const scale = srcW > maxWidth ? maxWidth / srcW : 1;
    canvas.width = Math.round(srcW * scale);
    canvas.height = Math.round(srcH * scale);
    canvas.getContext('2d').drawImage(video, 0, 0, canvas.width, canvas.height);
    const dataUrl = canvas.toDataURL('image/jpeg', quality);
    if (previewImg) {
        previewImg.src = dataUrl;
        previewImg.style.display = 'block';
    }
    return dataUrl;
}