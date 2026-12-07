(function () {
    const now = new Date();
    const year = now.getFullYear();
    const seasonStart = new Date(year, 11, 1);
    const seasonEnd = new Date(year, 11, 26);

    if (now < seasonStart || now >= seasonEnd) return;
    if (window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches) return;

    const layer = document.createElement('div');
    layer.className = 'christmas-theme-layer';
    layer.setAttribute('aria-hidden', 'true');

    const lights = document.createElement('div');
    lights.className = 'christmas-lights';
    for (let index = 0; index < 24; index += 1) {
        const bulb = document.createElement('span');
        bulb.className = 'christmas-light-bulb';
        bulb.style.animationDelay = `${Math.random() * 1.8}s`;
        lights.appendChild(bulb);
    }
    layer.appendChild(lights);

    const snow = document.createElement('div');
    snow.className = 'christmas-snow';
    snow.setAttribute('aria-hidden', 'true');
    const snowColors = ['#ffffff', '#e31b23', '#20a85b', '#f6c445'];

    for (let index = 0; index < 28; index += 1) {
        const flake = document.createElement('span');
        flake.className = 'christmas-snowflake';
        flake.textContent = '❄';
        flake.style.color = snowColors[index % snowColors.length];
        flake.style.left = `${Math.random() * 100}%`;
        flake.style.fontSize = `${10 + Math.random() * 10}px`;
        flake.style.opacity = String(0.75 + Math.random() * 0.25);
        flake.style.animationDuration = `${8 + Math.random() * 10}s`;
        flake.style.animationDelay = `${-Math.random() * 18}s`;
        snow.appendChild(flake);
    }
    layer.appendChild(snow);

    const controls = document.createElement('div');
    controls.className = 'christmas-controls';
    const fatherChristmas = document.createElement('img');
    fatherChristmas.className = 'christmas-father-image';
    fatherChristmas.src = 'assets/father-christmas.svg?v=20261207b';
    fatherChristmas.alt = 'Father Christmas';
    const pageName = window.location.pathname.split('/').pop().toLowerCase();
    if (!pageName || pageName === 'index.html' || pageName === 'reset-password.html') {
        controls.appendChild(fatherChristmas);
    }
    const musicToggle = document.createElement('button');
    musicToggle.className = 'christmas-music-toggle';
    musicToggle.type = 'button';
    let musicEnabled = false;
    let audioGeneration = 0;
    let completedPlays = 0;
    controls.appendChild(musicToggle);
    const music = new Audio('assets/christmas-music.mp3');
    music.loop = false;
    music.preload = 'none';
    music.volume = 0.85;

    function stopMusic() {
        audioGeneration += 1;
        musicEnabled = false;
        completedPlays = 0;
        music.pause();
        if (music.readyState > 0) music.currentTime = 0;
        musicToggle.textContent = '♫ Play Music';
        musicToggle.setAttribute('aria-pressed', 'false');
        musicToggle.setAttribute('aria-label', 'Play Christmas music');
        musicToggle.title = 'Play Christmas music';
    }

    musicToggle.textContent = '♫ Play Music';
    musicToggle.setAttribute('aria-pressed', 'false');
    musicToggle.setAttribute('aria-label', 'Play Christmas music');
    musicToggle.title = 'Play Christmas music';
    async function startMusic() {
        if (musicEnabled || musicToggle.disabled) return;
        const generation = ++audioGeneration;
        completedPlays = 0;
        musicToggle.disabled = true;
        musicToggle.title = 'Play Christmas music';
        try {
            await music.play();
            if (generation !== audioGeneration) {
                music.pause();
                return;
            }
            musicToggle.disabled = false;
            musicEnabled = true;
            musicToggle.textContent = '♫ Stop Music';
            musicToggle.setAttribute('aria-pressed', 'true');
            musicToggle.setAttribute('aria-label', 'Stop Christmas music');
            musicToggle.title = 'Stop Christmas music';
        } catch (error) {
            if (generation !== audioGeneration) return;
            music.pause();
            musicEnabled = false;
            musicToggle.disabled = false;
            musicToggle.title = 'Christmas music could not be started. Check browser audio settings.';
            console.warn('Christmas music could not be started.', error);
        }
    }

    music.addEventListener('ended', function () {
        if (!musicEnabled) return;
        completedPlays += 1;
        if (completedPlays >= 2) {
            stopMusic();
            return;
        }

        music.currentTime = 0;
        music.play().catch(function (error) {
            if (!musicEnabled) return;
            stopMusic();
            musicToggle.title = 'Christmas music could not be replayed. Click Play Music to try again.';
            console.warn('Christmas music could not be replayed.', error);
        });
    });

    musicToggle.addEventListener('click', function () {
        if (musicEnabled) {
            stopMusic();
        } else {
            startMusic();
        }
    });

    document.body.appendChild(layer);
    document.body.appendChild(controls);
    startMusic();

    function hideAfterChristmas() {
        const remainingMs = seasonEnd.getTime() - Date.now();
        if (remainingMs <= 0) {
            layer.hidden = true;
            controls.hidden = true;
            stopMusic();
            return;
        }
        window.setTimeout(hideAfterChristmas, Math.min(remainingMs, 60 * 60 * 1000));
    }

    hideAfterChristmas();
})();
