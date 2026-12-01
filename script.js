document.addEventListener('DOMContentLoaded', function () {
    const image_view = document.querySelector('.image-view');
    const image_view_image = document.querySelector('.image-view-image');
    const close_btn = document.querySelector('.close-btn');
    const large_view = document.querySelectorAll('.large-view');

    if (image_view && image_view_image && close_btn && large_view) {
        close_btn.addEventListener('click', function () {
            image_view.classList.add('hidden');
        });

        for (var i = 0; i < large_view.length; i++) {
            large_view[i].addEventListener('click', function () {
                image_view_image.src = this.src;
                image_view.classList.remove('hidden');
                close_btn.classList.remove('hidden');
            });
        }
    }

    const current_year = document.getElementById('current-year');
    if (current_year) {
        current_year.textContent = new Date().getFullYear();
    }

    const theme_toggle_btn = document.getElementById('theme-toggle-btn');
    const theme_menu = document.getElementById('theme-menu');
    const theme_options = document.querySelectorAll('.theme-option');

    if (theme_toggle_btn && theme_menu && theme_options.length) {
        const media_query = window.matchMedia('(prefers-color-scheme: dark)');

        function applyTheme(theme) {
            const is_dark = theme === 'dark' || (theme === 'system' && media_query.matches);
            document.documentElement.classList.toggle('dark', is_dark);
        }

        function updateActiveOption(theme) {
            theme_options.forEach(function (option) {
                const is_active = option.dataset.theme === theme;
                option.querySelector('.theme-check').classList.toggle('hidden', !is_active);
                option.setAttribute('aria-checked', is_active ? 'true' : 'false');
            });
        }

        function setTheme(theme) {
            localStorage.setItem('theme', theme);
            applyTheme(theme);
            updateActiveOption(theme);
        }

        function closeMenu() {
            theme_menu.classList.add('hidden');
            theme_toggle_btn.setAttribute('aria-expanded', 'false');
        }

        function openMenu() {
            theme_menu.classList.remove('hidden');
            theme_toggle_btn.setAttribute('aria-expanded', 'true');
        }

        theme_toggle_btn.addEventListener('click', function (event) {
            event.stopPropagation();
            const is_open = !theme_menu.classList.contains('hidden');
            if (is_open) {
                closeMenu();
            } else {
                openMenu();
            }
        });

        theme_options.forEach(function (option) {
            option.addEventListener('click', function () {
                setTheme(option.dataset.theme);
                closeMenu();
            });
        });

        document.addEventListener('click', function (event) {
            if (!theme_menu.contains(event.target) && event.target !== theme_toggle_btn) {
                closeMenu();
            }
        });

        document.addEventListener('keydown', function (event) {
            if (event.key === 'Escape') {
                closeMenu();
            }
        });

        media_query.addEventListener('change', function () {
            if ((localStorage.getItem('theme') || 'system') === 'system') {
                applyTheme('system');
            }
        });

        updateActiveOption(localStorage.getItem('theme') || 'system');
    }

    const site_header = document.getElementById('site-header');
    if (site_header) {
        const ENTER_THRESHOLD = 40;
        const EXIT_THRESHOLD = 10;
        let ticking = false;

        function updateHeaderScrollState() {
            const is_scrolled = site_header.classList.contains('is-scrolled');
            if (!is_scrolled && window.scrollY > ENTER_THRESHOLD) {
                site_header.classList.add('is-scrolled');
            } else if (is_scrolled && window.scrollY <= EXIT_THRESHOLD) {
                site_header.classList.remove('is-scrolled');
            }
            ticking = false;
        }

        updateHeaderScrollState();
        window.addEventListener('scroll', function () {
            if (!ticking) {
                window.requestAnimationFrame(updateHeaderScrollState);
                ticking = true;
            }
        }, { passive: true });
    }
});
