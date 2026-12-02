// Вход и кнопка с иконкой человека в шапке страницы.
(function (global) {
    'use strict';

    async function apiMe() {
        try {
            const res = await fetch('/api/me', { cache: 'no-store' });
            if (!res.ok) return null;
            const data = await res.json();
            return data.user || null;
        } catch (e) {
            return null;
        }
    }

    async function apiLogin(user, password) {
        const res = await fetch('/api/login', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ user: user, password: password })
        });

        const data = await res.json().catch(function () { return {}; });
        if (!res.ok) throw new Error(data.error || 'Не удалось войти');
        return data.user;
    }

    async function apiLogout() {
        try {
            await fetch('/api/logout', { method: 'POST' });
        } catch (e) {
            // Сессия всё равно истечёт на сервере.
        }
    }

    // Без входа кнопка ведёт на страницу входа, после входа — к управлению правилами.
    async function initAuthLink() {
        const link = document.getElementById('authLink');
        if (!link) return null;

        const user = await apiMe();
        if (user) {
            link.href = 'admin.html';
            link.title = 'Управление правилами (' + user + ')';
            link.classList.add('auth-link-on');
            link.innerHTML = '<i class="bi bi-person-check"></i>';
        } else {
            link.href = 'login.html';
            link.title = 'Вход';
        }
        return user;
    }

    document.addEventListener('DOMContentLoaded', function () {
        initAuthLink();
    });

    global.StatAuth = { apiMe: apiMe, apiLogin: apiLogin, apiLogout: apiLogout, initAuthLink: initAuthLink };
})(window);
