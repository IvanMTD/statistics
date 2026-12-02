// Страница входа: одна учётная запись для управления правилами.
(function () {
    'use strict';

    const form = document.getElementById('loginForm');
    const userInput = document.getElementById('loginUser');
    const passwordInput = document.getElementById('loginPassword');
    const errorBox = document.getElementById('loginError');
    const submit = document.getElementById('loginSubmit');

    function showError(message) {
        errorBox.textContent = message;
        errorBox.classList.remove('d-none');
    }

    // Уже вошедшего сразу отправляем к правилам.
    StatAuth.apiMe().then(function (user) {
        if (user) window.location.replace('admin.html');
    });

    form.addEventListener('submit', async function (event) {
        event.preventDefault();
        errorBox.classList.add('d-none');
        submit.disabled = true;

        try {
            await StatAuth.apiLogin(userInput.value.trim(), passwordInput.value);
            window.location.replace('admin.html');
        } catch (e) {
            showError(e.message);
            passwordInput.value = '';
            passwordInput.focus();
            submit.disabled = false;
        }
    });
})();
