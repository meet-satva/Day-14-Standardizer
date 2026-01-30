document.addEventListener("DOMContentLoaded", () => {
    const form = document.getElementById("loginForm");

    form.addEventListener("submit", function (e) {
        e.preventDefault();

        const emailInput = document.getElementById("email");
        const passInput = document.getElementById("pass");

        const email = emailInput.value.trim();
        const password = passInput.value.trim();

        if (!email || !password) {
            if (!email) emailInput.classList.add("is-invalid");
            if (!password) passInput.classList.add("is-invalid");
            return;
        }

        emailInput.classList.remove("is-invalid");
        passInput.classList.remove("is-invalid");

        const xhr = new XMLHttpRequest();
        xhr.open("POST", "http://trainingsampleapi.satva.solutions/api/auth/login", true);
        xhr.setRequestHeader("Content-Type", "application/json");

        xhr.onreadystatechange = function () {
            if (xhr.readyState === 4) {

                console.log("Status:", xhr.status);
                console.log("Response:", xhr.responseText);

                if (xhr.status === 200) {
                    try {
                        const res = JSON.parse(xhr.responseText);
                        if (res.token) {
                
                            localStorage.setItem("jwtToken", res.token);

                            setTimeout(() => {
                                window.location.href = "Standardizer.html";
                            }, 100);

                        } else {
                            alert("Login failed: Token not received.");
                        }

                    } catch (err) {
                        console.error(err);
                        alert("Error reading server response.");
                    }
                }

                else if (xhr.status === 401) {
                    alert("Incorrect email or password.");
                }

            }
        };

        xhr.send(JSON.stringify({
            Email: email,
            Password: password
        }));
    });
});
