self.addEventListener("install", (event) => {
    self.skipWaiting();
});

self.addEventListener("activate", (event) => {
    event.waitUntil(self.clients.claim());
});

self.addEventListener("push", (event) => {
    let data = {};
    try {
        data = event.data ? event.data.json() : {};
    } catch (error) {
        data = {};
    }

    const hasApproval = Boolean(data.approval_token);
    const options = {
        body: data.body || "You have a new notification.",
        icon: "/static/icons/icon-192.png",
        badge: "/static/icons/icon-192.png",
        data: {
            url: data.url || "/app",
            approvalToken: data.approval_token || null
        },
        actions: hasApproval ? [
            { action: "approve", title: "Approve" },
            { action: "decline", title: "Decline" }
        ] : []
    };

    event.waitUntil(self.registration.showNotification(data.title || "D-Assist", options));
});

self.addEventListener("notificationclick", (event) => {
    const notification = event.notification;
    const token = notification.data?.approvalToken;
    notification.close();

    if ((event.action === "approve" || event.action === "decline") && token) {
        event.waitUntil(
            fetch("/meetings/approval/action", {
                method: "POST",
                credentials: "include",
                headers: { "Content-Type": "application/json" },
                body: JSON.stringify({ token: token, action: event.action })
            })
            .then(async (response) => {
                let result = {};
                try { result = await response.json(); } catch (error) {}
                const message = result.message || (response.ok ? "Your choice has been processed." : "Could not process this action. Open D-Assist to review.");
                await self.registration.showNotification("D-Assist", {
                    body: message,
                    icon: "/static/icons/icon-192.png",
                    badge: "/static/icons/icon-192.png",
                    data: { url: "/app" }
                });
                if (!response.ok || result.status === "needs_review") {
                    const windows = await self.clients.matchAll({ type: "window", includeUncontrolled: true });
                    if (windows.length) {
                        await windows[0].focus();
                        await windows[0].navigate("/app");
                    }
                }
            })
            .catch(async () => {
                await self.registration.showNotification("D-Assist", {
                    body: "The action could not be completed. Open D-Assist and try again.",
                    icon: "/static/icons/icon-192.png",
                    data: { url: "/app" }
                });
            })
        );
        return;
    }

    const target = notification.data?.url || "/app";
    event.waitUntil(
        self.clients.matchAll({ type: "window", includeUncontrolled: true }).then((clients) => {
            for (const client of clients) {
                if ("focus" in client) {
                    client.navigate(target);
                    return client.focus();
                }
            }
            return self.clients.openWindow(target);
        })
    );
});
