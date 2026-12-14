self.addEventListener("install", (event) => {
    event.waitUntil(self.skipWaiting());
});

self.addEventListener("activate", (event) => {
    event.waitUntil(self.clients.claim());
});

self.addEventListener("push", (event) => {
    event.waitUntil((async () => {
        let data = {};
        try {
            data = event.data ? event.data.json() : {};
        } catch (_) {
            data = {};
        }

        const token = data.approval_token || data.approvalToken || null;
        const options = {
            body: data.body || "You have a new notification.",
            icon: "/static/icons/icon-192.png",
            badge: "/static/icons/icon-192.png",
            tag: token
                ? "meeting-approval-" + token.slice(0, 16)
                : (data.tag || "d-assist-notification"),
            renotify: Boolean(token),
            requireInteraction: Boolean(token),
            data: {
                url: data.url || "/app",
                approvalToken: token
            },
            actions: token ? [
                { action: "approve", title: "Approve" },
                { action: "decline", title: "Decline" }
            ] : []
        };

        await self.registration.showNotification(data.title || "D-Assist", options);
    })());
});

self.addEventListener("notificationclick", (event) => {
    const notification = event.notification;
    const token = notification.data && notification.data.approvalToken;
    const action = event.action;

    notification.close();

    if ((action === "approve" || action === "decline") && token) {
        event.waitUntil((async () => {
            try {
                const response = await fetch("/meetings/approval/action", {
                    method: "POST",
                    credentials: "include",
                    headers: { "Content-Type": "application/json" },
                    body: JSON.stringify({ token, action })
                });

                let result = {};
                try {
                    result = await response.json();
                } catch (_) {}

                await self.registration.showNotification("D-Assist", {
                    body: result.message || (
                        response.ok
                            ? "Your choice has been processed."
                            : "Could not process this action. Open D-Assist to review."
                    ),
                    icon: "/static/icons/icon-192.png",
                    badge: "/static/icons/icon-192.png",
                    data: { url: "/app" }
                });

                if (!response.ok || result.status === "needs_review") {
                    const reviewUrl = token
                        ? "/app?approval_token=" + encodeURIComponent(token)
                        : "/app";
                    const windows = await self.clients.matchAll({
                        type: "window",
                        includeUncontrolled: true
                    });

                    if (windows.length) {
                        await windows[0].focus();
                        await windows[0].navigate(reviewUrl);
                    } else {
                        await self.clients.openWindow(reviewUrl);
                    }
                }
            } catch (_) {
                const reviewUrl = "/app?approval_token=" + encodeURIComponent(token);
                await self.registration.showNotification("D-Assist", {
                    body: "The action could not be completed. Open D-Assist and try again.",
                    icon: "/static/icons/icon-192.png",
                    data: { url: reviewUrl }
                });
            }
        })());
        return;
    }

    const baseUrl = (notification.data && notification.data.url) || "/app";
    const target = token
        ? baseUrl + (baseUrl.includes("?") ? "&" : "?") +
          "approval_token=" + encodeURIComponent(token)
        : baseUrl;

    event.waitUntil((async () => {
        const windows = await self.clients.matchAll({
            type: "window",
            includeUncontrolled: true
        });

        for (const client of windows) {
            if ("focus" in client) {
                await client.navigate(target);
                return client.focus();
            }
        }

        return self.clients.openWindow(target);
    })());
});
