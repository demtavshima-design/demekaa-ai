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
        } catch (_) {}

        const token = data.approval_token || data.approvalToken || null;

        await self.registration.showNotification(data.title || "D-Assist", {
            body: data.body || "You have a new notification.",
            icon: "/static/icons/icon-192.png",
            badge: "/static/icons/icon-192.png",
            tag: token ? "meeting-approval-" + token.slice(0, 16) : "d-assist-notification",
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
        });
    })());
});

self.addEventListener("notificationclick", (event) => {
    const notification = event.notification;
    const token = notification.data?.approvalToken;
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
                try { result = await response.json(); } catch (_) {}

                await self.registration.showNotification("D-Assist", {
                    body: result.message || (
                        response.ok
                            ? "Your choice has been processed."
                            : "Could not process this action. Open D-Assist to review."
                    ),
                    icon: "/static/icons/icon-192.png",
                    data: { url: "/app" }
                });

                if (!response.ok || result.status === "needs_review") {
                    const url = "/app?approval_token=" + encodeURIComponent(token);
                    const windows = await self.clients.matchAll({
                        type: "window",
                        includeUncontrolled: true
                    });

                    if (windows.length) {
                        await windows[0].navigate(url);
                        await windows[0].focus();
                    } else {
                        await self.clients.openWindow(url);
                    }
                }
            } catch (_) {
                await self.clients.openWindow(
                    "/app?approval_token=" + encodeURIComponent(token)
                );
            }
        })());
        return;
    }

    const base = notification.data?.url || "/app";
    const target = token
        ? base + (base.includes("?") ? "&" : "?") +
          "approval_token=" + encodeURIComponent(token)
        : base;

    event.waitUntil((async () => {
        const windows = await self.clients.matchAll({
            type: "window",
            includeUncontrolled: true
        });

        for (const client of windows) {
            await client.navigate(target);
            return client.focus();
        }

        return self.clients.openWindow(target);
    })());
});
