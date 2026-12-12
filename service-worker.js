self.addEventListener("install", e => {

    e.waitUntil(

        caches.open("surtidor-v1")
        .then(cache => {

            return cache.addAll([

                "./",
                "./index.html",
                "./style.css",
                "./app.js",
                "./img/list.png",
                "./manifest.json"
                

            ]);

        })

    );

});