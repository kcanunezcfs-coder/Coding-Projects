
const SUPABASE_URL =
    "https://tbuidtsouwhyagfdcazk.supabase.co";

const SUPABASE_KEY =
    "sb_publishable_BmLO7FcQ1IHI18nlTWV0zg_oS23GaKY";

const client = window.supabase.createClient(
    SUPABASE_URL,
    SUPABASE_KEY
);

const landmarks = [

    {
        id: 1,
        name: "Enchanted Kingdom",
        location: "Sta. Rosa, Laguna",
        rating: 4.5,
        reviews: "15.9K",
        image: "enchanted-kingdom.jpg",
        description: "Experience thrilling roller coasters, themed attractions and exciting rides for all ages."
    },
    {
        id: 2,
        name: "Star City",
        location: "Pasay City, Metro Manila",
        rating: 4.4,
        reviews: "2.7K",
        image: "star-city.jpg",
        description: "Discover amusement rides, carnival games and exciting family entertainment."
    },
    {
        id: 3,
        name: "Sky Ranch Tagaytay",
        location: "Tagaytay City, Cavite",
        rating: 4.3,
        reviews: "18.4K",
        image: "sky-ranch.jpg",
        description: "Enjoy scenic views of Taal, carnival rides and the giant Sky Eye Ferris wheel."
    },
    {
        id: 4,
        name: "Aqua Planet",
        location: "Clark, Pampanga",
        rating: 4.4,
        reviews: "4.1K",
        image: "aqua-planet.jpg",
        description: "Explore exciting water slides, lazy rivers and wave pools."
    },
    {
        id: 5,
        name: "J Castles",
        location: "Tanauan City, Batangas",
        rating: 4.1,
        reviews: "1.5K",
        image: "j-castles.jpg",
        description: "Experience interactive digital art, themed attractions and light displays."
    },
    {
        id: 6,
        name: "San Agustin Convent Museum",
        location: "Intramuros, Manila",
        rating: 4.7,
        reviews: "234",
        image: "san-agustin.jpg",
        description: "Explore carved santos, liturgical vestments, antique furniture, ceramics and ancient choir books."
    },
    {
        id: 7,
        name: "Dinosaurs Island",
        location: "Angeles, Pampanga",
        rating: 4.3,
        reviews: "2.6K",
        image: "dinosaurs-island.jpg",
        description: "An animatronic dinosaur park featuring prehistoric creatures and fossil exhibits."
    },
    {
        id: 8,
        name: "DreamPlay",
        location: "Parañaque, Metro Manila",
        rating: 4.4,
        reviews: "1.9K",
        image: "dreamplay.jpg",
        description: "A DreamWorks-themed interactive and educational family entertainment center."
    },
    {
        id: 9,
        name: "Avilon Zoo",
        location: "Rodriguez, Rizal",
        rating: 4.5,
        reviews: "1.8K",
        image: "avilon-zoo.jpg",
        description: "Discover a wide variety of animal species and wildlife attractions."
    },
    {
        id: 10,
        name: "Anjo World",
        location: "Minglanilla, Cebu",
        rating: 4.4,
        reviews: "2.0K",
        image: "anjo-world.jpg",
        description: "Discover amusement rides and exciting family-friendly attractions."
    },
    {
        id: 11,
        name: "Chocolate Hills Complex",
        location: "Carmen, Bohol",
        rating: 4.5,
        reviews: "10.5K",
        image: "chocolate-hills.jpg",
        description: "Discover the iconic geological formation of more than a thousand cone-shaped hills."
    },
    {
        id: 12,
        name: "Manila Ocean Park",
        location: "Ermita, Manila",
        rating: 4.2,
        reviews: "18.5K",
        image: "manila-ocean-park.jpg",
        description: "Explore marine life, underwater tunnels and interactive ocean-themed exhibits."
    }

];

let currentUser = null;
let collection = [];
let showAll = false;
let topRated = false;

const el = id => document.getElementById(id);

function notify(text) {
    el("statusMessage").textContent = text;

    clearTimeout(notify.timer);

    notify.timer = setTimeout(() => {
        el("statusMessage").textContent = "";
    }, 5000);
}

function searchURL(place) {
    return "https://www.google.com/search?q=" +
        encodeURIComponent(place.name + " " + place.location);
}

function mapsURL(place) {
    return "https://www.google.com/maps/search/?api=1&query=" +
        encodeURIComponent(place.name + " " + place.location);
}

function reviewURL(place) {
    return "https://www.google.com/search?q=" +
        encodeURIComponent(place.name + " " + place.location + " reviews");
}

function createCard(place, personal = false) {

    const saved = collection.find(
        item => item.landmark_id === place.id
    );

    return `
        <article class="landmark-card">

            <a class="landmark-image"
               href="${searchURL(place)}"
               target="_blank"
               rel="noopener noreferrer">

                <div class="image-fallback">
                    ${place.name}
                </div>

                <img
                    src="assets/${place.image}"
                    alt="${place.name}"
                    loading="lazy"
                    onerror="this.hidden=true"
                >

                <span class="rank">${place.id}</span>

            </a>

            <div class="landmark-info">

                <h3>
                    <a href="${searchURL(place)}"
                       target="_blank"
                       rel="noopener noreferrer">
                        ${place.name}
                    </a>
                </h3>

                <a class="location"
                   href="${mapsURL(place)}"
                   target="_blank"
                   rel="noopener noreferrer">
                    📍 ${place.location}
                </a>

                <div class="rating">
                    <a href="${reviewURL(place)}"
                       target="_blank"
                       rel="noopener noreferrer">

                        <span class="stars">★★★★★</span>
                        <strong>${place.rating}</strong>
                        (${place.reviews} reviews)

                    </a>
                </div>

                <p>${place.description}</p>

                <button
                    class="collection-button ${saved ? "collected" : ""}"
                    data-action="${personal ? "remove" : "add"}"
                    data-id="${place.id}"
                    ${saved && !personal ? "disabled" : ""}
                >
                    ${personal
                        ? "Remove from collection"
                        : saved
                            ? "✓ Collected"
                            : "Add to my collection"}
                </button>

                ${personal ? `
                    <div>
                        <label>
                            Your rating:
                            <select
                                class="rating-select"
                                data-rating="${place.id}"
                            >
                                <option value="">Not rated</option>

                                ${[1, 2, 3, 4, 5].map(n => `
                                    <option value="${n}"
                                        ${saved?.rating === n ? "selected" : ""}>
                                        ${n} Star${n > 1 ? "s" : ""}
                                    </option>
                                `).join("")}

                            </select>
                        </label>
                    </div>
                ` : ""}

            </div>

        </article>
    `;
}

function renderLandmarks() {

    const query = el("searchInput")
        .value.trim().toLowerCase();

    let results = [...landmarks];

    if (query) {

        results = results.filter(place =>
            `${place.name} ${place.location}`
                .toLowerCase().includes(query)
        );

    } else if (topRated) {

        results.sort((a, b) => b.rating - a.rating);

    } else if (!showAll) {

        results = results.slice(0, 5);

    }

    el("landmarkList").innerHTML = results.length
        ? results.map(place => createCard(place)).join("")
        : "<p>No matching landmarks found.</p>";
}

async function checkUser() {

    const { data, error } = await client.auth.getSession();

    if (error) {
        notify(error.message);
    }

    currentUser = data?.session?.user || null;

    el("loginLink").hidden = Boolean(currentUser);
    el("profileLink").hidden = !currentUser;
    el("logoutButton").hidden = !currentUser;

    if (currentUser) {

        el("accountStatus").textContent =
            "Signed in as " + currentUser.email;

        await loadCollection();

    } else {

        collection = [];

        el("accountStatus").textContent =
            "Sign in to start your collection.";

        renderCollection();
    }

    renderLandmarks();
}

async function loadCollection() {

    if (!currentUser) return;

    const { data, error } = await client
        .from("collections")
        .select("*")
        .eq("user_id", currentUser.id);

    if (error) {
        notify(error.message);
        return;
    }

    collection = data || [];

    renderCollection();
    renderLandmarks();
}

function renderCollection() {

    if (!currentUser) {

        el("collectionList").innerHTML = `
            <div class="empty-state">
                <p>Create an account to collect your favorite landmarks.</p>
                <a href="login.html" class="collection-button">
                    Sign in or Register
                </a>
            </div>
        `;

        return;
    }

    const collectedPlaces = landmarks.filter(place =>
        collection.some(item => item.landmark_id === place.id)
    );

    el("collectionList").innerHTML = collectedPlaces.length
        ? collectedPlaces.map(
            place => createCard(place, true)
        ).join("")
        : `
            <div class="empty-state">
                <p>You haven't collected any landmarks yet.</p>
                <a href="#landmarks">Explore landmarks →</a>
            </div>
        `;
}

async function addCollection(id) {

    if (!currentUser) {

        sessionStorage.setItem("pendingLandmark", String(id));

        window.location.href = "login.html";

        return;
    }

    const place = landmarks.find(item => item.id === id);

    if (!place) return;

    if (collection.some(item => item.landmark_id === id)) return;

    const { error } = await client
        .from("collections")
        .upsert({
            user_id: currentUser.id,
            landmark_id: place.id,
            landmark_name: place.name
        }, {
            onConflict: "user_id,landmark_id",
            ignoreDuplicates: true
        });

    if (error) {
        notify(error.message);
        return;
    }

    await loadCollection();

    notify(place.name + " added to your collection!");
}

async function removeCollection(id) {

    if (!currentUser) return;

    const { error } = await client
        .from("collections")
        .delete()
        .eq("user_id", currentUser.id)
        .eq("landmark_id", id);

    if (error) {
        notify(error.message);
        return;
    }

    await loadCollection();

    notify("Landmark removed.");
}

async function rateLandmark(id, rating) {

    if (!currentUser) return;

    const { error } = await client
        .from("collections")
        .update({ rating: rating })
        .eq("user_id", currentUser.id)
        .eq("landmark_id", id);

    if (error) {
        notify(error.message);
        return;
    }

    await loadCollection();

    notify("Your rating has been saved!");
}

/* WEBSITE INTERACTIONS */

el("viewAllButton").addEventListener("click", () => {

    showAll = !showAll;
    topRated = false;

    el("searchInput").value = "";

    el("landmarkHeading").textContent =
        showAll ? "All Landmarks" : "Top 5 Landmarks to Visit";

    el("viewAllButton").textContent =
        showAll ? "Show Top 5" : "View all landmarks →";

    renderLandmarks();
});

el("searchInput").addEventListener("input", renderLandmarks);

el("communityLink").addEventListener("click", () => {

    topRated = true;
    showAll = true;

    el("searchInput").value = "";

    el("landmarkHeading").textContent = "Top-Rated Landmarks";
    el("viewAllButton").textContent = "Show Top 5";

    renderLandmarks();
});

document.addEventListener("click", async event => {

    const button = event.target.closest("[data-action]");

    if (!button || button.disabled) return;

    const id = Number(button.dataset.id);

    button.disabled = true;

    try {

        if (button.dataset.action === "add") {
            await addCollection(id);
        }

        if (button.dataset.action === "remove") {
            await removeCollection(id);
        }

    } catch (error) {
        notify(error.message);
    } finally {
        button.disabled = false;
    }
});

document.addEventListener("change", event => {

    if (!event.target.dataset.rating) return;

    const id = Number(event.target.dataset.rating);

    const rating = event.target.value
        ? Number(event.target.value)
        : null;

    rateLandmark(id, rating);
});

el("logoutButton").addEventListener("click", async () => {

    const { error } = await client.auth.signOut();

    if (error) {
        notify(error.message);
        return;
    }

    sessionStorage.removeItem("pendingLandmark");

    await checkUser();

    notify("Successfully signed out.");
});

async function initialize() {

    renderLandmarks();

    await checkUser();

    const pending = sessionStorage.getItem("pendingLandmark");

    if (currentUser && pending) {

        sessionStorage.removeItem("pendingLandmark");

        await addCollection(Number(pending));

        window.location.hash = "collection";
    }
}

initialize().catch(error => notify(error.message));
