GalaQuest
=========

Description:
A web-based travel exploration and rewards project built using HTML, CSS, JavaScript, and Supabase. It features landmark exploration, email OTP authentication, personal profiles, collections, and rewards.

How to Run:
1. Open the directory where index.html is located.
2. Keep all HTML, CSS, JavaScript, and asset files in their original folder structure.
3. Make sure Python 3 is installed, or use a local web server such as VS Code Live Server.
4. Open a terminal in the GalaQuest directory and start a local server:
   python -m http.server 8000
5. Open your web browser and visit:
   http://localhost:8000/index.html
6. Explore the website. Use the login page to enter your email and verify an OTP if authentication is configured.
7. Sign in to access your profile, collections, and rewards features.
8. Press Ctrl+C in the terminal when you are finished to stop the local server.

Supabase Setup:
1. To run authentication and saved-data features with your own backend, create or use an authorized Supabase project.
2. Set the Supabase project URL and public anon/publishable key in the relevant JavaScript and HTML configuration.
3. Enable email OTP authentication and configure email delivery.
4. Recreate the database tables, storage buckets, functions, and security policies required by the existing code using the project's authorized backend setup. These backend definitions are not included in this frontend folder.
5. Verify the login, profile, and rewards flows before deploying.

Note:
Do not publish service-role keys, database passwords, or email credentials. An internet connection is required for Supabase and external resources.
