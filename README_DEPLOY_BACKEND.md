# PDF Flow Backend Deployment

This is the Python FastAPI backend.

## Local run

```bash
bash run_mac.sh
```

## Environment variables

```env
MOONSHOT_API_KEY=your_kimi_key
HOST=0.0.0.0
PORT=10000
```

## Deploy

Use a Python web host. The start command is:

```bash
python3 backend/main.py
```

After deployment, copy your backend URL and replace `https://YOUR-BACKEND-URL` in:

```text
../netlify-site/netlify.toml
../netlify-site/public/_redirects
```


## Cute Lamp Login Page

The login screen has been replaced with the uploaded cute lamp 3D animated login form.

Behavior:
- Users see the cute lamp page first.
- Pulling/dragging the lamp rope hides/shows the login form.
- The form supports backend-connected Sign In and Sign Up.
- After successful login/signup, users are redirected to the main PDF Flow tools page.
- Session still uses the FastAPI `/api/auth/*` backend, not browser-only demo storage.
