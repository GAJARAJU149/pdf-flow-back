# PDF Flow with Older Visual Edit PDF Tool

This build keeps the clean all-tools backend and restores the older visual PDF editor.

## Edit PDF behavior

Click **Edit PDF** from the tools grid. It opens:

```text
http://127.0.0.1:8000/edit-pdf
```

Features:
- Upload PDF
- View rendered PDF pages
- Add text exactly where you click
- Drag placed text
- Double-click text to edit
- Delete selected text
- Font size
- Font family
- Text color and quick swatches
- Save changes and download edited PDF

## Run

```bash
cd ~/Downloads/pdf-flow-edit-older-visual-editor
bash run_mac.sh
```

Open:

```text
http://127.0.0.1:8000
```


## Visual Sign PDF and Watermark PDF tools

This build restores the same older visual editor style for:

### Sign PDF
Route:
```text
http://127.0.0.1:8000/sign-pdf
```

Features:
- Upload PDF
- View PDF pages
- Click anywhere to place signature text
- Drag placed signature
- Double-click to edit
- Font size, font family, color, opacity
- Save/download signed PDF

### Watermark PDF
Route:
```text
http://127.0.0.1:8000/watermark-pdf
```

Features:
- Upload PDF
- View PDF pages
- Click anywhere to place watermark text
- Drag placed watermark
- Double-click to edit
- Font size, font family, color, opacity
- Apply watermark to all pages option
- Save/download watermarked PDF


## Draw signature update

The Sign PDF tool now has:
- Type Signature tab
- Draw Signature tab
- Pen/brush canvas
- Brush size
- Ink color
- Undo stroke
- Clear drawing
- Place drawn signature anywhere on the PDF
- Move drawn signature
- Resize drawn signature with red resize handle
- Save drawn signature into the final PDF


## Fixed draw signature

Fixed the issue where the draw signature showed a broken image and could not be placed correctly.

Root cause:
- The hidden draw canvas was initialized with width/height 0.
- That produced an invalid `data:,` image.

Fix:
- The draw canvas now initializes only when the Draw Signature tab is visible.
- The signature is exported as a trimmed transparent PNG.
- The preview and placed signature now use a valid image data URL.
- Drawing works with mouse/trackpad/stylus/touch.


Update: Removed the visible red selection border and resize handle around placed signatures so only the signature itself appears on the PDF preview.


## Login / Create Account Added

When users open the website, they must first sign in or create an account.

Routes:
```text
http://127.0.0.1:8000/login
http://127.0.0.1:8000
```

Auth features:
- Create account with name, email, password
- Sign in
- Secure HTTP-only session cookie
- SQLite database: `pdf_flow_users.db`
- Logout button on main app
- Tools and editor save APIs require login

Run:
```bash
cd ~/Downloads/pdf-flow-login-required
bash run_mac.sh
```


## Profile Page Added

New route:
```text
http://127.0.0.1:8000/profile
```

Profile features:
- View logged-in user's name and email
- Profile avatar
- Active session status
- Quick links to Tools, Edit PDF, Sign PDF, and Watermark
- Update name and email
- Change password
- Logout from profile page
- Logout from main app top bar

Auth API routes:
```text
GET  /api/auth/profile
POST /api/auth/profile/update
POST /api/auth/password/change
POST /api/auth/logout
```
