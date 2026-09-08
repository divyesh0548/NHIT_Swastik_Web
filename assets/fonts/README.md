# Font Files Directory

Place your TrueType (.ttf) font files in this directory.

## Steps to Add Fonts:

1. **Place your .ttf font files in this `assets/fonts/` folder**

2. **Update the font name in `templates/dashboard2.html`:**
   - Find the `@font-face` declaration in the `<style>` section
   - Replace `YourFontName.ttf` with your actual font filename
   - Replace `'CustomFont'` with your desired font family name

3. **Example:**
   If your font file is named `Roboto-Regular.ttf`, update the CSS like this:
   ```css
   @font-face {
       font-family: 'Roboto';
       src: url('{{ url_for("assets", filename="fonts/Roboto-Regular.ttf") }}') format('truetype');
       font-weight: normal;
       font-style: normal;
       font-display: swap;
   }
   ```

4. **For multiple font weights/styles:**
   Add additional `@font-face` rules for each variant (Bold, Italic, etc.)

## Font File Structure:
```
assets/
  fonts/
    YourFont-Regular.ttf
    YourFont-Bold.ttf
    YourFont-Italic.ttf
```

## Notes:
- Font files will work both locally and on the server
- The `url_for()` function ensures correct paths in both environments
- `font-display: swap` improves page load performance




