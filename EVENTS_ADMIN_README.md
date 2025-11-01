# Events Admin Web Part - Setup Guide

## Overview
This is an admin web part that allows authorized users to create events in your SharePoint Events list. The web part features a beautiful, modern UI with form validation and permission checking.

## Features
- ✨ Beautiful gradient-based UI design
- 🔒 Permission checking (can be configured via SharePoint)
- ✅ Form validation with error messages
- 📅 Date picker for event dates
- 👤 Organizer field (User ID based)
- 📱 Responsive design
- 🌙 Dark mode support
- ⚡ Real-time feedback with success/error messages

## Files Created
```
src/webparts/eventsAdmin/
├── EventsAdminWebPart.ts          # Main web part class
├── EventsAdminWebPart.manifest.json   # Web part configuration
├── components/
│   ├── EventsAdmin.tsx            # React component with form
│   ├── EventsAdmin.module.scss    # Beautiful styles
│   ├── EventsAdmin.module.scss.ts # TypeScript module for styles
│   └── IEventsAdminProps.ts       # Props interface
└── loc/
    ├── en-us.js                   # Localization strings
    └── mystrings.d.ts             # TypeScript definitions for strings
```

## Build Instructions

### Step 1: Enable PowerShell Script Execution (if needed)
If you encounter script execution errors, run PowerShell as Administrator and execute:
```powershell
Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser
```

### Step 2: Build the Project
```bash
npm run build
# or
gulp build
```

### Step 3: Test Locally
```bash
gulp serve
```

### Step 4: Bundle and Package
```bash
gulp bundle --ship
gulp package-solution --ship
```

## Deployment

1. **Upload the package:**
   - The package will be generated at: `sharepoint/solution/spfx-events-webpart.sppkg`
   - Upload to your SharePoint App Catalog

2. **Add the web part to a page:**
   - Edit a SharePoint page
   - Click the "+" icon to add a web part
   - Search for "Events Admin"
   - Add it to your page

## Configuration

### Setting Up Permissions

There are several ways to control who can create events:

#### Option 1: SharePoint List Permissions (Recommended)
1. Go to your Events list
2. Click Settings → List Settings
3. Click "Permissions for this list"
4. Create a custom permission level or use "Contribute"
5. Add only admins to this permission group
6. The web part will automatically check if the user has permission

#### Option 2: SharePoint Groups
1. Create a SharePoint group called "Event Managers"
2. Add admin users to this group
3. Give this group "Edit" permissions on the Events list
4. Users not in this group won't be able to create events

#### Option 3: Custom Permission Code (Advanced)
You can modify the `checkUserPermissions()` function in `EventsAdmin.tsx` to check for specific groups:

```typescript
const checkUserPermissions = async (): Promise<void> => {
  try {
    setIsCheckingPermission(true);
    
    // Check if user is in "Event Managers" group
    const web = sp.web;
    const groups = await web.currentUser.groups();
    const hasPermission = groups.some(group => 
      group.Title === "Event Managers" || 
      group.Title === "Site Owners"
    );
    
    setHasPermission(hasPermission);
    
    if (!hasPermission) {
      setMessage('You do not have permission to create events.');
      setMessageType(MessageBarType.error);
    }
  } catch (error) {
    console.error("Error checking permissions:", error);
    setHasPermission(false);
    setMessage('You do not have permission to create events.');
    setMessageType(MessageBarType.error);
  } finally {
    setIsCheckingPermission(false);
  }
};
```

### Organizer Field Setup

The organizer field currently uses a User ID (number). To make this work:

1. **Find User IDs:**
   - Go to Site Settings → People and Groups
   - Click on a user
   - Look at the URL: `.../_layouts/15/userdisp.aspx?ID=10`
   - The number after `ID=` is the User ID

2. **Alternative: Use Current User by Default**
   You can modify the code to automatically set the current user as organizer:

```typescript
// In EventsAdmin.tsx, in useEffect:
useEffect(() => {
  checkUserPermissions();
  // Auto-set current user as organizer
  sp.web.currentUser().then(user => {
    setFormData(prev => ({
      ...prev,
      organizerId: user.Id
    }));
  });
}, []);
```

## Web Part Properties

You can configure these in the property pane:

- **Description:** Description of the web part
- **Events List Name:** Name of the SharePoint list (default: "Events")

## Styling Customization

The web part uses a beautiful gradient theme (purple to blue). To customize:

1. Open `EventsAdmin.module.scss`
2. Modify the gradient colors:

```scss
.eventsAdmin {
  background: linear-gradient(135deg, #YOUR_COLOR1 0%, #YOUR_COLOR2 100%);
}

.header {
  background: linear-gradient(135deg, #YOUR_COLOR1 0%, #YOUR_COLOR2 100%);
}
```

Popular gradient combinations:
- Blue/Purple: `#667eea` to `#764ba2` (current)
- Green/Blue: `#11998e` to `#38ef7d`
- Orange/Pink: `#ff6a00` to `#ee0979`
- Red/Orange: `#eb3349` to `#f45c43`

## Troubleshooting

### Issue: "Cannot find module" errors
**Solution:** Run `npm install` to ensure all dependencies are installed.

### Issue: SCSS compilation errors
**Solution:** The build process should generate the necessary CSS files. Run `gulp build` again.

### Issue: "You do not have permission" message
**Solution:** 
1. Check SharePoint list permissions
2. Ensure user has "Add Items" permission on the Events list
3. Verify the user is authenticated

### Issue: Organizer field not working
**Solution:**
1. Ensure the Organizer field in SharePoint is of type "Person or Group"
2. Use valid User IDs
3. Consider implementing the auto-fill current user feature mentioned above

## Future Enhancements

Consider adding:
- **PeoplePicker:** Install `@pnp/spfx-controls-react` for a proper people picker
- **Event Categories:** Add dropdown for event types
- **Rich Text Description:** Add description field with formatting
- **Event Images:** Allow image upload for events
- **Recurring Events:** Add support for recurring events
- **Email Notifications:** Send emails when events are created

## Support

For issues or questions:
1. Check the browser console for errors
2. Verify SharePoint list schema matches the IEvent interface
3. Ensure all fields exist in the Events list
4. Check SharePoint permissions

## License
This is part of your SPFx Events Web Part solution.
