import * as React from 'react';
import { useState, useEffect } from 'react';
import styles from './EventsAdmin.module.scss';
import { IEventsAdminProps } from './IEventsAdminProps';
import { getSP } from '../../eventsManager/pnpjsConfig';
import { SPFI } from '@pnp/sp';
import '@pnp/sp/site-users/web';
import "@pnp/sp/site-users";
import { 
  TextField, 
  PrimaryButton, 
  MessageBar, 
  MessageBarType,
  DatePicker,
  Spinner,
  SpinnerSize,
  Stack,
  Text,
  Icon
} from '@fluentui/react';

interface IFormData {
  title: string;
  eventDate: Date | undefined;
  location: string;
  availableSeats: number;
  organizerId: number | null;
}

interface IOrganizerInfo {
  id: number;
  name: string;
  email: string;
}

const EventsAdmin: React.FC<IEventsAdminProps> = (props) => {
  const sp: SPFI = getSP();
  
  const [formData, setFormData] = useState<IFormData>({
    title: '',
    eventDate: undefined,
    location: '',
    availableSeats: 0,
    organizerId: null
  });

  const [isSaving, setIsSaving] = useState<boolean>(false);
  const [hasPermission, setHasPermission] = useState<boolean>(false);
  const [isCheckingPermission, setIsCheckingPermission] = useState<boolean>(true);
  const [message, setMessage] = useState<string>('');
  const [messageType, setMessageType] = useState<MessageBarType>(MessageBarType.info);
  const [errors, setErrors] = useState<{[key: string]: string}>({});
  const [organizerInfo, setOrganizerInfo] = useState<IOrganizerInfo | null>(null);

  // Check user permissions and auto-fill organizer on mount
  useEffect(() => {
    checkUserPermissions();
    autoFillOrganizer();
  }, []);

  const autoFillOrganizer = async (): Promise<void> => {
    try {
      // Get current user from SharePoint
      const currentUser = await sp.web.currentUser();
      setFormData(prev => ({
        ...prev,
        organizerId: currentUser.Id
      }));
      
      // Store organizer information for display
      setOrganizerInfo({
        id: currentUser.Id,
        name: currentUser.Title,
        email: currentUser.Email
      });
    } catch (error) {
      console.error("Error getting current user:", error);
    }
  };

  const checkUserPermissions = async (): Promise<void> => {
    try {
      setIsCheckingPermission(true);
      
      // Check if user can add items to the list
      const list = sp.web.lists.getByTitle(props.listName);
      await list.effectiveBasePermissions();
      
      // For simplicity, we'll check if the user can add items by trying to get the list
      // In production, you should implement proper permission checks using SharePoint groups
      // For now, we'll allow all authenticated users and you can restrict via SharePoint permissions
      setHasPermission(true);
      
    } catch (error) {
      console.error("Error checking permissions:", error);
      setHasPermission(false);
      setMessage('You do not have permission to create events.');
      setMessageType(MessageBarType.error);
    } finally {
      setIsCheckingPermission(false);
    }
  };

  const validateForm = (): boolean => {
    const newErrors: {[key: string]: string} = {};

    if (!formData.title || formData.title.trim() === '') {
      newErrors.title = 'Event name is required';
    }

    if (!formData.eventDate) {
      newErrors.eventDate = 'Event date is required';
    } else if (formData.eventDate < new Date()) {
      newErrors.eventDate = 'Event date must be in the future';
    }

    if (!formData.location || formData.location.trim() === '') {
      newErrors.location = 'Location is required';
    }

    if (!formData.availableSeats || formData.availableSeats <= 0) {
      newErrors.availableSeats = 'Available seats must be greater than 0';
    }

    // Organizer is automatically filled, no need to validate

    setErrors(newErrors);
    return Object.keys(newErrors).length === 0;
  };

  const handleSubmit = async (): Promise<void> => {
    setMessage('');
    
    if (!validateForm()) {
      setMessage('Please fix the errors in the form');
      setMessageType(MessageBarType.error);
      return;
    }

    // Ensure organizer is set before submitting
    if (!formData.organizerId) {
      setMessage('Unable to determine organizer. Please refresh the page.');
      setMessageType(MessageBarType.error);
      return;
    }

    try {
      setIsSaving(true);

      // Format the date to ISO string
      const formattedDate = formData.eventDate?.toISOString();

      // Create the event item with organizer as Person or Group field
      await sp.web.lists.getByTitle(props.listName).items.add({
        Title: formData.title,
        EventDate: formattedDate,
        Location: formData.location,
        AvailableSeats: formData.availableSeats,
        OrganizerId: formData.organizerId  // Person or Group field - using user ID
      });

      setMessage('Event created successfully!');
      setMessageType(MessageBarType.success);
      
      // Reset form but keep organizer
      const currentUserId = formData.organizerId;
      setFormData({
        title: '',
        eventDate: undefined,
        location: '',
        availableSeats: 0,
        organizerId: currentUserId  // Keep the current user as organizer
      });
      setErrors({});

    } catch (error) {
      console.error("Error creating event:", error);
      setMessage('Failed to create event. Please try again.');
      setMessageType(MessageBarType.error);
    } finally {
      setIsSaving(false);
    }
  };



  if (isCheckingPermission) {
    return (
      <div className={styles.eventsAdmin}>
        <div className={styles.loadingContainer}>
          <Spinner size={SpinnerSize.large} label="Checking permissions..." />
        </div>
      </div>
    );
  }

  if (!hasPermission) {
    return (
      <div className={styles.eventsAdmin}>
        <div className={styles.noPermission}>
          <Icon iconName="Lock" className={styles.lockIcon} />
          <Text variant="xxLarge" className={styles.noPermissionTitle}>
            Access Denied
          </Text>
          <Text variant="large">
            You do not have permission to create events. Please contact your administrator.
          </Text>
        </div>
      </div>
    );
  }

  return (
    <div className={styles.eventsAdmin}>
      <div className={styles.container}>
        <div className={styles.header}>
          <Icon iconName="EditCreate" className={styles.headerIcon} />
          <Text variant="xxLarge" className={styles.title}>
            Create New Event
          </Text>
          <Text variant="medium" className={styles.subtitle}>
            Fill in the details below to create a new event
          </Text>
        </div>

        {/* Organizer Information Display */}
        {organizerInfo && (
          <div className={styles.organizerSection}>
            <Icon iconName="Contact" className={styles.organizerIcon} />
            <div className={styles.organizerDetails}>
              <Text variant="medium" className={styles.organizerLabel}>
                Organizer:
              </Text>
              <Text variant="mediumPlus" className={styles.organizerName}>
                {organizerInfo.name}
              </Text>
              <Text variant="small" className={styles.organizerEmail}>
                {organizerInfo.email}
              </Text>
            </div>
          </div>
        )}

        {message && (
          <MessageBar
            messageBarType={messageType}
            isMultiline={false}
            onDismiss={() => setMessage('')}
            dismissButtonAriaLabel="Close"
            className={styles.messageBar}
          >
            {message}
          </MessageBar>
        )}

        <div className={styles.formContainer}>
          <Stack tokens={{ childrenGap: 20 }}>
            {/* Event Name */}
            <div className={styles.formField}>
              <TextField
                label="Event Name"
                placeholder="Enter event name"
                value={formData.title}
                onChange={(e, newValue) => {
                  setFormData(prev => ({ ...prev, title: newValue || '' }));
                  setErrors(prev => ({ ...prev, title: '' }));
                }}
                required
                errorMessage={errors.title}
                className={styles.textField}
                iconProps={{ iconName: 'EventInfo' }}
              />
            </div>

            {/* Event Date */}
            <div className={styles.formField}>
              <DatePicker
                label="Event Date"
                placeholder="Select event date"
                value={formData.eventDate}
                onSelectDate={(date) => {
                  setFormData(prev => ({ ...prev, eventDate: date || undefined }));
                  setErrors(prev => ({ ...prev, eventDate: '' }));
                }}
                isRequired
                minDate={new Date()}
                className={styles.datePicker}
              />
              {errors.eventDate && (
                <Text variant="small" className={styles.errorText}>
                  {errors.eventDate}
                </Text>
              )}
            </div>

            {/* Location */}
            <div className={styles.formField}>
              <TextField
                label="Location"
                placeholder="Enter event location"
                value={formData.location}
                onChange={(e, newValue) => {
                  setFormData(prev => ({ ...prev, location: newValue || '' }));
                  setErrors(prev => ({ ...prev, location: '' }));
                }}
                required
                errorMessage={errors.location}
                className={styles.textField}
                iconProps={{ iconName: 'MapPin' }}
              />
            </div>

            {/* Available Seats */}
            <div className={styles.formField}>
              <TextField
                label="Available Seats"
                placeholder="Enter number of seats"
                type="number"
                min={1}
                value={formData.availableSeats > 0 ? formData.availableSeats.toString() : ''}
                onChange={(e, newValue) => {
                  const seats = parseInt(newValue || '0');
                  setFormData(prev => ({ ...prev, availableSeats: seats }));
                  setErrors(prev => ({ ...prev, availableSeats: '' }));
                }}
                required
                errorMessage={errors.availableSeats}
                className={styles.textField}
                iconProps={{ iconName: 'People' }}
              />
            </div>

            {/* Submit Button */}
            <div className={styles.buttonContainer}>
              <PrimaryButton
                text={isSaving ? 'Creating Event...' : 'Create Event'}
                onClick={handleSubmit}
                disabled={isSaving}
                className={styles.submitButton}
                iconProps={{ iconName: 'Add' }}
              />
            </div>
          </Stack>
        </div>
      </div>
    </div>
  );
};

export default EventsAdmin;
