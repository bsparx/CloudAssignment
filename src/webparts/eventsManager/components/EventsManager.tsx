// src/webparts/eventsManager/components/EventsManager.tsx

import * as React from 'react';
import { useState, useEffect } from 'react';
import styles from './EventsManager.module.scss';
import { IEventsManagerProps } from './IEventsManagerProps';
import { getSP } from '../pnpjsConfig';
import { SPFI } from '@pnp/sp';
import { IEvent } from './IEvent';

const EventsManager: React.FC<IEventsManagerProps> = (props) => {

  const EVENTS_LIST = "Events";
  const REGISTRATIONS_LIST = "Event Registrations";

  // State for the form and data
  const [events, setEvents] = useState<IEvent[]>([]);
  const [filteredEvents, setFilteredEvents] = useState<IEvent[]>([]);
  const [selectedEventId, setSelectedEventId] = useState<number | string>('');
  
  // Auto-filled from SharePoint current user - removed from state
  const currentUserName = props.context.pageContext.user.displayName;
  const currentUserEmail = props.context.pageContext.user.email;
  
  // Filter states
  const [searchQuery, setSearchQuery] = useState('');
  const [selectedLocation, setSelectedLocation] = useState('');
  const [locations, setLocations] = useState<string[]>([]);
  
  // State for UI feedback
  const [isLoading, setIsLoading] = useState(true);
  const [message, setMessage] = useState('');
  const [messageType, setMessageType] = useState<'success' | 'error' | ''>('');

  const sp: SPFI = getSP();

  // Function to fetch available events
  const getAvailableEvents = async (): Promise<void> => {
    try {
      // FIX 1: Correctly select the Organizer's name (Title) and expand the field.
      // This ensures reliable data retrieval for all fields, including 'Location'.
      const items: IEvent[] = await sp.web.lists.getByTitle(EVENTS_LIST)
        .items
        .filter("AvailableSeats gt 0")
        .select("Id", "Title", "EventDate", "Location", "AvailableSeats", "Organizer/Title")
        .expand("Organizer")();
      
      setEvents(items);
      setFilteredEvents(items);
      
      // Extract unique locations
      const uniqueLocations = [...new Set(items.map(e => e.Location).filter(Boolean))];
      setLocations(uniqueLocations);
    } catch (error) {
      console.error("Error fetching events:", error);
      setMessage('Could not load available events.');
      setMessageType('error');
    } finally {
      setIsLoading(false);
    }
  };

  // Filter events based on search and location
  useEffect(() => {
    let filtered = [...events];
    
    if (searchQuery) {
      filtered = filtered.filter(event => 
        event.Title.toLowerCase().includes(searchQuery.toLowerCase())
      );
    }
    
    if (selectedLocation) {
      filtered = filtered.filter(event => event.Location === selectedLocation);
    }
    
    setFilteredEvents(filtered);
  }, [searchQuery, selectedLocation, events]);

  // Function to handle the registration submission
  const registerForEvent = async (): Promise<void> => {
    if (!selectedEventId) {
      setMessage("Please select an event to register.");
      setMessageType('error');
      return;
    }

    // Validate that we have current user information
    if (!currentUserName || !currentUserEmail) {
      setMessage("Unable to retrieve your user information. Please refresh the page.");
      setMessageType('error');
      return;
    }

    setIsLoading(true);
    setMessage('');
    setMessageType('');

    try {
      // Step 1: Add the registration entry using current user info
      await sp.web.lists.getByTitle(REGISTRATIONS_LIST).items.add({
        Title: currentUserName,
        RegistrantEmail: currentUserEmail,
        EventLookupId: selectedEventId
      });

      // Step 2: Reduce the number of available seats for the event
      const eventToUpdate = events.find(e => e.Id === Number(selectedEventId));
      if (eventToUpdate && eventToUpdate.AvailableSeats > 0) {
        const newSeatCount = eventToUpdate.AvailableSeats - 1;
        await sp.web.lists.getByTitle(EVENTS_LIST).items.getById(eventToUpdate.Id).update({
          AvailableSeats: newSeatCount
        });
      }

      // Step 3: Provide success feedback and reset the form
      setMessage(`🎉 Registration successful, ${currentUserName}! A confirmation has been sent to ${currentUserEmail}.`);
      setMessageType('success');
      
      setSelectedEventId('');
      
      // Step 4: Refresh the list of events to show updated data
      await getAvailableEvents();

    } catch (error) {
      console.error("Error submitting registration:", error);
      setMessage('⚠️ There was an error submitting your registration. Please try again.');
      setMessageType('error');
    } finally {
      setIsLoading(false);
    }
  };

  // Format date helper
  const formatDate = (dateString: string): string => {
    try {
      const date = new Date(dateString);
      return date.toLocaleDateString('en-US', { 
        month: 'short', 
        day: 'numeric', 
        year: 'numeric' 
      });
    } catch {
      return dateString;
    }
  };

  // Fetch events when component loads
  useEffect(() => {
    getAvailableEvents().catch(console.error);
  }, []);

  // Get selected event details
  const selectedEvent = events.find(e => e.Id === selectedEventId);

  return (
    <div className={styles.eventsManager}>
      {/* Hero Section */}
      <div className={styles.heroSection}>
        <div className={styles.heroContent}>
          <div className={styles.iconWrapper}>
            <svg className={styles.heroIcon} viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
              <path d="M8 7V3m8 4V3m-9 8h10M5 21h14a2 2 0 002-2V7a2 2 0 00-2-2H5a2 2 0 00-2 2v12a2 2 0 002 2z" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"/>
            </svg>
          </div>
          <h1 className={styles.heroTitle}>Event Registration</h1>
          <p className={styles.heroSubtitle}>
            Browse upcoming events and secure your spot. Join us for unforgettable experiences!
          </p>
        </div>
        
        <div className={styles.decorCircle1}></div>
        <div className={styles.decorCircle2}></div>
        <div className={styles.decorCircle3}></div>
      </div>

      {/* Main Container */}
      <div className={styles.mainContainer}>
        <div className={styles.contentWrapper}>
          
          {/* Events Browser Section */}
          <div className={styles.eventsSection}>
            <div className={styles.sectionHeader}>
              <h2>
                <svg viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
                  <path d="M21 21l-6-6m2-5a7 7 0 11-14 0 7 7 0 0114 0z" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"/>
                </svg>
                Browse Events
              </h2>
              <p>Explore and find the perfect event for you</p>
            </div>

            {/* Search and Filter Bar */}
            <div className={styles.filterBar}>
              <div className={styles.searchBox}>
                <svg className={styles.searchIcon} viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
                  <path d="M21 21l-6-6m2-5a7 7 0 11-14 0 7 7 0 0114 0z" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"/>
                </svg>
                <input 
                  type="text"
                  placeholder="Search events by name..."
                  value={searchQuery}
                  onChange={(e) => setSearchQuery(e.target.value)}
                  disabled={isLoading}
                />
                {searchQuery && (
                  <button 
                    className={styles.clearButton}
                    onClick={() => setSearchQuery('')}
                    type="button"
                  >
                    <svg viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
                      <path d="M6 18L18 6M6 6l12 12" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"/>
                    </svg>
                  </button>
                )}
              </div>

              <div className={styles.filterBox}>
                <svg className={styles.filterIcon} viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
                  <path d="M17.657 16.657L13.414 20.9a1.998 1.998 0 01-2.827 0l-4.244-4.243a8 8 0 1111.314 0z" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"/>
                  <path d="M15 11a3 3 0 11-6 0 3 3 0 016 0z" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"/>
                </svg>
                <select 
                  value={selectedLocation}
                  onChange={(e) => setSelectedLocation(e.target.value)}
                  disabled={isLoading}
                >
                  <option value="">All Locations</option>
                  {locations.map((loc, idx) => (
                    <option key={idx} value={loc}>{loc}</option>
                  ))}
                </select>
              </div>
            </div>

            {/* Results Count */}
            <div className={styles.resultsCount}>
              <span>{filteredEvents.length} event{filteredEvents.length !== 1 ? 's' : ''} available</span>
            </div>

            {/* Events Grid */}
            {isLoading && !message ? (
              <div className={styles.loadingContainer}>
                <div className={styles.spinner}></div>
                <p>Loading events...</p>
              </div>
            ) : filteredEvents.length === 0 ? (
              <div className={styles.emptyState}>
                <svg viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
                  <path d="M20 13V6a2 2 0 00-2-2H6a2 2 0 00-2 2v7m16 0v5a2 2 0 01-2 2H6a2 2 0 01-2-2v-5m16 0h-2.586a1 1 0 00-.707.293l-2.414 2.414a1 1 0 01-.707.293h-3.172a1 1 0 01-.707-.293l-2.414-2.414A1 1 0 006.586 13H4" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"/>
                </svg>
                <h3>No events found</h3>
                <p>Try adjusting your search or filters</p>
              </div>
            ) : (
              <div className={styles.eventsGrid}>
                {filteredEvents.map((event) => (
                  <div 
                    key={event.Id} 
                    className={`${styles.eventCard} ${selectedEventId === event.Id ? styles.eventCardSelected : ''}`}
                    onClick={() => setSelectedEventId(event.Id)}
                  >
                    <div className={styles.eventCardHeader}>
                      <div className={styles.eventIcon}>
                        <svg viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
                          <path d="M8 7V3m8 4V3m-9 8h10M5 21h14a2 2 0 002-2V7a2 2 0 00-2-2H5a2 2 0 00-2 2v12a2 2 0 002 2z" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"/>
                        </svg>
                      </div>
                      {selectedEventId === event.Id && (
                        <div className={styles.selectedBadge}>
                          <svg viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
                            <path d="M5 13l4 4L19 7" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"/>
                          </svg>
                        </div>
                      )}
                    </div>
                    
                    <h3 className={styles.eventTitle}>{event.Title}</h3>
                    
                    <div className={styles.eventDetails}>
                      <div className={styles.eventDetail}>
                        <svg viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
                          <path d="M8 7V3m8 4V3m-9 8h10M5 21h14a2 2 0 002-2V7a2 2 0 00-2-2H5a2 2 0 00-2 2v12a2 2 0 002 2z" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"/>
                        </svg>
                        <span>{formatDate(event.EventDate)}</span>
                      </div>
                      
                      <div className={styles.eventDetail}>
                        <svg viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
                          <path d="M17.657 16.657L13.414 20.9a1.998 1.998 0 01-2.827 0l-4.244-4.243a8 8 0 1111.314 0z" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"/>
                          <path d="M15 11a3 3 0 11-6 0 3 3 0 016 0z" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"/>
                        </svg>
                        <span>{event.Location}</span>
                      </div>
                      
                      <div className={styles.eventDetail}>
                        <svg viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
                          <path d="M17 20h5v-2a3 3 0 00-5.356-1.857M17 20H7m10 0v-2c0-.656-.126-1.283-.356-1.857M7 20H2v-2a3 3 0 015.356-1.857M7 20v-2c0-.656.126-1.283.356-1.857m0 0a5.002 5.002 0 019.288 0M15 7a3 3 0 11-6 0 3 3 0 016 0zm6 3a2 2 0 11-4 0 2 2 0 014 0zM7 10a2 2 0 11-4 0 2 2 0 014 0z" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"/>
                        </svg>
                        <span>{event.AvailableSeats} seats left</span>
                      </div>
                      
                      {/* FIX 2: Access the 'Title' property from the Organizer object */}
                      {event.Organizer?.Title && (
                        <div className={styles.eventOrganizer}>
                          <svg viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
                            <path d="M16 7a4 4 0 11-8 0 4 4 0 018 0zM12 14a7 7 0 00-7 7h14a7 7 0 00-7-7z" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"/>
                          </svg>
                          <span>Organized by {event.Organizer.Title}</span>
                        </div>
                      )}
                    </div>
                    
                    <div className={styles.seatsBadge}>
                      <span className={event.AvailableSeats < 10 ? styles.seatsLow : ''}>
                        {event.AvailableSeats < 10 ? '🔥 ' : '✨ '}
                        {event.AvailableSeats} Available
                      </span>
                    </div>
                  </div>
                ))}
              </div>
            )}
          </div>

          {/* Registration Form Section */}
          <div className={styles.formSection}>
            <div className={styles.sectionHeader}>
              <h2>
                <svg viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
                  <path d="M9 5H7a2 2 0 00-2 2v12a2 2 0 002 2h10a2 2 0 002-2V7a2 2 0 00-2-2h-2M9 5a2 2 0 002 2h2a2 2 0 002-2M9 5a2 2 0 012-2h2a2 2 0 012 2m-6 9l2 2 4-4" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"/>
                </svg>
                Complete Registration
              </h2>
              <p>Fill in your details to secure your spot</p>
            </div>

            {selectedEvent && (
              <div className={styles.selectedEventSummary}>
                <div className={styles.summaryHeader}>
                  <svg viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
                    <path d="M9 12l2 2 4-4m6 2a9 9 0 11-18 0 9 9 0 0118 0z" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"/>
                  </svg>
                  <span>Selected Event</span>
                </div>
                <h3>{selectedEvent.Title}</h3>
                <div className={styles.summaryDetails}>
                  <span>📅 {formatDate(selectedEvent.EventDate)}</span>
                  <span>📍 {selectedEvent.Location}</span>
                  <span>👥 {selectedEvent.AvailableSeats} seats available</span>
                </div>
              </div>
            )}

            {message && (
              <div className={`${styles.message} ${messageType === 'success' ? styles.messageSuccess : styles.messageError}`}>
                <div className={styles.messageIcon}>
                  {messageType === 'success' ? (
                    <svg viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
                      <path d="M9 12l2 2 4-4m6 2a9 9 0 11-18 0 9 9 0 0118 0z" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"/>
                    </svg>
                  ) : (
                    <svg viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
                      <path d="M12 8v4m0 4h.01M21 12a9 9 0 11-18 0 9 9 0 0118 0z" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"/>
                    </svg>
                  )}
                </div>
                <p>{message}</p>
              </div>
            )}

            <form className={styles.registrationForm} onSubmit={(e) => { e.preventDefault(); void registerForEvent(); }}>
              {/* Display Current User Info */}
              <div className={styles.userInfoDisplay}>
                <div className={styles.userInfoCard}>
                  <svg className={styles.userIcon} viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
                    <path d="M16 7a4 4 0 11-8 0 4 4 0 018 0zM12 14a7 7 0 00-7 7h14a7 7 0 00-7-7z" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"/>
                  </svg>
                  <div className={styles.userInfoText}>
                    <h4>Registering as:</h4>
                    <p className={styles.userName}>{currentUserName}</p>
                    <p className={styles.userEmail}>{currentUserEmail}</p>
                  </div>
                </div>
              </div>

              <button 
                type="submit"
                className={styles.submitButton}
                disabled={isLoading || !selectedEventId}
              >
                {isLoading ? (
                  <>
                    <span className={styles.buttonSpinner}></span>
                    Processing...
                  </>
                ) : (
                  <>
                    <svg className={styles.buttonIcon} viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
                      <path d="M5 13l4 4L19 7" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"/>
                    </svg>
                    {selectedEventId ? 'Complete Registration' : 'Select an Event First'}
                  </>
                )}
              </button>
            </form>

            <div className={styles.formFooter}>
              <p>
                <svg className={styles.footerIcon} viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
                  <path d="M12 15v2m-6 4h12a2 2 0 002-2v-6a2 2 0 00-2-2H6a2 2 0 00-2 2v6a2 2 0 002 2zm10-10V7a4 4 0 00-8 0v4h8z" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"/>
                </svg>
                Your information is secure and will only be used for event registration.
              </p>
            </div>
          </div>

        </div>
      </div>

      {/* Background Decorations */}
      <div className={styles.bgDecoration1}></div>
      <div className={styles.bgDecoration2}></div>
    </div>
  );
};

export default EventsManager;