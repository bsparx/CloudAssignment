// src/webparts/eventsManager/components/IEvent.ts

export interface IEvent {
  Id: number;
  Title: string; // We use 'Title' for 'Event Name'
  EventDate: string; // <-- Change this from Date to string
  Location: string;
  AvailableSeats: number;
  Organizer:any;
}