'use strict';
/**
 * The property fields an outreach record can hold.
 *
 * The keys are the Market Survey tool's own field keys (its STANDARD_FIELDS, LEASE_BASICS,
 * INDUSTRIES and REPORT_FIELDS), so a record made here can be read there without translation.
 * Outreach does not know the property type when a report is read, so this is every type's
 * fields together; a choice field there is plain text here, kept as the report states it.
 *
 * Left out on purpose: Gross and Gross/Month (the survey works them out), the ring demographics
 * (they belong to a ring chosen on the survey), and the old combined "Landlord / Contact" field.
 *
 * Five keys are never stored on their own. They are written from the nine columns Outreach shows
 * (see records.js), so the two can never disagree:
 *   name ← Property Name      address ← street, city, state, zip      brokerco ← Leasing Company
 *   brokername ← First + Last Name                                    brokeremail ← Contact Email
 */

const F = (key, label, type, cat) => ({ key, label, type: type || 'text', cat });

const FIELDS = [
  // ── Space and money ──
  F('sf', 'Space / Square Footage', 'text', 'space'),   // the suite or floor and its size, a line per suite
  F('suite', 'Suite / Floor', 'text', 'space'),
  F('rate', 'Rate ($/SF/Yr)', 'currency', 'financial'),
  F('price', 'Price', 'text', 'financial'),
  F('expenses', 'NNN Est. ($/SF/Yr)', 'currency', 'financial'),
  F('eest', 'E Est. ($/SF/Yr)', 'currency', 'financial'),
  F('janitorial', 'Janitorial Est. ($/SF/Yr)', 'currency', 'financial'),
  F('utilcost', 'Utilities ($/SF/Yr)', 'currency', 'financial'),
  F('ltype', 'Lease Type', 'text', 'financial'),
  F('term', 'Term', 'text', 'financial'),
  F('ti', 'TI Allowance ($/SF)', 'currency', 'financial'),
  F('taxes', 'Taxes', 'text', 'financial'),
  F('priceacre', 'Price / Acre', 'currency', 'financial'),
  F('availdate', 'Available Date', 'date', 'space'),
  F('delivery', 'Delivery Date', 'date', 'space'),
  F('recentuse', 'Most Recent Use', 'text', 'space'),
  F('maxcontig', 'Max Contiguous Space (SF)', 'text', 'space'),
  F('maxfloorcontig', 'Max Floor Contiguous (SF)', 'text', 'space'),
  F('smallest', 'Smallest Available Space (SF)', 'text', 'space'),
  F('directavail', 'Direct Available (SF)', 'text', 'space'),
  F('directvacant', 'Direct Vacant (SF)', 'text', 'space'),
  F('subletavail', 'Sublet Available (SF)', 'text', 'space'),
  F('subletvacant', 'Sublet Vacant (SF)', 'text', 'space'),
  F('officepct', 'Office Build-Out', 'text', 'space'),
  F('frontage', 'Frontage', 'text', 'space'),
  F('drivethru', 'Drive-Thru', 'text', 'space'),
  F('acreage', 'Acreage', 'text', 'space'),

  // ── Building ──
  F('proptype', 'Property Type', 'text', 'building'),
  F('bldgstatus', 'Building Status', 'text', 'building'),
  F('submarket', 'Submarket', 'text', 'building'),
  F('cluster', 'Submarket Cluster', 'text', 'building'),
  F('county', 'County', 'text', 'building'),
  F('crossstreet', 'Cross Street', 'text', 'building'),
  F('class', 'Building Class', 'text', 'building'),
  F('centertype', 'Center Type', 'text', 'building'),
  F('bldgsf', 'Building SF', 'text', 'building'),
  F('yearbuilt', 'Year Built / Renov.', 'text', 'building'),
  F('stories', 'Stories', 'text', 'building'),
  F('typfloor', 'Typical Floor Size (SF)', 'text', 'building'),
  F('occupancy', 'Building Occupancy', 'text', 'building'),
  F('parking', 'Parking Ratio', 'text', 'building'),
  F('parkingspaces', 'Parking Spaces', 'text', 'building'),
  // How the parking is provided, and what it costs: the Market Survey tool's client fields parking_type
  // ("Parking Type") and parking_reserved_cost (its "Parking Cost"), under the same keys.
  F('parking_type', 'Parking Type', 'text', 'building'),
  F('parking_reserved_cost', 'Parking Rate', 'text', 'building'),
  F('signage', 'Signage', 'text', 'building'),
  F('fiber', 'Fiber Internet Access', 'text', 'building'),
  F('amenities', 'Amenities / Features', 'textarea', 'building'),
  F('anchors', 'Anchor Tenants', 'text', 'building'),
  F('cotenants', 'Co-Tenants', 'text', 'building'),
  F('traffic', 'Traffic Count', 'text', 'building'),
  F('clearheight', 'Clear Height', 'text', 'building'),
  F('docks', 'Dock-High Doors', 'text', 'building'),
  F('drivein', 'Drive-In Doors', 'text', 'building'),
  F('power', 'Power', 'text', 'building'),
  F('columns', 'Column Spacing', 'text', 'building'),
  F('truckcourt', 'Truck Court Depth', 'text', 'building'),
  F('trailer', 'Trailer Parking', 'text', 'building'),
  F('sprinkler', 'Sprinkler System', 'text', 'building'),
  F('rail', 'Rail Service', 'text', 'building'),
  F('cranes', 'Cranes', 'text', 'building'),
  F('construction', 'Construction Material', 'text', 'building'),
  F('heating', 'Heating', 'text', 'building'),
  F('sewer', 'Sewer', 'text', 'building'),
  F('water', 'Water', 'text', 'building'),
  F('gas', 'Gas', 'text', 'building'),
  F('medgas', 'Med Gas / Plumbing', 'text', 'building'),
  F('ada', 'ADA Compliance', 'text', 'building'),
  F('hospital', 'Hospital Proximity', 'text', 'building'),
  F('zoning', 'Zoning', 'text', 'building'),
  F('utilities', 'Utilities', 'text', 'building'),
  F('topography', 'Topography', 'text', 'building'),
  F('curbcuts', 'Curb Cuts / Access', 'text', 'building'),
  F('entitlements', 'Entitlements', 'text', 'building'),
  F('environmental', 'Environmental', 'text', 'building'),
  F('developer', 'Developer', 'text', 'building'),
  F('architect', 'Architect', 'text', 'building'),

  // ── Contacts (the leasing contact's company, name and email are Outreach's own columns) ──
  F('brokerphone', 'Listing Broker Phone', 'text', 'contacts'),
  F('brokeraddr', 'Listing Broker Address', 'text', 'contacts'),
  F('owner', 'Landlord (Owner)', 'text', 'contacts'),
  F('ownercontact', 'Landlord Contact', 'text', 'contacts'),
  F('ownerphone', 'Landlord Phone', 'text', 'contacts'),
  F('owneraddr', 'Landlord Address', 'text', 'contacts'),
  F('propmanager', 'Property Manager', 'text', 'contacts'),
  F('pmcontact', 'Property Manager Contact', 'text', 'contacts'),
  F('pmphone', 'Property Manager Phone', 'text', 'contacts'),

  // ── Other ──
  F('flyer', 'Flyer', 'url', 'other'),
  F('floorplan', 'Floor Plan', 'url', 'other'),
  F('notes', 'Comments', 'textarea', 'other'),
];

const CATEGORIES = [['space', 'Space'], ['financial', 'Financial'], ['building', 'Building'], ['contacts', 'Contacts'], ['other', 'Other']];

// The nine columns Outreach shows and edits, in its own names.
const ROW_KEYS = ['address', 'propertyName', 'leasingCompany', 'firstName', 'lastName', 'email', 'city', 'state', 'zip'];
const ROW_LIMITS = { address: 255, propertyName: 255, leasingCompany: 255, firstName: 100, lastName: 100, email: 254, city: 100, state: 40, zip: 12 };

// The survey keys written from those columns.
const DERIVED = [
  F('name', 'Property Name', 'text', 'contacts'),
  F('address', 'Address', 'text', 'contacts'),
  F('brokerco', 'Listing Broker Company', 'text', 'contacts'),
  F('brokername', 'Listing Broker', 'text', 'contacts'),
  F('brokeremail', 'Listing Broker Email', 'text', 'contacts'),
];

const BY_KEY = new Map(FIELDS.map(f => [f.key, f]));

module.exports = { FIELDS, CATEGORIES, ROW_KEYS, ROW_LIMITS, DERIVED, BY_KEY };
