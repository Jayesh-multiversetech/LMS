import * as React from 'react';
import {
  Card,
  CardHeader,
  CardFooter,
  Body1,
  Caption1,
  Button,
  Input,
  Select,
  Option,
  makeStyles,
  shorthands,
  TableBody,
  TableCell,
  TableRow,
  Table,
  TableHeader,
  TableHeaderCell,
  ToggleButton,
  Tooltip,
  MenuButton,
  Menu,
  MenuList,
  MenuItem,
  MenuPopover,
  MenuTrigger
} from "@fluentui/react-components";
import { SearchRegular, FilterRegular } from "@fluentui/react-icons";
import { ICourseCatalogProps } from './ICourseCatalogProps';
import { ICourse } from '../../../models/ILmsModels';
import { CourseService } from '../../../services/courseService';
import { useState, useEffect } from 'react';

const useStyles = makeStyles({
  container: {
    display: 'flex',
    flexDirection: 'column',
    ...shorthands.gap('20px'),
  },
  header: {
    display: 'flex',
    flexDirection: 'row',
    justifyContent: 'space-between',
    alignItems: 'center',
  },
  filters: {
    display: 'flex',
    flexDirection: 'row',
    alignItems: 'center',
    ...shorthands.gap('12px'),
  },
  grid: {
    display: 'grid',
    gridTemplateColumns: 'repeat(auto-fill, minmax(300px, 1fr))',
    ...shorthands.gap('20px'),
  },
  card: {
    maxWidth: '100%',
    height: '100%',
    display: 'flex',
    flexDirection: 'column',
  },
  cardHeader: {
    ...shorthands.padding('12px'),
  },
  cardBody: {
    flex: 1,
    ...shorthands.padding('12px'),
  },
  cardFooter: {
    ...shorthands.padding('12px'),
  },
  searchBox: {
    width: '300px',
  }
});

const CourseCatalog: React.FC<ICourseCatalogProps> = (props) => {
  const styles = useStyles();
  const [courses, setCourses] = useState<ICourse[]>([]);
  const [filteredCourses, setFilteredCourses] = useState<ICourse[]>([]);
  const [searchText, setSearchText] = useState('');
  const [selectedCategory, setSelectedCategory] = useState('all');
  const [isLoading, setIsLoading] = useState(true);

  // Get unique categories from courses
  const categories = React.useMemo(() => {
    const uniqueCategories = [...new Set(courses.map(course => course.Category))];
    return ['all', ...uniqueCategories];
  }, [courses]);

  // Load courses on component mount
  useEffect(() => {
    const loadCourses = async () => {
      try {
        const courseService = new CourseService(props.context);
        const fetchedCourses = await courseService.getCourses();
        setCourses(fetchedCourses);
        setFilteredCourses(fetchedCourses);
      } catch (error) {
        console.error('Error loading courses:', error);
      } finally {
        setIsLoading(false);
      }
    };

    loadCourses();
  }, [props.context]);

  // Filter courses based on search text and category
  useEffect(() => {
    let filtered = [...courses];
    
    if (searchText) {
      filtered = filtered.filter(course => 
        course.Title.toLowerCase().includes(searchText.toLowerCase()) ||
        course.Description.toLowerCase().includes(searchText.toLowerCase())
      );
    }

    if (selectedCategory !== 'all') {
      filtered = filtered.filter(course => 
        course.Category === selectedCategory
      );
    }

    setFilteredCourses(filtered);
  }, [searchText, selectedCategory, courses]);

  const handleSearch = (event: React.ChangeEvent<HTMLInputElement>) => {
    setSearchText(event.target.value);
  };

  const handleCategoryChange = (event: React.ChangeEvent<HTMLSelectElement>) => {
    setSelectedCategory(event.target.value);
  };

  const handleEnrollClick = (courseId: number) => {
    // Navigate to course detail page
    window.location.href = `${window.location.pathname}#/course/${courseId}`;
  };

  if (isLoading) {
    return <div>Loading courses...</div>;
  }

  return (
    <div className={`lms-template ${styles.container}`}>
      <div className={styles.header}>
        <h2>{props.title}</h2>
        {props.showFilters && (
          <div className={styles.filters}>
            <Input 
              className={styles.searchBox}
              placeholder="Search courses..."
              value={searchText}
              onChange={handleSearch}
              contentBefore={<SearchRegular />}
            />
            <Select
              value={selectedCategory}
              onChange={handleCategoryChange}
              icon={<FilterRegular />}
            >
              {categories.map(category => (
                <Option key={category} value={category}>
                  {category.charAt(0).toUpperCase() + category.slice(1)}
                </Option>
              ))}
            </Select>
          </div>
        )}
      </div>

  <div className={`lms-grid ${styles.grid}`}>
        {filteredCourses.map(course => (
          <Card key={course.Id} className={styles.card}>
            <CardHeader className={styles.cardHeader}>
              <h3>{course.Title}</h3>
              <Caption1>{course.Category}</Caption1>
            </CardHeader>
            <div className={styles.cardBody}>
              <Body1>{course.Description}</Body1>
            </div>
            <CardFooter className={styles.cardFooter}>
              <div>
                <Caption1>Duration: {course.Duration} hours</Caption1>
                <Caption1>Instructor: {course.Author.Title}</Caption1>
              </div>
              <Button 
                appearance="primary"
                onClick={() => handleEnrollClick(course.Id)}
              >
                View Details
              </Button>
            </CardFooter>
          </Card>
        ))}
      </div>

      {filteredCourses.length === 0 && (
        <div style={{ textAlign: 'center', padding: '40px' }}>
          <Body1>No courses found matching your criteria.</Body1>
        </div>
      )}
    </div>
  );
};

export default CourseCatalog;